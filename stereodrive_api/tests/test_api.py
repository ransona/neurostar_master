from concurrent.futures import ThreadPoolExecutor
import json
from pathlib import Path
import struct
import tempfile
import threading
import time
import unittest
from unittest.mock import patch
from stereodrive_api import StereoDrive, Calibration
from stereodrive_api.protocol import target, BACKLASH, decode_drill_status, validate_ack

INITIAL = dict(AP=0, ML=261, DV=0, PISTON=0)

class APITests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path = Path(self.tmp.name)/'state.json'

    def drive(self, **kwargs):
        kwargs.setdefault('require_calibration',False) # Relative-reference tests are simulator-only.
        d = StereoDrive(state_path=self.path, **kwargs)
        d.connect(verified_backlash=INITIAL)
        self.addCleanup(d.close)
        return d

    def test_live_configuration_does_not_validate_simulator_fixture_against_hardware_limits(self):
        d = StereoDrive(simulate=False, calibration=Calibration(
            dict(AP=105280, ML=75864, DV=41767), -8572, INITIAL),
            travel_limits=dict(AP=(5,70), ML=(5,65), DV=(5,65), PISTON=(503,4500)))
        self.assertEqual(d.travel_limits['AP'], (5.0, 70.0))
        self.assertEqual(d.simulation_start_position['AP'], 0.0)
        self.assertFalse(d.simulate)

    def test_packets_match_captured_profiles(self):
        self.assertEqual(target('AP', 105228, 1).hex(), 'af0c400c9b01001a05401f401f00010104')
        self.assertEqual(target('PISTON', -1133, 1).hex(), 'af0c7093fbffff1c07401f401f00010004')
        self.assertEqual(target('DV', 41245, 1)[15], 1)
        self.assertEqual(target('DV', 41819, -1)[15], 0)

    def test_ap_ack_prior_prior_variant_is_accepted_then_completion_is_verified(self):
        validate_ack('AP', bytes.fromhex('0cc1f3ffffc1f3ffff'), -3135, -3396)
        with self.assertRaisesRegex(RuntimeError, 'Unexpected target acknowledgement'):
            validate_ack('AP', bytes.fromhex('0cc1f3ffff00000000'), -3135, -3396)

    def test_auto_stop_changes_only_the_requested_mode(self):
        drive = self.drive(allow_drill=True)
        transport = drive._session.transport
        self.assertTrue(drive.set_drill_auto_stop(True).auto_stop_enabled)
        self.assertFalse(drive.drill_state())
        self.assertFalse(drive.set_drill_auto_stop(False).auto_stop_enabled)
        self.assertEqual([p.hex() for p in transport.packets if p[:2] == b'\xaf\x37'],
                         ['af370101', 'af370001'])
        transport.drill_on = True
        with self.assertRaisesRegex(RuntimeError, 'Turn the drill off'):
            drive.set_drill_auto_stop(True)
        self.assertEqual(sum(p[:2] == b'\xaf\x37' for p in transport.packets), 2)

    def test_native_auto_stop_reply_can_keep_a_stale_impedance_value(self):
        live = decode_drill_status(bytes.fromhex('1200010101840a00008c0a000000'))
        disabled = decode_drill_status(bytes.fromhex('12000000018d0a00008c0a000000'))
        self.assertTrue(live.auto_stop_enabled and live.impedance_valid)
        self.assertEqual(live.raw_impedance, 2692)
        self.assertFalse(disabled.auto_stop_enabled)
        self.assertEqual(disabled.raw_impedance, 2701)
        self.assertEqual(live.raw_auto_stop_threshold, 2700)
        self.assertEqual(disabled.raw_auto_stop_threshold, 2700)

    def test_threshold_is_confirmed_before_enabling_auto_stop(self):
        drive = self.drive(allow_drill=True)
        transport = drive._session.transport
        status = drive.set_drill_auto_stop(True, raw_threshold=0)
        self.assertEqual(status.raw_auto_stop_threshold, 0)
        self.assertTrue(status.auto_stop_enabled)
        status = drive.set_drill_auto_stop(True, raw_threshold=2100)
        self.assertEqual(status.raw_auto_stop_threshold, 2100)
        writes = [p.hex() for p in transport.packets if p[:2] in (b'\xaf\x37', b'\xaf\x3a')]
        self.assertEqual(writes, ['af3a00000000', 'af370101', 'af3a34080000'])

    def test_rejected_zero_threshold_does_not_enable_auto_stop_or_retry(self):
        drive = self.drive(allow_drill=True, drill_state_timeout_seconds=1)
        transport = drive._session.transport
        original_write = transport.write

        def clamp_zero(packet):
            original_write(packet)
            if packet == b'\xaf\x3a\x00\x00\x00\x00':
                transport.drill_auto_stop_threshold = 600

        with patch.object(transport, 'write', side_effect=clamp_zero):
            with self.assertRaisesRegex(RuntimeError, 'Controller reports 600'):
                drive.set_drill_auto_stop(True, raw_threshold=0)
        self.assertEqual(transport.packets.count(b'\xaf\x3a\x00\x00\x00\x00'), 1)
        self.assertFalse(drive.try_read_drill_status().auto_stop_enabled)

    def test_auto_stopped_spindle_does_not_retry_power_on(self):
        drive = self.drive(allow_drill=True)
        transport = drive._session.transport
        original_exchange = transport.exchange

        def exchange(packet, size):
            if packet == b'\xaf\x12':
                return bytes.fromhex('1202010101900a00008c0a000048')
            return original_exchange(packet, size)

        with patch.object(transport, 'exchange', side_effect=exchange):
            self.assertFalse(drive.drill_state())
            with self.assertRaisesRegex(ValueError, 'Auto-Stop state 02'):
                drive.drill_on()
        self.assertNotIn(b'\xaf\x11\x01', transport.packets)
        # A latched Auto-Stop is a recoverable drill condition; it must not
        # invalidate the calibrated axis state or require a full USB reset.
        self.assertTrue(json.loads(self.path.read_text())['valid'])

    def test_low_impedance_blocks_start_even_when_drill_reports_ordinary_off(self):
        drive = self.drive(allow_drill=True)
        transport = drive._session.transport
        original_exchange = transport.exchange

        def exchange(packet, size):
            if packet == b'\xaf\x12':
                return bytes.fromhex('120001000184030000e803000048')
            return original_exchange(packet, size)

        with patch.object(transport, 'exchange', side_effect=exchange):
            with self.assertRaisesRegex(ValueError, 'Impedance 900.*threshold of 1000'):
                drive.drill_on()
        self.assertNotIn(b'\xaf\x11\x01', transport.packets)
        self.assertTrue(json.loads(self.path.read_text())['valid'])

    def test_stopped_code02_with_monitoring_mode_allows_power_on(self):
        drive = self.drive(allow_drill=True)
        transport = drive._session.transport
        original_exchange = transport.exchange
        queries = [0]

        def exchange(packet, size):
            if packet == b'\xaf\x12':
                queries[0] += 1
                if queries[0] == 1:
                    # Code 02, but Auto-Stop disabled and threshold zero:
                    # this is stopped/ready, not a latched Auto-Stop.
                    return bytes.fromhex('1202000001900a00000000000048')
                return bytes.fromhex('1201010101900a00000000000048')
            return original_exchange(packet, size)

        with patch.object(transport, 'exchange', side_effect=exchange):
            self.assertTrue(drive.drill_on())

    def test_reset_with_residual_code02_confirms_one_explicit_start(self):
        drive = self.drive(allow_drill=True)
        transport = drive._session.transport
        original_exchange = transport.exchange
        running_samples = 0

        def exchange(packet, size):
            nonlocal running_samples
            reply = original_exchange(packet, size)
            if packet != b'\xaf\x12':
                return reply
            if transport.drill_on:
                running_samples += 1
            code = 1 if running_samples >= 2 else 2
            return bytes((0x12, code, reply[2], 0, 1)) + struct.pack('<i', 2700) + reply[9:]

        with patch.object(transport, 'exchange', side_effect=exchange):
            status = drive.reset_drill_auto_stop(1000)
            self.assertEqual(status.power_code, 2)
            self.assertNotIn(b'\xaf\x11\x01', transport.packets)
            self.assertTrue(drive.drill_on())
        self.assertEqual(transport.packets.count(b'\xaf\x11\x01'), 1)

    def test_impedance_guard_stops_moving_dv_and_records_both_timings(self):
        drive = self.drive(allow_dv=True, allow_drill=True)
        transport = drive._session.transport
        original_exchange = transport.exchange
        samples_during_motion = []
        drive.drill_on()

        def exchange(packet, size):
            if packet != b'\xaf\x12':
                return original_exchange(packet, size)
            moving = 'DV' in transport.pending
            if moving:
                samples_during_motion.append(transport.raw['DV'])
            value = 2500 if len(samples_during_motion) >= 3 else 2800
            return bytes((0x12, int(transport.drill_on), 1, 0, 1)) + struct.pack('<i', value) + bytes(5)

        with patch.object(transport, 'exchange', side_effect=exchange):
            with self.assertRaisesRegex(InterruptedError, 'threshold reached'):
                drive.move_mm('DV', .2, impedance_stop_below=2700)
        self.assertEqual(len(samples_during_motion), 3)
        self.assertGreater(drive.position()['axes_mm']['DV'], 0)
        self.assertLess(drive.position()['axes_mm']['DV'], .2)
        self.assertFalse(drive.drill_state())
        self.assertTrue(json.loads(self.path.read_text())['valid'])
        events = [json.loads(line) for line in self.path.with_suffix('.jsonl').read_text().splitlines()]
        trigger = next(e for e in events if e['event'] == 'IMPEDANCE_STOP_TRIGGERED')
        timing = next(e for e in events if e['event'] == 'IMPEDANCE_STOP_VERIFIED')
        self.assertEqual(trigger['raw_impedance'], 2500)
        self.assertEqual(trigger['phase'], 'after_target_ack')
        self.assertGreaterEqual(timing['dv_idle_ms'], 0)
        self.assertGreaterEqual(timing['spindle_reported_stopped_ms'], 0)

    def test_invalid_impedance_stops_spindle_before_sending_dv_target(self):
        drive = self.drive(allow_dv=True, allow_drill=True)
        transport = drive._session.transport
        drive.drill_on()
        with self.assertRaisesRegex(InterruptedError, 'Live impedance unavailable'):
            drive.move_mm('DV', .2, impedance_stop_below=2700)
        self.assertFalse(any(packet.startswith(b'\xaf\x0c') for packet in transport.packets))
        self.assertFalse(drive.drill_state())
        self.assertTrue(json.loads(self.path.read_text())['valid'])

    def test_idle_impedance_read_does_not_reject_move_start(self):
        drive = self.drive(allow_dv=True)
        session = drive._session
        exchange = session.transport.exchange
        refresh = session.refresh
        reading = threading.Event()
        release_reply = threading.Event()
        move_preflight = threading.Event()

        def hold_drill_reply(packet, size):
            if packet == b'\xaf\x12':
                reading.set()
                if not release_reply.wait(3):
                    raise RuntimeError('Test did not release the drill reply')
            return exchange(packet, size)

        def observe_preflight():
            move_preflight.set()
            return refresh()

        with patch.object(session.transport, 'exchange', side_effect=hold_drill_reply), \
                patch.object(session, 'refresh', side_effect=observe_preflight), \
                ThreadPoolExecutor(max_workers=2) as workers:
            sample = workers.submit(drive.try_read_drill_status)
            try:
                self.assertTrue(reading.wait(2))
                move = workers.submit(drive.move_mm, 'DV', .1)
                self.assertTrue(move_preflight.wait(2), 'Display poll blocked motion preflight')
            finally:
                release_reply.set()
            self.assertIsNotNone(sample.result(timeout=3))
            move.result(timeout=3)

    def test_impedance_telemetry_is_served_during_an_unguarded_dv_move(self):
        drive = self.drive(allow_dv=True, allow_drill=True)
        drive.drill_on()
        transport = drive._session.transport
        errors = []

        def move():
            try:
                drive.move_mm('DV', .1)
            except Exception as exc:
                errors.append(exc)

        thread = threading.Thread(target=move)
        thread.start()
        try:
            deadline = time.monotonic() + .4
            while 'DV' not in transport.pending and time.monotonic() < deadline:
                time.sleep(.005)
            self.assertIn('DV', transport.pending)
            sample = None
            while sample is None and time.monotonic() < deadline:
                sample = drive.try_read_drill_status()
                time.sleep(.005)
            self.assertIsNotNone(sample)
            self.assertTrue(sample.powered)
            self.assertFalse(sample.auto_stop_enabled)
            self.assertIn('DV', transport.pending)
        finally:
            thread.join(3)
        self.assertFalse(errors)
        self.assertFalse(thread.is_alive())
        self.assertTrue(drive.drill_state())

    def test_new_reference_requires_all_verified_states(self):
        d=StereoDrive(state_path=self.path)
        with self.assertRaises(ValueError): d.connect()
        records=[json.loads(line) for line in self.path.with_suffix('.jsonl').read_text().splitlines()]
        failure=next(record for record in records if record['event']=='API_CONNECTION_FAILED')
        self.assertEqual(failure['error_type'],'ValueError')
        self.assertIn('New reference requires verified',failure['error'])
        with self.assertRaises(ValueError): d.connect(verified_backlash={'AP':0})

    def test_missing_live_calibration_rejection_is_logged(self):
        d=StereoDrive(simulate=False,state_path=self.path)
        session=type('SessionState',(),{'absolute_calibration':False})()
        with self.assertRaisesRegex(ValueError,'Movement disabled'):
            d._require_zero_calibration(session)
        records=[json.loads(line) for line in self.path.with_suffix('.jsonl').read_text().splitlines()]
        failure=next(record for record in records if record['event']=='MOVEMENT_BLOCKED_INVALID_CALIBRATION')
        self.assertEqual(failure['mode'],'live')
        self.assertIn('measured AP/ML/DV zero',failure['error'])

    def test_all_axes_return_and_other_channels_stay_fixed(self):
        d=self.drive(allow_dv=True)
        for axis in ('AP','ML','DV'):
            raw=d.position()['raw_counts']
            d.move_mm(axis,.1)
            self.assertAlmostEqual(d.position()['axes_mm'][axis],.1,delta=1/5225)
            for other in raw:
                if other!=axis: self.assertEqual(d.position()['raw_counts'][other],raw[other])
            d.move_mm(axis,-.1)
            self.assertAlmostEqual(d.position()['axes_mm'][axis],0,delta=1/5225)

    def test_event_log_records_requested_and_completed_motion_with_utc(self):
        d=self.drive();d.move_mm('AP',.01)
        records=[json.loads(line) for line in self.path.with_suffix('.jsonl').read_text().splitlines()]
        requested=next(record for record in records if record['event']=='MOVE_REQUESTED')
        arrived=next(record for record in records if record['event']=='ARRIVED')
        self.assertEqual(requested['axis'],'AP')
        self.assertEqual(requested['target_raw'],arrived['raw'])
        self.assertTrue(requested['utc'].endswith('+00:00'))
        self.assertTrue(any(record['event']=='OUT' for record in records))
        self.assertTrue(any(record['event']=='IN' for record in records))

    def test_piston_reversal_and_three_same_direction_moves(self):
        d=self.drive(allow_piston=True)
        # 20 nL triples remain inside the cumulative 100 nL envelope.
        raw=d.position()['raw_counts']['PISTON']; initial_raw=raw; deltas=[]
        for direction in ('up','up','up','down','down','down'):
            d.piston_step(direction,20)
            now=d.position()['raw_counts']['PISTON'];deltas.append(now-raw);raw=now
        self.assertEqual(deltas[0],9052)
        self.assertLessEqual(abs(deltas[1]-deltas[2]),1)
        self.assertLessEqual(abs(abs(deltas[3])-9052),1)
        self.assertEqual(raw, initial_raw)
        self.assertAlmostEqual(d.position()['piston_nl_estimate'], 3000.0, delta=1 / 161.36)

    def test_opt_in_invalid_inputs_and_cumulative_bounds(self):
        d=self.drive()
        with self.assertRaises(ValueError): d.move_mm('DV',.01)
        with self.assertRaises(ValueError): d.piston_step('up',10)
        for v in (float('nan'),float('inf'),0,40.01):
            with self.assertRaises(ValueError): d.move_mm('AP',v)
        d.move_mm('AP',.8)
        with self.assertRaises(ValueError): d.move_mm('AP',40)
        self.assertAlmostEqual(d.position()['axes_mm']['AP'],.8,delta=1/5225)

    def test_persistence_restores_nonzero_reference_position(self):
        d=self.drive();d.move_mm('ML',.05);d.close()
        e=StereoDrive(state_path=self.path).connect()
        try: self.assertAlmostEqual(e.position()['axes_mm']['ML'],.05,delta=1/5225)
        finally: e.close()

    def test_state_is_invalid_before_target_and_valid_after_arrival(self):
        d=self.drive(); original=d._session.transport.exchange
        def observe(data,size):
            if data[1]==0x0c:self.assertFalse(json.loads(self.path.read_text())['valid'])
            return original(data,size)
        d._session.transport.exchange=observe
        d.move_mm('AP',.01)
        self.assertTrue(json.loads(self.path.read_text())['valid'])

    def test_external_movement_invalidates_state(self):
        d=self.drive();d._session.transport.raw['AP']+=1
        with self.assertRaises(RuntimeError):d.position()
        self.assertFalse(json.loads(self.path.read_text())['valid'])

    def test_stop_from_other_thread_no_retry_and_busy_rejected(self):
        d=self.drive();errors=[]
        start=d.position()['axes_mm']['AP']
        end=start+.5
        raw_start=d._session.raw['AP']
        from stereodrive_api.protocol import SIGNS, BACKLASH
        raw_target=round(d._session.command_normal['AP'] + SIGNS['AP']*(end-start)*d._session.scales['AP'])
        def move():
            try:d.move_mm('AP',end-start)
            except Exception as e:errors.append(e)
        thread=threading.Thread(target=move);thread.start()
        deadline=time.monotonic()+2
        while 'AP' not in d._session.transport.pending and time.monotonic()<deadline:time.sleep(.005)
        with self.assertRaises(RuntimeError):d.move_mm('ML',.01)
        time.sleep(.2)
        d.stop();thread.join(2)
        self.assertFalse(thread.is_alive());self.assertTrue(errors)
        stopped=d.position()
        position=stopped['axes_mm']['AP']
        self.assertGreater(position,start)
        self.assertLess(position,end)
        state=json.loads(self.path.read_text())
        self.assertTrue(state['valid'])
        self.assertGreater(state['raw']['AP'], min(raw_start,raw_target))
        self.assertLess(state['raw']['AP'], max(raw_start,raw_target))
        self.assertEqual(state['backlash_state']['AP'],BACKLASH['AP'] if SIGNS['AP'] > 0 else 0)
        self.assertTrue(any('MOVE_CANCELLED_RECOVERED' in line for line in (self.path.with_suffix('.jsonl').read_text()).splitlines()))
        d.move_mm('ML',.01)
        self.assertAlmostEqual(d.position()['axes_mm']['ML'],.01,delta=1/5225)
        packets=d._session.transport.packets
        self.assertEqual(sum(p[1]==0x0c for p in packets),2)
        self.assertEqual({p[2] for p in packets if p[1]==0x0f},{0x40,0x50,0x60,0x70})

    def test_stop_during_backlash_takeup_persists_partial_offset_and_restores(self):
        d=self.drive()
        d.move_mm('AP',1.0)
        start=d.position()['axes_mm']['AP']
        errors=[]
        def reverse():
            try:d.move_mm('AP',-.1)
            except Exception as exc:errors.append(exc)
        thread=threading.Thread(target=reverse);thread.start()
        deadline=time.monotonic()+2
        while 'AP' not in d._session.transport.pending and time.monotonic()<deadline:time.sleep(.005)
        time.sleep(.12)
        d.stop();thread.join(2)
        self.assertFalse(thread.is_alive());self.assertTrue(errors)
        saved=json.loads(self.path.read_text())
        partial=saved['backlash_state']['AP']
        self.assertTrue(saved['valid'])
        self.assertGreater(partial,0)
        self.assertLess(partial,BACKLASH['AP'])
        self.assertAlmostEqual(d.position()['axes_mm']['AP'],start,delta=1/5225)
        d.close()

        restored=StereoDrive(state_path=self.path).connect()
        self.addCleanup(restored.close)
        self.assertEqual(restored._session.states['AP'],partial)
        self.assertAlmostEqual(restored.position()['axes_mm']['AP'],start,delta=1/5225)
        restored.move_mm('AP',-.2)
        self.assertAlmostEqual(restored.position()['axes_mm']['AP'],start-.2,delta=1/5225)

    def test_corrupt_ack_stops_and_faults(self):
        d=self.drive(); original=d._session.transport.exchange
        def bad(data,size):
            result=original(data,size)
            return bytes(9) if data[1]==0x0c else result
        d._session.transport.exchange=bad
        with self.assertRaises(RuntimeError):d.move_mm('AP',.01)
        self.assertFalse(json.loads(self.path.read_text())['valid'])
        self.assertEqual(sum(p[1]==0x0c for p in d._session.transport.packets),1)
        records=[json.loads(line) for line in self.path.with_suffix('.jsonl').read_text().splitlines()]
        failed=next(record for record in records if record['event']=='MOVE_FAILED')
        self.assertTrue(failed['error'])
        self.assertEqual(failed['failure_subcriteria'], ['command_acknowledgement_failed'])
        self.assertTrue(any(record['event']=='STOP_COMMAND_WRITE_COMPLETED' for record in records))

    def test_stop_failure_invalidates_saved_state(self):
        d=self.drive();original=d._session.transport.write
        def fail(data):
            if data[1]==0x0f:raise OSError('Stop write failed')
            return original(data)
        d._session.transport.write=fail
        try:
            with self.assertRaises(RuntimeError):d.stop()
            self.assertFalse(json.loads(self.path.read_text())['valid'])
        finally:d._session.transport.write=original

    def test_invalid_saved_state_is_refused_without_reset(self):
        d=self.drive();d._session.invalidate('interrupted');d.close()
        e=StereoDrive(state_path=self.path)
        with self.assertRaises(RuntimeError):e.connect()

    def test_drill_only_fault_restores_state_when_idle_counts_and_drill_off_match(self):
        d=self.drive()
        d._session.invalidate('Drill power state did not match requested OFF',scope='drill_power')
        d.close()
        # Existing field sessions may have the older reason-only state format.
        saved=json.loads(self.path.read_text())
        self.assertEqual(saved['invalidated_by'],'drill_power')
        saved.pop('invalidated_by')
        self.path.write_text(json.dumps(saved))
        e=StereoDrive(state_path=self.path,require_calibration=False).connect(verified_backlash=INITIAL)
        self.addCleanup(e.close)
        self.assertTrue(json.loads(self.path.read_text())['valid'])
        self.assertTrue(any(json.loads(line)['event']=='DRILL_ONLY_STATE_RESTORED'
                            for line in self.path.with_suffix('.jsonl').read_text().splitlines()))

    def test_drill_only_recovery_turns_drill_off_before_restoring_state(self):
        d=self.drive(allow_drill=True)
        self.assertTrue(d.drill_on())
        d._session.invalidate('Drill power state did not match requested ON',scope='drill_power')
        saved=d._session.store.read()
        self.assertIsNone(d._session._try_restore_drill_only_state(saved,None))
        self.assertFalse(d.drill_state())
        self.assertTrue(json.loads(self.path.read_text())['valid'])
        self.assertTrue(any(json.loads(line)['event']=='DRILL_ONLY_RECOVERY_OFF_CONFIRMED'
                            for line in self.path.with_suffix('.jsonl').read_text().splitlines()))

    def test_drill_only_fault_does_not_restore_if_axis_counts_changed(self):
        d=self.drive()
        d._session.invalidate('Drill power state did not match requested OFF',scope='drill_power')
        d.close()
        saved=json.loads(self.path.read_text())
        saved['raw']['AP'] += 1
        self.path.write_text(json.dumps(saved))
        e=StereoDrive(state_path=self.path,require_calibration=False)
        with self.assertRaisesRegex(RuntimeError,'current motor counts differ'):
            e.connect(verified_backlash=INITIAL)
        self.assertFalse(json.loads(self.path.read_text())['valid'])

    def test_absolute_calibration_anchors_and_restore(self):
        cal=Calibration(dict(AP=105280,ML=75864,DV=41767), -8572,
                        anchor_backlash=INITIAL)
        d=self.drive(calibration=cal,allow_piston=True)
        p=d.position()
        self.assertTrue(p['calibrated'])
        self.assertEqual(p['axes_mm'],dict(AP=0.,ML=0.,DV=0.))
        self.assertAlmostEqual(p['piston_nl_estimate'],3000)
        d.move_mm('AP',.01);d.piston_step('up',10)
        self.assertAlmostEqual(d.position()['axes_mm']['AP'],.01,delta=1/5225)
        self.assertAlmostEqual(d.position()['piston_nl_estimate'],3010,delta=1/161.36)
        d.close()
        e=StereoDrive(state_path=self.path,calibration=cal).connect()
        try:self.assertAlmostEqual(e.position()['piston_nl_estimate'],3010,delta=1/161.36)
        finally:e.close()
        bad=Calibration(dict(AP=105281,ML=75864,DV=41767),-8572,INITIAL)
        with self.assertRaises(RuntimeError):StereoDrive(state_path=self.path,calibration=bad).connect()

    def test_anchor_backlash_and_validation(self):
        cal=Calibration(dict(AP=105802,ML=75864,DV=41819),-2747,
                        dict(AP=522,ML=261,DV=52,PISTON=5825))
        ref=cal.reference(dict(AP=5225,ML=5225,DV=5225,PISTON=161.36))
        self.assertEqual(ref['AP'],105280)
        self.assertAlmostEqual(ref['PISTON'],-8572-3000*161.36)
        with self.assertRaises(ValueError):Calibration({'AP':0},0).reference({})
        with self.assertRaises(ValueError):StereoDrive(speed_mm_s=3)

    def test_drill_state_timeout_is_configurable_and_bounded(self):
        drive = self.drive(allow_drill=True)
        self.assertEqual(drive.drill_state_timeout_seconds, 3.0)
        self.assertEqual(drive.drill_state_retries, 4)
        drive.close()
        configured = self.drive(allow_drill=True, drill_state_timeout_seconds=18.5, drill_state_retries=2)
        self.assertEqual(configured.drill_state_timeout_seconds, 18.5)
        self.assertEqual(configured.drill_state_retries, 2)
        with self.assertRaisesRegex(ValueError, 'between 1 and 60 seconds'):
            StereoDrive(drill_state_timeout_seconds=0.5)
        with self.assertRaisesRegex(ValueError, 'retries must be between 0 and 10'):
            StereoDrive(drill_state_retries=11)

    def test_drill_command_retries_after_confirmation_timeout(self):
        d = self.drive(allow_drill=True, drill_state_timeout_seconds=1, drill_state_retries=4)
        original_write = d._session.transport.write
        original_state = d._drill_state_locked
        on_commands = [0]

        def count_on_commands(packet):
            if packet == bytes.fromhex('af1101'):
                on_commands[0] += 1
            return original_write(packet)

        def report_after_third_attempt(session, **kwargs):
            if on_commands[0] < 3:
                return False
            return original_state(session, **kwargs)

        clock = [0.0]
        def advance_clock(*_args):
            clock[0] += 0.1
            return clock[0]

        d._session.transport.write = count_on_commands
        d._drill_state_locked = report_after_third_attempt
        try:
            with patch('stereodrive_api.api.time.monotonic', side_effect=advance_clock), \
                 patch('stereodrive_api.api.time.sleep'):
                self.assertTrue(d.drill_on())
            self.assertEqual(on_commands[0], 3)
            events = [json.loads(line)['event'] for line in self.path.with_suffix('.jsonl').read_text().splitlines()]
            self.assertEqual(events.count('DRILL_POWER_RETRY'), 2)
        finally:
            d._session.transport.write = original_write
            d._drill_state_locked = original_state

    def test_moving_query_during_blocking_move(self):
        d=self.drive();errors=[]
        def move():
            try:d.move_mm('AP',.1)
            except Exception as exc:errors.append(exc)
        thread=threading.Thread(target=move);thread.start()
        deadline=time.monotonic()+2
        while not d._session.busy and time.monotonic()<deadline:time.sleep(.005)
        self.assertTrue(d.is_moving('AP'))
        self.assertFalse(d.is_moving('ML'))
        thread.join(2);self.assertFalse(errors)
        self.assertFalse(d.is_moving())

    def test_drill_commands_query_opt_in_and_stop_off(self):
        d=self.drive()
        with self.assertRaises(ValueError):d.drill_on()
        self.assertFalse(d.drill_off())
        d.close()
        e=StereoDrive(state_path=self.path,allow_drill=True,require_calibration=False).connect()
        try:
            self.assertFalse(e.drill_state())
            self.assertTrue(e.drill_on());self.assertTrue(e.drill_state())
            self.assertIn(bytes.fromhex('af1101'),e._session.transport.packets)
            e.stop();self.assertFalse(e.drill_state())
            self.assertIn(bytes.fromhex('af1100'),e._session.transport.packets)
        finally:e.close()

    def test_drill_timeout_attempts_off_without_on_retry(self):
        d=self.drive(allow_drill=True,drill_state_timeout_seconds=1,drill_state_retries=0);original=d._session.transport.exchange
        def unknown(data,size):
            if data==bytes.fromhex('af12'):return b'\x12' + bytes(13)
            return original(data,size)
        d._session.transport.exchange=unknown
        try:
            with self.assertRaises(RuntimeError):d.drill_on()
            self.assertEqual(d._session.transport.packets.count(bytes.fromhex('af1101')),1)
            self.assertIn(bytes.fromhex('af1100'),d._session.transport.packets)
            self.assertFalse(json.loads(self.path.read_text())['valid'])
            records = [json.loads(line) for line in self.path.with_suffix('.jsonl').read_text().splitlines()]
            failed = next(record for record in records if record['event'] == 'DRILL_POWER_FAILED')
            self.assertIn('reported_power_state_did_not_match_request', failed['failure_subcriteria'])
            self.assertFalse(failed['last_reported_state'])
            self.assertEqual(failed['requested_state'], True)
        finally:d._session.transport.exchange=original

if __name__=='__main__': unittest.main()
