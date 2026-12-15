"""Blocking, single-owner direct USB API. No connection or motion at import."""
import json
import os
from pathlib import Path
import threading
import time
from datetime import datetime, timezone
from .controller import Session, StateStore, MemoryStateStore
from .protocol import (AXES, BACKLASH, SIGNS, drill_power, drill_query, decode_drill,
                       drill_auto_stop, drill_auto_stop_threshold, decode_drill_status)
from .calibration import Calibration
from .transport import Simulator, WindowsSerial
from .limits import validate_limits, check_target

class DrillStartBlockedByAutoStop(ValueError):
    """A fresh controller reading blocks spindle start before an ON write."""


class StereoDrive:
    """Use connect(), move_mm(), piston_step(), position(), stop(), close().

    Positions use supplied absolute anchors or a relative saved reference; neither is encoder feedback.
    Call stop() from another thread to cancel a blocking move.
    """
    def __init__(self, *, simulate=True, state_path=None, allow_dv=False,
                 allow_piston=False, allow_drill=False, speed_mm_s=2, calibration=None,
                 counts_per_mm=5225., piston_counts_per_nl=161.36, require_calibration=True, travel_limits=None,
                 simulation_start_position=None, persist_simulation=None,
                 drill_state_timeout_seconds=3.0, drill_state_retries=4):
        if not require_calibration and not simulate:
            raise ValueError('Live movement always requires measured zero calibration.')
        self.require_calibration = bool(require_calibration)
        if (isinstance(drill_state_timeout_seconds, bool)
                or not isinstance(drill_state_timeout_seconds, (int, float))
                or not 1.0 <= float(drill_state_timeout_seconds) <= 60.0):
            raise ValueError('Drill state confirmation timeout must be between 1 and 60 seconds')
        if isinstance(drill_state_retries, bool) or not isinstance(drill_state_retries, int) or not 0 <= drill_state_retries <= 10:
            raise ValueError('Drill state retries must be between 0 and 10')
        self.drill_state_timeout_seconds = float(drill_state_timeout_seconds)
        self.drill_state_retries = drill_state_retries
        if isinstance(speed_mm_s, bool) or speed_mm_s not in (1, 2): raise ValueError('Axis speed must be 1 or 2 mm/s')
        if calibration is not None and not isinstance(calibration, Calibration):
            raise TypeError('calibration must be a Calibration object')
        self.calibration = calibration
        self.speed_mm_s = int(speed_mm_s)
        self.travel_limits = validate_limits(travel_limits)
        self.simulation_log = []
        self.simulate = bool(simulate)
        self.persist_simulation = (
            (bool(state_path is not None) if self.simulate else True)
            if persist_simulation is None else bool(persist_simulation)
        )
        if not self.simulate and not self.persist_simulation:
            raise ValueError('Live API state must remain persistent and recoverable.')
        if simulation_start_position is None:
            # Keep axis fixtures at zero; initialize the simulated syringe at
            # its calibrated 3000 nL anchor, inside the configured safe range.
            simulation_start_position = (
                dict(AP=0.0, ML=0.0, DV=0.0, PISTON=3000.0) if self.persist_simulation
                else dict(AP=30.0, ML=30.0, DV=30.0, PISTON=2500.0)
            )
        if not isinstance(simulation_start_position, dict) or set(simulation_start_position) != set(AXES):
            raise ValueError('Simulation start position must specify AP, ML, DV in mm and PISTON in nL.')
        import math
        if any(isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value)
               for value in simulation_start_position.values()):
            raise ValueError('Simulation start coordinates must be finite numbers.')
        self.simulation_start_position = {axis: float(value) for axis, value in simulation_start_position.items()}
        # The synthetic fixture is irrelevant to a live connection. Validating
        # its default zero position against the user's real hardware envelope
        # incorrectly rejected otherwise valid saved calibrations at startup.
        if self.simulate:
            for axis in ('AP', 'ML', 'DV', 'PISTON'):
                check_target(self.travel_limits, axis, self.simulation_start_position[axis])
        self.allow_drill = bool(allow_drill) or (self.simulate and not self.persist_simulation)
        self.allow_dv = bool(allow_dv) or (self.simulate and not self.persist_simulation)
        self.allow_piston = bool(allow_piston) or (self.simulate and not self.persist_simulation)
        base = Path(os.environ.get('LOCALAPPDATA', str(Path.home()))) / 'StereoDrivePythonAPI'
        self.path = Path(state_path) if state_path else base / ('simulation.json' if simulate else 'live.json')
        self.scales = {a: float(counts_per_mm[a]) for a in ('AP','ML','DV')} if isinstance(counts_per_mm, dict) else dict.fromkeys(('AP','ML','DV'), float(counts_per_mm))
        self.scales['PISTON'] = float(piston_counts_per_nl)
        self._lock = threading.Lock()
        self._stopping = threading.Event()
        self._session = None

    @staticmethod
    def read_idle_counts(*, simulate=True):
        """Read stable idle raw counters without calibration, journal writes or movement.

        Disconnect other controllers first. This opens the same identified port
        exclusively and sends only status queries, never targets, Stop or drill writes.
        """
        from .protocol import poll, decode_status
        transport=Simulator(lambda *a,**k:None) if simulate else WindowsSerial(lambda *a,**k:None)
        try:
            def sample():
                readings={a:decode_status(a,transport.exchange(poll(a),21 if a=='AP' else 26)) for a in AXES}
                if any(v.moving for v in readings.values()):raise RuntimeError('Calibration refused: controller moving')
                return {a:v.raw for a,v in readings.items()}
            initial=sample()
            time.sleep(.2)
            if sample()!=initial:raise RuntimeError('Calibration refused: motor counts changed')
            return initial
        finally:transport.close()

    def capture_calibration_counts(self):
        """Capture stable counts/history from an existing idle, nonfaulted session.

        Holds the operation lock to prevent a move starting between snapshots.
        Does not change the current reference or motion journal.
        """
        if not self._lock.acquire(blocking=False):raise RuntimeError('Controller busy; wait for idle before calibrating')
        try:
            s=self._require()
            if s.fault:raise RuntimeError('Resolve the session fault before calibrating')
            first=s.snapshot()
            time.sleep(.2)
            second=s.snapshot()
            if s.busy or any(first[a].moving or second[a].moving or first[a].raw!=second[a].raw for a in AXES):
                raise RuntimeError('Calibration refused: motor counts are moving or changing')
            if any(second[a].raw!=s.raw[a] for a in AXES):
                raise RuntimeError('Calibration refused: unexpected counts; investigate before resetting a reference')
            return dict(raw_counts={a:second[a].raw for a in AXES},backlash_counts=dict(s.states))
        finally:self._lock.release()

    def _log(self, event, **values):
        record = dict(utc=datetime.now(timezone.utc).isoformat(), event=event, **values)
        if self.simulate and not self.persist_simulation:
            self.simulation_log.append(record)
            if len(self.simulation_log) > 10000:
                del self.simulation_log[:len(self.simulation_log) - 10000]
            return
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with self.path.with_suffix('.jsonl').open('a', encoding='utf-8') as f:
            f.write(json.dumps(record, allow_nan=False) + '\n')
            if event not in ('OUT', 'IN', 'OUT_WRITE_COMPLETED'):
                f.flush()
                os.fsync(f.fileno())

    def _simulation_raw(self, backlash_state):
        # Start from realistic synthetic counts. Absolute calibration, if supplied,
        # is honored; otherwise Session establishes an in-memory relative origin.
        baseline = dict(AP=105280, ML=75864, DV=41767, PISTON=-8572)
        reference = self.calibration.reference(self.scales) if self.calibration else baseline
        return {
            axis: round(reference[axis] + SIGNS[axis] * self.scales[axis] * self.simulation_start_position[axis]
                        + backlash_state[axis])
            for axis in AXES
        }

    def connect(self, *, verified_backlash=None, new_reference=False):
        """Connect and persist a diagnostic event for every rejected connection."""
        try:
            return self._connect(verified_backlash=verified_backlash, new_reference=new_reference)
        except Exception as exc:
            try:
                self._log('API_CONNECTION_FAILED', mode='simulation' if self.simulate else 'live',
                          calibration_supplied=self.calibration is not None,
                          error_type=type(exc).__name__, error=str(exc))
            except Exception:
                pass
            raise

    def _connect(self, *, verified_backlash=None, new_reference=False):
        """Restore valid matching state, or explicitly establish a verified reference.

        New references require all four backlash states in motor counts.
        Positive raw direction: maximum backlash; negative raw direction: zero.
        Never use new_reference to recover unknown or interrupted movement.
        """
        with self._lock:
            if self._session is not None: raise RuntimeError('Already connected')
            store = StateStore(self.path) if (not self.simulate or self.persist_simulation) else MemoryStateStore()
            if self.simulate and not self.persist_simulation and verified_backlash is None:
                verified_backlash = dict.fromkeys(AXES, 0)
            saved = store.read()
            if verified_backlash is not None:
                if not isinstance(verified_backlash, dict) or set(verified_backlash) != set(AXES):
                    raise ValueError('Supply verified AP/ML/DV/PISTON backlash states')
                if any(type(verified_backlash[a]) is not int or verified_backlash[a] not in (0, BACKLASH[a]) for a in AXES):
                    raise ValueError('Invalid verified backlash states')
                if saved and not new_reference and verified_backlash != saved.get('backlash_state'):
                    raise ValueError('Current verified direction history differs from saved state; investigate before reconnecting')
            if (new_reference or saved is None) and not self.simulate:
                if verified_backlash is None or set(verified_backlash) != set(AXES):
                    raise ValueError('New reference requires verified AP/ML/DV/PISTON backlash states')
            if (new_reference or saved is None) and self.simulate and self.persist_simulation:
                if verified_backlash is None or set(verified_backlash) != set(AXES):
                    raise ValueError('New reference requires verified AP/ML/DV/PISTON backlash states')
            if not (self.simulate and not self.persist_simulation):
                self.path.parent.mkdir(parents=True, exist_ok=True)
            transport = (
                Simulator(self._log, raw=self._simulation_raw(verified_backlash or dict.fromkeys(AXES, 0)),
                          device_file=self.path.with_suffix('.sim-device.json') if self.persist_simulation else None)
                if self.simulate else WindowsSerial(self._log)
            )
            try:
                self._session = Session(transport, store, self.scales,
                                        verified_backlash or {}, self._log, new_reference,
                                        self.calibration.reference(self.scales) if self.calibration else None,
                                        self.speed_mm_s, True, self.travel_limits,
                                        self.simulation_start_position if self.simulate else None,
                                        self.drill_state_timeout_seconds, self.drill_state_retries)
                try:
                    self._log('API_CONNECTED', mode='simulation' if self.simulate else 'live',
                              identity=transport.identity, speed_mm_s=self.speed_mm_s,
                              travel_limits=self.travel_limits)
                except Exception:
                    pass
            except Exception:
                transport.close()
                raise
        return self

    def _require(self):
        if self._session is None: raise RuntimeError('Not connected')
        return self._session

    def configure_motion(self, *, speed_mm_s, travel_limits):
        """Change future command profiles/ranges only while verified idle."""
        if isinstance(speed_mm_s, bool) or speed_mm_s not in (1, 2):
            raise ValueError('Axis speed must be 1 or 2 mm/s')
        limits = validate_limits(travel_limits)
        if not self._lock.acquire(blocking=False): raise RuntimeError('Controller busy')
        try:
            s = self._require()
            if s.fault: raise RuntimeError('Session fault: ' + s.fault)
            try: s.refresh()
            except Exception as exc:
                try: s.invalidate(exc)
                finally: s.emergency_stop()
                raise
            self.speed_mm_s = s.speed_mm_s = int(speed_mm_s)
            self.travel_limits = s.travel_limits = limits
        finally: self._lock.release()

    def _require_zero_calibration(self, session):
        if self.require_calibration and not self.simulate and not session.absolute_calibration:
            message = 'Movement disabled: load and verify measured AP/ML/DV zero and piston anchors before connecting for motion.'
            try:
                self._log('MOVEMENT_BLOCKED_INVALID_CALIBRATION', mode='live',
                          error_type='ValueError', error=message,
                          absolute_calibration=session.absolute_calibration)
            except Exception:
                pass
            raise ValueError(message)

    def position(self):
        """Return calibrated (or relative) axis mm, piston nL estimate, raw counts and backlash."""
        if not self._lock.acquire(blocking=False): raise RuntimeError('Controller busy')
        try:
            s = self._require()
            if s.fault: raise RuntimeError('Session fault: ' + s.fault)
            try: p = s.refresh()
            except Exception as exc:
                try: s.invalidate(exc)
                finally: s.emergency_stop()
                raise
            return dict(axes_mm={a:p[a] for a in ('AP','ML','DV')},
                        piston_nl_estimate=p['PISTON'], raw_counts=dict(s.raw),
                        backlash_counts=dict(s.states), simulated=self.simulate,
                        calibrated=s.absolute_calibration)
        finally: self._lock.release()

    def _move(self, axis, delta, *, impedance_stop_below=None):
        if isinstance(delta,bool):raise ValueError('Movement must be a number, not a boolean')
        delta = float(delta)
        # Validate before accessing hardware or clearing cancellation.
        import math
        if not math.isfinite(delta) or delta == 0: raise ValueError('Finite nonzero movement required')
        if not self._lock.acquire(blocking=False): raise RuntimeError('Controller busy; move rejected')
        try:
            s = self._require()
            self._require_zero_calibration(s)
            if s.fault: raise RuntimeError('Session fault: ' + s.fault)
            s.cancel.clear()
            if self._stopping.is_set(): raise InterruptedError('Stop in progress')
            try: s.move(axis, 1 if delta > 0 else -1, abs(delta),
                        impedance_stop_below=impedance_stop_below)
            except (ValueError,): raise
            except InterruptedError:
                # Session.move preserves state only after it has stopped every
                # axis and reconciled stable raw counts/backlash. An unresolved
                # stop has already latched a fault and invalidated the journal.
                if s.simulated:
                    s.cancel.clear()
                raise
            except Exception as exc:
                try: s.invalidate(exc)
                finally: s.emergency_stop()
                raise
            return dict(s.positions())
        finally: self._lock.release()

    def move_mm(self, axis, delta_mm, *, impedance_stop_below=None):
        """One axis, constrained by configured mechanical Axis travel ranges.

        Uses captured 2 mm/s profile by default (optional 1 mm/s). No automatic speed zones or collision path.
        For a supervised DV test, an optional raw impedance threshold stops the
        move and spindle at or below that reading, or if live telemetry is lost.
        """
        axis = str(axis).upper()
        if axis not in ('AP','ML','DV'): raise ValueError('Axis must be AP, ML or DV')
        if axis == 'DV' and not self.allow_dv: raise ValueError('DV disabled; opt in after checking clearance')
        if impedance_stop_below is not None:
            if axis != 'DV' or not self.allow_drill:
                raise ValueError('Impedance stop requires a DV move and allow_drill=True')
            if type(impedance_stop_below) is not int or not -(2**31) <= impedance_stop_below < 2**31:
                raise ValueError('Impedance threshold must be a signed 32-bit raw reading')
        return self._move(axis, delta_mm, impedance_stop_below=impedance_stop_below)

    def piston_step(self, direction, volume_nl):
        """Native up/down labels; captured steps within configured piston range.

        Supported volumes: 10,20,50,100. Reversal may aspirate fluid/air.
        This uses the captured free-piston profile, not controlled injection rate.
        """
        if not self.allow_piston: raise ValueError('Piston disabled; opt in after verifying syringe setup')
        if direction not in ('up','down') or volume_nl not in (10,20,50,100):
            raise ValueError('Use up/down and 10,20,50,100 nL')
        return self._move('PISTON', volume_nl if direction == 'up' else -volume_nl)

    def _axis_plan(self, session, targets, start=None):
        import math
        if not isinstance(targets, dict) or not targets:
            raise ValueError('Supply an AP/ML/DV target mapping')
        self._require_zero_calibration(session)
        if session.fault: raise RuntimeError('Session fault: ' + session.fault)
        start = dict(start or {a:(session.command_normal[a]-session.reference[a])/(SIGNS[a]*session.scales[a]) for a in ('AP','ML','DV')})
        planned = dict(start)
        for axis, value in targets.items():
            if axis not in planned or isinstance(value, bool) or not isinstance(value, (int,float)) or not math.isfinite(value):
                raise ValueError('Absolute targets require finite AP/ML/DV numbers')
            # Held axes are often supplied from rounded motor telemetry. Keep
            # their fractional commanded target within half a motor count;
            # otherwise a held edge-of-envelope axis can spuriously fail.
            planned[axis] = start[axis] if abs(value-start[axis])<=.5/session.scales[axis] else float(value)
        for axis in planned:
            delta = planned[axis] - start[axis]
            if axis == 'DV' and abs(delta) > .5/session.scales[axis] and not self.allow_dv:
                raise ValueError('DV disabled')
            if abs(delta) > .5/session.scales[axis]:
                check_target(session.travel_limits, axis, planned[axis])
            normal=session.reference[axis]+SIGNS[axis]*session.scales[axis]*planned[axis]
            backlash=BACKLASH[axis] if SIGNS[axis]*delta>0 else 0
            if abs(delta)>.5/session.scales[axis] and not -(2**31)<=round(normal+backlash)<2**31:
                raise ValueError('Absolute target exceeds signed 32-bit motor count range')
        return planned

    def validate_axis_path(self, waypoints):
        """Preflight an entire absolute path without sending target packets."""
        if not self._lock.acquire(blocking=False): raise RuntimeError('Controller busy')
        try:
            s=self._require(); s.refresh()
            current=None
            for targets in waypoints: current=self._axis_plan(s,targets,current)
        except ValueError:raise
        except Exception as exc:
            if self._session is not None:
                try:self._session.invalidate(exc)
                finally:self._session.emergency_stop()
            raise
        finally: self._lock.release()

    def validate_piston_steps(self, steps):
        """Preflight every signed free-piston step, without sending targets."""
        if not self._lock.acquire(blocking=False):raise RuntimeError('Controller busy')
        try:
            s=self._require();self._require_zero_calibration(s)
            if not self.allow_piston:raise ValueError('Piston disabled')
            if s.fault:raise RuntimeError('Session fault: '+s.fault)
            s.refresh();self._piston_plan(s, steps)
        except ValueError:raise
        except Exception as exc:
            if self._session is not None:
                try:self._session.invalidate(exc)
                finally:self._session.emergency_stop()
            raise
        finally:self._lock.release()

    def _piston_plan(self, session, steps):
        normal=session.command_normal['PISTON']
        low,high=session.travel_limits['PISTON']
        current=(normal-session.reference['PISTON'])/session.scales['PISTON']
        if not low-1e-7<=current<=high+1e-7:
            raise ValueError('Current piston estimate is outside configured syringe travel; verify calibration')
        for step in steps:
            if isinstance(step,bool) or step not in (-100,-50,-20,-10,10,20,50,100):
                raise ValueError('Use signed 10/20/50/100 nL free steps')
            normal+=step*session.scales['PISTON']
            estimate=(normal-session.reference['PISTON'])/session.scales['PISTON']
            if not low-1e-7<=estimate<=high+1e-7:raise ValueError(f'Piston target exceeds configured {low:g}–{high:g} nL travel range')
            check_target(session.travel_limits, 'PISTON', estimate)
            raw=round(normal+(BACKLASH['PISTON'] if step>0 else 0))
            if not -(2**31)<=raw<2**31:raise ValueError('Piston raw target overflow')

    def plan_piston_to(self, position_nl):
        """Preflight captured steps toward a calibrated target, without motion.

        Stop short by <10 nL if the target is not reachable with captured units.
        Uses fractional commanded counts, not rounded display telemetry.
        """
        import math
        if isinstance(position_nl,bool) or not isinstance(position_nl,(int,float)) or not math.isfinite(position_nl):
            raise ValueError('Finite piston target required')
        if not self._lock.acquire(blocking=False):raise RuntimeError('Controller busy')
        try:
            s=self._require();self._require_zero_calibration(s)
            if not self.allow_piston:raise ValueError('Piston disabled')
            if s.fault:raise RuntimeError('Session fault: '+s.fault)
            check_target(s.travel_limits,'PISTON',position_nl)
            s.refresh()
            current=(s.command_normal['PISTON']-s.reference['PISTON'])/s.scales['PISTON']
            low,high=s.travel_limits['PISTON']
            if not low-1e-7<=current<=high+1e-7:
                raise ValueError('Current piston estimate is outside configured syringe travel; verify calibration')
            remaining=10*math.floor(abs(position_nl-current)/10+1e-9)
            sign=1 if position_nl>=current else -1
            steps=[]
            for size in (100,50,20,10):
                count,remaining=divmod(remaining,size)
                steps.extend([sign*size]*count)
            self._piston_plan(s,steps)
            return steps
        except ValueError:raise
        except Exception as exc:
            if self._session is not None:
                try:self._session.invalidate(exc)
                finally:self._session.emergency_stop()
            raise
        finally:self._lock.release()

    def move_axis_to(self, axis, position_mm):
        """Move to a calibrated absolute Axis position; no GUI text boxes."""
        return self.move_axes_to({str(axis).upper():position_mm})

    def move_axes_to(self, targets):
        """Preflight all axes, then sequential DV-retract/AP/ML/DV moves.

        This is not collision planning or a simultaneous path. Each API call
        owns all its legs; Stop cancels remaining legs without a recovery move.
        """
        if not self._lock.acquire(blocking=False): raise RuntimeError('Controller busy')
        try:
            s=self._require(); s.refresh()
            planned=self._axis_plan(s,targets)
            if self._stopping.is_set(): raise InterruptedError('Stop in progress')
            s.cancel.clear()
            current={a:(s.command_normal[a]-s.reference[a])/(SIGNS[a]*s.scales[a]) for a in planned}
            order=['AP','ML','DV']
            if planned['DV'] < current['DV']: order=['DV','AP','ML']
            for axis in order:
                delta=planned[axis]-(s.command_normal[axis]-s.reference[axis])/(SIGNS[axis]*s.scales[axis])
                if abs(delta) <= .5/s.scales[axis]: continue
                if s.cancel.is_set() or self._stopping.is_set(): raise InterruptedError('Stop requested')
                s.move(axis, 1 if delta>0 else -1,abs(delta))
            return dict(s.positions())
        except ValueError: raise
        except InterruptedError:
            if self._session is not None and self._session.simulated:
                self._session.cancel.clear()
            raise
        except Exception as exc:
            if self._session is not None:
                try:self._session.invalidate(exc)
                finally:self._session.emergency_stop()
            raise
        finally:self._lock.release()

    def live_position(self):
        """Motor-derived telemetry during motion; not a verified idle reference."""
        s=self._require()
        if s.fault:raise RuntimeError('Session fault: '+s.fault)
        try:readings=s.snapshot()
        except Exception:
            self.stop()
            raise
        states=dict(s.states)
        active=getattr(s,'active_axis',None)
        if active: states[active]=s.active_backlash
        p={a:(r.raw-states[a]-s.reference[a])/(SIGNS[a]*s.scales[a]) for a,r in readings.items()}
        return dict(axes_mm={a:p[a] for a in ('AP','ML','DV')},piston_nl_estimate=p['PISTON'],
                    raw_counts={a:r.raw for a,r in readings.items()},backlash_counts=states,
                    simulated=self.simulate,calibrated=s.absolute_calibration,
                    verified_idle=not s.busy and not any(r.moving for r in readings.values()))

    def moving_status(self):
        """Fresh controller motion flags; callable while a move runs in another thread.

        Reports motor/controller state, not physical displacement or drill RPM.
        Queries share the serial lock with movement polls; never open a second port.
        """
        s = self._require()
        readings = s.snapshot()
        flags = {a: v.moving for a, v in readings.items()}
        return dict(any_moving=any(flags.values()), channels=flags)

    def is_moving(self, channel=None):
        """Return any moving flag, or one AP/ML/DV/PISTON flag."""
        if channel is not None and str(channel).upper() not in AXES:
            raise ValueError('Unknown motion channel')
        status = self.moving_status()
        return status['any_moving'] if channel is None else status['channels'][str(channel).upper()]

    def _drill_state_locked(self, session, *, reject_auto_stopped=False):
        with session.io_lock:
            reply = session.transport.exchange(drill_query(), 14)
            if reject_auto_stopped:
                # Power code 02 means the spindle is reported stopped.  It is
                # only an Auto-Stop latch when the separate enable bit is set
                # and the active threshold is positive; code 02 with
                # threshold 0 is a normal stopped state in Monitoring mode.
                status = decode_drill_status(reply)
                if (status.power_code == 2 and status.auto_stop_enabled
                        and status.raw_auto_stop_threshold > 0):
                    error = RuntimeError('Drill reports Auto-Stop state 02; spindle start will not be retried')
                    error.above_stop_threshold = (
                        status.impedance_valid and status.raw_impedance > status.raw_auto_stop_threshold
                    )
                    raise error
                return status.powered
            return decode_drill(reply)

    def drill_state(self):
        """Reported drill power state; not proof of rotation or RPM."""
        if not self._lock.acquire(blocking=False): raise RuntimeError('Controller busy')
        try: return self._drill_state_locked(self._require())
        finally: self._lock.release()

    def try_read_drill_impedance(self):
        """Read the raw impedance level when the connected session is available."""
        status = self.try_read_drill_status()
        return status.raw_impedance if status is not None else None

    def try_read_drill_status(self):
        """Read idle drill status or request a fresh sample from the active move loop."""
        session = self._session
        if session is None or session.fault or self._stopping.is_set():
            return None
        if self._lock.locked():
            if not session.busy or session.cancel.is_set():
                return None
            session.drill_status_requested.set()
            cached = session.latest_drill_status
            if cached is not None and time.monotonic() - cached[0] <= .25:
                return cached[1]
            return None

        # Display reads only own the wire. Foreground operations can acquire
        # the API lock and serialise their first exchange behind this read.
        if not session.io_lock.acquire(blocking=False):
            return None
        try:
            if (self._session is not session or session.fault
                    or self._stopping.is_set() or self._lock.locked()):
                return None
            return session.sample_drill_status()
        finally:
            session.io_lock.release()

    def set_drill_auto_stop(self, enabled, *, raw_threshold=None):
        """Set Auto-Stop while idle, verifying an optional threshold before enabling."""
        mode_command = drill_auto_stop(enabled)
        settings = []
        if raw_threshold is not None:
            settings.append(('raw_auto_stop_threshold', raw_threshold,
                             drill_auto_stop_threshold(raw_threshold)))
        settings.append(('auto_stop_enabled', enabled, mode_command))
        if not self.allow_drill:
            raise ValueError('Drill Auto-Stop requires allow_drill=True')
        if not self._lock.acquire(blocking=False):
            raise RuntimeError('Controller busy')
        try:
            session = self._require()
            if self._stopping.is_set() or session.fault:
                raise RuntimeError('Controller is stopping or faulted')
            session.refresh()
            with session.io_lock:
                status = decode_drill_status(session.transport.exchange(drill_query(), 14))
                if status.powered:
                    raise RuntimeError('Turn the drill off before changing Auto-Stop')
                for field, expected, command in settings:
                    if getattr(status, field) == expected:
                        continue
                    if self._stopping.is_set():
                        raise InterruptedError('Stop requested')
                    session.latest_drill_status = None
                    self._log('DRILL_AUTO_STOP_REQUESTED', field=field, requested=expected)
                    try:
                        session.transport.write(command)
                        deadline = time.monotonic() + self.drill_state_timeout_seconds
                        while time.monotonic() < deadline:
                            if self._stopping.is_set():
                                raise InterruptedError('Stop requested')
                            status = decode_drill_status(session.transport.exchange(drill_query(), 14))
                            if getattr(status, field) == expected:
                                self._log('DRILL_AUTO_STOP_CONFIRMED', field=field, requested=expected)
                                break
                            time.sleep(.05)
                        else:
                            label = 'threshold' if field == 'raw_auto_stop_threshold' else 'enable state'
                            raise RuntimeError(
                                f'Auto-Stop {label} {expected} was not confirmed. '
                                f'Controller reports {getattr(status, field)}.'
                            )
                    except Exception as exc:
                        self._log('DRILL_AUTO_STOP_FAILED', field=field, requested=expected, error=str(exc))
                        raise
                return status
        finally:
            self._lock.release()

    def reset_drill_auto_stop(self, raw_threshold):
        """Restore the requested mode after Stop, with the spindle left off."""
        session = self._require()
        session.drill_reset_reported_stopped = False
        self.set_drill_auto_stop(False)
        status = self.set_drill_auto_stop(True, raw_threshold=raw_threshold)
        if status.powered or not status.auto_stop_enabled or status.raw_auto_stop_threshold != raw_threshold:
            raise RuntimeError('Drill OFF and restored Auto-Stop settings could not be verified')
        session.drill_reset_reported_stopped = (
            status.power_code == 2 and status.impedance_valid and status.raw_impedance > raw_threshold
        )
        return status

    def _set_drill(self, enabled):
        if enabled and not self.allow_drill: raise ValueError('Drill ON requires allow_drill=True')
        if not self._lock.acquire(blocking=False): raise RuntimeError('Controller busy; use stop() to cancel')
        try:
            s = self._require()
            self._log('DRILL_POWER_REQUESTED', enabled=enabled)
            if enabled:
                self._require_zero_calibration(s)
                if s.fault: raise RuntimeError('Session fault: ' + s.fault)
                s.refresh()
                if self._stopping.is_set(): raise InterruptedError('Stop in progress')
                status = s.sample_drill_status()
                if status.auto_stop_enabled and status.raw_auto_stop_threshold > 0:
                    threshold = status.raw_auto_stop_threshold
                    if status.impedance_valid and status.raw_impedance <= threshold:
                        reason = f'Impedance {status.raw_impedance} is at or below the active threshold of {threshold}.'
                    elif status.power_code == 2 and not (
                        s.drill_reset_reported_stopped and status.impedance_valid
                    ):
                        reason = 'The controller still reports Auto-Stop state 02.'
                    else:
                        reason = None
                    if reason is not None:
                        self._log('DRILL_START_BLOCKED_BY_AUTO_STOP', reason=reason,
                                  power_code=status.power_code, raw_threshold=threshold,
                                  raw_impedance=status.raw_impedance if status.impedance_valid else None)
                        raise DrillStartBlockedByAutoStop(reason)
                if self._stopping.is_set(): raise InterruptedError('Stop in progress')
            try:
                # The last reset can leave code 02 visible with the drill off.
                # Give one explicit start its confirmation window. Never
                # resend ON if that residual code persists or a start trips.
                residual_stop = enabled and s.drill_reset_reported_stopped
                s.drill_reset_reported_stopped = False
                last_reported_state = None
                last_query_error = None
                attempts_completed = 0
                for attempt in range(self.drill_state_retries + 1):
                    s.latest_drill_status = None
                    attempts_completed = attempt + 1
                    self._log('DRILL_POWER_ATTEMPT', enabled=enabled,
                              attempt=attempt + 1, max_attempts=self.drill_state_retries + 1)
                    with s.io_lock: s.transport.write(drill_power(enabled))
                    deadline = time.monotonic() + self.drill_state_timeout_seconds
                    while time.monotonic() < deadline:
                        if self._stopping.is_set() and enabled: raise InterruptedError('Stop requested')
                        try:
                            last_reported_state = self._drill_state_locked(s, reject_auto_stopped=enabled)
                            last_query_error = None
                        except Exception as query_exc:
                            if residual_stop and getattr(query_exc, 'above_stop_threshold', False):
                                last_query_error = str(query_exc)
                                time.sleep(.1)
                                continue
                            last_query_error = str(query_exc)
                            last_reported_state = None
                            raise
                        if last_reported_state == enabled:
                            self._log('DRILL_POWER_CONFIRMED', enabled=enabled,
                                      attempt=attempt + 1)
                            return enabled
                        time.sleep(.1)
                    if residual_stop:
                        if last_query_error:
                            raise RuntimeError(last_query_error)
                        break
                    if attempt < self.drill_state_retries:
                        self._log('DRILL_POWER_RETRY', enabled=enabled,
                                  attempt=attempt + 1, next_attempt=attempt + 2)
                raise RuntimeError(
                    f'Drill power state did not match requested {"ON" if enabled else "OFF"} '
                    f'after {self.drill_state_retries + 1} attempts'
                )
            except Exception as exc:
                auto_stop_latched = 'Auto-Stop state 02' in str(exc)
                if last_query_error is not None:
                    failure_subcriteria = ['drill_state_query_failed']
                elif last_reported_state is None:
                    failure_subcriteria = ['drill_state_not_observed']
                elif last_reported_state != enabled:
                    failure_subcriteria = ['reported_power_state_did_not_match_request']
                else:
                    failure_subcriteria = ['drill_state_confirmation_window_not_completed']
                try: self._log('DRILL_POWER_FAILED', enabled=enabled,
                               error_type=type(exc).__name__, error=str(exc),
                               failure_subcriteria=failure_subcriteria,
                               requested_state=enabled,
                               last_reported_state=last_reported_state,
                               last_query_error=last_query_error,
                               attempts_completed=attempts_completed)
                except Exception: pass
                # Always issue OFF and stop; only a later exact idle-state check may
                # restore axis calibration after this drill-only fault.
                try:
                    with s.io_lock: s.transport.write(drill_power(False))
                except Exception as off_exc:
                    try: self._log('DRILL_OFF_FAILSAFE_WRITE_FAILED', error=str(off_exc))
                    except Exception: pass
                try:
                    s.emergency_stop()
                except Exception as stop_exc:
                    s.invalidate(stop_exc)
                    raise
                # State 02 is a reported, recoverable Auto-Stop latch. The
                # failsafe OFF/Stop writes above have already completed; do
                # not invalidate calibrated axis state or force a USB fault
                # merely because a subsequent spindle start was refused.
                if auto_stop_latched:
                    self._log('DRILL_AUTO_STOP_LATCHED', requested_state=enabled,
                              recovery_required=True, error=str(exc))
                else:
                    s.invalidate(exc, scope='drill_power')
                raise
        finally: self._lock.release()

    def drill_on(self):
        return self._set_drill(True)

    def drill_off(self):
        return self._set_drill(False)

    def _stop_locked(self, session):
        try:
            session.stopped()
        except Exception as exc:
            try: session.invalidate(exc)
            except Exception: pass
            raise
        try:
            deadline = time.monotonic() + 3
            while self._drill_state_locked(session):
                if time.monotonic() >= deadline: raise RuntimeError('Drill OFF not confirmed after Stop')
                time.sleep(.1)
        except Exception as exc:
            # Axis Stop writes completed above. If this is a follow-up drill
            # status failure after an already isolated drill fault, retain that
            # scope for the guarded next-connection recovery check.
            scope = 'drill_power' if session.invalidation_scope == 'drill_power' else None
            try: session.invalidate(exc, scope=scope)
            except Exception: pass
            raise

    def stop(self):
        """Cancel from another thread; send Stop once the current exchange exits.

        Best effort software Stop, not a hardware emergency stop.
        """
        s = self._require()
        self._stopping.set()
        s.cancel.set()
        try:
            with self._lock:
                self._stop_locked(s)
        finally: self._stopping.clear()

    def close(self):
        s = self._session
        if s is None: return
        try: self._log('API_DISCONNECT_REQUESTED', mode='simulation' if self.simulate else 'live')
        except Exception: pass
        self._stopping.set()
        s.cancel.set()
        with self._lock:
            try: self._stop_locked(s)
            finally:
                try: s.close()
                finally:
                    self._session = None
                    self._stopping.clear()
                    try: self._log('API_DISCONNECTED', mode='simulation' if self.simulate else 'live')
                    except Exception: pass

    def __enter__(self):
        self._require()
        return self

    def __exit__(self, *exc):
        self.close()
