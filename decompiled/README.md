# StereoDrive decompilation

This folder archives the Ghidra output generated during the StereoDrive USB
protocol and impedance investigation. It includes the analysed routines and
their cross-references from `StereoDrive.exe`, `MMC.dll`, `SIOL.dll` and
`VStx.dll`. The dumps are selected decompilations from that investigation.
They are pseudocode, with types and names inferred by Ghidra. Addresses refer
to the bundled binaries under [neurostar/Bin](../neurostar/Bin).

For the impedance display, start with [exe.txt](impedance/exe.txt) for the UI
writer at `00535120` and [decode.txt](impedance/decode.txt) for the driver reply
handler at `1005fc60`. The companion dumps in that folder trace the cached
value between the driver and the UI. Older traces record exploratory leads.
