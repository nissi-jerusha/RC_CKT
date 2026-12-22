# RC_CKT

LTspice RC circuit automation script (`R_val=1k`, `C_val=1u`, `V_val=5`, `PULSE(0 5 0 1n 1n 10m 40m 1)`) running transient (`.tran 0 20m 0 1u`) and AC (`.ac dec 100 1 1Meg`) analyses via `spicelib`, exporting formatted Excel reports, and generating the 3 Python Matplotlib waveform plots below.

## Python Simulation Waveforms

### Transient Response
![Transient Response](assets/transient_response.png)

### Voltage Drop: V(IN) - V(V_OUT)
![Voltage Drop](assets/voltage_drop.png)

### AC Analysis (Bode Plot)
![AC Analysis](assets/ac_analysis.png)

## Files
- `rc_full_automation.py` — Runs LTspice, exports both Excel workbooks, saves the 3 PNG waveforms to `assets/`, and opens the Matplotlib windows (pass `--no-plot` to skip interactive windows).
- `RC_Simulation_Report.xlsx` — 3-sheet summary report (`Summary_Measurements`, `Transient_Data`, `AC_Bode_Data`).
- `RC_RC_Circuit_Complete_Report.xlsx` — 6-sheet complete report with embedded chart (`Executive_Summary`, `Key_Points_and_Drop`, `Measurements_and_Commands`, `Transient_Data`, `AC_Bode_Data`, `Python_Script_Ref`).
