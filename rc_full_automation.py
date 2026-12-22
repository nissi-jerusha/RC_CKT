"""LTspice RC circuit simulation, analysis, Excel reporting, and plotting.

Runs transient (.tran 0 20m 0 1u) and AC (.ac dec 100 1 1Meg) analyses on Draft1.asc
for R_val=1k and C_val=1u, computes V(IN) - V(V_OUT), exports RC_Simulation_Report.xlsx,
and displays three Matplotlib windows (Transient Response, Voltage Drop, AC Analysis).
"""

from __future__ import annotations

import argparse
import inspect
import math
import re
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import openpyxl
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from spicelib import AscEditor, RawRead, SimRunner, SpiceEditor
from spicelib.simulators.ltspice_simulator import LTspice

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
ASC_FILE = Path(r"C:\Users\nissijerusha\Downloads\Draft1.asc")
SCRIPT_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = SCRIPT_DIR / "sim_output"
ASSETS_DIR = SCRIPT_DIR / "assets"
REPORT_FILE = SCRIPT_DIR / "RC_Simulation_Report.xlsx"
COMPLETE_REPORT_FILE = SCRIPT_DIR / "RC_RC_Circuit_Complete_Report.xlsx"

R_VAL = "1k"
C_VAL = "1u"
V_VAL = "5"

TRAN_DIRECTIVE = ".tran 0 20m 0 1u"
AC_DIRECTIVE = ".ac dec 100 1 1Meg"

TRAN_MEAS_LINES = (
    ".meas TRAN v_max MAX V(V_OUT)",
    ".meas TRAN t_tau WHEN V(V_OUT)=0.6321*V_val RISE=1",
    ".meas TRAN t_rise TRIG V(V_OUT)=0.1*V_val RISE=1 TARG V(V_OUT)=0.9*V_val RISE=1",
    ".meas TRAN v_drop_max MAX V(IN)-V(V_OUT)",
)
AC_MEAS_LINES = (
    ".meas AC fc_3db WHEN mag(V(V_OUT)/V(IN))=1/sqrt(2) FALL=1",
    ".meas AC phase_fc FIND ph(V(V_OUT)/V(IN)) AT fc_3db",
)

EXCEL_MAX_DATA_ROWS = 1_048_000

_SPICE_SUFFIXES = {
    "t": 1e12,
    "g": 1e9,
    "meg": 1e6,
    "k": 1e3,
    "m": 1e-3,
    "u": 1e-6,
    "µ": 1e-6,
    "n": 1e-9,
    "p": 1e-12,
    "f": 1e-15,
}


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def parse_spice_value(value_str: str) -> float:
    """Parse a SPICE engineering-notation value (e.g., '1k', '1u', '1Meg') to float."""
    cleaned = value_str.strip()
    match = re.fullmatch(
        r"([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)\s*(meg|[tgkmunpfµ])?",
        cleaned,
        flags=re.IGNORECASE,
    )
    if not match:
        raise ValueError(f"Could not parse SPICE numeric value: {value_str!r}")
    mantissa = float(match.group(1))
    suffix = (match.group(2) or "").lower()
    return mantissa * _SPICE_SUFFIXES.get(suffix, 1.0)


def get_trace_wave(raw: RawRead, trace_name: str, step: int = 0) -> np.ndarray:
    """Fetch a trace waveform from a RawRead object with case-insensitive lookup."""
    trace_names = raw.get_trace_names()
    lookup = {name.lower(): name for name in trace_names}
    key = trace_name.lower()
    if key not in lookup:
        raise KeyError(
            f"Trace {trace_name!r} not found in RAW file. Available traces: {trace_names}"
        )
    return np.asarray(raw.get_trace(lookup[key]).get_wave(step))


def get_axis_wave(raw: RawRead, trace_name: str, step: int = 0) -> np.ndarray:
    """Return the sweep axis ('time' or 'frequency') with trace fallback for spicelib 1.6.4."""
    try:
        if getattr(raw, "has_axis", False):
            return np.real(np.asarray(raw.get_axis(step)))
    except RuntimeError:
        pass
    return np.real(get_trace_wave(raw, trace_name, step))


def configure_rc_values(editor: AscEditor, r_val: str, c_val: str, v_val: str) -> None:
    """Set R_val, C_val, and V_val parameters and update literal R1/C1 values if unparameterized."""
    editor.set_parameter("R_val", r_val)
    editor.set_parameter("C_val", c_val)
    editor.set_parameter("V_val", v_val)

    # If R1 or C1 do not reference {R_val}/{C_val}, set them directly as well.
    for ref, param_name, param_val in (
        ("R1", "r_val", r_val),
        ("C1", "c_val", c_val),
    ):
        try:
            current_val = str(editor.get_component_value(ref))
            if f"{{{param_name}}}" not in current_val.lower():
                editor.set_component_value(ref, param_val)
        except Exception:
            # Schematic may use different component names driven by .param R_val/C_val.
            pass


def ensure_ac_excitation(editor: AscEditor) -> None:
    """Ensure the primary input voltage source has an AC amplitude for .ac analysis."""
    try:
        v_names = editor.get_components("V")
    except Exception:
        return

    if not v_names:
        return

    src = "V1" if "V1" in v_names else v_names[0]
    try:
        val = str(editor.get_component_value(src)).strip()
    except Exception:
        return

    if not re.search(r"\bac\b", val, flags=re.IGNORECASE):
        editor.set_component_value(src, f"{val} AC 1")


def clear_analysis_directives(editor: SpiceEditor) -> None:
    """Remove existing .tran, .ac, and .meas directives before adding replacements."""
    for pattern in (
        r"(?i)^\s*\.tran\b.*",
        r"(?i)^\s*\.ac\b.*",
        r"(?i)^\s*\.meas\b.*",
    ):
        try:
            editor.remove_Xinstruction(pattern)
        except Exception:
            pass


def run_simulation(
    runner: SimRunner,
    asc_file: Path,
    directive: str,
    run_netlist_name: str,
    meas_lines: tuple[str, ...] = (),
    *,
    is_ac: bool = False,
) -> tuple[Path, Path]:
    """Edit a working .asc copy, convert via LTspice.create_netlist(), and run via SpiceEditor.

    In spicelib 1.6.4, AscEditor.save_netlist() raises ValueError for .net/.cir paths,
    so we save a working .asc copy with save_as(), generate a .net file using
    LTspice.create_netlist(), modify directives with SpiceEditor, and pass that to SimRunner.
    """
    run_stem = Path(run_netlist_name).stem
    asc_copy_path = OUTPUT_DIR / f"{run_stem}_work.asc"

    # 1. Edit schematic parameters on a copy and save as .asc (never save_netlist() to .net).
    asc_editor = AscEditor(str(asc_file))
    configure_rc_values(asc_editor, R_VAL, C_VAL, V_VAL)
    if is_ac:
        ensure_ac_excitation(asc_editor)
    asc_editor.save_as(asc_copy_path)

    # 2. Convert the working .asc copy to a .net file using LTspice.create_netlist().
    generated_net_path = LTspice.create_netlist(asc_copy_path, cwd=OUTPUT_DIR)
    if generated_net_path is None or not Path(generated_net_path).exists():
        raise RuntimeError(f"LTspice.create_netlist() failed for {asc_copy_path}")

    # 3. Load the generated .net file with SpiceEditor and replace directives / .meas lines.
    net_editor = SpiceEditor(str(generated_net_path))
    clear_analysis_directives(net_editor)
    net_editor.add_instructions(
        "; Automated by rc_full_automation.py",
        directive,
        *meas_lines,
    )

    raw_path, log_path = runner.run_now(net_editor, run_filename=run_netlist_name)
    if raw_path is None or not Path(raw_path).exists():
        log_hint = f" Check log: {log_path}" if log_path else ""
        raise RuntimeError(
            f"LTspice did not produce a RAW file for {directive!r}.{log_hint}"
        )
    return Path(raw_path), Path(log_path) if log_path else Path()


def estimate_cutoff_freq(freq_hz: np.ndarray, mag_db: np.ndarray) -> tuple[float, float]:
    """Find the -3 dB cutoff frequency relative to low-frequency passband gain."""
    ref_gain_db = float(mag_db[0])
    target_db = ref_gain_db - 3.0
    crossings = np.where((mag_db[:-1] >= target_db) & (mag_db[1:] <= target_db))[0]
    if len(crossings) == 0:
        return math.nan, target_db

    idx = int(crossings[0])
    f1, f2 = float(freq_hz[idx]), float(freq_hz[idx + 1])
    g1, g2 = float(mag_db[idx]), float(mag_db[idx + 1])
    if g2 == g1:
        return f1, target_db

    # Linear interpolation in log10(frequency) space.
    frac = (target_db - g1) / (g2 - g1)
    log_fc = math.log10(f1) + frac * (math.log10(f2) - math.log10(f1))
    return 10.0**log_fc, target_db


def estimate_rise_time_63pct(time_s: np.ndarray, v_out: np.ndarray) -> float:
    """Estimate first rising crossing to 63.2% of the output swing (1*tau)."""
    v_min = float(np.min(v_out))
    v_max = float(np.max(v_out))
    swing = v_max - v_min
    if swing <= 1e-12:
        return math.nan

    target_v = v_min + (1.0 - math.exp(-1.0)) * swing
    crossings = np.where((v_out[:-1] < target_v) & (v_out[1:] >= target_v))[0]
    if len(crossings) == 0:
        return math.nan

    idx = int(crossings[0])
    t1, t2 = float(time_s[idx]), float(time_s[idx + 1])
    y1, y2 = float(v_out[idx]), float(v_out[idx + 1])
    if y2 == y1:
        return t1
    return t1 + (target_v - y1) / (y2 - y1) * (t2 - t1)


def decimate_if_needed(df: pd.DataFrame, sheet_name: str) -> pd.DataFrame:
    """Ensure DataFrame fits within Excel's row limit."""
    if len(df) <= EXCEL_MAX_DATA_ROWS:
        return df
    step = math.ceil(len(df) / EXCEL_MAX_DATA_ROWS)
    print(
        f"Warning: {sheet_name} has {len(df):,} rows (exceeds Excel limit). "
        f"Subsampling every {step}th row."
    )
    return df.iloc[::step].reset_index(drop=True)


def style_excel_report(report_path: Path, col_formats: dict[str, dict[int, str]]) -> None:
    """Apply clean header styling, borders, number formats, and column widths."""
    wb = openpyxl.load_workbook(report_path)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    header_align = Alignment(horizontal="center", vertical="center")
    thin_side = Side(style="thin", color="D9D9D9")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ws.freeze_panes = "A2"
        ws.row_dimensions[1].height = 24

        max_col = ws.max_column
        max_row = ws.max_row

        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_align
            cell.border = cell_border

        # Apply number formatting to data rows.
        sheet_fmts = col_formats.get(sheet_name, {})
        for col_idx, num_fmt in sheet_fmts.items():
            if col_idx <= max_col:
                for row_idx in range(2, max_row + 1):
                    ws.cell(row=row_idx, column=col_idx).number_format = num_fmt

        # Light zebra striping on Summary_Measurements for readability.
        if sheet_name == "Summary_Measurements":
            for row_idx in range(2, max_row + 1):
                for col_idx in range(1, max_col + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    cell.border = cell_border
                    if row_idx % 2 == 1:
                        cell.fill = zebra_fill

        # Auto-fit column widths (sample up to first 200 rows for speed).
        sample_rows = min(max_row, 200)
        for col_idx in range(1, max_col + 1):
            max_len = 0
            for row_idx in range(1, sample_rows + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 14), 48)

    wb.save(report_path)


def read_text_auto(path: Path) -> str:
    """Read text file as UTF-8, falling back to Latin-1 if needed."""
    if not path or not path.exists():
        return ""
    raw_bytes = path.read_bytes()
    try:
        return raw_bytes.decode("utf-8")
    except UnicodeDecodeError:
        return raw_bytes.decode("latin-1", errors="replace")


def read_v1_source_spec(asc_file: Path) -> str:
    """Extract the exact V1 SYMATTR Value line from Draft1.asc."""
    text = read_text_auto(asc_file)
    lines = text.splitlines()
    in_v1 = False
    for line in lines:
        stripped = line.strip()
        if stripped.upper().startswith("SYMATTR INSTNAME "):
            inst = stripped.split(None, 2)[2].strip()
            in_v1 = inst.upper() == "V1"
        elif in_v1 and stripped.upper().startswith("SYMATTR VALUE "):
            return stripped.split(None, 2)[2].strip()
    return "Not recorded in log"


def read_netlist_line(net_path: Path, prefix: str) -> str:
    """Return the first line in a .net file matching the directive prefix."""
    text = read_text_auto(net_path)
    target = prefix.lower()
    for line in text.splitlines():
        stripped = line.strip()
        if stripped.lower().startswith(target):
            return stripped
    return "Not recorded in log"


def parse_meas_log(log_path: Path) -> dict[str, str]:
    """Parse LTspice .meas result lines from a .log file without altering values."""
    text = read_text_auto(log_path)
    if not text:
        return {}

    results: dict[str, str] = {}
    in_results = False
    skip_keys = {
        "circuit",
        "solver",
        "tnom",
        "temp",
        "method",
        "maximum",
        "total",
        "start",
        "files",
        "date",
    }
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.lower().startswith("files loaded"):
            in_results = True
            continue
        if not in_results:
            continue
        if stripped.lower().endswith(".net") or stripped.lower().endswith(".cir"):
            continue
        match = re.match(r"^([A-Za-z_][A-Za-z0-9_]*)\s*[:=]", stripped)
        if match:
            key = match.group(1).lower()
            if key not in skip_keys:
                results[key] = stripped
    return results


def _extract_meas_float(meas_line: str) -> float | None:
    """Extract the primary numeric value from an LTspice .meas result line."""
    if not meas_line or meas_line == "Not recorded in log":
        return None
    at_match = re.search(r"\bAT\s+([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)", meas_line, re.I)
    if at_match:
        return float(at_match.group(1))
    eq_match = re.search(r"=\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)", meas_line)
    if eq_match:
        return float(eq_match.group(1))
    return None


def _style_header_row(ws, row_idx: int, max_col: int, header_fill, header_font, header_align, border) -> None:
    ws.row_dimensions[row_idx].height = 26
    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = border


def _autofit_columns(ws, max_col: int, min_width: int = 14, max_width: int = 52, sample_rows: int = 200) -> None:
    last_row = min(ws.max_row, sample_rows)
    for col_idx in range(1, max_col + 1):
        best = 0
        for row_idx in range(1, last_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                first_line_len = max((len(part) for part in str(val).splitlines()), default=0)
                best = max(best, first_line_len)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(
            max(best + 4, min_width), max_width
        )


def build_final_excel_report(
    *,
    report_path: Path,
    asc_file: Path,
    tran_net_path: Path,
    ac_net_path: Path,
    tran_log_path: Path,
    ac_log_path: Path,
    r_ohms: float,
    c_farads: float,
    tau_theo_s: float,
    fc_theo_hz: float,
    tau_sim_s: float,
    fc_sim_hz: float,
    target_3db: float,
    phase_at_fc_deg: float,
    rolloff_db_per_dec: float,
    time_s: np.ndarray,
    time_ms: np.ndarray,
    v_in: np.ndarray,
    v_out: np.ndarray,
    v_drop: np.ndarray,
    freq_hz: np.ndarray,
    v_in_ac_mag: np.ndarray,
    v_out_ac_mag: np.ndarray,
    v_drop_ac_mag: np.ndarray,
    mag_ratio: np.ndarray,
    mag_db: np.ndarray,
    phase_deg: np.ndarray,
    v_drop_ac_db: np.ndarray,
    v_drop_ac_phase_deg: np.ndarray,
) -> Path:
    """Build RC_RC_Circuit_Complete_Report.xlsx using only verified run outputs."""
    v1_spec = read_v1_source_spec(asc_file)
    param_line_tran = read_netlist_line(tran_net_path, ".param")
    tran_cmd_line = read_netlist_line(tran_net_path, ".tran")
    ac_cmd_line = read_netlist_line(ac_net_path, ".ac")
    ac_v1_line = read_netlist_line(ac_net_path, "V1 ")

    tran_meas = parse_meas_log(tran_log_path)
    ac_meas = parse_meas_log(ac_log_path)
    not_recorded = "Not recorded in log"

    t_tau_log_s = _extract_meas_float(tran_meas.get("t_tau", ""))
    t_rise_log_s = _extract_meas_float(tran_meas.get("t_rise", ""))
    v_max_log = _extract_meas_float(tran_meas.get("v_max", ""))
    v_drop_max_log = _extract_meas_float(tran_meas.get("v_drop_max", ""))
    fc_3db_log_hz = _extract_meas_float(ac_meas.get("fc_3db", ""))

    idx_drop_max = int(np.argmax(v_drop))
    idx_drop_min = int(np.argmin(v_drop))
    idx_tau = int(np.argmin(np.abs(time_s - tau_theo_s)))
    idx_pre_10ms = int(np.argmin(np.abs(time_s - 0.010)))
    # Ensure pre-edge sample reflects the high state just before falling edge if ties exist.
    candidates_10ms = np.where((time_s >= 0.009999) & (time_s <= 0.010002))[0]
    if len(candidates_10ms) > 0:
        high_cands = candidates_10ms[v_in[candidates_10ms] >= 0.5 * float(np.max(v_in))]
        if len(high_cands) > 0:
            idx_pre_10ms = int(high_cands[-1])

    wb = openpyxl.Workbook()

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    title_fill = PatternFill(start_color="0F2C4C", end_color="0F2C4C", fill_type="solid")
    section_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
    zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
    note_fill = PatternFill(start_color="FFF8E7", end_color="FFF8E7", fill_type="solid")

    title_font = Font(color="FFFFFF", bold=True, size=13)
    header_font = Font(color="FFFFFF", bold=True, size=10)
    section_font = Font(color="1F4E78", bold=True, size=10)
    body_font = Font(color="000000", size=10)
    code_font = Font(name="Consolas", size=9, color="111111")

    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_wrap = Alignment(horizontal="left", vertical="center", wrap_text=True)
    top_left_wrap = Alignment(horizontal="left", vertical="top", wrap_text=True)
    thin_side = Side(style="thin", color="D9D9D9")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # ------------------------------------------------------------------
    # Sheet 1: Executive_Summary
    # ------------------------------------------------------------------
    ws_exec = wb.active
    ws_exec.title = "Executive_Summary"
    ws_exec.merge_cells("A1:D1")
    title_cell = ws_exec["A1"]
    title_cell.value = "RC Circuit Automated Simulation — Executive Summary"
    title_cell.fill = title_fill
    title_cell.font = title_font
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_exec.row_dimensions[1].height = 30

    exec_headers = ["Section", "Parameter / Metric", "Value", "Unit / Notes"]
    ws_exec.append(exec_headers)
    _style_header_row(ws_exec, 2, 4, header_fill, header_font, header_align, border)

    exec_rows = [
        ("Circuit Parameters", "Source Schematic (ASC_FILE)", str(asc_file), "Original LTspice schematic"),
        ("Circuit Parameters", "R_val", R_VAL, f"{r_ohms:g} ohm"),
        ("Circuit Parameters", "C_val", C_VAL, f"{c_farads:g} F"),
        ("Circuit Parameters", "V_val", V_VAL, "V (.param in Draft1.asc)"),
        ("Circuit Parameters", "V1 Source Definition (Transient)", v1_spec, "Read directly from Draft1.asc"),
        ("Circuit Parameters", "V1 Source Definition (AC)", ac_v1_line, "AC 1 appended in working copy for .ac sweep"),
        ("Circuit Parameters", "Transient Directive", tran_cmd_line, "From rc_transient.net"),
        ("Circuit Parameters", "AC Directive", ac_cmd_line, "From rc_ac.net"),
        ("Time Constant & Rise", "Theoretical Time Constant (tau = R*C)", tau_theo_s * 1e3, "ms"),
        ("Time Constant & Rise", "Simulated tau (.meas t_tau)", t_tau_log_s * 1e3 if t_tau_log_s is not None else not_recorded, "ms — WHEN V(V_OUT)=0.6321*V_val RISE=1"),
        ("Time Constant & Rise", "Simulated 63.2% Crossing (Python)", tau_sim_s * 1e3 if not math.isnan(tau_sim_s) else not_recorded, "ms — linear interpolation on waveform"),
        ("Time Constant & Rise", "10%-90% Rise Time (.meas t_rise)", t_rise_log_s * 1e3 if t_rise_log_s is not None else not_recorded, "ms — ideal 1st-order RC: 2.1972 ms"),
        ("Frequency Response", "Theoretical Cutoff Frequency (fc)", fc_theo_hz, "Hz — 1 / (2*pi*R*C)"),
        ("Frequency Response", "Simulated fc (.meas fc_3db)", fc_3db_log_hz if fc_3db_log_hz is not None else not_recorded, "Hz — mag(V(V_OUT)/V(IN))=1/sqrt(2)"),
        ("Frequency Response", "Simulated -3 dB fc (Python)", fc_sim_hz if not math.isnan(fc_sim_hz) else not_recorded, f"Hz — crossing at {target_3db:.4f} dB (ref: mag_db[0])"),
        ("Frequency Response", "Phase at Simulated fc (np.angle)", phase_at_fc_deg if not math.isnan(phase_at_fc_deg) else not_recorded, "deg — ideal 1st-order RC: -45.00 deg"),
        ("Frequency Response", "AC Gain at Start Frequency", float(mag_db[0]), f"dB at {float(freq_hz[0]):g} Hz"),
        ("Frequency Response", "AC Gain at Stop Frequency", float(mag_db[-1]), f"dB at {float(freq_hz[-1]):g} Hz"),
        ("Frequency Response", "High-Freq Roll-Off Slope", rolloff_db_per_dec if not math.isnan(rolloff_db_per_dec) else not_recorded, "dB/dec — ideal 1st-order RC: -20.00 dB/dec"),
        ("Peak Callouts", "V(IN) Min / Max", f"{float(np.min(v_in)):.6f} / {float(np.max(v_in)):.6f}", "V (transient waveform)"),
        ("Peak Callouts", "V(V_OUT) Max (.meas v_max)", v_max_log if v_max_log is not None else not_recorded, "V — from rc_transient.log"),
        ("Peak Callouts", "V(V_OUT) Max (waveform)", float(np.max(v_out)), f"V at t = {float(time_ms[int(np.argmax(v_out))]):.6f} ms"),
        ("Peak Callouts", "V(V_OUT) Final (t = 20 ms)", float(v_out[-1]), f"V at t = {float(time_ms[-1]):.6f} ms"),
        ("Peak Callouts", "Peak +Voltage Drop (.meas v_drop_max)", v_drop_max_log if v_drop_max_log is not None else not_recorded, "V — from rc_transient.log"),
        ("Peak Callouts", "Peak +Voltage Drop (waveform)", float(v_drop[idx_drop_max]), f"V at t = {float(time_ms[idx_drop_max]):.6f} ms"),
        ("Peak Callouts", "Peak -Voltage Drop (waveform)", float(v_drop[idx_drop_min]), f"V at t = {float(time_ms[idx_drop_min]):.6f} ms (10 ms falling edge)"),
        ("Dataset Counts", "Transient Samples", int(len(time_s)), "Full series stored on Transient_Data"),
        ("Dataset Counts", "AC Frequency Points", int(len(freq_hz)), "Full sweep stored on AC_Bode_Data"),
        ("Verification Notes", "LTspice 26.1.1 .meas AC phase_fc", ac_meas.get("phase_fc", not_recorded), "Exact string from rc_ac.log"),
        (
            "Verification Notes",
            "Phase Formatting Note (LTspice vs Python)",
            "Use np.angle(h_ac, deg=True)",
            "LTspice 26.1.1 formats .meas AC ph(...) in complex polar form (dB,angle) of the raw phase scalar "
            "(e.g., 20*log10(45) ≈ 33.06 dB, 180° for negative -45°). AC_Bode_Data and plots compute true phase directly via np.angle(h_ac, deg=True).",
        ),
        ("Output Files", "Summary Workbook", str(REPORT_FILE), "3-sheet report (Summary_Measurements, Transient_Data, AC_Bode_Data)"),
        ("Output Files", "Complete Workbook", str(report_path), "This 6-sheet workbook with embedded chart"),
        ("Output Files", "Transient / AC Logs", f"{tran_log_path} | {ac_log_path}", "Source logs verified by this report"),
    ]

    for row_i, row_vals in enumerate(exec_rows, start=3):
        ws_exec.append(list(row_vals))
        section_name = row_vals[0]
        is_note = section_name == "Verification Notes"
        for col_i in range(1, 5):
            cell = ws_exec.cell(row=row_i, column=col_i)
            cell.border = border
            cell.font = section_font if col_i == 1 else body_font
            cell.alignment = left_wrap
            if is_note:
                cell.fill = note_fill
            elif row_i % 2 == 0:
                cell.fill = zebra_fill
        if isinstance(ws_exec.cell(row=row_i, column=3).value, float):
            ws_exec.cell(row=row_i, column=3).number_format = "0.0000"
        elif isinstance(ws_exec.cell(row=row_i, column=3).value, int):
            ws_exec.cell(row=row_i, column=3).number_format = "#,##0"
        ws_exec.row_dimensions[row_i].height = 38 if (is_note and row_vals[1].startswith("Phase Formatting")) else 21

    ws_exec.freeze_panes = "A3"
    ws_exec.auto_filter.ref = f"A2:D{ws_exec.max_row}"
    ws_exec.column_dimensions["A"].width = 22
    ws_exec.column_dimensions["B"].width = 38
    ws_exec.column_dimensions["C"].width = 36
    ws_exec.column_dimensions["D"].width = 62

    # ------------------------------------------------------------------
    # Sheet 2: Key_Points_and_Drop (with embedded openpyxl LineChart)
    # ------------------------------------------------------------------
    ws_kp = wb.create_sheet("Key_Points_and_Drop")
    kp_headers = [
        "Point Label",
        "Time (s)",
        "Time (ms)",
        "V(IN) (V)",
        "V(V_OUT) (V)",
        "Voltage Drop = V(IN) - V(V_OUT) (V)",
        "Source / Selection Basis",
    ]
    ws_kp.append(kp_headers)
    _style_header_row(ws_kp, 1, len(kp_headers), header_fill, header_font, header_align, border)

    kp_indices = [
        ("t = 0 ms (Start)", 0, "Sample index 0 (initial condition)"),
        ("Peak +Voltage Drop", idx_drop_max, f"argmax(V(IN) - V(V_OUT)) at {float(time_ms[idx_drop_max]):.6f} ms"),
        ("t = tau (1.00 ms)", idx_tau, f"Nearest sample to tau = {tau_theo_s * 1e3:.4f} ms"),
        ("t = 10.0 ms (Pre-edge / Peak V_OUT)", idx_pre_10ms, "Last high sample before 10 ms falling edge"),
        ("t = 10.0 ms (Peak -Voltage Drop)", idx_drop_min, f"argmin(V(IN) - V(V_OUT)) at {float(time_ms[idx_drop_min]):.6f} ms"),
        ("t = 20.0 ms (End / Steady-State)", len(time_s) - 1, "Final sample of 20 ms transient window"),
    ]
    for r_idx, (label, s_idx, basis) in enumerate(kp_indices, start=2):
        row = [
            label,
            float(time_s[s_idx]),
            float(time_ms[s_idx]),
            float(v_in[s_idx]),
            float(v_out[s_idx]),
            float(v_drop[s_idx]),
            basis,
        ]
        ws_kp.append(row)
        for c_idx in range(1, len(kp_headers) + 1):
            cell = ws_kp.cell(row=r_idx, column=c_idx)
            cell.border = border
            cell.font = body_font
            cell.alignment = left_wrap if c_idx in (1, 7) else Alignment(horizontal="right", vertical="center")
            if r_idx % 2 == 1:
                cell.fill = zebra_fill
        ws_kp.cell(row=r_idx, column=2).number_format = "0.000000E+00"
        ws_kp.cell(row=r_idx, column=3).number_format = "0.000000"
        ws_kp.cell(row=r_idx, column=4).number_format = "0.000000"
        ws_kp.cell(row=r_idx, column=5).number_format = "0.000000"
        ws_kp.cell(row=r_idx, column=6).number_format = "0.000000"
        ws_kp.row_dimensions[r_idx].height = 22

    last_kp_row = ws_kp.max_row
    ws_kp.freeze_panes = "A2"
    ws_kp.auto_filter.ref = f"A1:G{last_kp_row}"
    _autofit_columns(ws_kp, len(kp_headers), min_width=16, max_width=46)

    # Embedded LineChart on Key_Points_and_Drop for V(IN), V(V_OUT), Voltage Drop
    chart = LineChart()
    chart.title = "Key Points: V(IN), V(V_OUT), and Voltage Drop"
    chart.style = 2
    chart.y_axis.title = "Voltage (V)"
    chart.x_axis.title = "Key Simulation Point"
    chart.y_axis.majorGridlines = openpyxl.chart.axis.ChartLines()
    chart.width = 30
    chart.height = 14
    chart.legend.position = "b"

    data_ref = Reference(ws_kp, min_col=4, max_col=6, min_row=1, max_row=last_kp_row)
    cats_ref = Reference(ws_kp, min_col=1, min_row=2, max_row=last_kp_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    series_colors = ("1F77B4", "D62728", "FF7F0E")
    for s_obj, color_hex in zip(chart.series, series_colors):
        s_obj.graphicalProperties.line.solidFill = color_hex
        s_obj.graphicalProperties.line.width = 28000
        s_obj.marker.symbol = "circle"
        s_obj.marker.size = 6
        s_obj.marker.graphicalProperties.solidFill = color_hex
        s_obj.marker.graphicalProperties.line.solidFill = color_hex
        s_obj.smooth = False

    ws_kp.add_chart(chart, "A10")

    # ------------------------------------------------------------------
    # Sheet 3: Measurements_and_Commands
    # ------------------------------------------------------------------
    ws_mc = wb.create_sheet("Measurements_and_Commands")
    mc_headers = [
        "Stage",
        "Directive / .meas Name",
        "Exact Command",
        "Exact Log Output",
        "Python / spicelib Extraction Logic",
        "Status",
    ]
    ws_mc.append(mc_headers)
    _style_header_row(ws_mc, 1, len(mc_headers), header_fill, header_font, header_align, border)

    mc_rows = [
        (
            "Schematic Setup",
            ".param",
            param_line_tran,
            "Applied to working .asc copies (rc_transient_work.asc, rc_ac_work.asc)" if param_line_tran != not_recorded else not_recorded,
            "asc_editor.set_parameter('R_val', R_VAL); set_parameter('C_val', C_VAL); set_parameter('V_val', V_VAL)",
            "Verified" if param_line_tran != not_recorded else "Missing",
        ),
        (
            "Transient Setup",
            ".tran",
            tran_cmd_line,
            f"Transient points: {len(time_s)} (from rc_transient.raw)" if tran_cmd_line != not_recorded else not_recorded,
            "net_editor.add_instructions(TRAN_DIRECTIVE); runner.run_now(net_editor, run_filename='rc_transient.net')",
            "Verified" if tran_cmd_line != not_recorded else "Missing",
        ),
        (
            "Transient .meas",
            "v_max",
            ".meas TRAN v_max MAX V(V_OUT)",
            tran_meas.get("v_max", not_recorded),
            "parse_meas_log(tran_log_path)['v_max']  |  np.max(v_out)",
            "Recorded" if "v_max" in tran_meas else not_recorded,
        ),
        (
            "Transient .meas",
            "t_tau",
            ".meas TRAN t_tau WHEN V(V_OUT)=0.6321*V_val RISE=1",
            tran_meas.get("t_tau", not_recorded),
            "parse_meas_log(tran_log_path)['t_tau']  |  estimate_rise_time_63pct(time_s, v_out)",
            "Recorded" if "t_tau" in tran_meas else not_recorded,
        ),
        (
            "Transient .meas",
            "t_rise",
            ".meas TRAN t_rise TRIG V(V_OUT)=0.1*V_val RISE=1 TARG V(V_OUT)=0.9*V_val RISE=1",
            tran_meas.get("t_rise", not_recorded),
            "parse_meas_log(tran_log_path)['t_rise']",
            "Recorded" if "t_rise" in tran_meas else not_recorded,
        ),
        (
            "Transient .meas",
            "v_drop_max",
            ".meas TRAN v_drop_max MAX V(IN)-V(V_OUT)",
            tran_meas.get("v_drop_max", not_recorded),
            "parse_meas_log(tran_log_path)['v_drop_max']  |  np.max(v_in - v_out)",
            "Recorded" if "v_drop_max" in tran_meas else not_recorded,
        ),
        (
            "AC Setup",
            "V1 AC excitation",
            ac_v1_line,
            "AC 1 added on working copy for .ac sweep" if " ac " in ac_v1_line.lower() else not_recorded,
            "ensure_ac_excitation(asc_editor) -> appends ' AC 1' if missing",
            "Verified" if ac_v1_line != not_recorded else "Missing",
        ),
        (
            "AC Setup",
            ".ac",
            ac_cmd_line,
            f"AC frequency points: {len(freq_hz)} (from rc_ac.raw)" if ac_cmd_line != not_recorded else not_recorded,
            "net_editor.add_instructions(AC_DIRECTIVE); runner.run_now(net_editor, run_filename='rc_ac.net')",
            "Verified" if ac_cmd_line != not_recorded else "Missing",
        ),
        (
            "AC .meas",
            "fc_3db",
            ".meas AC fc_3db WHEN mag(V(V_OUT)/V(IN))=1/sqrt(2) FALL=1",
            ac_meas.get("fc_3db", not_recorded),
            "parse_meas_log(ac_log_path)['fc_3db']  |  estimate_cutoff_freq(freq_hz, mag_db)",
            "Recorded" if "fc_3db" in ac_meas else not_recorded,
        ),
        (
            "AC .meas",
            "phase_fc",
            ".meas AC phase_fc FIND ph(V(V_OUT)/V(IN)) AT fc_3db",
            ac_meas.get("phase_fc", not_recorded),
            "LTspice outputs (dB,angle) polar form; verified phase computed via np.angle(h_ac, deg=True)",
            "Recorded (polar format)" if "phase_fc" in ac_meas else not_recorded,
        ),
    ]
    for r_idx, row_vals in enumerate(mc_rows, start=2):
        ws_mc.append(list(row_vals))
        for c_idx in range(1, len(mc_headers) + 1):
            cell = ws_mc.cell(row=r_idx, column=c_idx)
            cell.border = border
            cell.font = code_font if c_idx in (3, 4, 5) else body_font
            cell.alignment = left_wrap
            if r_idx % 2 == 1:
                cell.fill = zebra_fill
        ws_mc.row_dimensions[r_idx].height = 34

    ws_mc.freeze_panes = "A2"
    ws_mc.auto_filter.ref = f"A1:F{ws_mc.max_row}"
    ws_mc.column_dimensions["A"].width = 18
    ws_mc.column_dimensions["B"].width = 22
    ws_mc.column_dimensions["C"].width = 48
    ws_mc.column_dimensions["D"].width = 48
    ws_mc.column_dimensions["E"].width = 50
    ws_mc.column_dimensions["F"].width = 22

    # ------------------------------------------------------------------
    # Sheet 4: Transient_Data (full series unless exceeding Excel limit)
    # ------------------------------------------------------------------
    ws_tr = wb.create_sheet("Transient_Data")
    tran_df = decimate_if_needed(
        pd.DataFrame(
            {
                "Time (s)": time_s,
                "Time (ms)": time_ms,
                "V(IN) (V)": v_in,
                "V(V_OUT) (V)": v_out,
                "V(IN) - V(V_OUT) (V)": v_drop,
            }
        ),
        "Transient_Data",
    )
    ws_tr.append(list(tran_df.columns))
    _style_header_row(ws_tr, 1, len(tran_df.columns), header_fill, header_font, header_align, border)
    for row_tuple in tran_df.itertuples(index=False, name=None):
        ws_tr.append(list(row_tuple))

    tr_formats = ("0.000000E+00", "0.000000", "0.000000", "0.000000", "0.000000")
    for col_idx, fmt in enumerate(tr_formats, start=1):
        for r_idx in range(2, ws_tr.max_row + 1):
            ws_tr.cell(row=r_idx, column=col_idx).number_format = fmt
    ws_tr.freeze_panes = "A2"
    ws_tr.auto_filter.ref = f"A1:E{ws_tr.max_row}"
    for col_idx, width in enumerate((18, 16, 16, 16, 22), start=1):
        ws_tr.column_dimensions[get_column_letter(col_idx)].width = width

    # ------------------------------------------------------------------
    # Sheet 5: AC_Bode_Data
    # ------------------------------------------------------------------
    ws_ac = wb.create_sheet("AC_Bode_Data")
    ac_headers = [
        "Frequency (Hz)",
        "|V(IN)| (V)",
        "|V(V_OUT)| (V)",
        "Gain |H(f)| (V/V)",
        "Magnitude (dB)",
        "Phase (deg, np.angle)",
        "-3 dB Reference (dB)",
        "-45 deg Reference (deg)",
        "|V(IN) - V(V_OUT)| (V)",
        "V_drop Magnitude (dB)",
        "V_drop Phase (deg, np.angle)",
    ]
    ws_ac.append(ac_headers)
    _style_header_row(ws_ac, 1, len(ac_headers), header_fill, header_font, header_align, border)

    ac_formats = (
        "0.0000E+00",
        "0.000000",
        "0.000000",
        "0.000000",
        "0.0000",
        "0.0000",
        "0.0000",
        "0.00",
        "0.000000",
        "0.0000",
        "0.0000",
    )
    for i in range(len(freq_hz)):
        r_idx = i + 2
        row = [
            float(freq_hz[i]),
            float(v_in_ac_mag[i]),
            float(v_out_ac_mag[i]),
            float(mag_ratio[i]),
            float(mag_db[i]),
            float(phase_deg[i]),
            float(target_3db),
            -45.0,
            float(v_drop_ac_mag[i]),
            float(v_drop_ac_db[i]),
            float(v_drop_ac_phase_deg[i]),
        ]
        ws_ac.append(row)
        for c_idx, fmt in enumerate(ac_formats, start=1):
            cell = ws_ac.cell(row=r_idx, column=c_idx)
            cell.number_format = fmt
            cell.border = border
            if r_idx % 2 == 1:
                cell.fill = zebra_fill

    ws_ac.freeze_panes = "A2"
    ws_ac.auto_filter.ref = f"A1:{get_column_letter(len(ac_headers))}{ws_ac.max_row}"
    _autofit_columns(ws_ac, len(ac_headers), min_width=15, max_width=26)

    # ------------------------------------------------------------------
    # Sheet 6: Python_Script_Ref
    # ------------------------------------------------------------------
    ws_py = wb.create_sheet("Python_Script_Ref")
    py_headers = ["Function / Symbol", "Role in Pipeline", "Exact Python Source Code"]
    ws_py.append(py_headers)
    _style_header_row(ws_py, 1, 3, header_fill, header_font, header_align, border)

    ref_functions = [
        (configure_rc_values, "Sets R_val, C_val, and V_val on the AscEditor copy."),
        (ensure_ac_excitation, "Appends ' AC 1' to V1 for AC sweep if missing."),
        (clear_analysis_directives, "Removes existing .tran, .ac, and .meas lines in SpiceEditor."),
        (run_simulation, "spicelib 1.6.4 flow: AscEditor.save_as() -> LTspice.create_netlist() -> SpiceEditor -> SimRunner.run_now()."),
        (get_trace_wave, "Case-insensitive trace wave lookup via RawRead."),
        (get_axis_wave, "Sweep axis extraction with trace fallback for spicelib 1.6.4."),
        (parse_meas_log, "Parses exact LTspice .meas result lines from .log files."),
        (estimate_cutoff_freq, "Log-frequency interpolated -3 dB cutoff frequency calculation."),
        (estimate_rise_time_63pct, "Linear-interpolated 63.2% rise crossing (tau) from transient waveform."),
        (build_final_excel_report, "Builds RC_RC_Circuit_Complete_Report.xlsx with all 6 formatted sheets and embedded chart."),
    ]
    for r_idx, (fn_obj, role) in enumerate(ref_functions, start=2):
        src = inspect.getsource(fn_obj)
        if len(src) > 32_000:
            src = src[:31_950] + "\n# ... [truncated at Excel 32,767 char cell limit]"
        ws_py.append([fn_obj.__name__, role, src])
        ws_py.cell(row=r_idx, column=1).font = Font(name="Consolas", size=10, bold=True, color="1F4E78")
        ws_py.cell(row=r_idx, column=1).alignment = top_left_wrap
        ws_py.cell(row=r_idx, column=2).font = body_font
        ws_py.cell(row=r_idx, column=2).alignment = top_left_wrap
        ws_py.cell(row=r_idx, column=3).font = code_font
        ws_py.cell(row=r_idx, column=3).alignment = top_left_wrap
        for c_idx in range(1, 4):
            ws_py.cell(row=r_idx, column=c_idx).border = border
            if r_idx % 2 == 1:
                ws_py.cell(row=r_idx, column=c_idx).fill = zebra_fill
        line_count = src.count("\n") + 1
        ws_py.row_dimensions[r_idx].height = min(max(line_count * 12.5, 42), 409)

    ws_py.freeze_panes = "A2"
    ws_py.auto_filter.ref = f"A1:C{ws_py.max_row}"
    ws_py.column_dimensions["A"].width = 28
    ws_py.column_dimensions["B"].width = 44
    ws_py.column_dimensions["C"].width = 112

    report_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(report_path)
    return report_path


# ---------------------------------------------------------------------------
# Main workflow
# ---------------------------------------------------------------------------
def main() -> None:
    parser = argparse.ArgumentParser(description="Run LTspice RC automation and generate reports.")
    parser.add_argument(
        "--no-plot",
        action="store_true",
        help="Skip opening interactive Matplotlib windows after generating reports.",
    )
    args = parser.parse_args()
    if not ASC_FILE.exists():
        raise FileNotFoundError(
            f"Schematic file not found: {ASC_FILE}\n"
            "Verify the path or update ASC_FILE at the top of rc_full_automation.py."
        )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    r_ohms = parse_spice_value(R_VAL)
    c_farads = parse_spice_value(C_VAL)
    tau_theo_s = r_ohms * c_farads
    fc_theo_hz = 1.0 / (2.0 * math.pi * tau_theo_s)

    print(f"Schematic : {ASC_FILE}")
    print(
        f"Parameters: V_val={V_VAL} V, R_val={R_VAL} ({r_ohms:.3g} ohm), "
        f"C_val={C_VAL} ({c_farads:.3g} F)"
    )
    print(f"Theory    : tau={tau_theo_s * 1e3:.4f} ms, fc={fc_theo_hz:.4f} Hz")

    runner = SimRunner(simulator=LTspice, output_folder=str(OUTPUT_DIR))

    # 1. Transient simulation
    print(f"\nRunning transient analysis: {TRAN_DIRECTIVE}")
    tran_raw_path, tran_log_path = run_simulation(
        runner,
        ASC_FILE,
        TRAN_DIRECTIVE,
        "rc_transient.net",
        meas_lines=TRAN_MEAS_LINES,
        is_ac=False,
    )
    print(f"Transient RAW: {tran_raw_path}")
    print(f"Transient LOG: {tran_log_path}")

    tran_raw = RawRead(str(tran_raw_path))
    time_s = get_axis_wave(tran_raw, "time")
    time_ms = time_s * 1e3
    v_in = np.real(get_trace_wave(tran_raw, "V(IN)"))
    v_out = np.real(get_trace_wave(tran_raw, "V(V_OUT)"))
    v_drop = v_in - v_out

    # 2. AC simulation
    print(f"\nRunning AC analysis: {AC_DIRECTIVE}")
    ac_raw_path, ac_log_path = run_simulation(
        runner,
        ASC_FILE,
        AC_DIRECTIVE,
        "rc_ac.net",
        meas_lines=AC_MEAS_LINES,
        is_ac=True,
    )
    print(f"AC RAW: {ac_raw_path}")
    print(f"AC LOG: {ac_log_path}")

    ac_raw = RawRead(str(ac_raw_path))
    freq_hz = get_axis_wave(ac_raw, "frequency")
    v_in_ac = get_trace_wave(ac_raw, "V(IN)")
    v_out_ac = get_trace_wave(ac_raw, "V(V_OUT)")
    v_drop_ac = v_in_ac - v_out_ac

    # Compute transfer function H(f) = V(V_OUT) / V(IN) safely.
    v_in_ac_mag = np.abs(v_in_ac)
    if np.all(v_in_ac_mag < 1e-18):
        print(
            "Warning: V(IN) AC amplitude is zero; falling back to V(V_OUT) for Bode magnitude."
        )
        h_ac = v_out_ac
    else:
        safe_v_in_ac = np.where(v_in_ac_mag > 1e-18, v_in_ac, np.nan + 0j)
        h_ac = v_out_ac / safe_v_in_ac

    mag_ratio = np.abs(h_ac)
    mag_db = 20.0 * np.log10(np.maximum(mag_ratio, 1e-30))
    phase_deg = np.angle(h_ac, deg=True)

    v_drop_ac_mag = np.abs(v_drop_ac)
    v_drop_ac_db = 20.0 * np.log10(np.maximum(v_drop_ac_mag, 1e-30))
    v_drop_ac_phase_deg = np.angle(v_drop_ac, deg=True)

    # 3. Compute key measurements
    fc_sim_hz, target_3db = estimate_cutoff_freq(freq_hz, mag_db)
    phase_at_fc_deg = (
        float(np.interp(math.log10(fc_sim_hz), np.log10(freq_hz), phase_deg))
        if not math.isnan(fc_sim_hz)
        else math.nan
    )
    tau_sim_s = estimate_rise_time_63pct(time_s, v_out)

    # Roll-off slope in the highest decade (last 100 points for 100 pts/dec).
    if len(freq_hz) >= 101:
        decades = math.log10(float(freq_hz[-1]) / float(freq_hz[-101]))
        rolloff_db_per_dec = (float(mag_db[-1]) - float(mag_db[-101])) / decades
    else:
        rolloff_db_per_dec = math.nan

    idx_drop_peak = int(np.argmax(np.abs(v_drop)))
    v_drop_peak_val = float(v_drop[idx_drop_peak])
    t_drop_peak_ms = float(time_ms[idx_drop_peak])

    summary_rows = [
        ("Schematic File", str(ASC_FILE), "", "Input LTspice schematic"),
        ("V_val", V_VAL, "V", f"Numeric value: {V_VAL} V"),
        ("R_val", R_VAL, "ohm", f"Numeric value: {r_ohms:g} ohm"),
        ("C_val", C_VAL, "F", f"Numeric value: {c_farads:g} F"),
        ("Transient Directive", TRAN_DIRECTIVE, "", "Time-domain simulation setup"),
        ("AC Directive", AC_DIRECTIVE, "", "Frequency-domain sweep setup"),
        ("Theoretical Time Constant (tau = R*C)", tau_theo_s * 1e3, "ms", "1st-order RC"),
        ("Simulated 63.2% Rise Crossing", tau_sim_s * 1e3 if not math.isnan(tau_sim_s) else None, "ms", "Time to reach 63.2% of V(V_OUT) swing"),
        ("Theoretical Cutoff Frequency (fc)", fc_theo_hz, "Hz", "1 / (2*pi*R*C)"),
        ("Simulated -3 dB Cutoff Frequency (fc)", fc_sim_hz if not math.isnan(fc_sim_hz) else None, "Hz", f"Crossing at {target_3db:.2f} dB"),
        ("Phase at Simulated fc", phase_at_fc_deg if not math.isnan(phase_at_fc_deg) else None, "deg", "Ideal 1st-order RC: -45 deg"),
        ("V(IN) Min", float(np.min(v_in)), "V", "Transient minimum"),
        ("V(IN) Max", float(np.max(v_in)), "V", "Transient maximum"),
        ("V(V_OUT) Min", float(np.min(v_out)), "V", "Transient minimum"),
        ("V(V_OUT) Max", float(np.max(v_out)), "V", "Transient maximum"),
        ("V(V_OUT) Final", float(v_out[-1]), "V", f"At t = {time_ms[-1]:.3f} ms"),
        ("V(IN) - V(V_OUT) Min", float(np.min(v_drop)), "V", "Minimum resistor voltage drop"),
        ("V(IN) - V(V_OUT) Max", float(np.max(v_drop)), "V", "Maximum resistor voltage drop"),
        ("V(IN) - V(V_OUT) Peak (abs)", v_drop_peak_val, "V", f"Occurs at t = {t_drop_peak_ms:.4f} ms"),
        ("V(IN) - V(V_OUT) Final", float(v_drop[-1]), "V", f"At t = {time_ms[-1]:.3f} ms"),
        ("AC Gain at Start Freq", float(mag_db[0]), "dB", f"At f = {freq_hz[0]:g} Hz"),
        ("AC Gain at Stop Freq", float(mag_db[-1]), "dB", f"At f = {freq_hz[-1]:g} Hz"),
        ("High-Freq Roll-Off Slope", rolloff_db_per_dec if not math.isnan(rolloff_db_per_dec) else None, "dB/dec", "Ideal 1st-order RC: -20 dB/dec"),
        ("Transient Samples", int(len(time_s)), "points", "Rows in Transient_Data"),
        ("AC Frequency Samples", int(len(freq_hz)), "points", "Rows in AC_Bode_Data"),
    ]

    summary_df = pd.DataFrame(summary_rows, columns=["Measurement", "Value", "Unit", "Notes"])

    tran_df = pd.DataFrame(
        {
            "Time (s)": time_s,
            "Time (ms)": time_ms,
            "V(IN) (V)": v_in,
            "V(V_OUT) (V)": v_out,
            "V(IN) - V(V_OUT) (V)": v_drop,
        }
    )
    tran_df = decimate_if_needed(tran_df, "Transient_Data")

    ac_df = pd.DataFrame(
        {
            "Frequency (Hz)": freq_hz,
            "|V(IN)| (V)": v_in_ac_mag,
            "|V(V_OUT)| (V)": np.abs(v_out_ac),
            "|V(IN) - V(V_OUT)| (V)": v_drop_ac_mag,
            "Gain |H(f)| (V/V)": mag_ratio,
            "Magnitude (dB)": mag_db,
            "Phase (deg)": phase_deg,
            "V_drop Magnitude (dB)": v_drop_ac_db,
            "V_drop Phase (deg)": v_drop_ac_phase_deg,
        }
    )
    ac_df = decimate_if_needed(ac_df, "AC_Bode_Data")

    # 4. Export Excel report
    print(f"\nExporting Excel report to: {REPORT_FILE}")
    with pd.ExcelWriter(REPORT_FILE, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary_Measurements", index=False)
        tran_df.to_excel(writer, sheet_name="Transient_Data", index=False)
        ac_df.to_excel(writer, sheet_name="AC_Bode_Data", index=False)

    col_formats = {
        "Transient_Data": {
            1: "0.000000E+00",
            2: "0.0000",
            3: "0.000000",
            4: "0.000000",
            5: "0.000000",
        },
        "AC_Bode_Data": {
            1: "0.0000E+00",
            2: "0.000000",
            3: "0.000000",
            4: "0.000000",
            5: "0.000000",
            6: "0.0000",
            7: "0.0000",
            8: "0.0000",
            9: "0.0000",
        },
    }
    style_excel_report(REPORT_FILE, col_formats)
    print("Excel report written successfully.")

    # 4b. Export complete 6-sheet formatted Excel workbook with embedded chart
    tran_net_path = OUTPUT_DIR / "rc_transient.net"
    ac_net_path = OUTPUT_DIR / "rc_ac.net"
    complete_path = build_final_excel_report(
        report_path=COMPLETE_REPORT_FILE,
        asc_file=ASC_FILE,
        tran_net_path=tran_net_path,
        ac_net_path=ac_net_path,
        tran_log_path=tran_log_path,
        ac_log_path=ac_log_path,
        r_ohms=r_ohms,
        c_farads=c_farads,
        tau_theo_s=tau_theo_s,
        fc_theo_hz=fc_theo_hz,
        tau_sim_s=tau_sim_s,
        fc_sim_hz=fc_sim_hz,
        target_3db=target_3db,
        phase_at_fc_deg=phase_at_fc_deg,
        rolloff_db_per_dec=rolloff_db_per_dec,
        time_s=time_s,
        time_ms=time_ms,
        v_in=v_in,
        v_out=v_out,
        v_drop=v_drop,
        freq_hz=freq_hz,
        v_in_ac_mag=v_in_ac_mag,
        v_out_ac_mag=np.abs(v_out_ac),
        v_drop_ac_mag=v_drop_ac_mag,
        mag_ratio=mag_ratio,
        mag_db=mag_db,
        phase_deg=phase_deg,
        v_drop_ac_db=v_drop_ac_db,
        v_drop_ac_phase_deg=v_drop_ac_phase_deg,
    )
    print(f"Complete Excel report saved to: {complete_path}")

    # 5. Build and save the 3 Matplotlib waveform figures
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)

    # Window 1: Transient Response
    fig_tran = plt.figure("Transient Response", figsize=(10, 5.5))
    ax_tran = fig_tran.add_subplot(1, 1, 1)
    ax_tran.plot(time_ms, v_in, label="V(IN)", linewidth=1.8, color="#1f77b4")
    ax_tran.plot(time_ms, v_out, label="V(V_OUT)", linewidth=1.8, color="#d62728")
    ax_tran.axvline(
        tau_theo_s * 1e3,
        color="#2ca02c",
        linestyle="--",
        linewidth=1.2,
        label=f"tau = {tau_theo_s * 1e3:.2f} ms",
    )
    ax_tran.set_title(f"Transient Response (R={R_VAL}, C={C_VAL})")
    ax_tran.set_xlabel("Time (ms)")
    ax_tran.set_ylabel("Voltage (V)")
    ax_tran.grid(True, which="both", linestyle="--", alpha=0.5)
    ax_tran.legend(loc="best")
    fig_tran.tight_layout()
    fig_tran.savefig(ASSETS_DIR / "transient_response.png", dpi=150)

    # Window 2: Voltage Drop
    fig_drop = plt.figure("Voltage Drop", figsize=(10, 5.5))
    ax_drop = fig_drop.add_subplot(1, 1, 1)
    ax_drop.plot(time_ms, v_drop, label="V(IN) - V(V_OUT)", linewidth=1.8, color="#ff7f0e")
    ax_drop.fill_between(time_ms, v_drop, 0, color="#ff7f0e", alpha=0.15)
    ax_drop.scatter(
        [t_drop_peak_ms],
        [v_drop_peak_val],
        color="#9467bd",
        zorder=5,
        label=f"Peak: {v_drop_peak_val:.3f} V @ {t_drop_peak_ms:.3f} ms",
    )
    ax_drop.axhline(0, color="black", linewidth=0.8, alpha=0.6)
    ax_drop.set_title(f"Voltage Drop: V(IN) - V(V_OUT) (R={R_VAL}, C={C_VAL})")
    ax_drop.set_xlabel("Time (ms)")
    ax_drop.set_ylabel("Voltage Drop (V)")
    ax_drop.grid(True, which="both", linestyle="--", alpha=0.5)
    ax_drop.legend(loc="best")
    fig_drop.tight_layout()
    fig_drop.savefig(ASSETS_DIR / "voltage_drop.png", dpi=150)

    # Window 3: AC Analysis (Bode Plot)
    fig_ac, (ax_mag, ax_phase) = plt.subplots(
        2, 1, sharex=True, num="AC Analysis", figsize=(10, 7)
    )
    ax_mag.semilogx(freq_hz, mag_db, linewidth=1.8, color="#1f77b4", label="|V(V_OUT) / V(IN)|")
    ax_mag.axhline(target_3db, color="#d62728", linestyle="--", linewidth=1.1, label=f"-3 dB ({target_3db:.2f} dB)")
    if not math.isnan(fc_sim_hz):
        ax_mag.axvline(
            fc_sim_hz,
            color="#2ca02c",
            linestyle="--",
            linewidth=1.2,
            label=f"fc (sim) = {fc_sim_hz:.2f} Hz",
        )
    ax_mag.set_title(f"AC Analysis - Bode Plot (R={R_VAL}, C={C_VAL})")
    ax_mag.set_ylabel("Magnitude (dB)")
    ax_mag.grid(True, which="both", linestyle="--", alpha=0.5)
    ax_mag.legend(loc="best")

    ax_phase.semilogx(freq_hz, phase_deg, linewidth=1.8, color="#9467bd", label="Phase")
    ax_phase.axhline(-45.0, color="#d62728", linestyle="--", linewidth=1.1, label="-45 deg")
    if not math.isnan(fc_sim_hz):
        ax_phase.axvline(
            fc_sim_hz,
            color="#2ca02c",
            linestyle="--",
            linewidth=1.2,
            label=f"fc (sim) = {fc_sim_hz:.2f} Hz",
        )
    ax_phase.set_xlabel("Frequency (Hz)")
    ax_phase.set_ylabel("Phase (deg)")
    ax_phase.grid(True, which="both", linestyle="--", alpha=0.5)
    ax_phase.legend(loc="best")
    fig_ac.tight_layout()
    fig_ac.savefig(ASSETS_DIR / "ac_analysis.png", dpi=150)

    print(f"Saved waveform plots to: {ASSETS_DIR}")

    if args.no_plot:
        plt.close("all")
        print("Skipping Matplotlib windows (--no-plot).")
        return

    print("\nOpening Matplotlib windows: Transient Response, Voltage Drop, AC Analysis...")
    plt.show()


if __name__ == "__main__":
    main()
