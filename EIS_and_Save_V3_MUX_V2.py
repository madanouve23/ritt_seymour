"""Run the 32-channel MUX EIS procedure once and save the results for every IDE.

The 32 connectors of the IDE board are cabled to the ports of the Autolab
MUX.SCNR16 units, which plug into the MUX input of the potentiostat. The NOVA
procedure (NOX_PROCEDURE_PATH) does the MUX switching itself: it repeats
"Autolab control (select MUX channel) -> FRA measurement" for MUX channels 1-32
in a single run. So this script does not switch the MUX: it starts the procedure
once, waits for it to finish (about 5.6 min for 32 channels x 5 frequencies),
then splits the results by MUX channel and saves, for each board position, a
CSV + Excel file (with Nyquist/Bode plots). It also saves one CSV with all
channels together and a summary listing how each channel went.

Before the first run:
  1. The hardware setup of this Autolab must have the MUX module enabled with 32
     channels (set in NOVA; the script checks it before measuring).
  2. Close NOVA (the instrument can only be connected to one program at once).

Usage:
  python EIS_and_Save_V3_MUX.py
  python EIS_and_Save_V3_MUX.py --expect-resistor 10000
      known resistors (here 10 kOhm) are fitted in place of the IDEs: report for
      each channel whether |Z| and the phase match (checks the MUX signal path)
Press Ctrl+C to stop a run: the measurement is aborted, the cell switched off,
and the channels measured so far are still saved.

The earlier version, which switched the MUX itself and ran the procedure once
per channel, is kept as EIS_and_Save_V3_MUX_per_channel_backup.py.
"""
import os
import csv
import math
import time
import argparse
import statistics
import traceback

# 1. Require pythonnet (pip install pythonnet) -- NOT "pip install clr"
#    pythonnet creates the "clr" module when it starts, so Pylance can't see it.
import clr  # pyright: ignore[reportMissingImports]
# 2. Require XlsxWriter (pip install xlsxwriter) for the Excel file with plots.
#    Imported here so a missing package stops the script BEFORE measuring.
import xlsxwriter

# ==============================================================================
# CONFIGURATION & FILE PATHS
# ==============================================================================
SDK_FOLDER = r"C:\Program Files\Metrohm Autolab\Autolab SDK 2.1"

# Instrument-specific hardware setup (contains this PGSTAT's FRA calibration and
# the MUX settings). The generic files in "Hardware Setup Files" have no
# calibration for your instrument, so impedance results would be less accurate.
HARDWARE_SETUP = r"C:\ProgramData\Metrohm Autolab\13.0\HardwareSetup.AUT87860.xml"

# Embedded software uploaded to the Autolab. Given without an extension, as in
# Metrohm's own Python example (SDK picks Adk.x / Adk.bin for the interface).
# If connecting fails, try "Adk.x" (IF030) or "Adk.bin" (IF040) explicitly.
EMBEDDED_EXE = os.path.join(SDK_FOLDER, r"Hardware Setup Files\Adk")

# NOVA procedure that loops over the 32 MUX channels, and the output folder
NOX_PROCEDURE_PATH = r"C:\Users\SeymourLab-Huxley\Documents\NOVA 2.1\Procedures\FRA MUX - 32ch 10k-100Hz(1).nox"
OUTPUT_FOLDER = r"C:\Users\SeymourLab-Huxley\Documents\NOVA 2.1\Data"
# Each run gets its own folder, e.g. Data\EIS_IDE_2026-12-10_153000\, holding
# EIS_IDE_2026-12-10_153000_R1C1.csv / .xlsx ... one pair per board position,
# EIS_IDE_2026-12-10_153000_all_channels.csv with every channel in one table,
# and EIS_IDE_2026-12-10_153000_summary.csv listing how each channel went.
OUTPUT_PREFIX = "EIS_IDE"

# How often to check whether the measurement has finished (seconds)
POLL_INTERVAL_S = 1.0
# How often to print the elapsed time while measuring (seconds)
PROGRESS_INTERVAL_S = 30

# ==============================================================================
# RUN TIME
# ==============================================================================
# The measurement time is set by the procedure (number of channels x number of
# frequencies), not by this script: the script adds only connecting (a few
# seconds) and saving the files (a few seconds). Before starting, it estimates
# the run time from the procedure and warns if that is over TIME_BUDGET_MIN;
# at the end it reports the real duration.
TIME_BUDGET_MIN = 6.0
# Estimate measured on 10 Dec 2026 (NOVA run "FRA MUX 32 ch 10k-100 Hz(17)"):
# 32 channels x 5 frequencies (10 kHz - 1 kHz) took 5.6 min, i.e. about 3 s per
# channel (MUX switch, current ranging on the first point) + 1.5 s per frequency.
# Lower frequencies take longer per point, so a list going below 1 kHz will run
# longer than this estimate.
EST_S_PER_CHANNEL = 3.0
EST_S_PER_FREQUENCY = 1.5

# CSV column headers with units. Signals not listed here keep their NOVA name.
CSV_HEADERS = {
    "Frequency": "Frequency (Hz)",
    "Z'": "Z' (Ohm)",
    "-Z''": "-Z'' (Ohm)",
    "Z": "Z (Ohm)",
    # Excel treats a CSV cell starting with "-" as a formula and shows
    # "=-Phase (deg)" / #NAME?, even when quoted. "\u2212" is the Unicode minus
    # sign: it looks the same as "-" but Excel keeps it as text.
    "-Phase": "\u2212Phase (deg)",
    "Time": "Time (s)",
    "Potential (DC)": "Potential DC (V)",
    "Current (DC)": "Current DC (A)",
}

# ==============================================================================
# BOARD POSITIONS
# ==============================================================================
N_ROWS = 8
N_COLS = 4

# MUX channel of each board position, used to name the output files. MUX
# channels are numbered from 1, as in NOVA and the SDK (channel 0 = MUX bypassed,
# no IDE connected). 1 = first port of the first SCNR16, 17 = first port of the
# second SCNR16. Default is row by row: R1C1 = 1, R1C2 = 2, ... R2C1 = 5, ... R8C4 = 32.
# If the cables go to the SCNR16 ports in a different order, edit this table,
# e.g. CHANNEL_MAP["R1C2"] = 9. A measured channel not in this table is saved as
# "CH<number>".
CHANNEL_MAP = {
    f"R{row}C{col}": (row - 1) * N_COLS + col
    for row in range(1, N_ROWS + 1)
    for col in range(1, N_COLS + 1)
}
POSITION_OF = {channel: label for label, channel in CHANNEL_MAP.items()}
MUX_BYPASS = 0  # channel 0 = all MUX relays open, nothing connected

# ==============================================================================
# RESISTOR CHECK (--expect-resistor)
# ==============================================================================
# With a known resistor fitted in place of an IDE, |Z| should equal its value and
# the phase should be close to 0 at every frequency. At high frequency the
# capacitance of the cables and MUX adds phase (more so for large resistors), so
# only frequencies up to RESISTOR_CHECK_MAX_HZ are checked.
RESISTOR_TOLERANCE_PCT = 5.0    # allowed |Z| deviation from the resistor value
RESISTOR_MAX_PHASE_DEG = 5.0    # allowed |phase|
RESISTOR_CHECK_MAX_HZ = 10e3


# ==============================================================================
# SDK ASSEMBLY INITIALIZATION
# ==============================================================================
for required_path in (SDK_FOLDER, HARDWARE_SETUP, NOX_PROCEDURE_PATH):
    if not os.path.exists(required_path):
        raise FileNotFoundError(f"Required file/folder not found: {required_path}")

clr.AddReference(os.path.join(SDK_FOLDER, "EcoChemie.Autolab.Sdk"))
clr.AddReference(os.path.join(SDK_FOLDER, "EcoChemie.Autolab.SDK.Extensions"))

# These are .NET namespaces, loaded by pythonnet at run time from the DLLs added
# above. VS Code's Pylance only sees Python packages, so it can't resolve them and
# would flag them as missing imports; the "pyright: ignore" comments silence that.
from EcoChemie.Autolab.Sdk import Instrument, EI  # pyright: ignore[reportMissingImports]
from EcoChemie.Autolab.SDK.Extensions import CommandExtensions  # pyright: ignore[reportMissingImports]
from System.Reflection import BindingFlags  # pyright: ignore[reportMissingImports]

_ALL_FIELDS = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public | BindingFlags.DeclaredOnly


# ==============================================================================
# READING THE PROCEDURE
# ==============================================================================
def _private(obj, name):
    """Value of a private field of a NOVA object (searched up the class chain)."""
    t = obj.GetType()
    while t is not None:
        f = t.GetField(name, _ALL_FIELDS)
        if f is not None:
            return f.GetValue(obj)
        t = t.BaseType
    raise KeyError(name)


def procedure_plan(procedure):
    """Read the MUX channels and the frequency list from the loaded procedure.

    The SDK has no public way to read them, so they are taken from the private
    fields of NOVA's command objects: the table of the "Repeat for multiple
    values" loop (one row per MUX channel) and the frequency table of the FRA
    measurement inside it. Returns (channels, frequencies), or (None, None) if
    the procedure is laid out differently; the run then goes ahead without the
    up-front checks.
    """
    try:
        root = _private(list(procedure.Commands)[0], "_ecoObject")
        loop = next(c for c in _private(root, "_childCommands")
                    if _private(c, "_name") == "ExecCommandMultiParamForeach")
        channels = [int(float(row[0])) for row in _private(loop, "_table").Rows]
        fra = next(c for c in _private(loop, "_childCommands")
                   if _private(c, "_name") == "FIAMeasPotentiostatic")
        table = _private(list(_private(fra, "_childCommands"))[0], "_table")
        frequencies = [float(row["Frequency"]) for row in table.Rows]
        return channels, frequencies
    except Exception:
        return None, None


# ==============================================================================
# DATA EXTRACTION
# ==============================================================================
def to_python(value):
    """Convert a .NET signal value into plain Python numbers/lists/text."""
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    try:
        # .NET List[Double] / arrays -> Python list
        return [to_python(v) for v in value]
    except TypeError:
        # Enums and other .NET objects -> text
        return str(value)


def mux_channel_of(autolab_control):
    """MUX channel set by an "Autolab control" command, or None if it sets none."""
    for name in autolab_control.CommandParameters.Names:
        # Parameter is shown as "MUX(1).Channel"
        if name.lower().startswith("mux") and name.lower().endswith(".channel"):
            return int(float(str(autolab_control.CommandParameters[name].ValueAsObject)))
    return None


def extract_channel_results(procedure):
    """Split the results of the finished procedure by MUX channel.

    After the run, procedure.Commands lists every executed command in order, and
    each pass of the MUX loop appears as:
        Autolab control (its "MUX(1).Channel" = the channel of this pass)
        -> "FRA measurement potentiostatic" (key FIAMeasPotentiostatic: the sweep)
        -> one "FRA single frequency" (key FIAMeasurement) per frequency
    Returns one results dict per pass, in measured order, in the form
    build_csv_table() takes. A pass with no data (run aborted before it) is
    left out.
    """
    passes = []
    current_channel = None
    for i, cmd in enumerate(procedure.Commands):
        key = CommandExtensions.GetName(cmd)
        if key == "FHGetSetValues":
            channel = mux_channel_of(cmd)
            if channel is not None:
                current_channel = channel
            continue
        if key == "FIAMeasPotentiostatic":
            passes.append({
                "procedure": os.path.basename(NOX_PROCEDURE_PATH),
                "timestamp": "",
                "position": POSITION_OF.get(current_channel, f"CH{current_channel}"),
                "mux_channel": current_channel,
                "commands": {},
            })
        elif key != "FIAMeasurement" or not passes:
            continue

        this_pass = passes[-1]
        if key == "FIAMeasurement" and not this_pass["timestamp"]:
            # Start of the first frequency = when this channel was measured
            started = CommandExtensions.GetStartTime(cmd)
            if started.Year > 1:  # 0001-01-01 = not run
                this_pass["timestamp"] = started.ToString("yyyy-MM-dd HH:mm:ss")
        signals = {name: to_python(cmd.Signals[name].ValueAsObject) for name in cmd.Signals.Names}
        this_pass["commands"][f"{i:03d} {CommandExtensions.GetText(cmd)}"] = {
            "key": key,
            "signals": signals,
        }

    def has_data(p):
        sweep = next(c for c in p["commands"].values() if c["key"] == "FIAMeasPotentiostatic")
        return any(isinstance(v, list) and v for v in sweep["signals"].values())

    return [p for p in passes if has_data(p)]


def build_csv_table(results):
    """Turn the extracted results into one CSV row per measured frequency.

    The procedure stores the data in two places:
      - "FRA measurement potentiostatic" (key FIAMeasPotentiostatic) holds the
        whole sweep as lists: Index, Frequency, Z', -Z'', Z, -Phase, Time.
      - One "FRA single frequency" command (key FIAMeasurement) per frequency,
        in sweep order, which additionally holds Potential (DC), Current (DC)
        and CurrentRangeError for that frequency.
    Both are merged here so each row has everything measured at one frequency.
    """
    commands = list(results["commands"].values())

    sweep = next((c for c in commands if c["key"] == "FIAMeasPotentiostatic"), None)
    if sweep is None:
        raise ValueError("No 'FRA measurement potentiostatic' data found in the procedure results")
    sweep_signals = {name: v for name, v in sweep["signals"].items() if isinstance(v, list)}
    n_rows = max((len(v) for v in sweep_signals.values()), default=0)
    if n_rows == 0:
        raise ValueError("The procedure finished but recorded no frequencies")

    # Extra per-frequency signals not already in the sweep table
    per_frequency = [c["signals"] for c in commands if c["key"] == "FIAMeasurement"]
    extra_names = [name for name in per_frequency[0] if name not in sweep_signals] if per_frequency else []
    if per_frequency and len(per_frequency) != n_rows:
        # Can't safely line them up with the sweep rows, so leave them out
        print(f"Warning: {len(per_frequency)} single-frequency results for {n_rows} sweep points; "
              f"skipping columns {extra_names}")
        extra_names = []

    header = ["Timestamp", "Position", "MUX channel"]
    header += [CSV_HEADERS.get(name, name) for name in [*sweep_signals, *extra_names]]
    rows = []
    for i in range(n_rows):
        row = [results["timestamp"], results["position"], results["mux_channel"]]
        row += [values[i] if i < len(values) else "" for values in sweep_signals.values()]
        for name in extra_names:
            value = per_frequency[i].get(name, "")
            if isinstance(value, list):  # single-frequency values are 1-element lists
                value = value[0] if value else ""
            row.append(value)
        rows.append(row)

    return header, rows


# ==============================================================================
# FILE OUTPUT
# ==============================================================================
def save_csv(csv_path, header, rows):
    # newline="" stops Windows adding blank lines between rows.
    # "utf-8-sig" adds a marker at the start of the file that tells Excel the
    # file is UTF-8, so the Unicode minus in the -Phase header shows correctly.
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        writer.writerows(rows)


def save_excel_with_plots(xlsx_path, header, rows, position=""):
    """Save the table to an .xlsx file with Nyquist and Bode plots next to it.

    A CSV file can only hold plain text, so the plots go into an Excel workbook
    instead. They are native Excel charts linked to the data cells, so they can
    be restyled or rescaled in Excel like any chart you make by hand.
    """
    # In .xlsx files text is stored as text, so the plain "-" is safe here
    # (the Unicode minus is only needed for the CSV)
    header = [h.replace("\u2212", "-") for h in header]
    n_rows = len(rows)

    # nan_inf_to_errors: write NaN/inf as Excel errors instead of crashing
    workbook = xlsxwriter.Workbook(xlsx_path, {"nan_inf_to_errors": True})
    try:
        sheet = workbook.add_worksheet("Data")
        bold = workbook.add_format({"bold": True})
        sheet.write_row(0, 0, header, bold)
        for r, row in enumerate(rows, start=1):
            sheet.write_row(r, 0, row)
        sheet.set_column(0, len(header) - 1, 17)
        sheet.freeze_panes(1, 0)  # keep the header visible while scrolling

        def data_range(column_title):
            """Excel cell range [sheet, first_row, col, last_row, col] of a column."""
            col = header.index(column_title)
            return ["Data", 1, col, n_rows, col]

        def column_values(column_title):
            col = header.index(column_title)
            return [row[col] for row in rows if isinstance(row[col], (int, float))]

        def log_axis(axis, column_title):
            """Make an axis log10 and fit it to whole decades around the data."""
            axis["log_base"] = 10
            # Plain numbers for frequency (0.1 ... 100000), 1E+6 style for impedance
            axis["num_format"] = "General" if column_title == "Frequency (Hz)" else "0E+0"
            positive = [v for v in column_values(column_title) if v > 0]
            if positive:
                axis["min"] = 10 ** math.floor(math.log10(min(positive)))
                axis["max"] = 10 ** math.ceil(math.log10(max(positive)))

        def add_plot(title, x_title, y_title, x_name, y_name, x_log, y_log, anchor_cell, lines=True):
            if x_title not in header or y_title not in header:
                print(f"Warning: '{title}' plot skipped (missing column)")
                return
            subtype = "straight_with_markers" if lines else "marker_only"
            chart = workbook.add_chart({"type": "scatter", "subtype": subtype})
            series = {
                "name": title,
                "categories": data_range(x_title),  # x values
                "values": data_range(y_title),      # y values
                "marker": {"type": "circle", "size": 4},
            }
            if lines:
                series["line"] = {"width": 1}
            chart.add_series(series)
            # label_position "low" keeps the axis numbers at the bottom/left edge
            # even when the data has negative values (e.g. noisy Z' or phase).
            # crossing "min" puts the other axis at the left/bottom edge instead
            # of at 0 (or at 1 Hz on a log axis).
            x_axis = {"name": x_name, "label_position": "low", "crossing": "min",
                      "major_gridlines": {"visible": True, "line": {"color": "#D9D9D9"}}}
            y_axis = {"name": y_name, "label_position": "low", "crossing": "min",
                      "major_gridlines": {"visible": True, "line": {"color": "#D9D9D9"}}}
            if x_log:
                log_axis(x_axis, x_title)
            if y_log:
                log_axis(y_axis, y_title)
            chart.set_x_axis(x_axis)
            chart.set_y_axis(y_axis)
            # Board position in the title, so screenshots of the plots stay identifiable
            chart.set_title({"name": f"{title} - {position}" if position else title})
            chart.set_legend({"none": True})
            chart.set_size({"width": 620, "height": 380})
            sheet.insert_chart(anchor_cell, chart)

        # Same three plots as the NOVA procedure. Placed to the right of the table.
        # Nyquist is points only, as in NOVA: joining points across the noisy
        # low-frequency end just draws a tangle of lines.
        add_plot("Nyquist", "Z' (Ohm)", "-Z'' (Ohm)",
                 "Z' (Ohm)", "-Z'' (Ohm)", x_log=False, y_log=False, anchor_cell="O2", lines=False)
        add_plot("Bode modulus", "Frequency (Hz)", "Z (Ohm)",
                 "Frequency (Hz)", "|Z| (Ohm)", x_log=True, y_log=True, anchor_cell="O22")
        add_plot("Bode phase", "Frequency (Hz)", "-Phase (deg)",
                 "Frequency (Hz)", "-Phase (deg)", x_log=True, y_log=False, anchor_cell="O42")
    finally:
        workbook.close()  # the file is only written to disk on close()


def check_resistor(header, rows, expected_ohm):
    """Compare a measurement of a known resistor with its value.

    Returns (passed, description). The data is saved either way; this only says
    whether the signal path through the MUX gives the value it should.
    """
    names = ("Frequency (Hz)", "Z (Ohm)", "−Phase (deg)")
    if any(name not in header for name in names):
        return False, f"cannot check: missing column(s) {[n for n in names if n not in header]}"
    f_col, z_col, p_col = (header.index(name) for name in names)

    def number(value):
        return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)

    points = [(row[f_col], row[z_col], row[p_col]) for row in rows
              if all(number(row[c]) for c in (f_col, z_col, p_col)) and row[f_col] <= RESISTOR_CHECK_MAX_HZ]
    if not points:
        return False, f"cannot check: no valid points at or below {RESISTOR_CHECK_MAX_HZ:g} Hz"

    median_z = statistics.median(z for _, z, _ in points)
    worst_dev_pct = max(abs(z / expected_ohm - 1) for _, z, _ in points) * 100
    worst_phase = max(abs(p) for _, _, p in points)
    passed = worst_dev_pct <= RESISTOR_TOLERANCE_PCT and worst_phase <= RESISTOR_MAX_PHASE_DEG

    text = (f"|Z| = {median_z:.4g} Ohm (median, expected {expected_ohm:.4g}), "
            f"worst deviation {worst_dev_pct:.3g}% (limit {RESISTOR_TOLERANCE_PCT:g}%), "
            f"worst |phase| {worst_phase:.1f} deg (limit {RESISTOR_MAX_PHASE_DEG:g}), "
            f"{len(points)} frequencies <= {RESISTOR_CHECK_MAX_HZ:g} Hz")
    if not passed:
        if median_z > 10 * expected_ohm:
            text += (". |Z| is far too high: looks like an open circuit (resistor not on this channel, "
                     "wrong CHANNEL_MAP entry, or PGSTAT leads not going through the MUX)")
        elif median_z < expected_ohm / 10:
            text += ". |Z| is far too low: looks like a short circuit or a lower resistance in parallel"
    return passed, text


def save_channel_files(channel_results, planned_channels, run_folder, run_stamp, expected_ohm=None):
    """Save a CSV + Excel file per channel, one CSV with all channels, and the summary.

    Returns the summary rows (one per channel), in board order of the planned
    channels followed by any channel measured that was not planned.
    """
    summary = {}
    for channel in planned_channels or []:
        summary[channel] = {"Position": POSITION_OF.get(channel, f"CH{channel}"), "MUX channel": channel,
                            "Status": "not measured", "Frequencies": "", "Start time": "", "File": "",
                            "Error": ""}
        if expected_ohm is not None:
            summary[channel].update({"Resistor check": "", "Resistor details": ""})

    all_header, all_rows = None, []
    times_seen = {}
    for results in channel_results:
        channel, label = results["mux_channel"], results["position"]
        row = summary.setdefault(channel, {"Position": label, "MUX channel": channel, "Status": "",
                                           "Frequencies": "", "Start time": "", "File": "", "Error": ""})
        if expected_ohm is not None:
            row.setdefault("Resistor check", "")
            row.setdefault("Resistor details", "")
        times_seen[channel] = times_seen.get(channel, 0) + 1
        if times_seen[channel] > 1:
            # Same channel measured twice in one run (a repeated loop value):
            # keep both, the later one under its own file name
            label = f"{label}_repeat{times_seen[channel]}"
        try:
            header, rows = build_csv_table(results)
            base_path = os.path.join(run_folder, f"{OUTPUT_PREFIX}_{run_stamp}_{label}")
            save_csv(base_path + ".csv", header, rows)
            save_excel_with_plots(base_path + ".xlsx", header, rows, position=label)
        except Exception as exc:
            log_error(f"saving {label}, MUX channel {channel}")
            row.update({"Status": "FAILED", "Error": str(exc).splitlines()[0] if str(exc) else repr(exc)})
            continue

        row.update({"Status": "OK", "Frequencies": len(rows), "Start time": results["timestamp"],
                    "File": os.path.basename(base_path) + ".csv / .xlsx"})
        if expected_ohm is not None:
            passed, text = check_resistor(header, rows, expected_ohm)
            row.update({"Resistor check": "PASS" if passed else "FAIL", "Resistor details": text})
        print(f"  {label} (MUX channel {channel}): {len(rows)} frequencies saved"
              + (f", resistor check {row['Resistor check']}" if expected_ohm is not None else ""))

        if all_header is None:
            all_header = header
        if header == all_header:
            all_rows.extend(rows)
        else:
            print(f"  Note: {label} has different columns, so it is not in the all-channels file")

    if all_rows:
        all_path = os.path.join(run_folder, f"{OUTPUT_PREFIX}_{run_stamp}_all_channels.csv")
        save_csv(all_path, all_header, all_rows)
        print(f"All channels in one table: {all_path}")

    rows = list(summary.values())
    summary_path = os.path.join(run_folder, f"{OUTPUT_PREFIX}_{run_stamp}_summary.csv")
    fieldnames = list(rows[0]) if rows else ["Position", "MUX channel", "Status"]
    with open(summary_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    n_ok = sum(r["Status"] == "OK" for r in rows)
    print(f"\n{n_ok}/{len(rows)} channels saved. Summary: {summary_path}")
    for status in ("FAILED", "not measured"):
        labels = [r["Position"] for r in rows if r["Status"] == status]
        if labels:
            print(f"{status.capitalize()}: {', '.join(labels)}"
                  + (f" (details in {OUTPUT_PREFIX}_errors.log)" if status == "FAILED" else ""))
    return rows


def log_error(context):
    """Print the current exception and append it to the error log, so failures
    during an unattended run can be diagnosed afterwards."""
    error_text = traceback.format_exc()
    print(f"An error occurred ({context}):\n{error_text}")
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    with open(os.path.join(OUTPUT_FOLDER, f"{OUTPUT_PREFIX}_errors.log"), "a", encoding="utf-8") as f:
        f.write(f"===== {time.strftime('%Y-%m-%d %H:%M:%S')} | {context} =====\n{error_text}\n")


# ==============================================================================
# INSTRUMENT
# ==============================================================================
class MuxError(RuntimeError):
    """The hardware setup can't reach the procedure's MUX channels: stops before measuring."""


def cell_off(autolab):
    autolab.Ei.CellOnOff = EI.EICellOnOff.Off


def check_mux_setup(autolab, channels):
    """Stop before measuring if the hardware setup can't reach every channel."""
    max_channels = autolab.Mux.MuxMaxChannel
    print(f"Hardware setup allows {max_channels} MUX channels.")
    # Valid channels are 1..max_channels (the SDK accepts 0..max, 0 = bypass)
    if max(channels) > max_channels:
        raise MuxError(
            f"The procedure uses MUX channel {max(channels)} but the hardware setup file allows only "
            f"{max_channels} channels (1-{max_channels}).\n"
            f"In NOVA, open the hardware setup of this Autolab, enable the MUX module "
            f"(MUX.SCNR16, {N_ROWS * N_COLS} channels), save it, close NOVA and run this script again.\n"
            f"Hardware setup file: {HARDWARE_SETUP}"
        )


def wait_for_procedure(procedure, estimate_s=None):
    """Wait until the procedure has finished, printing the elapsed time.

    Ctrl+C aborts the measurement. Returns True if it was aborted, so the
    channels measured so far can still be saved.
    """
    start = time.time()
    next_report = start + PROGRESS_INTERVAL_S
    try:
        while procedure.IsMeasuring:
            time.sleep(POLL_INTERVAL_S)
            if time.time() >= next_report:
                expected = f" (expected about {estimate_s / 60:.1f} min)" if estimate_s else ""
                print(f"  {(time.time() - start) / 60:.1f} min elapsed{expected}")
                next_report += PROGRESS_INTERVAL_S
        return False
    except KeyboardInterrupt:
        print("\nCtrl+C: aborting the measurement; the channels measured so far will be saved...")
        procedure.Abort()
        deadline = time.time() + 30
        while procedure.IsMeasuring and time.time() < deadline:
            time.sleep(0.2)
        return True


# ==============================================================================
# MAIN
# ==============================================================================
def run_eis_mux(expected_ohm=None):
    run_start = time.time()

    # Instantiate the Autolab Instrument object
    autolab = Instrument()
    autolab.HardwareSetupFile = HARDWARE_SETUP
    autolab.AutolabConnection.EmbeddedExeFileToStart = EMBEDDED_EXE

    print("Connecting to Autolab instrument...")
    autolab.Connect()

    run_stamp = time.strftime("%Y-%m-%d_%H%M%S")
    run_folder = os.path.join(OUTPUT_FOLDER, f"{OUTPUT_PREFIX}_{run_stamp}")

    try:
        print(f"Loading procedure: {NOX_PROCEDURE_PATH}")
        procedure = autolab.LoadProcedure(NOX_PROCEDURE_PATH)

        channels, frequencies = procedure_plan(procedure)
        estimate_s = None
        if channels and frequencies:
            estimate_s = len(channels) * (EST_S_PER_CHANNEL + EST_S_PER_FREQUENCY * len(frequencies))
            print(f"Procedure: MUX channels {channels[0]}-{channels[-1]} ({len(channels)}), "
                  f"{len(frequencies)} frequencies ({frequencies[0]:g} - {frequencies[-1]:g} Hz). "
                  f"Estimated measuring time: {estimate_s / 60:.1f} min.")
            if estimate_s / 60 > TIME_BUDGET_MIN:
                print(f"Warning: that is over the {TIME_BUDGET_MIN:g} min budget. The time is set by the "
                      f"procedure: fewer frequencies or channels in the .nox file make it shorter.")
            check_mux_setup(autolab, channels)
        else:
            print("Could not read the MUX channels / frequencies from the procedure; "
                  "skipping the run time estimate and the MUX setup check.")

        os.makedirs(run_folder, exist_ok=True)
        print(f"Measuring (the procedure switches the MUX itself). Output folder: {run_folder}")
        measure_start = time.time()
        procedure.Measure()   # starts the measurement and returns at once
        aborted = wait_for_procedure(procedure, estimate_s)
        print(f"Measurement {'aborted' if aborted else 'completed'} after "
              f"{(time.time() - measure_start) / 60:.1f} min. Saving...")

        channel_results = extract_channel_results(procedure)
        if channels:
            measured = [r["mux_channel"] for r in channel_results]
            if not aborted and measured != channels:
                print(f"Warning: measured MUX channels {measured} differ from the procedure's list {channels}")
        save_channel_files(channel_results, channels, run_folder, run_stamp, expected_ohm)
        print(f"Total run time: {(time.time() - run_start) / 60:.1f} min.")
        if aborted:
            print("Run stopped by user.")

    except Exception:
        log_error("run stopped")
        raise

    finally:
        # Leave the instrument safe: cell off, MUX back to bypass (the procedure
        # leaves it on its last channel), then disconnect
        try:
            cell_off(autolab)
        except Exception:
            print("Warning: could not switch the cell off before disconnecting")
        try:
            autolab.Mux.MuxChannel = MUX_BYPASS
        except Exception:
            print("Warning: could not set the MUX back to bypass (channel 0)")
        print("Disconnecting Autolab instrument...")
        autolab.Disconnect()


def parse_args():
    parser = argparse.ArgumentParser(
        description="Run the 32-channel MUX EIS procedure once and save the results for each IDE.")
    parser.add_argument("--expect-resistor", type=float, metavar="OHMS",
                        help="a resistor of this value is fitted in place of each IDE: check that "
                             "|Z| and the phase match it (e.g. --expect-resistor 10000)")
    args = parser.parse_args()
    if args.expect_resistor is not None and args.expect_resistor <= 0:
        parser.error("--expect-resistor must be a positive resistance in Ohm")

    # Catch editing mistakes in CHANNEL_MAP before touching the instrument
    channels = list(CHANNEL_MAP.values())
    duplicates = sorted({ch for ch in channels if channels.count(ch) > 1})
    if duplicates:
        parser.error(f"CHANNEL_MAP gives MUX channel(s) {duplicates} to more than one position")
    if min(channels) < 1:
        parser.error("CHANNEL_MAP has a MUX channel below 1 (channel 0 = MUX bypassed, no IDE connected)")
    return args.expect_resistor


if __name__ == "__main__":
    run_eis_mux(parse_args())
