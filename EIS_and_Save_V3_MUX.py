"""Run the EIS procedure on every IDE of the 8 x 4 MUX board, one channel at a time.

The 32 SMA connectors of the IDE board are cabled to the ports of the Autolab
MUX.SCNR16 units, which plug into the MUX input of the potentiostat. For each
board position the script selects that MUX channel, runs the NOVA procedure,
and saves a CSV + Excel file (with Nyquist/Bode plots) for that channel.

Before the first run:
  1. In NOVA, open the hardware setup of this Autolab, enable the MUX module
     (MUX.SCNR16, 32 channels) and save. The script reads that same hardware
     setup file, and stops with a message if it allows fewer than 32 channels.
  2. Close NOVA (the instrument can only be connected to one program at once).
  3. Run once with --check-mux to step through the channels without measuring
     and confirm that each board position is wired to the channel in CHANNEL_MAP.

Usage:
  python EIS_and_Save_V3_MUX.py                      all positions in CHANNELS_TO_MEASURE
  python EIS_and_Save_V3_MUX.py --channels R1C1 R2C3 only these positions
  python EIS_and_Save_V3_MUX.py --check-mux          switch channels, no measurement
  python EIS_and_Save_V3_MUX.py --channels R1C1 --expect-resistor 10000
      measure a known resistor (here 10 kOhm) fitted in place of the IDE at R1C1
      and report whether |Z| and the phase match it (checks the MUX signal path)
  python EIS_and_Save_V3_MUX.py --scan-mux --expect-resistor 10000
      quick DC scan: apply 10 mV on every MUX channel (0 included) in turn and
      read the current, to find which channel the test resistor is really on
Press Ctrl+C to stop a run: the running measurement is aborted and the cell
switched off before disconnecting.
"""
import os
import csv
import math
import time
import argparse
import statistics
import traceback

# 1. Require pythonnet (pip install pythonnet) -- NOT "pip install clr"
import clr
# 2. Require XlsxWriter (pip install xlsxwriter) for the Excel file with plots.
#    Imported here so a missing package stops the script BEFORE measuring.
import xlsxwriter

# ==============================================================================
# CONFIGURATION & FILE PATHS
# ==============================================================================
SDK_FOLDER = r"C:\Program Files\Metrohm Autolab\Autolab SDK 2.1"

# Instrument-specific hardware setup (contains this PGSTAT's FRA calibration and
# the MUX settings). The generic file in "Hardware Setup Files\PGSTAT302N" has no
# calibration for your instrument, so impedance results would be less accurate.
HARDWARE_SETUP = r"C:\ProgramData\Metrohm Autolab\13.0\HardwareSetup.AUT87860.xml"

# Embedded software uploaded to the Autolab. Given without an extension, as in
# Metrohm's own Python example (SDK picks Adk.x / Adk.bin for the interface).
# If connecting fails, try "Adk.x" (IF030) or "Adk.bin" (IF040) explicitly.
EMBEDDED_EXE = os.path.join(SDK_FOLDER, r"Hardware Setup Files\Adk")

# EIS Procedure file (.nox) and output folder
NOX_PROCEDURE_PATH = r"C:\Users\SeymourLab-Huxley\Documents\NOVA 2.1\Procedures\IDE Testing.nox"
OUTPUT_FOLDER = r"C:\Users\SeymourLab-Huxley\Documents\NOVA 2.1\Data"
# Each run gets its own folder, e.g. Data\EIS_IDE_2026-11-11_153000\, holding
# EIS_IDE_2026-11-11_153000_R1C1.csv / .xlsx ... one pair per board position,
# plus EIS_IDE_2026-11-11_153000_summary.csv listing how each channel went.
OUTPUT_PREFIX = "EIS_IDE"

# How often to check whether the measurement has finished (seconds)
POLL_INTERVAL_S = 1.0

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
# MUX CONFIGURATION
# ==============================================================================
N_ROWS = 8
N_COLS = 4

# MUX channel for each board position. MUX channels are numbered from 1, as in
# NOVA and the SDK: channel 0 means "no channel selected, MUX bypassed", so no
# IDE is connected on channel 0. 1 = first port of the first SCNR16,
# 16 = its last port, 17 = first port of the second SCNR16.
# Default is row by row: R1C1 = 1, R1C2 = 2, ... R1C4 = 4, R2C1 = 5, ... R8C4 = 32.
# If the cables go to the SCNR16 ports in a different order, edit this table,
# e.g. CHANNEL_MAP["R1C2"] = 9. Run with --check-mux to confirm the wiring.
CHANNEL_MAP = {
    f"R{row}C{col}": (row - 1) * N_COLS + col
    for row in range(1, N_ROWS + 1)
    for col in range(1, N_COLS + 1)
}
MUX_BYPASS = 0  # channel 0 = all MUX relays open, nothing connected

# Positions to measure, in this order. Default: all 32. To measure only some,
# use e.g. ["R1C1", "R4C2"] here, or --channels R1C1 R4C2 on the command line.
CHANNELS_TO_MEASURE = list(CHANNEL_MAP)

# Wait after switching the MUX before starting the measurement (seconds)
MUX_SETTLE_S = 2.0

# A failed channel (e.g. open IDE, overload) is logged and the run moves on to
# the next one. Stop if this many fail in a row, as that points to a problem
# with the instrument or cabling rather than with individual IDEs.
MAX_CONSECUTIVE_FAILURES = 3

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
# DC CHANNEL SCAN (--scan-mux)
# ==============================================================================
# Applies a small DC potential on each MUX channel in turn (channel 0 included)
# and reads the current, to find which channel conducts. Takes a few seconds per
# channel instead of a full EIS sweep. 10 mV is harmless for IDEs on the board.
SCAN_POTENTIAL_V = 0.010
# 10 uA range: full scale at 1 kOhm, about 1 uA for a 10 kOhm resistor. A lower
# resistance overloads this range, which still shows the channel conducts.
SCAN_CURRENT_RANGE = "CR12_10uA"
SCAN_SETTLE_S = 1.0          # wait after switching the cell on, before reading
SCAN_READINGS = 5            # readings averaged per channel, 0.1 s apart
# A channel counts as conducting above this current (10 mV / 10 nA = 1 MOhm).
# An open channel reads well below it (the EIS run on an open channel: < 1 nA).
SCAN_CONDUCTING_A = 10e-9
SCAN_MATCH_PCT = 20.0        # with --expect-resistor: how close R must be to match


# ==============================================================================
# SDK ASSEMBLY INITIALIZATION
# ==============================================================================
for required_path in (SDK_FOLDER, HARDWARE_SETUP, NOX_PROCEDURE_PATH):
    if not os.path.exists(required_path):
        raise FileNotFoundError(f"Required file/folder not found: {required_path}")

clr.AddReference(os.path.join(SDK_FOLDER, "EcoChemie.Autolab.Sdk"))
clr.AddReference(os.path.join(SDK_FOLDER, "EcoChemie.Autolab.SDK.Extensions"))

from EcoChemie.Autolab.Sdk import Instrument, EI
from EcoChemie.Autolab.SDK.Extensions import CommandExtensions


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


def extract_results(procedure, timestamp, position, mux_channel):
    """Collect every command's signals (e.g. Frequency, Z', -Z'', Z, -Phase)."""
    results = {
        "procedure": os.path.basename(NOX_PROCEDURE_PATH),
        "timestamp": timestamp,
        "position": position,
        "mux_channel": mux_channel,
        "commands": {},
    }

    # Command names are not unique (e.g. two "Set cell" commands), so each key
    # is prefixed with the command's position in the procedure.
    for i, cmd in enumerate(procedure.Commands):
        signal_names = list(cmd.Signals.Names)
        if not signal_names:
            continue

        signals = {name: to_python(cmd.Signals[name].ValueAsObject) for name in signal_names}
        cmd_text = CommandExtensions.GetText(cmd)
        results["commands"][f"{i:02d} {cmd_text}"] = {
            "key": CommandExtensions.GetName(cmd),  # e.g. "FIAMeasPotentiostatic"
            "signals": signals,
        }

    return results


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


def log_error(context):
    """Print the current exception and append it to the error log, so failures
    during an unattended run can be diagnosed afterwards."""
    error_text = traceback.format_exc()
    print(f"An error occurred ({context}):\n{error_text}")
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    with open(os.path.join(OUTPUT_FOLDER, f"{OUTPUT_PREFIX}_errors.log"), "a", encoding="utf-8") as f:
        f.write(f"===== {time.strftime('%Y-%m-%d %H:%M:%S')} | {context} =====\n{error_text}\n")


# ==============================================================================
# MUX CONTROL
# ==============================================================================
class MuxError(RuntimeError):
    """A MUX problem that would make every following measurement wrong: stops the run."""


def cell_off(autolab):
    autolab.Ei.CellOnOff = EI.EICellOnOff.Off


def check_mux_setup(autolab, channels):
    """Stop before measuring if the hardware setup can't reach every channel."""
    max_channels = autolab.Mux.MuxMaxChannel
    print(f"Hardware setup allows {max_channels} MUX channels.")
    # Valid channels are 1..max_channels (the SDK accepts 0..max, 0 = bypass)
    if max(channels) > max_channels:
        raise MuxError(
            f"MUX channel {max(channels)} is needed but the hardware setup file allows only "
            f"{max_channels} channels (1-{max_channels}).\n"
            f"In NOVA, open the hardware setup of this Autolab, enable the MUX module "
            f"(MUX.SCNR16, {N_ROWS * N_COLS} channels), save it, close NOVA and run this script again.\n"
            f"Hardware setup file: {HARDWARE_SETUP}"
        )


def select_mux_channel(autolab, channel):
    """Switch the MUX to one channel, with the cell off, and confirm it switched."""
    cell_off(autolab)  # never switch the MUX relays with current flowing
    autolab.Mux.MuxChannel = channel
    actual = autolab.Mux.MuxChannel
    if actual != channel:
        raise MuxError(f"MUX was set to channel {channel} but reports channel {actual}")
    time.sleep(MUX_SETTLE_S)


def check_mux_wiring(autolab, positions):
    """Step through the channels without measuring, to check CHANNEL_MAP."""
    print("\nMUX check: the cell stays off, nothing is measured.\n"
          "Each channel is selected in turn: confirm the right IDE is connected (e.g. with\n"
          "a multimeter), then press Enter for the next one, or type q and Enter to stop.")
    for label in positions:
        channel = CHANNEL_MAP[label]
        select_mux_channel(autolab, channel)
        answer = input(f"  {label} -> MUX channel {channel} selected. ")
        if answer.strip().lower() == "q":
            break


def scan_mux(autolab, expected_ohm=None):
    """Apply SCAN_POTENTIAL_V on every MUX channel in turn and read the DC current.

    Shows which channel(s) conduct, i.e. where a test resistor really is. Channel
    0 is included, in case the first SCNR16 port is channel 0 rather than 1.
    """
    max_channel = autolab.Mux.MuxMaxChannel
    position_of = {ch: label for label, ch in CHANNEL_MAP.items()}

    cell_off(autolab)
    autolab.Ei.Mode = EI.EIMode.Potentiostatic
    autolab.Ei.CurrentRange = getattr(EI.EICurrentRange, SCAN_CURRENT_RANGE)
    autolab.Ei.Setpoint = SCAN_POTENTIAL_V

    print(f"\nDC scan: {SCAN_POTENTIAL_V * 1000:g} mV on MUX channels 0-{max_channel}, "
          f"current range {SCAN_CURRENT_RANGE[5:]}.")
    print(f"{'Channel':>7}  {'Position':<8}  {'E (V)':>9}  {'I (A)':>10}  {'R = E/I (Ohm)':>13}  Result")
    results = []
    for channel in range(0, max_channel + 1):
        select_mux_channel(autolab, channel)  # switches with the cell off
        autolab.Ei.CellOnOff = EI.EICellOnOff.On
        try:
            time.sleep(SCAN_SETTLE_S)
            currents, potentials, overload = [], [], False
            for _ in range(SCAN_READINGS):
                currents.append(autolab.Ei.Current)
                potentials.append(autolab.Ei.Potential)
                overload = overload or autolab.Ei.CurrentOverload
                time.sleep(0.1)
        finally:
            cell_off(autolab)

        current = statistics.mean(currents)
        potential = statistics.mean(potentials)
        resistance = potential / current if abs(current) >= SCAN_CONDUCTING_A else None
        if overload:
            verdict = "conducts (current overload: below about 1 kOhm, or a short)"
        elif resistance is None:
            verdict = "open"
        else:
            verdict = "conducts"
            if expected_ohm is not None and abs(resistance / expected_ohm - 1) * 100 <= SCAN_MATCH_PCT:
                verdict = f"MATCHES the {expected_ohm:g} Ohm resistor"
        position = "bypass" if channel == MUX_BYPASS else position_of.get(channel, "-")
        r_text = f"{resistance:.4g}" if resistance is not None else "-"
        print(f"{channel:>7}  {position:<8}  {potential:>9.4f}  {current:>10.3e}  {r_text:>13}  {verdict}")
        results.append({"MUX channel": channel, "Position": position, "E (V)": potential,
                        "I (A)": current, "R (Ohm)": resistance if resistance is not None else "",
                        "Current overload": overload, "Result": verdict})
    autolab.Ei.Setpoint = 0.0  # don't leave the scan potential set

    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    scan_path = os.path.join(OUTPUT_FOLDER, f"{OUTPUT_PREFIX}_{time.strftime('%Y-%m-%d_%H%M%S')}_mux_scan.csv")
    with open(scan_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=list(results[0]))
        writer.writeheader()
        writer.writerows(results)

    conducting = [r for r in results if r["Result"] != "open"]
    matching = [r for r in results if r["Result"].startswith("MATCHES")]
    print()
    if matching:
        print("Resistor found on: " + ", ".join(f"MUX channel {r['MUX channel']} ({r['Position']})" for r in matching))
    elif conducting:
        print("Conducting channels: " + ", ".join(f"{r['MUX channel']} ({r['Position']})" for r in conducting)
              + (" - none matches the expected resistance" if expected_ohm is not None else ""))
    else:
        print("No channel conducts. The break is not the channel numbering: check that the PGSTAT WE/S "
              "leads go into the SCNR16 common input and CE/RE reach the other end of the resistor.")
    print(f"Scan saved to: {scan_path}")


# ==============================================================================
# MEASUREMENT
# ==============================================================================
def measure_channel(autolab, label, channel, run_folder, run_stamp, expected_ohm=None):
    """Measure one board position. Returns a dict describing the result."""
    select_mux_channel(autolab, channel)

    # Reload the procedure for every channel so no results carry over between them
    procedure = autolab.LoadProcedure(NOX_PROCEDURE_PATH)

    # Measure() only STARTS the measurement, so wait for it to finish
    start = time.time()
    timestamp = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(start))
    procedure.Measure()
    try:
        while procedure.IsMeasuring:
            time.sleep(POLL_INTERVAL_S)
    except KeyboardInterrupt:
        print("\nCtrl+C: aborting the running measurement...")
        procedure.Abort()
        deadline = time.time() + 30
        while procedure.IsMeasuring and time.time() < deadline:
            time.sleep(0.2)
        raise
    print(f"  Measured in {time.time() - start:.0f} s.")

    # Make sure the procedure did not switch the MUX during the measurement,
    # otherwise this data could belong to another IDE
    actual = autolab.Mux.MuxChannel
    if actual != channel:
        raise MuxError(f"MUX channel changed from {channel} to {actual} during the measurement "
                       f"of {label}; its data was not saved")

    results = extract_results(procedure, timestamp, label, channel)
    header, rows = build_csv_table(results)

    base_path = os.path.join(run_folder, f"{OUTPUT_PREFIX}_{run_stamp}_{label}")
    save_csv(base_path + ".csv", header, rows)
    save_excel_with_plots(base_path + ".xlsx", header, rows, position=label)
    print(f"  {len(rows)} frequencies saved to: {base_path}.csv / .xlsx")

    result = {"n_points": len(rows), "csv_path": base_path + ".csv",
              "started": timestamp, "duration": time.time() - start}
    if expected_ohm is not None:
        passed, text = check_resistor(header, rows, expected_ohm)
        print(f"  Resistor check {'PASSED' if passed else 'FAILED'}: {text}")
        result.update({"resistor_passed": passed, "resistor_text": text})
    return result


def run_eis_mux(positions, check_only=False, expected_ohm=None, scan_only=False):
    channels = [CHANNEL_MAP[label] for label in positions]

    # Instantiate the Autolab Instrument object
    autolab = Instrument()
    autolab.HardwareSetupFile = HARDWARE_SETUP
    autolab.AutolabConnection.EmbeddedExeFileToStart = EMBEDDED_EXE

    print("Connecting to Autolab instrument...")
    autolab.Connect()

    run_stamp = time.strftime("%Y-%m-%d_%H%M%S")
    run_folder = os.path.join(OUTPUT_FOLDER, f"{OUTPUT_PREFIX}_{run_stamp}")
    # One summary row per position; filled in as the run goes
    summary = {label: {"Position": label, "MUX channel": ch, "Status": "not measured",
                       "Frequencies": "", "Start time": "", "Duration (s)": "", "File": "", "Error": ""}
               for label, ch in zip(positions, channels)}
    if expected_ohm is not None:
        for row in summary.values():
            row.update({"Resistor check": "", "Resistor details": ""})
    measuring_started = False

    try:
        check_mux_setup(autolab, channels)
        if check_only:
            check_mux_wiring(autolab, positions)
            return
        if scan_only:
            scan_mux(autolab, expected_ohm)
            return

        os.makedirs(run_folder, exist_ok=True)
        measuring_started = True
        print(f"Measuring {len(positions)} positions. Output folder: {run_folder}")
        run_start = time.time()
        consecutive_failures = 0

        for n, (label, channel) in enumerate(zip(positions, channels), start=1):
            print(f"\n[{n}/{len(positions)}] {label} (MUX channel {channel})")
            try:
                result = measure_channel(autolab, label, channel, run_folder, run_stamp, expected_ohm)
            except (MuxError, KeyboardInterrupt):
                raise  # stop the whole run
            except Exception as exc:
                log_error(f"{label}, MUX channel {channel}")
                summary[label].update({"Status": "FAILED", "Error": str(exc).splitlines()[0] if str(exc) else repr(exc)})
                consecutive_failures += 1
                if consecutive_failures >= MAX_CONSECUTIVE_FAILURES:
                    raise RuntimeError(f"{consecutive_failures} channels failed in a row; stopping the run. "
                                       f"Check the instrument and cabling.") from exc
                continue

            consecutive_failures = 0
            summary[label].update({"Status": "OK", "Frequencies": result["n_points"],
                                   "Start time": result["started"], "Duration (s)": round(result["duration"]),
                                   "File": os.path.basename(result["csv_path"])})
            if "resistor_passed" in result:
                summary[label].update({"Resistor check": "PASS" if result["resistor_passed"] else "FAIL",
                                       "Resistor details": result["resistor_text"]})
            remaining = len(positions) - n
            if remaining:
                eta_min = (time.time() - run_start) / n * remaining / 60
                print(f"  About {eta_min:.0f} min left for the other {remaining} positions.")

    except KeyboardInterrupt:
        print("\nRun stopped by user.")
    except Exception:
        log_error("run stopped")
        raise

    finally:
        if measuring_started:
            summary_path = os.path.join(run_folder, f"{OUTPUT_PREFIX}_{run_stamp}_summary.csv")
            with open(summary_path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=list(next(iter(summary.values()))))
                writer.writeheader()
                writer.writerows(summary.values())
            n_ok = sum(s["Status"] == "OK" for s in summary.values())
            print(f"\n{n_ok}/{len(summary)} positions measured. Summary: {summary_path}")
            failed = [label for label, s in summary.items() if s["Status"] == "FAILED"]
            if failed:
                print(f"Failed: {', '.join(failed)} (details in {OUTPUT_PREFIX}_errors.log)")
            if expected_ohm is not None:
                checked = {label: s["Resistor check"] for label, s in summary.items() if s["Resistor check"]}
                print("Resistor check: " + (", ".join(f"{label} {res}" for label, res in checked.items())
                                            or "no channel measured"))

        # Leave the instrument safe: cell off, MUX back to bypass (no IDE
        # connected, and NOVA without the MUX enabled works as before), disconnect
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
    parser = argparse.ArgumentParser(description="Run the EIS procedure on each IDE of the 8x4 MUX board.")
    parser.add_argument("--channels", nargs="+", metavar="RxCy",
                        help="board positions to measure, e.g. R1C1 R2C3 (default: CHANNELS_TO_MEASURE)")
    parser.add_argument("--check-mux", action="store_true",
                        help="step through the MUX channels without measuring, to check the wiring")
    parser.add_argument("--expect-resistor", type=float, metavar="OHMS",
                        help="a resistor of this value is fitted in place of the IDE: check that "
                             "|Z| and the phase match it (e.g. --expect-resistor 10000)")
    parser.add_argument("--scan-mux", action="store_true",
                        help=f"apply {SCAN_POTENTIAL_V * 1000:g} mV DC on every MUX channel in turn and read the "
                             f"current, to find which channel conducts (add --expect-resistor to match a value)")
    args = parser.parse_args()
    if args.scan_mux and (args.check_mux or args.channels):
        parser.error("--scan-mux always scans every channel; it can't be combined with --check-mux or --channels")
    if args.expect_resistor is not None and args.expect_resistor <= 0:
        parser.error("--expect-resistor must be a positive resistance in Ohm")
    if args.expect_resistor is not None and args.check_mux:
        parser.error("--expect-resistor needs a measurement; it can't be combined with --check-mux")

    positions = [p.upper() for p in args.channels] if args.channels else list(CHANNELS_TO_MEASURE)
    unknown = [p for p in positions if p not in CHANNEL_MAP]
    if unknown:
        parser.error(f"unknown position(s) {unknown}; use R1C1 ... R{N_ROWS}C{N_COLS}")
    if len(set(positions)) != len(positions):
        parser.error("a position is listed more than once")

    # Catch editing mistakes in CHANNEL_MAP before touching the instrument
    channels = list(CHANNEL_MAP.values())
    duplicates = sorted({ch for ch in channels if channels.count(ch) > 1})
    if duplicates:
        parser.error(f"CHANNEL_MAP gives MUX channel(s) {duplicates} to more than one position")
    if min(channels) < 1:
        parser.error("CHANNEL_MAP has a MUX channel below 1 (channel 0 = MUX bypassed, no IDE connected)")
    return positions, args.check_mux, args.expect_resistor, args.scan_mux


if __name__ == "__main__":
    selected_positions, check_only, expected_resistor, scan_only = parse_args()
    run_eis_mux(selected_positions, check_only, expected_resistor, scan_only)
