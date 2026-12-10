import os
import csv
import math
import time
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

# Instrument-specific hardware setup (contains this PGSTAT's FRA calibration).
# The generic file in "Hardware Setup Files\PGSTAT302N" has no calibration for
# your instrument, so impedance results would be less accurate.
HARDWARE_SETUP = r"C:\ProgramData\Metrohm Autolab\13.0\HardwareSetup.AUT87860.xml"

# Embedded software uploaded to the Autolab. Given without an extension, as in
# Metrohm's own Python example (SDK picks Adk.x / Adk.bin for the interface).
# If connecting fails, try "Adk.x" (IF030) or "Adk.bin" (IF040) explicitly.
EMBEDDED_EXE = os.path.join(SDK_FOLDER, r"Hardware Setup Files\Adk")

# EIS Procedure file (.nox) and output folder
NOX_PROCEDURE_PATH = r"C:\Users\SeymourLab-Huxley\Documents\NOVA 2.1\Procedures\IDE Testing.nox"
OUTPUT_FOLDER = r"C:\Users\SeymourLab-Huxley\Documents\NOVA 2.1\Data"
OUTPUT_PREFIX = "EIS_IDE"  # files are saved as EIS_IDE_YYYY-MM-DD_HHMMSS.csv / .xlsx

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
# SDK ASSEMBLY INITIALIZATION
# ==============================================================================
for required_path in (SDK_FOLDER, HARDWARE_SETUP, NOX_PROCEDURE_PATH):
    if not os.path.exists(required_path):
        raise FileNotFoundError(f"Required file/folder not found: {required_path}")

clr.AddReference(os.path.join(SDK_FOLDER, "EcoChemie.Autolab.Sdk"))
clr.AddReference(os.path.join(SDK_FOLDER, "EcoChemie.Autolab.SDK.Extensions"))

from EcoChemie.Autolab.Sdk import Instrument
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


def extract_results(procedure, timestamp):
    """Collect every command's signals (e.g. Frequency, Z', -Z'', Z, -Phase)."""
    results = {
        "procedure": os.path.basename(NOX_PROCEDURE_PATH),
        "timestamp": timestamp,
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

    # Extra per-frequency signals not already in the sweep table
    per_frequency = [c["signals"] for c in commands if c["key"] == "FIAMeasurement"]
    extra_names = [name for name in per_frequency[0] if name not in sweep_signals] if per_frequency else []
    if per_frequency and len(per_frequency) != n_rows:
        # Can't safely line them up with the sweep rows, so leave them out
        print(f"Warning: {len(per_frequency)} single-frequency results for {n_rows} sweep points; "
              f"skipping columns {extra_names}")
        extra_names = []

    header = ["Timestamp"] + [CSV_HEADERS.get(name, name) for name in [*sweep_signals, *extra_names]]
    rows = []
    for i in range(n_rows):
        row = [results["timestamp"]]
        row += [values[i] if i < len(values) else "" for values in sweep_signals.values()]
        for name in extra_names:
            value = per_frequency[i].get(name, "")
            if isinstance(value, list):  # single-frequency values are 1-element lists
                value = value[0] if value else ""
            row.append(value)
        rows.append(row)

    return header, rows


# ==============================================================================
# EXCEL OUTPUT WITH PLOTS
# ==============================================================================
def save_excel_with_plots(xlsx_path, header, rows):
    """Save the table to an .xlsx file with Nyquist and Bode plots next to it.

    A CSV file can only hold plain text, so the plots go into an Excel workbook
    instead. They are native Excel charts linked to the data cells, so they can
    be restyled or rescaled in Excel like any chart you make by hand.
    """
    # In .xlsx files text is stored as text, so the plain "-" is safe here
    # (the Unicode minus is only needed for the CSV)
    header = [h.replace("−", "-") for h in header]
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
            chart.set_title({"name": title})
            chart.set_legend({"none": True})
            chart.set_size({"width": 620, "height": 380})
            sheet.insert_chart(anchor_cell, chart)

        # Same three plots as the NOVA procedure. Placed to the right of the table.
        # Nyquist is points only, as in NOVA: joining points across the noisy
        # low-frequency end just draws a tangle of lines.
        add_plot("Nyquist", "Z' (Ohm)", "-Z'' (Ohm)",
                 "Z' (Ohm)", "-Z'' (Ohm)", x_log=False, y_log=False, anchor_cell="M2", lines=False)
        add_plot("Bode modulus", "Frequency (Hz)", "Z (Ohm)",
                 "Frequency (Hz)", "|Z| (Ohm)", x_log=True, y_log=True, anchor_cell="M22")
        add_plot("Bode phase", "Frequency (Hz)", "-Phase (deg)",
                 "Frequency (Hz)", "-Phase (deg)", x_log=True, y_log=False, anchor_cell="M42")
    finally:
        workbook.close()  # the file is only written to disk on close()


# ==============================================================================
# MAIN EXECUTION ROUTINE
# ==============================================================================
def run_eis_procedure():
    # Instantiate the Autolab Instrument object
    autolab = Instrument()
    autolab.HardwareSetupFile = HARDWARE_SETUP
    autolab.AutolabConnection.EmbeddedExeFileToStart = EMBEDDED_EXE

    print("Connecting to Autolab instrument...")
    autolab.Connect()

    try:
        # Load the pre-configured .nox procedure
        print(f"Loading procedure: {NOX_PROCEDURE_PATH}")
        procedure = autolab.LoadProcedure(NOX_PROCEDURE_PATH)

        # Measure() only STARTS the measurement, so wait for it to finish
        print("Starting EIS measurement...")
        start = time.time()
        start_timestamp = time.strftime("%Y-%m-%d %H:%M:%S")
        procedure.Measure()
        while procedure.IsMeasuring:
            time.sleep(POLL_INTERVAL_S)
        print(f"Measurement completed in {time.time() - start:.0f} s. Extracting data...")

        extracted_results = extract_results(procedure, start_timestamp)
        header, rows = build_csv_table(extracted_results)

        # Save as CSV (new file every run, named after the measurement start time).
        # newline="" stops Windows adding blank lines between rows.
        # "utf-8-sig" adds a marker at the start of the file that tells Excel the
        # file is UTF-8, so the Unicode minus in the -Phase header shows correctly.
        os.makedirs(OUTPUT_FOLDER, exist_ok=True)
        output_csv_path = os.path.join(
            OUTPUT_FOLDER, f"{OUTPUT_PREFIX}_{time.strftime('%Y-%m-%d_%H%M%S', time.localtime(start))}.csv"
        )
        with open(output_csv_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(header)
            writer.writerows(rows)

        print(f"{len(rows)} frequencies saved to: {output_csv_path}")

        # Same data plus Nyquist / Bode plots, as an Excel file with the same name
        output_xlsx_path = os.path.splitext(output_csv_path)[0] + ".xlsx"
        save_excel_with_plots(output_xlsx_path, header, rows)
        print(f"Excel file with plots saved to: {output_xlsx_path}")

    except Exception:
        # Print the full traceback and also keep it in a log file, so failures
        # during an unattended soak test can be diagnosed afterwards
        error_text = traceback.format_exc()
        print(f"An error occurred during execution:\n{error_text}")
        os.makedirs(OUTPUT_FOLDER, exist_ok=True)
        with open(os.path.join(OUTPUT_FOLDER, f"{OUTPUT_PREFIX}_errors.log"), "a", encoding="utf-8") as f:
            f.write(f"===== {time.strftime('%Y-%m-%d %H:%M:%S')} =====\n{error_text}\n")
        raise

    finally:
        # Ensure instrument is cleanly disconnected
        print("Disconnecting Autolab instrument...")
        autolab.Disconnect()


if __name__ == "__main__":
    run_eis_procedure()
