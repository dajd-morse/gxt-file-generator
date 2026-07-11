#!/usr/bin/env python3
"""GXT File Generator

Reads an Excel input file and generates GXT files for each beam,
based on which diagram types (XAA, XR1, XR2, XR3, SMK) are marked with 'X'.

Usage:
    GUI mode:  python gxt_generator.py
    CLI mode:  python gxt_generator.py --input FILE --ref-gxt DIR --output DIR
"""

import argparse
import os
import re
import sys
import pandas as pd

GXT_MAP = {
    'XAA': 'XAA_SA.gxt',
    'XR1': 'XR1_SA.gxt',
    'XR2': 'XR2_SA.gxt',
    'XR3': 'XR3_SA.gxt',
    'SMK': 'SMK.gxt',
}

BEAM_COLUMNS = ['XAA', 'XR1', 'XR2', 'XR3', 'SMK']

# Header rows (column A label) that must be present with a real value before a
# run is allowed to write anything. Keyed by the Excel label.
REQUIRED_HEADER_KEYS = ['Filing Name', 'NTC ID', 'Administration', 'Filing Type',
                        'diag_spec_mask']

# Beam names become filenames and are injected as GXT replacement values, so
# they are restricted to a filename-safe whitelist.
BEAM_NAME_RE = re.compile(r'^[A-Za-z0-9_-]+$')

# Text files are opened latin-1: it is byte-transparent for line-oriented
# editing (every byte round-trips) and behaves identically on every platform,
# satisfying NF-04. Do not switch to UTF-8 unless the GXT format requires it.
FILE_ENCODING = 'latin-1'


def cell_str(x):
    """Normalize a raw pandas cell to a trimmed string ('' for NaN)."""
    return str(x).strip() if pd.notna(x) else ''


def parse_excel(excel_path):
    """Return (header_dict, beams_list) from the GXT-data sheet."""
    df = pd.read_excel(excel_path, sheet_name='GXT-data', header=None)

    # Collect header key/value pairs from rows before "Beams"
    header = {}
    beams_header_row = None
    for idx, row in df.iterrows():
        cell0 = cell_str(row.iloc[0])
        cell1 = cell_str(row.iloc[1])
        if cell0 == 'Beam Name':
            beams_header_row = idx
            break
        if cell0 and cell0 != 'Beams':
            header[cell0] = cell1

    if beams_header_row is None:
        raise ValueError("Could not find 'Beam Name' header row in the Excel sheet.")

    col_names = [cell_str(v) for v in df.iloc[beams_header_row]]

    non_empty_cols = [c for c in col_names if c]
    dupes = sorted({c for c in non_empty_cols if non_empty_cols.count(c) > 1})
    if dupes:
        raise ValueError(
            f"Duplicate column header(s) in the beam table: {', '.join(dupes)}. "
            "Each column name must be unique."
        )

    beams = []
    for idx in range(beams_header_row + 1, len(df)):
        row = df.iloc[idx]
        name = cell_str(row.iloc[0])
        if not name:
            continue
        beam = {col_names[i]: cell_str(row.iloc[i])
                for i in range(len(col_names)) if col_names[i]}
        beams.append(beam)

    return header, beams


def validate_inputs(header, beams):
    """Raise ValueError if the parsed data would produce a corrupt filing.

    All problems are collected and reported together so the user fixes the
    workbook once rather than discovering issues one run at a time. On any
    failure the run writes zero files (abort-the-whole-run policy).
    """
    errors = []

    for key in REQUIRED_HEADER_KEYS:
        val = header.get(key, '')
        if val == '' or val == '?':
            errors.append(
                f"Header field '{key}' is missing, empty, or a '?' placeholder."
            )

    if not beams:
        errors.append("No beam rows found under the 'Beam Name' header.")

    seen = {}
    for i, beam in enumerate(beams, start=1):
        name = beam.get('Beam Name', '')
        label = name if name else f"#{i}"

        if not BEAM_NAME_RE.match(name):
            errors.append(
                f"Beam {label} name is empty or contains illegal characters "
                "(allowed: letters, digits, '_', '-')."
            )
        else:
            dup_key = name.lower()
            if dup_key in seen:
                errors.append(
                    f"Duplicate beam name '{name}' (beams #{seen[dup_key]} and #{i}); "
                    "generated files would overwrite each other."
                )
            else:
                seen[dup_key] = i

        rcp = beam.get('EMI_RCP', '').strip().upper()
        if rcp not in ('E', 'R'):
            errors.append(
                f"Beam {label} has EMI_RCP='{beam.get('EMI_RCP', '')}'; "
                "must be exactly 'E' or 'R'."
            )

    if errors:
        raise ValueError(
            "Input validation failed — no files written:\n  - "
            + "\n  - ".join(errors)
        )


def process_line(line, replacements):
    """Return the line with its value substituted if the key matches."""
    stripped = line.rstrip('\r\n')
    eol = line[len(stripped):]          # preserve original line ending

    for key, value in replacements.items():
        if stripped.startswith(f'{key}='):
            return f'{key}={value}{eol}'

    return line


def generate_gxt(template_lines, output_path, replacements):
    """Write a GXT from cached template lines with key=value substitution.

    Substitution stops as soon as the ``pict_bytes=`` line is reached: every
    line after it is the embedded base64 PNG payload and is copied verbatim so
    that a payload chunk which happens to spell a key (e.g. ``adm=``) can never
    be rewritten.
    """
    out_lines = []
    substituting = True
    for line in template_lines:
        if substituting:
            out_lines.append(process_line(line, replacements))
            if line.lstrip().startswith('pict_bytes='):
                substituting = False
        else:
            out_lines.append(line)

    with open(output_path, 'w', newline='', encoding=FILE_ENCODING) as f:
        f.writelines(out_lines)


def run_generation(excel_path, ref_gxt_dir, output_dir, log_func=None):
    """Core logic. log_func(msg) is called for progress/status messages."""
    def log(msg):
        if log_func:
            log_func(msg)
        else:
            print(msg)

    header, beams = parse_excel(excel_path)

    # Fail loudly before writing anything if the data would corrupt the filing.
    validate_inputs(header, beams)

    ntc_id         = header['NTC ID']
    adm            = header['Administration']
    sat_name       = header['Filing Name']
    reason         = header['Filing Type']
    diag_spec_mask = header['diag_spec_mask']

    log(f"Filing:  {sat_name}")
    log(f"NTC ID:  {ntc_id}  |  ADM: {adm}  |  Reason: {reason}  |  diag_spec_mask: {diag_spec_mask}")
    log(f"Beams:   {len(beams)}")
    log("")

    # Read each referenced template once (NF-02: warn + skip if missing).
    needed = {col for beam in beams for col in BEAM_COLUMNS
              if beam.get(col, '').upper() == 'X'}
    template_cache = {}
    for col in needed:
        template_path = os.path.join(ref_gxt_dir, GXT_MAP[col])
        if not os.path.exists(template_path):
            log(f"  WARNING: template not found: {template_path}")
            continue
        with open(template_path, 'r', newline='', encoding=FILE_ENCODING) as f:
            template_cache[col] = f.readlines()

    os.makedirs(output_dir, exist_ok=True)

    count = 0
    for beam in beams:
        beam_name = beam['Beam Name']
        emi_rcp   = beam['EMI_RCP'].strip().upper()

        base_replacements = {
            'ntc_id':   ntc_id,
            'adm':      adm,
            'sat_name': sat_name,
            'beam_id':  beam_name,
            'emi_rcp':  emi_rcp,
            'reason':   reason,
        }

        for col in BEAM_COLUMNS:
            if beam.get(col, '').upper() != 'X':
                continue
            if col not in template_cache:
                continue  # missing template already warned about above

            output_name = f"{beam_name}_{GXT_MAP[col]}"
            output_path = os.path.join(output_dir, output_name)

            # SMK is the only type whose diag_no is data-driven; fold it into a
            # per-type copy of the shared dict so there is one substitution path.
            replacements = base_replacements
            if col == 'SMK':
                replacements = {**base_replacements, 'diag_no': diag_spec_mask}

            generate_gxt(template_cache[col], output_path, replacements)
            log(f"  {output_name}")
            count += 1

    log("")
    log(f"Done — {count} file(s) written to: {output_dir}")
    return count


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def cli_main(args):
    try:
        run_generation(args.input, args.ref_gxt, args.output)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------

def gui_main():
    import queue
    import threading
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    root = tk.Tk()
    root.title("GXT File Generator")
    root.resizable(False, False)

    pad = {'padx': 8, 'pady': 4}

    # --- Input row ---
    tk.Label(root, text="Input Excel file:").grid(row=0, column=0, sticky='e', **pad)
    excel_var = tk.StringVar()
    tk.Entry(root, textvariable=excel_var, width=55).grid(row=0, column=1, **pad)
    tk.Button(root, text="Browse…",
              command=lambda: excel_var.set(
                  filedialog.askopenfilename(
                      title="Select Excel file",
                      filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
                  ) or excel_var.get()
              )).grid(row=0, column=2, **pad)

    # --- Ref GXT dir row ---
    tk.Label(root, text="Reference GXT folder:").grid(row=1, column=0, sticky='e', **pad)
    ref_var = tk.StringVar()
    tk.Entry(root, textvariable=ref_var, width=55).grid(row=1, column=1, **pad)
    tk.Button(root, text="Browse…",
              command=lambda: ref_var.set(
                  filedialog.askdirectory(title="Select reference GXT folder") or ref_var.get()
              )).grid(row=1, column=2, **pad)

    # --- Output dir row ---
    tk.Label(root, text="Output folder:").grid(row=2, column=0, sticky='e', **pad)
    out_var = tk.StringVar()
    tk.Entry(root, textvariable=out_var, width=55).grid(row=2, column=1, **pad)
    tk.Button(root, text="Browse…",
              command=lambda: out_var.set(
                  filedialog.askdirectory(title="Select output folder") or out_var.get()
              )).grid(row=2, column=2, **pad)

    # --- Log area ---
    log_frame = tk.Frame(root)
    log_frame.grid(row=3, column=0, columnspan=3, padx=8, pady=4, sticky='nsew')
    scrollbar = tk.Scrollbar(log_frame)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    log_box = tk.Text(log_frame, width=75, height=18, state='disabled',
                      yscrollcommand=scrollbar.set, font=('Courier', 9))
    log_box.pack(side=tk.LEFT, fill=tk.BOTH)
    scrollbar.config(command=log_box.yview)

    # Generation runs on a worker thread; it hands log lines and completion
    # events back to the Tk main loop through this queue so the GUI never
    # freezes ("Not Responding") during a long run.
    ui_queue = queue.Queue()

    def log(msg):
        ui_queue.put(('log', msg))

    def drain_queue():
        try:
            while True:
                kind, payload = ui_queue.get_nowait()
                if kind == 'log':
                    log_box.configure(state='normal')
                    log_box.insert(tk.END, payload + '\n')
                    log_box.see(tk.END)
                    log_box.configure(state='disabled')
                elif kind == 'done':
                    run_btn.configure(state='normal')
                elif kind == 'error':
                    run_btn.configure(state='normal')
                    messagebox.showerror("Error", payload)
        except queue.Empty:
            pass
        root.after(100, drain_queue)

    def clear_log():
        log_box.configure(state='normal')
        log_box.delete('1.0', tk.END)
        log_box.configure(state='disabled')

    # --- Run button ---
    def on_run():
        excel  = excel_var.get().strip()
        ref    = ref_var.get().strip()
        output = out_var.get().strip()

        if not excel:
            messagebox.showerror("Missing input", "Please select an input Excel file.")
            return
        if not ref:
            messagebox.showerror("Missing input", "Please select the reference GXT folder.")
            return
        if not output:
            messagebox.showerror("Missing input", "Please select an output folder.")
            return
        if not os.path.isfile(excel):
            messagebox.showerror("File not found", f"Excel file not found:\n{excel}")
            return
        if not os.path.isdir(ref):
            messagebox.showerror("Folder not found", f"Reference GXT folder not found:\n{ref}")
            return

        clear_log()
        run_btn.configure(state='disabled')

        def worker():
            try:
                run_generation(excel, ref, output, log_func=log)
                ui_queue.put(('done', None))
            except Exception as exc:
                ui_queue.put(('log', f"\nERROR: {exc}"))
                ui_queue.put(('error', str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    run_btn = tk.Button(root, text="Generate GXT Files", command=on_run,
                        width=20, bg='#4CAF50', fg='white', font=('Arial', 10, 'bold'))
    run_btn.grid(row=4, column=0, columnspan=3, pady=10)

    root.after(100, drain_queue)
    root.mainloop()


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Generate GXT files from an Excel input.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="Run without arguments to launch the GUI."
    )
    parser.add_argument('--input',   metavar='FILE', help='Input Excel file (.xlsx)')
    parser.add_argument('--ref-gxt', metavar='DIR',  help='Folder containing reference GXT templates')
    parser.add_argument('--output',  metavar='DIR',  help='Output folder for generated GXT files')

    args = parser.parse_args()

    if args.input or args.ref_gxt or args.output:
        # CLI mode — require all three
        missing = [n for n, v in [('--input', args.input),
                                   ('--ref-gxt', args.ref_gxt),
                                   ('--output', args.output)] if not v]
        if missing:
            parser.error(f"CLI mode requires all three arguments; missing: {', '.join(missing)}")
        cli_main(args)
    else:
        gui_main()


if __name__ == '__main__':
    main()
