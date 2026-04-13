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

# Fields to replace in every GXT file (key in file -> value source)
BASE_REPLACE_KEYS = {'ntc_id', 'adm', 'sat_name', 'beam_id', 'emi_rcp', 'reason'}


def parse_excel(excel_path):
    """Return (header_dict, beams_list) from the GXT-data sheet."""
    df = pd.read_excel(excel_path, sheet_name='GXT-data', header=None)

    # Collect header key/value pairs from rows before "Beams"
    header = {}
    beams_header_row = None
    for idx, row in df.iterrows():
        cell0 = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
        cell1 = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else ''
        if cell0 == 'Beam Name':
            beams_header_row = idx
            break
        if cell0 and cell0 not in ('Beams', 'nan'):
            header[cell0] = cell1

    if beams_header_row is None:
        raise ValueError("Could not find 'Beam Name' header row in the Excel sheet.")

    col_names = [
        str(v).strip() if pd.notna(v) else ''
        for v in df.iloc[beams_header_row]
    ]

    beams = []
    for idx in range(beams_header_row + 1, len(df)):
        row = df.iloc[idx]
        name = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
        if not name or name == 'nan':
            continue
        beam = {col_names[i]: (str(row.iloc[i]).strip() if pd.notna(row.iloc[i]) else '')
                for i in range(len(col_names)) if col_names[i]}
        beams.append(beam)

    return header, beams


def process_line(line, replacements, smk_diag_no=None):
    """Return the line with its value substituted if the key matches."""
    stripped = line.rstrip('\r\n')
    eol = line[len(stripped):]          # preserve original line ending

    for key, value in replacements.items():
        if stripped.startswith(f'{key}='):
            return f'{key}={value}{eol}'

    if smk_diag_no is not None and stripped.startswith('diag_no='):
        return f'diag_no={smk_diag_no}{eol}'

    return line


def generate_gxt(template_path, output_path, replacements, smk_diag_no=None):
    with open(template_path, 'r', newline='') as f:
        lines = f.readlines()

    out_lines = [process_line(l, replacements, smk_diag_no) for l in lines]

    with open(output_path, 'w', newline='') as f:
        f.writelines(out_lines)


def run_generation(excel_path, ref_gxt_dir, output_dir, log_func=None):
    """Core logic. log_func(msg) is called for progress/status messages."""
    def log(msg):
        if log_func:
            log_func(msg)
        else:
            print(msg)

    os.makedirs(output_dir, exist_ok=True)

    header, beams = parse_excel(excel_path)

    ntc_id         = header.get('NTC ID', '?')
    adm            = header.get('Administration', '?')
    sat_name       = header.get('Filing Name', '?')
    reason         = header.get('Filing Type', '?')
    diag_spec_mask = header.get('diag_spec_mask', '1')

    log(f"Filing:  {sat_name}")
    log(f"NTC ID:  {ntc_id}  |  ADM: {adm}  |  Reason: {reason}  |  diag_spec_mask: {diag_spec_mask}")
    log(f"Beams:   {len(beams)}")
    log("")

    count = 0
    for beam in beams:
        beam_name = beam.get('Beam Name', '')
        emi_rcp   = beam.get('EMI_RCP', '')
        if not beam_name:
            continue

        replacements = {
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

            template_name = GXT_MAP[col]
            template_path = os.path.join(ref_gxt_dir, template_name)

            if not os.path.exists(template_path):
                log(f"  WARNING: template not found: {template_path}")
                continue

            output_name = f"{beam_name}_{template_name}"
            output_path = os.path.join(output_dir, output_name)

            smk_diag_no = diag_spec_mask if col == 'SMK' else None
            generate_gxt(template_path, output_path, replacements, smk_diag_no)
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

    def log(msg):
        log_box.configure(state='normal')
        log_box.insert(tk.END, msg + '\n')
        log_box.see(tk.END)
        log_box.configure(state='disabled')
        root.update_idletasks()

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
        try:
            run_generation(excel, ref, output, log_func=log)
        except Exception as exc:
            log(f"\nERROR: {exc}")
            messagebox.showerror("Error", str(exc))
        finally:
            run_btn.configure(state='normal')

    run_btn = tk.Button(root, text="Generate GXT Files", command=on_run,
                        width=20, bg='#4CAF50', fg='white', font=('Arial', 10, 'bold'))
    run_btn.grid(row=4, column=0, columnspan=3, pady=10)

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
