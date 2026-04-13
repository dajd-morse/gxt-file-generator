# Software Design Document
## GXT File Generator

| Field | Value |
|---|---|
| **Document Version** | 1.0 |
| **Date** | 2026-04-13 |
| **Status** | Initial Release |
| **Author** | David Morse |

---

## Table of Contents

1. [Overview](#1-overview)
2. [Requirements](#2-requirements)
3. [Architecture](#3-architecture)
4. [Input Formats](#4-input-formats)
5. [Output Formats](#5-output-formats)
6. [Processing Logic](#6-processing-logic)
7. [User Interface](#7-user-interface)
8. [Module Reference](#8-module-reference)
9. [Field Mapping Reference](#9-field-mapping-reference)
10. [Known Limitations & Future Work](#10-known-limitations--future-work)

---

## 1. Overview

**GXT File Generator** is a Python desktop tool that automates the production of ITU BR NGSO satellite filing GXT diagram files. Given an Excel workbook containing satellite filing metadata and beam definitions, the tool generates a correctly populated GXT file for every (beam, diagram type) combination requested in the workbook.

The tool supports both a graphical (GUI) and command-line (CLI) workflow, making it suitable for interactive use by spectrum engineers as well as batch/scripted production pipelines.

---

## 2. Requirements

### 2.1 Functional Requirements

| ID | Requirement |
|---|---|
| FR-01 | Accept an Excel workbook (.xlsx) as the primary input source. |
| FR-02 | Accept a folder of reference GXT template files as a secondary input. |
| FR-03 | Accept a user-specified output folder for generated files. |
| FR-04 | Parse filing metadata (NTC ID, Administration, Filing Name, Filing Type, diag_spec_mask) from the Excel workbook. |
| FR-05 | Parse per-beam data (Beam Name, EMI_RCP, and diagram-type flags) from the Beams table in the workbook. |
| FR-06 | For each beam, generate one output GXT file for every diagram type column (XAA, XR1, XR2, XR3, SMK) that contains an `X`. |
| FR-07 | Populate GXT header fields by substituting values from the Excel data into the reference template. |
| FR-08 | For SMK files specifically, set `ntc_id` from the Excel NTC ID and set `diag_no` equal to the `diag_spec_mask` value. |
| FR-09 | Preserve all non-substituted content in the reference templates (including embedded binary/base64 data). |
| FR-10 | Name each output file as `{BeamName}_{template_filename}`. |
| FR-11 | Provide a GUI mode launched when no CLI arguments are supplied. |
| FR-12 | Provide a CLI mode accepting `--input`, `--ref-gxt`, and `--output` arguments. |
| FR-13 | Log progress to the console (CLI) or a scrolling text panel (GUI). |

### 2.2 Non-Functional Requirements

| ID | Requirement |
|---|---|
| NF-01 | All three arguments are required in CLI mode; absent arguments produce a clear error. |
| NF-02 | Missing template files produce a per-file warning and do not abort the run. |
| NF-03 | Original line endings in template files are preserved in output files. |
| NF-04 | The tool must run on Windows, macOS, and Linux with standard Python 3 + pandas. |

---

## 3. Architecture

```
gxt_generator.py
│
├── parse_excel(excel_path)
│       Reads the GXT-data sheet; returns (header_dict, beams_list)
│
├── process_line(line, replacements, smk_diag_no)
│       Substitutes key=value pairs in a single text line
│
├── generate_gxt(template_path, output_path, replacements, smk_diag_no)
│       Reads a template, applies substitutions, writes the output file
│
├── run_generation(excel_path, ref_gxt_dir, output_dir, log_func)
│       Orchestrates the full generation run; calls the functions above
│
├── cli_main(args)
│       Entry point for CLI mode
│
└── gui_main()
        Entry point for GUI mode (tkinter)
```

### 3.1 Execution Flow

```
User invokes script
        │
        ├── CLI args present? ──YES──► cli_main() ──► run_generation()
        │
        └── No args ──────────────► gui_main()
                                         │
                              User fills fields & clicks Run
                                         │
                                    run_generation()
                                         │
                              parse_excel() → header + beams
                                         │
                              For each beam × diagram type (X flag):
                                  generate_gxt(template, output, replacements)
                                         │
                              Log results to console / GUI panel
```

---

## 4. Input Formats

### 4.1 Excel Workbook

The workbook must contain a sheet named **`GXT-data`** with the following layout.

#### Header Block (rows 0–4, columns A–B)

| Column A (key) | Column B (value) | Maps to GXT field |
|---|---|---|
| `Filing Name` | e.g. `SOVERA` | `sat_name` |
| `NTC ID` | e.g. `1` | `ntc_id` |
| `Administration` | e.g. `D` | `adm` |
| `Filing Type` | e.g. `A` | `reason` |
| `diag_spec_mask` | e.g. `2` | `diag_no` (SMK only) |

#### Beams Table

The Beams table starts with a row whose first cell is `Beam Name`. Subsequent rows are beam records.

| Column | Description |
|---|---|
| `Beam Name` | Unique beam identifier string (used in output filename and `beam_id`) |
| `EMI_RCP` | Emission/reception polarisation code (`E` or `R`) |
| `XAA` | `X` if an XAA-type diagram should be generated for this beam |
| `XR1` | `X` if an XR1-type diagram should be generated |
| `XR2` | `X` if an XR2-type diagram should be generated |
| `XR3` | `X` if an XR3-type diagram should be generated |
| `SMK` | `X` if a Spectrum Mask diagram should be generated |

### 4.2 Reference GXT Templates

The reference GXT folder must contain the following five files:

| File | Diagram Type |
|---|---|
| `XAA_SA.gxt` | XAA service area |
| `XR1_SA.gxt` | XR1 interference region 1 |
| `XR2_SA.gxt` | XR2 interference region 2 |
| `XR3_SA.gxt` | XR3 interference region 3 |
| `SMK.gxt` | Spectrum Mask (with embedded PNG) |

---

## 5. Output Formats

### 5.1 Generated GXT Files

Each output file is a text-format GXT file named:

```
{BeamName}_{template_filename}
```

Examples: `TGA1_XR1_SA.gxt`, `RGA1_SMK.gxt`

The structure of each generated file is identical to the reference template, with the substituted header fields (see §9) and all other content unchanged.

#### XAA / XR1 / XR2 / XR3 Structure

```ini
[FormatInfo]
format_ver=3

[NGeoMain]
ntc_id=<NTC ID>
adm=<Administration>
sat_name=<Filing Name>
n_diag=1

[NGeoHeader]
beam_id=<Beam Name>
emi_rcp=<EMI_RCP>
reason=<Filing Type>
diag_no=1

[NGeoSADiag]
n_rgn=1
[SR1]
rgn_name=<region identifier>   ← preserved from template
...
```

#### SMK Structure

```ini
[FormatInfo]
format_ver=2

[NGeoMain]
ntc_id=<NTC ID>               ← replaced
adm=<Administration>          ← replaced
sat_name=<Filing Name>        ← replaced
n_diag=1                      ← preserved

[NGeoHeader]
beam_id=<Beam Name>           ← replaced
emi_rcp=<EMI_RCP>             ← replaced
reason=<Filing Type>          ← replaced
diag_type=SMK                 ← preserved
diag_no=<diag_spec_mask>      ← replaced with diag_spec_mask value
seq_no=1                      ← preserved

[NGeoDiag]
title=SPECTRUM MASK            ← preserved
...
pict_bytes=<base64 PNG data>  ← preserved
...
```

---

## 6. Processing Logic

### 6.1 `parse_excel(excel_path)`

1. Open the sheet `GXT-data` using pandas with no header row (`header=None`).
2. Iterate rows top to bottom, building `header` dict from `col A → col B` pairs until a row with `col A == "Beam Name"` is found.
3. Record that row index as `beams_header_row`.
4. Collect column names from that row.
5. Iterate subsequent rows, creating a dict per beam; skip rows with an empty `Beam Name`.
6. Return `(header, beams)`.

### 6.2 `process_line(line, replacements, smk_diag_no)`

1. Strip trailing CR/LF, preserving the original end-of-line sequence.
2. Check whether the line starts with `{key}=` for any key in `replacements`.
3. If matched, return `{key}={value}{eol}`.
4. If `smk_diag_no` is set and the line starts with `diag_no=`, return `diag_no={smk_diag_no}{eol}`.
5. Otherwise return the line unchanged.

### 6.3 `generate_gxt(template_path, output_path, replacements, smk_diag_no)`

1. Open the template file in text mode with `newline=''` to preserve original line endings.
2. Apply `process_line` to every line.
3. Write all processed lines to the output path with `newline=''`.

### 6.4 `run_generation(excel_path, ref_gxt_dir, output_dir, log_func)`

1. Call `parse_excel` to obtain `header` and `beams`.
2. Extract scalar filing values from `header`.
3. Create `output_dir` if it does not exist.
4. For each beam:
   a. Build the `replacements` dict.
   b. For each of `[XAA, XR1, XR2, XR3, SMK]`:
      - Skip if the beam's value for that column is not `X` (case-insensitive).
      - Look up the template filename in `GXT_MAP`.
      - Warn and skip if the template file does not exist.
      - Set `smk_diag_no = diag_spec_mask` for SMK, else `None`.
      - Call `generate_gxt`.
      - Log the output filename.
5. Log the total count and output directory.

---

## 7. User Interface

### 7.1 GUI Mode

Launched automatically when the script is run with no arguments.

```
┌─────────────────────────────────────────────────────────────────┐
│  GXT File Generator                                             │
├──────────────────────┬──────────────────────────────┬──────────┤
│  Input Excel file:   │  [path/to/file.xlsx        ] │ Browse… │
│  Reference GXT folder│  [path/to/ref-gxt/         ] │ Browse… │
│  Output folder:      │  [path/to/output/          ] │ Browse… │
├──────────────────────┴──────────────────────────────┴──────────┤
│  ┌─────────────────────────────────────────────────────────┐   │
│  │ Filing:  SOVERA                                         │   │
│  │ NTC ID:  1  |  ADM: D  |  Reason: A  | diag_spec: 2   │   │
│  │ Beams:   20                                             │   │
│  │                                                         │   │
│  │   TGA1_XR1_SA.gxt                                      │   │
│  │   TGA1_XR2_SA.gxt                                      │   │
│  │   ...                                                   │   │
│  │ Done — 52 file(s) written to: C:\output                │   │
│  └─────────────────────────────────────────────────────────┘   │
│                  [ Generate GXT Files ]                         │
└─────────────────────────────────────────────────────────────────┘
```

- **Browse…** buttons open OS-native file/folder dialogs.
- The **log panel** is read-only and scrolls automatically.
- The **Generate GXT Files** button is disabled during a run.
- Validation errors (missing paths) display modal error dialogs before attempting generation.

### 7.2 CLI Mode

```
python gxt_generator.py --input <FILE> --ref-gxt <DIR> --output <DIR>
```

| Argument | Description |
|---|---|
| `--input FILE` | Path to the input Excel workbook (.xlsx) |
| `--ref-gxt DIR` | Path to the folder containing the 5 reference GXT templates |
| `--output DIR` | Path to the folder where generated GXT files will be written (created if absent) |

All three arguments are required in CLI mode. Omitting any argument produces a usage error.

Run with no arguments to launch GUI mode.

---

## 8. Module Reference

### Constants

| Name | Type | Description |
|---|---|---|
| `GXT_MAP` | `dict[str, str]` | Maps column name to template filename (e.g. `"XR1" → "XR1_SA.gxt"`) |
| `BEAM_COLUMNS` | `list[str]` | Ordered list of diagram-type column names: `["XAA","XR1","XR2","XR3","SMK"]` |
| `BASE_REPLACE_KEYS` | `set[str]` | GXT field keys subject to substitution: `ntc_id, adm, sat_name, beam_id, emi_rcp, reason` |

### Functions

#### `parse_excel(excel_path) → (dict, list[dict])`

| Parameter | Type | Description |
|---|---|---|
| `excel_path` | `str` | Absolute or relative path to the Excel workbook |

**Returns:** `(header, beams)` where `header` is a `str→str` dict of filing metadata and `beams` is a list of per-beam dicts.

**Raises:** `ValueError` if the `Beam Name` header row cannot be located.

---

#### `process_line(line, replacements, smk_diag_no=None) → str`

| Parameter | Type | Description |
|---|---|---|
| `line` | `str` | Raw line from the template file (including its line ending) |
| `replacements` | `dict[str,str]` | Field substitutions to apply |
| `smk_diag_no` | `str \| None` | If set, replaces the value of `diag_no=` with this string |

**Returns:** The line with at most one substitution applied.

---

#### `generate_gxt(template_path, output_path, replacements, smk_diag_no=None)`

| Parameter | Type | Description |
|---|---|---|
| `template_path` | `str` | Path to the source GXT template |
| `output_path` | `str` | Path for the generated output file |
| `replacements` | `dict[str,str]` | Field substitutions |
| `smk_diag_no` | `str \| None` | Overrides `diag_no` for SMK files |

---

#### `run_generation(excel_path, ref_gxt_dir, output_dir, log_func=None) → int`

| Parameter | Type | Description |
|---|---|---|
| `excel_path` | `str` | Path to input Excel workbook |
| `ref_gxt_dir` | `str` | Path to folder containing reference GXT templates |
| `output_dir` | `str` | Path to output folder (created if absent) |
| `log_func` | `callable \| None` | Callback receiving progress strings; defaults to `print` |

**Returns:** Count of GXT files successfully written.

---

## 9. Field Mapping Reference

### Filing-Level Fields (constant across all beams in a run)

| GXT Key | Excel Source | Notes |
|---|---|---|
| `ntc_id` | `NTC ID` row, column B | Applied to all file types |
| `adm` | `Administration` row, column B | Applied to all file types |
| `sat_name` | `Filing Name` row, column B | Applied to all file types |
| `reason` | `Filing Type` row, column B | Applied to all file types |

### Beam-Level Fields (vary per beam)

| GXT Key | Excel Column | Notes |
|---|---|---|
| `beam_id` | `Beam Name` | Unique per beam |
| `emi_rcp` | `EMI_RCP` | `E` (emission) or `R` (reception) |

### SMK-Specific Fields

| GXT Key | Excel Source | Notes |
|---|---|---|
| `diag_no` | `diag_spec_mask` row, column B | SMK files only; overrides template value |

### Fields Preserved from Template (not substituted)

| GXT Key | Reason |
|---|---|
| `format_ver` | File format version; fixed per diagram type |
| `n_diag` | Number of diagrams; reserved for future update |
| `diag_type` | Always `SMK` in the SMK template |
| `seq_no` | Sequence number; reserved for future update |
| `rgn_name` | Region geometry identifier; diagram-type specific |
| `n_point`, `p1`, `p2` | Coordinate data; diagram-type specific |
| `pict_bytes` / image data | Embedded base64 PNG in SMK template |

---

## 10. Known Limitations & Future Work

| ID | Description |
|---|---|
| LIM-01 | The Excel sheet name is hard-coded as `GXT-data`; multi-sheet selection is not supported. |
| LIM-02 | `n_diag` is not updated. A future release may set it based on the number of diagrams per filing. |
| LIM-03 | `diag_spec_mask` → `diag_no` mapping in SMK files should be validated against the ITU BR database before production use. |
| LIM-04 | The tool does not validate that generated GXT files are accepted by ITU BR software; manual verification is recommended for the first run on a new filing. |
| FUT-01 | Add support for selecting the target sheet name in the GUI and CLI. |
| FUT-02 | Add a `--dry-run` CLI flag that logs planned outputs without writing files. |
| FUT-03 | Batch mode: process multiple Excel files in a single invocation. |
| FUT-04 | Post-generation validation: parse and round-trip check each output GXT to confirm all substitutions were applied. |
