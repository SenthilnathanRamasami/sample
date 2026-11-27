# Excel worksheet section report

## Combined transform and segregation entry point

`excel\excel_document_parser.py` produces two separate artifacts from one workbook:

```powershell
python .\excel\excel_document_parser.py .\input\intentai_poc_test.xlsx
```

By default it writes the cue-preserving transformed workbook to
`input/transformed_excel.json` and the derived findings to
`output/output_json_excel.json`. Use `--transformed-output` and
`--segregation-output` to choose other paths.

The transformed file retains sheet and cell references, literal values,
formulas and available cached formula values, styles, merged ranges, tables,
data validations, and sheet layout metadata. The separate findings file
contains section bounding boxes, empty separator regions, `split_path`
provenance, and rejected column split candidates; it does not duplicate cell
payloads.

Segregation first splits at wholly empty rows, then checks for wholly empty
columns within each scope. A column split is applied only when every resulting
content section has at least one row containing two adjacent occupied columns.
A populated merged range spanning at least two columns satisfies this rule.
The findings `sections` array contains content sections (`empty: false`) and
applied separator regions (`empty: true`). `split_path` records the axes used
to reach each region. Styled blank cells are retained in the transformed file
but do not count as populated for boundary detection.

The parser uses openpyxl's standard mode and builds each sheet's output in
sequence. Standard mode still loads workbook cells into memory when the file
is opened.

## Retrieve one section

`excel\excel_data_helper.py` uses a segregation report to read a section's bounding
box from the transformed workbook JSON. It returns the section's cells grouped
by row and includes intersecting merged ranges. For example:

```powershell
python .\excel\excel_data_helper.py .\output\output_json_excel.json --sheet "Client Signature" --section 2
```

Use `--sheet-index` instead of `--sheet` to select by 1-based sheet index. Use
`--transformed` to override the transformed JSON path, and `--output` to save
the selected section instead of printing it. The helper validates the
transformed JSON hash when the report includes one. It also accepts older
segregation files that embed section cells directly.

The parser applies the formula-cache boundary rule and logs per-sheet
statistics:

```powershell
python .\excel\excel_document_parser.py .\input\intentai_poc_test.xlsx
```

It logs each sheet's bounds, row/column counts, populated cells, formulas,
ambiguous formula caches, sections, empty regions, and rejected column splits
to stderr. For a formula with a cached result, the cached result determines
boundary occupancy. A missing cache is conservatively treated as occupied and
listed in `boundary_ambiguous_formula_cells`; formula text remains in the
transformed JSON. Set `--log-level WARNING` to suppress per-sheet INFO logs.
Charts, images, text boxes, and other embedded objects are omitted from both
the transformed cell data and boundary occupancy. A row or column containing
only an embedded object is therefore treated as empty.

The legacy standalone parser versions are in `extra/`. They write `output.json`
in the current directory by default. Use
`--output <path>` to choose another filename. The JSON object has a `sheets`
array. Each sheet includes its
name, 1-based index, populated row and column counts, section count, and a list
of sections. Each section includes its 1-based index, Excel-style bounding box,
start/end row and column, and row/column counts.

## Section detection

The parsers apply the requested two stages:

1. Split the worksheet at wholly empty rows into populated row bands.
2. Within each band's bounding box, split at wholly empty rows and then wholly
   empty columns. Repeat that row-then-column sequence inside each smaller
   bounding box until no separator remains.

Populated merged cells count across their entire merged range. Empty outer
rows and columns are excluded from sheet dimensions; blank rows and columns
between populated cells remain included in the dimensions.

## Set up a virtual environment

### Windows PowerShell

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

### macOS or Linux

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install -r requirements.txt
```

## Run either implementation

Openpyxl reader:

```powershell
python .\extra\excel_parser_openpyxl.py "C:\path\to\workbook.xlsx"
```

Pandas/NumPy reader:

```powershell
python .\extra\excel_parser_pandas_numpy.py "C:\path\to\workbook.xlsx"
```

Optional output location:

```powershell
python .\extra\excel_parser_openpyxl.py "C:\path\to\workbook.xlsx" --output "C:\reports\output.json"
```

Both support `.xlsx` and `.xlsm`. The pandas/NumPy version uses pandas and
NumPy to read and identify populated cells. The openpyxl version reads cells
directly. Both use shared sectioning and JSON formatting logic so the output
schema and boundaries follow the same rules.

## Cue-preserving LLM export and row segregation

These legacy utilities do not modify or replace the active parser
above. First export the workbook's cell references, values, formulas, cached
formula values, formatting cues, merged ranges, tables, and hidden row/column
metadata:

```powershell
python .\extra\excel_to_llm_json.py "C:\path\to\workbook.xlsx"
```

This writes `llm_input.json` by default. Then split that transformed JSON at
wholly empty rows, preserving the original sheet data and adding `row_sections`
with each section's bounding box and cells:

```powershell
python .\extra\segregate_json_rows.py .\llm_input.json
```

This writes `llm_input_sections.json` by default. Styled blank cells remain in
the JSON as formatting cues, but they do not make a row populated. Formula
cells count as populated even when a cached result is unavailable. A populated
merged-cell anchor makes its entire merged range count as populated for row
segregation.
