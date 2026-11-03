# Speedyf prototype-2

The original app is unchanged in `C:\Users\adamn\Projects\speedf-prototype`.
This folder is the next version.

## Job type (top-right menu)

- **Excel → Word** — same as prototype 1 (`$EE` in a .docx)
- **Excel → Excel** — fill a second workbook (Write to `Summary!B12`, and/or `$tags` in cells)
- **Excel → PDF** — fillable PDF fields, or a Word/Excel template printed to PDF

## Query mappings

Set type to **query**:

1. Filter column named `Type` **equals** `A`
2. Then **sum** column named `Billed Charges`

That value can replace `$BILLED_A` and/or write to an Excel cell.

## Run

Double-click `run.bat`, or:

```powershell
.\.venv\Scripts\python.exe app.py
```

Sample Excel pair: `samples\claims-source.xlsx` → `samples\claims-template.xlsx`.
