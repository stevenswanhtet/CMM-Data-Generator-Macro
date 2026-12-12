# CMM Data Generator (Excel VBA macro)

Excel VBA module that generates realistic synthetic CMM data for the MHEV transmission housing (TMH) and clutch housing (CLH), in the Final_Format.xlsx layout.

- `src/CMMDataGenerator.bas` is the module. It must keep its Windows (CRLF) line endings, otherwise the VBA editor may import it wrongly. `.gitattributes` stops git from converting them.
- `docs/HANDOFF.md` describes how it works: schedule, generation rules and finishing-operation logic.
- `feature-lists/` holds the macro's inputs: `TMH FEATURE LIST.xlsx` (335 features, names in A2:A336) and `CLUTCH FEATURE LIST.xlsx` (454 features, names in A2:A455). The columns are Labels, Nominal, Upper Tol and Lower Tol, and the tolerances are deviations from nominal.
- `docs/EXCEL_TEST_STEPS.md` explains how to import it, run it and check the results.

Status: it has not been run in Excel yet. A static review found no compile problems.

Run: open a macro-enabled workbook (.xlsm), import the .bas in the VBA editor (Alt+F11, then File > Import File), and run `GenerateCMMDataset`.
