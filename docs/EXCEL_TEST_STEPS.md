# CMMDataGenerator: first test in Excel

The code is unchanged. `src/CMMDataGenerator.bas` has Windows (CRLF) line endings. The earlier copy had Unix (LF) line endings, and those can break the import.

## 1. Import
1. Open a **copy** of the workbook that holds the TMH and CLH feature lists. Save it as **.xlsm** (macro-enabled).
2. Press Alt+F11 to open the VBA editor. Choose File > Import File and pick `CMMDataGenerator.bas`.
3. Check that the module in the Project pane is named **CMMDataGenerator**, not "Module1". The code must start with `Option Explicit`, and the `Attribute VB_Name` line must not be visible. If it shows, the line endings were wrong: remove the module and import again.
4. Choose Debug > Compile VBAProject. If nothing appears, it compiled. If there is an error, note the message and the highlighted line.

## 2. First run (keep it small)
1. Alt+F8 > `GenerateCMMDataset` > Run.
2. Product: **3** (Both). Start and end dates: **two weeks** only, e.g. 01/12/2026 to 14/12/2026. Type dates as dd/mm/yyyy.
3. For each product, select the feature names (that column only, no header), then any cell in the Nominal, Upper Tol and Lower Tol columns. Tolerances must be deviations from nominal.
4. Minimum Cpk: 1.67. (There is no longer a mean-variation prompt.)
5. You should get the sheets TMH Data, CLH Data, TMH Check and CLH Check, then a summary box.

## 3. Things to check
- TMH Data / CLH Data: 84 parts each for 14 days. Each part has a date, time, die, MC_DATE as text, op labels like "30.4 F1", and a BENCHNUMBER shown as full text, not as 5.09E+18.
- Check sheets: Cpk status column (LOW is red), "Out of spec" should be 0, and "Finished in" (OP10/20/30).
- No #N/A columns. #N/A means a TP or concentricity group was invalid.
- Summary box: note "Skipped features", "Invalid TP groups", "DRF rows without axes" and "Could not reach required Cpk".
- Run it a second time on the same dates. It should ask before replacing the sheets. Check whether the filter buttons on the check sheets are still there.

## 4. Then a longer run
Try 3 months, and note the "Time taken" in the summary. Excel may show "Not responding" during the run. That is normal; let it finish.

## 5. Report back
- The compile result, or the error and its highlighted line
- For a runtime error: the number and text in the "macro stopped" box
- A screenshot of the summary box, plus anything that looks unrealistic
