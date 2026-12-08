# Biotite Fe³⁺ calculator

Takes a raw JEOL microprobe export and runs every biotite analysis through the
eight stoichiometric Fe³⁺ estimates from `Biotite_Fe_calculator.xls`. The
result is an Excel workbook.

## Output

`<your file>_FeCalc.xlsx`, saved next to the input, with these tabs:

| Tab | Contents |
|---|---|
| **Summary** | Fe³⁺ (apfu) and Fe³⁺/ΣFe from all 8 methods for each analysis, plus the highest lower bound and the lowest upper bound |
| **Input data** | The oxide wt% used in the calculation. Negatives set to 0 are shown in grey |
| **All Ferrous Iron** … **A-site full** | One tab per method (each "box" of the spreadsheet): full cation formula, running sums, final O, Fe³⁺/ΣFe and recalculated FeO / Fe₂O₃ / total |
| **About** | Settings, notes and the bugs fixed relative to the spreadsheet |

On every tab, rows are grouped by the `Un` number, and each group ends with
mean and 1σ rows. Analyses whose oxide total (H₂O included) falls outside
96–101.5 wt% are flagged in red and left out of the group statistics.

The 8 methods:

| Tab | Constraint | Fe³⁺ bound |
|---|---|---|
| All Ferrous Iron | all Fe as Fe²⁺ | lower |
| All Ferric Iron | all Fe as Fe³⁺ | upper |
| No phengite component | Sum Si = 3 | lower |
| Maximum Si (no tetrahedral Al) | Sum Si = 4 | lower |
| Al fills the dioctahedral sites | Sum Al = 6 | upper |
| No trioctahedral substitutions | Sum Mg = 6 | upper |
| Octahedral sites full | Sum Mg = 7 | lower |
| A-site full | K + Na + Ca = 1 | upper |

## Setup (once)

1. Install Python 3 from <https://www.python.org/downloads/>. On Windows, tick
   **"Add python.exe to PATH"** during installation.
2. Download this repository (green **Code** button → **Download ZIP**) and unzip it.

The launchers install the one package they need (`openpyxl`) the first time
you run them.

## Running it

- **Mac:** double-click `Run Biotite Calculator (Mac).command` and choose the
  JEOL export. The first time, macOS may block it: right-click the file →
  **Open** → **Open**. If it says "permission denied", run
  `chmod +x "Run Biotite Calculator (Mac).command"` once in Terminal.
- **Windows:** double-click `Run Biotite Calculator (Windows).bat` and choose
  the file, or drag the export onto the `.bat`.
- **Terminal (either system):**

  ```bash
  python biotite_calc.py "path/to/export.xlsx"
  ```

  Options: `-o output.xlsx`, `--sheet NAME`, `--min-total 96`, `--max-total 101.5`, `--open`.

## What the input must look like

This is the JEOL export as it comes off the instrument (`.xlsx`, `.xls`,
`.csv` or tab-separated `.txt`), or a compiled workbook with the same columns.

**Which sheet is read:** a sheet named `working` if the file has one; otherwise the first sheet that
holds a JEOL table. Use `--sheet NAME` to pick another. The sheet used is listed on the output's
*About* tab.

The table needs:

- a header row whose first cell is `SAMPLE`
- oxide columns named like `SiO2 WT%`, ` FeO WT%`, `H2O WT%`. Columns are
  matched by name, so their order doesn't matter
- sample names like `Un   14  SAMPLE-1_ROI-1_Biotite`

Only `Un` rows are processed. The script reads SiO₂, TiO₂, Al₂O₃, FeO, MnO,
MgO, CaO, Na₂O, K₂O and H₂O. Cr₂O₃ is ignored. FeO is treated as total Fe.

**Every `Un` row is assumed to be biotite.** If an export also contains garnet
or other minerals, remove those rows first.

## Notes on the method

- Analyses are normalised to 11 anhydrous oxygens, with H fixed at 2 apfu.
- In the six constraint methods, cations are scaled to meet the constraint.
  Fe²⁺ is then converted to Fe³⁺ until the formula holds 11 O, with
  Fe³⁺ = 2 × (11 − O), capped at total Fe and floored at 0. The *Note* column
  says when the cap or the floor was applied.
- The spreadsheet was adapted from a muscovite (dioctahedral) calculator. The
  Sum Si = 3, Sum Si = 4, Sum Al = 6 and Sum Mg = 6 constraints assume a
  dioctahedral mica, so treat them with caution for biotite.

### Bugs in the spreadsheet that are fixed here

1. **Sum Si = 4:** only Si was scaled to 4. The other cations, and the Fe³⁺
   step, used the Sum Si = 3 box's numbers.
2. The summary cell for Sum Si = 4 displayed the Sum Si = 3 result.
3. The summary cell for Sum Al = 6 displayed Fe²⁺ instead of Fe³⁺.
4. **A-site full:** the box held typed-in numbers from an old analysis instead
   of being linked to the input.
5. "Sum Na" in the All Ferric box added the wrong column. This was display only.

## Tests

```bash
python -m unittest discover tests
```

The tests check the results against the numbers the original spreadsheet
produced (10 decimal places) and run a full synthetic export end to end.
