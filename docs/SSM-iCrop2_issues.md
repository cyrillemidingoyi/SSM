# SSM-iCrop2: issues found in the VBA code

Issues found while converting and documenting SSM-iCrop2
(`excel/SSM-iCrop2/SSM-iCrop2_2023_2_20.xls`, macro `iCrop2`, module
`Module2`). Line numbers refer to `vba/SSM-iCrop2_2023_2_20/Module2.bas`.

The converted code reproduces every issue as it is, so that its results stay
identical to Excel. A fix belongs in the VBA of the workbook: once the
workbook is corrected and saved, `pipeline/sync.sh` regenerates the converted
code and the regression shows the changes.

Each issue has a reproducible demonstration with the CLI. The commands are
run from the project root, with the full workbook `SSM-iCrop2_2023_2_20` and
the scenario `wheat-GOL-irr` (row 8 of the `Run` sheet) simulated for one year
(`Run!B6 = 1`, `Manag!E5 = 1`), unless stated otherwise. With `SSM_DEBUG=1`,
`ssm run` also prints the line of the converted code where an error occurs.

## Summary

| # | issue | effect | severity |
|---|---|---|---|
| 1 | column 32 of `Crop` is labelled `FRTRL` but read as `HIMIN` | the yield depends on a parameter whose label is wrong | results |
| 2 | a season without sowing date stops the whole run (error 13) | `SearchDur` and `SimDoy = 400` cannot skip a season | crash |
| 3 | sowing rules 2 and 3 ignore `SearchDur` | the search can run to the end of the weather file | robustness |
| 4 | operator precedence in the runoff condition | irrigated rice loses its rain as curve-number runoff | results (rice) |
| 5 | `RfreeP` is overwritten with 5 | the `RfreeP` column of `Manag` has no effect | input ignored |
| 6 | `EET9` and `WI9` instead of `EET99` and `WI99` | none: the outputs are already cleared earlier | cosmetic |
| 7 | `WSFN` is set but never used | none | cosmetic |
| 8 | column E of `Run` is labelled `CropColNo` but holds a row number | misleading label | cosmetic |

## 1. Column `FRTRL` read as `HIMIN`

**Code** (lines 312 and 348):

```vba
HIMIN = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 32)
...
TRLDM = BSGDM * HIMIN
```

Column 32 (`AF`) of the `Crop` sheet is labelled `FRTRL`, the name SSM uses
for the fraction of biomass at beginning of seed growth translocated to the
grain. The code reads it into `HIMIN` and uses it as that fraction. The
behaviour matches the SSM meaning, but the name `HIMIN` (minimum harvest
index) does not.

**Demonstration**: grain yield of `wheat-GOL-irr` in 2010 for three values of
`Crop!AF72` (default 0.23):

```bash
ssm run SSM-iCrop2_2023_2_20 --set 'Run!B6=1' --set 'Manag!E5=1' --set 'Crop!AF72=0' --vars WGRN --out runs/issue1
```

| `Crop!AF72` | 0 | 0.23 (default) | 0.5 |
|---|---|---|---|
| grain yield, g/m² | 452.2 | 619.5 | 620.9 |

**To decide with the author**: which name is right. If the parameter is the
translocated fraction, rename `HIMIN` to `FRTRL` in the code; if a minimum
harvest index was intended, the formula needs to change.

## 2. A season without sowing date stops the whole run

**Code** (lines 687 or 963, then 1173):

```vba
' season not simulated: outputs set to empty strings
MXXLAI = "":   Ysalt = "":   Ywet = "": ...
...
If Ywet > 0 Then
```

When no sowing date is found within `SearchDur` days, or when a management
has `SimDoy = 400` (no simulation), the code sets the outputs to empty
strings and writes an empty row in `YearlyO`, as intended. But
`SummaryPrintOut` then compares `Ywet`, an empty string, with the number 0.
VBA cannot convert "" to a number: run-time error 13 (type mismatch). The
macro stops, and the other scenarios and years are not simulated.

**Demonstration**: sowing rule 6 (5-day rain above `SowWat`) with an
impossible threshold, and `SimDoy = 400`:

```bash
SSM_DEBUG=1 ssm run SSM-iCrop2_2023_2_20 --set 'Run!B6=1' --set 'Manag!E5=1' \
  --set 'Manag!C5=6' --set 'Manag!K5=10000' --set 'Manag!H5=30' --no-workbook --out runs/issue2
SSM_DEBUG=1 ssm run SSM-iCrop2_2023_2_20 --set 'Run!B6=1' --set 'Manag!E5=1' \
  --set 'Manag!F5=400' --no-workbook --out runs/issue2b
```

Both stop with `Run-time error '13': Type mismatch` in `SummaryPrintOut`.

**Suggested fix**: test for the empty value first, for example
`If Ywet <> "" Then If Ywet > 0 Then ...`, and check the other statements of
`SummaryPrintOut` that use the outputs of a skipped season.

## 3. Sowing rules 2 and 3 ignore `SearchDur`

**Code** (rules 2 and 3, lines 758 to 817): the loops test
`If CumFind > SearchDur Then MAT = 1` but never increment `CumFind`. Rules 1,
4, 5, 6 and 7 do (`CumFind = CumFind + 1`).

**Effect**: when the condition (rain-free period and temperature above or
below `SowTmp`) is never met, the search does not stop after `SearchDur`
days: it goes on through the following years until the condition is met, or
until the end of the weather file, where Excel stops with error 1004.

**Demonstration**: rule 3 with a temperature that is never reached:

```bash
ssm run SSM-iCrop2_2023_2_20 --set 'Run!B6=1' --set 'Manag!E5=1' \
  --set 'Manag!C5=3' --set 'Manag!J5=-50' --set 'Manag!H5=30' --no-workbook --out runs/issue3
```

The run reads the whole weather file and stops with error 1004. With rule 6
and an impossible condition (issue 2), the search stops after `SearchDur`
days as intended.

**Suggested fix**: add `CumFind = CumFind + 1` in the loops of rules 2 and 3.
Because of issue 2, a season skipped this way then stops the run until issue 2
is fixed too.

## 4. Operator precedence in the runoff condition

**Code** (line 552):

```vba
'--- from rainfed & irrigated lands except RICE
If water = 1 Or water = 2 And minWH = 0 Then
```

`And` binds tighter than `Or`: the condition reads
`water = 1 Or (water = 2 And minWH = 0)`. Curve-number runoff is therefore
computed for irrigated rice (`water = 1`, `minWH` > 0), although the comment
excludes rice. Rainfed rice is excluded.

**Demonstration**: scenario `rice-MAZ-irr` (row 13 of `Run`, management row
10 with `minWH` = `maxWH` = 50 mm), 2010:

```bash
ssm run SSM-iCrop2_2023_2_20 --set 'Run!B5=13' --set 'Run!B6=1' --set 'Manag!E10=1' --vars CRAIN,CRUNOF,WGRN --out runs/issue4
```

| `Manag!L10` (`water`) | rain, mm | runoff, mm | irrigation, mm | grain yield, g/m² |
|---|---|---|---|---|
| 1, irrigated | 70.9 | 70.9 | 711.0 | 619.8 |
| 2, rainfed | 70.9 | 0 | 0 | 25.8 |

Under irrigation, all the season's rain is lost as runoff from the ponded
field, and is replaced by irrigation.

**Suggested fix**: `If (water = 1 Or water = 2) And minWH = 0 Then`.

## 5. `RfreeP` is overwritten

**Code** (lines 95 and 96):

```vba
RfreeP = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 9)
RfreeP = 5
```

The length of the rain-free period of the sowing rules is always 5 days; the
`RfreeP` column (`I`) of the `Manag` sheet has no effect.

**Demonstration**: the sowing day of `wheat-GOL-irr` in 2010 (rule 3) is the
same, day 311, with `Manag!I5` = 1, 20 or empty.

```bash
ssm run SSM-iCrop2_2023_2_20 --set 'Run!B6=1' --set 'Manag!E5=1' --set 'Manag!I5=20' --vars WGRN --out runs/issue5
```

**To decide with the author**: remove line 96 to use the column, or remove
the column. Note that the rules also store only 5 days of rain and
temperature (`R1` to `R5`, `T1` to `T5`): a period longer than 5 days would
need more changes.

## 6. `EET9` and `WI9`

**Code** (line 1099), for a season without yield:

```vba
Ysalt = "": Ywet = "": HI99 = "": ET99 = "": EET9 = "":
RUE99 = "": WI9 = "":  Ft99 = "": TE99 = ""
```

`EET9` and `WI9` should be `EET99` and `WI99`, the variables written in
`YearlyO`. The typo has no effect: a season without yield only happens when
the season is skipped (no sowing date, or `SimDoy = 400`), and the code that
skips it (lines 686 and 962) already sets `EET99` and `WI99` to empty. This
was checked with SSM-iCrop2N, where a skipped season does not stop the run:
its `E/ET` output is empty, not the value of the previous season.

## 7. `WSFN` is never used

Line 669 sets `WSFN = 0` in case of waterlogging, but SSM-iCrop2 does not
simulate nitrogen and nothing reads `WSFN`. No effect; the line comes from
SSM, where `WSFN` limits N uptake.

## 8. `CropColNo` holds a row number

Column E of the `Run` sheet is labelled `CropColNo`, but the code (line 38)
uses its value as the row of the crop in the `Crop` sheet, where each crop is
a row and each parameter a column. No effect; the label is misleading when
preparing scenarios.

## SSM-iCrop2N

The same checks were made on SSM-iCrop2N
(`excel/SSM-iCrop2N/SSM-iCrop2N_2022_05_29.xls`, macro `iCrop2N`, version of
29 May 2022), with the same demonstrations on the scenario `wheat-GOL-irr`.
Line numbers refer to `vba/SSM-iCrop2N_2022_05_29/Module2.bas`.

| # | issue | in SSM-iCrop2N | evidence |
|---|---|---|---|
| 1 | column 32 `FRTRL` read as `HIMIN` | **yes**: lines 350 (read) and 385 (use) | grain yield 452.2 g/m² with `Crop!AF72 = 0`, 619.5 with the default |
| 2 | a season without sowing date stops the run | **no**: the season is skipped at lines 1080 (`SimDoy = 400`) and 1377 (no sowing date), then `SummaryPrintOut` (line 1514) only tests `If WGRN = ""` (line 1528) | no water footprint block, hence no `If Ywet > 0`: a skipped season (rule 6 with an impossible condition, or `SimDoy = 400`) gives an empty `YearlyO` row and the run goes on |
| 3 | sowing rules 2 and 3 ignore `SearchDur` | **yes**: rule 2 (line 1165) tests `CumFind` at line 1191 and rule 3 (line 1196) at line 1222, but neither loop increments it; the loops end at lines 1193 and 1224 | rule 3 with `SowTmp = -50` reads the whole weather file and stops with error 1004 |
| 4 | operator precedence in the runoff condition | **no**: line 611 | the curve-number runoff is computed for rainfed land only (`If water = 2 Then`); the condition with the precedence issue appeared in SSM-iCrop2 when runoff was extended to irrigated land (20 February 2023) |
| 5 | `RfreeP` overwritten with 5 | **yes**: lines 107 (read) and 108 (overwritten) | sowing day 311 with `Manag!I5` = 1 or 20 |
| 6 | `EET9` and `WI9` | **yes, without effect**: lines 1529 and 1530; `EET99` and `WI99` are already cleared at lines 1089 and 1377 | the `E/ET` output of a skipped season is empty |
| 7 | `WSFN` never used | **no**: set at lines 698 and 703, used at lines 830 and 878 | `WSFN` limits nitrogen uptake and fixation of legumes |
| 8 | `CropColNo` holds a row number | **yes**: read as the crop row at line 37 | same header in the `Run` sheet |

Issues 1, 3 and 5 are therefore common to both versions. Because SSM-iCrop2N
does not stop on a skipped season, issue 3 is its only way to stop a run on
the sowing date: with rules 2 and 3, a condition that is never met still makes
the run read to the end of the weather file.

