# SSM_allcrop_fababean_may2020: issues found in the VBA code

Issues found while documenting SSM_allcrop_fababean_may2020
(`excel/SSM-iCrop3/SSM_allcrop_fababean_may2020.xlsm`, macro `iCrops`, module
`Module2`). Line numbers refer to `vba/SSM_allcrop_fababean_may2020/Module2.bas`.
The model itself is described in
[`SSM_allcrop_fababean_may2020_Process_Graph.md`](SSM_allcrop_fababean_may2020_Process_Graph.md).

The converted code reproduces every issue as it is, so that its results stay
identical to Excel. A fix belongs in the VBA of the workbook: once the
workbook is corrected and saved, `pipeline/sync.sh` regenerates the converted
code and the regression shows the changes.

The demonstrations use the scenario saved in the workbook,
`Rabat_NI_Aguadulce` (faba bean, column P of the `Crop` sheet, Rabat, sown on
day 336 of 2014), changing one cell at a time with `--set`. The crop of the
scenario is changed with `Run!E8`, the column of the crop in the `Crop` sheet:
4 (column D) for wheat, 28 (column AB) for maize. Commands are run from the
project root.

## Summary

| # | issue | effect | demonstrated |
|---|---|---|---|
| 1 | `IRUE2` is read but never used | a second RUE after beginning of seed growth has no effect | yes |
| 2 | `TP2` instead of `TP2D` in the maize temperature response | above `TP2D`, maize develops too slowly | yes |
| 3 | `StopDap` compared with the day of year for wheat | wheat is stopped on a calendar day, the other crops after a number of days | yes |
| 4 | fixation `BNF` not reset before seed growth | cumulative N fixation of legumes could be overestimated | no: not observed in the saved scenario |
| 5 | `bdEM` instead of `bdEMR` | none | not needed |
| 6 | cuticular loss with the daily VPD in hourly mode | the survival rule is inactive when `vpdtp = 2` | not needed |

## 1. `IRUE2` is never used

**Code** (lines 896, 897 and 918):

```vba
IRUE1 = ThisWorkbook.Worksheets("Crop").Cells(23, CropColNo)
IRUE2 = ThisWorkbook.Worksheets("Crop").Cells(24, CropColNo)
...
If bd < bdBSG Then RUE = IRUE1 * TCFRUE * WSFG Else RUE = IRUE1 * TCFRUE * WSFG
```

Both branches use `IRUE1`, and the test compares the daily increment `bd`
with a stage threshold (`CBD` was probably intended). A different RUE after
beginning of seed growth, row 24 of the `Crop` sheet, was probably intended.

**Demonstration**: grain yield of the faba bean scenario with `Crop!P24` at
its value, 1.85, and at 3:

```bash
ssm run SSM_allcrop_fababean_may2020 --set 'Crop!P24=3' --vars WGRN --out runs/issue1
```

| `Crop!P24` (`IRUE2`) | 1.85 | 3 |
|---|---|---|
| grain yield, g/m² | 586.98 | 586.98 |

**Suggested fix**: `If CBD < bdBSG Then RUE = IRUE1 * ... Else RUE = IRUE2 * ...`,
after checking with the author that this is the intended meaning.

## 2. `TP2` in the maize temperature response

**Code** (line 458), maize branch of `PhenologyBD`:

```vba
ElseIf TMP > TP2D And TMP < TCD Then
   tempfun = ((TCD - TMP) / (TCD - TP2))
```

`TP2` is never set (0): above the upper optimum `TP2D`, the response is
`(TCD − TMP) / TCD` instead of `(TCD − TMP) / (TCD − TP2D)`, much lower. The
same typo exists in SSM `pheno_bd` and `pheno_bd_vz`. The wheat branch uses a
beta function and the legume branch the correct formula.

**Demonstration**: with the default maize parameters (`TP2D` = 37 °C), mean
temperatures above 37 °C are rare at Rabat. With the optimum lowered to
12-14 °C (`Crop!AB70 = 12`, `Crop!AB71 = 14`), the response computed by the
model on the first days after sowing matches the faulty formula:

```bash
ssm run SSM_allcrop_fababean_may2020 --set 'Run!E8=28' --set 'Crop!AB70=12' --set 'Crop!AB71=14' \
  --table DailyO --vars TMP,DTU --out runs/issue2
```

| DAP | TMP, °C | response from `DTU` | expected | with `TP2 = 0` |
|---|---|---|---|---|
| 1 | 15.9 | 0.647 | 0.939 | 0.647 |
| 2 | 15.8 | 0.649 | 0.942 | 0.649 |
| 3 | 14.5 | 0.678 | 0.984 | 0.678 |

**Suggested fix**: replace `TP2` by `TP2D` (line 458). The commented-out
dent-like function of the wheat branch (line 337) has the same typo.

## 3. `StopDap` compared with the day of year for wheat

**Code**: the wheat branch tests `If DOY = StopDap Then` (line 396), the maize
and legume branches `If DAP = StopDap Then` (lines 554 and 674). According to
the header of the macro (19 June 2017, modified 31 October by HM), `StopDap`
is the number of days after sowing at which the crop is removed.

**Demonstration**: with `StopDap = 100` (`Manag!G17`):

```bash
ssm run SSM_allcrop_fababean_may2020 --set 'Manag!G17=100' --vars WGRN --out runs/issue3_legume
ssm run SSM_allcrop_fababean_may2020 --set 'Run!E8=4' --set 'Manag!G17=100' --vars WGRN --out runs/issue3_wheat
```

| crop | stopped on | days after sowing |
|---|---|---|
| faba bean | day 71 of 2015 | 100 |
| wheat | day 100 of 2015 | 129 |

**Suggested fix**: `If DAP = StopDap Then` in the wheat branch.

## 4. Fixation not reset before seed growth (to check)

**Code** (line 1515), vegetative branch of `PlantN`:

```vba
If NUP > SNAVL Then BNF = NUP - SNAVL
If BNF < 0 Then BNF = 0
CUMBNF = CUMBNF + BNF
```

`BNF` is only set when uptake exceeds the soil supply. On a day when it does
not, `BNF` keeps the value of the previous day, which is added again to the
cumulative fixation `CUMBNF`. The seed-growth branch sets `BNF` every day.
The same code is in SSM-iCrop2N (line 835).

**Check**: in the saved faba bean scenario, no day before seed growth has
fixation added while uptake is below the soil supply of the previous day: the
case does not occur there, and cumulative fixation (27.8 g N/m²) is not
affected. It can occur in a scenario where soil N becomes sufficient again
after fixation has started, for example after a fertiliser application.

**Suggested fix**: `BNF = 0` before the test.

## 5. `bdEM` is undefined

Line 1003, `If CBD < bdEM Or CBD > bdTSG Then DDMP = 0`, uses `bdEM`, never
set (0), instead of `bdEMR`. No effect: `RUE` is already set to 0 before
emergence (line 922).

## 6. Survival rule in hourly mode

The cuticular loss of the survival rule (line 1385,
`TRSUR = LAI * EPCOND * VPD * ...`) uses the daily `VPD`, computed in
`SoilWater` only when `vpdtp = 1`. With hourly transpiration (`vpdtp = 2`),
`VPD` is not computed, and the rule does not apply.
