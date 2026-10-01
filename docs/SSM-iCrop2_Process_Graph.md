# SSM-iCrop2: model workflow and process calls

This document maps the processes of SSM-iCrop2 (A. Soltani, version of
20 February 2023, `excel/SSM-iCrop2/SSM-iCrop2_2023_2_20.xls`, macro
`iCrop2`) as they are implemented in the VBA code, and therefore in the
converted code. Like [`SSM_Process_Graph.md`](SSM_Process_Graph.md), it is an
implementation map read from the code, not an independent description of the
science.

## SSM-iCrop2 compared with SSM

SSM-iCrop2 keeps the approach of the SSM models (thermal time, radiation use
efficiency, transpiration efficiency, "bucket" soil water balance, water-stress
factors driven by the fraction of transpirable soil water), but several
processes are formulated differently. The comparison is with the most complete
SSM model, `nlm_layer` (macro `nlm_L`).

| process | SSM (`nlm_L`) | SSM-iCrop2 (`iCrop2`) |
|---|---|---|
| scope | one crop, one site, one season | scenarios (location × management × soil × crop) over several years, field crops, forages, trees, rice |
| inputs | sheets Run, Crops (column B), Soils, Weather | sheets Run, Location, Manag, Soil, Crop (one crop per row); one weather workbook per station |
| phenology | thermal time `CTU` against stage thresholds `tuEMR`...`tuMAT` | normalised development stage `NDS = CTU / tuHAR`, stages as fractions `frEMR`, `frBSG`, `frTSG`, `frPM`, harvest at `NDS = 1` |
| sowing date | fixed (year and DOY) | fixed or searched with 8 rules (rain-free period, temperature, soil moisture, rain), bud burst for trees |
| leaf area | node appearance, plant leaf area `PLACON × MSNN^PLAPOW`, then leaf mass × `SLA`; linked to plant N | logistic curve of `NDS` scaled by `LAIMX`, power-law senescence after `frBLS`; frost and heat damage |
| dry matter | `SRAD × 0.48 × FINT × RUE × WSFG`, RUE function of temperature | same, with an effect of atmospheric CO₂ (C3/C4) on RUE and on transpiration efficiency |
| yield | partitioning of daily growth to leaves and stems, seed growth `(DDMP + TRANSL) × GCC` | harvest index increasing linearly with thermal time up to `HImax`, with translocation; salinity correction and fresh-weight yield |
| soil water | 1 to 10 layers (`nlm_layer`) | root zone + top layer + 60 cm layer, water below the roots; rice ponding |
| runoff | SCS curve number on the top layers | curve number adjusted for slope, crop cover and soil moisture, plus saturation excess |
| nitrogen | plant and soil N (legume, non-legume) | not simulated (water-limited model; SSM-iCrop2N adds N) |
| other | snow and vernalization only in `pheno_bd_vz` | snow, climate-change offsets on temperature and rain, forage clippings and alfalfa dormancy, green/blue water footprint, water productivity indices |

## Main program

```mermaid
flowchart TB
    START(["Macro iCrop2"]) --> SCN{"for each scenario<br/>rows of sheet Run"}
    SCN --> OPEN["read Location, Manag, Soil, Crop rows<br/>open the weather workbook"]
    OPEN --> HDR["Headers"]
    HDR --> YR{"for each year<br/>Manag yrno"}
    YR --> LMI["LocManagInputs<br/>site, management, initial values"]
    LMI --> FSD["FindSimSowDate<br/>start of simulation, sowing date<br/>(soil water already simulated)"]
    FSD --> W

    subgraph DAY["Daily loop: Do Until MAT = 1"]
        W["Weather<br/>next weather row,<br/>climate change offsets, snow"] --> PH["PhenologyBD"]
        PH --> LAI["CropLAI"]
        LAI --> DMP["DMProduction<br/>growth, yield, clippings"]
        DMP --> WSW{"water = 1 or 2"}
        WSW -- "yes" --> SW["SoilWater"]
        WSW -- "no" --> OUT
        SW --> OUT["DailyPrintOut<br/>sheet DailyO, only for<br/>1 scenario × 1 year"]
    end

    OUT --> MAT{"MAT = 1 ?<br/>NDS ≥ 1, StopDoy,<br/>dormancy"}
    MAT -- "no" --> W
    MAT -- "yes" --> SUM["SummaryPrintOut<br/>one row of sheet YearlyO"]
    SUM --> NEXTY["Pyear + 1"]
    NEXTY --> YR
    YR -- "all years done" --> CLOSE["close the weather workbook"]
    CLOSE --> SCN
    SCN -- "all scenarios done" --> END(["End"])
```

Each process initialises itself on its first call of the season (`iniPheno`,
`iniLAI`, `iniDMP`, `iniSW`), reading its parameters from the row of the crop
or soil of the scenario. `LocManagInputs` resets these flags every year.

### Scenario, location and management

| sheet | row given by | used for |
|---|---|---|
| `Run` | scenario row (`B5` = first row, `B6` = number of scenarios) | location, management, soil and crop rows |
| `Location` | `LocRowNo` | latitude, `VPDF`, weather file and sheet, first weather row, `tchng` (°C added to temperatures), `pchng` (factor on rain), `CO2` (ppm) |
| `Manag` | `MangRowNo` | `FixFind` (sowing rule), `Fyear`, `yrno`, `SimDoy`, `Fpdoy`, `SearchDur`, `SowTmp`, `SowWat`, `water`, `IRGLVL`, initial soil water `MAI1`, `MAI`, `StopDoy`, `ClipNo`, rice water heights `minWH`, `maxWH` |
| `Soil` | `SoilRowNo` | depth, top layer, albedo, curve number, drainage, water limits, slope, salinity `EC` |
| `Crop` | `CropRowNo` | all crop parameters, one per column |

### Switches

| input | value | effect |
|---|---|---|
| `water` (`Manag` column L) | 0 | potential production: `SoilWater` is not called, water-stress factors stay at 1 |
|  | 1 | irrigated: refill to field capacity when `FTSW ≤ IRGLVL`, until `0.95 × frPM`; rice: refill to `maxWH` when ponding falls below `minWH` |
|  | 2 | rainfed |
| `minWH` > 0 | | rice: ponding water balance, no saturation runoff |
| `ClipNo` > 0 | | forage: the season restarts after each harvest, up to `ClipNo` harvests |
| `SimDoy` = 400 | | no simulation for this management (empty YearlyO row) |

## Process interactions

Solid arrows are same-day flows, dashed arrows values from the previous day.

```mermaid
flowchart LR
    subgraph INPUTS["Inputs"]
        LOC["Location<br/>tchng, pchng, CO2, VPDF"]
        WEA["Weather workbook<br/>SRAD, TMAX, TMIN, RAIN"]
        MAN["Manag<br/>sowing rule, water,<br/>irrigation, clippings"]
        CRP["Crop row<br/>crop parameters"]
        SOL["Soil row<br/>water limits, CN,<br/>slope, EC"]
    end

    subgraph CROP["Crop"]
        PH["Phenology<br/>DTU, CTU, NDS, stages"]
        LAI["Leaf area<br/>logistic growth, senescence,<br/>frost, heat"]
        DMP["DM production<br/>FINT, RUE, CO2, DDMP"]
        YLD["Yield<br/>HI, SGR, TRANSL"]
    end

    subgraph WATER["Soil water"]
        SW["SoilWater<br/>roots, irrigation, runoff,<br/>PET, evaporation,<br/>transpiration, drainage"]
        WSF["Stress factors<br/>WSFDS, WSFL, WSFG"]
        WF["Water footprint<br/>green and blue"]
    end

    SUMO["Yearly summary<br/>salinity, fresh yield,<br/>RUE, TE, WI, Ft"]

    LOC -->|"tchng, pchng"| WEA
    WEA --> CROP
    WEA --> WATER
    LOC -->|"CO2"| CROP
    LOC -->|"CO2, VPDF"| WATER
    CRP --> CROP
    CRP --> WATER
    MAN --> WATER
    SOL --> WATER
    SOL -->|"EC"| SUMO

    PH -->|"NDS, DTU"| LAI
    PH -->|"NDS, DTU"| YLD
    LAI -->|"LAI"| DMP
    DMP -->|"DDMP"| YLD

    PH -->|"NDS, DTU"| SW
    LAI -->|"LAI"| SW
    DMP -->|"DDMP"| SW
    SW --> WSF
    SW --> WF
    WSF -.->|"WSFDS"| PH
    WSF -.->|"WSFL, WSFDS"| LAI
    WSF -.->|"WSFG"| DMP

    YLD --> SUMO
    SW --> SUMO
```

## Daily sequence

| # | process | main reads | main writes |
|---|---|---|---|
| 1 | `Weather` | next row of the weather sheet, `tchng`, `pchng` | `SRAD`, `TMAX`, `TMIN`, `RAIN`, `TMP`, `SNOW` |
| 2 | `PhenologyBD` | `TMP`, `WSFDS` | `DTU`, `CTU`, `NDS`, `DAP`, `dtBSG`, `dtTSG`, `dtHAR`, `MAT`, sums of weather per period |
| 3 | `CropLAI` | `NDS`, `WSFL`, `WSFDS`, `TMIN`, `TMAX` | `GLAI`, `DLAI`, `LAI`, `BLSLAI`, `MXXLAI` |
| 4 | `DMProduction` | `TMP`, `SRAD`, `LAI`, `WSFG`, `NDS`, `DTU` | `RUE`, `FINT`, `DDMP`, `SGR`, `TRANSL`, `WVEG`, `WGRN`, `WTOP`, `HI` |
| 5 | `SoilWater` | weather, `NDS`, `DTU`, `DDMP`, `LAI` | soil water stores, `RUNOF`, `PET`, `SEVP`, `TR`, `IRGW`, `DEPORT`, `WSFL`, `WSFG`, `WSFDS`, green and blue water |
| 6 | `DailyPrintOut` | all of the above | one row of `DailyO`, only for 1 scenario × 1 year |

## Processes

### Sowing date (`FindSimSowDate`)

The simulation starts on `SimDoy` of `Fyear`; the soil water balance runs
from that day, so that the soil water at sowing depends on the weather before
sowing. The sowing date then depends on `FixFind` (`Manag` column C):

| `FixFind` | sowing day |
|---|---|
| 0 | fixed: `Fpdoy` |
| 1 | from `Fpdoy`, the 5th day of a 5-day rain-free period |
| 2 | idem, with a 5-day mean temperature above `SowTmp` |
| 3 | idem, with a 5-day mean temperature below `SowTmp` |
| 4 | first day when the top-layer `FTSW1` reaches `SowWat` |
| 5 | first day when the top-layer `FTSW1` falls below `SowWat` |
| 6 | first day when 5-day rain reaches `SowWat` mm |
| 7 | idem, with a 5-day mean temperature below `SowTmp` |
| 91 | trees: bud burst when degree-days above `TBD` since 1 January reach `ForcReq` |

When the window `SearchDur` passes without the condition being met, the
season is not simulated and its `YearlyO` row is left empty.

### Weather

Temperatures are shifted by `tchng` and rain multiplied by `pchng`
(`Location` sheet), for climate-change scenarios. Snow accumulates when
`TMAX ≤ 1 °C` and melts at `TMAX + 0.4 × RAIN` mm per day, the melt being
added to rain.

### Phenology (`PhenologyBD`)

Thermal time with four cardinal temperatures (`TBD`, `TP1D`, `TP2D`, `TCD`):
`DTU = (TP1D − TBD) × tempfun(TMP)`, multiplied after emergence by the water
stress factor `WSFDS` (drought accelerates development). The normalised
development stage is `NDS = CTU / tuHAR`, and the stages are fractions of
`tuHAR`:

```text
sowing ─▶ EMR (frEMR) ─▶ BSG (frBSG) ─▶ TSG (frTSG) ─▶ PM (frPM) ─▶ harvest (NDS = 1)
          emergence      beginning of     end of seed    physiological
                         seed growth      growth         maturity
```

`dtBSG`, `dtTSG` and `dtHAR` are the days after sowing to these stages. The
season also ends on the day `StopDoy`. Weather sums (rain, mean temperatures,
radiation, evapotranspiration) are kept for three periods: sowing to harvest,
sowing to BSG, BSG to harvest.

### Leaf area (`CropLAI`)

- **Growth** between `frEMR` and `frBLS`: a logistic curve of `NDS`,
  `LAI = NDS / (NDS + exp(AL − BL × NDS)) × LAIMX`, whose shape is set by two
  points (`x1`, `y1`) and (`x2`, `y2`) given as fractions of `LAIMX`. The
  daily increase is multiplied by `WSFL`.
- **Senescence** after `frBLS` (beginning of leaf senescence): the LAI reached
  at `frBLS` declines as `((1 − NDS) / (1 − frBLS))^SRATE`, the daily decrease
  multiplied by `WSFDS`.
- **Frost**: below `FrzTh`, a fraction `(FrzTh − TMIN) × FrzLDR` of the LAI is
  lost.
- **Heat**: above `HeatTh`, senescence is multiplied by
  `1 + (TMAX − HeatTh) × HtLDR` (Sirius formulation).

### Dry-matter production (`DMProduction`)

`DDMP = SRAD × 0.48 × FINT × RUE`, with `FINT = 1 − exp(−KPAR × LAI)` and
`RUE = IRUE × TCFRUE(TMP) × WSFG`, zero before emergence and after
physiological maturity. CO₂ acts on `IRUE` through
`1 + C3/C4 × log10(CO2 / 330)`, relative to 385 ppm (parameter `C3/C4` of the
`Crop` sheet, larger for C3 crops).

### Yield (`DMProduction`)

From `frBSG` to `frTSG`, the harvest index increases linearly with thermal
time, `DHI = PDHI × DTU` with `PDHI = HImax / (tuHAR × (frTSG − frBSG))`, and
seed growth is `SGR = DHI × (WTOP + DDMP) + DDMP × HI`, stopped when
`HI ≥ HImax`. When seed growth exceeds the day's production, the difference
is translocated from a reserve set at BSG (`WTOP` at BSG × the parameter read
in column 32 of `Crop`, see below). `GCC` converts biomass to seed mass.

### Forages

With `ClipNo` > 0, the crop is harvested at the end of each cycle and the
cycle restarts (phenology and LAI reset), up to `ClipNo` harvests. Alfalfa
goes dormant, which ends the season, when `TMIN < −2.8 °C` after day 166;
the day is reported as `DorDoy`.

### Soil water (`SoilWater`)

Three overlapping stores are followed: the root zone (`ATSW`, depth
`DEPORT`), the top layer (`ATSW1`, depth `DEP1`) for evaporation and sowing
rules, and the top 60 cm (`ATSW60`) for runoff. The water below the roots,
`WSTORG`, is added to the root zone as roots grow.

1. **Drainage** of each store above field capacity, with the factor `DRAINF`.
2. **Irrigation** (`water = 1`): refill the root zone to field capacity when
   `FTSW ≤ IRGLVL`, until `0.95 × frPM`; rice: refill to `maxWH` when the
   ponding depth falls below `minWH`.
3. **Root growth** between `frBRG` and `frTRG`, at a rate per degree-day that
   brings the roots from their initial depth to `MEED` over that period, while
   the crop grows and water remains below the roots.
4. **Runoff**: curve number adjusted for slope and crop cover, with a
   retention that decreases as the top 60 cm get wetter, plus saturation
   excess of the top 60 cm (factor `SDRAINF`), not for rice.
5. **Potential ET**: equilibrium evaporation × 1.1 with corrections above
   34 °C and below 5 °C, as in SSM; the crop cover used is the LAI, held at
   its value at `frBLS` afterwards (at least 1 for deep-rooted crops).
6. **Soil evaporation**: two-stage, as in SSM.
7. **Transpiration**: `TR = DDMP × VPD / TEC`, with `TEC` adjusted for CO₂
   like RUE.
8. **Update** of the three stores.
9. **Stress factors** from `FTSW` of the root zone: `WSFL` and `WSFG` decline
   below `WSSL` and `WSSG`, `WSFDS = (1 − WSFG) × WSSD + 1`; waterlogging
   (root zone above 99 % of saturation, not for rice) stops growth.

### Water footprint

Soil water, drainage, runoff, evaporation and transpiration are split into
green (rain) and blue (irrigation) water in proportion to their origin
(Hoekstra, 2019); the yearly output gives evaporation and transpiration of
each origin.

### Yearly summary (`SummaryPrintOut`)

- **Salinity**: yield is reduced by `SaltSlope` % per dS/m of soil `EC` above
  `SaltTH`.
- **Fresh yield** `Ywet`, in kg/ha, from the dry yield and the moisture
  content `MC%`.
- **Indices**: harvest index, evapotranspiration and its evaporation share,
  cumulative intercepted radiation, RUE, water input `WI`, fraction
  transpired `Ft`, transpiration efficiency `TE`.
- **Weather** of the three periods.

## Time lags

| used by | value | computed by |
|---|---|---|
| `PhenologyBD` | `WSFDS` | `SoilWater` of the previous day |
| `CropLAI` | `WSFL`, `WSFDS` | idem |
| `DMProduction` | `WSFG` | idem |
| `SoilWater` | `DDMP` | `DMProduction` of the same day |

## Points to know when reading results

- **Column 32 of the `Crop` sheet.** Its header reads `FRTRL`, but the code
  reads it as `HIMIN`, the fraction of the biomass at BSG available for
  translocation to the grain.
- **Rain-free period.** `RfreeP` is read from the `Manag` sheet, then always
  set to 5 days.
- **Sowing rules 2 and 3** never count the days searched: the `SearchDur`
  limit does not apply, and the search goes on until the condition is met.
- **Curve-number runoff** is written `water = 1 Or water = 2 And minWH = 0`.
  `And` binds tighter than `Or`, so irrigated rice (`water = 1`, `minWH` > 0)
  gets curve-number runoff, although the comment says "except rice"; rainfed
  rice does not.
- **Daily output** (`DailyO`) is written only when one scenario is simulated
  over one year (`Run!B6 = 1` and `yrno = 1`).
- **No nitrogen.** `WSFN` is set but not used; nitrogen limitation is in
  SSM-iCrop2N.
- **`CropColNo`.** The header of column E of the `Run` sheet reads
  `CropColNo`, but its value is the crop row in the `Crop` sheet.

- **A season without sowing date stops the run.** When no sowing date is
  found within `SearchDur`, or with `SimDoy = 400`, `SummaryPrintOut`
  compares an empty `Ywet` with 0: run-time error 13, and the macro stops.

These are behaviours of the original VBA, reproduced as they are by the
converted code. They are listed, with demonstrations and suggested fixes, in
[`SSM-iCrop2_issues.md`](SSM-iCrop2_issues.md).
