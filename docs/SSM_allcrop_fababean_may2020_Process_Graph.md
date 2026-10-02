# SSM_allcrop_fababean_may2020: model workflow and process calls

This document maps the processes of the model in
`excel/SSM-iCrop3/SSM_allcrop_fababean_may2020.xlsm` (macro `iCrops`,
module `Module2`), as implemented in the VBA code and therefore in the
converted code. Like the other process graphs of `docs/`, it is an
implementation map read from the code, not an independent description of the
science. Line numbers refer to `vba/SSM_allcrop_fababean_may2020/Module2.bas`.

According to the header of the macro, this is "a simple crop model for wheat,
maize and grain legumes (soybean, chickpea et al)" for potential, water- and
N-limited conditions, written by A. Soltani (NCSU and GUASNR, 2010-2011 and
2016-2017), extended at Montpellier SupAgro in 2018 (thesis of "GW"), last
modified in May 2020 ("HM"). It is a multi-crop model: "fababean" in its
name only refers to the faba bean scenario saved in the workbook (Rabat,
cultivar Aguadulce). Despite the name of its folder (`SSM-iCrop3`), nothing
in the workbook refers to an iCrop version: it is a separate branch of the
SSM family, built on the multi-layer, N-limited SSM model (`nlm_layer`)
rather than on SSM-iCrop2. It is called SSM_allcrop_fababean_may2020 in this
project.

## Comparison with SSM-iCrop2N

| process | SSM-iCrop2N (`iCrop2N`, May 2022) | SSM_allcrop_fababean_may2020 (`iCrops`, May 2020) |
|---|---|---|
| crops | all field and horticultural crops, one generic formulation | three formulations: wheat, maize, legumes (`Select Case` on the crop name) |
| crop parameters | one crop per row of `Crop` | one crop per column of `Crop` (`CropColNo`) |
| development | thermal time, normalised stage `NDS = CTU / tuHAR`, stages as fractions of `tuHAR` | biological days `CBD` (`bd = tempfun × ppfun × verfun`), stage thresholds in biological days |
| temperature response | dent-like (4 cardinal temperatures) | wheat: beta function; maize and legumes: dent-like |
| photoperiod | none | wheat: quadratic, long-day; maize: hyperbolic, short-day, during the juvenile phase; legumes: linear, long- or short-day by the sign of `ppsen` |
| vernalization | none | wheat: crown temperature under snow, vernalization days, `VDSAT`, `vsen` |
| stages reported | `dtBSG`, `dtTSG`, `dtHAR` | wheat: tillering, stem elongation, booting, ear emergence, anthesis, BSG, TSG, maturity; maize: end of juvenile, tassel initiation, tasselling, silking...; legumes: R1, R3, R5, R7, R8 |
| leaf area | logistic curve of `NDS` up to `LAIMX` | node appearance (`PHYL`), plant leaf area `PLACON × MSNN^PLAPOW` × density, then leaf mass × `SLA` |
| leaf senescence | power law after `frBLS`, or N remobilisation | linear after BLS, or N remobilisation |
| frost and heat on leaves | yes | yes (same formulation, Sirius) |
| plant survival under drought | no | yes: leaf loss by cuticular transpiration (`EPCOND`, `LTLRWC`) when the root zone is nearly dry |
| dry matter | `SRAD × 0.48 × FINT × RUE`, daily | daily, or hourly with a VPD threshold limiting transpiration (`vpdtp = 2`, `VPDcr`) |
| CO₂ effect | on RUE and transpiration efficiency | none (removed in August 2017) |
| partitioning | none: harvest index rule only | leaves and stems (`FLF1A`, `FLF1B`, `FLF2`), then grain |
| yield | harvest index increasing linearly with thermal time up to `HImax` | harvest index increasing linearly with biological days, rate reduced when the biomass at BSG is outside an optimum window (`WDHI1`...`WDHI4`), translocation `FRTRL` |
| soil water | root zone + top layer + 60 cm stores, water below the roots | 1 to 10 layers (`nlm_layer` scheme), drainage cascading down |
| soil evaporation | two-stage | two-stage, or Ritchie two-stage (`semethod = 2`), with mulch effect (`STBLW`) |
| runoff | curve number adjusted for slope, cover and moisture, plus saturation (rainfed only in iCrop2N) | SCS curve number on the top layer, rainfed and irrigated |
| waterlogging | growth stopped when the root zone is saturated | stress factors reduced by aeration (`WSXF`), crop killed after `FLDKIL` days of flooding |
| irrigation | threshold refill, or fixed applications by DAP, NDS or DOY (`Irrigation` sheet) | threshold refill, fixed amounts or refill on dates by DAP, CBD or DOY |
| soil N | one pool for the top 60 cm | one pool per layer, leaching from layer to layer, denitrification in layers 1 and 2 |
| plant N | leaves, stems, grain with a fixed grain N concentration `GNC` | idem, grain N concentration between `GNCmin` and `GNCmax` |
| N fixation | legumes, after `frBNF` | legumes, after `bdBNF`, limited by water stress (`WSFN`) |
| scenarios | sheets Run, Location, Manag, Soil, Crop, Irrigation, Nferti | sheets Run, Location, Manag (blocks of rows per management), Soil (blocks per soil), Crop |
| outputs | `DailyO`, `YearlyO` | `DailyO` (every run), `YearlyO`, `LayerO` (water and N per layer at sowing and harvest) |

In short, iCrop2N is the simplified, generic model built for large-scale
studies of many crops: one development and leaf-area formulation for every
crop, a lumped soil and a CO₂ effect. SSM_allcrop_fababean_may2020 is the detailed,
crop-specific model: separate phenology for wheat, maize and legumes, with
photoperiod and vernalization, organ-level leaf area and partitioning, a
layered soil, crop survival and flooding.

## Main program

```mermaid
flowchart TB
    START(["Macro iCrops"]) --> SCN{"for each scenario<br/>rows of sheet Run"}
    SCN --> OPEN["read Location, Manag, Soil rows<br/>and the Crop column<br/>open the weather workbook"]
    OPEN --> HDR["Call Headers<br/>titles of DailyO, YearlyO, LayerO"]
    HDR --> YR{"for each year"}
    YR --> LMI["LocManagInputs<br/>site, management,<br/>irrigation and N schedules"]
    LMI --> FSD["FindSimSowDate<br/>start of simulation, sowing date<br/>(soil water and N simulated)"]
    FSD --> W

    subgraph DAY["Daily loop: Do Until MAT = 1"]
        W["Weather"] --> PH["PhenologyBD<br/>wheat / maize / legume"]
        PH --> LAISW{"nitrogen"}
        LAISW -- "0, or water = 0" --> LAI["CropLAI"]
        LAISW -- "2" --> LAIN["CropLAIN"]
        LAI --> DMP["DMProduction"]
        LAIN --> DMP
        DMP --> DMD["DMDistribution"]
        DMD --> PNSW{"nitrogen = 2<br/>and water > 0"}
        PNSW -- "yes" --> PN["PlantN"]
        PNSW -- "no" --> WSW
        PN --> WSW{"water 1 to 4"}
        WSW -- "yes" --> SW["SoilWater"]
        WSW -- "no" --> OUT
        SW --> SNSW{"nitrogen = 2<br/>and water > 0"}
        SNSW -- "yes" --> SN["SoilN"]
        SNSW -- "no" --> OUT
        SN --> OUT["DailyPrintOut<br/>sheet DailyO"]
    end

    OUT --> MAT{"MAT = 1 ?<br/>maturity, low LAI,<br/>flooding, StopDap"}
    MAT -- "no" --> W
    MAT -- "yes" --> SUM["SummaryPrintOut<br/>YearlyO, LayerO,<br/>Run summary for 1 × 1"]
    SUM --> YR
    YR -- "all years done" --> CLOSE["close the weather workbook"]
    CLOSE --> SCN
    SCN -- "all scenarios done" --> END(["End"])
```

### Switches

| input | value | effect |
|---|---|---|
| `water` (`Manag`) | 0 | potential: no soil water, no N limitation |
|  | 1 | irrigated: refill the root zone when `FTSWRZ ≤ IRGLVL`, until TSG |
|  | 2 | rainfed |
|  | 3 | fixed irrigation amounts on given DAP, CBD or DOY |
|  | 4 | refill of the root zone on given DAP, CBD or DOY |
| `nitrogen` (`Manag`) | 0 | no N limitation |
|  | 2 | plant and soil N simulated (only when `water > 0`) |
| `vpdtp` (`Crop`) | 1 | daily dry matter and transpiration |
|  | 2 | hourly, with transpiration capped above `VPDcr` |
| `semethod` (`Soil`) | 1 / 2 | simplified / Ritchie two-stage soil evaporation |

## Process interactions

```mermaid
flowchart LR
    subgraph INPUTS["Inputs"]
        WEA["Weather workbook<br/>SRAD, TMAX, TMIN, RAIN"]
        MAN["Manag<br/>sowing, density, mulch,<br/>irrigation, N fertiliser"]
        CRP["Crop column<br/>crop parameters"]
        SOL["Soil block<br/>layers, CN, evaporation"]
    end

    subgraph CROP["Crop"]
        PH["Phenology<br/>bd, CBD, stages"]
        LAI["Leaf area<br/>nodes, PLA, SLA,<br/>senescence, frost, heat"]
        DMP["DM production<br/>FINT, RUE, hourly VPD"]
        DMD["Partitioning<br/>leaves, stems, grain, HI"]
        PN["Plant N<br/>uptake, fixation,<br/>grain N"]
    end

    subgraph WATER["Soil water, per layer"]
        SW["SoilWater<br/>roots, irrigation, runoff,<br/>evaporation, transpiration,<br/>drainage, flooding"]
        WSF["Stress factors<br/>WSFD, WSFL, WSFG,<br/>WSFN, WSXF"]
    end

    SN["Soil N, per layer<br/>mineralization, fertiliser,<br/>leaching, denitrification"]

    WEA --> CROP
    WEA --> WATER
    WEA --> SN
    CRP --> CROP
    CRP --> WATER
    MAN --> CROP
    MAN --> WATER
    MAN --> SN
    SOL --> WATER
    SOL --> SN

    PH -->|"bd, DTU, CBD"| LAI
    PH -->|"CBD"| DMD
    LAI -->|"LAI"| DMP
    DMP -->|"DDMP"| DMD
    DMD -->|"GST, SGR, WST"| PN
    DMD -.->|"GLF"| LAI
    PN -.->|"INLF, XNLF"| LAI
    PN -->|"NUP, BNF"| SN

    PH -->|"bd, CBD"| SW
    DMP -->|"DDMP, TR"| SW
    LAI -->|"LAI"| SW
    SW --> WSF
    SW -->|"water per layer, drainage"| SN
    SW -.->|"LAI lost by survival rule"| LAI
    WSF -.->|"WSFD"| PH
    WSF -.->|"WSFL"| LAI
    WSF -.->|"WSFG"| DMP
    WSF -.->|"WSFN, WSXF"| PN
    SN -.->|"SNAVL"| PN
```

## Processes

### Phenology (`PhenologyBD`, lines 205 to 718)

Development is counted in biological days: `bd` is one on a day at optimum
temperature, photoperiod and vernalization, and `CBD` accumulates `bd`.
After emergence, `bd` and the thermal unit `DTU` are multiplied by the water
stress factor `WSFD` (wheat and legumes; maize only during seed growth).
Before emergence, development stops when the top layer is dry
(`FTSW(1) ≤ 0`). The formulation depends on the crop name of the `Crop`
column:

- **Wheat**: beta temperature function; vernalization from a crown
  temperature corrected for snow cover, cumulated vernalization days limited
  by `VDSAT` with sensitivity `vsen`, from emergence to stem elongation;
  quadratic long-day photoperiod response `1 − ppsen (cpp − pp)²` over the
  same period. Stages: emergence, tillering, stem elongation, booting, ear
  emergence, anthesis, physiological and harvest maturity, from durations in
  biological days; BSG = anthesis + 5, TSG = physiological maturity − 1.5.
- **Maize**: dent-like temperature function; short-day photoperiod response
  during the inductive phase (end of juvenile to tassel initiation),
  `1 / (1 + ppsen (pp − cpp))` relative to the shortest duration; the final
  leaf number is computed at tassel initiation and sets silking; BSG =
  silking + 170 °C·d, TSG and maturity from the silking-to-maturity duration.
- **Legumes**: dent-like temperature function; linear photoperiod response,
  long-day when `ppsen < 0`, short-day otherwise, from emergence to R5. Stages
  R1, R3, R5, R7, R8; BSG = R3, TSG = R7, N fixation from `bdBNF`.

The photoperiod is the day length plus 0.9 h of civil twilight.

### Leaf area (`CropLAI`, `CropLAIN`, lines 719 to 887)

From emergence to the end of main-stem leaf production, nodes appear at
`DTU / PHYL`, plant leaf area is `PLACON × MSNN^PLAPOW` and the daily
increase × plant density × `WSFL` gives `GLAI`. Until the end of leaf
production on the plant, `GLAI = GLF × SLA`. Senescence is linear in
biological days from BLS to maturity (`CropLAI`), or follows the N
remobilised from the leaves, `XNLF / (SLNG − SLNS)` (`CropLAIN`, where
`GLAI` is also capped by the N available for new leaves). Frost and heat
damage are those of SSM-iCrop2. The crop dies prematurely when LAI falls
below 0.05 during seed growth.

### Dry-matter production (`DMProduction`, lines 888 to 1011)

`RUE = IRUE1 × TCFRUE(TMP) × WSFG`, zero before emergence and after TSG.

- `vpdtp = 1`: `DDMP = SRAD × 0.48 × FINT × RUE`; transpiration is computed
  in `SoilWater` from daily VPD.
- `vpdtp = 2`: the day is split into hours, with hourly temperature (sine by
  day, exponential decay by night) and radiation (solar elevation). Hourly
  transpiration `DDMP1 × VPD1 / TEC` is capped at `VPDcr`: above this VPD,
  stomata close and hourly growth is reduced accordingly.

### Partitioning and yield (`DMDistribution`, lines 1012 to 1104)

Before BSG, growth goes to leaves (`FLF1A` until the crop weighs `WTOPL`,
then `FLF1B`, then `FLF2` after main-stem leaf production) and stems. At BSG,
the daily increase of the harvest index `DHI = PDHI × DHIDMF` is set: full
when the biomass at BSG is between `WDHI2` and `WDHI3`, reduced linearly
towards `WDHI1` and `WDHI4`. From BSG to TSG, seed growth is
`SGR = DHI × (WTOP + DDMP) + DDMP × HI`, supported by translocation of up to
`FRTRL` of the biomass at BSG; it stops when the stems have no N left to
remobilise.

### Soil water (`SoilWater`, lines 1105 to 1483)

The layered scheme of SSM `nlm_layer`: root depth grows by `GRTDP` per
biological day from emergence to BSG; irrigation (switch `water`); SCS
runoff on the top layer for any rain; equilibrium PET; soil evaporation from
the top layers, two-stage or Ritchie (`semethod`), reduced by a mulch
(`STBLW`); transpiration from daily VPD (or hourly, see above); uptake per
layer in proportion to roots and layer water status; drainage cascading from
layer to layer. Specific to this model:

- **Survival rule**: when the root zone is nearly dry (`FTSWRZ < 0.05`),
  transpiration cannot fall below the cuticular loss
  `LAI × EPCOND × VPD × daylength...`, and the corresponding water is taken
  from the leaves, reducing LAI (parameters `EPCOND`, `LTLRWC`).
- **Waterlogging**: an aeration factor `WSXF` decreases between field
  capacity and saturation; when the top layer is above field capacity it
  replaces the water stress factors (`WSFD = WSXF³`); after `FLDKIL` days
  with `WSXF ≤ 0.02` the crop is killed (`MATYP = 5`).
- `WSFN`, the water stress on N fixation, is computed for legumes only.

### Plant N (`PlantN`, lines 1484 to 1637)

Before BSG, the N demand of new stems and leaves (plus the deficit of the
stems), capped by `MXNUP`, is taken from the available soil N `SNAVL`; for
legumes, after `bdBNF`, the part above `SNAVL` is fixed (`BNF`), and the
fixation capacity `NFC` is updated from vegetative uptake (Sinclair et al.
2003). From BSG to TSG, grain N is first estimated with `GNCmax`, supplied by
uptake, fixation (`NFC × WVEG × WSFN`) and remobilisation from leaves and
stems, and kept between `GNCmin` and `GNCmax` times seed growth.

### Soil N (`SoilN`, lines 1638 to 1779)

Per layer: mineralization of the mineralizable organic N (Arrhenius
temperature rate, water response, stopped above 200 mg N/L); fertiliser and
volatilisation on given DAP, CBD or DOY, into layer 1; leaching with the
water draining from each layer to the next; denitrification in layers 1 and
2 above field capacity; uptake distributed over layers in proportion to
available N. This is the soil N scheme of SSM `nlm_layer`.

### Sowing date (`FindSimSowDate`, lines 1780 to 2061)

As in SSM-iCrop2: simulation from `SimDoy`, soil water and N simulated
before sowing, then fixed sowing (`FixFind = 0`) or rules on a rain-free
period, temperature, soil moisture or rain (`FixFind` 1 to 7); the season is
skipped (`MATYP = 3`) when no date is found within `SearchDur` days. Unlike
SSM-iCrop2, every rule counts its days (`cumfind`), and the search no longer
requires the sowing year (`Yr = Pyear` removed in January 2017).

## Points to know when reading results

Found while reading the code; the converted code reproduces them as they are.
They are described, with demonstrations and suggested fixes, in
[`SSM_allcrop_fababean_may2020_issues.md`](SSM_allcrop_fababean_may2020_issues.md).

- **Undefined `bdEM`** (line 1004): `If CBD < bdEM Or CBD > bdTSG Then DDMP = 0`
  uses `bdEM`, which is never set (0), instead of `bdEMR`. No effect on the
  results, because `RUE` is already 0 before emergence (line 922).
- **`IRUE2` never used** (lines 897, 918): the test
  `If bd < bdBSG Then RUE = IRUE1 ... Else RUE = IRUE1 ...` compares the daily
  `bd` with a stage and gives `IRUE1` in both branches. A second RUE after
  BSG (`IRUE2`, row 24 of `Crop`) was probably intended.
- **Undefined `TP2` for maize** (line 458): the decreasing part of the
  temperature response uses `TP2`, never set (0), instead of `TP2D`; between
  `TP2D` and `TCD`, `tempfun = (TCD − TMP) / TCD` instead of
  `(TCD − TMP) / (TCD − TP2D)`. The same typo is in SSM `pheno_bd`.
- **`StopDap` compared with the day of year for wheat** (line 396): wheat
  uses `If DOY = StopDap`, maize and legumes `If DAP = StopDap` (lines 554,
  673); the comment of 19 June 2017 says StopDap was changed from DOY to DAP.
- **Fixation carried over** (line 1515, also in SSM-iCrop2N line 835):
  before BSG, `BNF` is only set when uptake exceeds the soil supply; on the
  other days it keeps the value of the previous day, which is added again to
  `CUMBNF`. Before BSG, cumulative fixation can therefore be overestimated
  for legumes. To be checked with a legume scenario.
- **Survival rule with hourly VPD** (line 1385): the cuticular loss uses the
  daily `VPD`, which is only computed when `vpdtp = 1`.
- **`RfreeP`** is set to 5 in each sowing rule, as in SSM-iCrop2.
