# SSM: model workflow and process calls

This document maps the processes of the SSM crop models (Soltani & Sinclair,
2012) as they are implemented in the VBA macros, and therefore in the
converted code. It is an implementation map, read from the code, not an
independent description of the science.

The reference is the most complete model, `9 SSM_nlm_layer.xls` (macro
`nlm_L`). The other models use a subset of its processes; see
[Process coverage per model](#process-coverage-per-model).

## Main program

Each workbook has one macro. It reads the management inputs, finds the sowing
day in the weather sheet, then runs a daily loop from sowing to maturity. Each
process is a `GoSub` block in VBA and a method of the same name in
`SsmCli/Converted/<slug>/Module2.vb`.

```mermaid
flowchart TB
    START(["Macro nlm_L"]) --> MI["ManagInputs<br/>sowing date, density,<br/>water and nitrogen switches,<br/>fertilizer schedule"]
    MI --> IH["InitialsHeaders<br/>reset init flags,<br/>write Outputs headers"]
    IH --> FS["FindSowingDate<br/>scan Weather until<br/>year and DOY of sowing"]
    FS --> W

    subgraph DAY["Daily loop: Do Until MAT = 1"]
        W["Weather<br/>next weather row"] --> PH["Phenology"]
        PH --> LAISW{"nitrogen"}
        LAISW -- "0" --> LAI["CropLAI"]
        LAISW -- "1 or 2" --> LAIN["CropLAIN"]
        LAI --> DMP["DMProduction"]
        LAIN --> DMP
        DMP --> DMD["DMDistribution"]
        DMD --> PNSW{"nitrogen"}
        PNSW -- "1" --> LEG["LegumPlantN"]
        PNSW -- "2" --> NLEG["NonLegumPlantN"]
        PNSW -- "0" --> WSW
        LEG --> WSW{"water"}
        NLEG --> WSW
        WSW -- "1 or 2" --> SW["SoilWater"]
        WSW -- "0" --> SNSW
        SW --> SNSW{"nitrogen = 2"}
        SNSW -- "yes" --> SN["SoilN"]
        SNSW -- "no" --> OUT
        SN --> OUT["DailyPrintOut<br/>one row in Outputs"]
    end

    OUT --> MAT{"MAT = 1 ?<br/>CTU > tuMAT"}
    MAT -- "no" --> W
    MAT -- "yes" --> SUM["SummaryPrintOut<br/>summary block of Run"]
    SUM --> END(["End"])
```

Each process initializes itself on its first call: a flag such as `iniPheno`
or `iniSW` is 0, the block reads its parameters from the sheets, sets its
initial state, and sets the flag to 1. Parameters are therefore read lazily,
inside the loop, and only by the processes that run.

### Switches

| input | cell | value | effect |
|---|---|---|---|
| `water` | Run!B11 | 0 | potential water supply: `SoilWater` is not called, water-stress factors stay at 1 |
|  |  | 1 | soil water balance with automatic irrigation when `FTSWRZ <= IRGLVL` before end of seed growth |
|  |  | 2 | rainfed soil water balance, with SCS curve-number runoff |
| `nitrogen` | Run!B17 | 0 | no nitrogen: `CropLAI`, no plant or soil N |
|  |  | 1 | legume: `CropLAIN` + `LegumPlantN`, N from fixation, no soil N |
|  |  | 2 | non-legume: `CropLAIN` + `NonLegumPlantN` + `SoilN`, uptake limited by soil mineral N |

## Process interactions

Solid arrows are same-day flows. Dashed arrows carry a state computed on the
previous day: the daily order makes several processes use yesterday's values
(see [Time lags](#time-lags)).

```mermaid
flowchart LR
    subgraph INPUTS["Sheet inputs"]
        WEA["Weather<br/>SRAD, TMAX, TMIN, RAIN"]
        MAN["Run<br/>sowing, PDEN, switches,<br/>VPDF, IRGLVL, fertilizer"]
        CRP["Crops<br/>phenology, leaf, RUE,<br/>partitioning, water, N"]
        SOL["Soils<br/>layers, albedo, CN,<br/>initial water and N"]
    end

    subgraph CROP["Crop"]
        PH["Phenology<br/>DTU, CTU, stages"]
        LAI["Leaf area<br/>GLAI, DLAI, LAI"]
        DMP["DM production<br/>FINT, RUE, DDMP"]
        DMD["DM partitioning<br/>GLF, GST, SGR,<br/>WLF, WST, WGRN, WTOP"]
        PN["Plant N<br/>NUP, INLF, INST,<br/>XNLF, XNST, NGRN"]
    end

    subgraph WATER["Soil water"]
        SW["SoilWater<br/>roots, runoff, PET,<br/>evaporation, transpiration,<br/>drainage, FTSWRZ"]
        WSF["Stress factors<br/>WSFD, WSFL, WSFG, WSFN"]
    end

    subgraph NITRO["Soil nitrogen"]
        SN["SoilN<br/>mineralization, fertilizer,<br/>volatilization, leaching,<br/>denitrification, uptake"]
    end

    WEA -->|"TMP"| PH
    WEA -->|"TMP, SRAD"| DMP
    WEA -->|"RAIN, SRAD, TMAX, TMIN"| SW
    WEA -->|"TMP"| SN
    CRP --> PH & LAI & DMP & DMD & PN & SW
    MAN --> LAI & SW & SN
    SOL --> SW & SN

    PH -->|"DTU, CTU, stage"| LAI
    PH -->|"CTU, DTU"| DMD
    PH -->|"CTU"| PN
    PH -->|"CTU, root window"| SW
    LAI -->|"LAI"| DMP
    LAI -->|"GLAI"| PN
    DMP -->|"DDMP"| DMD
    DMP -->|"DDMP"| SW
    DMD -->|"GST, SGR, WST, WVEG"| PN
    DMD -.->|"GLF"| LAI
    PN -.->|"INLF caps GLAI,<br/>XNLF gives DLAI"| LAI
    PN -->|"NUP"| SN
    SW -->|"FTSWRZ"| WSF
    SW -->|"FTSW, WL, FLOUT,<br/>ATSW, RLYER"| SN
    WSF -.->|"WSFD"| PH
    WSF -.->|"WSFL"| LAI
    WSF -.->|"WSFG"| DMP
    WSF -.->|"WSFN"| PN
    SW -.->|"FTSWRZ"| PN
    SN -.->|"SNAVL"| PN
    LAI -->|"LAI, BSGLAI"| SW
```

## Daily sequence

| # | process (method) | runs when | main reads | main writes |
|---|---|---|---|---|
| 1 | `Weather` | always | next row of Weather | `SRAD`, `TMAX`, `TMIN`, `RAIN`, `TMP` |
| 2 | `Phenology` | always | `TMP`, `WSFD` | `DTU`, `CTU`, `DAP`, days to stages, `MAT` |
| 3a | `CropLAI` | nitrogen = 0 | `DTU`, `CTU`, `GLF`, `WSFL` | `LAI`, `GLAI`, `DLAI`, `MSNN`, `MXLAI`, `BSGLAI` |
| 3b | `CropLAIN` | nitrogen = 1, 2 | idem + `INLF`, `XNLF` | idem |
| 4 | `DMProduction` | always | `TMP`, `SRAD`, `LAI`, `WSFG` | `TCFRUE`, `RUE`, `FINT`, `DDMP` |
| 5 | `DMDistribution` | always | `CTU`, `DTU`, `DDMP`, `WTOP` | `GLF`, `GST`, `TRANSL`, `SGR`, `WLF`, `WST`, `WVEG`, `WGRN`, `WTOP`, `BSGDM` |
| 6a | `LegumPlantN` | nitrogen = 1 | `GST`, `GLAI`, `SGR`, `WVEG`, `WSFN`, `FTSWRZ` | `NUP`, `NFC`, `DNF`, `INLF`, `INST`, `XNLF`, `XNST`, `NLF`, `NST`, `NGRN`, `CNUP` |
| 6b | `NonLegumPlantN` | nitrogen = 2 | idem without fixation, + `SNAVL` | idem |
| 7 | `SoilWater` | water = 1, 2 | `CTU`, `DDMP`, `LAI`, `RAIN`, weather | water state per layer, `FTSWRZ`, `WSFD`, `WSFL`, `WSFG`, `WSFN` |
| 8 | `SoilN` | nitrogen = 2 | `TMP`, `FTSW`, `WL`, `FLOUT`, `ATSW`, `RLYER`, `NUP`, `DAP` | `NSOL`, `NCON`, `NAVL`, `SNAVL`, cumulative N fluxes |
| 9 | `DailyPrintOut` | always | all of the above | one row of Outputs (row `DAP + 2`) |

## Processes

### Phenology

Thermal time with a four-cardinal-temperature response (`TBD`, `TP1D`, `TP2D`,
`TCD`): `DTU = (TP1D - TBD) * tempfun(TMP)`. After emergence, water stress
accelerates development: `DTU = DTU * WSFD`. `CTU` accumulates `DTU`, and the
stages are thresholds on `CTU`:

```text
sowing ─tuSOWEMR─▶ EMR ─tuEMRTLM─▶ TLM ─tuTLMBSG─▶ BSG ─tuBSGTSG─▶ TSG ─tuTSGMAT─▶ MAT
         emergence    end of leaf    beginning of   end of seed    maturity
                      growth         seed growth    growth
```

The phenology-only workbooks (`pheno_bd`, `pheno_bd_vz`) replace thermal time
with biological days: `bd = tempfun * ppfun * verfun`, with a photoperiod
response for long- or short-day plants and, in `pheno_bd_vz`, vernalization
computed from a crown temperature buffered by snow cover.

### Leaf area (`CropLAI`, `CropLAIN`)

The day starts by applying yesterday's increments: `LAI = LAI + GLAI - DLAI`.
Then, by stage:

| stage window | leaf growth `GLAI` | leaf loss `DLAI` |
|---|---|---|
| before EMR | 0 | 0 |
| EMR to TLM | node appearance `MSNN += DTU / PHYL`, plant leaf area `PLA = PLACON * MSNN ^ PLAPOW`, `GLAI = ΔPLA * PDEN / 10000 * WSFL` | 0 |
| TLM to BSG | `GLF * SLA` (yesterday's leaf mass growth) | 0 |
| after BSG | 0 | `CropLAI`: linear senescence of `BSGLAI` until MAT |

`CropLAIN` couples leaf area to nitrogen: `GLAI` is capped by the N available
for new leaves, `INLF / SLNG`, and `DLAI = XNLF / (SLNG - SLNS)`, so leaves are
lost as their N is remobilized to the grain.

### Dry-matter production (`DMProduction`)

Radiation-use efficiency approach: `FINT = 1 - exp(-KPAR * LAI)`,
`RUE = IRUE * TCFRUE(TMP)` and `DDMP = SRAD * 0.48 * FINT * RUE * WSFG`.

### Partitioning and yield (`DMDistribution`)

| stage window | leaves | stems | grain |
|---|---|---|---|
| before EMR, after TSG | `DDMP` set to 0 | | |
| EMR to TLM | `FLF1A` or `FLF1B` of `DDMP` (switch at `WTOPL`) | rest | 0 |
| TLM to BSG | `FLF2` of `DDMP` | rest | 0 |
| BSG to TSG | 0 | 0 | `SGR = (DDMP + TRANSL) * GCC` |

`TRANSL` remobilizes a fraction `FRTRL` of the biomass at BSG to the grain,
pro rata of thermal time. `WTOP = WVEG + WGRN`.

### Plant nitrogen (`LegumPlantN`, `NonLegumPlantN`)

Before BSG, the N demand is that of new stems and leaves,
`GST * SNCG + GLAI * SLNG`, capped by `MXNUP`. The uptake `NUP` is split into
increments `INLF` and `INST`; when stem N is below its minimum `WST * SNCS`,
leaf N is moved to stems first. From BSG to TSG, the grain demand
`SGR * GNC` is met by uptake, and the deficit is remobilized from leaves
(`XNLF`) and stems (`XNST`) in the proportion `FXLF`.

- **Legume**: soil N is not simulated, so vegetative uptake is limited only
  by demand, `MXNUP` and `WSFN`. Before `tuBNF`, the onset of fixation, it
  stops once cumulative uptake exceeds the soil supply `INSOL`. Vegetative
  uptake builds the fixation capacity `NFC`. During seed growth, fixation
  `DNF = min(NFC * WVEG, demand) * WSFN` is the only N input.
- **Non-legume**: uptake is limited by yesterday's available soil N, `SNAVL`.

### Soil water (`SoilWater`)

Tipping-bucket balance over up to 10 layers (`Soils` rows 11 onward), in this
order:

1. **Irrigation** (water = 1): refill the root zone to field capacity when
   `FTSWRZ <= IRGLVL`, until TSG.
2. **Drainage** out of layer `LDRAIN`, from yesterday's fluxes.
3. **Root depth**: `DEPORT += GRTDP` per day between EMR and BSG, while the
   crop grows, the soil and maximum depth `MEED` are not reached, and the
   deepest rooted layer is not dry. Rooted thickness `RLYER` per layer.
4. **Runoff**: SCS curve number on layers 1 and 2 (water = 2), plus
   saturation excess.
5. **Potential ET**: equilibrium evaporation `EEQ` from `SRAD`, mean
   temperature and an albedo mixing crop and soil, times 1.1, with
   corrections above 34 °C and below 5 °C.
6. **Soil evaporation**: `EOS = PET * exp(-KET * LAI)`, then two-stage
   evaporation with a square-root decline after the soil surface dries
   (`DYSE`, reset by more than 10 mm of water input).
7. **Transpiration**: `TR = DDMP * VPD / TEC`, VPD from `TMAX`, `TMIN` and
   `VPDF`.
8. **Layer update**: uptake `WU` per layer proportional to rooted thickness
   and layer water status `RT`, evaporation `SE` from the top layers, infiltration
   and drainage `FLOUT` cascading down with drainage factor `DRAINF`.
9. **Stress factors** from `FTSWRZ`, the fraction of transpirable soil water
   in the root zone: `WSFL`, `WSFG`, `WSFN` decline linearly below the
   thresholds `WSSL`, `WSSG`, `WSSN`, and `WSFD = (1 - WSFG) * WSSD + 1`.
   Waterlogging (`WRZ > 0.95 WRZST`) sets them to 0.

The single-layer models (`wlm`, `nlm`) use the same steps on two
compartments: a top layer `DEP1` for evaporation, runoff and N, and the root
zone `DEPORT`, with the water below the roots kept in `WSTORG`.

### Soil nitrogen (`SoilN`)

Per layer, with soil mineral N `NSOL` and its concentration in soil water
`NCON`:

1. **Mineralization** of the mineralizable organic N `MNORG`, first order with
   an Arrhenius temperature rate and a response to layer water status;
   stopped above 200 mg N/L.
2. **Fertilizer** on the days `DAPNF`, minus volatilization `VOLFI`, into
   layer 1.
3. **Leaching** with the water flux `FLOUT`, below 1 mg N/L nothing moves.
4. **Denitrification** in layers 1 and 2 when they are above field capacity.
5. **Uptake** `NUP` distributed over layers in proportion to available N.
6. **Update** of `NSOL`, `NCON`, and available N `NAVL`, summed as `SNAVL`
   for tomorrow's plant uptake.

## Time lags

The daily order makes these couplings use yesterday's values:

| used by | value | computed by | consequence |
|---|---|---|---|
| `Phenology` | `WSFD` | `SoilWater` | drought acceleration acts the next day |
| leaf area | `WSFL` | `SoilWater` | idem for leaf expansion |
| leaf area | `GLF` | `DMDistribution` | leaf area from TLM to BSG follows yesterday's leaf mass growth |
| leaf area | `GLAI`, `DLAI` | itself | today's `LAI` adds yesterday's increments |
| `CropLAIN` | `INLF`, `XNLF` | plant N | N limits leaf area with one day of delay |
| `DMProduction` | `WSFG` | `SoilWater` | water stress on growth |
| plant N | `WSFN`, `FTSWRZ` | `SoilWater` | water stress on N uptake and fixation |
| `NonLegumPlantN` | `SNAVL` | `SoilN` | soil N limit on uptake |
| `SoilWater` | `FLOUT(LDRAIN)` | itself | drainage reported is yesterday's flux |

## Process coverage per model

| process | tu_calc | srad | pheno_bd | pheno_bd_vz | ppm | wlm | nlm | nlm_layer |
|---|---|---|---|---|---|---|---|---|
| thermal time, 3 time steps | ✓ | | | | | | | |
| solar radiation estimate | | ✓ | | | | | | |
| phenology, biological days | | | ✓ | ✓ | | | | |
| vernalization and snow | | | | ✓ | | | | |
| phenology, thermal time | | | | | ✓ | ✓ | ✓ | ✓ |
| leaf area | | | | | ✓ | ✓ | ✓ | ✓ |
| DM production and partitioning | | | | | ✓ | ✓ | ✓ | ✓ |
| soil water, single layer | | | | | | ✓ | ✓ | |
| soil water, multi-layer | | | | | | | | ✓ |
| plant N, leaf area limited by N | | | | | | | ✓ | ✓ |
| soil N | | | | | | | single layer | multi-layer |

`tu_calc` and the two `srad` workbooks are utilities without a crop loop:
`tt_calc` compares 24 h, 3 h and 1 h thermal-time integration over a period,
`Srad_sunh` estimates radiation from sunshine hours (Angström), and
`Srad_temp` from the temperature range (Hargreaves type), at sea level and
corrected for elevation.

The variants follow their parent model: `my_nlm_L_wht_009` runs the
`nlm_layer` code, and `my_nlm_Z_wht_009` the `nlm` code with two changes in
`SoilWater` (soil evaporation condition and `WSFN` computed for all nitrogen
modes).

## Points to know when reading results

- **Undefined `WSSN` for non-legumes.** In `nlm_layer` (and
  `my_nlm_Z_wht_009`), `SoilWater` computes `WSFN = FTSWRZ / WSSN` whatever
  the nitrogen mode, but `WSSN` is only read by `LegumPlantN`. With
  nitrogen = 2 it is Empty, i.e. 0: `WSFN` is 1 as long as `FTSWRZ > 0`, and
  the macro stops on a division error if the root zone dries out completely.
  The converted code reproduces this.
- **Stale columns in Outputs.** The macro writes the water and N columns only
  when the corresponding switch is on. With water or nitrogen off, these
  columns keep the values of an earlier run, in Excel as in the CLI;
  `run.json` lists the cells actually written.
- **Weather must cover the season.** The loop stops only at maturity. If the
  weather runs out, Excel and the CLI stop with error 1004 when reading past
  row 65536.
