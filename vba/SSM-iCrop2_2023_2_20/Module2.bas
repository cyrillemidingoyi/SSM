Attribute VB_Name = "Module2"
Sub iCrop2()

'SSM-iCrop2 is a simplified version of SSM-iCrop. The model was first built for
'iAgNexus project by Afshin Soltani, GUASNR, May-August 2016.

'----------------- Modifications/revisions
'Several options to find sowing date was added, 29 April 2017
'Simulation of several harvest and regrowth in forages included, 2 May 2017
'Water height in rice field and irrigation based on it incorporated, 9 May 2017
'Bud burst in trees is now found using forcing req, 13 May 2017
'StopDoy included, 25 June 2017
'Predicting alfalafa dormancy was included, 21 Jully 2021
'Run-off is now calculated for both rainfed and irrigated conditions, but CN should be modified for basins and furrows under irrigated conditions, 20 February 2023
'Green and blue water footprint are calculated using Hoekstra (2019), 2 February 2023


'////////////////////////////////////////////////// MAIN PROGRAM
 Application.ScreenUpdating = False
 
 Dim scnName As String
 Dim locName As String
 Dim mngName As String
 Dim solName As String
 Dim crpName As String
 Dim wthFile As String
 
 FrstScnRow = ThisWorkbook.Worksheets(1).Cells(5, 2)
 FrstScnRow = FrstScnRow - 1
 scnNo = ThisWorkbook.Worksheets(1).Cells(6, 2)
 scyrCntr = 1
 dayCntr = 0

For scnCntr = 1 To scnNo
    LocRowNo = ThisWorkbook.Worksheets("Run").Cells(scnCntr + FrstScnRow, 2)
    MangRowNo = ThisWorkbook.Worksheets("Run").Cells(scnCntr + FrstScnRow, 3)
    SoilRowNo = ThisWorkbook.Worksheets("Run").Cells(scnCntr + FrstScnRow, 4)
    CropRowNo = ThisWorkbook.Worksheets("Run").Cells(scnCntr + FrstScnRow, 5)
    
    scnName = ThisWorkbook.Worksheets("Run").Cells(scnCntr + FrstScnRow, 1).Formula
    locName = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 2).Formula
    wthFile = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 5).Formula
    mngName = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 2).Formula
    solName = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 2).Formula
    crpName = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 2).Formula

    Set wb = Workbooks.Open(wthFile, True, True)

    Pyear = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 4)
    yrno = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 5)
    wthRow = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 9)
    sheetName = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 10).Formula
    water = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 12)

    GoSub Headers
    For yrCntr = 1 To yrno
        GoSub LocManagInputs
        GoSub FindSimSowDate
        Do Until MAT = 1
           GoSub Weather
           GoSub PhenologyBD
           GoSub CropLAI
           GoSub DMProduction
           If water = 1 Or water = 2 Then GoSub SoilWater
           GoSub DailyPrintOut
        Loop

        GoSub SummaryPrintOut
        Pyear = Pyear + 1
        scyrCntr = scyrCntr + 1
    Next yrCntr
    wb.Close False
    Set wb = Nothing
Next scnCntr

Application.ScreenUpdating = True
Exit Sub
'////////////////////////////////////////////////// END OF MAIN PROGRAM




LocManagInputs: '////////////////////////////////// LOC/MANAG/INPUTS
  LAT = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 3)
  VPDF = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 4)
  tchng = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 6)
  pchng = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 7)
  CO2 = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 8)
  
  FixFind = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 3)
  SimDoy = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 6)
  Pdoy = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 7)
  If SimDoy = Pdoy Then SimDoy = Pdoy - 1
  SearchDur = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 8)
  RfreeP = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 9)
  RfreeP = 5
  SowTmp = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 10)
  SowWat = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 11)
  
  water = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 12)
  IRGLVL = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 13)
  StopDoy = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 16)
  ClipNo = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 17)
  minWH = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 18)
  maxWH = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 19)

  '------------------------------- Initials
  NDS = 0:     DAS = 0:     DAP = 0:     SNOW = 0:    MAT = 0:
  WSFL = 1:    WSFG = 1:    WSFDS = 1:   WSXF = 1:
  
  iniPheno = 0
  iniLAI = 0
  iniDMP = 0
  iniSW = 0
  iniPNB = 0
  iniSNB = 0
Return





Weather:    '////////////////////////////////////// WEATHER
   Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
   DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
   SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
   TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
   TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
   RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
   
   TMIN = TMIN + tchng
   TMAX = TMAX + tchng
   RAIN = RAIN * pchng
   TMP = (TMAX + TMIN) / 2
  
   SNOMLT = 0
   If TMAX <= 1 Then
      SNOW = SNOW + RAIN
      RAIN = 0
   ElseIf TMAX > 1 And SNOW > 0 Then
      SNOMLT = TMAX + RAIN * 0.4
      If SNOMLT > SNOW Then SNOMLT = SNOW
      SNOW = SNOW - SNOMLT
      RAIN = RAIN + SNOMLT
   End If
  
   wthRow = wthRow + 1
Return





PhenologyBD:    '////////////////////////////////// PHENOLOGY
 If iniPheno = 0 Then
    TBD = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 3)
    TP1D = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 4)
    TP2D = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 5)
    TCD = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 6)
    tuHAR = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 8)
    frEMR = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 9)
    frBSG = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 10)
    frTSG = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 11)
    frPM = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 12)
    frBLS = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 18)
     
    DAP = 0:     NDS = 0:     CTU = 0:     WSFDS = 1:
    DAYT = 0:    SRAINT = 0:  STMINT = 0:  STMAXT = 0:  SSRADT = 0:     SUMETT = 0:
    DAY3 = 0:    SRAIN3 = 0:  STMIN3 = 0:  STMAX3 = 0:  SSRAD3 = 0:     SUMET3 = 0:
    DAY2 = 0:    SRAIN2 = 0:  STMIN2 = 0:  STMAX2 = 0:  SSRAD2 = 0:     SUMET2 = 0:
    
    iniPheno = 1
 End If
 
'------------------------------- Temperature unit calculation
  If TMP <= TBD Or TMP >= TCD Then
     tempfun = 0
  ElseIf TMP > TBD And TMP < TP1D Then
     tempfun = (TMP - TBD) / (TP1D - TBD)
  ElseIf TMP > TP2D And TMP < TCD Then
     tempfun = (TCD - TMP) / (TCD - TP2D)
  ElseIf TMP >= TP1D And TMP <= TP2D Then
     tempfun = 1
  End If
  
  DTU = (TP1D - TBD) * tempfun
  If NDS > frEMR Then DTU = DTU * WSFDS
  CTU = CTU + DTU
  NDS = CTU / tuHAR
  DAP = DAP + 1
  
  If NDS < frBSG Then dtBSG = DAP + 1       'Saving the value of days to BSG
  If NDS < frTSG Then dtTSG = DAP + 1       'Saving the value of days to TSG
  If NDS < 1 Then dtHAR = DAP + 1           'Saving the value of days to HAR
  
  If NDS >= 1 Then MAT = 1
  'If NDS > frBSG And LAI < 0.01 Then MAT = 1
  If DOY = StopDoy Then MAT = 1

'------------------------------ Environmental
  If NDS <= 1 Then  '--sowing to MAT
     DAYT = DAYT + 1
     SRAINT = SRAINT + RAIN
     STMINT = STMINT + TMIN
     STMAXT = STMAXT + TMAX
     SSRADT = SSRADT + SRAD
     SUMETT = SUMETT + SEVP + TR
     MTMINT = STMINT / DAYT
     MTMAXT = STMAXT / DAYT
  End If

  If NDS <= frBSG Then  '--sowing to BSG
     DAY2 = DAY2 + 1
     SRAIN2 = SRAIN2 + RAIN
     STMIN2 = STMIN2 + TMIN
     STMAX2 = STMAX2 + TMAX
     SSRAD2 = SSRAD2 + SRAD
     SUMET2 = SUMET2 + SEVP + TR
     MTMIN2 = STMIN2 / DAY2
     MTMAX2 = STMAX2 / DAY2
  End If

  If NDS > frBSG And NDS <= 1 Then   '--BSG to MAT
     DAY3 = DAY3 + 1
     SRAIN3 = SRAIN3 + RAIN
     STMIN3 = STMIN3 + TMIN
     STMAX3 = STMAX3 + TMAX
     SSRAD3 = SSRAD3 + SRAD
     SUMET3 = SUMET3 + SEVP + TR
     MTMIN3 = STMIN3 / DAY3
     MTMAX3 = STMAX3 / DAY3
  End If
Return
  




CropLAI:    '////////////////////////////////// CROP LAI NO N
'------------------------------- LAI initials and pars
If iniLAI = 0 Then
    x1NDS = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 13)
    y1LAI = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 14)
    x2NDS = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 15)
    y2LAI = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 16)
    LAIMX = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 17)
    SRATE = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 19)
    FrzTh = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 20)
    FrzLDR = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 21)
    HeatTh = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 22)
    HtLDR = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 23)
    
 
    PART1 = Log((1 / y1LAI - 1) / (1 / x1NDS)):   PART2 = Log((1 / y2LAI - 1) / (1 / x2NDS))
    BL = (PART2 - PART1) / (x1NDS - x2NDS):       AL = PART1 + BL * x1NDS

    LAI1 = 0:        LAI2 = 0:         LAI = 0:  MXXLAI = 0:   iniLAI = 1:
End If
 
 GLAI = 0:     DLAI = 0
 If NDS >= frEMR And NDS < frBLS Then
     LAI2 = NDS / (NDS + Exp(AL - BL * NDS)) * LAIMX
     GLAI = (LAI2 - LAI1) * WSFL
     LAI1 = LAI2
     BLSLAI = LAI                         'Saving the value of LAI at BLS
  ElseIf NDS >= frBLS Then
'     LAI2 = BLSLAI * ((1.000001 - NDS) / (1 - frBLS)) ^ SRATE
'     DLAI = (LAI1 - LAI2) * WSFDS
'     LAI1 = LAI2
  
     LAI2 = BLSLAI * ((1.000001 - NDS) / (1 - frBLS)) ^ SRATE
     DLAI = (LAI - LAI2) * WSFDS
  End If
  
'------------------------------- Frost & Heat
  DLAIF = 0
  If NDS > frEMR And TMIN < FrzTh Then
     frstf = Abs(TMIN - FrzTh) * FrzLDR
     If frstf < 0 Then frstf = 0
     If frstf > 1 Then frstf = 1
     DLAIF = LAI * frstf
  End If
  If DLAI < DLAIF Then DLAI = DLAIF

  DLAIH = DLAI
  If NDS > frEMR And TMAX > HeatTh Then
    'heatf = 4 - (1 - (TMAX - 34) / 2)              'Asseng-APSIM
    'If DLAI = 0 Then DLAI = DTU * 0.0002
     heatf = 1 + (TMAX - HeatTh) * HtLDR              'Semenov-Sirius
     If heatf < 1 Then heatf = 1
     DLAIH = DLAI * heatf
  End If
  If DLAI < DLAIH Then DLAI = DLAIH
  
  LAI = LAI + GLAI - DLAI
  If LAI < 0 Then LAI = 0
  If LAI > MXXLAI Then MXXLAI = LAI         'Saving the value of actual maximum LAI
Return



DMProduction:   '////////////////////////////////// DM PRODUCTION
'------------------------------- Parameters and Initials
If iniDMP = 0 Then
    TBRUE = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 24)
    TP1RUE = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 25)
    TP2RUE = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 26)
    TCRUE = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 27)
    KPAR = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 28)
    IRUE = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 29)
    HIMAX = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 31)
    HIMIN = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 32)
    PDHI = HIMAX / (tuHAR * (frTSG - frBSG))  'per oC
    GCC = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 33)
    c3c4 = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 30)
    
    RUE385 = 1 * (1 + c3c4 * (Log(385 / 330) / Log(10)))
    RUECO2 = 1 * (1 + c3c4 * (Log(CO2 / 330) / Log(10)))
    CO2RUE = RUECO2 / RUE385
    IRUE = IRUE * CO2RUE

    SUMFINT = 0:   SUMIPAR = 0:  WVEG = 1:   WGRN = 0:    WTOP = WVEG + WGRN:   WSFG = 1:
    ClipCount = 0: DorDoy = StopDoy
    iniDMP = 1
End If
  
'------------------------------- Adjustment of RUE
If TMP <= TBRUE Or TMP >= TCRUE Then
   TCFRUE = 0
ElseIf TMP > TBRUE And TMP < TP1RUE Then
   TCFRUE = (TMP - TBRUE) / (TP1RUE - TBRUE)
ElseIf TMP > TP2RUE And TMP < TCRUE Then
   TCFRUE = (TCRUE - TMP) / (TCRUE - TP2RUE)
ElseIf TMP >= TP1RUE And TMP <= TP2RUE Then
   TCFRUE = 1
End If

RUE = IRUE * TCFRUE * WSFG
If NDS < frEMR Or NDS > frPM Then RUE = 0

FINT = 1 - Exp(-KPAR * LAI)
DDMP = SRAD * 0.48 * FINT * RUE

HI = WGRN / WTOP
TRANSL = 0:  SGR = 0:
If NDS < frBSG Then
    BSGDM = WTOP                'Saving WTOP at BSG
    TRLDM = BSGDM * HIMIN
ElseIf NDS >= frBSG And NDS <= frTSG Then
    DHI = PDHI * DTU                          'from mm per oC to mm per day
    SGR = DHI * (WTOP + DDMP) + DDMP * HI
    If HI >= HIMAX Then SGR = 0
    If (SGR / GCC) > DDMP Then
       TRANSL = (SGR / GCC) - DDMP
       If TRANSL > TRLDM Then TRANSL = TRLDM
    ElseIf (SGR / GCC) <= DDMP Then
       TRANSL = 0
    End If
    TRLDM = TRLDM - TRANSL
    If SGR > (DDMP + TRANSL) * GCC Then SGR = (DDMP + TRANSL) * GCC
End If

WGRN = WGRN + SGR
WVEG = WVEG + DDMP - (SGR / GCC)
WTOP = WVEG + WGRN

SUMFINT = SUMFINT + FINT
AVGFINT = SUMFINT / DAP
SUMIPAR = SUMIPAR + SRAD * 0.48

'------------------------------- Clipping forages
 If ClipNo > 0 And DOY > 166 And TMIN < -2.8 Then
    MAT = 1                                    'Alfalfa goes dormant
    DorDoy = DOY
 ElseIf ClipNo > 0 And DOY <> StopDoy Then
    If MAT = 1 Then
       ClipCount = ClipCount + 1
       If ClipCount < ClipNo Then
          MAT = 0:         NDS = 0:          CTU = 0:
          LAI1 = 0:        LAI2 = 0:         LAI = 0:
       End If
     End If
 End If
Return





SoilWater:  '////////////////////////////////// SOIL WATER
'------------------------------- Parameters and Initials
  If iniSW = 0 Then
       DEPORT = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 36)
       frBRG = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 34)
       frTRG = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 35)
       MEED = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 37)
       TECREF = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 38)
       WSSG = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 39)
       WSSL = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 40)
       WSSD = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 41)
       tuHAR = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 8)
       GRTDP = (MEED - DEPORT) / ((frTRG - frBRG) * tuHAR) 'mm per oC
       
       c3c4 = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 30)
       RUE385 = 1 * (1 + c3c4 * (Log(385 / 330) / Log(10)))
       RUECO2 = 1 * (1 + c3c4 * (Log(CO2 / 330) / Log(10)))
       CO2RUE = RUECO2 / RUE385
       CO2TEC = CO2RUE
       TEC = TECREF * CO2TEC

       SOLDEP = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 3)
       DEP1 = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 4)
       SALB = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 5)
       CN2 = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 6)
       DRAINF = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 7)
       SAT = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 8)
       DUL = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 9)
       EXTR = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 10)
       CLL = DUL - EXTR
       SDRAINF = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 12)
       Slope = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 13)
              
       MAI1 = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 14)
       MAI = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 15)

       ISOLWAT = SOLDEP * EXTR * MAI   'IPATSW
       
       ATSW = DEPORT * EXTR * MAI
       TTSW = DEPORT * EXTR
       FTSW = ATSW / TTSW
       WSTORG = ISOLWAT - ATSW   'IPATSW

       ATSW1 = DEP1 * EXTR * MAI1
       TTSW1 = DEP1 * EXTR
       FTSW1 = ATSW1 / TTSW1
       
       WLL1 = DEP1 * CLL
       WAT1 = WLL1 + ATSW1
       WSAT1 = DEP1 * SAT
       
       HYDDEP = 600
       If HYDDEP > SOLDEP Then HYDDEP = SOLDEP
       ATSW60 = HYDDEP * EXTR * MAI
       TTSW60 = HYDDEP * EXTR
       WLL60 = HYDDEP * CLL
       WSAT60 = HYDDEP * SAT
       WAT60 = WLL60 + ATSW60
       
       EOSMIN = 1.5:    WETWAT = 10:     KET = 0.5:     CALB = 0.23:
       LAI = 0:         BLSLAI = 0:
       If DEPORT > 800 Then ETLAIMN = 1 Else ETLAIMN = 0
       
       SMg = ATSW                   '<--------------------------------------------- *** WF
       SMb = 0
       SM = SMg + SMb
       WSTORGg = WSTORG
       WSTORGb = 0
       SUMEg = 0:     SUMEb = 0:    SUMTg = 0:    SUMTb = 0  '<-----------------------

       DYSE = 1:      CTR = 0:      CE = 0:       CRAIN = 0:    WatDep = 0:
       CRUNOF = 0:    CIRGW = 0:    IRGNO = 0:    DTU = 0:
       
       iniSW = 1
  End If

'------------------------------- Balance at DAP=1
  If DAP = 1 Then
     ISOLWAT0 = ISOLWAT:  ISOLWAT = ATSW + WSTORG
     CTR0 = CTR:          CTR = 0
     CE0 = CE:            CE = 0
     CRAIN0 = CRAIN:      CRAIN = 0
     CRUNOF0 = CRUNOF:    CRUNOF = 0
     
     SUMEg = 0:     SUMEb = 0:    SUMTg = 0:    SUMTb = 0  '<-----------------------***WF
  End If

'------------------------------- LAI for soil evaporation
  If NDS <= frBLS Then ETLAI = LAI Else ETLAI = BLSLAI
  If ETLAI < ETLAIMN Then ETLAI = ETLAIMN

'------------------------------- Drainage
  If ATSW1 <= TTSW1 Then
     DRAIN1 = 0
  ElseIf ATSW1 > TTSW1 Then
     DRAIN1 = (ATSW1 - TTSW1) * DRAINF
  End If
  
  If ATSW <= TTSW Then
     DRAIN = 0
  ElseIf ATSW > TTSW Then
     DRAIN = (ATSW - TTSW) * DRAINF
  End If
  
  '--- Drain from Hyddep (60 cm)
  If ATSW60 <= TTSW60 Then
     DRAIN60 = 0
  ElseIf ATSW60 > TTSW60 Then
     DRAIN60 = (ATSW60 - TTSW60) * DRAINF
  End If
  
  WSTORG = WSTORG + DRAIN - EWAT
  If WSTORG < 0 Then WSTORG = 0
  
  Dg = DRAIN * SMg / (SM + 0.000001)    '<--------------------------------------------- *** WF
  Db = DRAIN * SMb / (SM + 0.000001)
  WSTORGg = WSTORGg + Dg - NWg
  WSTORGb = WSTORGb + Db - NWb              '---------------------------------------------------
  

  
'------------------------------- Irrigation
  If water = 1 And FTSW <= IRGLVL And NDS > 0 And NDS < (0.95 * frPM) Then
     IRGW = (TTSW - ATSW)
     IRGNO = IRGNO + 1
  Else
     IRGW = 0
  End If
  
  CIRGW = CIRGW + IRGW

'------------- Rice water balance ************************
  If minWH > 0 Then
     WatDep = (WAT1 - DRAIN1 - WSAT1)
     If WatDep < 0 Then WatDep = 0

     If water = 1 And WatDep <= minWH And NDS > 0 And NDS < (0.95 * frTSG) Then
        IRGW = (maxWH - WatDep)
        IRGNO = IRGNO + 1
     Else
        IRGW = 0
     End If
     CIRGW = CIRGW + IRGW
     
  End If

'--------------------------- Water exploitation by root growth
  GRTD = GRTDP * DTU             'from mm per oC to mm per day
  If NDS < frBRG Then GRTD = 0
  If NDS > frTRG Then GRTD = 0
  If DDMP = 0 Then GRTD = 0
  If DEPORT >= SOLDEP Then GRTD = 0
  If DEPORT >= MEED Then GRTD = 0
  If WSTORG = 0 Then GRTD = 0
  DEPORT = DEPORT + GRTD

  EWAT = GRTD * EXTR
  If EWAT > WSTORG Then EWAT = WSTORG

'------------------------------- Runoff
 '--- from rainfed & irrigated lands except RICE
  RUNOF = 0: RAIN2 = RAIN
  If water = 1 Or water = 2 And minWH = 0 Then
     CN3 = CN2 * Exp(0.00673 * (100 - CN2))
     CN2S = 0.333 * (CN3 - CN2) * (1 - 2 * Exp(-13.86 * Slope)) + CN2
     COVER = (1 - Exp(-KET * ETLAI)) * 100
     CN2C = CN2S - COVER * 0.25
     If (CN2S - CN2C) > 20 Then CN2C = CN2S - 20
     CN1 = CN2C - (20 * (100 - CN2C)) / (100 - CN2C + Exp(2.533 - 0.0636 * (100 - CN2C)))
     If CN1 < 0 Then CN1 = 0.0001                                   '<<<<<<<<<<<<<<<<<<<<<+==================
     SMAX = 254 * (100 / CN1 - 1)
     smcfac = (1 - ATSW60 / (1.12 * TTSW60))                        '<<<<<<<<<<<<<<<<<<<<<+==================
     If smcfac < 0 Then smcfac = 0                                  '<<<<<<<<<<<<<<<<<<<<<+==================
     S = SMAX * smcfac                                              '<<<<<<<<<<<<<<<<<<<<<+==================
     If RAIN2 > 0.2 * S Then
        RUNOF = ((RAIN2 - 0.2 * S) ^ 2) / (RAIN2 + 0.8 * S)
     ElseIf RAIN2 <= 0.2 * S Then
        RUNOF = 0
     End If
  End If
   
 '--- from saturated soil under both rainfed and irrigated except for RICE
  If (WAT60 - DRAIN60 - RUNOF) > WSAT60 And minWH = 0 Then
     RUNOF60 = (WAT60 - WSAT60 - DRAIN60 - RUNOF) * SDRAINF
     If RUNOF60 < 0 Then RUNOF60 = 0
  Else
     RUNOF60 = 0
  End If
  
  RUNOF = RUNOF + RUNOF60
  
  CRAIN = CRAIN + RAIN
  CRUNOF = CRUNOF + RUNOF
    
'------------------------------- Potential ET
  TD = 0.6 * TMAX + 0.4 * TMIN
  ALBEDO = CALB * (1 - Exp(-KET * ETLAI)) + SALB * Exp(-KET * ETLAI)
  EEQ = SRAD * (0.004876 - 0.004374 * ALBEDO) * (TD + 29)
  PET = EEQ * 1.1
  If TMAX > 34 Then PET = EEQ * ((TMAX - 34) * 0.05 + 1.1)
  If TMAX < 5 Then PET = EEQ * 0.01 * Exp(0.18 * (TMAX + 20))
  
'------------------------------- Soil evaporation
  EOS = PET * Exp(-KET * ETLAI)
  If PET > EOSMIN And EOS < EOSMIN Then EOS = EOSMIN
  
  SEVP = EOS
  If (RAIN + IRGW) > WETWAT Then DYSE = 1
  If DYSE > 1 Or FTSW < 0.5 Or ATSW1 <= 1 Then
     SEVP = EOS * ((DYSE + 1) ^ 0.5 - DYSE ^ 0.5)
     DYSE = DYSE + 1
  End If

  CE = CE + SEVP

'------------------------------- Plant transpiration
  VPTMIN = 0.6108 * Exp(17.27 * TMIN / (TMIN + 237.3))
  VPTMAX = 0.6108 * Exp(17.27 * TMAX / (TMAX + 237.3))
  VPD = VPDF * (VPTMAX - VPTMIN)
  TR = DDMP * VPD / TEC         'VPD in kPa, TEC in Pa
  If TR < 0 Then TR = 0
  CTR = CTR + TR
   
  If DEPORT <= DEP1 Then
     TR1 = TR
  ElseIf DEPORT > DEP1 Then
     If FTSW1 > WSSG Then RT1 = 1 Else RT1 = FTSW1 / WSSG
     TR1 = TR * RT1
  End If

'------------------------------- Updating
  ATSW1 = ATSW1 + RAIN + IRGW - DRAIN1 - RUNOF - TR1 - SEVP
  If ATSW1 < 0 Then ATSW1 = 0
  FTSW1 = ATSW1 / TTSW1
  WAT1 = WLL1 + ATSW1

  ATSW = ATSW + RAIN + IRGW + EWAT - DRAIN - RUNOF - TR - SEVP
  If ATSW < 0 Then ATSW = 0
  TTSW = DEPORT * EXTR
  WATRL = DEPORT * CLL + ATSW
  WSATRL = DEPORT * SAT
  FTSW = ATSW / TTSW
  
  ATSW60 = ATSW60 + RAIN + IRGW - DRAIN60 - RUNOF - TR - SEVP
  If ATSW60 < 0 Then ATSW60 = 0
  FTSW60 = ATSW60 / TTSW60
  WAT60 = WLL60 + ATSW60
  
  
'<--------------------------------------------------------------------*** WF
  Rg = RUNOF * RAIN / (RAIN + IRGW + 0.00001)
  Rb = RUNOF * IRGW / (RAIN + IRGW + 0.00001)
  'Dg = DRAIN * SMg / SM            'already included, see above
  'Db = DRAIN * SMb / SM
  Eg = SEVP * SMg / (SM + 0.000001)
  Eb = SEVP * SMb / (SM + 0.000001)
  Tg = TR * SMg / (SM + 0.000001)
  Tb = TR * SMb / (SM + 0.000001)
  NWg = EWAT * WSTORGg / (WSTORG + 0.000001)
  NWb = EWAT * WSTORGb / (WSTORG + 0.000001)
  
  SMg = SMg + RAIN + NWg - Dg - Rg - Tg - Eg
  If SMg < 0 Then SMg = 0
  SMb = SMb + IRGW + NWb - Db - Rb - Tb - Eb
  If SMb < 0 Then SMb = 0
  SM = SMg + SMb
  SUMEg = SUMEg + Eg
  SUMEb = SUMEb + Eb
  SUMTg = SUMTg + Tg
  SUMTb = SUMTb + Tb
'------------------------
  

'------------------------------- Water-stress-factors
  If FTSW > WSSL Then WSFL = 1 Else WSFL = FTSW / WSSL
  If FTSW > WSSG Then WSFG = 1 Else WSFG = FTSW / WSSG
  WSFDS = (1 - WSFG) * WSSD + 1
 
  If WATRL > (0.99 * WSATRL) And minWH = 0 Then
     WSFN = 0:  WSFG = 0:   WSFL = 0:
  End If
Return




FindSimSowDate: '////////////////////////////////// FIND SIMULATION AND SOWING DATES
If SimDoy = 400 Then
   Sheet10.Cells(scyrCntr + 1, 1).Formula = scnName
   Sheet10.Cells(scyrCntr + 1, 2).Formula = locName
   Sheet10.Cells(scyrCntr + 1, 3).Formula = mngName
   Sheet10.Cells(scyrCntr + 1, 4).Formula = solName
   Sheet10.Cells(scyrCntr + 1, 5).Formula = crpName
   Sheet10.Cells(scyrCntr + 1, 6) = Pyear
   Pdoy = "":     dtBSG = "":   dtTSG = "":    dtHAR = "":   WTOP = "":    WGRN = "":    HI99 = "":
   ISOLWAT = "":  CRAIN = "":   CIRGW = "":    IRGNO = "":   ATSW = "":    CRUNOF = "":  CE = "":      CTR = "": WSTORG = ""
   ET99 = "":     EET99 = "":   SUMIPAR = "":  AVGFINT = "": RUE99 = "":   WI99 = "":    Ft99 = "":    TE99 = "":
   MXXLAI = "":   Ysalt = "":   Ywet = "":     SRAINT = "":  MTMINT = "":  MTMAXT = "":  SSRADT = "":  SUMETT = "":
   SRAIN2 = "":   MTMIN2 = "":  MTMAX2 = "":   SSRAD2 = "":  SUMET2 = "":  SRAIN3 = "":  MTMIN3 = "":
   MTMAX3 = "":   SSRAD3 = "":  SUMET3 = "":
   MAT = 1
   Return
End If

If FixFind = 91 Then
   SimDoy = 1: Pdoy = 2
End If

Do    '---- this finds start simulation date
    Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
    DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
    SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
    TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
    TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
    RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
    wthRow = wthRow + 1
Loop Until Yr = Pyear And DOY = SimDoy

Do    '---- this finds sowing date (FixFind=0) or first date in the sowing window (for FixFind =1, 2 or 3)
    Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
    DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
    SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
    TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
    TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
    RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
    wthRow = wthRow + 1
       
    TMIN = TMIN + tchng
    TMAX = TMAX + tchng
    RAIN = RAIN * pchng
    TMP = (TMAX + TMIN) / 2

    If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
    NDS = 0: DTU = 0:
Loop Until Yr = Pyear And DOY = Pdoy


If FixFind = 0 Then
    '------- Fixed sowing date
    '------- nothing to do
ElseIf FixFind = 1 Then
    '------- Sow in the 5-th day of a 5-day rainfree period
     R1 = 99:      R2 = 99:     R3 = 99:    R4 = 99:   R5 = 99
     Nfixfind = 0: SUMRAIN = 99:     CumFind = 0
     Do
        Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
        DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
        SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
        TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
        TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
        RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
        wthRow = wthRow + 1
        TMIN = TMIN + tchng
        TMAX = TMAX + tchng
        RAIN = RAIN * pchng
        TMP = (TMAX + TMIN) / 2
    
        R5 = R4: R4 = R3: R3 = R2: R2 = R1: R1 = RAIN
        SUMRAIN = R1 + R2 + R3 + R4 + R5
        Nfixfind = Nfixfind + 1
    
        If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1: MATYP = 7
        If MAT = 1 Then Exit Do
     Loop Until SUMRAIN = 0 And Nfixfind >= RfreeP
     Pdoy = DOY
     
ElseIf FixFind = 2 Then
    '-------- Sow in the 5th day of a 5-day rainfree period + temp> x oC
     T1 = 0:    T2 = 0:     T3 = 0:     T4 = 0:     T5 = 0
     R1 = 99:   R2 = 99:    R3 = 99:    R4 = 99:    R5 = 99
     Nfixfind = 0:          SUMRAIN = 99:           CumFind = 0
     Do
        Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
        DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
        SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
        TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
        TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
        RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
        wthRow = wthRow + 1
        TMIN = TMIN + tchng
        TMAX = TMAX + tchng
        RAIN = RAIN * pchng
        TMP = (TMAX + TMIN) / 2
        
        T5 = T4: R5 = R4:  T4 = T3: R4 = R3:  T3 = T2: R3 = R2:  T2 = T1: R2 = R1
        T1 = TMP: R1 = RAIN
        MVMTMP = (T1 + T2 + T3 + T4 + T5) / 5
        SUMRAIN = R1 + R2 + R3 + R4 + R5
        Nfixfind = Nfixfind + 1
    
        If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
        If CumFind > SearchDur Then MAT = 1: MATYP = 7
        If MAT = 1 Then Exit Do
     Loop Until MVMTMP > SowTmp And SUMRAIN = 0 And Nfixfind >= RfreeP
     Pdoy = DOY

ElseIf FixFind = 3 Then
    '-------- Sow in the 5th day of a 5-day rainfree period + temp< x oC
     T1 = 0:    T2 = 0:     T3 = 0:     T4 = 0:     T5 = 0
     R1 = 99:   R2 = 99:    R3 = 99:    R4 = 99:    R5 = 99
     Nfixfind = 0:          SUMRAIN = 99:           CumFind = 0
     Do
        Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
        DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
        SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
        TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
        TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
        RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
        wthRow = wthRow + 1
        TMIN = TMIN + tchng
        TMAX = TMAX + tchng
        RAIN = RAIN * pchng
        TMP = (TMAX + TMIN) / 2
        
        T5 = T4: R5 = R4:  T4 = T3: R4 = R3:  T3 = T2: R3 = R2:  T2 = T1: R2 = R1
        T1 = TMP: R1 = RAIN
        MVMTMP = (T1 + T2 + T3 + T4 + T5) / 5
        SUMRAIN = R1 + R2 + R3 + R4 + R5
        Nfixfind = Nfixfind + 1
    
        If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
        If CumFind > SearchDur Then MAT = 1: MATYP = 7
        If MAT = 1 Then Exit Do
     Loop Until MVMTMP < SowTmp And SUMRAIN = 0 And Nfixfind >= RfreeP
     Pdoy = DOY

ElseIf FixFind = 4 Then
    '---------- Sow when top-layer FTSW1 => SowWat; soilWater should be 'ON'
     CumFind = 0
     Do
        Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
        DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
        SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
        TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
        TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
        RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
        wthRow = wthRow + 1
        TMIN = TMIN + tchng
        TMAX = TMAX + tchng
        RAIN = RAIN * pchng
        TMP = (TMAX + TMIN) / 2
     
        If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1: MATYP = 7
     Loop Until FTSW1 >= SowWat Or MAT = 1
     Pdoy = DOY
        
ElseIf FixFind = 5 Then
    '---------- Sow when top-layer FTSW1 <= SowWat; soilWater should be 'ON'
     CumFind = 0
     Do
        Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
        DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
        SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
        TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
        TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
        RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
        wthRow = wthRow + 1
        TMIN = TMIN + tchng
        TMAX = TMAX + tchng
        RAIN = RAIN * pchng
        TMP = (TMAX + TMIN) / 2
    
        If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1: MATYP = 7
     Loop Until FTSW1 <= SowWat Or MAT = 1
     Pdoy = DOY
        
ElseIf FixFind = 6 Then
    '-------- Sow when cum rain > SowWat over a 5-day period
     T1 = 0:    T2 = 0:     T3 = 0:     T4 = 0:     T5 = 0
     R1 = 0:    R2 = 0:     R3 = 0:     R4 = 0:     R5 = 0
     Nfixfind = 0:          SUMRAIN = 99:           CumFind = 0
     Do
        Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
        DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
        SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
        TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
        TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
        RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
        wthRow = wthRow + 1
        TMIN = TMIN + tchng
        TMAX = TMAX + tchng
        RAIN = RAIN * pchng
        TMP = (TMAX + TMIN) / 2
        
        T5 = T4: R5 = R4:  T4 = T3: R4 = R3:  T3 = T2: R3 = R2:  T2 = T1: R2 = R1
        T1 = TMP: R1 = RAIN
        MVMTMP = (T1 + T2 + T3 + T4 + T5) / 5
        SUMRAIN = R1 + R2 + R3 + R4 + R5
        Nfixfind = Nfixfind + 1
    
        If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1: MATYP = 7
        If MAT = 1 Then Exit Do
     Loop Until SUMRAIN >= SowWat And Nfixfind >= RfreeP
     Pdoy = DOY
     
ElseIf FixFind = 7 Then
    '-------- Sow when cum rain > SowWat over a 5-day period plus avg temp < SowTmp
     T1 = 0:    T2 = 0:     T3 = 0:     T4 = 0:     T5 = 0
     R1 = 0:    R2 = 0:     R3 = 0:     R4 = 0:     R5 = 0
     Nfixfind = 0:          SUMRAIN = 99:           CumFind = 0
     
     Do
        Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
        DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
        SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
        TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
        TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
        RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
        wthRow = wthRow + 1
        TMIN = TMIN + tchng
        TMAX = TMAX + tchng
        RAIN = RAIN * pchng
        TMP = (TMAX + TMIN) / 2
        
        T5 = T4: R5 = R4:  T4 = T3: R4 = R3:  T3 = T2: R3 = R2:  T2 = T1: R2 = R1
        T1 = TMP: R1 = RAIN
        MVMTMP = (T1 + T2 + T3 + T4 + T5) / 5
        SUMRAIN = R1 + R2 + R3 + R4 + R5
        Nfixfind = Nfixfind + 1
    
        If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1: MATYP = 7
        If MAT = 1 Then Exit Do
     Loop Until SUMRAIN >= SowWat And MVMTMP < SowTmp And Nfixfind >= RfreeP
     Pdoy = DOY
     
ElseIf FixFind = 91 Then
    '-------- Finding bud burst based on TU accumulation from 1st Jan.
     SForc = 0
     ForcTB = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 3)
     ForcReq = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 7)

     Do
        Yr = wb.Worksheets(sheetName).Cells(wthRow, 1)
        DOY = wb.Worksheets(sheetName).Cells(wthRow, 2)
        SRAD = wb.Worksheets(sheetName).Cells(wthRow, 3)
        TMAX = wb.Worksheets(sheetName).Cells(wthRow, 4)
        TMIN = wb.Worksheets(sheetName).Cells(wthRow, 5)
        RAIN = wb.Worksheets(sheetName).Cells(wthRow, 6)
        wthRow = wthRow + 1
        TMIN = TMIN + tchng
        TMAX = TMAX + tchng
        RAIN = RAIN * pchng
        TMP = (TMAX + TMIN) / 2
        
        DForc = TMP - ForcTB
        If DForc < 0 Then DForc = 0
        SForc = SForc + DForc

        If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
     Loop Until SForc >= ForcReq
     Pdoy = DOY
End If
     
If MAT = 1 Then
   Sheet10.Cells(scyrCntr + 1, 1).Formula = scnName
   Sheet10.Cells(scyrCntr + 1, 2).Formula = locName
   Sheet10.Cells(scyrCntr + 1, 3).Formula = mngName
   Sheet10.Cells(scyrCntr + 1, 4).Formula = solName
   Sheet10.Cells(scyrCntr + 1, 5).Formula = crpName
   Sheet10.Cells(scyrCntr + 1, 6) = Pyear
   Pdoy = "":     dtBSG = "":   dtTSG = "":    dtHAR = "":   WTOP = "":    WGRN = "":    HI99 = "":
   ISOLWAT = "":  CRAIN = "":   CIRGW = "":    IRGNO = "":   ATSW = "":    CRUNOF = "":  CE = "":      CTR = "":    WSTORG = ""
   ET99 = "":     EET99 = "":   SUMIPAR = "":  AVGFINT = "": RUE99 = "":   WI99 = "":    Ft99 = "":    TE99 = "":
   MXXLAI = "":   Ysalt = "":   Ywet = "":     SRAINT = "":  MTMINT = "":  MTMAXT = "":  SSRADT = "":  SUMETT = "":
   SRAIN2 = "":   MTMIN2 = "":  MTMAX2 = "":   SSRAD2 = "":  SUMET2 = "":  SRAIN3 = "":  MTMIN3 = "":
   MTMAX3 = "":   SSRAD3 = "":  SUMET3 = "":
End If
Return




Headers:    '////////////////////////////////// HEADERS
'Titles for daily output; when the model is run for 1-scenario-1-year
If scnNo = 1 And yrno = 1 Then
   Sheet4.Cells(1, 1) = "sName"
   Sheet4.Cells(1, 2) = "Location"
   Sheet4.Cells(1, 3) = "Manag"
   Sheet4.Cells(1, 4) = "Soil"
   Sheet4.Cells(1, 5) = "Crop"
   Sheet4.Cells(1, 6) = "Pyear"
   Sheet4.Cells(1, 7) = "DOY"
   Sheet4.Cells(1, 8) = "DAP"
   Sheet4.Cells(1, 9) = "TMP"
   Sheet4.Cells(1, 10) = "DTU"
   Sheet4.Cells(1, 11) = "NDS"
   Sheet4.Cells(1, 12) = "LAI"
   Sheet4.Cells(1, 13) = "TCFRUE"
   Sheet4.Cells(1, 14) = "FINT"
   Sheet4.Cells(1, 15) = "DDMP"
   Sheet4.Cells(1, 16) = "SGR"
   Sheet4.Cells(1, 17) = "WVEG"
   Sheet4.Cells(1, 18) = "WGRN"
   Sheet4.Cells(1, 19) = "WTOP"
   Sheet4.Cells(1, 20) = "DEPORT"
   Sheet4.Cells(1, 21) = "RAIN"
   Sheet4.Cells(1, 22) = "IRGW"
   Sheet4.Cells(1, 23) = "RUNOF"
   Sheet4.Cells(1, 24) = "PET"
   Sheet4.Cells(1, 25) = "SEVP"
   Sheet4.Cells(1, 26) = "TR"
   Sheet4.Cells(1, 27) = "DRAIN"
   Sheet4.Cells(1, 28) = "ATSW"
   Sheet4.Cells(1, 29) = "FTSW"
   Sheet4.Cells(1, 30) = "CRAIN"
   Sheet4.Cells(1, 31) = "CIRGW"
   Sheet4.Cells(1, 32) = "IRGNO"
   Sheet4.Cells(1, 33) = "CRUNOF"
   Sheet4.Cells(1, 34) = "CE"
   Sheet4.Cells(1, 35) = "CTR"
   Sheet4.Cells(1, 36) = "WSTORG"
   Sheet4.Cells(1, 37) = "WatDep"
   
End If

'Titles for each season/scenario output
   Sheet10.Cells(1, 1) = "sName"
   Sheet10.Cells(1, 2) = "Location"
   Sheet10.Cells(1, 3) = "Manag"
   Sheet10.Cells(1, 4) = "Soil"
   Sheet10.Cells(1, 5) = "Crop"
   Sheet10.Cells(1, 6) = "Pyear"
   Sheet10.Cells(1, 7) = "Pdoy"
   Sheet10.Cells(1, 8) = "dtBSG"
   Sheet10.Cells(1, 9) = "dtTSG"
   Sheet10.Cells(1, 10) = "dtHAR"
   Sheet10.Cells(1, 11) = "WTOP"
   Sheet10.Cells(1, 12) = "WGRN"
   Sheet10.Cells(1, 13) = "HI"
   Sheet10.Cells(1, 14) = "ISOLWAT"
   Sheet10.Cells(1, 15) = "CRAIN"
   Sheet10.Cells(1, 16) = "CIRGW"
   Sheet10.Cells(1, 17) = "IRGNO"
   Sheet10.Cells(1, 18) = "FATSW"
   Sheet10.Cells(1, 19) = "CRUNOF"
   Sheet10.Cells(1, 20) = "CE"
   Sheet10.Cells(1, 21) = "CTR"
   Sheet10.Cells(1, 22) = "CDRAIN"
   Sheet10.Cells(1, 23) = "ET"
   Sheet10.Cells(1, 24) = "E/ET"
   
   Sheet10.Cells(1, 25) = "CumIPAR"
   Sheet10.Cells(1, 26) = "Fi"
   Sheet10.Cells(1, 27) = "RUE"
   Sheet10.Cells(1, 28) = "WI"
   Sheet10.Cells(1, 29) = "Ft"
   Sheet10.Cells(1, 30) = "TE"
   Sheet10.Cells(1, 31) = "DorDoy"
   Sheet10.Cells(1, 32) = "MXLAI"
   Sheet10.Cells(1, 33) = "Ysalt"
   Sheet10.Cells(1, 34) = "Ywet"
   
   Sheet10.Cells(1, 35) = "RAINt"
   Sheet10.Cells(1, 36) = "TMINt"
   Sheet10.Cells(1, 37) = "TMAXt"
   Sheet10.Cells(1, 38) = "SRADt"
   Sheet10.Cells(1, 39) = "SUMETt"
   Sheet10.Cells(1, 40) = "RAIN2"
   Sheet10.Cells(1, 41) = "TMIN2"
   Sheet10.Cells(1, 42) = "TMAX2"
   Sheet10.Cells(1, 43) = "SRAD2"
   Sheet10.Cells(1, 44) = "SUMET2"
   Sheet10.Cells(1, 45) = "RAIN3"
   Sheet10.Cells(1, 46) = "TMIN3"
   Sheet10.Cells(1, 47) = "TMAX3"
   Sheet10.Cells(1, 48) = "SRAD3"
   Sheet10.Cells(1, 49) = "SUMET3"
   
   Sheet10.Cells(1, 51) = "Eg"          '<-----------------*** WF
   Sheet10.Cells(1, 52) = "Eb"
   Sheet10.Cells(1, 53) = "Tg"
   Sheet10.Cells(1, 54) = "Tb"
   Sheet10.Cells(1, 55) = "WFg"
   Sheet10.Cells(1, 56) = "WFb"
   'Sheet10.Cells(1, 57) = "WFiwv"       '------------------------
   
   
  
Return





SummaryPrintOut:    '////////////////////////////// SUMMARY PRINTOUT
'----------------------------- correction of yield for soil salinity
   EC = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 14)
   SaltTH = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 43)
   SaltSlope = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 44)
   SaltSlope = SaltSlope / 100
   MC = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 42)
   
   If EC <= SaltTH Then
      RYsalt = 1
   ElseIf EC > SaltTH Then
      RYsalt = 1 - SaltSlope * (EC - SaltTH)
   End If
   
   If WGRN = "" Then
      Ysalt = "": Ywet = "": HI99 = "": ET99 = "": EET9 = "":
      RUE99 = "": WI9 = "":  Ft99 = "": TE99 = ""
   Else
     If WGRN = 0 Then WGRN = 0.00001
     Ysalt = WGRN * RYsalt
     Ywet = Ysalt / (1 - MC / 100) * 10
    '------------------------------------------------------------------
     HI99 = WGRN / (WTOP + 0.00001) 'hi
     ET99 = CE + CTR
     EET99 = CE / (CE + CTR + 0.00001)
     RUE99 = WTOP / (SUMIPAR * AVGFINT + 0.0000001)      'RUE
     WI99 = ISOLWAT + CRAIN + CIRGW - ATSW           'WI
     Ft99 = CTR / (ISOLWAT + CRAIN + CIRGW - ATSW + 0.000001) 'Ft
     TE99 = WTOP / (CTR + 0.000001)                      'TE
   End If

   Sheet10.Cells(scyrCntr + 1, 1).Formula = scnName
   Sheet10.Cells(scyrCntr + 1, 2).Formula = locName
   Sheet10.Cells(scyrCntr + 1, 3).Formula = mngName
   Sheet10.Cells(scyrCntr + 1, 4).Formula = solName
   Sheet10.Cells(scyrCntr + 1, 5).Formula = crpName
   Sheet10.Cells(scyrCntr + 1, 6) = Pyear
   Sheet10.Cells(scyrCntr + 1, 7) = Pdoy
   Sheet10.Cells(scyrCntr + 1, 8) = dtBSG   'dtTSG
   Sheet10.Cells(scyrCntr + 1, 9) = dtTSG   'dtPM
   Sheet10.Cells(scyrCntr + 1, 10) = dtHAR   'dtMAT
   Sheet10.Cells(scyrCntr + 1, 11) = WTOP
   Sheet10.Cells(scyrCntr + 1, 12) = WGRN
   Sheet10.Cells(scyrCntr + 1, 13) = HI99
   Sheet10.Cells(scyrCntr + 1, 14) = ISOLWAT
   Sheet10.Cells(scyrCntr + 1, 15) = CRAIN
   Sheet10.Cells(scyrCntr + 1, 16) = CIRGW
   Sheet10.Cells(scyrCntr + 1, 17) = IRGNO
   Sheet10.Cells(scyrCntr + 1, 18) = ATSW
   Sheet10.Cells(scyrCntr + 1, 19) = CRUNOF
   Sheet10.Cells(scyrCntr + 1, 20) = CE
   Sheet10.Cells(scyrCntr + 1, 21) = CTR
   Sheet10.Cells(scyrCntr + 1, 22) = WSTORG
   Sheet10.Cells(scyrCntr + 1, 23) = ET99
   Sheet10.Cells(scyrCntr + 1, 24) = EET99
   
   Sheet10.Cells(scyrCntr + 1, 25) = SUMIPAR                            'CumIPAR
   Sheet10.Cells(scyrCntr + 1, 26) = AVGFINT                            'Fi
   Sheet10.Cells(scyrCntr + 1, 27) = RUE99
   Sheet10.Cells(scyrCntr + 1, 28) = WI99
   Sheet10.Cells(scyrCntr + 1, 29) = Ft99
   Sheet10.Cells(scyrCntr + 1, 30) = TE99
   
   Sheet10.Cells(scyrCntr + 1, 31) = DorDoy
    
   Sheet10.Cells(scyrCntr + 1, 32) = MXXLAI
   Sheet10.Cells(scyrCntr + 1, 33) = Ysalt
   Sheet10.Cells(scyrCntr + 1, 34) = Ywet
   
   Sheet10.Cells(scyrCntr + 1, 35) = SRAINT
   Sheet10.Cells(scyrCntr + 1, 36) = MTMINT
   Sheet10.Cells(scyrCntr + 1, 37) = MTMAXT
   Sheet10.Cells(scyrCntr + 1, 38) = SSRADT
   Sheet10.Cells(scyrCntr + 1, 39) = SUMETT
   Sheet10.Cells(scyrCntr + 1, 40) = SRAIN2
   Sheet10.Cells(scyrCntr + 1, 41) = MTMIN2
   Sheet10.Cells(scyrCntr + 1, 42) = MTMAX2
   Sheet10.Cells(scyrCntr + 1, 43) = SSRAD2
   Sheet10.Cells(scyrCntr + 1, 44) = SUMET2
   Sheet10.Cells(scyrCntr + 1, 45) = SRAIN3
   Sheet10.Cells(scyrCntr + 1, 46) = MTMIN3
   Sheet10.Cells(scyrCntr + 1, 47) = MTMAX3
   Sheet10.Cells(scyrCntr + 1, 48) = SSRAD3
   Sheet10.Cells(scyrCntr + 1, 49) = SUMET3

   Sheet10.Cells(scyrCntr + 1, 51) = SUMEg                                  '<-------------***WF
   Sheet10.Cells(scyrCntr + 1, 52) = SUMEb
   Sheet10.Cells(scyrCntr + 1, 53) = SUMTg
   Sheet10.Cells(scyrCntr + 1, 54) = SUMTb
   If Ywet > 0 Then
      Sheet10.Cells(scyrCntr + 1, 55) = (SUMEg + SUMTg) * 10 / (Ywet / 1000)
      Sheet10.Cells(scyrCntr + 1, 56) = (SUMEb + SUMTb) * 10 / (Ywet / 1000)
      'Sheet10.Cells(scyrCntr + 1, 57) = CIRGW * 10 / (Ywet / 1000)
   Else
      Sheet10.Cells(scyrCntr + 1, 55) = -99
      Sheet10.Cells(scyrCntr + 1, 56) = -99
      'Sheet10.Cells(scyrCntr + 1, 57) = -99
   End If                                    '-------------------
   
Return





DailyPrintOut:  '////////////////////////////////// DAILY PRINTOUT
dayCntr = dayCntr + 1
If scnNo = 1 And yrno = 1 Then
   Sheet4.Cells(dayCntr + 1, 1).Formula = scnName
   Sheet4.Cells(dayCntr + 1, 2).Formula = locName
   Sheet4.Cells(dayCntr + 1, 3).Formula = mngName
   Sheet4.Cells(dayCntr + 1, 4).Formula = solName
   Sheet4.Cells(dayCntr + 1, 5).Formula = crpName
   Sheet4.Cells(dayCntr + 1, 6) = Pyear
   Sheet4.Cells(dayCntr + 1, 7) = DOY
   Sheet4.Cells(dayCntr + 1, 8) = DAP
   Sheet4.Cells(dayCntr + 1, 9) = TMP
   Sheet4.Cells(dayCntr + 1, 10) = DTU
   Sheet4.Cells(dayCntr + 1, 11) = NDS
   Sheet4.Cells(dayCntr + 1, 12) = LAI
   Sheet4.Cells(dayCntr + 1, 13) = TCFRUE
   Sheet4.Cells(dayCntr + 1, 14) = FINT
   Sheet4.Cells(dayCntr + 1, 15) = DDMP
   Sheet4.Cells(dayCntr + 1, 16) = SGR
   Sheet4.Cells(dayCntr + 1, 17) = WVEG
   Sheet4.Cells(dayCntr + 1, 18) = WGRN
   Sheet4.Cells(dayCntr + 1, 19) = WTOP
   Sheet4.Cells(dayCntr + 1, 20) = DEPORT
   Sheet4.Cells(dayCntr + 1, 21) = RAIN
   Sheet4.Cells(dayCntr + 1, 22) = IRGW
   Sheet4.Cells(dayCntr + 1, 23) = RUNOF
   Sheet4.Cells(dayCntr + 1, 24) = PET
   Sheet4.Cells(dayCntr + 1, 25) = SEVP
   Sheet4.Cells(dayCntr + 1, 26) = TR
   Sheet4.Cells(dayCntr + 1, 27) = DRAIN
   Sheet4.Cells(dayCntr + 1, 28) = ATSW
   Sheet4.Cells(dayCntr + 1, 29) = FTSW
   Sheet4.Cells(dayCntr + 1, 30) = CRAIN
   Sheet4.Cells(dayCntr + 1, 31) = CIRGW
   Sheet4.Cells(dayCntr + 1, 32) = IRGNO
   Sheet4.Cells(dayCntr + 1, 33) = CRUNOF
   Sheet4.Cells(dayCntr + 1, 34) = CE
   Sheet4.Cells(dayCntr + 1, 35) = CTR
   Sheet4.Cells(dayCntr + 1, 36) = WSTORG
   Sheet4.Cells(dayCntr + 1, 37) = WatDep
End If
Return

End Sub '-------------------------------------------



