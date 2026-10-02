Attribute VB_Name = "Module2"
Sub iCrop2N()
'SSM-iCrop2 is a simplified version of SSM-iCrop. The model was first built for
'iAgNexus project by Afshin Soltani, GUASNR, May-August 2016.

'----------------- Modifications/revisions
'Several options to find sowing date was added, 29 April 2017
'Simulation of several harvest and regrowth in forages included, 2 May 2017
'Water height in rice field and irrigation based on it incorporated, 9 May 2017
'Bud burst in trees is now found using forcing req, 13 May 2017
'StopDoy included, 25 June 2017
'MATYP included, 25 June 2017: type of manurity: (1) normal, (2) pre-mature (LAI<0.05), (3) Flood kill, and (4) StopDoy is reached, and (5) planting not possible in the sowing window.
'Irrigation at specified DAP, DOY or NDS is possible now, 10 January 2021
'Plant and soil N balance was included, 13 January 2021
'(Denitrification is increased from 0 at DUL to 1 at SAT) included but is inactive, 22 January 2021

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

    ReDim DAPIR(10), IRGWI(10), WAT01(10)
    ReDim DAPNF(10), NFERTI(10), VOLFI(10), NFA01(10)

    Pyear = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 4)
    yrno = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 5)
    wthRow = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 9)
    sheetName = ThisWorkbook.Worksheets("Location").Cells(LocRowNo, 10).Formula
    water = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 12)
    nitrogen = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 21)
    GoSub Headers
    For yrCntr = 1 To yrno
        GoSub LocManagInputs
        GoSub FindSimSowDate
        Do Until MAT = 1
           GoSub Weather
           GoSub Phenology
           If nitrogen = 0 Then GoSub CropLAI Else GoSub CropLAIN
           GoSub DMProduction
           If nitrogen = 2 Then GoSub PlantN
           If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
           If nitrogen = 2 Then GoSub SoilN
           GoSub DailyPrintOut
           
'   Sheet13.Cells(dayCntr + 1, 1) = DAP
'   Sheet13.Cells(dayCntr + 1, 2) = PDNF
'   Sheet13.Cells(dayCntr + 1, 3) = NFC
'   Sheet13.Cells(dayCntr + 1, 4) = NUP
'   Sheet13.Cells(dayCntr + 1, 5) = DNF
'   Sheet13.Cells(dayCntr + 1, 6) = BNF
          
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

  IrrigRowNo = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 20)
  If water = 3 Then
     IRNUM = ThisWorkbook.Worksheets("Irrigation").Cells(IrrigRowNo, 3)         'Number of irrg. application
     WATiT = ThisWorkbook.Worksheets("Irrigation").Cells(IrrigRowNo, 4)         '1=DAP-based, 2=NDS-based, 3=DOY-based

     For N = 1 To IRNUM
         DAPIR(N) = ThisWorkbook.Worksheets("Irrigation").Cells(IrrigRowNo, 4 + N * 2 - 1) 'Time of irrig. application
         IRGWI(N) = ThisWorkbook.Worksheets("Irrigation").Cells(IrrigRowNo, 4 + N * 2)   'Irrig. water (mm)
         WAT01(N) = 0
     Next N
  End If

  nitrogen = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 21)
  NfertRowNo = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 22)
  If nitrogen = 2 Then
     FN = ThisWorkbook.Worksheets("Nferti").Cells(NfertRowNo, 3)         'Number of N application
     NATiT = ThisWorkbook.Worksheets("Nferti").Cells(NfertRowNo, 4)      '1=DAP-based, 2=CBD-based,  3=DOY-based
     For N = 1 To FN
         DAPNF(N) = ThisWorkbook.Worksheets("Nferti").Cells(NfertRowNo, 4 + N * 3 - 2) 'Time of N application as top-dressing
         NFERTI(N) = ThisWorkbook.Worksheets("Nferti").Cells(NfertRowNo, 4 + N * 3 - 1) 'N fertilizer amount at the top-dressing (gN.m-2)
         VOLFI(N) = ThisWorkbook.Worksheets("Nferti").Cells(NfertRowNo, 4 + N * 3)  'Fraction volatilization
         NFA01(N) = 0
     Next N
  End If

  '------------------------------- Initials
  NDS = 0:     DAS = 0:     DAP = 0:    SNOW = 0:    MAT = 0:       CUMBNF = 0:
  WSFL = 1:    WSFG = 1:    WSFN = 1:   WSFDS = 1:   WSXF = 1:
  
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





Phenology:    '//////////////////////////////////// PHENOLOGY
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
    frBNF = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 49)
     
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
  
  If NDS >= 1 Then MAT = 1: MATYP = 1
  'If NDS > frBSG And LAI < 0.01 Then MAT = 1
  If DOY = StopDoy Then MAT = 1: MATYP = 4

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

    LAI1 = 0:      LAI2 = 0:      LAI = 0:      BLSLAI = 0:      MXXLAI = 0:
    iniLAI = 1:
End If
 
 GLAI = 0:     DLAI = 0
 If NDS >= frEMR And NDS < frBLS Then
     LAI2 = NDS / (NDS + Exp(AL - BL * NDS)) * LAIMX
     GLAI = (LAI2 - LAI1) * WSFL
     LAI1 = LAI2
     BLSLAI = LAI                         'Saving the value of LAI at BLS
  ElseIf NDS >= frBLS Then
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

  DLAIH = DLAI:   heatf = 1:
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
    c3c4 = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 30)
    HIMAX = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 31)
    HIMIN = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 32)
    PDHI = HIMAX / (tuHAR * (frTSG - frBSG))                      'per oC
    GCC = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 33)
    
    RUE385 = 1 * (1 + c3c4 * (Log(385 / 330) / Log(10)))          '385 is current climate [CO2]
    RUECO2 = 1 * (1 + c3c4 * (Log(CO2 / 330) / Log(10)))
    CO2RUE = RUECO2 / RUE385
    IRUE = IRUE * CO2RUE

    SUMFINT = 0:   SUMIPAR = 0:  WVEG = 1:   WGRN = 0:    WTOP = WVEG + WGRN:
    ClipCount = 0:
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
 If ClipNo > 0 And DOY <> StopDoy Then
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
       HYDDEP = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 14)
              
       MAI1 = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 14)
       MAI = ThisWorkbook.Worksheets("Manag").Cells(MangRowNo, 15)

       IPATSW = SOLDEP * EXTR * MAI
       
       ATSW = DEPORT * EXTR * MAI
       TTSW = DEPORT * EXTR
       FTSW = ATSW / TTSW
       WSTORG = IPATSW - ATSW

       ATSW1 = DEP1 * EXTR * MAI1
       TTSW1 = DEP1 * EXTR
       FTSW1 = ATSW1 / TTSW1
       
       WLL1 = DEP1 * CLL
       WAT1 = WLL1 + ATSW1
       WSAT1 = DEP1 * SAT
       
       If HYDDEP > SOLDEP Then HYDDEP = SOLDEP
       ATSW60 = HYDDEP * EXTR * MAI
       TTSW60 = HYDDEP * EXTR
       WLL60 = HYDDEP * CLL
       WDUL60 = HYDDEP * DUL
       WSAT60 = HYDDEP * SAT
       WAT60 = WLL60 + ATSW60

       EOSMIN = 1.5:    WETWAT = 10:     KET = 0.5:     CALB = 0.23:
       LAI = 0:         BLSLAI = 0:      DTU = 0:       DDMP = 0:
       If DEPORT > 800 Then ETLAIMN = 1 Else ETLAIMN = 0   'Accounts for dormant trees in winter

       DYSE = 1:      CTR = 0:      CE = 0:      CRAIN = 0:
       CRUNOF = 0:    CIRGW = 0:    IRGNO = 0:   DTU = 0:
       
       iniSW = 1
  End If

'------------------------------- Balance at DAP=1
  If DAP = 1 Then
     ISOLWAT = ATSW + WSTORG
     CTR0 = CTR:         CTR = 0
     CE0 = CE:           CE = 0
     CRAIN0 = CRAIN:     CRAIN = 0
     CRUNOF0 = CRUNOF:   CRUNOF = 0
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
  
'------------------------------- Irrigation
If water = 1 Then
    If FTSW <= IRGLVL And NDS > 0 And NDS < (0.975 * frPM) Then
       IRGW = (TTSW - ATSW)
       IRGNO = IRGNO + 1
    Else
       IRGW = 0
    End If

ElseIf water = 2 Then
    'nothing : rainfed
    IRGW = 0
ElseIf water = 3 Then
    IRGW = 0:
    If WATiT = 1 Then             'Irrig. appl. based on DAP
       For N = 1 To IRNUM
           If DAP = DAPIR(N) Then
              IRGW = IRGWI(N)             'mm
              IRGNO = IRGNO + 1
           End If
       Next N
    ElseIf WATiT = 2 Then         'Irrgig. appl. based on NDS with user-specified water
       For N = 1 To IRNUM
           If NDS >= DAPIR(N) And WAT01(N) = 0 Then
              IRGW = IRGWI(N)             'mm
              IRGNO = IRGNO + 1
              WAT01(N) = 1
           End If
       Next N
    ElseIf WATiT = 3 Then         'Irrgig. appl. based on DOY
       For N = 1 To IRNUM
           If DOY = DAPIR(N) Then
              IRGW = IRGWI(N)             'mm
              IRGNO = IRGNO + 1
           End If
       Next N
    ElseIf WATiT = 4 Then         'Irrgig. appl. based on NDS with automatic water
       For N = 1 To IRNUM
           If NDS >= DAPIR(N) And WAT01(N) = 0 Then
              IRGW = (TTSW - ATSW)    'mm
              If IRGW < 0 Then IRGW = 0
              IRGNO = IRGNO + 1
              WAT01(N) = 1
           End If
       Next N
    End If
End If

CIRGW = CIRGW + IRGW


'------------- Rice water balance ************************
  If minWH > 0 Then   '--------------- minWH>0 identifies rice flooded fields
     WatDep = (WAT1 - DRAIN1 - WSAT1)
     If WatDep < 0 Then WatDep = 0

     If water = 1 And WatDep <= minWH And NDS > 0 And NDS < (0.975 * frTSG) Then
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
 '--- from rainfed lands only
  RUNOF = 0: RAIN2 = RAIN
  If water = 2 Then
     CN3 = CN2 * Exp(0.00673 * (100 - CN2))
     CN2S = 0.333 * (CN3 - CN2) * (1 - 2 * Exp(-13.86 * Slope)) + CN2
     COVER = (1 - Exp(-KET * ETLAI)) * 100
     CN2C = CN2S - COVER * 0.25
     If (CN2S - CN2C) > 20 Then CN2C = CN2S - 20
     CN1 = CN2C - (20 * (100 - CN2C)) / (100 - CN2C + Exp(2.533 - 0.0636 * (100 - CN2C)))
     SMAX = 254 * (100 / CN1 - 1)
     S = SMAX * (1 - ATSW60 / (1.12 * TTSW60))
     If RAIN2 > 0.2 * S Then
        RUNOF = ((RAIN2 - 0.2 * S) ^ 2) / (RAIN2 + 0.8 * S)
     ElseIf RAIN2 <= 0.2 * S Then
        RUNOF = 0
     End If
  End If
   
 '--- from saturated soil under both rainfed and irrigated lands except RICE fields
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
  WDULRL = DEPORT * DUL
  FTSW = ATSW / TTSW
  
  ATSW60 = ATSW60 + RAIN + IRGW - DRAIN60 - RUNOF - TR - SEVP
  If ATSW60 < 0 Then ATSW60 = 0
  FTSW60 = ATSW60 / TTSW60
  WAT60 = WLL60 + ATSW60

'------------------------------- Water-stress-factors
  If FTSW > WSSL Then WSFL = 1 Else WSFL = FTSW / WSSL
  If FTSW > WSSG Then WSFG = 1 Else WSFG = FTSW / WSSG
  WSFN = WSFG
  WSFDS = (1 - WSFG) * WSSD + 1
  WSXF = 1
  
  If WATRL > (0.99 * WSATRL) And minWH = 0 Then
     WSFN = 0:  WSFG = 0:   WSFL = 0:  WSXF = 0
  End If
Return






CropLAIN:    '////////////////////////////////// CROP LAI NO N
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

    SLNG = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 43)
    SLNS = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 44)
 
    PART1 = Log((1 / y1LAI - 1) / (1 / x1NDS)):   PART2 = Log((1 / y2LAI - 1) / (1 / x2NDS))
    BL = (PART2 - PART1) / (x1NDS - x2NDS):       AL = PART1 + BL * x1NDS

    GLAI = 0:     LAI1 = 0:     LAI2 = 0:     LAI = 0:      BLSLAI = 0:      MXXLAI = 0:
    iniLAI = 1:
End If

'------------------------------- Yesterday LAI to intercept PAR today
  If GLAI <> 0 And GLAI > (INLF / SLNG) Then GLAI = (INLF / SLNG)
  
  LAI = LAI + GLAI - DLAI
  If LAI < 0 Then LAI = 0
  If LAI > MXXLAI Then MXXLAI = LAI     'Saving the value of actual maximum LAI
    
  If NDS > frBSG And NDS < frTSG And LAI < 0.05 Then
     NDS = frTSG
     MATYP = 2                          'pre-mature due to low LAI
  End If

'------------------------------- Daily increase and decrease in LAI today
  If NDS <= frEMR Then
     GLAI = 0:     DLAI = 0
  ElseIf NDS >= frEMR And NDS < frBLS Then
     LAI2 = NDS / (NDS + Exp(AL - BL * NDS)) * LAIMX
     GLAI = (LAI2 - LAI1) * WSFL
     LAI1 = LAI2
     BLSLAI = LAI                         'Saving the value of LAI at BLS
  ElseIf NDS >= frBLS Then
     GLAI = 0
    'LAI2 = BLSLAI * ((1.000001 - NDS) / (1 - frBLS)) ^ SRATE
    'DLAI = (LAI - LAI2) * WSFDS
  End If
  DLAI = XNLF / (SLNG - SLNS)

'------------------------------- Frost & Heat
  DLAIF = 0
  If NDS > frEMR And TMIN < FrzTh Then
     frstf = Abs(TMIN - FrzTh) * FrzLDR
     If frstf < 0 Then frstf = 0
     If frstf > 1 Then frstf = 1
     DLAIF = LAI * frstf
  End If
  If DLAI < DLAIF Then DLAI = DLAIF

  DLAIH = DLAI:   heatf = 1:
  If NDS > frEMR And TMAX > HeatTh Then
    'heatf = 4 - (1 - (TMAX - 34) / 2)              'Asseng-APSIM
    'If DLAI = 0 Then DLAI = DTU * 0.0002
     heatf = 1 + (TMAX - HeatTh) * HtLDR              'Semenov-Sirius
     If heatf < 1 Then heatf = 1
     DLAIH = DLAI * heatf
  End If
  If DLAI < DLAIH Then DLAI = DLAIH
Return





PlantN: '////////////////////////////////// PALNT N
  If iniPNB = 0 Then
    SLA = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 42)
    SLNG = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 43)
    SLNS = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 44)
    SNCG = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 45)
    SNCS = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 46)
    GNC = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 47)
    MXNUP = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 48)
   'bdBNF = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 49)  'this is now read in pheno sub-model

     WLF = 0.5:            WST = 0.5:
     NST = WST * SNCG:     NLF = LAI * SLNG:    CNUP = NST + NLF:
     NGRN = 0:             BNF = 0:             CUMBNF = 0:
     iniPNB = 1:
  End If

'------------------------------- Leaf & stem DM
  If NDS <= frEMR Or NDS > frTSG Then
     GLF = 0:   GST = 0:
  ElseIf NDS > frEMR And NDS < frTSG Then
     DDMP2 = DDMP - SGR * GCC
     If DDMP2 < 0 Then DDMP2 = 0
     GLF = GLAI / SLA
     If GLF > DDMP2 Then GLF = DDMP2
     GST = DDMP2 - GLF
     If GST < 0 Then GST = 0
  End If

  WLF = WLF + GLF
  WST = WST + GST
'---------------------------------------
  
  If NDS <= frEMR Or NDS > frTSG Then
       NUP = 0:    XNLF = 0:   XNST = 0:   INLF = 0:   INST = 0:   INGRN = 0:
  ElseIf NDS > frEMR And NDS < frBSG Then
       INGRN = 0
       NSTDF = (WST * SNCG) - NST
       If NSTDF < 0 Then NSTDF = 0
       NUP = (GST * SNCG) + (GLAI * SLNG) + NSTDF
       If NUP > MXNUP Then NUP = MXNUP
       NFC = NFC * 3 / 4 + NUP / WVEG * (1 / 4)   'from Sinclair et al. 2003 for legumes
       If NDS > frBNF Then NUP = NUP * WSFN       'legume
       If NUP < 0 Then NUP = 0
       If FTSW > 1 Then NUP = NUP * WSXF
       If DDMP = 0 Then NUP = 0
       If frBNF >= frBSG And NUP > SNAVL Then NUP = SNAVL   'for non-legume
       If NDS < frBNF And NUP > SNAVL Then NUP = SNAVL      'legume
       If NUP > SNAVL Then BNF = NUP - SNAVL                'legume
       If BNF < 0 Then BNF = 0
       CUMBNF = CUMBNF + BNF                                'legume

       If NST <= (WST * SNCS) Then
            INST = WST * SNCS - NST
            XNST = 0
            If INST >= NUP Then
                INLF = 0
                XNLF = INST - NUP
            ElseIf INST < NUP Then
                INLF = GLAI * SLNG
                If INLF > (NUP - INST) Then INLF = NUP - INST
                INST = NUP - INLF
                XNLF = 0
            End If
       ElseIf NST > (WST * SNCS) Then
            INLF = GLAI * SLNG
            XNLF = 0
            If INLF >= NUP Then
                INST = 0
                XNST = INLF - NUP
                If XNST > (NST - WST * SNCS) Then XNST = NST - WST * SNCS
                INLF = NUP + XNST
            ElseIf INLF < NUP Then
                INST = NUP - INLF
                XNST = 0
            End If
       End If
       'TRLNBSG = LAI * (SLNG - SLNS) + (NST - WST * SNCS)
  
  ElseIf NDS >= frBSG And NDS <= frTSG Then
       INGRN = SGR * GNC
       NUP = INGRN + (GST * SNCG) + (GLAI * SLNG)
       If NUP < 0 Then NUP = 0
       If NUP > MXNUP Then NUP = MXNUP

       If NDS < frBNF Then
           DNF = 0                               'before BNF activation OR for non-legum crops
       ElseIf NDS >= frBNF Then
           PDNF = NFC * WVEG                     'legume
           If PDNF > NUP Then PDNF = NUP         'legume
           DNF = PDNF * WSFN                     'legume
           If DDMP <= (SGR / GCC) Then DNF = 0   'legume
           If DDMP = 0 Then DNF = 0              'legume
       End If

       If FTSW > 1 Then NUP = NUP * WSXF
       If DDMP < (SGR / GCC) Then NUP = 0
       If DDMP = 0 Then NUP = 0
       If frBNF >= frBSG And NUP > SNAVL Then NUP = SNAVL   'for non-legume
       If NUP > (SNAVL + DNF) Then NUP = (SNAVL + DNF)
       BNF = NUP - SNAVL                                    'legume
       If BNF < 0 Then BNF = 0
       CUMBNF = CUMBNF + BNF                                'legume

       If NUP > INGRN Then
           'N is excess of seed needs
            NUP2 = NUP - INGRN                          '<--8888888
            If NST <= (WST * SNCS) Then
               INST = WST * SNCS - NST
               XNST = 0
               If INST >= NUP2 Then
                   INLF = 0
                   XNLF = INST - NUP2
               ElseIf INST < NUP2 Then
                   INLF = GLAI * SLNG
                   If INLF > (NUP2 - INST) Then INLF = NUP2 - INST
                   INST = NUP2 - INLF
                   XNLF = 0
               End If
            ElseIf NST > (WST * SNCS) Then
               INLF = GLAI * SLNG
               XNLF = 0
               If INLF >= NUP2 Then
                   INST = 0
                   XNST = INLF - NUP2
                   If XNST > (NST - WST * SNCS) Then XNST = NST - WST * SNCS
                   INLF = NUP2 + XNST
               ElseIf INLF < NUP2 Then
                   INST = NUP2 - INLF
                   XNST = 0
               End If
            End If
           
       ElseIf NUP <= INGRN Then
           'Need to transfer N from vegetative tissue
            INLF = 0
            INST = 0
            XNLF = (INGRN - NUP) * FXLF
            XNST = (INGRN - NUP) * (1 - FXLF)
       End If
  End If
  
  NST = NST + INST - XNST
  NLF = NLF + INLF - XNLF
  NVEG = NLF + NST
  NGRN = NGRN + INGRN
  CNUP = CNUP + NUP
  
  TRLN = LAI * (SLNG - SLNS) + (NST - WST * SNCS)
  FXLF = LAI * (SLNG - SLNS) / (TRLN + 0.000000000001)
  If FXLF > 1 Then FXLF = 1
  If FXLF < 0 Then FXLF = 0
Return









SoilN:
'------------------------------- Parameters and initials
   If iniSNB = 0 Then
      FG = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 15)     'Fraction soil > 2mm
      BD1 = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 16)    'Soil bulk density (g.cm-3)
      NORGP = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 17)  'Organic N (%)
      FMIN = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 18)   'Frac. Org N avail. for mineralization
      NO3 = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 19)    'gN.m-2
      NH4 = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 20)    'gN.m-2
          
      SOILM = HYDDEP * BD1 * (1 - FG) * 1000  'g.m-2
      NORG = NORGP * 0.01 * SOILM             'g.m-2
      MNORG = NORG * FMIN                     'gN.m-2 org. N avail. for miner.
      
      'NO3 = NO3 * (14 / 62) * 0.000001 * SOILM  'from ppm to gN.m-2
      'NH4 = NH4 * (14 / 18) * 0.000001 * SOILM  'from ppm to gN.m-2
          
      NSOL = (NO3 + NH4)             'gN.m-2
      NCON = NSOL / (WAT60 * 1000)   'gN.g-1 H2O
          
      INSOL = NSOL:   CNFERT = 0:     CNVOL = 0:
      CNLEACH = 0:    CNMIN = 0:      CNDNIT = 0:    iniSNB = 1:
   End If

'------------------------------- Initialization at DAP=1 (if you want model to be re-initialized at DAP=1)
   If DAP = 1 Then
      NORGP = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 17)  'Organic N (%)
      NO3 = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 19)    'gN.m-2
      NH4 = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 20)    'gN.m-2
    
      NORG = NORGP * 0.01 * SOILM             'g.m-2
      MNORG = NORG * FMIN                     'gN.m-2 org. N avail. for miner.
          
      NSOL = (NO3 + NH4)             'gN.m-2
      NCON = NSOL / (WAT60 * 1000)   'gN.g-1 H2O
          
      INSOL = NSOL:   CNFERT = 0:     CNVOL = 0:
      CNLEACH = 0:    CNMIN = 0:      CNDNIT = 0:
   End If

'------------------------------- N net mineralization
   TMPS = TMP
   If TMPS > 35 Then TMPS = 35
   KNMIN = 24 * Exp(17.753 - 6350.5 / (TMPS + 273)) / 168
   KN = 1 - Exp(-KNMIN)
   If FTSW60 < 0.9 Then RN = 1.111 * FTSW60
   If FTSW60 >= 0.9 Then RN = 10 - 10 * FTSW60
   If RN < 0 Then RN = 0
   NMIN = MNORG * RN * KN
   NMIN = NMIN * (0.0002 - NCON) / 0.0002      'threshold = 200 mgN.L-1
   If NMIN < 0 Then NMIN = 0
   MNORG = MNORG - NMIN

   CNMIN = CNMIN + NMIN

'------------------------------- N application & volatilization
NFERT = 0:   NVOL = 0
If NATiT = 1 Then          '---- N appl. based on DAP
   For N = 1 To FN
       If DAP = DAPNF(N) Then
          NFERT = NFERTI(N)             'gN.m-2
          VOLF = VOLFI(N) / 100
          NVOL = VOLF * NFERT           'gN.m-2
       End If
   Next N
ElseIf NATiT = 2 Then      '---- N appl. based on NDS
   For N = 1 To FN
       If NDS >= DAPNF(N) And NFA01(N) = 0 Then
          NFERT = NFERTI(N)             'gN.m-2
          VOLF = VOLFI(N) / 100
          NVOL = VOLF * NFERT           'gN.m-2
          NFA01(N) = 1
       End If
   Next N
ElseIf NATiT = 3 Then      '---- N appl. based on DOY
   For N = 1 To FN
       If DOY = DAPNF(N) Then
          NFERT = NFERTI(N)             'gN.m-2
          VOLF = VOLFI(N) / 100
          NVOL = VOLF * NFERT           'gN.m-2
       End If
   Next N
End If

CNFERT = CNFERT + NFERT
CNVOL = CNVOL + NVOL

'------------------------------- N downward movement
   NLEACH = NSOL * (DRAIN60 / (WAT60 + DRAIN60))     'gN.m-2                        ':::
   If NCON <= 0.000001 Then NLEACH = 0               'threshold = 1 mgN.L-1

   CNLEACH = CNLEACH + NLEACH

'------------------------------- N denitification
   NDNIT = 0
   If FTSW60 > 1 Then
      XNCON = NCON
      If XNCON > 0.0004 Then XNCON = 0.0004   'threshold = 400 mgN.L-1
      KDNIT = 6 * Exp(0.07735 * TMPS - 6.593)
      NDNIT = XNCON * (1 - Exp(-KDNIT))       'gN.g-1 H2O
      NDNIT = NDNIT * WAT60 * 1000            'gN.m-2
      'WFNDNIT = (WAT60 - WDUL60) / (WSAT60 - WDUL60)
      'If WFNDNIT > 1 Then WFNDNIT = 1
      'NDNIT = NDNIT * WFNDNIT
      depfac = 300 / HYDDEP                   'NDNIT only in top 30cm
      If depfac > 1 Then depfac = 1
      NDNIT = NDNIT * depfac
   End If
   If minWH > 0 Then NDNIT = 0                'Assuming no NDNIT in rice flooded fields
   
   CNDNIT = CNDNIT + NDNIT

'------------------------------ Frac. top layer with roots
   FROOT60 = DEPORT / HYDDEP
   If FROOT60 > 1 Then FROOT60 = 1

'------------------------------ Updating
   NSOL = NSOL + NMIN + NFERT - NVOL - NLEACH - NDNIT - (NUP - BNF)
   If NSOL < 0 Then NSOL = 0
   NCON = NSOL / (WAT60 * 1000)
 
   SNAVL = (NCON - 0.000001) * ATSW60 * 1000 * FROOT60    'threshold = 1 mgN.L-1
   If SNAVL < 0 Then SNAVL = 0
Return





FindSimSowDate: '////////////////////////////////// FIND SIMULATION AND SOWING DATES
If SimDoy = 400 Then
   Sheet10.Cells(scyrCntr + 1, 1).Formula = scnName
   Sheet10.Cells(scyrCntr + 1, 2).Formula = locName
   Sheet10.Cells(scyrCntr + 1, 3).Formula = mngName
   Sheet10.Cells(scyrCntr + 1, 4).Formula = solName
   Sheet10.Cells(scyrCntr + 1, 5).Formula = crpName
   Sheet10.Cells(scyrCntr + 1, 6) = Pyear
   Pdoy = "":     dtBSG = "":   dtTSG = "":    dtHAR = "": WTOP = "": WGRN = "": HI99 = "":
   ISOLWAT = "":  CRAIN = "":   CIRGW = "":    IRGNO = "": ATSW = "": CRUNOF = "": CE = "": CTR = "": WSTORG = ""
   ET99 = "":     EET99 = "":   SUMIPAR = "":  AVGFINT = "": RUE99 = "": WI99 = "": Ft99 = "": TE99 = "":
   MXXLAI = "":   Ysalt = "":   Ywet = "":     SRAINT = "":  MTMINT = "":  MTMAXT = "":  SSRADT = "":  SUMETT = "":
   SRAIN2 = "":   MTMIN2 = "":  MTMAX2 = "":   SSRAD2 = "": SUMET2 = "": SRAIN3 = "": MTMIN3 = "":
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

    NDS = 0:    DAP = 0:    NDS = 0: DTU = 0:
    If water = 1 Or water = 2 Or water = 3 Then GoSub SoilWater
Loop Until Yr = Pyear And DOY = Pdoy



'--------------------------------------- Options to find planting date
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
        If nitrogen = 2 Then GoSub SoilN
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1: MATYP = 5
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
        If nitrogen = 2 Then GoSub SoilN
        If CumFind > SearchDur Then MAT = 1: MATYP = 5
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
        If nitrogen = 2 Then GoSub SoilN
        If CumFind > SearchDur Then MAT = 1: MATYP = 5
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
        If nitrogen = 2 Then GoSub SoilN
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1: MATYP = 5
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
        If nitrogen = 2 Then GoSub SoilN
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1: MATYP = 5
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
        If nitrogen = 2 Then GoSub SoilN
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1: MATYP = 5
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
        If nitrogen = 2 Then GoSub SoilN
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1: MATYP = 5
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
        If nitrogen = 2 Then GoSub SoilN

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
   Sheet4.Cells(1, 38) = "NFERT"
   Sheet4.Cells(1, 39) = "CNFERT"
   Sheet4.Cells(1, 40) = "NVOL"
   Sheet4.Cells(1, 41) = "CNVOL"
   Sheet4.Cells(1, 42) = "NLEACH"
   Sheet4.Cells(1, 43) = "CNLEACH"
   Sheet4.Cells(1, 44) = "NMIN"
   Sheet4.Cells(1, 45) = "CNMIN"
   Sheet4.Cells(1, 46) = "NDNIT"
   Sheet4.Cells(1, 47) = "CNDNIT"
   Sheet4.Cells(1, 48) = "SNAVL"
   Sheet4.Cells(1, 49) = "NSOL"
   Sheet4.Cells(1, 50) = "NUP"
   Sheet4.Cells(1, 51) = "NLF"
   Sheet4.Cells(1, 52) = "NST"
   Sheet4.Cells(1, 53) = "NVEG"
   Sheet4.Cells(1, 54) = "NGRN"
   Sheet4.Cells(1, 55) = "CNUP"
   Sheet4.Cells(1, 56) = "CUMBNF"
   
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
   Sheet10.Cells(1, 25) = "MXLAI"
   Sheet10.Cells(1, 26) = "Ysalt"
   Sheet10.Cells(1, 27) = "Ywet"
   Sheet10.Cells(1, 28) = "NLF"
   Sheet10.Cells(1, 29) = "NST"
   Sheet10.Cells(1, 30) = "NVEG"
   Sheet10.Cells(1, 31) = "NGRN"
   Sheet10.Cells(1, 32) = "CNUP"
   Sheet10.Cells(1, 33) = "CUMBNF"
   Sheet10.Cells(1, 34) = "ISOLN"
   Sheet10.Cells(1, 35) = "CNFERT"
   Sheet10.Cells(1, 36) = "CNMIN"
   Sheet10.Cells(1, 37) = "CNSOL"
   Sheet10.Cells(1, 38) = "CNVOL"
   Sheet10.Cells(1, 39) = "CNLEACH"
   Sheet10.Cells(1, 40) = "CNDNIT"
   Sheet10.Cells(1, 41) = "MATYP"
   
   Sheet10.Cells(1, 42) = "RAINt"
   Sheet10.Cells(1, 43) = "TMINt"
   Sheet10.Cells(1, 44) = "TMAXt"
   Sheet10.Cells(1, 45) = "SRADt"
   Sheet10.Cells(1, 46) = "SUMETt"
   Sheet10.Cells(1, 47) = "RAIN2"
   Sheet10.Cells(1, 48) = "TMIN2"
   Sheet10.Cells(1, 49) = "TMAX2"
   Sheet10.Cells(1, 50) = "SRAD2"
   Sheet10.Cells(1, 51) = "SUMET2"
   Sheet10.Cells(1, 52) = "RAIN3"
   Sheet10.Cells(1, 53) = "TMIN3"
   Sheet10.Cells(1, 54) = "TMAX3"
   Sheet10.Cells(1, 55) = "SRAD3"
   Sheet10.Cells(1, 56) = "SUMET3"
   
Return





SummaryPrintOut:    '////////////////////////////// SUMMARY PRINTOUT
'----------------------------- correction of yield for soil salinity
   EC = ThisWorkbook.Worksheets("Soil").Cells(SoilRowNo, 21)
   SaltTH = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 51)
   SaltSlope = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 52)
   SaltSlope = SaltSlope / 100
   MC = ThisWorkbook.Worksheets("Crop").Cells(CropRowNo, 50)
   
   If EC <= SaltTH Then
      RYsalt = 1
   ElseIf EC > SaltTH Then
      RYsalt = 1 - SaltSlope * (EC - SaltTH)
   End If
   
   If WGRN = "" Then
      Ysalt = "": Ywet = "": HI99 = "": ET99 = "": EET9 = "":
      RUE99 = "": WI9 = "":  Ft99 = "": TE99 = ""
   Else
     Ysalt = WGRN * RYsalt
     Ywet = Ysalt / (1 - MC / 100) / 100
    '------------------------------------------------------------------
     HI99 = WGRN / (WTOP + 0.00001) 'hi
     ET99 = CE + CTR
     EET99 = CE / (CE + CTR + 0.00001)
     RUE99 = WTOP / (SUMIPAR * AVGFINT + 0.0000001)            'RUE
     WI99 = ISOLWAT + CRAIN + CIRGW - ATSW                     'WI
     Ft99 = CTR / (ISOLWAT + CRAIN + CIRGW - ATSW + 0.000001)  'Ft
     TE99 = WTOP / (CTR + 0.000001)                            'TE
   End If
   
   Sheet10.Cells(scyrCntr + 1, 1).Formula = scnName
   Sheet10.Cells(scyrCntr + 1, 2).Formula = locName
   Sheet10.Cells(scyrCntr + 1, 3).Formula = mngName
   Sheet10.Cells(scyrCntr + 1, 4).Formula = solName
   Sheet10.Cells(scyrCntr + 1, 5).Formula = crpName
   Sheet10.Cells(scyrCntr + 1, 6) = Pyear
   Sheet10.Cells(scyrCntr + 1, 7) = Pdoy
   Sheet10.Cells(scyrCntr + 1, 8) = dtBSG    'dtTSG
   Sheet10.Cells(scyrCntr + 1, 9) = dtTSG    'dtPM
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
       
   Sheet10.Cells(scyrCntr + 1, 25) = MXXLAI
   Sheet10.Cells(scyrCntr + 1, 26) = Ysalt
   Sheet10.Cells(scyrCntr + 1, 27) = Ywet
   
   Sheet10.Cells(scyrCntr + 1, 28) = NLF
   Sheet10.Cells(scyrCntr + 1, 29) = NST
   Sheet10.Cells(scyrCntr + 1, 30) = NVEG
   Sheet10.Cells(scyrCntr + 1, 31) = NGRN
   Sheet10.Cells(scyrCntr + 1, 32) = CNUP
   Sheet10.Cells(scyrCntr + 1, 33) = CUMBNF
   Sheet10.Cells(scyrCntr + 1, 34) = INSOL
   Sheet10.Cells(scyrCntr + 1, 35) = CNFERT
   Sheet10.Cells(scyrCntr + 1, 36) = CNMIN
   Sheet10.Cells(scyrCntr + 1, 37) = NSOL
   Sheet10.Cells(scyrCntr + 1, 38) = CNVOL
   Sheet10.Cells(scyrCntr + 1, 39) = CNLEACH
   Sheet10.Cells(scyrCntr + 1, 40) = CNDNIT
   Sheet10.Cells(scyrCntr + 1, 41) = MATYP
      
   Sheet10.Cells(scyrCntr + 1, 42) = SRAINT
   Sheet10.Cells(scyrCntr + 1, 43) = MTMINT
   Sheet10.Cells(scyrCntr + 1, 44) = MTMAXT
   Sheet10.Cells(scyrCntr + 1, 45) = SSRADT
   Sheet10.Cells(scyrCntr + 1, 46) = SUMETT
   Sheet10.Cells(scyrCntr + 1, 47) = SRAIN2
   Sheet10.Cells(scyrCntr + 1, 48) = MTMIN2
   Sheet10.Cells(scyrCntr + 1, 49) = MTMAX2
   Sheet10.Cells(scyrCntr + 1, 50) = SSRAD2
   Sheet10.Cells(scyrCntr + 1, 51) = SUMET2
   Sheet10.Cells(scyrCntr + 1, 52) = SRAIN3
   Sheet10.Cells(scyrCntr + 1, 53) = MTMIN3
   Sheet10.Cells(scyrCntr + 1, 54) = MTMAX3
   Sheet10.Cells(scyrCntr + 1, 55) = SSRAD3
   Sheet10.Cells(scyrCntr + 1, 56) = SUMET3
   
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
   
   Sheet4.Cells(dayCntr + 1, 38) = NFERT
   Sheet4.Cells(dayCntr + 1, 39) = CNFERT
   Sheet4.Cells(dayCntr + 1, 40) = NVOL
   Sheet4.Cells(dayCntr + 1, 41) = CNVOL
   Sheet4.Cells(dayCntr + 1, 42) = NLEACH
   Sheet4.Cells(dayCntr + 1, 43) = CNLEACH
   Sheet4.Cells(dayCntr + 1, 44) = NMIN
   Sheet4.Cells(dayCntr + 1, 45) = CNMIN
   Sheet4.Cells(dayCntr + 1, 46) = NDNIT
   Sheet4.Cells(dayCntr + 1, 47) = CNDNIT
   Sheet4.Cells(dayCntr + 1, 48) = SNAVL
   Sheet4.Cells(dayCntr + 1, 49) = NSOL
   Sheet4.Cells(dayCntr + 1, 50) = NUP
   Sheet4.Cells(dayCntr + 1, 51) = NLF
   Sheet4.Cells(dayCntr + 1, 52) = NST
   Sheet4.Cells(dayCntr + 1, 53) = NVEG
   Sheet4.Cells(dayCntr + 1, 54) = NGRN
   Sheet4.Cells(dayCntr + 1, 55) = CNUP
   Sheet4.Cells(dayCntr + 1, 56) = CUMBNF
   
   'Sheet12.Cells(dayCntr + 1, 1) = DAP
   'Sheet12.Cells(dayCntr + 1, 2) = FTSW
   'Sheet12.Cells(dayCntr + 1, 3) = WSFL
   'Sheet12.Cells(dayCntr + 1, 4) = WSFG
   'Sheet12.Cells(dayCntr + 1, 5) = WSFDS
End If
Return

End Sub '-------------------------------------------





