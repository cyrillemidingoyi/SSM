Attribute VB_Name = "Module2"
Sub wlm()
'----------------- A simple crop model for water-limited conditions
'----------------- Main progam
  GoSub ManagInputs
  GoSub InitialsHeaders
  GoSub FindSowingDate
  Do Until MAT = 1
     GoSub Weather
     GoSub Phenology
     GoSub CropLAI
     GoSub DMProduction
     GoSub DMDistribution
     If water = 1 Or water = 2 Then GoSub SoilWater
     GoSub DailyPrintOut
  Loop
  GoSub SummaryPrintOut
  Exit Sub
'----------------- End of main progam


ManagInputs:
  pyear = Sheet1.[b7]
  pdoy = Sheet1.[b8]
  PDEN = Sheet1.[b9]
    
  water = Sheet1.[b11]
  VPDF = Sheet1.[b12]
  IRGLVL = Sheet1.[b13]
Return


Weather:
   Row = Row + 1
   Yr = Sheet2.Range("A" & Row)
   DOY = Sheet2.Range("B" & Row)
   SRAD = Sheet2.Range("C" & Row)
   TMAX = Sheet2.Range("D" & Row)
   TMIN = Sheet2.Range("E" & Row)
   RAIN = Sheet2.Range("F" & Row)
   TMP = (TMAX + TMIN) / 2
Return


Phenology:
'------------------------------- Parameters and Initials
 If iniPheno = 0 Then
    TBD = Sheet5.[b7]
    TP1D = Sheet5.[b8]
    TP2D = Sheet5.[b9]
    TCD = Sheet5.[b10]
    tuSOWEMR = Sheet5.[b11]
    tuEMRTLM = Sheet5.[b12]
    tuTLMBSG = Sheet5.[b13]
    tuBSGTSG = Sheet5.[b14]
    tuTSGMAT = Sheet5.[b15]
    
    tuEMR = tuSOWEMR
    tuTLM = tuEMR + tuEMRTLM
    tuBSG = tuTLM + tuTLMBSG
    tuTSG = tuBSG + tuBSGTSG
    tuMAT = tuTSG + tuTSGMAT
         
    DAP = 0:       CTU = 0:      WSFD = 1:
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
  If CTU > tuEMR Then DTU = DTU * WSFD
  CTU = CTU + DTU
  DAP = DAP + 1
  
  If CTU < tuEMR Then DTEMR = DAP + 1 'Saving days to EMR
  If CTU < tuTLM Then DTTLM = DAP + 1 'Saving days to TLM
  If CTU < tuBSG Then DTBSG = DAP + 1 'Saving days to BSG
  If CTU < tuTSG Then DTTSG = DAP + 1 'Saving days to TSG
  If CTU < tuMAT Then DTMAT = DAP + 1 'Saving days to MAT
  
  If CTU > tuMAT Then MAT = 1
Return


CropLAI:
'------------------------------- LAI initials and pars
  If iniLAI = 0 Then
     PHYL = Sheet5.[b17]
     PLACON = Sheet5.[b18]
     PLAPOW = Sheet5.[b19]
     SLA = Sheet5.[b20]

     MSNN = 1:     PLA2 = 0:    PLA1 = 0:     LAI = 0:
     MXLAI = 0:    WSFL = 1:    iniLAI = 1
  End If
  
'------------------------------- Yesterday LAI to intercept PAR today
  LAI = LAI + GLAI - DLAI
  If LAI < 0 Then LAI = 0
  If LAI > MXLAI Then MXLAI = LAI   'Saving maximum LAI
    
'------------------------------- Daily increase and decrease in LAI today
  If CTU <= tuEMR Then
     GLAI = 0:  DLAI = 0
  ElseIf CTU > tuEMR And CTU <= tuTLM Then
     INODE = DTU / PHYL
     MSNN = MSNN + INODE
     PLA2 = PLACON * MSNN ^ PLAPOW
     GLAI = ((PLA2 - PLA1) * PDEN / 10000) * WSFL
     PLA1 = PLA2
     DLAI = 0
  ElseIf CTU > tuTLM And CTU <= tuBSG Then
     GLAI = GLF * SLA
     BSGLAI = LAI             'Saving LAI at BSG
     DLAI = 0
  ElseIf CTU > tuBSG Then
     GLAI = 0
     DLAI = DTU / (tuMAT - tuBSG) * BSGLAI
  End If
Return


DMProduction:
'------------------------------- Parameters and Initials
  If iniDMP = 0 Then
     TBRUE = Sheet5.[b22]
     TP1RUE = Sheet5.[b23]
     TP2RUE = Sheet5.[b24]
     TCRUE = Sheet5.[b25]
     KPAR = Sheet5.[b26]
     IRUE = Sheet5.[b27]
     
     WSFG = 1:   iniDMP = 1:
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

'------------------------------- Daily dry matter production
  FINT = 1 - Exp(-KPAR * LAI)
  DDMP = SRAD * 0.48 * FINT * RUE
Return


DMDistribution:
'------------------------------- Parameters and Initials
  If iniDMD = 0 Then
     FLF1A = Sheet5.[b29]
     FLF1B = Sheet5.[b30]
     WTOPL = Sheet5.[b31]
     FLF2 = Sheet5.[b32]
     FRTRL = Sheet5.[b33]
     GCC = Sheet5.[b34]

     WLF = 0.5:    WST = 0.5:     WVEG = WLF + WST:
     WGRN = 0:     iniDMD = 1:
  End If

'------------------------------- Biomass partitioning and yield formation
  If CTU <= tuEMR Or CTU > tuTSG Then
     DDMP = 0:  GLF = 0:  GST = 0:  TRANSL = 0:  SGR = 0
  ElseIf CTU > tuEMR And CTU <= tuTLM Then
     If WTOP < WTOPL Then FLF1 = FLF1A Else FLF1 = FLF1B
     GLF = FLF1 * DDMP
     GST = DDMP - GLF
     SGR = 0
  ElseIf CTU > tuTLM And CTU <= tuBSG Then
     GLF = FLF2 * DDMP
     GST = DDMP - GLF
     SGR = 0
     BSGDM = WTOP                'Saving WTOP at BSG
  ElseIf CTU > tuBSG And CTU <= tuTSG Then
     GLF = 0:
     GST = 0:
     TRLDM = BSGDM * FRTRL
     TRANSL = DTU / (tuTSG - tuBSG) * TRLDM
     SGR = (DDMP + TRANSL) * GCC
  End If

  WLF = WLF + GLF
  WST = WST + GST
  WGRN = WGRN + SGR
  WVEG = WVEG + DDMP - (SGR / GCC)
  WTOP = WVEG + WGRN
Return


SoilWater:
'------------------------------- Parameters and Initials
  If iniSW = 0 Then
       DEPORT = Sheet5.[B36]
       MEED = Sheet5.[B37]
       GRTDP = Sheet5.[B38]
       tuBRG = tuEMR
       tuTRG = tuBSG
       TEC = Sheet5.[B39]
       WSSG = Sheet5.[B40]
       WSSL = Sheet5.[B41]
       WSSD = Sheet5.[B42]
       
       SOLDEP = Sheet7.[b7]
       DEP1 = Sheet7.[b8]
       SALB = Sheet7.[b9]
       CN = Sheet7.[b10]
       DRAINF = Sheet7.[b11]
       SAT = Sheet7.[b12]
       DUL = Sheet7.[b13]
       EXTR = Sheet7.[b14]
       CLL = DUL - EXTR
              
       MAI1 = Sheet7.[b16]
       MAI = Sheet7.[b17]

       IPATSW = SOLDEP * EXTR * MAI
       
       ATSW = DEPORT * EXTR * MAI1
       TTSW = DEPORT * EXTR
       FTSW = ATSW / TTSW
       WSTORG = IPATSW - ATSW

       ATSW1 = DEP1 * EXTR * MAI1
       TTSW1 = DEP1 * EXTR
       FTSW1 = ATSW1 / TTSW1
       
       WLL1 = DEP1 * CLL
       WAT1 = WLL1 + ATSW1
       WSAT1 = DEP1 * SAT

       EOSMIN = 1.5:  WETWAT = 10:  KET = 0.5:   CALB = 0.23:

       DYSE = 1:      CTR = 0:      CE = 0:      CRAIN = 0:
       CRUNOF = 0:    CIRGW = 0:    IRGNO = 0:   iniSW = 1
  End If

'------------------------------- Irrigation
  If water = 1 And FTSW <= IRGLVL And CTU < tuTSG Then
     IRGW = (TTSW - ATSW)
     IRGNO = IRGNO + 1
  Else
     IRGW = 0
  End If
  
  CIRGW = CIRGW + IRGW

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
  
  WSTORG = WSTORG + DRAIN - EWAT
  If WSTORG < 0 Then WSTORG = 0

'--------------------------- Water exploitation by root growth
  GRTD = GRTDP               'mm per day
  If CTU < tuBRG Then GRTD = 0
  If CTU > tuTRG Then GRTD = 0
  If DDMP = 0 Then GRTD = 0
  If DEPORT >= SOLDEP Then GRTD = 0
  If DEPORT >= MEED Then GRTD = 0
  If WSTORG = 0 Then GRTD = 0
  DEPORT = DEPORT + GRTD

  EWAT = GRTD * EXTR
  If EWAT > WSTORG Then EWAT = WSTORG

'------------------------------- Runoff
  RUNOF = 0
  If water = 2 And RAIN > 0.01 Then
     S = 254 * (100 / CN - 1)
     SWER = 0.15 * ((WSAT1 - WAT1) / (WSAT1 - WLL1))
     If SWER < 0 Then SWER = 0
     If (RAIN - SWER * S) > 0 Then
        RUNOF = (RAIN - SWER * S) ^ 2 / (RAIN + (1 - SWER) * S)
     Else
        RUNOF = 0
     End If
  End If
  
  If (WAT1 - DRAIN1) > WSAT1 Then
     RUNOF = RUNOF + (WAT1 - DRAIN1 - WSAT1)
  End If

  CRAIN = CRAIN + RAIN
  CRUNOF = CRUNOF + RUNOF
  
'------------------------------- LAI for soil evaporation
  If CTU <= tuBSG Then ETLAI = LAI Else ETLAI = BSGLAI
  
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
  FTSW = ATSW / TTSW

'------------------------------- Water-stress-factors
  If FTSW > WSSL Then WSFL = 1 Else WSFL = FTSW / WSSL
  If FTSW > WSSG Then WSFG = 1 Else WSFG = FTSW / WSSG
  WSFD = (1 - WSFG) * WSSD + 1
 
  If WAT1 > (0.95 * WSAT1) Then
     WSFG = 0:   WSFL = 0:   WSFD = 0
  End If
Return


FindSowingDate:
  Row = 10
  Do
     Row = Row + 1
     Yr = Sheet2.Range("A" & Row)
     DOY = Sheet2.Range("B" & Row)
     SRAD = Sheet2.Range("C" & Row)
     TMAX = Sheet2.Range("D" & Row)
     TMIN = Sheet2.Range("E" & Row)
     RAIN = Sheet2.Range("F" & Row)
  Loop Until Yr = pyear And DOY = pdoy
Return


InitialsHeaders:
'------------------------------- Initials
   MAT = 0
   iniPheno = 0
   iniLAI = 0
   iniDMP = 0
   iniDMD = 0
   iniSW = 0
   iniPNB = 0
   iniSNB = 0
'------------------------------- Headers
   Sheet4.Cells(2, 1) = "Year"
   Sheet4.Cells(2, 2) = "DOY"
   Sheet4.Cells(2, 3) = "DAP"
   Sheet4.Cells(2, 4) = "TMP"
   Sheet4.Cells(2, 5) = "DTU"
   Sheet4.Cells(2, 6) = "CTU"
   Sheet4.Cells(2, 7) = "MSNN"
   Sheet4.Cells(2, 8) = "GLAI"
   Sheet4.Cells(2, 9) = "DLAI"
   Sheet4.Cells(2, 10) = "LAI"
   Sheet4.Cells(2, 11) = "TCFRUE"
   Sheet4.Cells(2, 12) = "FINT"
   Sheet4.Cells(2, 13) = "DDMP"
   Sheet4.Cells(2, 14) = "GLF"
   Sheet4.Cells(2, 15) = "GST"
   Sheet4.Cells(2, 16) = "SGR"
   Sheet4.Cells(2, 17) = "WLF"
   Sheet4.Cells(2, 18) = "WST"
   Sheet4.Cells(2, 19) = "WVEG"
   Sheet4.Cells(2, 20) = "WGRN"
   Sheet4.Cells(2, 21) = "WTOP"
   If water = 1 Or water = 2 Then
   Sheet4.Cells(2, 22) = "DEPORT"
   Sheet4.Cells(2, 23) = "RAIN"
   Sheet4.Cells(2, 24) = "IRGW"
   Sheet4.Cells(2, 25) = "RUNOF"
   Sheet4.Cells(2, 26) = "PET"
   Sheet4.Cells(2, 27) = "SEVP"
   Sheet4.Cells(2, 28) = "TR"
   Sheet4.Cells(2, 29) = "DRAIN1"
   Sheet4.Cells(2, 30) = "ATSW"
   Sheet4.Cells(2, 31) = "FTSW"
   Sheet4.Cells(2, 32) = "CRAIN"
   Sheet4.Cells(2, 33) = "CIRGW"
   Sheet4.Cells(2, 34) = "IRGNO"
   Sheet4.Cells(2, 35) = "CRUNOF"
   Sheet4.Cells(2, 36) = "CE"
   Sheet4.Cells(2, 37) = "CTR"
   Sheet4.Cells(2, 38) = "WSTORG"
   End If
Return
  

SummaryPrintOut:
   Sheet1.[g8] = DTEMR
   Sheet1.[g9] = DTTLM
   Sheet1.[g10] = DTBSG
   Sheet1.[g11] = DTTSG
   Sheet1.[g12] = DTMAT
   Sheet1.[g15] = MXLAI
   Sheet1.[g16] = BSGLAI
   Sheet1.[g17] = BSGDM
   Sheet1.[G20] = WTOP
   Sheet1.[G21] = WGRN
   Sheet1.[G22] = WGRN / WTOP * 100
   
   If water = 1 Or water = 2 Then
      Sheet1.[G25] = IPATSW
      Sheet1.[G26] = CRAIN
      Sheet1.[G27] = CIRGW
      Sheet1.[G28] = IRGNO
   
      Sheet1.[G30] = ATSW
      Sheet1.[G31] = CRUNOF
      Sheet1.[G32] = CE
      Sheet1.[G33] = CTR
      Sheet1.[G34] = WSTORG
   
      Sheet1.[G36] = CE + CTR
      Sheet1.[G37] = CE / (CE + CTR)
   End If
Return


DailyPrintOut:
   Sheet4.Cells(DAP + 2, 1) = Yr
   Sheet4.Cells(DAP + 2, 2) = DOY
   Sheet4.Cells(DAP + 2, 3) = DAP
   Sheet4.Cells(DAP + 2, 4) = TMP
   Sheet4.Cells(DAP + 2, 5) = DTU
   Sheet4.Cells(DAP + 2, 6) = CTU
   Sheet4.Cells(DAP + 2, 7) = MSNN
   Sheet4.Cells(DAP + 2, 8) = GLAI
   Sheet4.Cells(DAP + 2, 9) = DLAI
   Sheet4.Cells(DAP + 2, 10) = LAI
   Sheet4.Cells(DAP + 2, 11) = TCFRUE
   Sheet4.Cells(DAP + 2, 12) = FINT
   Sheet4.Cells(DAP + 2, 13) = DDMP
   Sheet4.Cells(DAP + 2, 14) = GLF
   Sheet4.Cells(DAP + 2, 15) = GST
   Sheet4.Cells(DAP + 2, 16) = SGR
   Sheet4.Cells(DAP + 2, 17) = WLF
   Sheet4.Cells(DAP + 2, 18) = WST
   Sheet4.Cells(DAP + 2, 19) = WVEG
   Sheet4.Cells(DAP + 2, 20) = WGRN
   Sheet4.Cells(DAP + 2, 21) = WTOP
   If water = 1 Or water = 2 Then
   Sheet4.Cells(DAP + 2, 22) = DEPORT
   Sheet4.Cells(DAP + 2, 23) = RAIN
   Sheet4.Cells(DAP + 2, 24) = IRGW
   Sheet4.Cells(DAP + 2, 25) = RUNOF
   Sheet4.Cells(DAP + 2, 26) = PET
   Sheet4.Cells(DAP + 2, 27) = SEVP
   Sheet4.Cells(DAP + 2, 28) = TR
   Sheet4.Cells(DAP + 2, 29) = DRAIN1
   Sheet4.Cells(DAP + 2, 30) = ATSW
   Sheet4.Cells(DAP + 2, 31) = FTSW
   Sheet4.Cells(DAP + 2, 32) = CRAIN
   Sheet4.Cells(DAP + 2, 33) = CIRGW
   Sheet4.Cells(DAP + 2, 34) = IRGNO
   Sheet4.Cells(DAP + 2, 35) = CRUNOF
   Sheet4.Cells(DAP + 2, 36) = CE
   Sheet4.Cells(DAP + 2, 37) = CTR
   Sheet4.Cells(DAP + 2, 38) = WSTORG
   End If
Return

End Sub '-------------------------------------------


