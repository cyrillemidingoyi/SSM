Attribute VB_Name = "Module2"
Sub nlm_L()
'----------------- A simple crop model for N-limited conditions - multi-layer version
  ReDim DLYER(10), MAI(10), DRAINF(10)
  ReDim WLAD(10), WLLL(10), WLUL(10), WLST(10), WL(10)
  ReDim ATSW(10), TTSW(10), FTSW(10), FLIN(10), FLOUT(10)
  ReDim RT(10), WU(10), SE(10), RLYER(10)
  ReDim DAPNF(10), NFERTI(10), VOLFI(10), MNORG(10), NSOL(10), NCON(10)
  ReDim NOUT(10), NMIN(10), NDNIT(10), NAVL(10), NU(10), NUDF(10)

'----------------- Main progam
  GoSub ManagInputs
  GoSub InitialsHeaders
  GoSub FindSowingDate
  Do Until MAT = 1
     GoSub Weather
     GoSub Phenology
     If nitrogen = 0 Then GoSub CropLAI
     If nitrogen = 1 Or nitrogen = 2 Then GoSub CropLAIN
     GoSub DMProduction
     GoSub DMDistribution
     If nitrogen = 1 Then GoSub LegumPlantN
     If nitrogen = 2 Then GoSub NonLegumPlantN
     If water = 1 Or water = 2 Then GoSub SoilWater
     If nitrogen = 2 Then GoSub SoilN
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
    
  nitrogen = Sheet1.[b17]
  If nitrogen = 2 Then
     FN = Sheet1.[b18]                            'Number of N application
     For N = 1 To FN
         DAPNF(N) = Sheet1.Range("B" & N + 21)    'Time of N application as top-dressing
         NFERTI(N) = Sheet1.Range("C" & N + 21)   'N fertilizer amount at the top-dressing (gN.m-2)
         VOLFI(N) = Sheet1.Range("D" & N + 21)    'Fraction volatilization
     Next N
  End If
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
'------------------------------- Pheno Parameters and Initials
 If iniPheno = 0 Then
    TBD = Sheet5.[b8]
    TP1D = Sheet5.[b9]
    TP2D = Sheet5.[b10]
    TCD = Sheet5.[b11]
    tuSOWEMR = Sheet5.[b12]
    tuEMRTLM = Sheet5.[b13]
    tuTLMBSG = Sheet5.[b14]
    tuBSGTSG = Sheet5.[b15]
    tuTSGMAT = Sheet5.[b16]
    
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
     PHYL = Sheet5.[b18]
     PLACON = Sheet5.[b19]
     PLAPOW = Sheet5.[b20]
     SLA = Sheet5.[b21]:

     MSNN = 1:     PLA2 = 0:    PLA1 = 0:    LAI = 0:
     MXLAI = 0:    WSFL = 1:    iniLAI = 1
  End If

'------------------------------- Yesterday LAI to intercept PAR today
  LAI = LAI + GLAI - DLAI
  If LAI < 0 Then LAI = 0
  If LAI > MXLAI Then MXLAI = LAI   'Saving maximum LAI
    
'------------------------------- Daily increase and decrease in LAI today
  If CTU <= tuEMR Then
     GLAI = 0:    DLAI = 0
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
     TBRUE = Sheet5.[b23]
     TP1RUE = Sheet5.[b24]
     TP2RUE = Sheet5.[b25]
     TCRUE = Sheet5.[b26]
     KPAR = Sheet5.[b27]
     IRUE = Sheet5.[b28]
     
     WSFG = 1:    iniDMP = 1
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
  
  RUE = IRUE * TCFRUE

'------------------------------- Daily dry matter production
  FINT = 1 - Exp(-KPAR * LAI)
  DDMP = SRAD * 0.48 * FINT * RUE * WSFG
Return


DMDistribution:
'------------------------------- Parameters and Initials
  If iniDMD = 0 Then
     FLF1A = Sheet5.[b30]
     FLF1B = Sheet5.[b31]
     WTOPL = Sheet5.[b32]
     FLF2 = Sheet5.[b33]
     FRTRL = Sheet5.[b34]
     GCC = Sheet5.[b35]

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
       DEPORT = Sheet5.[B37]    'mm
       MEED = Sheet5.[B38]      'mm
       GRTDP = Sheet5.[B39]     'mm
       tuBRG = tuEMR
       tuTRG = tuBSG
       TEC = Sheet5.[B40]
       WSSG = Sheet5.[B41]
       WSSL = Sheet5.[B42]
       WSSD = Sheet5.[B43]
       'GRTDP = (MEED - DEPORT) / (tuTRG - tuBRG)
       
       SALB = Sheet7.[b6]
       CN = Sheet7.[b7]
       LDRAIN = Sheet7.[b8]
       NLYER = Sheet7.[b9]
       
       EOSMIN = 1.5:    WETWAT = 10:     KET = 0.5:       CALB = 0.23:

       DYSE = 1:        CTR = 0:         CE = 0:          CRAIN = 0:
       CRUNOF = 0:      CIRGW = 0:       IRGNO = 0:       CDRAIN = 0:
       DPTOP = 0:       RTLN = 1:        WSOL = 0:        WDUL = 0:
       WAST = 0:        SOLDEP = 0:      ISOLWAT = 0:     AROOT = 1:

       For L = 1 To NLYER
           DLYER(L) = Sheet7.Range("B" & L + 10)     'mm
           SAT = Sheet7.Range("C" & L + 10)          'mm/mm
           DUL = Sheet7.Range("D" & L + 10)          'mm/mm
           EXTR = Sheet7.Range("E" & L + 10)         'mm/mm
           CLL = DUL - EXTR                          'mm/mm
           ADRY = CLL / 3                            'mm/mm
           DRAINF(L) = Sheet7.Range("F" & L + 10)
           MAI(L) = Sheet7.Range("G" & L + 10)       '0=cll, 1=dul
     
           WLAD(L) = ADRY * DLYER(L)
           WLLL(L) = CLL * DLYER(L)
           WLUL(L) = DUL * DLYER(L)
           WLST(L) = SAT * DLYER(L)
           WL(L) = WLLL(L) + (WLUL(L) - WLLL(L)) * MAI(L)
           ATSW(L) = WL(L) - WLLL(L)
           
           WSOL = WSOL + WL(L)
           WDUL = WDUL + WLUL(L)
           WSAT = WSAT + WLST(L)
        
           ISOLWAT = ISOLWAT + ATSW(L)
           SOLDEP = SOLDEP + DLYER(L)
       Next L
       iniSW = 1
  End If

'------------------------------- Irrigation
  If water = 1 And FTSWRZ <= IRGLVL And CTU < tuTSG Then
      IRGW = (TTSWRZ - ATSWRZ)
      IRGNO = IRGNO + 1
  Else
      IRGW = 0
  End If
  CIRGW = CIRGW + IRGW

'------------------------------- Drainage
  DRAIN = FLOUT(LDRAIN)
  CDRAIN = CDRAIN + DRAIN

'------------------------------- Root depth increase
  GRTD = GRTDP
  If CTU < tuBRG Then GRTD = 0
  If CTU > tuTRG Then GRTD = 0
  If DDMP = 0 Then GRTD = 0
  If DEPORT >= SOLDEP Then GRTD = 0
  If DEPORT >= MEED Then GRTD = 0
  If ATSW(RTLN) = 0 Then GRTD = 0
  DEPORT = DEPORT + GRTD

  DPTOP = 0:    RTLN = 0
  For L = 1 To NLYER            'Loop to find roots in each lyer
      RLYER(L) = DEPORT - DPTOP
      If RLYER(L) > DLYER(L) Then RLYER(L) = DLYER(L)
      If RLYER(L) < 0 Then RLYER(L) = 0
      If RLYER(L) > 0 Then RTLN = L
      DPTOP = DPTOP + DLYER(L)
  Next L

'------------------------------- Runoff
  RUNOF = 0
  If water = 2 And RAIN > 0.01 Then
     S = 254 * (100 / CN - 1)
     SWER = 0.15 * (((WLST(1) - WL(1)) / (WLST(1) - WLLL(1))) * 0.5 + ((WLST(2) - WL(2)) / (WLST(2) - WLLL(2))) * 0.5)
     If SWER < 0 Then SWER = 0
     If (RAIN - SWER * S) > 0 Then
        RUNOF = (RAIN - SWER * S) ^ 2 / (RAIN + (1 - SWER) * S)
     Else
        RUNOF = 0
     End If
  End If

  If WSOL > WSAT Then
     RUNOF = RUNOF + (WSOL - WSAT)
  End If

' If WL(1) > WLST(1) Then     '<------------------------------<<<<<<
'    RUNOF = RUNOF + (WL(1) - WLST(1))
' End If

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
  If DYSE > 1 Or FTSWRZ < 0.5 Then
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

'------------------------------- Updating
  WUUR = TR / AROOT:    TSE = SEVP:
  For L = 1 To NLYER
      WU(L) = RLYER(L) * RT(L) * WUUR
 
      SE(L) = TSE
      If SE(L) > ((WL(L) - WLAD(L)) * DRAINF(L)) Then SE(L) = ((WL(L) - WLAD(L)) * DRAINF(L))
      If WL(L) <= WLAD(L) Then SE(L) = 0
      TSE = TSE - SE(L)
      If TSE < 0 Then TSE = 0
  Next L

  WRZ = 0:      WRZUL = 0:     WRZST = 0:      ATSWRZ = 0:
  TTSWRZ = 0:   WSOL = 0:      ATSWSL = 0:     TTSWSL = 0:
  AROOT = 0:
  For L = 1 To NLYER
      If L = 1 Then
         FLIN(L) = RAIN + IRGW - RUNOF          'today recharge
      Else
         FLIN(L) = FLOUT(L - 1)
      End If
      If FLIN(L) < 0 Then FLIN(L) = 0

      WL(L) = WL(L) + FLIN(L) - WU(L) - SE(L)
      FLOUT(L) = (WL(L) - WLUL(L)) * DRAINF(L)
      If FLOUT(L) < 0 Then FLOUT(L) = 0
      WL(L) = WL(L) - FLOUT(L)

      ATSW(L) = WL(L) - WLLL(L)
      If ATSW(L) < 0 Then ATSW(L) = 0
      TTSW(L) = WLUL(L) - WLLL(L)
      FTSW(L) = ATSW(L) / TTSW(L)
      If FTSW(L) > WSSG Then RT(L) = 1 Else RT(L) = FTSW(L) / WSSG
      If RT(L) < 0 Then RT(L) = 0
      
      AROOT = AROOT + RLYER(L) * RT(L)
      WRZ = WRZ + WL(L) * (RLYER(L) / DLYER(L))
      WRZUL = WRZUL + WLUL(L) * (RLYER(L) / DLYER(L))
      WRZST = WRZST + WLST(L) * (RLYER(L) / DLYER(L))
      ATSWRZ = ATSWRZ + ATSW(L) * (RLYER(L) / DLYER(L))
      TTSWRZ = TTSWRZ + TTSW(L) * (RLYER(L) / DLYER(L))
      FTSWRZ = ATSWRZ / TTSWRZ
    
      WSOL = WSOL + WL(L)
      ATSWSL = ATSWSL + ATSW(L)
  Next L
 
'------------------------------- Water-stress-effect factors
  If FTSWRZ > WSSN Then WSFN = 1 Else WSFN = FTSWRZ / WSSN
  If FTSWRZ > WSSL Then WSFL = 1 Else WSFL = FTSWRZ / WSSL
  If FTSWRZ > WSSG Then WSFG = 1 Else WSFG = FTSWRZ / WSSG
  WSFD = (1 - WSFG) * WSSD + 1
  
  If WRZ > (0.95 * WRZST) Then
     WSFN = 0:  WSFG = 0:   WSFL = 0:   'WSFD = 0:
  End If
Return


CropLAIN:
'------------------------------- LAI initials and pars
  If iniLAI = 0 Then
     PHYL = Sheet5.[b18]
     PLACON = Sheet5.[b19]
     PLAPOW = Sheet5.[b20]
     SLA = Sheet5.[b21]:

     MSNN = 1:     PLA2 = 0:    PLA1 = 0:    LAI = 0:
     MXLAI = 0:    WSFL = 1:    SLNG = 2:    iniLAI = 1
  End If
  
'------------------------------- Yesterday LAI to intercept PAR today
  If GLAI > (INLF / SLNG) Then GLAI = (INLF / SLNG)
  LAI = LAI + GLAI - DLAI
  If LAI < 0 Then LAI = 0
  If LAI > MXLAI Then MXLAI = LAI   'Saving maximum LAI
    
'------------------------------- Daily increase and decrease in LAI today
  If CTU <= tuEMR Then
     GLAI = 0:
  ElseIf CTU > tuEMR And CTU <= tuTLM Then
     INODE = DTU / PHYL
     MSNN = MSNN + INODE
     PLA2 = PLACON * MSNN ^ PLAPOW
     GLAI = ((PLA2 - PLA1) * PDEN / 10000) * WSFL
     PLA1 = PLA2
  ElseIf CTU > tuTLM And CTU <= tuBSG Then
     GLAI = GLF * SLA
     BSGLAI = LAI             'Saving LAI at BSG
  ElseIf CTU > tuBSG Then
     GLAI = 0
  End If
  DLAI = XNLF / (SLNG - SLNS)
Return


NonLegumPlantN:
  If iniPNB = 0 Then
     SLNG = Sheet5.[B45]
     SLNS = Sheet5.[B46]
     SNCG = Sheet5.[B47]
     SNCS = Sheet5.[B48]
     GNC = Sheet5.[B49]
     MXNUP = Sheet5.[B50]
     
     NST = WST * SNCG:     NLF = LAI * SLNG:
     CNUP = NST + NLF:     NGRN = 0:             iniPNB = 1:
  End If
  
  If CTU <= tuEMR Or CTU > tuTSG Then
       NUP = 0:    XNLF = 0:   XNST = 0:  INLF = 0:   INST = 0:   INGRN = 0:
  ElseIf CTU > tuEMR And CTU < tuBSG Then
       NSTDF = (WST * SNCG) - NST
       If NSTDF < 0 Then NSTDF = 0
       NUP = (GST * SNCG) + (GLAI * SLNG)   '+ NSTDF    '<----- Inactive!
       If NUP > MXNUP Then NUP = MXNUP
       If NUP < 0 Then NUP = 0
       If FTSWRZ > 1 Then NUP = 0
       If DDMP = 0 Then NUP = 0
       If NUP > SNAVL Then NUP = SNAVL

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

'      TRLN = LAI * (SLNG - SLNS) + (NST + INST - WST * SNCS)
'      FXLF = LAI * (SLNG - SLNS) / (TRLN + 0.000000001)

  ElseIf CTU >= tuBSG And CTU <= tuTSG Then
       INGRN = SGR * GNC
       NUP = INGRN
       If FTSWRZ > 1 Then NUP = 0
       If DDMP < (SGR / GCC) Then NUP = 0
       If DDMP = 0 Then NUP = 0
       If NUP > SNAVL Then NUP = SNAVL
       
       If NUP > (SGR * GNC) Then
           'N is excess of seed needs
            INLF = 0
            INST = NUP - SGR * GNC
            XNLF = 0
            XNST = 0
'           TRLN = LAI * (SLNG - SLNS) + (NST + INST - WST * SNCS)
'           FXLF = LAI * (SLNG - SLNS) / (TRLN + 0.0000000001)
       ElseIf NUP <= (SGR * GNC) Then
           'Need to transfer N from vegetative tissue
            INLF = 0
            INST = 0
            XNLF = (SGR * GNC - NUP) * FXLF
            XNST = (SGR * GNC - NUP) * (1 - FXLF)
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


LegumPlantN:
  If iniPNB = 0 Then
     SLNG = Sheet5.[B45]
     SLNS = Sheet5.[B46]
     SNCG = Sheet5.[B47]
     SNCS = Sheet5.[B48]
     GNC = Sheet5.[B49]
     MXNUP = Sheet5.[B50]
     tuBNF = Sheet5.[B51]
     WSSN = Sheet5.[B52]
     INSOL = Sheet5.[B53]

     
     NST = WST * SNCG:     NLF = LAI * SLNG:   WSFN = 1:
     CNUP = NST + NLF:     NGRN = 0:           iniPNB = 1:
  End If
  
  If CTU <= tuEMR Or CTU > tuTSG Then
       NUP = 0:    XNLF = 0:   XNST = 0:  INLF = 0:   INST = 0:    INGRN = 0:
  ElseIf CTU > tuEMR And CTU < tuBSG Then
       INGRN = 0
       NSTDF = (WST * SNCG) - NST
       If NSTDF < 0 Then NSTDF = 0
       NUP = (GST * SNCG) + (GLAI * SLNG)   '+ NSTDF    '<----- Inactive!
       If CTU < tuBNF And CNUP > INSOL Then NUP = 0
       If NUP > MXNUP Then NUP = MXNUP
       NFC = NFC * 3 / 4 + NUP / WVEG * (1 / 4)  'from Sinclair et al. 2003
       NUP = NUP * WSFN
       If NUP < 0 Then NUP = 0
       If FTSWRZ > 1 Then NUP = 0
       If DDMP = 0 Then NUP = 0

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

'      TRLN = LAI * (SLNG - SLNS) + (NST + INST - WST * SNCS)
'      FXLF = LAI * (SLNG - SLNS) / (TRLN + 0.0000000001)

  ElseIf CTU >= tuBSG And CTU <= tuTSG Then
       INGRN = SGR * GNC
       NUP = INGRN
       PDNF = NFC * WVEG
       If PDNF > NUP Then PDNF = NUP
       DNF = PDNF * WSFN
       If FTSWRZ > 1 Then DNF = 0
       If DNF < 0 Then DNF = 0
       If DDMP <= (SGR / GCC) Then DNF = 0
       If DDMP = 0 Then DNF = 0
       NUP = DNF
             
       If NUP > (SGR * GNC) Then
           'N is excess of seed needs
            INLF = 0
            INST = NUP - SGR * GNC
            XNLF = 0
            XNST = 0
'           TRLN = LAI * (SLNG - SLNS) + (NST + INST - WST * SNCS)
'           FXLF = LAI * (SLNG - SLNS) / (TRLN + 0.0000000001)
       ElseIf NUP <= (SGR * GNC) Then
           'Need to transfer N from vegetative tissue
            INLF = 0
            INST = 0
            XNLF = (SGR * GNC - NUP) * FXLF
            XNST = (SGR * GNC - NUP) * (1 - FXLF)
       End If
  End If
  
  NST = NST + INST - XNST
  NLF = NLF + INLF - XNLF
  NVEG = NLF + NST
  NGRN = NGRN + SGR * GNC
  CNUP = CNUP + NUP

  TRLN = LAI * (SLNG - SLNS) + (NST - WST * SNCS)
  FXLF = LAI * (SLNG - SLNS) / (TRLN + 0.000000000001)
  If FXLF > 1 Then FXLF = 1
  If FXLF < 0 Then FXLF = 0
Return


SoilN:
'------------------------------- Parameters and initials
   If iniSNB = 0 Then
      CNSOL = 0
      For L = 1 To NLYER
          FG = Sheet7.Range("H" & L + 10)              'Fraction soil >2mm
          BDL = Sheet7.Range("I" & L + 10)             'Soil bulk density (g.cm-3)
          NORGP = Sheet7.Range("J" & L + 10)           'Organic N (%)
          FMIN = Sheet7.Range("K" & L + 10)            'Fraction Org N avail. for mineralization
          NO3L = Sheet7.Range("L" & L + 10)            'ppm = mg.kg-1
          NH4L = Sheet7.Range("M" & L + 10)            'ppm = mg.kg-1
          
          SOILML = DLYER(L) * BDL * (1 - FG) * 1000    'g.m-2
          NORG = NORGP * 0.01 * SOILML                 'g.m-2
          MNORG(L) = NORG * FMIN                       'gN.m-2 org. N avail. for miner.
          
          NO3L = NO3L * (14 / 62) * 0.000001 * SOILML  'from ppm to gN.m-2
          NH4L = NH4L * (14 / 18) * 0.000001 * SOILML  'from ppm to gn.m-2
          
          NSOL(L) = (NO3L + NH4L)                      'gN.m-2
          NCON(L) = NSOL(L) / (WL(L) * 1000)           'gN.g-1 H2O
          CNSOL = CNSOL + NSOL(L)
          
'   Sheet7.Cells(35 + L, 5) = SOILML         '<------------------------------------<<<<<<<<
'   Sheet7.Cells(35 + L, 6) = NORGP
'   Sheet7.Cells(35 + L, 7) = TOTNL
'   Sheet7.Cells(35 + L, 8) = NORG(L)
          
      Next L

      INSOL = CNSOL:  CNFERT = 0:   CNVOL = 0:
      CNLEACH = 0:    CNMIN = 0:    CNDNIT = 0:   iniSNB = 1
   End If

'------------------------------- N net mineralization
   TMPS = TMP
   If TMPS > 35 Then TMPS = 35
   SNMIN = 0
   For L = 1 To NLYER
       KN = 24 * Exp(17.753 - 6350.5 / (TMPS + 273)) / 168
       If FTSW(L) < 0.9 Then RN = 1.111 * FTSW(L)
       If FTSW(L) >= 0.9 Then RN = 10 - 10 * FTSW(L)
       If RN < 0 Then RN = 0
       NMIN(L) = MNORG(L) * RN * (1 - Exp(-KN))
       NMIN(L) = NMIN(L) * (0.0002 - NCON(L)) / 0.0002     'threshold = 200 mgN.L-1
       If NMIN(L) < 0 Then NMIN(L) = 0
       MNORG(L) = MNORG(L) - NMIN(L)

       SNMIN = SNMIN + NMIN(L)
   Next L
   CNMIN = CNMIN + SNMIN

'------------------------------- N application & volatilization
   NFERT = 0:   NVOL = 0
   For N = 1 To FN
       If DAP = DAPNF(N) Then
          NFERT = NFERTI(N)             'gN.m-2
          VOLF = VOLFI(N) / 100
          NVOL = VOLF * NFERT           'gN.m-2
       End If
   Next N

   CNFERT = CNFERT + NFERT
   CNVOL = CNVOL + NVOL

'------------------------------- N downward movement
   For L = 1 To NLYER
       NOUT(L) = NSOL(L) * (FLOUT(L) / (WL(L) + FLOUT(L)))    'gN.m-2
       If NCON(L) <= 0.000001 Then NOUT(L) = 0                'threshold = 1 mgN.L-1
   Next L

   NLEACH = NOUT(NLYER)
   CNLEACH = CNLEACH + NLEACH

'------------------------------- N denitification
   SNDNIT = 0
   For L = 1 To NLYER
       If L = 1 Or L = 2 Then           'Dnit from layers 1 & 2
          If FTSW(L) > 1 Then
             XNCON = NCON(L)
             If XNCON > 0.0004 Then XNCON = 0.0004      'threshold = 400 mgN.L-1
             KDNIT = 6 * Exp(0.07735 * TMPS - 6.593)    'rate coef.
             NDNIT(L) = XNCON * (1 - Exp(-KDNIT))       'gN.g-1 H2O
             NDNIT(L) = NDNIT(L) * WL(L) * 1000         'gN.m-2
          Else
             NDNIT(L) = 0
          End If
       Else
          NDNIT(L) = 0
       End If
       SNDNIT = SNDNIT + NDNIT(L)
   Next L
   CNDNIT = CNDNIT + SNDNIT

'------------------------------ N removal by plant uptake
   For L = 1 To NLYER
       NU(L) = (NAVL(L) / (SNAVL + 0.000001)) * NUP  '<---------
   Next L
   
'------------------------------ Updating
   SNAVL = 0:    CNSOL = 0:
   For L = 1 To NLYER
       If L = 1 Then
          NSOL(L) = NSOL(L) + NMIN(L) + NFERT - NVOL - NOUT(L) - NDNIT(L) - NU(L)
       Else
          NSOL(L) = NSOL(L) + NOUT(L - 1) + NMIN(L) - NOUT(L) - NDNIT(L) - NU(L)
       End If
       NCON(L) = NSOL(L) / (WL(L) * 1000)

       NAVL(L) = (NCON(L) - 0.000001) * ATSW(L) * 1000 * (RLYER(L) / DLYER(L))   'threshold = 1 mgN.L-1
       If NAVL(L) < 0 Then NAVL(L) = 0

       SNAVL = SNAVL + NAVL(L)
       CNSOL = CNSOL + NSOL(L)
   Next L
Return


FindSowingDate:
  Row = 11
  Do
     Yr = Sheet2.Range("A" & Row)
     DOY = Sheet2.Range("B" & Row)
     SRAD = Sheet2.Range("C" & Row)
     TMAX = Sheet2.Range("D" & Row)
     TMIN = Sheet2.Range("E" & Row)
     RAIN = Sheet2.Range("F" & Row)
     Row = Row + 1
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
   Sheet4.Cells(2, 1) = "Yr"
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
   Sheet4.Cells(2, 29) = "DRAIN"
   Sheet4.Cells(2, 30) = "ATSWRZ"
   Sheet4.Cells(2, 31) = "FTSWRZ"
   Sheet4.Cells(2, 32) = "CRAIN"
   Sheet4.Cells(2, 33) = "CIRGW"
   Sheet4.Cells(2, 34) = "IRGNO"
   Sheet4.Cells(2, 35) = "CRUNOF"
   Sheet4.Cells(2, 36) = "CE"
   Sheet4.Cells(2, 37) = "CTR"
   Sheet4.Cells(2, 38) = "CDRAIN"
   End If
   If nitrogen = 2 Then
   Sheet4.Cells(2, 39) = "NFERT"
   Sheet4.Cells(2, 40) = "CNFERT"
   Sheet4.Cells(2, 41) = "NVOL"
   Sheet4.Cells(2, 42) = "CNVOL"
   Sheet4.Cells(2, 43) = "NLEACH"
   Sheet4.Cells(2, 44) = "CNLEACH"
   Sheet4.Cells(2, 45) = "NMIN"
   Sheet4.Cells(2, 46) = "CNMIN"
   Sheet4.Cells(2, 47) = "NDNIT"
   Sheet4.Cells(2, 48) = "CNDNIT"
   Sheet4.Cells(2, 49) = "SNAVL"
   Sheet4.Cells(2, 50) = "NSOL"
   End If
   If nitrogen = 1 Or nitrogen = 2 Then
   Sheet4.Cells(2, 51) = "NUP"
   Sheet4.Cells(2, 52) = "NLF"
   Sheet4.Cells(2, 53) = "NST"
   Sheet4.Cells(2, 54) = "NVEG"
   Sheet4.Cells(2, 55) = "NGRN"
   Sheet4.Cells(2, 56) = "CNUP"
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
   
   Sheet1.[G25] = ISOLWAT
   Sheet1.[G26] = CRAIN
   Sheet1.[G27] = CIRGW
   Sheet1.[G28] = IRGNO
   
   Sheet1.[G30] = ATSWSL
   Sheet1.[G31] = CRUNOF
   Sheet1.[G32] = CE
   Sheet1.[G33] = CTR
   Sheet1.[G34] = CDRAIN
   
   Sheet1.[G36] = CE + CTR
   Sheet1.[G37] = CE / (CE + CTR + 0.000001)
   
   Sheet1.[I8] = NLF
   Sheet1.[I9] = NST
   Sheet1.[I10] = (NLF + NST)
   Sheet1.[I11] = NGRN
   Sheet1.[I12] = CNUP
   
   Sheet1.[I15] = INSOL
   Sheet1.[I16] = CNFERT
   Sheet1.[I17] = CNMIN
   
   Sheet1.[I19] = CNSOL
   Sheet1.[I20] = CNUP
   Sheet1.[I21] = CNVOL
   Sheet1.[I22] = CNLEACH
   Sheet1.[I23] = CNDNIT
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
   Sheet4.Cells(DAP + 2, 29) = DRAIN
   Sheet4.Cells(DAP + 2, 30) = ATSWRZ
   Sheet4.Cells(DAP + 2, 31) = FTSWRZ
   Sheet4.Cells(DAP + 2, 32) = CRAIN
   Sheet4.Cells(DAP + 2, 33) = CIRGW
   Sheet4.Cells(DAP + 2, 34) = IRGNO
   Sheet4.Cells(DAP + 2, 35) = CRUNOF
   Sheet4.Cells(DAP + 2, 36) = CE
   Sheet4.Cells(DAP + 2, 37) = CTR
   Sheet4.Cells(DAP + 2, 38) = CDRAIN
   End If
   If nitrogen = 2 Then
   Sheet4.Cells(DAP + 2, 39) = NFERT
   Sheet4.Cells(DAP + 2, 40) = CNFERT
   Sheet4.Cells(DAP + 2, 41) = NVOL
   Sheet4.Cells(DAP + 2, 42) = CNVOL
   Sheet4.Cells(DAP + 2, 43) = NLEACH
   Sheet4.Cells(DAP + 2, 44) = CNLEACH
   Sheet4.Cells(DAP + 2, 45) = SNMIN
   Sheet4.Cells(DAP + 2, 46) = CNMIN
   Sheet4.Cells(DAP + 2, 47) = SNDNIT
   Sheet4.Cells(DAP + 2, 48) = CNDNIT
   Sheet4.Cells(DAP + 2, 49) = SNAVL
   Sheet4.Cells(DAP + 2, 50) = CNSOL
   End If
   If nitrogen = 1 Or nitrogen = 2 Then
   Sheet4.Cells(DAP + 2, 51) = NUP
   Sheet4.Cells(DAP + 2, 52) = NLF
   Sheet4.Cells(DAP + 2, 53) = NST
   Sheet4.Cells(DAP + 2, 54) = NVEG
   Sheet4.Cells(DAP + 2, 55) = NGRN
   Sheet4.Cells(DAP + 2, 56) = CNUP
   End If
Return

End Sub '-------------------------------------------

