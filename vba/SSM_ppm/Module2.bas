Attribute VB_Name = "Module2"
Sub ppm()
'----------------- A simple crop model for potential production conditions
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
     GoSub DailyPrintOut
  Loop
  GoSub SummaryPrintOut
  Exit Sub
'----------------- End of main progam


ManagInputs:
  pyear = Sheet1.[b7]
  pdoy = Sheet1.[b8]
  PDEN = Sheet1.[b9]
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
         
    DAP = 0:     CTU = 0:    iniPheno = 1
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
     MXLAI = 0:    iniLAI = 1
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
     GLAI = ((PLA2 - PLA1) * PDEN / 10000)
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
     
     iniDMP = 1:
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
Return

End Sub '-------------------------------------------


