Attribute VB_Name = "Module2"
Sub Pheno_bd()
'AS at NCSU, June 2011

  GoSub ManagInputs
  GoSub InitialsHeaders
  GoSub FindSowingDate
  Do Until MAT = 1
     GoSub Weather
     GoSub PhenologyBD
     GoSub DailyPrintOut
  Loop
  GoSub SummaryPrintOut
  Exit Sub


ManagInputs:
  lat = Sheet1.[b7]
  pyear = Sheet1.[b8]
  pdoy = Sheet1.[b9]
Return


InitialsHeaders:
  MAT = 0
  iniPheno = 0
  Sheet4.Cells(2, 1) = "Year"
  Sheet4.Cells(2, 2) = "DOY"
  Sheet4.Cells(2, 3) = "DAP"
  Sheet4.Cells(2, 4) = "TMP"
  Sheet4.Cells(2, 5) = "tempfun"
  Sheet4.Cells(2, 6) = "pp"
  Sheet4.Cells(2, 7) = "ppfun"
  Sheet4.Cells(2, 8) = "bd"
  Sheet4.Cells(2, 9) = "CBD"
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


PhenologyBD:
  If iniPheno = 0 Then
     TBD = Sheet5.[b12]
     TP1D = Sheet5.[b13]
     TP2D = Sheet5.[b14]
     TCD = Sheet5.[b15]

     ppres = Sheet5.[b17]
     bdBRP = Sheet5.[b18]
     bdTRP = Sheet5.[b19]
     SABH = Sheet5.[b20]
     cpp = Sheet5.[b21]
     ppsen = Sheet5.[b22]

     bdSOWEMR = Sheet5.[b24]
     bdEMRTLM = Sheet5.[b25]
     bdTLMBSG = Sheet5.[b26]
     bdBSGTSG = Sheet5.[b27]
     bdTSGMAT = Sheet5.[b28]
     
     bdEMR = bdSOWEMR
     bdTLM = bdEMR + bdEMRTLM
     bdBSG = bdTLM + bdTLMBSG
     bdTSG = bdBSG + bdBSGTSG
     bdMAT = bdTSG + bdTSGMAT
     
     CBD = 0:     DAP = 0:
     iniPheno = 1
  End If
  
'---------------------------- Temperature function
  If TMP <= TBD Or TMP >= TCD Then
     tempfun = 0
  ElseIf TMP > TBD And TMP < TP1D Then
     tempfun = (TMP - TBD) / (TP1D - TBD)
  ElseIf TMP > TP2D And TMP < TCD Then
     tempfun = ((TCD - TMP) / (TCD - TP2))
  ElseIf TMP >= TP1D And TMP <= TP2D Then
     tempfun = 1
  End If

'---------------------------- Photoperiod function
   Pi = 3.141592654:        RDN = Pi / 180
   ALPHA = 90 + SABH
   SMA3 = 0.9856 * DOY - 3.251
   LANDA = SMA3 + 1.916 * Sin(SMA3 * RDN) + 0.02 * Sin(2 * SMA3 * RDN) + 282.565
   DEC = 0.39779 * Sin(LANDA * RDN)
   DEC = Atn(DEC / Sqr(1 - DEC ^ 2))
   DEC = DEC / RDN
   TALSOC = 1 / Cos(lat * RDN)
   CEDSOC = 1 / Cos(DEC * RDN)
   SOCRA = (Cos(ALPHA * RDN) * TALSOC * CEDSOC) - (Tan(lat * RDN) * Tan(DEC * RDN))
   pp = Pi / 2 - (Atn(SOCRA / Sqr(1 - SOCRA ^ 2)))
   pp = pp / RDN
   pp = 2 / 15 * pp
   
   If CBD >= bdBRP And CBD <= bdTRP Then
      If ppres = 1 Then  '<--- Long-day plant
         If pp < cpp Then
            ppfun = 1 - ppsen * (cpp - pp)
         Else
            ppfun = 1
         End If
      ElseIf ppres = 2 Then  '<--- Short-day plant
         If pp > cpp Then
            ppfun = 1 - ppsen * (pp - cpp)
         Else
            ppfun = 1
         End If
      End If
      If ppfun < 0 Then ppfun = 0
   Else
      ppfun = 1
   End If

'---------------------------- Biological day
  DTU = (TP1D - TBD) * tempfun  'daily thermal time
  bd = tempfun * ppfun
  CBD = CBD + bd
  DAP = DAP + 1
  
'---------------------------- Days to stages
  If CBD < bdEMR Then dtEMR = DAP + 1
  If CBD < bdBRP Then dtBRP = DAP + 1
  If CBD < bdTRP Then dtTRP = DAP + 1
  If CBD < bdTLM Then dtTLM = DAP + 1
  If CBD < bdBSG Then dtBSG = DAP + 1
  If CBD < bdTSG Then dtTSG = DAP + 1
  If CBD < bdMAT Then dtMAT = DAP + 1
  
  If CBD > bdMAT Then MAT = 1
Return


DailyPrintOut:
  Sheet4.Cells(DAP + 2, 1) = Yr
  Sheet4.Cells(DAP + 2, 2) = DOY
  Sheet4.Cells(DAP + 2, 3) = DAP
  Sheet4.Cells(DAP + 2, 4) = TMP
  Sheet4.Cells(DAP + 2, 5) = tempfun
  Sheet4.Cells(DAP + 2, 6) = pp
  Sheet4.Cells(DAP + 2, 7) = ppfun
  Sheet4.Cells(DAP + 2, 8) = bd
  Sheet4.Cells(DAP + 2, 9) = CBD
Return

  
SummaryPrintOut:
  Sheet1.[g7] = dtEMR
  Sheet1.[g8] = dtBRP
  Sheet1.[g9] = dtTRP
  Sheet1.[g10] = dtTLM
  Sheet1.[g11] = dtBSG
  Sheet1.[g12] = dtTSG
  Sheet1.[g13] = dtMAT
Return

End Sub
