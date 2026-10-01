Attribute VB_Name = "Module2"
Sub tt_calc()
'AS at NCSU, June 2011

   SYR = Sheet1.[a5]
   SDOY = Sheet1.[a6]
      
   xdur = Sheet1.[a8]
   
   TBD = Sheet1.[F5]
   TP1D = Sheet1.[F6]
   TP2D = Sheet1.[F7]
   TCD = Sheet1.[F8]
   
For I = 1 To 4000
   Row = I + 16
   YearM = Sheet1.Range("A" & Row)
   DOY = Sheet1.Range("B" & Row)
   TMAX = Sheet1.Range("C" & Row)
   TMIN = Sheet1.Range("D" & Row)

   If YearM = SYR And DOY = SDOY Then Exit For
Next I

  Sheet2.Cells(1, 1) = "Year"
  Sheet2.Cells(1, 2) = "DOY"
  Sheet2.Cells(1, 3) = "DAP"
  Sheet2.Cells(1, 4) = "TMAX"
  Sheet2.Cells(1, 5) = "TMIN"
  Sheet2.Cells(1, 6) = "TMP"
  Sheet2.Cells(1, 7) = "DTT24"
  Sheet2.Cells(1, 8) = "DTT3"
  Sheet2.Cells(1, 9) = "DTT1"
  Sheet2.Cells(1, 10) = "CTT24"
  Sheet2.Cells(1, 11) = "CTT3"
  Sheet2.Cells(1, 12) = "CTT1"

DAP = 0:  TT24 = 0: TT3 = 0: TT1 = 0

For I = 1 To 4000
   Row2 = Row + I
   YearM = Sheet1.Range("A" & Row2)
   DOY = Sheet1.Range("B" & Row2)
   TMAX = Sheet1.Range("C" & Row2)
   TMIN = Sheet1.Range("D" & Row2)

   DAP = DAP + 1
'_______________________________ 24 h time step

   TMP = (TMAX + TMIN) / 2
   If TMP <= TBD Or TMP >= TCD Then
      tempfun = 0
   ElseIf TMP > TBD And TMP < TP1D Then
      tempfun = (TMP - TBD) / (TP1D - TBD)
   ElseIf TMP > TP2D And TMP < TCD Then
      tempfun = (TCD - TMP) / (TCD - TP2D)
   ElseIf TMP >= TP1D And TMP <= TP2D Then
      tempfun = 1
   End If
   DTT24 = (TP1D - TBD) * tempfun
   TT24 = TT24 + DTT24
   
'______________________________ 3 h time step

   TF = 0
   For XI = 1 To 8
      TMFAC = 0.931 + 0.114 * XI - 0.0703 * XI ^ 2 + 0.0053 * XI ^ 3
      TTMP = TMIN + TMFAC * (TMAX - TMIN)
      If TTMP <= TBD Or TTMP >= TCD Then
        TFi = 0
      ElseIf TTMP > TBD And TTMP < TP1D Then
        TFi = (TTMP - TBD) / (TP1D - TBD)
      ElseIf TTMP > TP2D And TTMP < TCD Then
        TFi = ((TCD - TTMP) / (TCD - TP2D))
      ElseIf TTMP >= TP1D And TTMP <= TP2D Then
        TFi = 1
      End If
      TF = TF + TFi / 8
   Next XI
   tempfun = TF
   DTT3 = (TP1D - TBD) * tempfun
   TT3 = TT3 + DTT3

'______________________________ 1 h time step

   TF = 0
   For XI = 1 To 24
       Pi = 3.14
       Th = ((TMAX + TMIN) / 2) + ((TMAX - TMIN) / 2) * Cos(Pi / 12 * (XI - 8))
       If Th <= TBD Or Th >= TCD Then
         TFi = 0
       ElseIf Th > TBD And Th < TP1D Then
         TFi = (Th - TBD) / (TP1D - TBD)
       ElseIf Th > TP2D And Th < TCD Then
         TFi = ((TCD - Th) / (TCD - TP2D))
       ElseIf Th >= TP1D And Th <= TP2D Then
         TFi = 1
       End If
       TF = TF + TFi / 24
   Next XI
   tempfun = TF
   DTT1 = (TP1D - TBD) * tempfun
   TT1 = TT1 + DTT1
'_________________________________________


   Sheet2.Cells(DAP + 1, 1) = YearM
   Sheet2.Cells(DAP + 1, 2) = DOY
   Sheet2.Cells(DAP + 1, 3) = DAP
   Sheet2.Cells(DAP + 1, 4) = TMAX
   Sheet2.Cells(DAP + 1, 5) = TMIN
   Sheet2.Cells(DAP + 1, 6) = TMP
   Sheet2.Cells(DAP + 1, 7) = DTT24
   Sheet2.Cells(DAP + 1, 8) = DTT3
   Sheet2.Cells(DAP + 1, 9) = DTT1
   Sheet2.Cells(DAP + 1, 10) = TT24
   Sheet2.Cells(DAP + 1, 11) = TT3
   Sheet2.Cells(DAP + 1, 12) = TT1

   If DAP = xdur Then Exit For
Next I
Sheet1.[a12] = TT24
Sheet1.[a13] = TT3
Sheet1.[a14] = TT1

End Sub
