Attribute VB_Name = "Module2"
Sub iLegume()
'----------------- iLegume: A simple, mechanistic model for Legumes
'AS at NCSU, May 2011
'SGR was corrected and response to VPD was included, August 2011
'changed to work with external weather file and multiple location/scenario, December 2011
'A sowing date finder included based on ATSW in top layer, December 2011
'Lethal FTSW included: crop termination by very low FTSW over few days, December 2011
'VPD response parameters are read from "Crops" sheet, 30 December 2011
'Flooding effect on N fixation changed. It is now tolerant to FTSW>1 until 0.95 of saturation, 2 February 2012
'Soil evaporation goes Stage II if ATSW1 <= 2mm, 2 February 2012
'Error in drought kill corrected (Zanjan problem), 26 February 2012
'Sowing date finder includes ATSW in top layer + WSTORG now, 7 July 2012
'Zero output if the crop cannot be sown and sowing window is closed, 11 July 2012
'(dtE=2) problem fixed, 5 October 2012
'(soybean long growing season) problem fixed, 7 December 2012
'SGR=0 if there is no N for seed growth (LAI=0 and NST=0), 25 March 2013
'Error in research of sowing date when very long cycle: model will step back at the beginning of simulation year n if simulation of year N-1 exceeded 1 year in length, July 2013 H.Marrou
'Research in sowing date re-corrected March 2014
'Error in TSG disply: when SGR=0 early due to {LAI = 0 And NST <= (WST * SNCS)} or {DDMP=0 and TRANSL=0), model jump to maturity and update CBD to DBTSG, July 2013, H. Marrou
'Update to differentiate beginning of simulation and sowing date. bioth macro and run Sheet have been modified,
'to track change on beginning of simulation update,look up for '*** in the code, March 24th 2014, H. Marrou
'Correction to avoid model to crash when run for one year, one site with the option Fixfind=2 and propoer sowing date could not be found, march 2014, H. Marrou
'Survival calcs included, 4-April-2014 , corrected by H. M. on August 8th
'Frost damage included, 4-April-2014
'ttKill removed, H.M., August 7th
'condition on germination aded, HM, August 7th
'survival submodel modified (equation for LAI decreased in response to plant dehydration changed), HM, August 14th
'Low temperature stress, MEG implemented by HM, august 25th 2014
'New correction for long cycles5FindSowingDate module to avoid the model to crash when: successive cycles at the same site overlap and
'   (improved from march 2014) the climate file starts afterjanuary1st of the first year, HM April 2015

'*---------------------------------- Below changes for non-Africa version
    'Set wb = Workbooks.Open(ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 1).Formula, True, True)
    'Replace "Data" with "Sheet1" for non-Africa weather files
    'Change 'GRTD = GRTDP' to 'GRTD=GRTDP*bd' for root growth unit from (mm per d) to (mm per bd)
    
    'Set SEMTHOD=2 for soil evaporation to Ritchie 2-Stage if required
   semethod = 1
'*---------------------------------------------------------------------------------------------------

'---------------------------------- Main progam
 Application.ScreenUpdating = False
 Dim trtName As String
 locno = Sheet1.[b44]
 sCntr = 1
 dayCntr = 0  'H.M. 17-03-2015

 For xCntr = 1 To locno
     Set wb = Workbooks.Open(ActiveWorkbook.Path + "\Weather\" + ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 1).Formula, True, True)

     yno = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 5)
     Pyear = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 6)
     trtName = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 2).Formula
     Row = ThisWorkbook.Worksheets(1).Cells(43, 2) - 1
  
     GoSub Headers
     For yCntr = 1 To yno
         GoSub ManagInputs
         GoSub FindSowingDate
         GoSub FindGermiDate '@@@
         Do Until MAT = 1
            GoSub Weather
            GoSub Phenology
            GoSub CropLAIN
            GoSub DMProduction
            GoSub DMDistribution
            GoSub LegumPlantN
            GoSub SoilWater
            GoSub DailyPrintOut
         Loop
         GoSub SummaryPrintOut
         Pyear = Pyear + 1
         sCntr = sCntr + 1
     Next yCntr
     wb.Close False
     Set wb = Nothing
 Next xCntr
    
 Application.ScreenUpdating = True
 Exit Sub
'--------------------------------- End of main progam


ManagInputs:
  LATX = wb.Worksheets("Data").Cells(2, 2)   '.Formula
  LONGX = wb.Worksheets("Data").Cells(2, 3)  '.Formula

  LAT = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 3)   'Sheet1.[c46]
  VPDF = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 4)   'Sheet1.[d46]
  FixFind = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 8)  'Sheet1.[h46]
  Sdoy = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 7)  '****Sheet1.[h46]
  PDOY = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 9)  '****
  PDEN = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 13)  '****Sheet1.[i46]@@@
  water = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 14)  '****Sheet1.[j46]@@@
  IRGLVL = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 15)   '****Sheet1.[k46]@@@
  FTSWlim = WorksheetFunction.Max(Sheet5.[b37], Sheet5.[b38], Sheet5.[b39]) '!!!! Threshold of FTSW considered as stressing
  
  
'  If LAT > LATX Or LAT < LATX Then Message.box ("Lat"): Exit Sub
  
  '------------------------------- Initials
   MAT = 0!
   iniPheno = 0!
   iniLAI = 0!
   iniDMP = 0!
   iniDMD = 0!
   iniSW = 0!
   iniPNB = 0!
   count1 = 0 '!!!! counting days of stress before BSG
   count2 = 0 '!!!! counting days of stress after BSG
Return


Weather:
  
   Row = Row + 1
   Yr = wb.Worksheets("Data").Cells(Row, 1)   '.Formula
   DOY = wb.Worksheets("Data").Cells(Row, 2)  '.Formula
   SRAD = wb.Worksheets("Data").Cells(Row, 3) '.Formula
   TMAX = wb.Worksheets("Data").Cells(Row, 4) '.Formula
   TMIN = wb.Worksheets("Data").Cells(Row, 5) '.Formula
   RAIN = wb.Worksheets("Data").Cells(Row, 6) '.Formula
   
   TMP = (TMAX + TMIN) / 2
   
Return


Phenology:
'------------------------------- Parameters and Initials
 If iniPheno = 0 Then
    TBD = Sheet5.[b49]
    TP1D = Sheet5.[b50]
    TP2D = Sheet5.[b51]
    TCD = Sheet5.[b52]
    
    cpp = Sheet5.[b54]
    ppsen = Sheet5.[b55]
    
    bdSWEM = Sheet5.[b57]
    bdEMR1 = Sheet5.[b58]
    bdR1R3 = Sheet5.[b59]
    bdR3R5 = Sheet5.[b60]
    bdR5R7 = Sheet5.[b61]
    bdR7R8 = Sheet5.[b62]
    
    bdEM = bdSWEM
    bdR1 = bdEM + bdEMR1
    bdR3 = bdR1 + bdR1R3
    bdR5 = bdR3 + bdR3R5
    bdR7 = bdR5 + bdR5R7
    bdR8 = bdR7 + bdR7R8
    
    bdBRP = Sheet5.[b64]
    bdTRP = Sheet5.[b65]
    
    bdWSD = Sheet5.[b67]
    
    bdBLG = bdEM
    bdR1TLM = Sheet5.[b69]
    bdR1TLP = Sheet5.[B70]

    bdTLM = bdR1 + bdR1TLM
    bdTLP = bdR1 + bdR1TLP
    
    bdRUE = Sheet5.[b72]
     
    bdBSG = Sheet5.[B74]
    bdTSG = Sheet5.[b75]
    
    bdBRG = Sheet5.[b77]
    bdTRG = Sheet5.[b78]

    bdBNF = Sheet5.[b80]
    
    CBD = 0!:      WSFD = 1!:
    If GErwat = 0 Then DAP = 0!: '  <------- HM April 6th 2015
    iniPheno = 1
 End If
 
'------------------------------- Thermal time calculation
  If TMP <= TBD Or TMP >= TCD Or TMIN < 0 Then
     tempfun = 0
  ElseIf TMP > TBD And TMP < TP1D Then
     tempfun = (TMP - TBD) / (TP1D - TBD)
  ElseIf TMP > TP2D And TMP < TCD Then
     tempfun = (TCD - TMP) / (TCD - TP2D)
  ElseIf TMP >= TP1D And TMP <= TP2D Then
     tempfun = 1
  End If
  
  DTT = (TP1D - TBD) * tempfun
  If CBD > bdWSD Then tempfun = tempfun * WSFD
  If CBD > bdWSD Then DTT = DTT * WSFD

'--------------------------- Photoperiod function
   SABH = 6:   Pi = 3.141592654:    RDN = Pi / 180
   ALPHA = 90 + SABH
   SMA3 = 0.9856 * DOY - 3.251
   LANDA = SMA3 + 1.916 * Sin(SMA3 * RDN) + 0.02 * Sin(2 * SMA3 * RDN) + 282.565
   DEC = 0.39779 * Sin(LANDA * RDN)
   DEC = Atn(DEC / Sqr(1 - DEC ^ 2))
   DEC = DEC / RDN
   TALSOC = 1 / Cos(LAT * RDN)
   CEDSOC = 1 / Cos(DEC * RDN)
   SOCRA = (Cos(ALPHA * RDN) * TALSOC * CEDSOC) - (Tan(LAT * RDN) * Tan(DEC * RDN))
   DL = Pi / 2 - (Atn(SOCRA / Sqr(1 - SOCRA ^ 2)))
   DL = DL / RDN
   pp = 2 / 15 * DL

   If ppsen >= 0 Then
      ppfun = 1 - ppsen * (cpp - pp)
   ElseIf ppsen < 0 Then
      ppfun = 1 - (-ppsen) * (pp - cpp)
   End If
   If ppfun > 1 Then ppfun = 1
   If ppfun < 0 Then ppfun = 0
   
   If CBD < bdBRP Then ppfun = 1
   If CBD > bdTRP Then ppfun = 1

'--------------------------- Biological day
  bd = tempfun * ppfun
  CBD = CBD + bd
  DAP = DAP + 1
  
  If CBD < bdEM Then dtEM = DAP + 1   'Saving days to EMR
  If CBD < bdR1 Then dtr1 = DAP + 1   'Saving days to R1
  If CBD < bdR3 Then dtR3 = DAP + 1   'Saving days to R3
  If CBD < bdR5 Then dtR5 = DAP + 1   'Saving days to R5
  If CBD < bdR7 Then dtR7 = DAP + 1   'Saving days to R7
  If CBD < bdR8 Then dtR8 = DAP + 1   'Saving days to R8
  
'------------------------------- Maturity?
  If CBD > bdR8 Then MAT = 1
Return


CropLAIN:
'------------------------------- LAI initials and pars
  If iniLAI = 0 Then
     PHYL = Sheet5.[B7]
     PLACON = Sheet5.[B8]
     PLAPOW = Sheet5.[B9]
     SLA = Sheet5.[B10]
     TKILL = Sheet5.[B95]
     FRZLDR = Sheet5.[B96]
          
     MSNN = 1:     PLA2 = 0:    PLA1 = 0:    LAI = 0:
     MXLAI = 0:    WSFL = 1:    SLNG = 2:    iniLAI = 1:
  End If
  
'------------------------------- Yesterday LAI to intercept PAR today
  If GLAI > (INLF / SLNG) Then GLAI = (INLF / SLNG)
  LAI = LAI + GLAI - DLAI
  If LAI < 0 Then LAI = 0
  If LAI > MXLAI Then MXLAI = LAI   'Saving maximum LAI
    
'------------------------------- Daily increase and decrease in LAI
  If CBD <= bdBLG Then
     GLAI = 0:
  ElseIf CBD > bdBLG And CBD <= bdTLM Then
     INODE = DTT / PHYL
     MSNN = MSNN + INODE * WSFL
     PLA2 = PLACON * MSNN ^ PLAPOW
     GLAI = ((PLA2 - PLA1) * PDEN / 10000)
     PLA1 = PLA2
  ElseIf CBD > bdTLM And CBD <= bdTLP Then
     GLAI = GLF * SLA
     BSGLAI = LAI             'Saving LAI at BSG
  ElseIf CBD > bdTLP Then
     GLAI = 0
  End If
  DLAI = XNLF / (SLNG - SLNS)
  
'------------------------------- Frost
   DLAIF = 0
   If CBD > bdEM And TMIN < TKILL Then
      frstf = Abs(TMIN - TKILL) * FRZLDR
      If frstf < 0 Then frstf = 0
      If frstf > 1 Then frstf = 1
      DLAIF = LAI * frstf
   End If
   If DLAI < DLAIF Then DLAI = DLAIF
Return


DMProduction:
'------------------------------- Parameters and Initials
  If iniDMP = 0 Then
     TBRUE = Sheet5.[b12]
     TP1RUE = Sheet5.[b13]
     TP2RUE = Sheet5.[b14]
     TCRUE = Sheet5.[b15]
     KPAR = Sheet5.[b16]
     IRUE1 = Sheet5.[b17]
     IRUE2 = Sheet5.[b18]
     
     TEC = Sheet5.[b36]
     
     WSFG = 1:   iniDMP = 1:
  End If
  
'------------------------------- Adjustment of RUE
  If TMP <= TBRUE Or TMP >= TCRUE Or TMIN < 0 Then
     TCFRUE = 0
  ElseIf TMP > TBRUE And TMP < TP1RUE Then
     TCFRUE = (TMP - TBRUE) / (TP1RUE - TBRUE)
  ElseIf TMP > TP2RUE And TMP < TCRUE Then
     TCFRUE = (TCRUE - TMP) / (TCRUE - TP2RUE)
  ElseIf TMP >= TP1RUE And TMP <= TP2RUE Then
     TCFRUE = 1
  End If
  
  If CBD <= bdRUE Then
     RUE = IRUE1 * TCFRUE * WSFG
  ElseIf CBD > bdRUE Then
     RUE = IRUE2 * TCFRUE * WSFG
  End If

'------------------------------ CODES FOR RESPONSE TO VPD
vpdtp = Sheet5.[B89]
VPDcr = Sheet5.[B90]

If vpdtp = 2 Or vpdtp = 3 Then
'__________________________ Hourly calcs ___________________________
  Pi = 3.141592654:      RDN = Pi / 180
  DEC = Sin(23.45 * RDN) * Cos(2 * Pi * (DOY + 10) / 365)
  DEC = Atn(DEC / Sqr(1 - DEC ^ 2)) * -1
  DECL = DEC * 57.29578
  SINLD = Sin(RDN * LAT) * Sin(DEC)
  COSLD = Cos(RDN * LAT) * Cos(DEC)
  AOB = SINLD / COSLD
  AOB2 = Atn(AOB / Sqr(1 - AOB ^ 2))
  DAYL = 12 * (1 + 2 * AOB2 / Pi)
  DSINB = 3600 * (DAYL * SINLD + 24 * COSLD * Sqr(1 - AOB * AOB) / Pi)
  DSINBE = 3600 * (DAYL * (SINLD + 0.4 * (SINLD * SINLD + COSLD * COSLD * 0.5)) + 12 * COSLD * (2 + 3 * 0.4 * SINLD) * Sqr(1 - AOB * AOB) / Pi)
  SC = 1370 * (1 + 0.033 * Cos(2 * Pi * DOY / 365))
  DSO = SC * DSINB
  Bnoon = 90 - (LAT - DECL)
  DTR = SRAD * 1000000     'from MJ m-2 d-1 to J m-2 d-1
  TC = 4:                              P = 1.5
  SUNRIS = 12 - 0.5 * DAYL:            SUNSET = 12 + 0.5 * DAYL

  If vpdtp = 2 Then
    VPTMIN = 0.6108 * Exp(17.27 * TMIN / (237.3 + TMIN))
    TR = 0
  End If
  DDMP = 0:
  
  For H = 1 To 24
    If H > SUNRIS And H < SUNSET Then
       If H < SUNRIS Then
          TSUNST = TMIN + (TMAXB - TMIN) * Sin(Pi * (DAYL / (DAYL + 2 * P)))
          NIGHTL = 24 - DAYL
          TEMP1 = (TMIN - TSUNST * Exp(-NIGHTL / TC) + (TSUNST - TMIN) * Exp(-(H + 24 - SUNSET) / TC)) / (1 - Exp(-NIGHTL / TC))
       ElseIf H < 13.5 Then
          TEMP1 = TMIN + (TMAX - TMIN) * Sin(Pi * (H - SUNRIS) / (DAYL + 2 * P))
       ElseIf H < SUNSET Then
          TEMP1 = TMINA + (TMAX - TMINA) * Sin(Pi * (H - SUNRIS) / (DAYL + 2 * P))
       Else
          TSUNST = TMINA + (TMAX - TMINA) * Sin(Pi * (DAYL / (DAYL + 2 * P)))
          NIGHTL = 24 - DAYL
          TEMP1 = (TMINA - TSUNST * Exp(-NIGHTL / TC) + (TSUNST - TMINA) * Exp(-(H - SUNSET) / TC)) / (1 - Exp(-NIGHTL / TC))
       End If
 
       SINB = SINLD + COSLD * Cos(2 * Pi * (H + 12) / 24)
       If SINB < 0 Then SINB = 0
       BET = Atn(SINB / Sqr(1 - SINB ^ 2))             'BETA IN RADIAN
       BETA = BET * 57.29578                           'BETA IN DEGREE
       SRAD1 = DTR * SINB * (1 + 0.4 * SINB) / DSINBE  'J m-2 s-1
       SRAD1 = SRAD1 * 3600 / 1000000                  'to J m-2 h-1; then MJ m-2 h-1
       If SRAD1 < 0 Then SRAD1 = 0

       FINT = 1 - Exp(-KPAR * LAI)
       DDMP1 = SRAD1 * 0.48 * FINT * RUE

 If vpdtp = 2 Then
       VPTEMP1 = 0.6108 * Exp(17.27 * TEMP1 / (237.3 + TEMP1))
       VPD1 = (VPTEMP1 - VPTMIN) * (VPDF / 0.75)        '(VPDF/0.75) is a correction factor when VPDF is different from 0.75
       TR1 = DDMP1 * VPD1 / TEC   'VPD in kPa, TEC in Pa

       If VPD1 > VPDcr Then                            'correction of TR and DBP for VDP>VPDcr
          TR1 = DDMP1 * VPDcr / TEC
          DDMP1 = TR1 * TEC / VPDcr
          TR1 = DDMP1 * VPDcr / TEC
          DDMP1 = TR1 * TEC / VPDcr
       End If
       TR = TR + TR1
       
'       If DAP = 75 Then
'          Sheet8.Cells(H + 2, 1) = H
'          Sheet8.Cells(H + 2, 2) = TEMP1
'          Sheet8.Cells(H + 2, 3) = SRAD1
'          Sheet8.Cells(H + 2, 4) = VPD1
'          Sheet8.Cells(H + 2, 5) = DDMP1
'          Sheet8.Cells(H + 2, 6) = TR1
'          Sheet8.Cells(H + 2, 7) = TR
'       End If
  End If
       DDMP = DDMP + DDMP1
    End If
  Next H
ElseIf vpdtp = 1 Then
'_________________________daily______________
  FINT = 1 - Exp(-KPAR * LAI)
  DDMP = SRAD * 0.48 * FINT * RUE
End If
  
  If CBD < bdEM Or CBD > bdTSG Then DDMP = 0
Return


DMDistribution:
'------------------------------- Parameters and Initials
  If iniDMD = 0 Then
     FLF1A = Sheet5.[b20]
     FLF1B = Sheet5.[b21]
     WTOPL = Sheet5.[b22]
     FLF2 = Sheet5.[b23]
     
     FRTRL = Sheet5.[b25]
     GCF = Sheet5.[b26]
     PDHI = Sheet5.[b27]
     WDHI1 = Sheet5.[b28]
     WDHI2 = Sheet5.[b29]
     WDHI3 = Sheet5.[b30]
     WDHI4 = Sheet5.[B31]
     
     TRESH = Sheet5.[B83]

     WLF = 0.5:    WST = 0.5:     WVEG = WLF + WST:
     WGRN = 0:     iniDMD = 1:
  End If

'------------------------------- Seed dry matter growth
  If CBD <= bdBSG Then
     TRANSL = 0:  SGR = 0:
     BSGDM = WTOP                'Saving WTOP at BSG
     If BSGDM <= WDHI1 Or BSGDM >= WDHI4 Then
        DHIF = 0
     ElseIf BSGDM > WDHI1 And BSGDM < WDHI2 Then
        DHIF = (BSGDM - WDHI1) / (WDHI2 - WDHI1)
     ElseIf BSGDM > WDHI3 And BSGDM < WDHI4 Then
        DHIF = (WDHI4 - BSGDM) / (WDHI4 - WDHI3)
     ElseIf BSGDM >= WDHI2 And BSGDM <= WDHI3 Then
        DHIF = 1
     End If
     DHI = PDHI * DHIF
     TRLDM = BSGDM * FRTRL

  ElseIf CBD > bdBSG And CBD <= bdTSG Then
     SGR = DHI * (WTOP + DDMP) + DDMP * HI
     If LAI = 0 And NST <= (WST * SNCS) Then
        SGR = 0
        CBD = bdTSG 'There is no N for seed filling + Jump to TSG (H.D. Marrou)
     End If
     If SGR < 0 Then
        SGR = 0 '+ Jump to TSG (H.D. Marrou)
        CBD = bdTSG
    End If
     
     If (SGR * GCF) > DDMP Then
        TRANSL = (SGR * GCF) - DDMP
        If TRANSL > TRLDM Then TRANSL = TRLDM
     ElseIf (SGR * GCF) <= DDMP Then
        TRANSL = 0
     End If

     TRLDM = TRLDM - TRANSL
     If SGR > (DDMP + TRANSL) / GCF Then
        SGR = (DDMP + TRANSL) / GCF
        If DDMP = 0 And TRANSL = 0 Then CBD = bdTSG '+ Jump to TSG (H.D. Marrou)
     End If
  
  ElseIf CBD > bdTSG Then
     TRANSL = 0: SGR = 0:
  End If
  
'------------------------------- DM avail. for Leaf & stem
  DDMP2 = DDMP - SGR * GCF
  If DDMP2 < 0 Then DDMP2 = 0

'------------------------------- Leaf dry matter growth
  If CBD <= bdBLG Or CBD > bdTLP Then
     GLF = 0:
  ElseIf CBD > bdBLG And CBD <= bdTLM Then
     If WTOP < WTOPL Then FLF1 = FLF1A Else FLF1 = FLF1B
     GLF = FLF1 * DDMP2
  ElseIf CBD > bdTLM And CBD <= bdTLP Then
     GLF = FLF2 * DDMP2
  End If
       
'------------------------------- Stem dry matter growth
  GST = DDMP2 - GLF

'------------------------------- Organs accumulated mass
  WLF = WLF + GLF
  WST = WST + GST
  WGRN = WGRN + SGR
  WVEG = WVEG + DDMP - (SGR * GCF)
  WTOP = WVEG + WGRN
  HI = WGRN / WTOP
Return


LegumPlantN:
  If iniPNB = 0 Then
     SLNG = Sheet5.[b41]
     SLNS = Sheet5.[b42]
     SNCG = Sheet5.[b43]
     SNCS = Sheet5.[b44]
     GNC = Sheet5.[b45]
     MXNUP = Sheet5.[b46]
     INSOL = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 27) '****
     
     NST = WST * SNCG:     NLF = LAI * SLNG:   WSFN = 1:
     CNUP = NST + NLF:     NGRN = 0:     iniPNB = 1:
  End If
  
  If CBD <= bdEM Or CBD > bdTSG Then
       NUP = 0:    XNLF = 0:   XNST = 0:
       INLF = 0:   INST = 0:   INGRN = 0:
  ElseIf CBD > bdEM And CBD < bdBSG Then
       INGRN = 0
      'NSTDF = (WST * SNCG) - NST
      'If NSTDF < 0 Then NSTDF = 0
       NUP = (GST * SNCG) + (GLAI * SLNG)   '+ NSTDF    '<-----
       If CBD < bdBNF And CNUP > INSOL Then NUP = 0
       If NUP > MXNUP Then NUP = MXNUP
       NFC = NFC * 3 / 4 + NUP / WVEG * (1 / 4)   'from Sinclair et al. 2003
       NUP = NUP * WSFN
       If NUP < 0 Then NUP = 0
      'If FTSW > 1 Then NUP = 0  'Inactivated
       If DDMP = 0 Then NUP = 0

       If NST <= (WST * SNCS) Then
            INST = WST * SNCS - NST:   XNST = 0
            If INST >= NUP Then
                INLF = 0:   XNLF = INST - NUP
            ElseIf INST < NUP Then
                INLF = GLAI * SLNG
                If INLF > (NUP - INST) Then INLF = NUP - INST
                INST = NUP - INLF:   XNLF = 0
            End If
       ElseIf NST > (WST * SNCS) Then
            INLF = GLAI * SLNG:   XNLF = 0
            If INLF >= NUP Then
                INST = 0:   XNST = INLF - NUP
                If XNST > (NST - WST * SNCS) Then XNST = NST - WST * SNCS
                INLF = NUP + XNST
            ElseIf INLF < NUP Then
                INST = NUP - INLF:   XNST = 0
            End If
       End If
       
'       TRLN = LAI * (SLNG - SLNS) + (NST + INST - WST * SNCS)
'       FXLF = LAI * (SLNG - SLNS) / TRLN
       
  ElseIf CBD >= bdBSG And CBD <= bdTSG Then
       INGRN = SGR * GNC
       NUP = INGRN + (GST * SNCG) + (GLAI * SLNG)
       If NUP > MXNUP Then NUP = MXNUP
       PDNF = NFC * WVEG
       If PDNF > NUP Then PDNF = NUP
       DNF = PDNF * WSFN
      'If FTSW > 1 Then DNF = 0  'Inactivated
       If DNF < 0 Then DNF = 0
       If DDMP <= (SGR * GCF) Then DNF = 0
       If DDMP = 0 Then DNF = 0
       NUP = DNF
             
       If NUP > (SGR * GNC) Then
           'N is excess of seed needs
            NUP2 = NUP - SGR * GNC
            If NST <= (WST * SNCS) Then
               INST = WST * SNCS - NST:   XNST = 0
               If INST >= NUP2 Then
                   INLF = 0:   XNLF = INST - NUP2
               ElseIf INST < NUP2 Then
                   INLF = GLAI * SLNG
                   If INLF > (NUP2 - INST) Then INLF = NUP2 - INST
                   INST = NUP2 - INLF:   XNLF = 0
               End If
            ElseIf NST > (WST * SNCS) Then
               INLF = GLAI * SLNG:   XNLF = 0
               If INLF >= NUP2 Then
                   INST = 0:  XNST = INLF - NUP2
                   If XNST > (NST - WST * SNCS) Then XNST = NST - WST * SNCS
                   INLF = NUP2 + XNST
               ElseIf INLF < NUP2 Then
                   INST = NUP2 - INLF:   XNST = 0
               End If
            End If
'       TRLN = LAI * (SLNG - SLNS) + (NST + INST - WST * SNCS)
'       FXLF = LAI * (SLNG - SLNS) / TRLN
            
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


SoilWater:
'------------------------------- Parameters and Initials
  If iniSW = 0 Then
       DEPORT = Sheet5.[b33]
       MEED = Sheet5.[b34]
       GRTDP = Sheet5.[b35]
       TEC = Sheet5.[b36]
       WSSG = Sheet5.[b37]
       WSSL = Sheet5.[b38]
       WSSD = Sheet5.[b39]
       WSSN = Sheet5.[b47]
       bdDKill = Sheet5.[b85]
       LtFTSW = Sheet5.[b86]
       LtWdDur = Sheet5.[b87]
       EPCOND = Sheet5.[b92]
       LTLRWC = Sheet5.[b93]

     ' GRTDP = (MEED - DEPORT) / (bdTRG - bdBRG)
       
       SOLDEP = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 17) '****Sheet1.[m46]@@@
       DEP1 = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 18) '****Sheet1.[n46]@@@
       SALB = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 19) '****Sheet1.[o46]@@@
       CN = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 20) '****Sheet1.[p46]@@@
       DRAINF = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 21) '****Sheet1.[q46]@@@
       SAT = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 22) '****Sheet1.[r46]@@@
       DUL = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 23) '****Sheet1.[s46]@@@
       EXTR = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 24) '****Sheet1.[t46]@@@
       CLL = DUL - EXTR
              
       MAI1 = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 25) '****Sheet1.[u46]@@@
       MAI = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 26) '****Sheet1.[v46]@@@
       U = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 28) '****Sheet1.[v46] @@@


       ISATSW = SOLDEP * EXTR * MAI
       
       ATSW = DEPORT * EXTR * MAI1
       TTSW = DEPORT * EXTR
       FTSW = ATSW / (TTSW + 0.0000000001) '26 mars @@@@@
       WSTORG = ISATSW - ATSW

       ATSW1 = DEP1 * EXTR * MAI1
       TTSW1 = DEP1 * EXTR
       FTSW1 = ATSW1 / (TTSW1 + 0.0000000001) '26 mars @@@@@
       
       WLL1 = DEP1 * CLL
       WAT1 = WLL1 + ATSW1
       WSAT1 = DEP1 * SAT

       WLL = DEPORT * CLL
       WATRT = WLL + ATSW
       WSAT = DEPORT * SAT

       EOSMIN = 1.5:  WETWAT = 3:  KET = 0.5:   CALB = 0.23:

       DYSE = 1:      CTR = 0:      CE = 0:      CRAIN = 0:
       CRUNOF = 0:    CIRGW = 0:    IRGNO = 0:   DDMP = 0:
       LAI = 0:       LtDrCntr = 0:
       
       SE2C = 3.5:    SE1MX = U:    DSR = 1:     SSE1 = U:      SSE = U + SE2C: '<--- Inputs for Ritchie 2-Stage soil evap.
       iniSW = 1
  End If

'------------------------------- Irrigation
  If water = 1 And FTSW <= IRGLVL And CBD < bdTSG Then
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
  GRTD = GRTDP               'mm per day,  could be replaced by (GRTD=GRTDP*bd) for mm per bd
  If CBD < bdBRG Then GRTD = 0
  If CBD > bdTRG Then GRTD = 0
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
     s = 254 * (100 / CN - 1)
     SWER = 0.15 * ((WSAT1 - WAT1) / (WSAT1 - WLL1))
     If SWER < 0 Then SWER = 0
     If (RAIN - SWER * s) > 0 Then
        RUNOF = (RAIN - SWER * s) ^ 2 / (RAIN + (1 - SWER) * s)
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
  If CBD <= bdBSG Then ETLAI = LAI Else ETLAI = BSGLAI
  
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
  If DYSE > 1 Or FTSW < 0.5 Or ATSW1 <= 2 Then
     SEVP = EOS * ((DYSE + 1) ^ 0.5 - DYSE ^ 0.5)
     DYSE = DYSE + 1
  End If

If semethod = 2 Then
  If ATSW1 < 0 Then
     SEVP = 0
  Else
     If SSE1 < SE1MX Then
       'Stage I evaporation
        SEVP = EOS
        If SEVP > (SE1MX - SSE1) Then SEVP = SE1MX - SSE1
        SSE1 = SSE1 + SEVP
        SSE = SSE + SEVP
        If SSE1 >= SE1MX Then
          'Transition from Stage I to Stage II
           SEVP = SEVP + SE2C * (DSR ^ 0.5 - (DSR - 1) ^ 0.5) * (1 - (SEVP / EOS))
           DSR = DSR + 1 - SEVP / EOS
        End If
     Else
       'Stage II evaporation
        SEVP = SE2C * (DSR ^ 0.5 - (DSR - 1) ^ 0.5)
        If SEVP > EOS Then SEVP = EOS
        DSR = DSR + 1
        SSE = SSE + SEVP
     End If

     FLUX1 = RAIN + IRGW - RUNOF
     If FLUX1 >= SSE1 Then
        SSE = SSE - FLUX1
        If SSE < 0 Then SSE = 0
        SSE1 = 0
        DSR = 1 + (SSE / SE2C) ^ 0.5
     Else
        SSE = SSE - FLUX1
        SSE1 = SSE1 - FLUX1
        DSR = 1 + (SSE / SE2C) ^ 0.5
     End If
  End If
End If

  CE = CE + SEVP

'------------------------------- Plant transpiration
If vpdtp = 1 Or vpdtp = 3 Then
     VPTMIN = 0.6108 * Exp(17.27 * TMIN / (TMIN + 237.3))
     VPTMAX = 0.6108 * Exp(17.27 * TMAX / (TMAX + 237.3))
     VPD = VPDF * (VPTMAX - VPTMIN)
     TR = DDMP * VPD / TEC         'VPD in kPa, TEC in Pa
ElseIf vpdtp = 2 Then
     'Nothing
End If

'>>>>>>>>>>>>>> Survival calc >>>>>>>>>>>>>>>>>>>>>>>>>
TRSUR = LAI * EPCOND * VPD * (pp - 1.8) * 3600 * 0.0022 / (TMP + 273)
'If CBD > bdDKill And TRSUR > TR Then
test = 0 'H. Marrou August 6th
If TRSUR > TR And FTSW < WSSG Then 'HM7-11-2014
    test = 1
    TR = TRSUR
    LAI = LAI - TR / (9 * (1 - LTLRWC)) * SLA * 1000# 'H. Marrou August 14th
    
    If LAI < 0 Then LAI = 0
End If
'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<
  
  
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
  FTSW1 = ATSW1 / (TTSW1 + 0.0000000001) '26 mars @@@@@
  WAT1 = WLL1 + ATSW1

  ATSW = ATSW + RAIN + IRGW + EWAT - DRAIN - RUNOF - TR - SEVP
  If ATSW < 0 Then ATSW = 0
  TTSW = DEPORT * EXTR
  FTSW = ATSW / (TTSW + 0.0000000001) '26 mars @@@@@
 
  
  WLL = DEPORT * CLL
  WATRT = WLL + ATSW
  WSAT = DEPORT * SAT
  
  'count the number of days with stressing FTSW
  
  If (CBD > 0 And CBD <= bdBSG) Then
    If FTSW < FTSWlim Then count1 = count1 + 1 '!!!! counting days of stress before BSG
  ElseIf (CBD > 0 And CBD <= bdTSG) Then
    If FTSW < FTSWlim Then count2 = count2 + 1 '!!!! counting days of stress after BSG
  End If
  

'------------------------------- Water-stress-factors
  If FTSW > WSSN Then WSFN = 1 Else WSFN = FTSW / WSSN
  If FTSW > WSSL Then WSFL = 1 Else WSFL = FTSW / WSSL
  If FTSW > WSSG Then WSFG = 1 Else WSFG = FTSW / WSSG
  WSFD = (1 - WSFG) * WSSD + 1
 
  If WATRT > (0.95 * WSAT) Then
    WSFN = 0:  WSFG = 0:   WSFL = 0:   WSFD = 0
  End If
  
'------------------------------- Crop termination by water stress
  'If CBD > bdDKill And CBD < bdTSG Then
   If test = 1 And CBD < bdTSG Then 'H. Marrou August 6th
     If LAI < 0.005 Then CBD = bdTSG '
     'If FTSW < 0.02 And VPD > 2.2 Then CBD = bdTSG
     'If FTSW <= 0 And VPD > 1.8 Then CBD = bdTSG
     'If FTSW <= LtFTSW Then
     '   LtDrCntr = LtDrCntr + 1
     'Else
     '   LtDrCntr = 0
     'End If
  End If
  'If LtDrCntr >= LtWdDur And CBD < bdTSG Then CBD = bdTSG
Return

'------------------------------- Find Sowing date
FindSowingDate:

' H.D. Marrou
' This was added to avoid the model to crash when simulating a crop cycle which duration+ searching duration exceeds 365  days
If Row >= 4 Then 'to avoid problem when Row is pointing at one of the heading lines
    testd = wb.Worksheets("Data").Cells(Row, 2)
    testy = wb.Worksheets("Data").Cells(Row, 1)
    If testd >= PDOY And testy >= Pyear Then '**** when the model as run to the next year or further and overpassed the beginning of the searching window
    Year0 = wb.Worksheets("Data").Cells(4, 1)
    Row = WorksheetFunction.Max(4, 365 * (Pyear - Year0 - 1)) 'then go back to the beginning of the simulated year(+10 take into account he headinngg lines+possible leap years
    End If
End If

'Looking for Sdoy in climate file
  Do
     Row = Row + 1
     Yr = wb.Worksheets("Data").Cells(Row, 1)  ' .Formula
     DOY = wb.Worksheets("Data").Cells(Row, 2)  '.Formula
     SRAD = wb.Worksheets("Data").Cells(Row, 3) '.Formula
     TMAX = wb.Worksheets("Data").Cells(Row, 4) '.Formula
     TMIN = wb.Worksheets("Data").Cells(Row, 5) '.Formula
     RAIN = wb.Worksheets("Data").Cells(Row, 6) '.Formula
     

  Loop Until Yr = Pyear And DOY = Sdoy

 'starting the simulation (soil water balance) , now looking for PDOY
     If (DOY <> PDOY) Then
        Do
            Row = Row + 1
            Yr = wb.Worksheets("Data").Cells(Row, 1)  ' .Formula
            DOY = wb.Worksheets("Data").Cells(Row, 2)  '.Formula
            SRAD = wb.Worksheets("Data").Cells(Row, 3) '.Formula
            TMAX = wb.Worksheets("Data").Cells(Row, 4) '.Formula
            TMIN = wb.Worksheets("Data").Cells(Row, 5) '.Formula
            RAIN = wb.Worksheets("Data").Cells(Row, 6) '.Formula
     
            GoSub SoilWater
            
            TMP = 0: DAP = 0: DTT = 0: CBD = 0:        ' to fill the empty cells
            dtEM = 0: dtr1 = 0: dtR3 = 0: dtR5 = 0: dtR7 = 0: dtR8 = 0:
            MSNN = 0: GLAI = 0: DLAI = 0: LAI = 0: TCFRUE = 0: FINT = 0:
            DDMP = 0: GLF = 0: GST = 0: SGR = 0: WLF = 0: WST = 0: WVEG = 0: WGRN = 0: WTOP = 0:
            TR = 0: NUP = 0: NLF = 0:   NST = 0:  NVEG = 0: NGRN = 0: CNUP = 0:

            GoSub DailyPrintOut
            
     Loop Until DOY = PDOY
     End If
     
     PDOY = DOY
     
  
     
  If FixFind = 2 Then  ' Option optimal sowing date activated
     SearchDur = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 10)  'Sheet1.[h46]
     SowWat = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 11)  'Sheet1.[h46]
     CumFind = 0
     Do
        Row = Row + 1
        Yr = wb.Worksheets("Data").Cells(Row, 1)  ' .Formula
        DOY = wb.Worksheets("Data").Cells(Row, 2)  '.Formula
        SRAD = wb.Worksheets("Data").Cells(Row, 3) '.Formula
        TMAX = wb.Worksheets("Data").Cells(Row, 4) '.Formula
        TMIN = wb.Worksheets("Data").Cells(Row, 5) '.Formula
        RAIN = wb.Worksheets("Data").Cells(Row, 6) '.Formula
     
        CBD = 0
        GoSub SoilWater
        
        TMP = 0: DAP = 0: DTT = 0: CBD = 0:        ' to fill the empty cells (H.M. 20-03-2014)
        dtEM = 0: dtr1 = 0: dtR3 = 0: dtR5 = 0: dtR7 = 0: dtR8 = 0:
        MSNN = 0: GLAI = 0: DLAI = 0: LAI = 0: TCFRUE = 0: FINT = 0:
        DDMP = 0: GLF = 0: GST = 0: SGR = 0: WLF = 0: WST = 0: WVEG = 0: WGRN = 0: WTOP = 0:
        TR = 0: NUP = 0: NLF = 0:   NST = 0:  NVEG = 0: NGRN = 0: CNUP = 0:
        
        GoSub DailyPrintOut
        
        CumFind = CumFind + 1
        If CumFind > SearchDur Then MAT = 1
        If MAT = 1 Then
            DOY = -1: dtEM = 0: dtr1 = 0: dtR3 = 0: dtR5 = 0: dtR7 = 0: dtR8 = 0: MXLAI = 0: BSGLAI = 0:
            BSGDM = 0: WTOP = 0: WGRN = 0:  NLF = 0:  NST = 0:  NVEG = 0: NGRN = 0: CNUP = 0: INSOL = 0:
        End If
     
     Loop Until (ATSW1 + WSTORG) >= SowWat Or MAT = 1
     PDOY = DOY
  End If
  
  
  
Return

'---------------------------- Find condition allowing germination and actually start cycle
FindGermiDate:

     GErwat = ThisWorkbook.Worksheets(1).Cells(xCntr + 45, 12)   '****Sheet1.[k46]@@@
     CumGerm = 0
     Germax = 20
     
     If GErwat > 0 Then
     Do
        Row = Row + 1
        Yr = wb.Worksheets("Data").Cells(Row, 1)  ' .Formula
        DOY = wb.Worksheets("Data").Cells(Row, 2)  '.Formula
        SRAD = wb.Worksheets("Data").Cells(Row, 3) '.Formula
        TMAX = wb.Worksheets("Data").Cells(Row, 4) '.Formula
        TMIN = wb.Worksheets("Data").Cells(Row, 5) '.Formula
        RAIN = wb.Worksheets("Data").Cells(Row, 6) '.Formula
        
        CBD = 0
        CumGerm = CumGerm + 1
        DAP = DAP + 1 ' DAP incrmentataion stats at planting
        
        
        GoSub SoilWater
        
        TMP = 0:  DTT = 0: CBD = 0:        ' to fill the empty cells
        dtEM = 0: dtr1 = 0: dtR3 = 0: dtR5 = 0: dtR7 = 0: dtR8 = 0:
        MSNN = 0: GLAI = 0: DLAI = 0: LAI = 0: TCFRUE = 0: FINT = 0:
        DDMP = 0: GLF = 0: GST = 0: SGR = 0: WLF = 0: WST = 0: WVEG = 0: WGRN = 0: WTOP = 0:
        TR = 0: NUP = 0: NLF = 0:   NST = 0:  NVEG = 0: NGRN = 0: CNUP = 0:
        
        GoSub DailyPrintOut  ' HM 20-03-2015
        
        'DAP = CumGerm
        If CumGerm > Germax Then MAT = 1 'germinataion must start with "Germax" days
        If MAT = 1 Then
            dtEM = 0: dtr1 = 0: dtR3 = 0: dtR5 = 0: dtR7 = 0: dtR8 = 0: MXLAI = 0: BSGLAI = 0:
            BSGDM = 0: WTOP = 0: WGRN = 0:  NLF = 0:  NST = 0:  NVEG = 0: NGRN = 0: CNUP = 0: INSOL = 0:
        End If
        
     
     Loop Until (ATSW1) >= GErwat Or MAT = 1
      
    
     End If
Return




Headers:
'------------------------------- Headers
If locno = 1 And yno = 1 Then
   Sheet4.Cells(1, 1) = "Yr"
   Sheet4.Cells(1, 2) = "DOY"
   Sheet4.Cells(1, 3) = "DAP"
   Sheet4.Cells(1, 4) = "TMP"
   Sheet4.Cells(1, 5) = "DTT"
   Sheet4.Cells(1, 6) = "CBD"
   Sheet4.Cells(1, 7) = "MSNN"
   Sheet4.Cells(1, 8) = "GLAI"
   Sheet4.Cells(1, 9) = "DLAI"
   Sheet4.Cells(1, 10) = "LAI"
   Sheet4.Cells(1, 11) = "TCFRUE"
   Sheet4.Cells(1, 12) = "FINT"
   Sheet4.Cells(1, 13) = "DDMP"
   Sheet4.Cells(1, 14) = "GLF"
   Sheet4.Cells(1, 15) = "GST"
   Sheet4.Cells(1, 16) = "SGR"
   Sheet4.Cells(1, 17) = "WLF"
   Sheet4.Cells(1, 18) = "WST"
   Sheet4.Cells(1, 19) = "WVEG"
   Sheet4.Cells(1, 20) = "WGRN"
   Sheet4.Cells(1, 21) = "WTOP"
   Sheet4.Cells(1, 22) = "DEPORT"
   Sheet4.Cells(1, 23) = "RAIN"
   Sheet4.Cells(1, 24) = "IRGW"
   Sheet4.Cells(1, 25) = "RUNOF"
   Sheet4.Cells(1, 26) = "PET"
   Sheet4.Cells(1, 27) = "SEVP"
   Sheet4.Cells(1, 28) = "TR"
   Sheet4.Cells(1, 29) = "ATSW"
   Sheet4.Cells(1, 30) = "FTSW"
   Sheet4.Cells(1, 31) = "CRAIN"
   Sheet4.Cells(1, 32) = "CIRGW"
   Sheet4.Cells(1, 33) = "IRGNO"
   Sheet4.Cells(1, 34) = "CRUNOF"
   Sheet4.Cells(1, 35) = "CE"
   Sheet4.Cells(1, 36) = "CTR"
   Sheet4.Cells(1, 37) = "WSTORG"
   Sheet4.Cells(1, 38) = "NUP"
   Sheet4.Cells(1, 39) = "NLF"
   Sheet4.Cells(1, 40) = "NST"
   Sheet4.Cells(1, 41) = "NVEG"
   Sheet4.Cells(1, 42) = "NGRN"
   Sheet4.Cells(1, 43) = "CNUP"
   Sheet4.Cells(1, 44) = "ATSW1"
ElseIf locno > 1 Or yno > 1 Then
   Sheet9.Cells(1, 1) = "sName"
   Sheet9.Cells(1, 2) = "LAT"
   Sheet9.Cells(1, 3) = "LONG"
   Sheet9.Cells(1, 4) = "Pyear"
   Sheet9.Cells(1, 5) = "Pdoy"
   Sheet9.Cells(1, 6) = "dtE"
   Sheet9.Cells(1, 7) = "dtR1"
   Sheet9.Cells(1, 8) = "dtR3"
   Sheet9.Cells(1, 9) = "dtR5"
   Sheet9.Cells(1, 10) = "dtR7"
   Sheet9.Cells(1, 11) = "dtR8"
   Sheet9.Cells(1, 12) = "MXLAI"
   Sheet9.Cells(1, 13) = "BSGLAI"
   Sheet9.Cells(1, 14) = "BSGDM"
   Sheet9.Cells(1, 15) = "WTOP"
   Sheet9.Cells(1, 16) = "WGRN"
   Sheet9.Cells(1, 17) = "HI"
   Sheet9.Cells(1, 18) = "WPOD"
   Sheet9.Cells(1, 19) = "IPASW"
   Sheet9.Cells(1, 20) = "CRAIN"
   Sheet9.Cells(1, 21) = "CIRGW"
   Sheet9.Cells(1, 22) = "IRGNO"
   Sheet9.Cells(1, 23) = "ATSW"
   Sheet9.Cells(1, 24) = "CRUNOF"
   Sheet9.Cells(1, 25) = "CE"
   Sheet9.Cells(1, 26) = "CTR"
   Sheet9.Cells(1, 27) = "CDRAIN"
   Sheet9.Cells(1, 28) = "ET"
   Sheet9.Cells(1, 29) = "E/ET"
   Sheet9.Cells(1, 30) = "NLF"
   Sheet9.Cells(1, 31) = "NST"
   Sheet9.Cells(1, 32) = "NWEG"
   Sheet9.Cells(1, 33) = "NGRN"
   Sheet9.Cells(1, 34) = "CNUP"
   Sheet9.Cells(1, 35) = "INSOL"
   Sheet9.Cells(1, 36) = "NdFTSWV"
   Sheet9.Cells(1, 37) = "NdFTSWG"
End If
Return
  

SummaryPrintOut:
TRESH = Sheet5.[B83] '@@@@ in case the model could not iniate germination and enter the loop of biomass accum

If locno = 1 And yno = 1 Then
   Sheet1.[g8] = CumGerm + 1
   Sheet1.[g9] = dtEM
   Sheet1.[g10] = dtr1
   Sheet1.[g11] = dtR3
   Sheet1.[g12] = dtR5
   Sheet1.[g13] = dtR7
   Sheet1.[g14] = dtR8
   
   Sheet1.[g16] = MSNN
   Sheet1.[g17] = MXLAI
   Sheet1.[g18] = BSGLAI
   Sheet1.[g19] = BSGDM
   
   Sheet1.[G22] = WTOP
   Sheet1.[G23] = WGRN
   Sheet1.[G24] = WGRN / (WTOP + 0.000000000001) * 100
   Sheet1.[G25] = WGRN / TRESH
   
   Sheet1.[G28] = ISATSW
   Sheet1.[G29] = CRAIN
   Sheet1.[G30] = CIRGW
   Sheet1.[G31] = IRGNO
   Sheet1.[G33] = ATSW
   Sheet1.[G34] = CRUNOF
   Sheet1.[G35] = CE
   Sheet1.[G36] = CTR
   Sheet1.[G37] = WSTORG
   Sheet1.[G39] = CE + CTR
   Sheet1.[G40] = CE / (CE + CTR + 0.00001)
   Sheet1.[I8] = NLF
   Sheet1.[I9] = NST
   Sheet1.[I10] = (NLF + NST)
   Sheet1.[I11] = NGRN
   Sheet1.[I12] = CNUP
   Sheet1.[I13] = INSOL
ElseIf locno > 1 Or yno > 1 Then

If dtR7 + CumFind > 300 Then ' H.D. M: to set yield to 0 when the cycles are too long
    WGRN = 0
    PDOY = -2
    dtr1 = 0
End If
   Sheet9.Cells(sCntr + 1, 1).Formula = trtName
   Sheet9.Cells(sCntr + 1, 2) = LATX
   Sheet9.Cells(sCntr + 1, 3) = LONGX
   Sheet9.Cells(sCntr + 1, 4) = Pyear
   Sheet9.Cells(sCntr + 1, 5) = PDOY
   Sheet9.Cells(sCntr + 1, 6) = dtEM
   Sheet9.Cells(sCntr + 1, 7) = dtr1
   Sheet9.Cells(sCntr + 1, 8) = dtR3
   Sheet9.Cells(sCntr + 1, 9) = dtR5
   Sheet9.Cells(sCntr + 1, 10) = dtR7
   Sheet9.Cells(sCntr + 1, 11) = dtR8
   Sheet9.Cells(sCntr + 1, 12) = MXLAI
   Sheet9.Cells(sCntr + 1, 13) = BSGLAI
   Sheet9.Cells(sCntr + 1, 14) = BSGDM
   Sheet9.Cells(sCntr + 1, 15) = WTOP
   Sheet9.Cells(sCntr + 1, 16) = WGRN
   Sheet9.Cells(sCntr + 1, 17) = WGRN / (WTOP + 0.00001) '
   Sheet9.Cells(sCntr + 1, 18) = (WGRN / (TRESH + 0.000001))
   Sheet9.Cells(sCntr + 1, 19) = ISATSW
   Sheet9.Cells(sCntr + 1, 20) = CRAIN
   Sheet9.Cells(sCntr + 1, 21) = CIRGW
   Sheet9.Cells(sCntr + 1, 22) = IRGNO
   Sheet9.Cells(sCntr + 1, 23) = ATSW
   Sheet9.Cells(sCntr + 1, 24) = CRUNOF
   Sheet9.Cells(sCntr + 1, 25) = CE
   Sheet9.Cells(sCntr + 1, 26) = CTR
   Sheet9.Cells(sCntr + 1, 27) = WSTORG
   Sheet9.Cells(sCntr + 1, 28) = CE + CTR
   Sheet9.Cells(sCntr + 1, 29) = CE / (CE + CTR + 0.00001)
   Sheet9.Cells(sCntr + 1, 30) = NLF
   Sheet9.Cells(sCntr + 1, 31) = NST
   Sheet9.Cells(sCntr + 1, 32) = NVEG
   Sheet9.Cells(sCntr + 1, 33) = NGRN
   Sheet9.Cells(sCntr + 1, 34) = CNUP
   Sheet9.Cells(sCntr + 1, 35) = INSOL
   Sheet9.Cells(sCntr + 1, 36) = count1 '!!!! counting days of stress before BSG
   Sheet9.Cells(sCntr + 1, 37) = count2 '!!!! counting days of stress after BSG
   
End If
Return


DailyPrintOut:
dayCntr = dayCntr + 1 'this counter was introced as different from DAP to increment lines between SDOY and PDOY
If locno = 1 And yno = 1 Then
    If CumGerm > Germax Then
        Sheet4.Cells(2, 1) = Yr
        Sheet4.Cells(2, 2) = DOY
        Sheet4.Cells(2, 3) = CumGerm 'for year when crop could not germinate
        Range(Sheet4.Cells(2, 4), Sheet4.Cells(2, 44)) = 0
    Else
        Sheet4.Cells(dayCntr + 1, 1) = Yr
        Sheet4.Cells(dayCntr + 1, 2) = DOY
        Sheet4.Cells(dayCntr + 1, 3) = DAP
        Sheet4.Cells(dayCntr + 1, 4) = TMP
        Sheet4.Cells(dayCntr + 1, 5) = DTT
        Sheet4.Cells(dayCntr + 1, 6) = CBD
        Sheet4.Cells(dayCntr + 1, 7) = MSNN
        Sheet4.Cells(dayCntr + 1, 8) = GLAI
        Sheet4.Cells(dayCntr + 1, 9) = DLAI
        Sheet4.Cells(dayCntr + 1, 10) = LAI
        Sheet4.Cells(dayCntr + 1, 11) = TCFRUE
        Sheet4.Cells(dayCntr + 1, 12) = FINT
        Sheet4.Cells(dayCntr + 1, 13) = DDMP
        Sheet4.Cells(dayCntr + 1, 14) = GLF
        Sheet4.Cells(dayCntr + 1, 15) = GST
        Sheet4.Cells(dayCntr + 1, 16) = SGR
        Sheet4.Cells(dayCntr + 1, 17) = WLF
        Sheet4.Cells(dayCntr + 1, 18) = WST
        Sheet4.Cells(dayCntr + 1, 19) = WVEG
        Sheet4.Cells(dayCntr + 1, 20) = WGRN
        Sheet4.Cells(dayCntr + 1, 21) = WTOP
        Sheet4.Cells(dayCntr + 1, 22) = DEPORT
        Sheet4.Cells(dayCntr + 1, 23) = RAIN
        Sheet4.Cells(dayCntr + 1, 24) = IRGW
        Sheet4.Cells(dayCntr + 1, 25) = RUNOF
        Sheet4.Cells(dayCntr + 1, 26) = PET
        Sheet4.Cells(dayCntr + 1, 27) = SEVP
        Sheet4.Cells(dayCntr + 1, 28) = TR
        Sheet4.Cells(dayCntr + 1, 29) = ATSW
        Sheet4.Cells(dayCntr + 1, 30) = FTSW
        Sheet4.Cells(dayCntr + 1, 31) = CRAIN
        Sheet4.Cells(dayCntr + 1, 32) = CIRGW
        Sheet4.Cells(dayCntr + 1, 33) = IRGNO
        Sheet4.Cells(dayCntr + 1, 34) = CRUNOF
        Sheet4.Cells(dayCntr + 1, 35) = CE
        Sheet4.Cells(dayCntr + 1, 36) = CTR
        Sheet4.Cells(dayCntr + 1, 37) = WSTORG
        Sheet4.Cells(dayCntr + 1, 38) = NUP
        Sheet4.Cells(dayCntr + 1, 39) = NLF
        Sheet4.Cells(dayCntr + 1, 40) = NST
        Sheet4.Cells(dayCntr + 1, 41) = NVEG
        Sheet4.Cells(dayCntr + 1, 42) = NGRN
        Sheet4.Cells(dayCntr + 1, 43) = CNUP
        Sheet4.Cells(dayCntr + 1, 44) = ATSW1
    End If
End If
Return

End Sub '-------------------------------------------


