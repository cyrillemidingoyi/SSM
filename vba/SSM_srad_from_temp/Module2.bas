Attribute VB_Name = "Module2"
Sub Srad_temp()
'AS at NCSU, June 2011
   
   lat = [a5]
   ELEV = [a6]
   Kra = [a7]
   
   dayno = [a9]
      
For i = 1 To dayno
   Row = i + 16
   DOY = Range("E" & Row)
   TMAX = Range("F" & Row)
   TMIN = Range("G" & Row)
   
  'CALCULATION OF SOLAR RADIATYION
   Pi = 3.141592654:    RDN = Pi / 180
   DEC = Sin(23.45 * RDN) * Cos(2 * Pi * (DOY + 10) / 365)
   DEC = Atn(DEC / Sqr(1 - DEC ^ 2)) * -1
   DECL = DEC * 57.29578
   SINLD = Sin(RDN * lat) * Sin(DEC)
   COSLD = Cos(RDN * lat) * Cos(DEC)
   AOB = SINLD / COSLD
   AOB2 = Atn(AOB / Sqr(1 - AOB ^ 2))
   DAYL = 12 * (1 + 2 * AOB2 / Pi)
   DSINB = 3600 * (DAYL * SINLD + 24 * COSLD * Sqr(1 - AOB * AOB) / Pi)
   DSINBE = 3600 * (DAYL * (SINLD + 0.4 * (SINLD * SINLD + COSLD * COSLD * 0.5)) + 12 * COSLD * (2 + 3 * 0.4 * SINLD) * Sqr(1 - AOB * AOB) / Pi)
   SC = 1370 * (1 + 0.033 * Cos(2 * Pi * DOY / 365))
   DSO = SC * DSINB / 1000000
   
   Kr = 0.00185 * (TMAX - TMIN) ^ 2 - 0.0433 * (TMAX - TMIN) + 0.4023
   ATMTR = Kr * (TMAX - TMIN) ^ 0.5
   If ATMTR > 0.75 Then ATMTR = 0.75
   SRAD1 = ATMTR * DSO
   
   PELV = 101.3 - 0.01055 * ELEV
   PSEA = 101.3
   Kr = Kra * (PSEA - PELV) ^ 0.5
   ATMTR = Kr * (TMAX - TMIN) ^ 0.5
   If ATMTR > 0.75 Then ATMTR = 0.75
   SRAD2 = ATMTR * DSO
   
   Range("J" & Row) = SRAD1
   Range("K" & Row) = SRAD2
Next i
End Sub
