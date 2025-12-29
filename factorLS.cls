VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hoja4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Sub factorLS()
  'leer datos
  i = 2
  increZ = Abs(Hoja3.Cells(i, 9))
  longitud = Abs(Hoja3.Cells(i, 13))
  Do While (increZ > 0)
    ' cargando el valor increZ, longitud (ladera)
    Hoja4.Cells(i + 1, 1) = (i - 1)
    Hoja4.Cells(i + 1, 2) = increZ
    Hoja4.Cells(i + 1, 3) = longitud
    ' calculando cateto
    Hoja4.Cells(i + 1, 4) = Sqr(longitud * longitud - increZ * increZ)
    ' calculando el angulo
    Hoja4.Cells(i + 1, 5) = WorksheetFunction.Asin(increZ / longitud) * (180 / WorksheetFunction.Pi)
    ' calculando la pendiente
    pendiente = Round(increZ / Hoja4.Cells(i + 1, 4), 1)
    Hoja4.Cells(i + 1, 6) = pendiente
    ' determinando el valor de m
    If (pendiente >= 4.5) Then
      m = 0.5
    ElseIf (pendiente >= 3.5) Then
      m = 0.4
    ElseIf (pendiente >= 1) Then
      m = 0.3
    Else
      m = 0.2
    End If
    Hoja4.Cells(i + 1, 7) = m
    ' calculando seno
    seno = increZ / longitud
    Hoja4.Cells(i + 1, 8) = seno
    ' calculando el valor de L
    Hoja4.Cells(i + 1, 10) = (longitud / 22.13) ^ m
    ' calculando el valor S
    Hoja4.Cells(i + 1, 11) = 65.41 * seno * seno + 4.56 * seno + 0.0654
    ' calculando el valor de LS
    Hoja4.Cells(i + 1, 12) = Hoja4.Cells(i + 1, 10) * Hoja4.Cells(i + 1, 11)
    ' cargando el valor para la siguiente iteración
    i = i + 1
    increZ = Abs(Hoja3.Cells(i, 9))
    longitud = Abs(Hoja3.Cells(i, 13))
  Loop
  ' calculando el LS promedio
  i = 1
  ls = Hoja4.Cells(i + 2, 12)
  suma = 0
  Do While (ls > 0)
    'sumar
    suma = suma + ls
    i = i + 1
    ls = Hoja4.Cells(i + 2, 12)
  Loop
  Hoja4.Cells(2, 12) = suma / (i - 1)
End Sub
