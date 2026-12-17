Attribute VB_Name = "PublicarTablero"
Option Explicit

' =====================================================================
'  PUBLICAR TABLERO DE INCENTIVOS EN GITHUB PAGES
'  1) Recalcula el motor.
'  2) Exporta Incentivo_RL e Incentivo_MESA a incentivos\data\ del
'     repositorio (CSV en UTF-8) + data\meta.json con fecha y periodo.
'  3) Hace git add / commit / push de esos 3 archivos (nada mas).
'  Requisitos: Git for Windows instalado y la carpeta del motor
'  conectada a tu repositorio de GitHub (tiene la subcarpeta .git).
' =====================================================================

' Si el repositorio NO esta en la misma carpeta que el motor, escribe
' aqui su ruta completa. Vacio = la carpeta donde esta guardado el motor.
Private Const CARPETA_REPO As String = ""
' Subcarpeta del repositorio donde vive el tablero (index.html + data\).
Private Const SUBCARPETA As String = "incentivos"

Public Sub PublicarTablero()
    Dim carpeta As String, dataDir As String
    Dim nRL As Long, nMesa As Long, periodo As String, ahora As String
    Dim cmd As String, rc As Long

    carpeta = CARPETA_REPO
    If carpeta = "" Then carpeta = ThisWorkbook.Path
    If Right(carpeta, 1) = "\" Then carpeta = Left(carpeta, Len(carpeta) - 1)

    If Dir(carpeta & "\.git", vbDirectory) = "" Then
        MsgBox "La carpeta" & vbCrLf & carpeta & vbCrLf & "no es un repositorio de Git (no tiene .git)." & vbCrLf & _
               "Sigue los pasos del README para conectarla a GitHub.", vbExclamation, "Publicar tablero"
        Exit Sub
    End If

    Application.StatusBar = "Recalculando el motor..."
    Application.CalculateFull

    If Dir(carpeta & "\" & SUBCARPETA, vbDirectory) = "" Then MkDir carpeta & "\" & SUBCARPETA
    dataDir = carpeta & "\" & SUBCARPETA & "\data"
    If Dir(dataDir, vbDirectory) = "" Then MkDir dataDir

    Application.StatusBar = "Exportando Incentivo_RL..."
    nRL = ExportarHoja("Incentivo_RL", "Fila input", dataDir & "\incentivo_rl.csv")
    Application.StatusBar = "Exportando Incentivo_MESA..."
    nMesa = ExportarHoja("Incentivo_MESA", "Fila RL", dataDir & "\incentivo_mesa.csv")
    Application.StatusBar = False

    If nRL <= 0 Then
        MsgBox "Incentivo_RL no tiene rutas calculadas. Revisa la hoja Control antes de publicar.", vbExclamation, "Publicar tablero"
        Exit Sub
    End If

    On Error Resume Next
    periodo = CStr(ThisWorkbook.Names("P_PERIODO").RefersToRange.Value)
    On Error GoTo 0
    ahora = Format(Now, "yyyy-mm-dd hh:nn")
    EscribirUTF8 dataDir & "\meta.json", "{""periodo"":""" & TextoJson(periodo) & """,""actualizado"":""" & ahora & _
        """,""rutas"":" & nRL & ",""mesas"":" & nMesa & "}"

    If MsgBox("Se exportaron " & nRL & " rutas y " & nMesa & " mesas." & vbCrLf & vbCrLf & _
              "¿Subir ahora a GitHub? (git push)", vbQuestion + vbYesNo, "Publicar tablero") = vbNo Then Exit Sub

    cmd = "cmd /c cd /d """ & carpeta & """ && git add " & SUBCARPETA & "/data/incentivo_rl.csv " & SUBCARPETA & "/data/incentivo_mesa.csv " & SUBCARPETA & "/data/meta.json" & _
          " && git commit -m ""Actualiza tablero de incentivos " & ahora & """ && git push"
    rc = CreateObject("WScript.Shell").Run(cmd, 1, True)

    If rc = 0 Then
        MsgBox "Listo. El tablero se actualiza en GitHub Pages en 1 o 2 minutos.", vbInformation, "Publicar tablero"
    Else
        MsgBox "Los archivos quedaron en " & dataDir & ", pero Git devolvio el codigo " & rc & "." & vbCrLf & vbCrLf & _
               "Causas comunes: no hubo cambios desde la ultima publicacion, falta iniciar sesion en GitHub " & _
               "o no hay internet. Puedes revisarlo con GitHub Desktop o en una terminal con: git status", vbExclamation, "Publicar tablero"
    End If
End Sub

' Exporta las filas calculadas de una hoja del motor (las que tienen numero en la columna clave).
Private Function ExportarHoja(nombreHoja As String, encabezadoClave As String, rutaCsv As String) As Long
    Dim ws As Worksheet, filaH As Long, colClave As Long, ultCol As Long, ultFila As Long
    Dim datos As Variant, r As Long, c As Long, n As Long
    Dim lineas() As String, campos() As String

    Set ws = ThisWorkbook.Worksheets(nombreHoja)
    For r = 1 To 20
        For c = 1 To 200
            If CStr(ws.Cells(r, c).Value) = encabezadoClave Then filaH = r: colClave = c: Exit For
        Next c
        If filaH > 0 Then Exit For
    Next r
    If filaH = 0 Then ExportarHoja = -1: Exit Function

    ultCol = ws.Cells(filaH, ws.Columns.Count).End(xlToLeft).Column
    ultFila = ws.Cells(ws.Rows.Count, colClave).End(xlUp).Row
    If ultFila <= filaH Then ultFila = filaH + 1
    datos = ws.Range(ws.Cells(filaH, 1), ws.Cells(ultFila, ultCol)).Value2

    ReDim lineas(0 To UBound(datos, 1))
    ReDim campos(1 To ultCol)
    For c = 1 To ultCol
        campos(c) = CampoCsv(datos(1, c))
    Next c
    lineas(0) = Join(campos, ",")
    n = 0
    For r = 2 To UBound(datos, 1)
        If Not IsError(datos(r, colClave)) Then
            If VarType(datos(r, colClave)) = vbDouble Then
                For c = 1 To ultCol
                    campos(c) = CampoCsv(datos(r, c))
                Next c
                n = n + 1
                lineas(n) = Join(campos, ",")
            End If
        End If
    Next r
    ReDim Preserve lineas(0 To n)
    EscribirUTF8 rutaCsv, Join(lineas, vbLf) & vbLf
    ExportarHoja = n
End Function

' Numeros siempre con punto decimal (Str no depende de la configuracion regional).
Private Function CampoCsv(v As Variant) As String
    Dim s As String
    If IsError(v) Or IsEmpty(v) Then
        CampoCsv = ""
    ElseIf VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbLong Or VarType(v) = vbInteger Then
        CampoCsv = Trim(Str(v))
    Else
        s = CStr(v)
        If InStr(s, ",") > 0 Or InStr(s, """") > 0 Or InStr(s, vbLf) > 0 Or InStr(s, vbCr) > 0 Then
            s = """" & Replace(s, """", """""") & """"
        End If
        CampoCsv = s
    End If
End Function

Private Function TextoJson(s As String) As String
    TextoJson = Replace(Replace(s, "\", "\\"), """", "\""")
End Function

Private Sub EscribirUTF8(ruta As String, texto As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText texto
    st.SaveToFile ruta, 2
    st.Close
End Sub
