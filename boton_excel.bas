Attribute VB_Name = "BotonLocalAI"
Option Explicit
' Boton de Excel que actualiza LocalAI y RegionAI. Solo abre ACTUALIZAR.bat; todo el trabajo lo hace Python.
'
' INSTALAR, UNA SOLA VEZ
'   1. Excel > Libro en blanco > Alt+F11 > Archivo > Importar archivo > elige este boton_excel.bas.
'   2. Con el cursor dentro de PrepararPanel presiona F5: crea la hoja y los botones.
'   3. Guarda el libro como "Libro de Excel habilitado para macros (*.xlsm)" en la carpeta donde esta actualizar.py.
'
' El libro del boton va aparte: LocalAI y RegionAI se crean desde cero en cada actualizacion y perderian la macro.

Private Const CELDA As String = "B3"        ' carpeta de actualizar.py; vacia = la carpeta de este libro

Private Function Carpeta() As String
    Dim c As String
    c = Trim$(CStr(ThisWorkbook.Worksheets(1).Range(CELDA).Value))
    If c = "" Then c = ThisWorkbook.Path
    If Right$(c, 1) = "\" Then c = Left$(c, Len(c) - 1)
    If c = "" Then
        MsgBox "Primero guarda este libro en la carpeta donde esta actualizar.py.", vbExclamation
    ElseIf LCase$(Left$(c, 4)) = "http" Then
        ' En OneDrive, Excel devuelve una direccion web en vez de una carpeta
        MsgBox "Este libro esta en OneDrive. Escribe en la celda " & CELDA & " la carpeta local de actualizar.py, " & _
               "por ejemplo C:\Users\tu_usuario\localai", vbExclamation
        c = ""
    ElseIf Dir$(c & "\actualizar.py") = "" Then
        MsgBox "No encuentro actualizar.py en:" & vbCrLf & c & vbCrLf & "Corrige la celda " & CELDA & ".", vbExclamation
        c = ""
    End If
    Carpeta = c
End Function

Private Function EsLibro(ByVal n As String) As Boolean
    EsLibro = (LCase$(n) Like "localai_db_*.xlsx") Or (LCase$(n) Like "regionai_db_*.xlsx")
End Function

Public Sub Actualizar()
    Dim c As String, i As Long, n As String
    c = Carpeta()
    If c = "" Then Exit Sub
    ' Windows no deja reescribir un libro abierto. Si tiene cambios sin guardar, Excel pregunta.
    For i = Workbooks.Count To 1 Step -1
        If EsLibro(Workbooks(i).Name) Then Workbooks(i).Close
    Next i
    For i = 1 To Workbooks.Count
        If EsLibro(Workbooks(i).Name) Then n = n & vbCrLf & Workbooks(i).Name
    Next i
    If n <> "" Then
        MsgBox "No se actualizo. Sigue abierto:" & n, vbExclamation
        Exit Sub
    End If
    ' No espera a que termine: Excel queda libre y el avance se ve en la ventana negra
    Shell "cmd.exe /c """"" & c & "\ACTUALIZAR.bat""""", vbNormalFocus
End Sub

Public Sub AbrirLibros()
    Dim c As String, f As String, n As Long
    c = Carpeta()
    If c = "" Then Exit Sub
    f = Dir$(c & "\output\*_DB_*.xlsx")
    Do While f <> ""
        If EsLibro(f) Then
            Workbooks.Open c & "\output\" & f, ReadOnly:=True
            n = n + 1
        End If
        f = Dir$()
    Loop
    If n = 0 Then MsgBox "Todavia no hay libros en " & c & "\output. Presiona Actualizar primero.", vbInformation
End Sub

Public Sub PrepararPanel()
    Dim ws As Worksheet, r As Range
    Set ws = ThisWorkbook.Worksheets(1)
    ws.Name = "Actualizar"
    ws.Buttons.Delete
    ws.Range("A1").Value = "Actualizar LocalAI y RegionAI"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A3").Value = "Carpeta de actualizar.py"
    ws.Range("A4").Value = "Dejala vacia si este libro esta guardado en esa misma carpeta."
    ws.Range(CELDA).NumberFormat = "@"
    ws.Range(CELDA).Interior.Color = RGB(255, 242, 204)
    ws.Columns("A").ColumnWidth = 34
    ws.Columns("B").ColumnWidth = 60
    Set r = ws.Range("A6:A7")
    With ws.Buttons.Add(r.Left, r.Top, r.Width, r.Height)
        .Caption = "Actualizar"
        .OnAction = "Actualizar"
    End With
    Set r = ws.Range("B6:B7")
    With ws.Buttons.Add(r.Left + 12, r.Top, 180, r.Height)
        .Caption = "Abrir los libros"
        .OnAction = "AbrirLibros"
    End With
End Sub
