Attribute VB_Name = "Podbor_sechenia"
Option Explicit
Const R0 As Long = 6
Const R1 As Long = 27

Private Sub Unprot()
    Dim s
    For Each s In Array("Линии", "Узлы", "Провода", "Параметры", "Расчёт")
        ThisWorkbook.Worksheets(s).Unprotect
    Next
End Sub

Private Sub Prot()
    Dim s
    For Each s In Array("Линии", "Узлы", "Провода", "Параметры", "Расчёт")
        ThisWorkbook.Worksheets(s).Protect
    Next
End Sub

Private Function LineOn(ws As Worksheet, r As Long) As Boolean
    LineOn = (ws.Cells(r, 2).Value = "да" And Val(ws.Cells(r, 14).Value) > 0)
End Function

' Подбор наименьшего провода для линий: по нагреву и, в режиме "все", по экономической плотности тока
Public Sub PodobratSechenia()
    Dim wl As Worksheet, wp As Worksheet, wwr As Worksheet
    Dim r As Long, k As Long, it As Long, nW As Long, changed As Boolean
    Dim lim As Double, fmin As Double, need As Double, allMode As Boolean, old As String, ok As Boolean
    Set wl = Worksheets("Линии"): Set wp = Worksheets("Параметры"): Set wwr = Worksheets("Провода")
    lim = wp.Range("B4").Value: fmin = wp.Range("B5").Value
    allMode = (LCase(Trim(wp.Range("B8").Value)) = "все")
    nW = wwr.Cells(wwr.Rows.Count, 1).End(xlUp).Row
    Unprot
    Application.ScreenUpdating = False
    For it = 1 To 6
        changed = False
        For r = R0 To R1
            If LineOn(wl, r) Then
                If allMode Or wl.Cells(r, 19).Value > lim Then
                    old = wl.Cells(r, 6).Value
                    ok = False
                    For k = 2 To nW
                        wl.Cells(r, 6).Value = wwr.Cells(k, 1).Value
                        Application.Calculate
                        need = fmin
                        If allMode Then If wl.Cells(r, 21).Value > need Then need = wl.Cells(r, 21).Value
                        If wl.Cells(r, 19).Value <= lim And wwr.Cells(k, 2).Value >= need Then ok = True: Exit For
                    Next k
                    If Not ok Then wl.Cells(r, 6).Value = wwr.Cells(nW, 1).Value
                    If wl.Cells(r, 6).Value <> old Then changed = True
                End If
            End If
        Next r
        Application.Calculate
        If Not changed Then Exit For
    Next it
    Application.ScreenUpdating = True
    Prot
    MsgBox "Подбор закончен. Итераций: " & it & ". Потери: " & wl.Range("T28").Value & " МВт", vbInformation
End Sub

' Перегруженным линиям ставится вторая цепь
Public Sub VtorayaCep()
    Dim wl As Worksheet, r As Long, n As Long, lim As Double
    Set wl = Worksheets("Линии"): lim = Worksheets("Параметры").Range("B4").Value
    Unprot
    Application.Calculate
    For r = R0 To R1
        If LineOn(wl, r) Then
            If wl.Cells(r, 19).Value > lim And wl.Cells(r, 8).Value = 1 Then wl.Cells(r, 8).Value = 2: n = n + 1
        End If
    Next r
    Application.Calculate
    Prot
    MsgBox "Вторая цепь добавлена на линиях: " & n, vbInformation
End Sub

' Запись текущего варианта на лист Варианты
Public Sub SohranitVariant()
    Dim wl As Worksheet, wv As Worksheet, r As Long, nr As Long, mx As Double, mxName As String, nOver As Long, s As String, d As String
    Set wl = Worksheets("Линии"): Set wv = Worksheets("Варианты")
    Application.Calculate
    d = InputBox("Описание варианта", "Сохранить вариант")
    For r = R0 To R1
        If LineOn(wl, r) Then
            If wl.Cells(r, 19).Value > mx Then mx = wl.Cells(r, 19).Value: mxName = wl.Cells(r, 3).Value
            If wl.Cells(r, 19).Value > Worksheets("Параметры").Range("B4").Value Then nOver = nOver + 1
            s = s & wl.Cells(r, 3).Value & ": " & wl.Cells(r, 6).Value & " x" & wl.Cells(r, 8).Value & "; "
        End If
    Next r
    nr = wv.Cells(wv.Rows.Count, 1).End(xlUp).Row + 1
    wv.Cells(nr, 1).Value = nr - 1
    wv.Cells(nr, 2).Value = d
    wv.Cells(nr, 3).Value = wl.Range("T28").Value
    wv.Cells(nr, 4).Value = mx
    wv.Cells(nr, 5).Value = mxName
    wv.Cells(nr, 6).Value = nOver
    wv.Cells(nr, 7).Value = s
    MsgBox "Вариант " & (nr - 1) & " сохранён", vbInformation
End Sub

' Возврат исходных проводов и цепей, новые линии отключаются
Public Sub SbrosIshodnoe()
    Dim wl As Worksheet, ws As Worksheet, r As Long
    Set wl = Worksheets("Линии"): Set ws = Worksheets("Исходные")
    Unprot
    For r = R0 To R1
        If Len(ws.Cells(r - R0 + 1, 1).Value) > 0 Then
            wl.Cells(r, 2).Value = "да"
            wl.Cells(r, 6).Value = ws.Cells(r - R0 + 1, 1).Value
            wl.Cells(r, 8).Value = ws.Cells(r - R0 + 1, 2).Value
        Else
            wl.Cells(r, 2).Value = "нет"
        End If
    Next r
    Application.Calculate
    Prot
End Sub
