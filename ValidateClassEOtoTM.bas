Option Private Module
Public Sub ValidateClassEOtoTM()
    ' Класс ЕО (_KLASSE) - Класс ТМ (_KLASSE_TM)
    Dim ws As Worksheet: Set ws = ActiveSheet

    ' Предупреждение пользователю
    Dim resp As VbMsgBoxResult
    resp = MsgBox( _
        "Перед запуском убедитесь, что столбец '_KLASSE_TM' заполнен " & _
        "значениями, выгруженными из системы по ТМ." & vbCrLf & vbCrLf & _
        "Продолжить проверку?", _
        vbExclamation + vbOKCancel, "Класс ЕО - Класс ТМ")
    If resp = vbCancel Then Exit Sub

    ' Поиск колонок
    Dim colClass As Long: colClass = FindHeaderColumn(ws, HEADER_CLASS, HEADER_ROW)
    Dim colClassTM As Long: colClassTM = FindHeaderColumn(ws, HEADER_CLASS_TM, HEADER_ROW)
    If colClass = 0 Or colClassTM = 0 Then
        MsgBox "Не найдены заголовки " & HEADER_CLASS & " и/или " & HEADER_CLASS_TM & _
               " в строке " & HEADER_ROW, vbCritical
        Exit Sub
    End If

    ' Путь к справочнику и его открытие
    Dim refPath As String: refPath = modRefPath.GetReferencePath()
    If LenB(refPath) = 0 Then Exit Sub

    Dim wbRef As Workbook, wsRef As Worksheet, openedHere As Boolean
    On Error GoTo FailOpen
    Set wbRef = OpenReferenceWorkbook(refPath, openedHere)

    On Error Resume Next
    Set wsRef = wbRef.Worksheets(REF_SHEET_EO_TM)
    On Error GoTo 0
    If wsRef Is Nothing Then
        MsgBox "Не найден лист справочника: '" & REF_SHEET_EO_TM & "'", vbCritical
        GoTo CleanExit
    End If

    Dim mapEoTm As Object
    Set mapEoTm = LoadEoToTmMap(wsRef)

    If openedHere Then wbRef.Close SaveChanges:=False

    ' Колонка результата
    Dim colResult As Long: colResult = NextEmptyColumn(ws, HEADER_ROW)
    ws.Cells(HEADER_ROW, colResult).Value = RESULT_HEADER_EO_TM

    ' Диапазон строк
    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, colClass).End(xlUp).Row

    ' Основной цикл
    Dim i As Long, eo As String, tm As String, msg As String, status As ValidateStatus
    Dim keyEO As String, keyTM As String

    FastMode True
    On Error GoTo CleanFail

    For i = HEADER_ROW + 1 To lastRow
        eo = Trim$(CStr(ws.Cells(i, colClass).Value2))
        tm = Trim$(CStr(ws.Cells(i, colClassTM).Value2))
        keyEO = UCase$(eo)
        keyTM = UCase$(tm)

        If LenB(eo) = 0 Or LenB(tm) = 0 Then
            status = vsClassError
            msg = "Пропущено: один из классов не заполнен (_KLASSE/_KLASSE_TM)"
        ElseIf Not mapEoTm.Exists(keyEO) Then
            status = vsNameNotFound
            msg = "Класс ЕО '" & eo & "' не найден в справочнике"
        ElseIf mapEoTm(keyEO).Exists(keyTM) Then
            status = vsOK
            msg = "Ошибок нет"
        Else
            status = vsClassError
            msg = "Несоответствие классов!" & vbCrLf & _
                  "Указан ЕО: " & eo & vbCrLf & _
                  "Указан ТМ: " & tm & vbCrLf & _
                  "Допустимые классы ТМ:" & vbCrLf & FormatAllowedTM(mapEoTm(keyEO))
        End If

        ws.Cells(i, colResult).Value = msg
        ' красим обе колонки данных с учётом приоритета
        PaintStatus ws, i, colClass, colResult, status
        PaintStatus ws, i, colClassTM, colResult, status
    Next i

    ' Автофильтр
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Rows(HEADER_ROW).AutoFilter

    FastMode False
    MsgBox "Проверка Класс ЕО - Класс ТМ завершена", vbInformation
    Exit Sub

FailOpen:
    MsgBox "Не удалось открыть справочник: " & Err.Description, vbCritical
    Exit Sub

CleanFail:
    FastMode False
    Err.Raise Err.Number, Err.Source, Err.Description

CleanExit:
    If openedHere Then On Error Resume Next: wbRef.Close SaveChanges:=False: On Error GoTo 0
End Sub
