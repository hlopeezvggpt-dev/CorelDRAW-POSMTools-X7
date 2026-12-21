Attribute VB_Name = "POSMTools"
Option Explicit

' Native Windows modal dialog: no separate UserForm or FRX file required.
Private Declare PtrSafe Function POSMDialogBox Lib "user32" Alias "DialogBoxIndirectParamW" (ByVal instance As LongPtr, ByVal templatePtr As LongPtr, ByVal owner As LongPtr, ByVal callback As LongPtr, ByVal initParam As LongPtr) As LongPtr
Private Declare PtrSafe Function POSMGetModule Lib "kernel32" Alias "GetModuleHandleW" (ByVal moduleName As LongPtr) As LongPtr
Private Declare PtrSafe Function POSMGetActiveWindow Lib "user32" Alias "GetActiveWindow" () As LongPtr
Private Declare PtrSafe Function POSMEndDialog Lib "user32" Alias "EndDialog" (ByVal hwnd As LongPtr, ByVal result As LongPtr) As Long
Private Declare PtrSafe Function POSMCheckRadio Lib "user32" Alias "CheckRadioButton" (ByVal hwnd As LongPtr, ByVal firstId As Long, ByVal lastId As Long, ByVal checkedId As Long) As Long
Private Declare PtrSafe Function POSMCheckButton Lib "user32" Alias "CheckDlgButton" (ByVal hwnd As LongPtr, ByVal controlId As Long, ByVal state As Long) As Long
Private Declare PtrSafe Function POSMIsChecked Lib "user32" Alias "IsDlgButtonChecked" (ByVal hwnd As LongPtr, ByVal controlId As Long) As Long
Private Declare PtrSafe Function POSMGetItem Lib "user32" Alias "GetDlgItem" (ByVal hwnd As LongPtr, ByVal controlId As Long) As LongPtr
Private Declare PtrSafe Function POSMEnableWindow Lib "user32" Alias "EnableWindow" (ByVal hwnd As LongPtr, ByVal enable As Long) As Long
Private Declare PtrSafe Function POSMSendMessage Lib "user32" Alias "SendMessageW" (ByVal hwnd As LongPtr, ByVal message As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private Const POSM_WITH_GAPS As Long = 102
Private Const POSM_NO_GAPS As Long = 101
Private Const POSM_UNGROUP As Long = 103
Private Const POSM_COEFFICIENT As Long = 106
Private Const POSM_STOCK_FORMAT As Long = 107
Private Const CB_ADDSTRING As Long = &H143
Private Const CB_GETCURSEL As Long = &H147
Private Const CB_SETCURSEL As Long = &H14E
Private posmDialogNoGaps As Boolean
Private posmDialogUngroup As Boolean
Private posmDialogAllowUngroup As Boolean
Private posmDialogCoefficient As Boolean
Private posmDialogStockFormats As Variant
Private posmDialogFormatIndex As Long


Private Type StockPlan
    N As Double
    Bands As Long
    OtherBands As Long
    Columns As Boolean
    Swapped As Boolean
End Type

Public Sub RotateLeft90()
    If Documents.Count = 0 Then Exit Sub
    If ActiveSelectionRange.Count = 0 Then Exit Sub
    ActiveSelectionRange.Rotate 90
End Sub

Public Sub RotateRight90()
    If Documents.Count = 0 Then Exit Sub
    If ActiveSelectionRange.Count = 0 Then Exit Sub
    ActiveSelectionRange.Rotate -90
End Sub

Public Sub ResizeAndCenterSheet()
    Dim doc As Document
    Dim sr As ShapeRange
    Dim parts As New ShapeRange
    Dim sheet As Shape, s As Shape, txt As Shape
    Dim W As Double, H As Double
    Dim margin As Double
    Dim isPrint As Boolean
    Dim minX As Double, maxX As Double
    Dim minY As Double, maxY As Double
    Dim dx As Double, dy As Double
    Dim oldUnit As Long
    Dim undoStarted As Boolean
    Dim errorText As String

    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    Set sr = ActiveSelectionRange
    If sr.Count < 2 Then
        MsgBox "Выделите лист и детали."
        Exit Sub
    End If

    oldUnit = doc.Unit
    On Error GoTo ErrorHandler
    doc.Unit = cdrMillimeter

    Set sheet = sr(1)
    For Each s In sr
        If s.LeftX < sheet.LeftX Then Set sheet = s
    Next s

    Select Case sheet.Type
        Case cdrRectangleShape
            margin = 10
        Case cdrSymbolShape
            margin = 15
            isPrint = True
        Case Else
            MsgBox "Слева должен быть прямоугольник или символ листа печати."
            GoTo CleanUp
    End Select

    For Each s In sr
        If Not (s Is sheet) Then parts.Add s
    Next s

    minX = parts(1).LeftX
    maxX = parts(1).RightX
    minY = parts(1).BottomY
    maxY = parts(1).TopY
    For Each s In parts
        If s.LeftX < minX Then minX = s.LeftX
        If s.RightX > maxX Then maxX = s.RightX
        If s.BottomY < minY Then minY = s.BottomY
        If s.TopY > maxY Then maxY = s.TopY
    Next s

    If sheet.RightX > minX Then
        MsgBox "Поместите лист слева от всех деталей."
        GoTo CleanUp
    End If

    W = -Int(-((maxX - minX + 2 * margin) / 5)) * 5
    H = -Int(-((maxY - minY + 2 * margin) / 5)) * 5

    doc.BeginCommandGroup "POSM: формат и размещение"
    undoStarted = True
    doc.ClearSelection
    sheet.SetSize W, H

    If Abs(sheet.SizeWidth - W) > 0.001 Or _
       Abs(sheet.SizeHeight - H) > 0.001 Then
        Err.Raise vbObjectError + 701, "ResizeAndCenterSheet", _
            "Не удалось установить заданный размер листа."
    End If

    If isPrint Then
        dx = sheet.LeftX + margin - minX
        dy = sheet.TopY - margin - maxY
    Else
        dx = sheet.CenterX - (minX + maxX) / 2
        dy = sheet.CenterY - (minY + maxY) / 2
    End If
    For Each s In parts
        s.Move dx, dy
    Next s

    Set txt = sheet.Layer.CreateArtisticText( _
        sheet.CenterX, sheet.CenterY, "1")
    txt.Text.Story.Font = "Arial"
    txt.Text.Story.Size = 500
    txt.Move sheet.CenterX - txt.CenterX, _
             sheet.CenterY - txt.CenterY
    txt.OrderToFront

    doc.EndCommandGroup
    undoStarted = False
CleanUp:
    doc.Unit = oldUnit
    Exit Sub
ErrorHandler:
    errorText = Err.Description
    On Error Resume Next
    If undoStarted Then doc.EndCommandGroup
    doc.Unit = oldUnit
    MsgBox errorText & vbCrLf & "Если объекты изменились, нажмите Ctrl+Z."
End Sub



' ALT+T: standard stock formats, rectangular bounding boxes, no gaps.


Public Sub WriteSheetArea()
    Dim doc As Document, sr As ShapeRange, sheet As Shape, txt As Shape
    Dim oldUnit As Long, changedUnit As Boolean, opened As Boolean
    Dim w As Double, h As Double, labelText As String, msg As String
    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    Set sr = ActiveSelectionRange
    If sr.Count <> 1 Then
        MsgBox "Выделите один лист.", vbExclamation, "POSM: площадь листа"
        Exit Sub
    End If
    On Error GoTo Failed
    Set sheet = sr(1)
    If sheet.Type = cdrTextShape Then Err.Raise 5, , "Выделите лист, а не текст."
    oldUnit = doc.Unit
    doc.Unit = cdrMillimeter
    changedUnit = True
    w = sheet.SizeWidth: h = sheet.SizeHeight
    If w <= 0 Or h <= 0 Then Err.Raise 5, , "Некорректный размер листа."
    labelText = Replace(Format(w * h / 1000000#, "0.000###"), ".", ",") & " м" & ChrW(178)
    doc.BeginCommandGroup "POSM: площадь листа": opened = True
    Set txt = sheet.Layer.CreateArtisticText(sheet.CenterX, sheet.CenterY, labelText)
    txt.Text.Story.Font = "Arial"
    txt.Text.Story.Size = 500
    txt.Move sheet.CenterX - txt.CenterX, sheet.CenterY - txt.CenterY
    txt.OrderToFront
    doc.EndCommandGroup: opened = False
Finish:
    If changedUnit Then doc.Unit = oldUnit
    Exit Sub
Failed:
    msg = Err.Description
    On Error Resume Next
    If opened Then doc.EndCommandGroup
    If changedUnit Then doc.Unit = oldUnit
    MsgBox msg & vbCrLf & "Если чертеж изменился, нажмите Ctrl+Z.", vbExclamation, "POSM: площадь листа"
End Sub

Public Sub OptimizeStockSheet()
    Dim doc As Document, sr As ShapeRange, s As Shape
    Dim sheet As Shape, part As Shape, materialText As Shape, cp As Shape
    Dim groupCopies() As Shape, copyCount As Long
    Dim formats As Variant, layoutFormats As Variant, formatIndex As Long
    Dim best As StockPlan, economy As StockPlan, recommended As StockPlan, overallEconomy As StockPlan
    Dim pw As Double, ph As Double
    Dim bw As Double, bh As Double, bestWaste As Double
    Dim ew As Double, eh As Double, economyWaste As Double, economyMargin As Double, economyGap As Double
    Dim rw As Double, rh As Double, recommendedWaste As Double
    Dim ow As Double, oh As Double, overallWaste As Double, overallMargin As Double, overallGap As Double
    Dim comparison As String, allFormatsReport As String
    Dim decision As Long, summary As String, details As String
    Dim margin As Double, gap As Double
    Dim rectangular As Boolean, splitAfter As Boolean, autoSplit As Boolean
    Dim calculateCoefficient As Boolean, requiredQty As Double, coefficientText As String, qtyError As String
    Dim coefficientLabel As Shape
    Dim report As String, title As String
    Dim i As Long, j As Long, k As Long, oldUnit As Long
    Dim x As Double, y As Double, dw As Double, dh As Double, offset As Double
    Dim along As Long, bands As Long, rotated As Boolean, first As Boolean
    Dim opened As Boolean, changedUnit As Boolean, msg As String
    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    Set sr = ActiveSelectionRange
    If sr.Count <> 3 Then
        MsgBox "Выделите ровно 3 объекта: лист, деталь (или группу) и текст материала."
        Exit Sub
    End If
    On Error GoTo Failed
    oldUnit = doc.Unit
    doc.Unit = cdrMillimeter
    changedUnit = True
    For Each s In sr
        If s.Type = cdrTextShape Then
            If Not materialText Is Nothing Then Err.Raise 5, , "Выделите только один текст с названием материала."
            Set materialText = s
        Else
            If sheet Is Nothing Then
                Set sheet = s
            ElseIf s.LeftX < sheet.LeftX Then
                Set part = sheet
                Set sheet = s
            Else
                Set part = s
            End If
        End If
    Next s
    If materialText Is Nothing Or sheet Is Nothing Or part Is Nothing Then Err.Raise 5, , "Не выбран лист, деталь или текст материала."
    If sheet.Type <> cdrRectangleShape Then Err.Raise 5, , "Левый объект должен быть прямоугольником листа материала."
    If sheet.RightX > part.LeftX Then Err.Raise 5, , "Поместите лист полностью слева от детали."
    Dim noStandard As Boolean
    formats = StockFormats(materialText.Text.Story.Text, noStandard)
    If noStandard Then Err.Raise 5, , "У этого материала нет стандартного формата листа."
    If IsEmpty(formats) Then Err.Raise 5, , "Материал не найден в справочнике. Проверьте наименование."
    pw = part.SizeWidth: ph = part.SizeHeight
    If pw <= 0 Or ph <= 0 Then Err.Raise 5, , "Недопустимые размеры детали."
    If pw < 0.1 Or ph < 0.1 Then Err.Raise 5, , "Деталь слишком мала (минимум 0,1 мм)."
    ClassifyStockPart part, rectangular, autoSplit
    splitAfter = False
SelectLayoutOptions:
    If Not ShowStockOptions(rectangular, splitAfter, part.Type = cdrGroupShape, calculateCoefficient, formats, formatIndex) Then GoTo Finish
    If calculateCoefficient Then
        If Not ReadStockQuantity(part, requiredQty, qtyError) Then
            MsgBox qtyError & vbCrLf & "Проверьте маркировку детали или снимите галочку коэффициента.", vbExclamation, "POSM: коэффициент"
            GoTo SelectLayoutOptions
        End If
    End If
    margin = 0: gap = 0: best.N = 0
    If Not rectangular Then margin = 10: gap = 20
    layoutFormats = formats
    comparison = ""
    If formatIndex > 0 Then
        layoutFormats = Array(formats(LBound(formats) + formatIndex - 1))
        CalculateStockLayout formats, pw, ph, margin, gap, recommended, rw, rh, recommendedWaste, allFormatsReport
        If recommended.N > 0 Then
            comparison = "Минимальный отход по всем форматам в выбранном режиме: " & _
                StockLayoutSummary(rw, rh, recommended.N, recommendedWaste) & vbCrLf
        End If
        If Not rectangular Then
            FindReducedStockLayout formats, pw, ph, recommendedWaste, overallEconomy, ow, oh, overallWaste, overallMargin, overallGap
            If overallEconomy.N > 0 Then
                comparison = comparison & "Минимум с уменьшенными отступами (" & overallMargin & " / " & overallGap & " мм): " & _
                    StockLayoutSummary(ow, oh, overallEconomy.N, overallWaste) & vbCrLf
            End If
        End If
    End If
    CalculateStockLayout layoutFormats, pw, ph, margin, gap, best, bw, bh, bestWaste, report
    If Not rectangular Then
        FindReducedStockLayout layoutFormats, pw, ph, bestWaste, economy, ew, eh, economyWaste, economyMargin, economyGap
        If economy.N > 0 Then
            summary = "Стандарт: поля 10 мм, зазор 20 мм." & vbCrLf
            If best.N > 0 Then
                summary = summary & StockLayoutSummary(bw, bh, best.N, bestWaste) & vbCrLf & vbCrLf & _
                    "Найдена более выгодная раскладка. Хотите посмотреть экономию?"
                decision = ShowStockDecision("POSM: стандартная раскладка", summary, "Стандарт", "Посмотреть экономию")
                If decision = 0 Then GoTo Finish
            Else
                decision = 2
            End If
            If decision = 2 Then
                details = "Стандарт: поля 10 мм, зазор 20 мм." & vbCrLf
                If best.N > 0 Then
                    details = details & StockLayoutSummary(bw, bh, best.N, bestWaste) & vbCrLf
                Else
                    details = details & "Деталь не помещается." & vbCrLf
                End If
                details = details & vbCrLf & "Экономичный вариант: поля " & Format(economyMargin, "0") & _
                    " мм, зазор " & Format(economyGap, "0") & " мм." & vbCrLf & _
                    StockLayoutSummary(ew, eh, economy.N, economyWaste) & vbCrLf
                If best.N > 0 Then
                    details = details & "Снижение отхода: " & Format(bestWaste - economyWaste, "0.00") & " п.п."
                    decision = ShowStockDecision("POSM: экономия материала", details, "Экономичный", "Стандарт")
                Else
                    decision = ShowStockDecision("POSM: экономия материала", details, "Экономичный", "Параметры")
                End If
                If decision = 0 Then GoTo Finish
                If decision = 1 Then
                    margin = economyMargin: gap = economyGap
                    CalculateStockLayout layoutFormats, pw, ph, margin, gap, best, bw, bh, bestWaste, report
                ElseIf best.N = 0 Then
                    GoTo SelectLayoutOptions
                End If
            End If
        End If
    End If
    If best.N = 0 Then
        If formatIndex > 0 Then
            MsgBox report & vbCrLf & "Деталь не помещается на выбранный лист." & vbCrLf & comparison & _
                "Выберите другой формат или измените отступы.", vbExclamation, "POSM: подбор формата материала"
        Else
            MsgBox report & vbCrLf & "Ни один формат не подходит. Можно изменить параметры раскладки."
        End If
        GoTo SelectLayoutOptions
    End If
    If formatIndex > 0 Then
        report = report & vbCrLf & "Выбранный формат: " & StockLayoutSummary(bw, bh, best.N, bestWaste) & vbCrLf & comparison
    Else
        report = report & vbCrLf & "Рекомендуемый формат: " & StockLayoutSummary(bw, bh, best.N, bestWaste) & vbCrLf
    End If
    report = report & "Отход по габаритам." & vbCrLf
    If gap > 0 Then
        report = report & "Поля от " & Format(margin, "0") & " мм, зазор от " & Format(gap, "0") & " мм." & vbCrLf
    Else
        report = report & "Без отступов и зазоров." & vbCrLf
    End If
    If splitAfter Then
        report = report & "Разгруппировка после раскладки: да." & vbCrLf
    Else
        report = report & "Разгруппировка после раскладки: нет." & vbCrLf
    End If
    If calculateCoefficient Then
        coefficientText = FormatStockCoefficient(requiredQty, best.N)
        report = report & "Коэффициент: " & Format(requiredQty, "0") & " / " & Format(best.N, "0") & " = " & coefficientText & vbCrLf
    End If
    If best.N > 2000 Then
        MsgBox report & "Раскладка не создана: более 2000 копий."
        GoTo Finish
    End If
    If MsgBox(report & vbCrLf & "Применить раскладку?", vbOKCancel + vbQuestion, "POSM: подбор формата материала") <> vbOK Then GoTo Finish
    If splitAfter Then ReDim groupCopies(1 To CLng(best.N))
    doc.BeginCommandGroup "POSM: раскладка деталей": opened = True
    doc.ClearSelection
    sheet.SetSize bw, bh
    If Abs(sheet.SizeWidth - bw) > 0.001 Or Abs(sheet.SizeHeight - bh) > 0.001 Then Err.Raise 5, , "Размер листа не соответствует расчетному."
    ' Keep the original untouched until all duplicates have been created.
    offset = 0: first = True
    For k = 0 To 1
        rotated = best.Swapped
        If k = 1 Then rotated = Not rotated
        If rotated Then dw = ph: dh = pw Else dw = pw: dh = ph
        If k = 0 Then bands = best.Bands Else bands = best.OtherBands
        If best.Columns Then along = Int((bh - 2 * margin + gap) / (dh + gap)) Else along = Int((bw - 2 * margin + gap) / (dw + gap))
        For i = 1 To bands
            For j = 0 To along - 1
                If best.Columns Then
                    x = sheet.LeftX + margin + offset: y = sheet.TopY - margin - j * (dh + gap)
                Else
                    x = sheet.LeftX + margin + j * (dw + gap): y = sheet.TopY - margin - offset
                End If
                Set cp = part.Duplicate(0, 0)
                If rotated Then cp.Rotate 90
                cp.Move x - cp.LeftX, y - cp.TopY
                If Abs(cp.SizeWidth - dw) > 0.001 Or Abs(cp.SizeHeight - dh) > 0.001 Then Err.Raise 5, , "Размер детали изменился. Отмените раскладку."
                cp.OrderToFront
                If splitAfter Then
                    copyCount = copyCount + 1
                    Set groupCopies(copyCount) = cp
                End If
            Next j
            If best.Columns Then offset = offset + dw + gap Else offset = offset + dh + gap
        Next i
    Next k
    ' Ungroup layout copies only after every group is positioned.
    If splitAfter Then
        For i = 1 To copyCount
            groupCopies(i).Ungroup
        Next i
    End If
    If calculateCoefficient Then
        Set coefficientLabel = sheet.Layer.CreateArtisticText(sheet.CenterX, sheet.CenterY, coefficientText)
        coefficientLabel.Text.Story.Font = "Arial"
        coefficientLabel.Text.Story.Size = 500
        coefficientLabel.Move sheet.CenterX - coefficientLabel.CenterX, sheet.CenterY - coefficientLabel.CenterY
        coefficientLabel.OrderToFront
    End If
    ' Replace the source by its layout copies; materialText remains intact.
    part.Delete
    doc.EndCommandGroup: opened = False
Finish:
    If changedUnit Then doc.Unit = oldUnit
    Exit Sub
Failed:
    msg = Err.Description
    On Error Resume Next
    If opened Then doc.EndCommandGroup
    If changedUnit Then doc.Unit = oldUnit
    MsgBox msg & vbCrLf & "Если чертеж изменился, нажмите Ctrl+Z."
End Sub

Private Function FormatStockCoefficient(ByVal requiredQty As Double, ByVal copies As Double) As String
    FormatStockCoefficient = Replace(Format(requiredQty / copies, "0.000"), ".", ",")
End Function

Private Function ReadStockQuantity(ByVal part As Shape, ByRef qty As Double, ByRef problem As String) As Boolean
    Dim matcher As Object, matchesFound As Long
    On Error GoTo ReadFailed
    Set matcher = CreateObject("VBScript.RegExp")
    matcher.Global = True
    matcher.Pattern = "[0-9]+\s*\(\s*([0-9]+)\s*\)"
    qty = 0: problem = ""
    CollectStockQuantity part, matcher, qty, matchesFound
    If matchesFound = 0 Then
        problem = "В детали не найден редактируемый текст с маркировкой вида 7(5)."
    ElseIf matchesFound > 1 Then
        problem = "В выбранной детали или группе найдено несколько маркировок. Для одного коэффициента нужна одна маркировка."
    ElseIf qty <= 0 Then
        problem = "Количество деталей в скобках должно быть больше нуля."
    Else
        ReadStockQuantity = True
    End If
    Exit Function
ReadFailed:
    problem = "Не удалось прочитать количество из маркировки детали."
End Function

Private Sub CollectStockQuantity(ByVal part As Shape, ByVal matcher As Object, ByRef qty As Double, ByRef matchesFound As Long)
    Dim child As Shape, matches As Object, item As Object
    If part.Type = cdrGroupShape Then
        For Each child In part.Shapes
            CollectStockQuantity child, matcher, qty, matchesFound
        Next child
    ElseIf part.Type = cdrTextShape Then
        Set matches = matcher.Execute(part.Text.Story.Text)
        For Each item In matches
            matchesFound = matchesFound + 1
            If matchesFound = 1 Then qty = CDbl(item.SubMatches(0))
        Next item
    End If
End Sub
Private Function StockLayoutSummary(ByVal w As Double, ByVal h As Double, ByVal n As Double, ByVal waste As Double) As String
    StockLayoutSummary = Format(w, "0") & " x " & Format(h, "0") & " мм; " & Format(n, "0") & _
        " шт.; отход " & Format(waste, "0.00") & "%."
End Function

Private Sub CalculateStockLayout(ByVal formats As Variant, ByVal pw As Double, ByVal ph As Double, ByVal margin As Double, ByVal gap As Double, ByRef best As StockPlan, ByRef bw As Double, ByRef bh As Double, ByRef bestWaste As Double, ByRef report As String)
    Dim f As Variant, dims As Variant, plan As StockPlan
    Dim fw As Double, fh As Double, usableW As Double, usableH As Double, waste As Double
    best.N = 0: bw = 0: bh = 0: bestWaste = 101
    report = "Деталь: " & Format(pw, "0.###") & " x " & Format(ph, "0.###") & " мм" & vbCrLf & vbCrLf
    If gap > 0 Then
        report = report & "Поля " & margin & " мм, зазор " & gap & " мм." & vbCrLf & _
            "Расчетная ячейка: " & Format(pw + gap, "0.###") & " x " & Format(ph + gap, "0.###") & " мм" & vbCrLf & vbCrLf
    End If
    For Each f In formats
        dims = Split(CStr(f), "x")
        fw = CDbl(dims(0)): fh = CDbl(dims(1))
        usableW = fw - 2 * margin + gap: usableH = fh - 2 * margin + gap
        plan.N = 0
        If usableW > 0 And usableH > 0 Then FindStockPlan usableW, usableH, pw + gap, ph + gap, plan
        waste = 100 * (1 - plan.N * pw * ph / (fw * fh))
        report = report & f & " мм: " & Format(plan.N, "0") & " шт.; отход " & Format(waste, "0.00") & "%" & vbCrLf
        If plan.N > 0 Then
            If waste < bestWaste - 0.000000001 Or (Abs(waste - bestWaste) <= 0.000000001 And plan.N > best.N) Then
                CopyStockPlan best, plan
                bw = fw: bh = fh: bestWaste = waste
            End If
        End If
    Next f
End Sub

Private Sub CopyStockPlan(ByRef target As StockPlan, ByRef source As StockPlan)
    target.N = source.N: target.Bands = source.Bands: target.OtherBands = source.OtherBands
    target.Columns = source.Columns: target.Swapped = source.Swapped
End Sub

Private Sub FindReducedStockLayout(ByVal formats As Variant, ByVal pw As Double, ByVal ph As Double, ByVal standardWaste As Double, ByRef best As StockPlan, ByRef bw As Double, ByRef bh As Double, ByRef bestWaste As Double, ByRef bestMargin As Double, ByRef bestGap As Double)
    Dim m As Long, g As Long, candidate As StockPlan
    Dim cw As Double, ch As Double, waste As Double, report As String
    best.N = 0: bestWaste = standardWaste
    ' Try the largest margins/gaps first; retain them when economics are identical.
    For m = 10 To 7 Step -1
        For g = 20 To 15 Step -1
            If m <> 10 Or g <> 20 Then
                CalculateStockLayout formats, pw, ph, CDbl(m), CDbl(g), candidate, cw, ch, waste, report
                If candidate.N > 0 And waste < standardWaste - 0.000000001 Then
                    If best.N = 0 Or waste < bestWaste - 0.000000001 Or _
                        (Abs(waste - bestWaste) <= 0.000000001 And candidate.N > best.N) Then
                        CopyStockPlan best, candidate
                        bw = cw: bh = ch: bestWaste = waste: bestMargin = m: bestGap = g
                    End If
                End If
            End If
        Next g
    Next m
End Sub

Private Function ShowStockDecision(ByVal caption As String, ByVal description As String, ByVal firstLabel As String, ByVal secondLabel As String) As Long
    Dim data(0 To 8191) As Byte, p As Long, result As LongPtr
    POSMWriteDWord data, p, &H80C808C0
    POSMWriteDWord data, p, 0
    POSMWriteWord data, p, 4
    POSMWriteWord data, p, 0
    POSMWriteWord data, p, 0
    POSMWriteWord data, p, 300
    POSMWriteWord data, p, 124
    POSMWriteWord data, p, 0
    POSMWriteWord data, p, 0
    POSMWriteText data, p, caption
    POSMWriteWord data, p, 9
    POSMWriteText data, p, "Segoe UI"
    POSMAddControl data, p, &H50000000, 10, 8, 280, 86, 104, &H82, description
    POSMAddControl data, p, &H50030001, 10, 100, 88, 16, 1, &H80, firstLabel
    POSMAddControl data, p, &H50010000, 103, 100, 118, 16, 105, &H80, secondLabel
    POSMAddControl data, p, &H50010000, 226, 100, 64, 16, 2, &H80, "Отмена"
    result = POSMDialogBox(POSMGetModule(0), VarPtr(data(0)), POSMGetActiveWindow(), AddressOf POSMStockDecisionProc, 0)
    If result = -1 Then Err.Raise 5, , "Не удалось открыть окно сравнения раскладки."
    ShowStockDecision = CLng(result)
End Function

Public Function POSMStockDecisionProc(ByVal hwnd As LongPtr, ByVal message As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim controlId As Long
    Select Case message
        Case &H110
            POSMStockDecisionProc = 1
        Case &H111
            controlId = CLng(wParam And &HFFFF&)
            If controlId = 1 Then
                POSMEndDialog hwnd, 1
                POSMStockDecisionProc = 1
            ElseIf controlId = 105 Then
                POSMEndDialog hwnd, 2
                POSMStockDecisionProc = 1
            ElseIf controlId = 2 Then
                POSMEndDialog hwnd, 0
                POSMStockDecisionProc = 1
            End If
        Case &H10
            POSMEndDialog hwnd, 0
            POSMStockDecisionProc = 1
    End Select
End Function
Private Function ShowStockOptions(ByRef noGaps As Boolean, ByRef ungroup As Boolean, ByVal allowUngroup As Boolean, ByRef calculateCoefficient As Boolean, ByVal formats As Variant, ByRef formatIndex As Long) As Boolean
    Dim data(0 To 4095) As Byte, p As Long, result As LongPtr
    posmDialogNoGaps = noGaps
    posmDialogAllowUngroup = allowUngroup
    posmDialogUngroup = ungroup And allowUngroup
    posmDialogCoefficient = calculateCoefficient
    posmDialogStockFormats = formats
    posmDialogFormatIndex = formatIndex

    ' DLGTEMPLATE: modal, centered, Unicode, font Segoe UI 9 pt.
    POSMWriteDWord data, p, &H80C808C0
    POSMWriteDWord data, p, 0
    POSMWriteWord data, p, 9
    POSMWriteWord data, p, 0
    POSMWriteWord data, p, 0
    POSMWriteWord data, p, 245
    POSMWriteWord data, p, 156
    POSMWriteWord data, p, 0
    POSMWriteWord data, p, 0
    POSMWriteText data, p, "POSM: параметры раскладки Alt+T"
    POSMWriteWord data, p, 9
    POSMWriteText data, p, "Segoe UI"

    POSMAddControl data, p, &H50000000, 10, 7, 225, 12, 108, &H82, "Стандартный формат листа"
    POSMAddControl data, p, &H50210203, 10, 20, 225, 72, POSM_STOCK_FORMAT, &H85, ""
    POSMAddControl data, p, &H50000000, 10, 39, 225, 12, 104, &H82, "Режим раскладки"
    POSMAddControl data, p, &H50030009, 10, 55, 225, 13, POSM_NO_GAPS, &H80, "Без отступов (0 / 0 мм)"
    POSMAddControl data, p, &H50000009, 10, 70, 225, 13, POSM_WITH_GAPS, &H80, "С отступами (края 10 мм, между копиями 20 мм)"
    POSMAddControl data, p, &H50030003, 10, 90, 225, 13, POSM_UNGROUP, &H80, "Разгруппировать после раскладки"
    POSMAddControl data, p, &H50030003, 10, 107, 225, 13, POSM_COEFFICIENT, &H80, "Рассчитать коэффициент"
    POSMAddControl data, p, &H50030001, 105, 133, 67, 15, 1, &H80, "Рассчитать"
    POSMAddControl data, p, &H50010000, 178, 133, 57, 15, 2, &H80, "Отмена"

    result = POSMDialogBox(POSMGetModule(0), VarPtr(data(0)), POSMGetActiveWindow(), AddressOf POSMStockDialogProc, 0)
    posmDialogStockFormats = Empty
    If result = -1 Then Err.Raise 5, , "Не удалось открыть окно параметров раскладки."
    If result = 1 Then
        noGaps = posmDialogNoGaps
        ungroup = posmDialogUngroup
        calculateCoefficient = posmDialogCoefficient
        formatIndex = posmDialogFormatIndex
        ShowStockOptions = True
    End If
End Function

Public Function POSMStockDialogProc(ByVal hwnd As LongPtr, ByVal message As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim checkedId As Long, controlId As Long, formatIndex As Long
    Dim combo As LongPtr, stockFormat As Variant, formatLabel As String
    Select Case message
        Case &H110 ' WM_INITDIALOG
            combo = POSMGetItem(hwnd, POSM_STOCK_FORMAT)
            formatLabel = "Автоматически (минимальный отход)"
            POSMSendMessage combo, CB_ADDSTRING, 0, StrPtr(formatLabel)
            For Each stockFormat In posmDialogStockFormats
                formatLabel = Replace(CStr(stockFormat), "x", " " & ChrW(215) & " ") & " мм"
                POSMSendMessage combo, CB_ADDSTRING, 0, StrPtr(formatLabel)
            Next stockFormat
            POSMSendMessage combo, CB_SETCURSEL, posmDialogFormatIndex, 0
            If posmDialogNoGaps Then checkedId = POSM_NO_GAPS Else checkedId = POSM_WITH_GAPS
            POSMCheckRadio hwnd, POSM_NO_GAPS, POSM_WITH_GAPS, checkedId
            If posmDialogUngroup Then POSMCheckButton hwnd, POSM_UNGROUP, 1
            If posmDialogCoefficient Then POSMCheckButton hwnd, POSM_COEFFICIENT, 1
            If Not posmDialogAllowUngroup Then POSMEnableWindow POSMGetItem(hwnd, POSM_UNGROUP), 0
            POSMStockDialogProc = 1
        Case &H111 ' WM_COMMAND
            controlId = CLng(wParam And &HFFFF&)
            If controlId = 1 Then
                formatIndex = CLng(POSMSendMessage(POSMGetItem(hwnd, POSM_STOCK_FORMAT), CB_GETCURSEL, 0, 0))
                If formatIndex < 0 Then Exit Function
                posmDialogFormatIndex = formatIndex
                posmDialogNoGaps = (POSMIsChecked(hwnd, POSM_NO_GAPS) = 1)
                posmDialogUngroup = posmDialogAllowUngroup And (POSMIsChecked(hwnd, POSM_UNGROUP) = 1)
                posmDialogCoefficient = (POSMIsChecked(hwnd, POSM_COEFFICIENT) = 1)
                POSMEndDialog hwnd, 1
                POSMStockDialogProc = 1
            ElseIf controlId = 2 Then
                POSMEndDialog hwnd, 0
                POSMStockDialogProc = 1
            End If
        Case &H10 ' WM_CLOSE
            POSMEndDialog hwnd, 0
            POSMStockDialogProc = 1
    End Select
End Function

Private Sub POSMWriteWord(ByRef data() As Byte, ByRef p As Long, ByVal v As Long)
    data(p) = v And &HFF&: p = p + 1
    data(p) = (v \ 256) And &HFF&: p = p + 1
End Sub

Private Sub POSMWriteDWord(ByRef data() As Byte, ByRef p As Long, ByVal v As Long)
    POSMWriteWord data, p, v And &HFFFF&
    POSMWriteWord data, p, ((v And &HFFFF0000) \ 65536) And &HFFFF&
End Sub

Private Sub POSMWriteText(ByRef data() As Byte, ByRef p As Long, ByVal value As String)
    Dim j As Long
    For j = 1 To Len(value)
        POSMWriteWord data, p, CLng(AscW(Mid$(value, j, 1))) And &HFFFF&
    Next j
    POSMWriteWord data, p, 0
End Sub

Private Sub POSMAddControl(ByRef data() As Byte, ByRef p As Long, ByVal style As Long, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal controlId As Long, ByVal classAtom As Long, ByVal caption As String)
    ' DLGITEMTEMPLATE starts on a DWORD boundary.
    p = (p + 3) And Not 3
    POSMWriteDWord data, p, style
    POSMWriteDWord data, p, 0
    POSMWriteWord data, p, x
    POSMWriteWord data, p, y
    POSMWriteWord data, p, w
    POSMWriteWord data, p, h
    POSMWriteWord data, p, controlId
    POSMWriteWord data, p, &HFFFF&
    POSMWriteWord data, p, classAtom
    POSMWriteText data, p, caption
    POSMWriteWord data, p, 0
End Sub
Private Sub ClassifyStockPart(ByVal part As Shape, ByRef rectangular As Boolean, ByRef splitAfter As Boolean)
    Dim outerFound As Boolean, closedCount As Long, objectCount As Long
    InspectStockShape part, part, outerFound, rectangular, closedCount, objectCount
    ' A single outer contour describes one part, even with labels, holes or internal lines.
    splitAfter = False
    If part.Type = cdrGroupShape And Not outerFound Then
        splitAfter = (closedCount > 1 Or (closedCount = 0 And objectCount > 1))
    End If
End Sub

Private Sub InspectStockShape(ByVal candidate As Shape, ByVal part As Shape, ByRef outerFound As Boolean, ByRef rectangular As Boolean, ByRef closedCount As Long, ByRef objectCount As Long)
    Dim child As Shape, crv As Curve, path As SubPath
    Dim boxX As Double, boxY As Double, bw As Double, bh As Double
    Const eps As Double = 0.1
    If candidate.Type = cdrGroupShape Then
        For Each child In candidate.Shapes
            InspectStockShape child, part, outerFound, rectangular, closedCount, objectCount
        Next child
        Exit Sub
    End If
    If candidate.Type = cdrTextShape Then Exit Sub
    objectCount = objectCount + 1
    ' DisplayCurve reads geometry without modifying the original. Unknown geometry is conservative.
    On Error GoTo NoGeometry
    If candidate.Type = cdrRectangleShape Then
        If SameStockBounds(candidate, part) Then
            outerFound = True
            If IsNativeStockRectangle(candidate) Then
                rectangular = True: closedCount = closedCount + 1: Exit Sub
            End If
        End If
    End If
    Set crv = candidate.DisplayCurve
    If crv Is Nothing Then Exit Sub
    For Each path In crv.SubPaths
        If path.Closed Then
            closedCount = closedCount + 1
            If path.GetBoundingBox(boxX, boxY, bw, bh) Then
                If Abs(bw - part.SizeWidth) <= eps And Abs(bh - part.SizeHeight) <= eps Then
                    If SameStockBounds(candidate, part) Then
                        outerFound = True
                        If IsStockRectPath(path, bw, bh) Then rectangular = True
                    End If
                End If
            End If
        End If
    Next path
NoGeometry:
End Sub

Private Function SameStockBounds(ByVal a As Shape, ByVal b As Shape) As Boolean
    Const eps As Double = 0.1
    SameStockBounds = Abs(a.LeftX - b.LeftX) <= eps And Abs(a.TopY - b.TopY) <= eps And _
        Abs(a.RightX - b.RightX) <= eps And Abs(a.BottomY - b.BottomY) <= eps
End Function

Private Function IsNativeStockRectangle(ByVal s As Shape) As Boolean
    Dim r As Rectangle, angle As Double
    On Error GoTo NotRectangle
    Set r = s.Rectangle
    If r.CornerUpperLeft <> 0 Or r.CornerUpperRight <> 0 Or r.CornerLowerLeft <> 0 Or r.CornerLowerRight <> 0 Then Exit Function
    angle = s.RotationAngle / 90
    If Abs(angle - Round(angle)) > 0.0001 Then Exit Function
    IsNativeStockRectangle = True
NotRectangle:
End Function

Private Function IsStockRectPath(ByVal path As SubPath, ByVal w As Double, ByVal h As Double) As Boolean
    Dim seg As Segment, ax As Double, ay As Double, bx As Double, endY As Double
    Dim ox As Double, oy As Double, sumArea As Double, firstSegment As Boolean
    Const eps As Double = 0.01
    If Not path.Closed Or path.Segments.Count < 4 Then Exit Function
    If w <= eps Or h <= eps Then Exit Function
    firstSegment = True
    For Each seg In path.Segments
        If seg.Type <> cdrLineSegment Then Exit Function
        ax = seg.StartNode.PositionX: ay = seg.StartNode.PositionY
        bx = seg.EndNode.PositionX: endY = seg.EndNode.PositionY
        If firstSegment Then ox = ax: oy = ay: firstSegment = False
        If Abs(bx - ax) > eps And Abs(endY - ay) > eps Then Exit Function
        sumArea = sumArea + (ax - ox) * (endY - oy) - (bx - ox) * (ay - oy)
    Next seg
    ' Calculate the area directly from nodes in document units, not from the Curve.Area API.
    If Abs(Abs(sumArea) / 2 - w * h) > eps * (w + h) Then Exit Function
    IsStockRectPath = True
End Function
Private Sub FindStockPlan(ByVal w As Double, ByVal h As Double, ByVal a As Double, ByVal b As Double, ByRef p As StockPlan)
    Dim axis As Long, flip As Long, i As Long, j As Long
    Dim span As Double, cross As Double, d1 As Double, d2 As Double
    Dim q1 As Double, q2 As Double, n As Double
    p.N = 0: p.Bands = 0: p.OtherBands = 0
    For axis = 0 To 1
        If axis = 0 Then span = h: cross = w Else span = w: cross = h
        For flip = 0 To 1
            If (axis = 0 And flip = 0) Or (axis = 1 And flip = 1) Then
                d1 = b: d2 = a
            Else
                d1 = a: d2 = b
            End If
            q1 = Int(cross / d2): q2 = Int(cross / d1)
            For i = 0 To Int(span / d1)
                j = Int((span - i * d1) / d2)
                If j < 0 Then j = 0
                n = i * q1 + j * q2
                If n > p.N Then
                    p.N = n: p.Bands = i: p.OtherBands = j
                    p.Columns = (axis = 1): p.Swapped = (flip = 1)
                End If
            Next i
        Next flip
    Next axis
End Sub

Private Function StockFormats(ByVal raw As String, ByRef noStandard As Boolean) As Variant
    Dim t As String
    t = LCase$(raw)
    t = Replace(t, ",", ".")
    t = Replace(t, " ", "")
    t = Replace(t, ChrW(160), "")
    t = Replace(t, vbTab, "")
    t = Replace(t, "мм", "")
    If Left$(t, 3) = "pet" Or Left$(t, 3) = "пет" Then t = "пэт" & Mid$(t, 4)
    noStandard = False
    Select Case t
        Case "гкт231.3цбур/бур": noStandard = True
        Case "гкт241.3цбур/бур": noStandard = True
        Case "гкт231.3цбел/бур": noStandard = True
        Case "гкт241.3цбел/бур": noStandard = True
        Case "мгкт11бур/бур": noStandard = True
        Case "мгкт11бел/бур": noStandard = True
        Case "мгкт11бел/бел": noStandard = True
        Case "гк5-слойкап321.5цбур/бур": noStandard = True
        Case "гк5-слойкап331.5цбур/бур": noStandard = True
        Case "гк5-слойкап321.5цбел/бур": noStandard = True
        Case "гк5-слойкап331.5цбел/бур": noStandard = True
        Case "гк2-слойкабур/бур": noStandard = True
        Case "гк2-слойкабел/бур": noStandard = True
        Case "мгк2-слойкабур/бур": noStandard = True
        Case "мгк2-слойкабел/бур": noStandard = True
        Case "пивнойкартон1.5бел/бел": noStandard = True
        Case "пивнойкартон2бел/бел": noStandard = True
        Case "каппа1.5сер/сер", "каппа1.5": noStandard = True
        Case "каппа2сер/сер", "каппа2": StockFormats = Array("700x1000", "920x1050", "1000x1200")
        Case "каппа3сер/сер", "каппа3": StockFormats = Array("700x1000", "920x1050")
        Case "сураж1.5сер/сер", "сураж1.5": StockFormats = Array("700x1000", "920x1050")
        Case "сураж2сер/сер", "сураж2", "сураж2.0сер/сер", "сураж2.0": StockFormats = Array("700x1000", "920x1050", "1000x1200")
        Case "сураж3сер/сер", "сураж3", "сураж3.0сер/сер", "сураж3.0": StockFormats = Array("700x1000", "920x1050")
        Case "сураж2бел/сер", "сураж2.0бел/сер": StockFormats = Array("700x1000", "920x1050")
        Case "сураж1.5бел/сер": StockFormats = Array("700x1000", "920x1050")
        Case "мелованнаябумага200galeryart": noStandard = True
        Case "картон200": noStandard = True
        Case "картон230": noStandard = True
        Case "картон250": noStandard = True
        Case "картон270": noStandard = True
        Case "картон300": noStandard = True
        Case "картон350": noStandard = True
        Case "пэт0.3прозрачный", "пэт0.3": StockFormats = Array("800x1000", "595x780", "700x1000")
        Case "пэт0.4прозрачный", "пэт0.4": StockFormats = Array("700x1000")
        Case "пэт0.5прозрачный", "пэт0.5": StockFormats = Array("700x1000", "1250x2050")
        Case "пэт0.7прозрачный", "пэт0.7": StockFormats = Array("700x1000", "1250x2050")
        Case "пенокартон3", "пенокартон": StockFormats = Array("1000x1400", "3000x1400")
        Case "пенокартон5": StockFormats = Array("1000x1400", "3000x1400")
        Case "пенокартон10": StockFormats = Array("1000x1400", "3000x1400")
        Case "пвх1": StockFormats = Array("3050x2030")
        Case "пвх1.5": StockFormats = Array("3050x2030")
        Case "пвх2": StockFormats = Array("3050x2030")
        Case "пвх3": StockFormats = Array("3050x2030")
        Case "пвх4": StockFormats = Array("3050x2030")
        Case "пвх5": StockFormats = Array("3050x2030")
        Case "пвх6": StockFormats = Array("3050x2030")
        Case "пвх8": StockFormats = Array("3050x2030")
        Case "пвх10": StockFormats = Array("3050x2030")
        Case "пвх12": StockFormats = Array("3050x2030")
        Case "backlight200микрон": noStandard = True
        Case "самоклейкаraflacoat125г": noStandard = True
        Case "самоклейкаraflacoat250г": noStandard = True
        Case "смкоентарии": noStandard = True
        Case "картон275": noStandard = True
        Case "поликарбонат2": noStandard = True
        Case "гк5-слойкае+в33бур/бур": noStandard = True
        Case "гк5-слойкае+в33бур/бел": noStandard = True
        Case "мелованнаябумага250": noStandard = True
        Case "пвх0.5": noStandard = True
        Case "гкт241.3цбел/бел": noStandard = True
        Case "мдфилидсп16": noStandard = True
        Case "пэт0.25прозрачный", "пэт0.25": noStandard = True
        Case "гкт231.3цбел/бел": noStandard = True
        Case "гк5-кавебел/бел": noStandard = True
        Case "картон360г.мел/мел": noStandard = True
        Case "пэт0.2", "пэт0.2прозрачный": StockFormats = Array("595x760")
        Case "полистирол": StockFormats = Array("2000x3000")
    End Select
End Function

