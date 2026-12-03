Attribute VB_Name = "Module1"
Option Explicit

' A:E on "Спец_ТКП" is the generated five-column specification preview.
' F is a hidden group marker ("H" = section header, "I" = item) used when transferring formatting to Word.
' Source columns: C = description, D = article, F = unit, G = quantity.
' Prices, totals and works are deliberately not included in Appendix 3.
Public Sub ОбновитьСпецификациюТКП()
    Dim itemCount As Long
    On Error GoTo Failed
    Application.Calculate
    itemCount = СобратьСпецификацию()
    MsgBox "Лист 'Спец_ТКП' обновлен. Позиций: " & itemCount & ".", vbInformation
    Exit Sub
Failed:
    Dim errorText As String
    errorText = Err.Description
    On Error Resume Next
    ОчиститьПредпросмотр
    On Error GoTo 0
    MsgBox "Не удалось обновить спецификацию: " & errorText, vbExclamation
End Sub

Public Sub СформироватьТКП()
    Dim wd As Object, doc As Object, tbl As Object, specRange As Object
    Dim spec As Worksheet, info As Worksheet
    Dim templatePath As String, itemCount As Long, lastRow As Long
    Dim r As Long, col As Long
    Dim widths As Variant
    Dim isGroup As Boolean
    Dim number As String, subjectText As String, headers As Variant, errorText As String
    Dim createdWord As Boolean, specReady As Boolean

    On Error GoTo Failed

    Application.ScreenUpdating = False
    Application.Calculate
    itemCount = СобратьСпецификацию()
    ' From here on the preview holds a complete specification: a failure further
    ' down must not throw it away, or the user loses the data they were shown.
    specReady = True
    If itemCount = 0 Then
        Application.ScreenUpdating = True
        MsgBox "Нет позиций с количеством больше нуля. Заполните столбец G на листах оборудования, ЗИП или ПО.", vbExclamation
        Exit Sub
    End If

    If Len(ThisWorkbook.Path) = 0 Then
        Err.Raise vbObjectError + 1000, "СформироватьТКП", "Сначала сохраните генератор на диск."
    End If
    templatePath = НайтиШаблонТКП(ThisWorkbook.Path)
    If Len(templatePath) = 0 Then
        Err.Raise vbObjectError + 1001, "СформироватьТКП", _
                  "Шаблон ТКП не найден рядом с генератором: " & _
                  ThisWorkbook.Path & Application.PathSeparator & "ТКП_шаблон.dotx"
    End If

    On Error Resume Next
    Set wd = GetObject(, "Word.Application")
    On Error GoTo Failed
    If wd Is Nothing Then
        ' Only a Word instance this macro started is the macro's to shut down.
        Set wd = CreateObject("Word.Application")
        createdWord = True
    End If
    wd.Visible = True
    Set doc = wd.Documents.Add(templatePath)
    ПроверитьЗакладки doc

    Set info = НайтиЛист("Наценки-Скидки")
    If info Is Nothing Then
        Err.Raise vbObjectError + 1005, "СформироватьТКП", "Не найден лист 'Наценки-Скидки'."
    End If
    number = НомерПредложения(ЧистыйТекст(info.Range("C2").Value2))
    doc.Bookmarks("Num").Range.Text = number
    doc.Bookmarks("Customer").Range.Text = ЧистыйТекст(info.Range("C3").Value2)
    doc.Bookmarks("Object").Range.Text = ЧистыйТекст(info.Range("C4").Value2)
    subjectText = ЧистыйТекст(info.Range("C5").Value2)
    If doc.Bookmarks.Exists("Subject") And Len(subjectText) > 0 Then
        doc.Bookmarks("Subject").Range.Text = subjectText
    End If
    doc.Bookmarks("HeaderNum").Range.Text = number

    Set spec = НайтиЛист("Спец_ТКП")
    If spec Is Nothing Then
        Err.Raise vbObjectError + 1006, "СформироватьТКП", "Не найден лист 'Спец_ТКП'."
    End If
    lastRow = spec.Cells(spec.Rows.Count, "A").End(xlUp).Row
    Set specRange = doc.Bookmarks("Spec_Table").Range
    If specRange.Tables.Count > 0 Then
        Set tbl = specRange.Tables(1)
        Set specRange = tbl.Range
        tbl.Delete
    End If

    ' Two header rows followed by the already numbered preview rows.
    Set tbl = doc.Tables.Add(specRange, lastRow + 1, 5)
    headers = Array("№ п/п", "Наименование и техническая характеристика", _
                    "Артикул", "Ед. изм.", "Кол-во")
    For col = 1 To 5
        tbl.Cell(1, col).Range.Text = headers(col - 1)
        tbl.Cell(2, col).Range.Text = CStr(col)
    Next col

    For r = 2 To lastRow
        isGroup = (ЧистыйТекст(spec.Cells(r, "F").Value2) = "H")
        For col = 1 To 4
            tbl.Cell(r + 1, col).Range.Text = ЧистыйТекст(spec.Cells(r, col).Value2)
        Next col
        tbl.Cell(r + 1, 5).Range.Text = ТекстКоличества(spec.Cells(r, 5).Value2)
        tbl.Cell(r + 1, 1).Range.ParagraphFormat.Alignment = 1 ' wdAlignParagraphCenter
        tbl.Cell(r + 1, 4).Range.ParagraphFormat.Alignment = 1
        tbl.Cell(r + 1, 5).Range.ParagraphFormat.Alignment = 1
        If isGroup Then
            tbl.Rows(r + 1).Range.Font.Bold = True
            tbl.Rows(r + 1).Shading.BackgroundPatternColor = RGB(217, 217, 217) ' #D9D9D9
        End If
    Next r

    tbl.Borders.Enable = True
    tbl.Borders.InsideColor = RGB(191, 191, 191)  ' #BFBFBF
    tbl.Borders.OutsideColor = RGB(191, 191, 191) ' #BFBFBF
    tbl.Range.Font.Name = "Arial"
    tbl.Range.Font.Size = 12
    tbl.Range.Cells.VerticalAlignment = 1 ' wdCellAlignVerticalCenter
    ' Even spacing inside every cell and centred rows, as the Python engine
    ' writes them, so a document built by either engine looks the same.
    tbl.Rows.Alignment = 1 ' wdAlignRowCenter
    For r = 1 To tbl.Rows.Count
        tbl.Rows(r).Range.ParagraphFormat.SpaceBefore = 1
        tbl.Rows(r).Range.ParagraphFormat.SpaceAfter = 1
    Next r

    tbl.Rows(1).HeadingFormat = True
    tbl.Rows(2).HeadingFormat = True
    tbl.Rows(1).Range.Font.Bold = True
    tbl.Rows(2).Range.Font.Bold = True
    tbl.Rows(1).Range.Font.Color = RGB(255, 255, 255)
    tbl.Rows(2).Range.Font.Color = RGB(255, 255, 255)
    tbl.Rows(1).Shading.BackgroundPatternColor = RGB(192, 0, 0) ' #C00000
    tbl.Rows(2).Shading.BackgroundPatternColor = RGB(192, 0, 0) ' #C00000
    tbl.Rows(1).Range.ParagraphFormat.Alignment = 1 ' wdAlignParagraphCenter
    tbl.Rows(2).Range.ParagraphFormat.Alignment = 1 ' wdAlignParagraphCenter
    widths = Array(7.18, 54.78, 20.18, 10.1, 7.76)
    tbl.AllowAutoFit = False
    tbl.PreferredWidthType = 2 ' wdPreferredWidthPercent
    tbl.PreferredWidth = 100
    For col = 1 To 5
        tbl.Columns(col).PreferredWidthType = 2
        tbl.Columns(col).PreferredWidth = widths(col - 1)
    Next col
    Exit Sub

Failed:
    errorText = Err.Description
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close False
    If createdWord And Not wd Is Nothing Then wd.Quit
    ' Only a preview whose rebuild failed is cleared: a complete specification
    ' stays where the user can see it.
    If Not specReady Then ОчиститьПредпросмотр
    Application.ScreenUpdating = True
    On Error GoTo 0
    MsgBox "Не удалось сформировать ТКП: " & errorText, vbExclamation
End Sub

Private Sub ПроверитьЗакладки(ByVal doc As Object)
    ' The template is the only source of the bookmarks the macro writes into,
    ' so every one of them is checked before anything is written. HeaderNum
    ' lives in a running header, which doc.Bookmarks does not list: it is
    ' searched for in every story of the document instead.
    Dim required As Variant, name As Variant, missing As String
    required = Array("Num", "Customer", "Object", "Spec_Table")
    For Each name In required
        If Not doc.Bookmarks.Exists(CStr(name)) Then
            missing = missing & IIf(Len(missing) > 0, ", ", "") & CStr(name)
        End If
    Next name
    If Not ЕстьЗакладкаВКолонтитуле(doc, "HeaderNum") Then
        missing = missing & IIf(Len(missing) > 0, ", ", "") & "HeaderNum"
    End If
    If Len(missing) > 0 Then
        Err.Raise vbObjectError + 1007, "СформироватьТКП", _
                  "В шаблоне нет закладок: " & missing & "."
    End If
End Sub

Private Function ЕстьЗакладкаВКолонтитуле(ByVal doc As Object, ByVal name As String) As Boolean
    Dim section As Object, header As Object
    For Each section In doc.Sections
        For Each header In section.Headers
            If header.Exists And header.Range.Bookmarks.Exists(name) Then
                ЕстьЗакладкаВКолонтитуле = True
                Exit Function
            End If
        Next header
    Next section
End Function

Private Sub ОчиститьПредпросмотр()
    Dim dst As Worksheet, lastRow As Long
    Set dst = НайтиЛист("Спец_ТКП")
    If dst Is Nothing Then Exit Sub
    lastRow = dst.Cells(dst.Rows.Count, "A").End(xlUp).Row
    If lastRow >= 2 Then dst.Range("A2:F" & CStr(lastRow)).ClearContents
End Sub

Private Function НайтиШаблонТКП(ByVal baseFolder As String) As String
    Dim fullPath As String
    fullPath = baseFolder & Application.PathSeparator & "ТКП_шаблон.dotx"
    If Len(Dir$(fullPath)) > 0 Then НайтиШаблонТКП = fullPath
End Function

Private Function НайтиЛист(ByVal primaryName As String, Optional ByVal altName As String = "") As Worksheet
    On Error Resume Next
    Set НайтиЛист = ThisWorkbook.Worksheets(primaryName)
    If НайтиЛист Is Nothing And Len(altName) > 0 Then
        Set НайтиЛист = ThisWorkbook.Worksheets(altName)
    End If
    On Error GoTo 0
End Function

Private Function СобратьСпецификацию() As Long
    Dim dst As Worksheet, src As Worksheet
    Dim oldLastRow As Long, outRow As Long, headingNo As Long
    Dim sheetNo As Long, totalItems As Long

    Set dst = НайтиЛист("Спец_ТКП")
    oldLastRow = dst.Cells(dst.Rows.Count, "A").End(xlUp).Row
    With dst.Range("A1:F" & CStr(Application.Max(oldLastRow, 1)))
        .ClearContents
        .Font.Bold = False
    End With
    dst.Range("A1:E1").Value = Array("№ п/п", "Наименование и техническая характеристика", _
                                      "Артикул", "Ед. изм.", "Кол-во")
    dst.Range("A1:E1").Font.Bold = True

    outRow = 2
    headingNo = 0
    totalItems = 0

    ' 1. Программное обеспечение — all positions with G > 0 from SW(w.o.VAT)
    Set src = НайтиЛист("SW(w.o.VAT)", "ПО")
    If Not src Is Nothing Then
        totalItems = totalItems + ОбработатьЛист(src, 0, "Программное обеспечение", _
                                                 dst, outRow, headingNo)
    End If

    ' 2. Cabinets 1..17 — single pass per cabinet sheet (blocks 1..3)
    For sheetNo = 1 To 17
        Set src = НайтиЛист(CStr(sheetNo), "Шкаф " & CStr(sheetNo))
        If Not src Is Nothing Then
            totalItems = totalItems + ОбработатьЛист(src, sheetNo, "", _
                                                     dst, outRow, headingNo)
        End If
    Next sheetNo

    ' 3. ЗИП — all positions with G > 0 from Spare parts
    Set src = НайтиЛист("Spare parts", "ЗИП")
    If Not src Is Nothing Then
        totalItems = totalItems + ОбработатьЛист(src, 0, "ЗИП", _
                                                 dst, outRow, headingNo)
    End If

    dst.Columns("A").ColumnWidth = 7
    dst.Columns("B").ColumnWidth = 65
    dst.Columns("C").ColumnWidth = 27
    dst.Columns("D").ColumnWidth = 13
    dst.Columns("E").ColumnWidth = 12
    dst.Columns("F").Hidden = True
    dst.Range("B1:B" & CStr(Application.Max(outRow - 1, 1))).WrapText = True
    СобратьСпецификацию = totalItems
End Function

Private Function ОбработатьЛист(ByVal src As Worksheet, ByVal cabNo As Long, _
                                ByVal fixedTitle As String, ByVal dst As Worksheet, _
                                ByRef outRow As Long, ByRef headingNo As Long) As Long
    Dim lastRow As Long, r As Long
    Dim currentBlock As Long, effBlock As Long, prevBlock As Long
    Dim itemNo As Long, sheetItems As Long
    Dim hasCaptions As Boolean
    Dim caption As String, sectionTitle As String
    Dim description As String, article As String, unit As String
    Dim rawQty As Variant, qty As Double

    lastRow = ПоследняяСтрока(src)

    currentBlock = 0
    prevBlock = 0
    hasCaptions = False
    itemNo = 0
    sheetItems = 0

    For r = 1 To lastRow
        caption = ЧистыйТекст(src.Cells(r, "B").Value2)
        description = ЧистыйТекст(src.Cells(r, "C").Value2)

        If StrComp(Left$(caption, Len("Спецификация ")), "Спецификация ", vbTextCompare) = 0 Then
            currentBlock = НомерБлока(caption)
            If currentBlock = 0 Then
                Err.Raise vbObjectError + 1002, "ОбработатьЛист", _
                          "Лист '" & src.Name & "', строка " & CStr(r) & ": неизвестный раздел «" & _
                          caption & "». Ожидается «НВТ», «Эксара»/«ИнСАТ» или «3-х поставщиков»."
            End If
            hasCaptions = True
            If cabNo > 0 Then itemNo = 0
        ElseIf ЭтоСлужебнаяСтрока(caption, description) Then
            currentBlock = 0
        ElseIf StrComp(caption, "№ п/п", vbTextCompare) = 0 Then
            ' Table column header row — skip.
        Else
            effBlock = currentBlock
            If effBlock = 0 And Not hasCaptions Then
                effBlock = БлокПоСтроке(r)
                If cabNo > 0 And effBlock <> prevBlock Then
                    itemNo = 0
                    prevBlock = effBlock
                End If
            End If

            If effBlock > 0 Then
                rawQty = src.Cells(r, "G").Value2
                If ЧислоКоличества(rawQty, qty) Then
                    If qty > 0 Then
                        description = ЧистыйТекст(src.Cells(r, "C").Value2)
                        article = ЧистыйТекст(src.Cells(r, "D").Value2)
                        unit = ЧистыйТекст(src.Cells(r, "F").Value2)

                        ' Some NVT descriptions still have broken #REF! price-list lookups.
                        ' ЧистыйТекст already blanks Excel error literals, so only an
                        ' empty description or a literal "0" needs the article fallback.
                        If Len(description) = 0 Or description = "0" Then
                            description = article
                        End If
                        If Len(unit) = 0 Then unit = "шт."

                        If Len(description) > 0 Then
                            If itemNo = 0 Then
                                If cabNo > 0 Then
                                    sectionTitle = ЗаголовокБлокаШкафа(cabNo, effBlock)
                                Else
                                    sectionTitle = fixedTitle
                                End If
                                headingNo = headingNo + 1
                                ЗаписатьСтроку dst, outRow, CStr(headingNo) & ".", sectionTitle, "", "Компл.", 1, "H"
                            End If

                            itemNo = itemNo + 1
                            sheetItems = sheetItems + 1
                            ЗаписатьСтроку dst, outRow, CStr(itemNo) & ".", description, article, unit, qty, "I"
                        End If
                    End If
                End If
            End If
        End If
    Next r

    ОбработатьЛист = sheetItems
End Function

Private Sub ЗаписатьСтроку(ByVal dst As Worksheet, ByRef outRow As Long, ByVal num As String, _
                           ByVal description As String, ByVal article As String, _
                           ByVal unit As String, ByVal qty As Double, ByVal marker As String)
    Dim col As Long
    For col = 1 To 4
        dst.Cells(outRow, col).NumberFormat = "@"
    Next col
    dst.Cells(outRow, "A").Value2 = num
    dst.Cells(outRow, "B").Value2 = description
    dst.Cells(outRow, "C").Value2 = article
    dst.Cells(outRow, "D").Value2 = unit
    dst.Cells(outRow, "E").Value2 = qty
    dst.Cells(outRow, "F").Value2 = marker
    If marker = "H" Then dst.Range("A" & outRow & ":E" & outRow).Font.Bold = True
    outRow = outRow + 1
End Sub

Private Function ПоследняяСтрока(ByVal src As Worksheet) As Long
    Dim col As Long, r As Long
    ПоследняяСтрока = 48
    For col = 2 To 7
        If col = 2 Or col = 3 Or col = 4 Or col = 7 Then
            r = src.Cells(src.Rows.Count, col).End(xlUp).Row
            If r > ПоследняяСтрока Then ПоследняяСтрока = r
        End If
    Next col
End Function

Private Function ЧислоКоличества(ByVal value As Variant, ByRef qty As Double) As Boolean
    ' Plain ASCII decimal text, independent of the Windows locale.
    Dim s As String, ch As String, i As Long, digit As Long, digits As Long
    Dim inFraction As Boolean
    On Error GoTo InvalidNumber
    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then Exit Function
    Select Case VarType(value)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbByte
            qty = CDbl(value)
            ЧислоКоличества = True
        Case vbString
            s = Trim$(value)
            For i = 1 To Len(s)
                ch = Mid$(s, i, 1)
                digit = InStr(1, "0123456789", ch) - 1
                If digit >= 0 Then
                    digits = digits + 1
                ElseIf (ch = "." Or ch = ",") And Not inFraction Then
                    inFraction = True
                ElseIf ch = "+" Or ch = "-" Then
                    If i <> 1 Then Exit Function
                Else
                    Exit Function
                End If
            Next i
            If digits = 0 Then Exit Function
            qty = Val(Replace(s, ",", "."))
            ЧислоКоличества = True
    End Select
    Exit Function
InvalidNumber:
    ЧислоКоличества = False
End Function

Private Function ТекстКоличества(ByVal value As Variant) As String
    ' Fixed decimal format avoids scientific notation; strip insignificant zeros.
    Dim text As String, rounded As Double
    If Not IsNumeric(value) Then
        ТекстКоличества = ЧистыйТекст(value)
        Exit Function
    End If
    If Abs(CDbl(value)) > 1E+302 Then
        rounded = CDbl(value)
    Else
        rounded = Round(CDbl(value) * 1000000, 0) / 1000000
    End If
    If rounded = 0 Then
        ТекстКоличества = "0"
        Exit Function
    End If
    text = Replace(Format$(rounded, "0.000000"), ".", ",")
    If InStr(1, text, ",") > 0 Then
        Do While Right$(text, 1) = "0"
            text = Left$(text, Len(text) - 1)
        Loop
        If Right$(text, 1) = "," Then text = Left$(text, Len(text) - 1)
    End If
    ТекстКоличества = text
End Function

Private Function ЗаголовокБлокаШкафа(ByVal cabNo As Long, ByVal blockNo As Long) As String
    Select Case blockNo
        Case 1
            ЗаголовокБлокаШкафа = "Оборудование ПТК (шкаф " & CStr(cabNo) & ")"
        Case 2
            ЗаголовокБлокаШкафа = "Телекоммуникационное оборудование для АСУ ТП (шкаф " & CStr(cabNo) & ")"
        Case 3
            ЗаголовокБлокаШкафа = "Шкафное оборудование ПТК (шкаф " & CStr(cabNo) & ")"
    End Select
End Function

Private Function НомерБлока(ByVal caption As String) As Long
    If InStr(1, caption, "НВТ", vbTextCompare) > 0 Then
        НомерБлока = 1
    ElseIf InStr(1, caption, "Эксара", vbTextCompare) > 0 Or _
           InStr(1, caption, "ИнСАТ", vbTextCompare) > 0 Then
        НомерБлока = 2
    ElseIf InStr(1, caption, "3-х поставщиков", vbTextCompare) > 0 Then
        НомерБлока = 3
    End If
End Function

Private Function БлокПоСтроке(ByVal r As Long) As Long
    If r >= 3 And r <= 9 Then
        БлокПоСтроке = 1
    ElseIf r >= 14 And r <= 15 Then
        БлокПоСтроке = 2
    ElseIf r >= 20 And r <= 47 Then
        БлокПоСтроке = 3
    End If
End Function

Private Function НомерПредложения(ByVal value As String) As String
    ' The first page and the running head show the same number, so the «№» sign
    ' is normalised here instead of having to be typed into the sheet.
    Dim numberText As String
    numberText = Trim$(value)
    If Len(numberText) = 0 Then Exit Function
    If Left$(numberText, 1) = "№" Then numberText = Trim$(Mid$(numberText, 2))
    If Len(numberText) = 0 Then
        НомерПредложения = "№"
    Else
        НомерПредложения = "№ " & numberText
    End If
End Function

Private Function ЧистыйТекст(ByVal value As Variant) As String
    ' The same normalisation as clean_text() in generate_tkp.py: line breaks and
    ' tabs become spaces, and both ends lose ordinary and non-breaking spaces.
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    If VarType(value) = vbBoolean Then Exit Function ' A boolean carries no specification text.
    ЧистыйТекст = ОбрезатьПробелы(ЗаменитьПереводы(ТекстЗначения(value)))
    If ЭтоОшибкаExcel(ЧистыйТекст) Then ЧистыйТекст = ""
End Function

Private Function ТекстЗначения(ByVal value As Variant) As String
    ' CStr() would follow the Windows locale for the decimal sign and switch to
    ' scientific notation for tiny numbers, so numbers are formatted here
    ' instead: 15 significant digits without an exponent, as the Python engine.
    Dim text As String, point As String
    If VarType(value) = vbDouble Or VarType(value) = vbSingle Or _
       VarType(value) = vbCurrency Or VarType(value) = vbDecimal Then
        If CDbl(value) = 0 Then
            text = "0"
        Else
            point = Mid$(Format$(0.5, "0.0"), 2, 1)
            text = Replace$(Format$(CDbl(value), "0." & String$(14, "#")), point, ".")
            Do While Right$(text, 1) = "0"
                text = Left$(text, Len(text) - 1)
            Loop
            If Right$(text, 1) = "." Then text = Left$(text, Len(text) - 1)
        End If
    Else
        text = CStr(value)
    End If
    ТекстЗначения = text
End Function

Private Function ЗаменитьПереводы(ByVal text As String) As String
    ЗаменитьПереводы = Replace(Replace(Replace(Replace(text, _
                       vbCrLf, " "), vbCr, " "), vbLf, " "), vbTab, " ")
End Function

Private Function ОбрезатьПробелы(ByVal text As String) As String
    ' Trim() leaves a non-breaking space alone, and a pasted description can
    ' begin or end with one: both kinds of space are stripped here.
    Do While Len(text) > 0
        If Left$(text, 1) = " " Or Left$(text, 1) = Chr$(160) Then
            text = Mid$(text, 2)
        Else
            Exit Do
        End If
    Loop
    Do While Len(text) > 0
        If Right$(text, 1) = " " Or Right$(text, 1) = Chr$(160) Then
            text = Left$(text, Len(text) - 1)
        Else
            Exit Do
        End If
    Loop
    ОбрезатьПробелы = text
End Function

Private Function ЭтоОшибкаExcel(ByVal value As String) As Boolean
    ' Excel error literals, which must be treated as empty even when a workbook
    ' only caches them as text. Anything else beginning with "#" (an article such
    ' as "#A-100") is a legitimate value and is kept.
    Select Case value
        Case "#REF!", "#N/A", "#VALUE!", "#DIV/0!", "#NAME?", "#NULL!", "#NUM!", _
             "#SPILL!", "#CALC!", "#GETTING_DATA"
            ЭтоОшибкаExcel = True
    End Select
End Function

Private Function ЭтоСлужебнаяСтрока(ByVal caption As String, ByVal description As String) As Boolean
    ' Totals and margin roll-ups never belong in Appendix 3. The generator stores
    ' them either in the caption column (B) or in the description column (C), so
    ' both columns have to be checked.
    ЭтоСлужебнаяСтрока = _
        StrComp(Left$(caption, Len("Итого")), "Итого", vbTextCompare) = 0 Or _
        StrComp(Left$(description, Len("Итого")), "Итого", vbTextCompare) = 0 Or _
        StrComp(Left$(description, Len("Маржа")), "Маржа", vbTextCompare) = 0
End Function
