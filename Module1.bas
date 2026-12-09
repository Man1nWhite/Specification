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
    Dim errorText As String, errorNumber As Long
    errorText = Err.Description
    errorNumber = Err.Number
    On Error Resume Next
    ОчиститьПредпросмотр
    On Error GoTo 0
    MsgBox "Не удалось обновить спецификацию (код " & CStr(errorNumber) & "): " & errorText, vbExclamation
End Sub

Public Sub СформироватьТКП()
    Dim wd As Object, doc As Object, tbl As Object, specRange As Object
    Dim spec As Worksheet, info As Worksheet
    Dim templatePath As String, itemCount As Long, lastRow As Long
    Dim r As Long, col As Long
    Dim widths As Variant
    Dim isGroup As Boolean
    Dim number As String, subjectText As String, headers As Variant, errorText As String
    Dim createdWord As Boolean, specBuilt As Boolean, wordScreenUpdating As Boolean
    Dim missing As String, bm As Variant
    Dim stage As String, errorNumber As Long

    On Error GoTo Failed
    stage = "подготовка"

    Application.Calculate
    stage = "сборка спецификации"
    itemCount = СобратьСпецификацию()
    ' The preview is now rebuilt: a later failure (template, Word COM) must not
    ' erase it. Only a specification-build failure clears the preview.
    specBuilt = True
    If itemCount = 0 Then
        MsgBox "Нет позиций с количеством больше нуля. Заполните столбец G на листах оборудования, ЗИП или ПО.", vbExclamation
        Exit Sub
    End If

    If Len(ThisWorkbook.Path) = 0 Then
        Err.Raise vbObjectError + 1000, "СформироватьТКП", "Сначала сохраните генератор на диск."
    End If
    stage = "поиск шаблона"
    templatePath = НайтиШаблонТКП(ThisWorkbook.Path)
    If Len(templatePath) = 0 Then
        Err.Raise vbObjectError + 1001, "СформироватьТКП", _
                  "Шаблон ТКП не найден рядом с генератором: " & _
                  ThisWorkbook.Path & Application.PathSeparator & "ТКП_шаблон.dotx"
    End If

    stage = "запуск Word"
    On Error Resume Next
    Set wd = GetObject(, "Word.Application")
    On Error GoTo Failed
    If wd Is Nothing Then
        Set wd = CreateObject("Word.Application")
        createdWord = True
    End If
    ' Remember the user's setting so both exits restore it, not a hard-coded True.
    wordScreenUpdating = wd.ScreenUpdating
    wd.Visible = True
    stage = "создание документа из шаблона"
    Set doc = СоздатьДокументТКП(wd, templatePath)

    stage = "заполнение реквизитов"
    Set info = НайтиЛист("Наценки-Скидки")
    If info Is Nothing Then
        Err.Raise vbObjectError + 1003, "СформироватьТКП", "Не найден лист 'Наценки-Скидки'."
    End If

    ' Verify the required bookmarks before writing, naming any that are missing,
    ' matching the Python generator's TemplateError.
    missing = ""
    For Each bm In Array("Num", "Customer", "Object", "HeaderNum", "Spec_Table")
        If Not doc.Bookmarks.Exists(CStr(bm)) Then
            If Len(missing) > 0 Then missing = missing & ", "
            missing = missing & CStr(bm)
        End If
    Next bm
    If Len(missing) > 0 Then
        Err.Raise vbObjectError + 1004, "СформироватьТКП", "В шаблоне нет закладок: " & missing
    End If

    number = НомерПредложения(info.Range("C2").Value2)
    doc.Bookmarks("Num").Range.Text = number
    doc.Bookmarks("Customer").Range.Text = ЧистыйТекст(info.Range("C3").Value2)
    doc.Bookmarks("Object").Range.Text = ЧистыйТекст(info.Range("C4").Value2)
    subjectText = ЧистыйТекст(info.Range("C5").Value2)
    If doc.Bookmarks.Exists("Subject") And Len(subjectText) > 0 Then
        doc.Bookmarks("Subject").Range.Text = subjectText
    End If
    doc.Bookmarks("HeaderNum").Range.Text = number

    ' Building the table cell by cell is slow with the screen repainting; freeze
    ' it and restore before the normal exit and in the failure handler.
    stage = "построение таблицы"
    wd.ScreenUpdating = False
    Set spec = НайтиЛист("Спец_ТКП")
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
    ' Match the Python generator's cell paragraph spacing and centred table.
    tbl.Range.ParagraphFormat.SpaceBefore = 1
    tbl.Range.ParagraphFormat.SpaceAfter = 1
    tbl.Rows.Alignment = 1 ' wdAlignRowCenter
    wd.ScreenUpdating = wordScreenUpdating
    Exit Sub

Failed:
    errorText = Err.Description
    errorNumber = Err.Number
    On Error Resume Next
    If Not wd Is Nothing Then wd.ScreenUpdating = wordScreenUpdating
    If Not doc Is Nothing Then doc.Close False
    If Not specBuilt Then ОчиститьПредпросмотр
    ' Quit only the Word instance this macro started, so a failure partway through
    ' never leaves an invisible Word stuck; an attached instance is left alone.
    ' False = wdDoNotSaveChanges: the half-built document is discarded.
    If createdWord And Not wd Is Nothing Then wd.Quit False
    On Error GoTo 0
    ' The stage and the error number turn a bare "Application-defined or
    ' object-defined error" into a report that names the failing step.
    MsgBox "Не удалось сформировать ТКП [" & stage & ", код " & CStr(errorNumber) & "]: " & errorText, vbExclamation
End Sub

Public Sub РазблокироватьШаблонТКП()
    ' One-click fix for the most common cause of "Не удалось сформировать ТКП
    ' [создание документа из шаблона, код 5981]: Application-defined or
    ' object-defined error". A template downloaded from the internet carries
    ' the Mark of the Web (the NTFS Zone.Identifier stream); Word opens such
    ' files in Protected View and Documents.Add fails. Deleting the stream is
    ' exactly what the file's Properties -> "Unblock" checkbox does.
    ' Run once via Alt+F8, then run СформироватьТКП again.
    Dim templatePath As String, ads As String
    On Error GoTo Failed
    If Len(ThisWorkbook.Path) = 0 Then
        MsgBox "Сначала сохраните генератор на диск.", vbExclamation
        Exit Sub
    End If
    templatePath = НайтиШаблонТКП(ThisWorkbook.Path)
    If Len(templatePath) = 0 Then
        MsgBox "Шаблон ТКП_шаблон.dotx не найден рядом с генератором.", vbExclamation
        Exit Sub
    End If
    ads = templatePath & ":Zone.Identifier"
    On Error Resume Next
    Kill ads ' error 53 when the stream is absent (file was never blocked)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        MsgBox "Автоматически снять блокировку не удалось (возможно, диск не NTFS " & _
               "или файл уже разблокирован)." & vbCrLf & _
               "Проверьте вручную: правой кнопкой по " & templatePath & _
               " -> Свойства -> галочка «Разблокировать» -> ОК.", vbExclamation
        Exit Sub
    End If
    On Error GoTo 0
    MsgBox "Блокировка с шаблона снята. Запустите СформироватьТКП ещё раз.", vbInformation
    Exit Sub
Failed:
    MsgBox "Не удалось снять блокировку: " & Err.Description, vbExclamation
End Sub

Private Sub ОчиститьПредпросмотр()
    Dim dst As Worksheet, lastRow As Long
    Set dst = НайтиЛист("Спец_ТКП")
    If dst Is Nothing Then Exit Sub
    lastRow = dst.Cells(dst.Rows.Count, "A").End(xlUp).Row
    If lastRow >= 2 Then
        ПодготовитьДиапазонПредпросмотра dst.Range("A2:F" & CStr(lastRow))
        dst.Range("A2:F" & CStr(lastRow)).ClearContents
    End If
End Sub

Private Sub ПодготовитьДиапазонПредпросмотра(ByVal target As Range)
    ' ClearContents raises 1004 "Cannot change part of a merged cell" when the
    ' range only partly covers a merged area. A sheet left over from an older
    ' revision, or a hand-merged header, would make every run of the macro fail
    ' before it writes anything, so the merges are dissolved first. UnMerge
    ' only drops the areas it touches and is a no-op on an unmerged range, so
    ' merges outside the preview are preserved.
    On Error Resume Next
    target.UnMerge
    On Error GoTo 0
End Sub

Private Function НайтиШаблонТКП(ByVal baseFolder As String) As String
    Dim fullPath As String
    fullPath = baseFolder & Application.PathSeparator & "ТКП_шаблон.dotx"
    If Len(Dir$(fullPath)) > 0 Then НайтиШаблонТКП = fullPath
End Function

Private Function СоздатьДокументТКП(ByVal wd As Object, ByVal templatePath As String) As Object
    ' Documents.Add raises the bare "Application-defined or object-defined
    ' error" (Word error 5981) when the template carries the Mark of the Web:
    ' a file downloaded from the internet opens in Protected View, which
    ' automation cannot accept. Re-raise with the original number but a
    ' description that names the cause and every way to fix it, instead of
    ' leaving the user with the cryptic default text.
    Dim originalNumber As Long, originalText As String
    On Error GoTo AddFailed
    Set СоздатьДокументТКП = wd.Documents.Add(templatePath)
    Exit Function
AddFailed:
    originalNumber = Err.Number
    originalText = Err.Description
    Err.Raise originalNumber, "СформироватьТКП", _
        "Word не смог создать документ из шаблона. Обычно это Защищённый просмотр: " & _
        "файл скачан из интернета и заблокирован Windows. Снимите блокировку одним из способов: " & _
        "(1) запустите макрос РазблокироватьШаблонТКП (Alt+F8); " & _
        "(2) правой кнопкой по шаблону -> Свойства -> галочка «Разблокировать» -> ОК; " & _
        "(3) откройте шаблон в Word и нажмите «Разрешить редактирование»; " & _
        "(4) добавьте папку генератора в надёжные расположения Word " & _
        "(Файл -> Параметры -> Центр управления безопасностью -> Надёжные расположения). " & _
        "Шаблон: " & templatePath & ". Исходная ошибка: " & originalText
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
    Dim oldScreenUpdating As Boolean
    Dim errNumber As Long, errSource As String, errDescription As String

    ' Rebuilding the preview touches many cells; freeze the screen while it runs
    ' and restore the previous setting on both the normal exit and the error path.
    oldScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Failed

    Set dst = НайтиЛист("Спец_ТКП")
    If dst Is Nothing Then
        Err.Raise vbObjectError + 1005, "СобратьСпецификацию", "Не найден лист 'Спец_ТКП'."
    End If
    oldLastRow = dst.Cells(dst.Rows.Count, "A").End(xlUp).Row
    ' Dissolve any merges the preview range only partly covers before clearing
    ' it: ClearContents refuses to touch part of a merged cell (Excel 1004).
    ПодготовитьДиапазонПредпросмотра dst.Range("A1:F" & CStr(Application.Max(oldLastRow, 1)))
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
    Application.ScreenUpdating = oldScreenUpdating
    Exit Function

Failed:
    errNumber = Err.Number
    errSource = Err.Source
    errDescription = Err.Description
    Application.ScreenUpdating = oldScreenUpdating
    Err.Raise errNumber, errSource, errDescription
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
                    ' A positive quantity that displays as "0" (0 < qty < 5e-7)
                    ' would reach Appendix 3 as a zero line; skip it, matching the
                    ' Python engine's format_qty(qty) <> "0" check.
                    If qty > 0 And ТекстКоличества(qty) <> "0" Then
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

Private Function НомерПредложения(ByVal value As Variant) As String
    ' The first page and the running head show the same number, so the «№» sign
    ' is normalised here instead of having to be typed into the sheet. ЧистыйТекст
    ' blanks Excel errors and locale-formats numbers, matching format_number().
    Dim numberText As String
    numberText = ЧистыйТекст(value)
    If Len(numberText) = 0 Then Exit Function
    If Left$(numberText, 1) = "№" Then numberText = Trim$(Mid$(numberText, 2))
    If Len(numberText) = 0 Then
        НомерПредложения = "№"
    Else
        НомерПредложения = "№ " & numberText
    End If
End Function

Private Function ЧистыйТекст(ByVal value As Variant) As String
    Dim text As String
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    If VarType(value) = vbBoolean Then Exit Function ' A boolean carries no specification text.
    text = CStr(value)
    ' Numeric cells must read the same on every Windows locale: CStr(12.5) is
    ' "12,5" on a Russian locale, while the Python engine renders "12.5".
    Select Case VarType(value)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbByte, vbDecimal
            text = Replace(text, ",", ".")
    End Select
    ' Russian sheets are often padded with non-breaking spaces; Trim$ only strips
    ' the ASCII space, so normalise ChrW(160) first to match the Python engine.
    text = Replace(text, ChrW(160), " ")
    ЧистыйТекст = Trim$(Replace(Replace(Replace(Replace(text, _
                   vbCrLf, " "), vbCr, " "), vbLf, " "), vbTab, " "))
    If ЭтоОшибкаExcel(ЧистыйТекст) Then ЧистыйТекст = ""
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
