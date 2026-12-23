Attribute VB_Name = "Module1"
Option Explicit

'  онфигуратор шкафов ј– —400: раскладка по DIN-рейкам и чертЄж.
' “очка входа Ч —оздать онфигуратор. ѕравила и диагностика Ч в README.md.

Private Const TYP_NONE As Long = 0
Private Const TYP_DI As Long = 1
Private Const TYP_DO As Long = 2
Private Const TYP_DIO32 As Long = 32
Private Const TYP_DIO64 As Long = 64

Private Const FAM_TC As Long = 1
Private Const FAM_AI As Long = 2
Private Const FAM_DIO As Long = 3

Private Const ROWS_DIO As String = "33"
Private Const ROWS_KDI As String = "34,35"
Private Const ROWS_KDO As String = "36,37"

' —троки реле 220 ¬: напр€жение питани€ реле задаЄт строка (34/36 Ч
' 220 ¬, 35/37 Ч 24 ¬): формулы D34/D36 считают сигналы Y10/Z10 220 ¬,
' а наименовани€ напр€жение не несут (KDO.8R).
Private Const ROWS_RELAY_220 As String = "34,36"

Private Const FAM_TC_MOD As String = "28,29"
Private Const FAM_TC_BAR As String = "49,50"
Private Const FAM_AI_MOD As String = "30,31,32"
Private Const FAM_AI_BAR As String = "51,52"
Private Const FAM_DIO_REL As String = "34,35,36,37"
Private Const FAM_DIO_BAR As String = "53,54,55"

' ћультиплексор аналоговых модулей: 47 Ч Hart-мультиплексор (TREI S240HC-0).
' ѕараллельна€ съЄмка с AI/AO-сигналов: из каналов модулей 28-32 он не
' занимает ни одного (0 каналов), но место на DIN-рейке занимает и едет в
' том же шкафу, что и его модуль, при любом D13 Ч в ROWS_SEPARATE строки 47
' нет. —в€зь с контроллером идЄт напр€мую за мультиплексором.
Private Const ROWS_MUX As String = "47"


' ќтдельный шкаф ЂSї (D13=YES): реле и барьеры. —троки 47 здесь Ќ≈“ Ч
' Hart-мультиплексор при любом D13 остаЄтс€ в шкафу ЂMї со своим модулем.
Private Const ROWS_SEPARATE As String = _
    "34,35,36,37,49,50,51,52,53,54,55"

Private Const RELAY_CH_DEFAULT As Long = 8
Private Const BAR_CH_DEFAULT As Long = 1

Private Const ADDR_EXI_DI As String = "V10"
' INTENTIONAL: X10 is doubled because each DIO module requires both the DI signal
' and an Error message signal. The doubling is a workbook input, not this module:
' in Example.xlsm the D35 (KDI.8DC) quantity formula sums V10:X10 plus X10 again.
' Do not fix the formula or the sigDI diagnostics sum here.
Private Const ADDR_NAMUR_DI As String = "X10"
Private Const ADDR_EXI_DO As String = "AA10"
Private Const ADDR_FREQ_DI As String = "AC10"

' —игналы AI/AO: они заданы только там, где есть мультиплексор (строка 47).
Private Const ADDR_MUX_P10 As String = "P10"
Private Const ADDR_MUX_Q10 As String = "Q10"
Private Const ADDR_MUX_R10 As String = "R10"
Private Const ADDR_MUX_S10 As String = "S10"

' Service: E Ч наименование, F Ч каналы, H Ч ширина.
Private Const SVC_COL_NAME As Long = 5
Private Const SVC_COL_CH As Long = 6
Private Const SVC_COL_WIDTH As Long = 8
' Service: D Ч категори€ ("module AI" / "module AO").
Private Const SVC_COL_CAT As Long = 4
Private Const SVC_CAT_AI As String = "MODULE AI"
Private Const SVC_CAT_AO As String = "MODULE AO"

Private Const ANALOG_CH_DEFAULT As Long = 8

' Ќаправление аналогового барьера задаЄтс€ номером строки листа "1":
' строка 52 (см. ROWS_BAR_AI_AO) Ч общие AI/AO, остальные барьеры Ч входы AI.

Private Const DIR_AI As Long = 1
Private Const DIR_AI_AO As Long = 3

Private Const ROWS_BAR_AI_AO As String = "52"

Private Const RELAYS_PER_DIO64 As Long = 8
Private Const RELAYS_PER_DIO32 As Long = 4

Private Const DI_PER_CTRL As Long = 4
Private Const DO_PER_CTRL As Long = 4

Private Const SWITCH_RESERVE_ALL_RAILS As Boolean = True
Private Const SWITCH_RESERVE_BACK_RAILS As Boolean = False
Private Const SWITCH_RAILS As Long = 1

' ћодуль с этим тегом в имени (ј– —400.AIO.2.32/*.CLU22) требует зазора:
' рейка, где он размещЄн впервые, занимает в шкафу одну рейку под зазор
' (пуста€, rCap = 0). —м. “ребует«азора, Ќайти–ейку«азора.
Private Const CLEARANCE_TAG As String = "CLU22"
Private Const MUX_OWNER_MANUFACTURER_PREFIX As String = "ј– —400."
Private Const MUX_OWNER_PREFIX_AIO1 As String = "AIO.1."
Private Const MUX_OWNER_PREFIX_AIO3 As String = "AIO.3."

Private Const COL_NAME As String = "C"
Private Const COL_QTY As String = "D"

' D21 ЂЎкафовї листа Ђ1ї: после расчЄта Ч фактическое число шкафов (от неЄ
' считает D45). ѕишетс€ только при подписи CAB_LABEL в C21.
Private Const ADDR_CAB_COUNT As String = "D21"
Private Const ADDR_CAB_LABEL As String = "C21"
Private Const CAB_LABEL As String = "Ўкафов"

Private Const CTRL_ZONE_MM As Double = 224
Private Const CTRL_BLOCK_PX As Double = 52
Private Const CTRL_OFFSET_PX As Double = 56

Private Const PLAN_EPS As Double = 0.0001
' —квозной бюджет узлов перебора на одну попытку укладки группы в шкаф:
' счЄтчик узлов общий дл€ всех вызовов TryPlanBlocks внутри
' TryPlaceGroupInCab (целые блоки, м€гкое дробление, отдельные элементы).
Private Const PLAN_NODE_LIMIT As Long = 300000
Private Const PLAN_SEARCH_BLOCK_LIMIT As Long = 120

' ѕредел Long: большее значение CLng не переживЄт (ошибка 6, Overflow).
Private Const MAX_LONG As Double = 2147483647#

' ѕредел количества в строке столбца D: больше Ч почти наверн€ка опечатка,
' а расчЄт и чертЄж на таком числе элементов идут часами (ошибка 29).
Private Const MAX_QTY As Long = 10000

' –ейки и шкафы.
Private rCab() As Long
Private rKind() As String
Private rSide() As String
Private rSideIdx() As Long
Private rCap() As Double
Private rUsed() As Double
Private rPhys() As Double
Private rCtrl() As Boolean
Private rSwitch() As Boolean
Private rClear() As Boolean
Private rClu() As Boolean
Private cabCtrl() As Long

Private railCount As Long
Private cabCount As Long

Private gRailsTotal As Long
Private gRailLen As Double
Private gTwoSided As Boolean
Private gFreeFrac As Double
Private gCtrlRemain As Long
Private gCtrlPerBlock As Long
Private gSeparateMode As Boolean
Private gLastDio As Long
Private gWarn As String

' Ёкземпл€ры модулей.
Private mName() As String
Private mRow() As Long
Private mLen() As Double
Private mColor() As Long
Private mSep() As Boolean
Private mRail() As Long
Private mPos() As Double
Private mPlaced() As Boolean
Private mGrpType() As Long
Private mFam() As Long
Private mIsBar() As Boolean
Private mIsMux() As Boolean     ' мультиплексор строки 47 (0 каналов)
Private mCh() As Long
Private mBarType() As Long
Private mBundle() As Long
Private mAnalogOwner() As Long
Private mCapAI() As Long      ' каналы AI модул€
Private mCapAO() As Long      ' каналы AO модул€
Private mAnDir() As Long      ' DIR_AI / DIR_AI_AO дл€ аналогового барьера
Private gTotalMods As Long

' —в€зки Ђреле + его барьерыї.
Private bHead() As Long
Private bKind() As String
Private bPlaced() As Boolean
Private bCab() As Long
Private bDioOwner() As Long
Private bCtrlCab() As Long
Private gBundleCount As Long

'=============================================================================
' √Ћј¬Ќјя ѕ–ќ÷≈ƒ”–ј
'=============================================================================

Public Sub —оздать онфигуратор()
    Dim ws As Worksheet
    Dim wsS As Worksheet
    Dim wl As Worksheet

    Dim defRows As Variant
    Dim defLensFallback As Variant
    Dim defLens() As Double

    Dim v As Variant
    Dim ctrlCount As Long
    Dim total As Long
    Dim muxQty As Long
    Dim allocN As Long

    Dim capAI As Long
    Dim capAO As Long
    Dim anDir As Long

    Dim t As Long
    Dim r As Long
    Dim q As Long
    Dim k As Long
    Dim idx As Long
    Dim c As Long
    Dim b As Long
    Dim fam As Long

    Dim rawNm As String
    Dim nm As String
    Dim col As Long
    Dim typ As Long
    Dim isBar As Boolean
    Dim isMux As Boolean
    Dim ch As Long
    Dim barT As Long
    Dim isSep As Boolean

    Dim legName() As String
    Dim legLen() As Double
    Dim legQty() As Long
    Dim legColor() As Long
    Dim legN As Long

    Dim nDI As Long
    Dim nDO As Long
    Dim nDIO As Long
    Dim relayChDI As Long
    Dim relayChDO As Long
    Dim relayCapDI As Double
    Dim relayCapDO As Double
    Dim sigDI As Double
    Dim sigDO As Double
    Dim sigMux As Double
    Dim needKDI As Long
    Dim needKDO As Long

    Dim maxLen As Double
    Dim capFull As Double
    Dim capCtrl As Double

    Dim leftCnt As Long
    Dim leftDI As Long
    Dim leftDO As Long

    Dim bl() As Long
    Dim nb As Long
    Dim relayLimit As Long

    Dim actualDI As Long
    Dim actualDO As Long

    Dim items() As Long
    Dim n As Long

    Dim usedCnt As Long
    Dim msg As String
    Dim errText As String
    Dim errNum As Long
    Dim errCode As Double
    Dim errLabel As String
    Dim reserveText As String
    Dim wasReserveText As Boolean
    Dim reserveClamped As Boolean
    Dim reserveWasOne As Boolean

    gWarn = vbNullString
    gLastDio = 0

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("1")
    Set wsS = ThisWorkbook.Worksheets("Service")
    Set wl = ThisWorkbook.Worksheets("1 расположение")
    On Error GoTo ErrH

    If ws Is Nothing Then
        MsgBox "ќЎ»Ѕ ј: не найден лист ""1"".", vbCritical
        Exit Sub
    End If

    If wsS Is Nothing Then
        MsgBox "ќЎ»Ѕ ј: не найден лист ""Service"".", vbCritical
        Exit Sub
    End If

    ' D26 и €чейки сигналов (V10/X10/AA10/AC10) Ч формулы, а читаетс€ их
    ' значение: при ручном режиме вычислений оно могло устареть.
    If Application.Calculation <> xlCalculationAutomatic Then
        Application.Calculate
    End If

    ' ѕараметры шкафа. D18 Ч „»—Ћќ –≈≈  ¬  ј∆ƒќћ Ў ј‘”.
    ' INTENTIONAL: B18/D18 are handled silently by design Ч text in B18 is
    ' parsed without a warning (unlike D19) and a fractional D18 is truncated
    ' by »звлечь„исло. This is documented behavior, not missing validation:
    ' do not add warnings, highlights or error popups for these cells.
    gRailsTotal = »звлечь„исло(ws.Range("D18").Value2)

    v = ws.Range("B18").Value2

    If IsError(v) Then
        Err.Raise vbObjectError + 10, , _
            "ќшибка в B18: укажите длину рейки."
    End If

    If IsNumeric(v) And Not IsEmpty(v) Then
        gRailLen = CDbl(v)
    Else
        ' –езультат Ч Double (не »звлечь„исло): дробна€ часть сохран€етс€
        gRailLen = „исло»з“екста(CStr(v))
    End If

    If gRailLen <= 0 Then
        Err.Raise vbObjectError + 11, , _
            "¬ B18 должна быть положительна€ длина рейки."
    End If

    Select Case gRailsTotal
        Case 3, 4
            gTwoSided = False

        Case 6, 8
            gTwoSided = True

        Case Else
            Err.Raise vbObjectError + 12, , _
                "Ќедопустимое значение D18. Ќужно 3, 4, 6 или 8 реек."
    End Select

    reserveText = vbNullString
    v = ws.Range("D19").Value2

    ' „исло или дол€ Ч решает –езервƒол€ (зеркало в tools/parse-spec.py).
    ' “екст (Ђ20 %ї) разбираетс€ „исло»з“екста, как в B18/D18/столбце D, и
    ' всегда даЄт предупреждение Ч иначе 0 % резерва был бы незаметен.
    gFreeFrac = –езервƒол€(v, wasReserveText, reserveClamped, reserveWasOne)

    If reserveWasOne Then
        gWarn = gWarn & vbCrLf & _
            "  Х D19 = 1 читаетс€ как 100% (дол€), резерв ограничен 90%." & _
            " ƒл€ 1% введите число 0,01."
    ElseIf reserveClamped Then
        gWarn = gWarn & vbCrLf & _
            "  Х –езерв D19 ограничен значением 90%."
    End If

    If wasReserveText Then
        reserveText = Trim$(CStr(v))
        gWarn = gWarn & vbCrLf & _
            "  Х D19: резерв записан текстом (""" & reserveText & _
            """); прин€то " & Format(gFreeFrac, "0%") & "."
    End If

    gSeparateMode = ƒа(ws.Range("D13").Value2)

    ctrlCount = „итать ол(ws, 26)

    gCtrlPerBlock = 1
    If ƒа(ws.Range("D12").Value2) Then gCtrlPerBlock = 2

    ' –езервированна€ пара P410 делит один комплект KDI/KDO: нечЄтное D26
    ' оставл€ет один шкаф с одним контроллером Ч об этом сообщаем заранее.
    If gCtrlPerBlock = 2 And ctrlCount > 0 And _
       (ctrlCount Mod 2) <> 0 Then

        gWarn = gWarn & vbCrLf & _
            "  Х ¬ D12 выбрано резервирование контроллеров (YES), " & _
            "но в D26 указано нечЄтное количество P410 (" & _
            ctrlCount & "); один шкаф будет с 1 контроллером."
    End If

    capFull = gRailLen * (1 - gFreeFrac)
    capCtrl = capFull - CTRL_ZONE_MM

    If ctrlCount > 0 And capCtrl < -PLAN_EPS Then
        Err.Raise vbObjectError + 13, , _
            "ѕолезна€ длина рейки меньше верхней зоны P410/" & _
            "коммутаторов (" & CTRL_ZONE_MM & " мм). " & _
            "ѕроверьте B18 и D19."
    End If

    ' ѕараллельные массивы: defRows[t] и defLensFallback[t] Ч индексы строго
    ' сверены: при удалении строки удал€ютс€ и еЄ ширина, иначе ширины
    ' последующих строк съезжают и молча порт€т раскладку на DIN-рейке.
    defRows = Array(27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, _
                    47, 49, 50, 51, 52, 53, 54, 55)

    ' —толбец D до расчЄта: текст Ч одно предупреждение на строку,
    ' количество больше MAX_QTY Ч ошибка 29 (до любых ReDim).
    For t = LBound(defRows) To UBound(defRows)
        ѕроверитьячейку ол ws, CLng(defRows(t))
    Next t

    ѕроверитьячейку ол ws, 26

    defLensFallback = Array(35, 164, 164, 157, 157, 157, 157, _
                            110, 110, 100, 100, 23, 13, 23, 23, _
                            13, 13, 13, 23)

    ReDim defLens(LBound(defRows) To UBound(defRows))

    total = 0

    For t = LBound(defRows) To UBound(defRows)
        r = CLng(defRows(t))
        q = „итать ол(ws, r)
        total = total + q

        If Ётоћультиплексор(r) Then muxQty = muxQty + q

        If q > 0 Then
            v = ws.Range(COL_NAME & r).Value2

            If IsError(v) Then
                Err.Raise vbObjectError + 14, , _
                    "ќшибка в наименовании модул€, строка " & r & "."
            End If

            defLens(t) = Ўирина»зService( _
                wsS, CStr(v), CDbl(defLensFallback(t)), r)
        Else
            defLens(t) = CDbl(defLensFallback(t))
        End If
    Next t

    If total = 0 And ctrlCount = 0 Then
        MsgBox "Ќет модулей и контроллеров дл€ размещени€.", _
               vbExclamation
        Exit Sub
    End If

    allocN = total
    If allocN < 1 Then allocN = 1

    ReDim mName(1 To allocN)
    ReDim mRow(1 To allocN)
    ReDim mLen(1 To allocN)
    ReDim mColor(1 To allocN)
    ReDim mSep(1 To allocN)
    ReDim mRail(1 To allocN)
    ReDim mPos(1 To allocN)
    ReDim mPlaced(1 To allocN)
    ReDim mGrpType(1 To allocN)
    ReDim mFam(1 To allocN)
    ReDim mIsBar(1 To allocN)
    ReDim mIsMux(1 To allocN)
    ReDim mCh(1 To allocN)
    ReDim mBarType(1 To allocN)
    ReDim mBundle(1 To allocN)
    ReDim mAnalogOwner(1 To allocN)

    ReDim mCapAI(1 To allocN)
    ReDim mCapAO(1 To allocN)
    ReDim mAnDir(1 To allocN)

    ReDim bHead(1 To allocN)
    ReDim bKind(1 To allocN)
    ReDim bPlaced(1 To allocN)
    ReDim bCab(1 To allocN)
    ReDim bDioOwner(1 To allocN)
    ReDim bCtrlCab(1 To allocN)

    gTotalMods = total
    gBundleCount = 0

    ReDim legName(1 To UBound(defRows) + 1)
    ReDim legLen(1 To UBound(defRows) + 1)
    ReDim legQty(1 To UBound(defRows) + 1)
    ReDim legColor(1 To UBound(defRows) + 1)

    idx = 0
    legN = 0

    For t = LBound(defRows) To UBound(defRows)
        r = CLng(defRows(t))
        q = „итать ол(ws, r)

        If q > 0 Then
            rawNm = CStr(ws.Range(COL_NAME & r).Value2)
            nm = ќчистить»м€(rawNm, r)
            col = ѕалитра(t + 1)

            isSep = gSeparateMode And ¬—писке(r, ROWS_SEPARATE)
            typ = ќпределить“ип(r, nm)
            fam = —емейство(r)
            isBar = ЁтоЅарьер(r)
            isMux = Ётоћультиплексор(r)

            ch = 0
            barT = TYP_NONE

            '  аналы читаютс€ только дл€ реле и DIO-барьеров; аналоговые
            ' модули получают Ємкость ниже. ћультиплексор (строка 47) Ч
            ' параллельна€ съЄмка: 0 каналов, ch остаЄтс€ 0.
            If typ = TYP_DI Or typ = TYP_DO Then
                ch =  аналы»зService( _
                    wsS, rawNm, RELAY_CH_DEFAULT, r, "реле")

            ElseIf isBar And fam = FAM_DIO Then
                ch =  аналы»зService( _
                    wsS, rawNm, BAR_CH_DEFAULT, r, "барьер")

                barT = “ипЅарьераDIO(r, nm)
            End If
            capAI = 0
            capAO = 0
            anDir = 0

            If fam = FAM_TC Or fam = FAM_AI Then
                If isBar Then
                    ch =  аналы»зService( _
                        wsS, rawNm, BAR_CH_DEFAULT, r, _
                        "аналоговый барьер")

                    anDir = ЌаправлениејналогЅарьера(r)
                Else
                    ®мкостьјналогћодул€ wsS, rawNm, r, capAI, capAO
                End If
            End If

            legN = legN + 1
            legName(legN) = nm
            legLen(legN) = defLens(t)
            legQty(legN) = q
            legColor(legN) = col

            For k = 1 To q
                idx = idx + 1

                mName(idx) = nm
                mRow(idx) = r
                mLen(idx) = defLens(t)
                mColor(idx) = col
                mSep(idx) = isSep
                mGrpType(idx) = typ
                mFam(idx) = fam
                mIsBar(idx) = isBar
                mIsMux(idx) = isMux
                mCh(idx) = ch
                mBarType(idx) = barT
                mCapAI(idx) = capAI
                mCapAO(idx) = capAO
                mAnDir(idx) = anDir

                If mLen(idx) > maxLen Then
                    maxLen = mLen(idx)
                End If
            Next k
        End If
    Next t

    If maxLen > capFull + PLAN_EPS Then
        Err.Raise vbObjectError + 15, , _
            "ћодуль шириной " & Format(maxLen, "0") & _
            " мм не помещаетс€ на рейку. ѕолезна€ длина: " & _
            Format(capFull, "0") & " мм."
    End If

    If ctrlCount > 0 And maxLen > capCtrl + PLAN_EPS Then
        gWarn = gWarn & vbCrLf & _
            "  Х Ќекоторые модули не помещаютс€ на рейку с верхней " & _
            "зоной P410/коммутаторов; будут использованы другие рейки."
    End If

    For idx = 1 To total
        Select Case mGrpType(idx)
            Case TYP_DI
                nDI = nDI + 1
                relayCapDI = relayCapDI + mCh(idx)
                If relayChDI = 0 Then relayChDI = mCh(idx)

            Case TYP_DO
                nDO = nDO + 1
                relayCapDO = relayCapDO + mCh(idx)
                If relayChDO = 0 Then relayChDO = mCh(idx)

            Case TYP_DIO32, TYP_DIO64
                nDIO = nDIO + 1
        End Select
    Next idx

    If relayChDI <= 0 Then relayChDI = RELAY_CH_DEFAULT
    If relayChDO <= 0 Then relayChDO = RELAY_CH_DEFAULT

    sigDI = „итать„исло(ws, ADDR_EXI_DI) + _
            „итать„исло(ws, ADDR_NAMUR_DI) + _
            „итать„исло(ws, ADDR_FREQ_DI)

    sigDO = „итать„исло(ws, ADDR_EXI_DO)
    –аспределитьќбщиеЅарьерыDIO sigDO

    ' P10/Q10/R10/S10 бывают только там, где мультиплексор есть: сигналы
    ' заданы, а строки 47 нет Ч почти наверн€ка еЄ забыли в листе Ђ1ї.
    sigMux = „итать„исло(ws, ADDR_MUX_P10) + _
             „итать„исло(ws, ADDR_MUX_Q10) + _
             „итать„исло(ws, ADDR_MUX_R10) + _
             „итать„исло(ws, ADDR_MUX_S10)

    If sigMux > 0 And muxQty = 0 Then
        gWarn = gWarn & vbCrLf & _
            "  Х «аданы сигналы AI/AO (P10/Q10/R10/S10), " & _
            "но мультиплексор (строка 47) не добавлен."
    End If

    If sigDI > 0 Then
        needKDI = -Int(-sigDI / relayChDI)

        If relayCapDI < sigDI Then
            gWarn = gWarn & vbCrLf & _
                "  Х —игналы DI: " & Format(sigDI, "0") & _
                "; требуетс€ ориентировочно " & needKDI & _
                " KDI по " & relayChDI & _
                " каналов. »меющихс€ каналов KDI: " & _
                Format(relayCapDI, "0") & "."
        End If
    End If

    If sigDO > 0 Then
        needKDO = -Int(-sigDO / relayChDO)

        If relayCapDO < sigDO Then
            gWarn = gWarn & vbCrLf & _
                "  Х —игналы DO: " & Format(sigDO, "0") & _
                "; требуетс€ ориентировочно " & needKDO & _
                " KDO по " & relayChDO & _
                " каналов. »меющихс€ каналов KDO: " & _
                Format(relayCapDO, "0") & "."
        End If
    End If

    ' D13=YES физически разносит реле/барьеры и основные модули.
    If gSeparateMode Then
        If nDIO > 0 Then
            Err.Raise vbObjectError + 16, , _
                "D13=YES отправл€ет реле и барьеры в отдельный шкаф, " & _
                "а DIO оставл€ет в основном. ƒл€ группы " & _
                "DIO + реле + барьеры установите D13=NO."
        End If

        If ctrlCount > 0 And (nDI > 0 Or nDO > 0) Then
            Err.Raise vbObjectError + 17, , _
                "ѕри D13=YES реле размещаютс€ отдельно от P410. " & _
                "ƒл€ подключени€ реле к контроллеру установите D13=NO."
        End If

        If ≈сть¬—емействе(FAM_TC, False) And _
           ≈сть¬—емействе(FAM_TC, True) Then

            Err.Raise vbObjectError + 18, , _
                "D13=YES раздел€ет модуль TC/RTD и его барьеры. " & _
                "ƒл€ совместного размещени€ установите D13=NO."
        End If

        ' ќбщий пул AI/AO (строка 52) садитс€ и на выходы AO TC-модул€
        ' (Ё“јѕ 2.2) Ч тот же разрыв, даже когда модулей 30Ц32 нет.
        If (≈сть¬—емействе(FAM_AI, False) Or Ѕарьеры52Ќа¬ыходахTC()) And _
           ≈сть¬—емействе(FAM_AI, True) Then

            Err.Raise vbObjectError + 19, , _
                "D13=YES раздел€ет модуль AI/AO (или выходы AO модул€ " & _
                "TC/RTD) и его барьеры. " & _
                "ƒл€ совместного размещени€ установите D13=NO."
        End If
    End If

    —формировать—в€зки

    ' Ё“јѕ 1. Ўкафы P410: ƒобавитьЎкаф резервирует место сверху ƒќ реле.
    ReDim rCab(1 To 64)
    ReDim rKind(1 To 64)
    ReDim rSide(1 To 64)
    ReDim rSideIdx(1 To 64)
    ReDim rCap(1 To 64)
    ReDim rUsed(1 To 64)
    ReDim rPhys(1 To 64)
    ReDim rCtrl(1 To 64)
    ReDim rSwitch(1 To 64)
    ReDim rClear(1 To 64)
    ReDim rClu(1 To 64)
    ReDim cabCtrl(1 To 64)

    railCount = 0
    cabCount = 0
    gCtrlRemain = ctrlCount

    Do While gCtrlRemain > 0
        ƒобавитьЎкаф "M"
    Loop

    If cabCount = 0 Then
        For idx = 1 To total
            If Not mSep(idx) Then
                ƒобавитьЎкаф "M"
                Exit For
            End If
        Next idx
    End If

    ' Ё“јѕ 1.1. –еле, подключаемые к P410: св€зка считаетс€ зан€той
    ' контроллером “ќЋ№ ќ если реле и барьеры разместились в данном шкафу.
    If Not gSeparateMode Then
        For c = 1 To cabCount
            If cabCtrl(c) > 0 Then
                «акрепить–еле«а онтроллером c, TYP_DI, DI_PER_CTRL
                «акрепить–еле«а онтроллером c, TYP_DO, DO_PER_CTRL
            End If
        Next c
    End If

    ' Ё“јѕ 2. —¬ќЅќƒЌџ≈ реле после P410 назначаютс€ модул€м DIO;
    ' последнему DIO разрешено получить меньше нормы каждого типа.
    ReserveDioBundles

    ReDim bl(1 To 16)

    For idx = 1 To total
        If mGrpType(idx) = TYP_DIO32 Or _
           mGrpType(idx) = TYP_DIO64 Then

            If mPlaced(idx) Then
                Err.Raise vbObjectError + 20, , _
                    "DIO уже размещЄн до формировани€ группы."
            End If

            If mGrpType(idx) = TYP_DIO64 Then
                relayLimit = RELAYS_PER_DIO64
            Else
                relayLimit = RELAYS_PER_DIO32
            End If

            nb = 0
            actualDI = 0
            actualDO = 0

            For b = 1 To gBundleCount
                If bDioOwner(b) = idx Then
                    If bPlaced(b) Then
                        Err.Raise vbObjectError + 21, , _
                            "–еле дл€ " & mName(idx) & _
                            " уже размещено отдельно от DIO."
                    End If

                    nb = nb + 1

                    If nb > UBound(bl) Then
                        ReDim Preserve bl(1 To nb + 16)
                    End If

                    bl(nb) = b

                    Select Case “ип—в€зки(b)
                        Case TYP_DI
                            actualDI = actualDI + 1

                        Case TYP_DO
                            actualDO = actualDO + 1

                        Case Else
                            Err.Raise vbObjectError + 22, , _
                                "Ќеизвестный тип реле в группе DIO."
                    End Select
                End If
            Next b

            If actualDI + actualDO > relayLimit Then
                Err.Raise vbObjectError + 23, , _
                    "ƒл€ " & mName(idx) & _
                    " назначено больше допустимого числа реле: " & _
                    (actualDI + actualDO) & " из " & relayLimit & "."
            End If

            If idx <> gLastDio Then
                If actualDI + actualDO <> relayLimit Then
                    Err.Raise vbObjectError + 24, , _
                        "Ќепоследн€€ группа " & mName(idx) & _
                        " должна содержать " & relayLimit & _
                        " реле KDI/KDO суммарно."
                End If
            End If


            ' ƒл€ ѕќ—Ћ≈ƒЌ≈√ќ DIO меньше нормы допустимо Ч без предупреждений.
            –азместить√руппуDIO idx, bl, nb
        End If
    Next idx

    ' Ё“јѕ 2.2. јналоговые модули и их барьеры: 49-50 -> температурные входы,
    ' 51 -> только входы AI, строка 52 -> общий пул AI/AO (он же Ч выходы AO
    ' температурных модулей). —начала то, что жЄстко прив€зано к своим
    ' каналам, затем единственный общий пул. ћультиплексор 47 Ч параллельна€
    ' съЄмка с 0 каналов: группируетс€ “ќЋ№ ќ с модул€ми AIO.1/AIO.3 (нет
    ' таких модулей Ч ошибка 85) и едет с ним в одном шкафу при любом D13
    ' (в ROWS_SEPARATE строки 47 нет). —начала (2.2а) все модули с зазором
    ' CLU22 размещаютс€ цепочкой Ч см. –азместить÷епочку«азора.
    '
    ' ѕроходы 1, 2 и 4 сад€тс€ на каналы модулей; при D13=YES барьеры 49-55
    ' уезжают в отдельный шкаф ЂSї, и садить их не на что Ч проходы не
    ' выполн€ютс€. ѕроход 3 выполн€етс€ всегда: Hart-мультиплексор в шкаф ЂSї
    ' не уезжает и остаЄтс€ в шкафу ЂMї со своим модулем.
    If Not gSeparateMode Then
        –аспределитьјналоговыеЅарьеры FAM_TC, DIR_AI
        –аспределитьјналоговыеЅарьеры FAM_AI, DIR_AI
    End If

    –аспределитьћультиплексоры

    If Not gSeparateMode Then
        –аспределитьјналоговыеЅарьеры FAM_AI, DIR_AI_AO
    End If

    ' √руппы Ђмодуль + его элементыї размещаютс€ при любом D13: при D13=NO
    ' это модуль со своими барьерами и мультиплексорами, при D13=YES Ч модуль
    ' только с прив€занными мультиплексорами (барьеры 49-55 при D13=YES не
    ' имеют владельца Ч проходы 1, 2 и 4 не выполн€лись). ћодуль без
    ' элементов остаЄтс€ неразмещЄнным Ч его разместит Ё“јѕ 3 как одиночный.
    ' Ё“јѕ 2.2а: все модули с зазором CLU22 одним вызовом Ч цепочкой
    ' (см. –азместить÷епочку«азора); не вышло Ч цикл ниже расставит
    ' владельцев по одному, как раньше.
    –азместить÷епочку«азора

    ReDim items(1 To 32)

    For idx = 1 To total
        If Not mPlaced(idx) And Not mSep(idx) And _
           Not mIsBar(idx) Then

            If mFam(idx) = FAM_TC Or _
               mFam(idx) = FAM_AI Then

                n = 0
                ƒобавить¬—писок idx, items, n

                ' —обираем ¬—≈ элементы владельца: и его мультиплексоры
                ' (строка 47), и его барьеры Ч семейство барьера может
                ' отличатьс€ от семейства модул€, например AO у TC-модул€.
                ' ѕор€док на рейке задаЄт –азместитьјналоговую√руппу.
                For k = 1 To total
                    If mAnalogOwner(k) = idx And _
                       Not mPlaced(k) Then

                        ƒобавить¬—писок k, items, n
                    End If
                Next k

                If n > 1 Then
                    If n > 2 Then
                        —ортировать„астьѕоƒлине items, 2, n
                    End If

                    –азместитьјналоговую√руппу items, n, idx
                End If

                ' ћодули без назначенных элементов уйдут на этап одиночных.
            End If
        End If
    Next idx

    ' Ё“јѕ 2.3. ќстаток реле: при D13=NO Ч ошибка 28,
    ' при D13=YES Ч размещение св€зок в отдельном шкафу S.
    leftCnt = 0
    leftDI = 0
    leftDO = 0

    For b = 1 To gBundleCount
        If Not bPlaced(b) And bDioOwner(b) = 0 And _
           bKind(b) = "M" Then

            leftCnt = leftCnt + 1

            If “ип—в€зки(b) = TYP_DI Then
                leftDI = leftDI + 1
            ElseIf “ип—в€зки(b) = TYP_DO Then
                leftDO = leftDO + 1
            End If
        End If
    Next b

    If leftCnt > 0 Then
        Err.Raise vbObjectError + 28, , _
            "ќстались реле, не назначенные ни P410, ни модул€м DIO: " & _
            "KDI x" & leftDI & ", KDO x" & leftDO & "." & vbCrLf & _
            " аждое реле должно обслуживать либо контроллер P410 " & _
            "(до " & DI_PER_CTRL & " KDI и " & DO_PER_CTRL & _
            " KDO на шкаф), либо группу DIO (до " & RELAYS_PER_DIO64 & _
            " реле дл€ DIO64 / " & RELAYS_PER_DIO32 & " дл€ DIO32)." & _
            vbCrLf & _
            "ѕроверьте количество реле (строки 34-37) и число модулей " & _
            "DIO; также убедитесь, что св€зки реле с барьерами " & _
            "помещаютс€ в шкафы P410 (B18, D18, D19, ширины в Service!H)." & _
            vbCrLf & _
            "≈сли нужен отдельный релейный шкаф (без P410 и DIO), " & _
            "установите D13=YES."
    End If

    For b = 1 To gBundleCount
        If Not bPlaced(b) Then
            If bDioOwner(b) <> 0 Then
                Err.Raise vbObjectError + 25, , _
                    "—в€зка реле DIO осталась неразмещЄнной. " & _
                    "–азмещать еЄ отдельно запрещено."
            End If

            –азместить—в€зку b
        End If
    Next b

    ' Ё“јѕ 3. ќстальные одиночные элементы.
    For idx = 1 To total
        If Not mPlaced(idx) And mBundle(idx) = 0 And _
           Not mIsBar(idx) Then

            If mGrpType(idx) = TYP_DIO32 Or _
               mGrpType(idx) = TYP_DIO64 Then

                Err.Raise vbObjectError + 26, , _
                    "DIO не прошЄл этап размещени€ группы."
            End If

            –азместитьќдиночный idx
        End If
    Next idx

    For idx = 1 To total
        If Not mPlaced(idx) And mBundle(idx) = 0 Then
            If mFam(idx) = FAM_DIO And mIsBar(idx) Then
                Err.Raise vbObjectError + 27, , _
                    "Ѕарьер DIO осталс€ без назначенного реле."
            End If

            –азместитьќдиночный idx
        End If
    Next idx

    ѕроверить–азмещение

    ' –исуем только после успешного расчЄта.
    If wl Is Nothing Then
        Set wl = ThisWorkbook.Worksheets.Add(after:=ws)
        wl.Name = "1 расположение"
    End If

    Application.ScreenUpdating = False

    Ќарисовать–асположение wl, legName, legLen, legQty, _
                           legColor, legN, ctrlCount, usedCnt

    Application.ScreenUpdating = True

    «аписать„ислоЎкафов ws, usedCnt

    msg = "√отово!" & vbCrLf & _
          "Ўкафов задействовано: " & usedCnt

    If Len(gWarn) > 0 Then
        MsgBox msg & vbCrLf & vbCrLf & _
               "¬Ќ»ћјЌ»≈:" & gWarn, vbExclamation
    Else
        MsgBox msg, vbInformation
    End If

    Exit Sub

ErrH:
    errNum = Err.Number
    errText = Err.Description
    Application.ScreenUpdating = True

    ' Ќомер N из таблицы ошибок README (vbObjectError + N) Ч пр€мо в окне:
    ' под обработчиком отладчик на ошибке не останавливаетс€. »наче это
    ' сбой самого VBA/Excel, и его номер нужен дл€ сообщени€ разработчику.
    errCode = CDbl(errNum) - CDbl(vbObjectError)

    If errCode >= 1 And errCode <= 999 Then
        errLabel = "код " & Format(errCode, "0")
    Else
        errLabel = "ошибка VBA " & errNum
    End If

    MsgBox "ќшибка конфигуратора (" & errLabel & "):" & vbCrLf & vbCrLf & _
           errText, vbCritical
End Sub

'=============================================================================
' ѕ–»¬я« ј Ѕј–№≈–ќ¬   –≈Ћ≈
'=============================================================================

Private Sub —формировать—в€зки()
    Dim i As Long

    gBundleCount = 0

    For i = 1 To gTotalMods
        mBundle(i) = 0
        bDioOwner(i) = 0
        bCtrlCab(i) = 0
    Next i

    ‘ормировать—в€зки“ипа TYP_DI, "KDI"
    ‘ормировать—в€зки“ипа TYP_DO, "KDO"
End Sub

' —в€зки типа relType: каждому реле Ч сво€ св€зка, барьеры типа relType
' (сначала многоканальные) достаютс€ реле с наименьшим остатком каналов
' после назначени€ (при равенстве Ч более раннему).  андидаты Ч реле
' того же напр€жени€ питани€ (ѕитание220¬) и той же стороны (mSep);
' ни одно реле не подошло Ч ошибка 30.
Private Sub ‘ормировать—в€зки“ипа( _
    ByVal relType As Long, ByVal relName As String)

    Dim relB() As Long
    Dim leftCh() As Long
    Dim bars() As Long

    Dim nRel As Long
    Dim nBars As Long

    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim barIdx As Long
    Dim tmp As Long
    Dim best As Long
    Dim afterCh As Long
    Dim bestAfter As Long
    Dim bar220 As Boolean

    ReDim relB(1 To gTotalMods + 1)
    ReDim bars(1 To gTotalMods + 1)

    For i = 1 To gTotalMods
        If mGrpType(i) = relType Then
            gBundleCount = gBundleCount + 1

            bHead(gBundleCount) = i
            bKind(gBundleCount) = IIf(mSep(i), "S", "M")
            bPlaced(gBundleCount) = False
            bCab(gBundleCount) = 0
            bDioOwner(gBundleCount) = 0
            bCtrlCab(gBundleCount) = 0

            mBundle(i) = gBundleCount

            nRel = nRel + 1
            relB(nRel) = gBundleCount
        End If
    Next i

    ReDim leftCh(1 To nRel + 1)

    For k = 1 To nRel
        leftCh(k) = mCh(bHead(relB(k)))
    Next k

    For i = 1 To gTotalMods
        If mIsBar(i) And mFam(i) = FAM_DIO Then
            If mBarType(i) = relType Then
                nBars = nBars + 1
                bars(nBars) = i
            End If
        End If
    Next i

    ' —начала более многоканальные барьеры.
    For i = 2 To nBars
        tmp = bars(i)
        j = i - 1

        Do While j >= 1
            If mCh(bars(j)) >= mCh(tmp) Then Exit Do

            bars(j + 1) = bars(j)
            j = j - 1
        Loop

        bars(j + 1) = tmp
    Next i

    For i = 1 To nBars
        barIdx = bars(i)
        bar220 = ѕитание220¬(barIdx)
        best = 0
        bestAfter = 2147483647

        For k = 1 To nRel
            ' Ѕарьер Ч только к реле того же напр€жени€ питани€
            ' (24 ¬/220 ¬): иначе барьер 24 ¬ уедет к реле 220 ¬ в другой
            ' шкаф, а проводитс€ он к реле 24 ¬.
            If mSep(barIdx) = mSep(bHead(relB(k))) And _
               bar220 = ѕитание220¬(bHead(relB(k))) Then
                If leftCh(k) >= mCh(barIdx) Then
                    afterCh = leftCh(k) - mCh(barIdx)

                    If afterCh < bestAfter Then
                        bestAfter = afterCh
                        best = k
                    End If
                End If
            End If
        Next k

        If best = 0 Then
            Err.Raise vbObjectError + 30, , _
                "Ѕарьер """ & mName(barIdx) & """ (" & _
                mCh(barIdx) & " кан., " & _
                IIf(bar220, "220 ¬", "24 ¬") & _
                ") не удалось назначить реле " & relName & _
                " того же напр€жени€ без превышени€ числа каналов." & _
                vbCrLf & "Ѕарьер прив€зываетс€ только к реле с тем же " & _
                "напр€жением питани€ (24 ¬/220 ¬)." & _
                vbCrLf & "ƒобавьте реле " & _
                IIf(bar220, "220 ¬", "24 ¬") & _
                " или проверьте Service!F."
        End If

        mBundle(barIdx) = relB(best)
        leftCh(best) = leftCh(best) - mCh(barIdx)
    Next i
End Sub

'=============================================================================
' –≈Ћ≈  ќЌ“–ќЋЋ≈–ј. Ќе поместивша€с€ св€зка не помечаетс€ зан€той
' контроллером; перебираютс€ следующие свободные св€зки, пока не размещено
' до want штук.
'=============================================================================

Private Sub «акрепить–еле«а онтроллером( _
    ByVal cabId As Long, ByVal relType As Long, _
    ByVal want As Long)

    Dim b As Long
    Dim gotCnt As Long

    gotCnt = 0
    If want <= 0 Then Exit Sub

    For b = 1 To gBundleCount
        If gotCnt >= want Then Exit For

        If Not bPlaced(b) And _
           bDioOwner(b) = 0 And _
           bCtrlCab(b) = 0 And _
           bKind(b) = "M" And _
           “ип—в€зки(b) = relType Then

            ' —начала св€зка целиком Ч на наименее загруженную рейку шкафа:
            ' так до 4 KDI и 4 KDO расход€тс€ по разным рейкам, а не набиваютс€ на первую.
            ' Ўтатный планировщик (с дроблением элементов) Ч только если
            ' св€зка не помещаетс€ на одну рейку целиком.
            If –азместить—в€зкуЌа—вободной–ейке(b, cabId) Then
                bCtrlCab(b) = cabId
                gotCnt = gotCnt + 1

            ElseIf –азместить—в€зку¬Ўкаф(b, cabId) Then
                bCtrlCab(b) = cabId
                gotCnt = gotCnt + 1
            End If
        End If
    Next b
End Sub

' ѕробует уложить св€зку реле контроллера ÷≈Ћ» ќћ на одну рейку шкафа P410:
' выбираетс€ наименее загруженна€ рейка (максимум свободного места), куда
' св€зка [–еле + его барьеры] влезает целиком. ≈сли такой рейки нет, ничего не
' размещаетс€: вызывающий код примен€ет обычный планировщик, вплоть
' до дроблени€ элементов св€зки по рейкам.
Private Function –азместить—в€зкуЌа—вободной–ейке( _
    ByVal bid As Long, ByVal cabId As Long) As Boolean

    Dim items() As Long
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim bestRail As Long
    Dim bestFree As Double
    Dim curFree As Double
    Dim totalLen As Double

    If bPlaced(bid) Then Exit Function
    If bDioOwner(bid) <> 0 Then Exit Function
    If ¬идЎкафа(cabId) <> bKind(bid) Then Exit Function

    ReDim items(1 To 16)
    —обрать—в€зку bid, items, n
    totalLen = —уммаƒлин(items, n)

    bestFree = -1

    For i = 1 To railCount
        If rCab(i) = cabId And rKind(i) = bKind(bid) Then
            curFree = rCap(i) - rUsed(i)

            If curFree < 0 Then curFree = 0

            If curFree + PLAN_EPS >= totalLen Then
                If curFree > bestFree Then
                    bestRail = i
                    bestFree = curFree
                End If
            End If
        End If
    Next i

    If bestRail = 0 Then Exit Function

    For j = 1 To n
        PlaceModule items(j), bestRail
    Next j

    bPlaced(bid) = True
    bCab(bid) = cabId
    –азместить—в€зкуЌа—вободной–ейке = True
End Function

'=============================================================================
' Ќј«Ќј„≈Ќ»≈ ќ—“ј“ ј –≈Ћ≈ ћќƒ”Ћяћ DIO
'=============================================================================

Private Function —вободноƒл€DIO(ByVal b As Long) As Boolean
    —вободноƒл€DIO = (Not bPlaced(b)) And _
                     bDioOwner(b) = 0 And _
                     bCtrlCab(b) = 0 And _
                     bKind(b) = "M"
End Function
Private Function Ўкаф— онтроллером»лиDIO( _
    ByVal cabId As Long) As Boolean

    Dim i As Long

    If cabCtrl(cabId) > 0 Then
        Ўкаф— онтроллером»лиDIO = True
        Exit Function
    End If

    For i = 1 To gTotalMods
        If mPlaced(i) Then
            If mGrpType(i) = TYP_DIO32 Or _
               mGrpType(i) = TYP_DIO64 Then

                If rCab(mRail(i)) = cabId Then
                    Ўкаф— онтроллером»лиDIO = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Private Function FreeRelaysForDio(ByVal relType As Long) As Long
    Dim b As Long

    For b = 1 To gBundleCount
        If —вободноƒл€DIO(b) Then
            If “ип—в€зки(b) = relType Then
                FreeRelaysForDio = FreeRelaysForDio + 1
            End If
        End If
    Next b
End Function

Private Sub AssignRelaysToDio( _
    ByVal dioIdx As Long, ByVal relType As Long, _
    ByVal qty As Long)

    Dim b As Long
    Dim assigned As Long

    If qty <= 0 Then Exit Sub

    For b = 1 To gBundleCount
        If —вободноƒл€DIO(b) Then
            If “ип—в€зки(b) = relType Then
                bDioOwner(b) = dioIdx
                assigned = assigned + 1

                If assigned = qty Then Exit For
            End If
        End If
    Next b

    If assigned <> qty Then
        Err.Raise vbObjectError + 31, , _
            "Ќе удалось закрепить все реле за " & mName(dioIdx) & "."
    End If
End Sub

Private Sub ReserveDioBundles()
    Dim i As Long
    Dim relayLimit As Long
    Dim availableDI As Long
    Dim availableDO As Long
    Dim takeDI As Long
    Dim takeDO As Long

    gLastDio = 0

    For i = 1 To gTotalMods
        If mGrpType(i) = TYP_DIO32 Or _
           mGrpType(i) = TYP_DIO64 Then
            gLastDio = i
        End If
    Next i

    For i = 1 To gTotalMods
        If mGrpType(i) = TYP_DIO32 Or _
           mGrpType(i) = TYP_DIO64 Then

            If mGrpType(i) = TYP_DIO64 Then
                relayLimit = RELAYS_PER_DIO64
            Else
                relayLimit = RELAYS_PER_DIO32
            End If

            ' ќстаток Ч после фактического размещени€ реле P410 и прошлых DIO.
            availableDI = FreeRelaysForDio(TYP_DI)
            availableDO = FreeRelaysForDio(TYP_DO)

            If i <> gLastDio Then
                If availableDI + availableDO < relayLimit Then
                    Err.Raise vbObjectError + 32, , _
                        "Ќедостаточно реле дл€ непоследней группы " & _
                        mName(i) & "." & vbCrLf & _
                        "Ќужно " & relayLimit & _
                        " реле KDI/KDO суммарно; свободно KDI x" & _
                        availableDI & ", KDO x" & availableDO & "."
                End If
            End If

            '  вот 4+4 или 2+2 нет: в группе допустима люба€ пропорци€ типов.
            takeDI = availableDI
            If takeDI > relayLimit Then takeDI = relayLimit

            takeDO = availableDO
            If takeDO > relayLimit - takeDI Then
                takeDO = relayLimit - takeDI
            End If

            AssignRelaysToDio i, TYP_DI, takeDI
            AssignRelaysToDio i, TYP_DO, takeDO
        End If
    Next i
End Sub

Private Sub —обрать—в€зку( _
    ByVal bid As Long, ByRef items() As Long, ByRef n As Long)

    Dim i As Long

    If bid < 1 Or bid > gBundleCount Then
        Err.Raise vbObjectError + 33, , _
            "Ќеверный номер св€зки реле."
    End If

    If bHead(bid) < 1 Then
        Err.Raise vbObjectError + 34, , _
            "ќбнаружена св€зка барьеров без реле."
    End If

    If bPlaced(bid) Then
        Err.Raise vbObjectError + 35, , _
            "ѕовторна€ попытка разместить св€зку реле."
    End If

    n = 0

    If mPlaced(bHead(bid)) Then
        Err.Raise vbObjectError + 36, , _
            "–еле из неразмещЄнной св€зки уже стоит в шкафу."
    End If

    ƒобавить¬—писок bHead(bid), items, n

    For i = 1 To gTotalMods
        If i <> bHead(bid) And mBundle(i) = bid Then
            If mPlaced(i) Then
                Err.Raise vbObjectError + 37, , _
                    "Ѕарьер уже размещЄн отдельно от своего реле."
            End If

            ƒобавить¬—писок i, items, n
        End If
    Next i

    If n > 2 Then
        —ортировать„астьѕоƒлине items, 2, n
    End If
End Sub

Private Function “ип—в€зки(ByVal bid As Long) As Long
    If bHead(bid) > 0 Then
        “ип—в€зки = mGrpType(bHead(bid))
    End If
End Function

Private Function »м€—в€зки(ByVal bid As Long) As String
    If bHead(bid) > 0 Then
        »м€—в€зки = mName(bHead(bid)) & " + барьеры"
    Else
        »м€—в€зки = "барьеры без реле"
    End If
End Function

'=============================================================================
' –ј«ћ≈ў≈Ќ»≈ Ќ≈ƒ≈Ћ»ћџ’ √–”ѕѕ
'=============================================================================

Private Function –азместить—в€зку¬Ўкаф( _
    ByVal bid As Long, ByVal cabId As Long) As Boolean

    Dim items() As Long
    Dim blocks() As Long
    Dim n As Long
    Dim j As Long
    Dim railsUsed As Long
    Dim wasSplit As Boolean
    Dim hitLimit As Boolean

    If bPlaced(bid) Then
        –азместить—в€зку¬Ўкаф = (bCab(bid) = cabId)
        Exit Function
    End If

    If bDioOwner(bid) <> 0 Then
        Err.Raise vbObjectError + 40, , _
            "–еле, закреплЄнное за DIO, нельз€ разместить отдельно."
    End If

    If ¬идЎкафа(cabId) <> bKind(bid) Then Exit Function

    ReDim items(1 To 16)
    —обрать—в€зку bid, items, n

    ReDim blocks(1 To n)

    For j = 1 To n
        blocks(j) = 1
    Next j

    If TryPlaceGroupInCab( _
        cabId, bKind(bid), items, blocks, n, 1, _
        railsUsed, wasSplit, hitLimit) Then

        bPlaced(bid) = True
        bCab(bid) = cabId
        –азместить—в€зку¬Ўкаф = True
    End If
End Function

Private Sub –азместить—в€зку(ByVal bid As Long)
    Dim c As Long
    Dim items() As Long
    Dim n As Long

    If bPlaced(bid) Then Exit Sub

    If bDioOwner(bid) <> 0 Then
        Err.Raise vbObjectError + 41, , _
            "—в€зку DIO нельз€ разместить отдельно."
    End If

    For c = 1 To cabCount
        If ¬идЎкафа(c) = bKind(bid) Then
            If bKind(bid) <> "M" Then
                If –азместить—в€зку¬Ўкаф(bid, c) Then Exit Sub

            ElseIf Not Ўкаф— онтроллером»лиDIO(c) Then
                If –азместить—в€зку¬Ўкаф(bid, c) Then Exit Sub
            End If
        End If
    Next c
    ƒобавитьЎкаф bKind(bid)

    If –азместить—в€зку¬Ўкаф(bid, cabCount) Then Exit Sub

    ReDim items(1 To 16)
    —обрать—в€зку bid, items, n

    Err.Raise vbObjectError + 42, , _
        "—в€зка """ & »м€—в€зки(bid) & """ (" & _
        Format(—уммаƒлин(items, n), "0") & _
        " мм) не помещаетс€ целиком даже в пустой шкаф." & _
        vbCrLf & "ѕроверьте B18, D18 и D19."
End Sub

Private Sub –азместить√руппуDIO( _
    ByVal modIdx As Long, ByRef bl() As Long, ByVal nb As Long)

    Dim items() As Long
    Dim blocks() As Long
    Dim tmp() As Long

    Dim n As Long
    Dim nBlk As Long
    Dim tn As Long
    Dim k As Long
    Dim j As Long
    Dim c As Long

    Dim railsUsed As Long
    Dim wasSplit As Boolean
    Dim hitLimit As Boolean

    ReDim items(1 To 32)
    ReDim blocks(1 To 32)
    ReDim tmp(1 To 16)

    ' —начала —ќЅ»–ј≈ћ ¬—ё группу; ничего пока не размещаем.
    n = 0
    nBlk = 1

    ƒобавить¬—писокЅлк modIdx, 1, items, blocks, n

    For k = 1 To nb
        If bDioOwner(bl(k)) <> modIdx Then
            Err.Raise vbObjectError + 43, , _
                "–еле назначено другому модулю DIO."
        End If

        —обрать—в€зку bl(k), tmp, tn
        nBlk = nBlk + 1

        For j = 1 To tn
            ƒобавить¬—писокЅлк tmp(j), nBlk, _
                                 items, blocks, n
        Next j
    Next k

    ' —уществующие шкафы провер€ютс€ первыми: шкафы P410 созданы раньше.
    For c = 1 To cabCount
        If ¬идЎкафа(c) = "M" Then
            If TryPlaceGroupInCab( _
                c, "M", items, blocks, n, nBlk, _
                railsUsed, wasSplit, hitLimit) Then

                ќтметить—в€зки bl, nb, c
                Exit Sub
            End If
        End If
    Next c

    ƒобавитьЎкаф "M"

    If TryPlaceGroupInCab( _
        cabCount, "M", items, blocks, n, nBlk, _
        railsUsed, wasSplit, hitLimit) Then

        ќтметить—в€зки bl, nb, cabCount
        Exit Sub
    End If

    ' hitLimit здесь Ч от последней попытки (пустой шкаф, свежий бюджет):
    ' 44 = исход не доказан (поиск упЄрс€ в лимит), иначе укладки точно нет.
    If hitLimit Then
        Err.Raise vbObjectError + 44, , _
            "ƒл€ группы """ & mName(modIdx) & _
            " + реле + барьеры"" достигнут предел поиска укладки."
    Else
        Err.Raise vbObjectError + 45, , _
            "√руппа """ & mName(modIdx) & _
            " + реле + барьеры"" (" & _
            Format(—уммаƒлин(items, n), "0") & _
            " мм) не помещаетс€ целиком даже в пустой шкаф " & _
            "на " & gRailsTotal & " рейках." & vbCrLf & _
            "ѕроверьте B18, D18 и D19."
    End If
End Sub

Private Sub ќтметить—в€зки( _
    ByRef bl() As Long, ByVal nb As Long, ByVal cabId As Long)

    Dim k As Long

    For k = 1 To nb
        bPlaced(bl(k)) = True
        bCab(bl(k)) = cabId
    Next k
End Sub

' Ё“јѕ 2.2а: все модули с зазором CLU22 Ч одним вызовом укладчика.
' ћодули идут подр€д (вплотную), затем их барьеры по убыванию ширины;
' весь блок стараетс€ лечь на одну рейку (меньше реек-зазоров), иначе
' укладчик распределит его по рейкам шкафа. ћультиплексоры сюда не
' вход€т: съЄмку (47) группируем только с AIO.1/AIO.3. ≈сли целиком
' не разместилось Ч ничего не размещаем: этап 2.2б расставит владельцев
' по одному (прежнее поведение), одиночные модули дождЄтс€ этап 3.
Private Sub –азместить÷епочку«азора()
    Dim items() As Long
    Dim blocks() As Long
    Dim n As Long
    Dim nMod As Long
    Dim idx As Long
    Dim k As Long
    Dim c As Long
    Dim j As Long
    Dim railsUsed As Long
    Dim wasSplit As Boolean
    Dim hitLimit As Boolean
    Dim plan() As Long
    Dim localLimit As Boolean
    Dim nodes As Long

    ReDim items(1 To 32)

    ' —начала все модули (подр€д), затем их барьеры: на рейке цепочка
    ' модулей не разрываетс€ элементами соседней группы.
    n = 0
    nMod = 0

    For idx = 1 To gTotalMods
        If Not mPlaced(idx) And Not mSep(idx) And _
           Not mIsBar(idx) And “ребует«азора(idx) Then

            ƒобавить¬—писок idx, items, n
            nMod = nMod + 1
        End If
    Next idx

    If nMod = 0 Then Exit Sub

    For idx = 1 To gTotalMods
        If Not mPlaced(idx) And Not mSep(idx) And _
           Not mIsBar(idx) And “ребует«азора(idx) Then

            For k = 1 To gTotalMods
                If mAnalogOwner(k) = idx And Not mPlaced(k) Then
                    ƒобавить¬—писок k, items, n
                End If
            Next k
        End If
    Next idx

    ' Ѕарьеры по убыванию ширины Ч как в аналоговой группе; стабильна€
    ' сортировка сохран€ет пор€док владельцев.
    If n > nMod Then
        —ортировать„астьѕоƒлине items, nMod + 1, n
    End If

    ReDim blocks(1 To n)

    For j = 1 To n
        blocks(j) = 1
    Next j

    ' “олько существующие шкафы: свежий шкаф создаст этап 2.2б, если
    ' цепочка не поместилась (иначе можно получить пустой шкаф в счЄте).
    ' ѕроход 1: целиком на одну рейку в любом шкафу, чтобы не дробитьс€
    ' в гр€зном первом шкафу при свободном следующем.
    For c = 1 To cabCount
        If ¬идЎкафа(c) = "M" Then
            If TryPlanBlocks( _
                c, "M", items, blocks, n, 1, _
                plan, localLimit, nodes) Then

                CommitPlan items, blocks, n, plan, railsUsed
                Exit Sub
            End If
        End If
    Next c

    ' ѕроход 2: с дроблением по рейкам, если на одну рейку нигде не влезло.
    For c = 1 To cabCount
        If ¬идЎкафа(c) = "M" Then
            If TryPlaceGroupInCab( _
                c, "M", items, blocks, n, 1, _
                railsUsed, wasSplit, hitLimit) Then

                Exit Sub
            End If
        End If
    Next c
End Sub

Private Sub –азместитьјналоговую√руппу( _
    ByRef items() As Long, ByVal n As Long, _
    ByVal headIdx As Long)

    Dim blocks() As Long
    Dim j As Long
    Dim c As Long
    Dim railsUsed As Long
    Dim wasSplit As Boolean
    Dim hitLimit As Boolean

    ReDim blocks(1 To n)

    For j = 1 To n
        blocks(j) = 1
    Next j

    ' ‘изический пор€док на рейке: модуль -> его мультиплексор (47) ->
    ' его барьеры. ”кладчику пор€док блоков безразличен, но CommitPlan
    ' ставит элементы на рейку именно в пор€дке items.
    ”пор€дочитьјналоговую√руппу items, n

    For c = 1 To cabCount
        If ¬идЎкафа(c) = "M" Then
            If TryPlaceGroupInCab( _
                c, "M", items, blocks, n, 1, _
                railsUsed, wasSplit, hitLimit) Then

                Exit Sub
            End If
        End If
    Next c

    ƒобавитьЎкаф "M"

    If TryPlaceGroupInCab( _
        cabCount, "M", items, blocks, n, 1, _
        railsUsed, wasSplit, hitLimit) Then

        Exit Sub
    End If

    '  ак в –азместить√руппуDIO: 46 Ч предел поиска на пустом шкафу, иначе 47.
    If hitLimit Then
        Err.Raise vbObjectError + 46, , _
            "Ќе удалось подобрать укладку дл€ модул€ """ & _
            mName(headIdx) & """ и его барьеров: " & _
            "достигнут предел поиска."
    Else
        Err.Raise vbObjectError + 47, , _
            "ћодуль """ & mName(headIdx) & _
            """ и его барьеры (" & _
            Format(—уммаƒлин(items, n), "0") & _
            " мм) не помещаютс€ целиком даже в пустой шкаф." & _
            vbCrLf & "ѕроверьте B18, D18 и D19."
    End If
End Sub

'=============================================================================
' ѕЋјЌ»–ќ¬ў»  –≈≈ . —начала ищет укладку целых блоков; если блоки не
' помещаютс€, разрешает распределить их элементы по разным рейкам ќƒЌќ√ќ
' шкафа. ѕлан фиксируетс€ только после успешной укладки ¬—≈… группы.
'=============================================================================

Private Function TryPlaceGroupInCab( _
    ByVal cabId As Long, ByVal kind As String, _
    ByRef items() As Long, ByRef blocks() As Long, _
    ByVal n As Long, ByVal nBlk As Long, _
    ByRef railsUsed As Long, ByRef wasSplit As Boolean, _
    ByRef hitLimit As Boolean) As Boolean

    Dim plan() As Long
    Dim singleBlocks() As Long
    Dim localLimit As Boolean
    Dim j As Long
    Dim nodes As Long

    railsUsed = 0
    wasSplit = False
    hitLimit = False

    If TryPlanBlocks( _
        cabId, kind, items, blocks, n, nBlk, _
        plan, localLimit, nodes) Then

        CommitPlan items, blocks, n, plan, railsUsed
        TryPlaceGroupInCab = True
        Exit Function
    End If

    If localLimit Then hitLimit = True

    If nBlk < n Then
        ' —в€зки приоритетны: дробитс€ по одному самый широкий составной
        ' блок, а остальные остаютс€ неразрывными [–еле + его барьеры].
        If TryPlacePartialSplit( _
            cabId, kind, items, blocks, n, nBlk, _
            railsUsed, hitLimit, nodes) Then

            wasSplit = True
            TryPlaceGroupInCab = True
            Exit Function
        End If

        ReDim singleBlocks(1 To n)

        For j = 1 To n
            singleBlocks(j) = j
        Next j

        If TryPlanBlocks( _
            cabId, kind, items, singleBlocks, n, n, _
            plan, localLimit, nodes) Then

            CommitPlan items, singleBlocks, n, _
                       plan, railsUsed

            wasSplit = True
            TryPlaceGroupInCab = True
            Exit Function
        End If

        If localLimit Then hitLimit = True
    End If
End Function

' «азор CLU22: план блоков допустим, если на каждую рейку, где блок с
' CLEARANCE_TAG садитс€ впервые (не rClu), приходитс€ сво€ рейка-зазор.
' ќбход блоков по возрастанию Ч как в CommitPlan: план провер€етс€ тем же
' пор€дком, что и фиксируетс€, поэтому кандидаты совпадают.
Private Function ѕланƒопустим—«азором( _
    ByRef blkHasClr() As Boolean, ByRef plan() As Long, _
    ByVal nBlk As Long) As Boolean

    Dim inPlan() As Boolean
    Dim taken() As Boolean
    Dim willClr() As Boolean
    Dim anyClr As Boolean
    Dim blk As Long
    Dim ri As Long
    Dim t As Long

    For blk = 1 To nBlk
        If blkHasClr(blk) Then
            anyClr = True
            Exit For
        End If
    Next blk

    If Not anyClr Then
        ѕланƒопустим—«азором = True
        Exit Function
    End If

    ReDim inPlan(1 To railCount)
    ReDim taken(1 To railCount)
    ReDim willClr(1 To railCount)

    For blk = 1 To nBlk
        If plan(blk) >= 1 And plan(blk) <= railCount Then
            inPlan(plan(blk)) = True
        End If
    Next blk

    For blk = 1 To nBlk
        If blkHasClr(blk) Then
            ri = plan(blk)

            If ri >= 1 And ri <= railCount Then
                If Not rClu(ri) And Not willClr(ri) Then
                    t = Ќайти–ейку«азора(ri, inPlan, taken)
                    If t = 0 Then Exit Function

                    taken(t) = True
                    willClr(ri) = True
                End If
            End If
        End If
    Next blk

    ѕланƒопустим—«азором = True
End Function

Private Function TryPlanBlocks( _
    ByVal cabId As Long, ByVal kind As String, _
    ByRef items() As Long, ByRef blocks() As Long, _
    ByVal n As Long, ByVal nBlk As Long, _
    ByRef plan() As Long, _
    ByRef hitLimit As Boolean, _
    ByRef nodes As Long) As Boolean

    Dim blkLen() As Double
    Dim railIds() As Long
    Dim freeCap() As Double
    Dim ord() As Long
    Dim blkHasClr() As Boolean
    Dim hasClr As Boolean

    Dim nRails As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim blk As Long
    Dim tmp As Long
    Dim best As Long

    Dim totalLen As Double
    Dim totalFree As Double
    Dim maxFree As Double
    Dim waste As Double
    Dim bestWaste As Double
    Dim greedyOK As Boolean

    hitLimit = False

    If n <= 0 Or nBlk <= 0 Then
        Err.Raise vbObjectError + 50, , _
            "ѕопытка спланировать пустую группу."
    End If

    If railCount <= 0 Then Exit Function

    ReDim blkLen(1 To nBlk)
    ReDim railIds(1 To railCount)
    ReDim freeCap(1 To railCount)
    ReDim plan(1 To nBlk)
    ReDim blkHasClr(1 To nBlk)

    hasClr = False

    For j = 1 To n
        If items(j) < 1 Or items(j) > gTotalMods Then
            Err.Raise vbObjectError + 51, , _
                "Ќеверный индекс модул€ при планировании."
        End If

        If mPlaced(items(j)) Then
            Err.Raise vbObjectError + 52, , _
                "√руппа содержит уже размещЄнный элемент: " & _
                mName(items(j)) & "."
        End If

        blk = blocks(j)

        If blk < 1 Or blk > nBlk Then
            Err.Raise vbObjectError + 53, , _
                "Ќеверный номер блока при планировании."
        End If

        blkLen(blk) = blkLen(blk) + mLen(items(j))
        totalLen = totalLen + mLen(items(j))

        If “ребует«азора(items(j)) Then
            blkHasClr(blk) = True
            hasClr = True
        End If
    Next j

    For i = 1 To railCount
        If rCab(i) = cabId And rKind(i) = kind Then
            nRails = nRails + 1
            railIds(nRails) = i

            freeCap(nRails) = rCap(i) - rUsed(i)
            If freeCap(nRails) < 0 Then freeCap(nRails) = 0

            totalFree = totalFree + freeCap(nRails)

            If freeCap(nRails) > maxFree Then
                maxFree = freeCap(nRails)
            End If
        End If
    Next i

    If nRails = 0 Then Exit Function
    If totalLen > totalFree + PLAN_EPS Then Exit Function

    ' ѕриоритет Ч вс€ группа на одной рейке.
    best = 0
    bestWaste = 1E+30

    For i = 1 To nRails
        waste = freeCap(i) - totalLen

        If waste >= -PLAN_EPS And waste < bestWaste Then
            best = i
            bestWaste = waste
        End If
    Next i

    If best <> 0 Then
        For blk = 1 To nBlk
            plan(blk) = railIds(best)
        Next blk

        ' ѕлан без наход€щейс€ рейки-зазора не годитс€ Ч продолжаем.
        If ѕланƒопустим—«азором(blkHasClr, plan, nBlk) Then
            TryPlanBlocks = True
            Exit Function
        End If
    End If

    For blk = 1 To nBlk
        If blkLen(blk) > maxFree + PLAN_EPS Then
            Exit Function
        End If
    Next blk

    ReDim ord(1 To nBlk)

    For blk = 1 To nBlk
        ord(blk) = blk
    Next blk

    For j = 2 To nBlk
        tmp = ord(j)
        k = j - 1

        Do While k >= 1
            If blkLen(ord(k)) >= blkLen(tmp) Then Exit Do

            ord(k + 1) = ord(k)
            k = k - 1
        Loop

        ord(k + 1) = tmp
    Next j

    ' Ѕыстра€ попытка best-fit decreasing.
    greedyOK = True

    For j = 1 To nBlk
        blk = ord(j)
        best = 0
        bestWaste = 1E+30

        For i = 1 To nRails
            waste = freeCap(i) - blkLen(blk)

            If waste >= -PLAN_EPS And waste < bestWaste Then
                best = i
                bestWaste = waste
            End If
        Next i

        If best = 0 Then
            greedyOK = False
            Exit For
        End If

        plan(blk) = railIds(best)
        freeCap(best) = freeCap(best) - blkLen(blk)
    Next j

    If greedyOK Then
        '  ак и вс€ группа на одной рейке: без зазора план не годитс€.
        If ѕланƒопустим—«азором(blkHasClr, plan, nBlk) Then
            TryPlanBlocks = True
            Exit Function
        End If
    End If

    ' ≈сли быстра€ попытка не нашла укладку Ч перебор комбинаций.
    If nBlk > PLAN_SEARCH_BLOCK_LIMIT Then
        hitLimit = True
        Exit Function
    End If

    For i = 1 To nRails
        freeCap(i) = rCap(railIds(i)) - rUsed(railIds(i))
        If freeCap(i) < 0 Then freeCap(i) = 0
    Next i

    For blk = 1 To nBlk
        plan(blk) = 0
    Next blk

    If SearchBlocks( _
        1, nBlk, ord, blkLen, railIds, nRails, _
        freeCap, plan, nodes, hitLimit, hasClr, blkHasClr) Then

        TryPlanBlocks = True
    End If
End Function

Private Function SearchBlocks( _
    ByVal level As Long, ByVal nBlk As Long, _
    ByRef ord() As Long, ByRef blkLen() As Double, _
    ByRef railIds() As Long, ByVal nRails As Long, _
    ByRef freeCap() As Double, ByRef plan() As Long, _
    ByRef nodes As Long, _
    ByRef hitLimit As Boolean, _
    ByVal hasClr As Boolean, ByRef blkHasClr() As Boolean) As Boolean

    Dim seenFree() As Double
    Dim seenCount As Long
    Dim duplicate As Boolean

    Dim blk As Long
    Dim i As Long
    Dim j As Long
    Dim startRail As Long

    If hitLimit Then Exit Function

    nodes = nodes + 1

    If nodes > PLAN_NODE_LIMIT Then
        hitLimit = True
        Exit Function
    End If

    If level > nBlk Then
        ' «азор CLU22 зависит от конкретных реек: план провер€етс€ на
        ' листе перебора; без CLU22 в группе Ч как раньше, сразу True.
        If hasClr Then
            SearchBlocks = ѕланƒопустим—«азором(blkHasClr, plan, nBlk)
        Else
            SearchBlocks = True
        End If
        Exit Function
    End If

    blk = ord(level)
    ReDim seenFree(1 To nRails)

    ' Ѕлоки одинаковой ширины идут в ord подр€д: перестановки равноценны,
    ' поэтому рейки перебираютс€ начина€ с рейки предыдущего такого блока.
    startRail = 1

    ' — CLU22 остатки реек не взаимозамен€емы (зазор зависит от рейки),
    ' поэтому отсечение одинаковых блоков выключаетс€.
    If level > 1 And Not hasClr Then
        If Abs(blkLen(blk) - blkLen(ord(level - 1))) <= PLAN_EPS Then
            For i = 1 To nRails
                If railIds(i) = plan(ord(level - 1)) Then
                    startRail = i
                    Exit For
                End If
            Next i
        End If
    End If

    For i = startRail To nRails
        If freeCap(i) + PLAN_EPS >= blkLen(blk) Then
            duplicate = False

            ' –авные остатки не означают равной пригодности под зазор:
            ' при CLU22 дедупликаци€ реек выключаетс€.
            If Not hasClr Then
                For j = 1 To seenCount
                    If Abs(freeCap(i) - seenFree(j)) <= PLAN_EPS Then
                        duplicate = True
                        Exit For
                    End If
                Next j
            End If

            If Not duplicate Then
                If Not hasClr Then
                    seenCount = seenCount + 1
                    seenFree(seenCount) = freeCap(i)
                End If

                freeCap(i) = freeCap(i) - blkLen(blk)
                plan(blk) = railIds(i)

                If SearchBlocks( _
                    level + 1, nBlk, ord, blkLen, _
                    railIds, nRails, freeCap, plan, _
                    nodes, hitLimit, hasClr, blkHasClr) Then

                    SearchBlocks = True
                    Exit Function
                End If

                plan(blk) = 0
                freeCap(i) = freeCap(i) + blkLen(blk)

                If hitLimit Then Exit Function
            End If
        End If
    Next i
End Function

' ћ€гкое дробление группы: св€зки остаютс€ ÷≈Ћџћ» настолько, насколько это
' возможно. ‘аза 1 Ч дробитс€ ровно ќƒ»Ќ составной блок, по очереди от самого
' широкого (остальные св€зки [–еле + его барьеры] целы). ‘аза 2 Ч к самому
' широкому блоку добавл€етс€ следующий по ширине, и так далее. ≈сли ни один
' вариант не уложилс€, вызывающий код переходит к штатному дроблению на
' отдельные элементы.
Private Function TryPlacePartialSplit( _
    ByVal cabId As Long, ByVal kind As String, _
    ByRef items() As Long, ByRef blocks() As Long, _
    ByVal n As Long, ByVal nBlk As Long, _
    ByRef railsUsed As Long, _
    ByRef hitLimit As Boolean, _
    ByRef nodes As Long) As Boolean

    Dim part() As Long
    Dim blkMap() As Long
    Dim blkCnt() As Long
    Dim blkLen() As Double
    Dim done() As Boolean
    Dim tried() As Boolean
    Dim plan() As Long

    Dim blk As Long
    Dim best As Long
    Dim nextId As Long
    Dim partN As Long
    Dim phase As Long
    Dim nTry As Long
    Dim j As Long

    Dim localLimit As Boolean

    If nBlk < 2 Then Exit Function

    ReDim blkCnt(1 To nBlk)
    ReDim blkLen(1 To nBlk)
    ReDim done(1 To nBlk)
    ReDim tried(1 To nBlk)
    ReDim blkMap(1 To nBlk)

    For j = 1 To n
        blk = blocks(j)

        If blk < 1 Or blk > nBlk Then Exit Function

        blkCnt(blk) = blkCnt(blk) + 1
        blkLen(blk) = blkLen(blk) + mLen(items(j))
    Next j

    For phase = 1 To 2
        For blk = 1 To nBlk
            done(blk) = False
            tried(blk) = False
        Next blk

        For nTry = 1 To nBlk
            best = 0

            For blk = 1 To nBlk
                If blkCnt(blk) > 1 And Not tried(blk) Then
                    If best = 0 Then
                        best = blk
                    ElseIf blkLen(blk) > blkLen(best) + PLAN_EPS Then
                        best = blk
                    End If
                End If
            Next blk

            If best = 0 Then Exit For

            tried(best) = True

            ' ‘аза 1 дробит по одному блоку, фаза 2 накапливает их.
            If phase = 1 Then
                For blk = 1 To nBlk
                    done(blk) = False
                Next blk
            End If

            done(best) = True

            ' ‘аза 2, шаг 1 Ч тот же вариант, что шаг 1 фазы 1 (раздроблен
            ' только самый широкий блок). ѕовтор ничего не даЄт, но тратит
            ' сквозной бюджет узлов: на трудной группе это лишние узлы
            ' вплоть до ошибки 44/46. ‘аза 2 начинаетс€ со второго блока.
            If phase = 1 Or nTry > 1 Then
                ' ¬ариант блоков: раздробленные Ч по элементам, остальные целиком.
                nextId = 0

                For blk = 1 To nBlk
                    blkMap(blk) = 0

                    If blkCnt(blk) > 0 And Not done(blk) Then
                        nextId = nextId + 1
                        blkMap(blk) = nextId
                    End If
                Next blk

                ReDim part(1 To n)
                partN = nextId

                For j = 1 To n
                    If done(blocks(j)) Then
                        partN = partN + 1
                        part(j) = partN
                    Else
                        part(j) = blkMap(blocks(j))
                    End If
                Next j

                ' ÷елых блоков не осталось Ч это штатный фоллбэк вызывающего.
                If partN >= n Then Exit For

                If TryPlanBlocks( _
                    cabId, kind, items, part, n, partN, _
                    plan, localLimit, nodes) Then

                    CommitPlan items, part, n, plan, railsUsed
                    TryPlacePartialSplit = True
                    Exit Function
                End If

                ' ѕредел поиска уже достигнут: следующие варианты дороже.
                If localLimit Then
                    hitLimit = True
                    Exit Function
                End If
            End If
        Next nTry
    Next phase
End Function

Private Sub CommitPlan( _
    ByRef items() As Long, ByRef blocks() As Long, _
    ByVal n As Long, ByRef plan() As Long, _
    ByRef railsUsed As Long)

    Dim seenRails() As Boolean
    Dim blkHasClr() As Boolean
    Dim inPlan() As Boolean
    Dim taken() As Boolean
    Dim j As Long
    Dim ri As Long
    Dim nBlk As Long
    Dim blk As Long
    Dim t As Long

    ReDim seenRails(1 To railCount)
    railsUsed = 0

    For j = 1 To n
        ri = plan(blocks(j))

        If ri < 1 Or ri > railCount Then
            Err.Raise vbObjectError + 54, , _
                "ѕланировщик вернул неверный номер рейки."
        End If

        PlaceModule items(j), ri

        If Not seenRails(ri) Then
            seenRails(ri) = True
            railsUsed = railsUsed + 1
        End If
    Next j

    ' «азоры CLU22: обход блоков по возрастанию Ч как в проверке плана
    ' (ѕланƒопустим—«азором), поэтому рейки-зазоры совпадают с проверкой.
    nBlk = 0

    For j = 1 To n
        If blocks(j) > nBlk Then nBlk = blocks(j)
    Next j

    If nBlk = 0 Then Exit Sub

    ReDim blkHasClr(1 To nBlk)
    ReDim inPlan(1 To railCount)
    ReDim taken(1 To railCount)

    For j = 1 To n
        If “ребует«азора(items(j)) Then blkHasClr(blocks(j)) = True
    Next j

    For blk = 1 To nBlk
        If plan(blk) >= 1 And plan(blk) <= railCount Then
            inPlan(plan(blk)) = True
        End If
    Next blk

    For blk = 1 To nBlk
        If blkHasClr(blk) Then
            ri = plan(blk)

            If ri >= 1 And ri <= railCount Then
                If Not rClu(ri) Then
                    rClu(ri) = True
                    t = Ќайти–ейку«азора(ri, inPlan, taken)

                    If t > 0 Then
                        taken(t) = True
                        rClear(t) = True
                        rCap(t) = 0
                    End If
                End If
            End If
        End If
    Next blk
End Sub

'=============================================================================
' ѕ–ќ¬≈– », —ѕ»— », ќƒ»Ќќ„Ќџ≈ ЁЋ≈ћ≈Ќ“џ
'=============================================================================

Private Sub ѕроверить–азмещение()
    Dim i As Long
    Dim b As Long
    Dim owner As Long
    Dim cabId As Long
    Dim sumLen() As Double
    Dim cntRail() As Long
    Dim tol As Double
    Dim c As Long
    Dim nClu As Long
    Dim nClr As Long

    For i = 1 To gTotalMods
        If Not mPlaced(i) Then
            Err.Raise vbObjectError + 60, , _
                "ќсталс€ неразмещЄнный элемент: " & _
                mName(i) & " (индекс " & i & ")."
        End If

        If mRail(i) < 1 Or mRail(i) > railCount Then
            Err.Raise vbObjectError + 61, , _
                "” размещЄнного элемента нет корректной рейки."
        End If

    Next i

    ' ¬ладелец провер€етс€ отдельным проходом: его индекс может быть больше
    ' текущего, и в первом проходе его рейка ещЄ не проверена Ч mRail(owner)=0
    ' дал бы Ђошибка VBA 9ї вместо кода 60/61.
    For i = 1 To gTotalMods
        owner = mAnalogOwner(i)

        If owner > 0 Then
            If rCab(mRail(i)) <> rCab(mRail(owner)) Then
                Err.Raise vbObjectError + 62, , _
                    "јналоговый модуль и его барьер оказались " & _
                    "в разных шкафах."
            End If
        End If
    Next i

    For b = 1 To gBundleCount
        If Not bPlaced(b) Or bCab(b) < 1 Then
            Err.Raise vbObjectError + 63, , _
                "Ќе размещена св€зка """ & »м€—в€зки(b) & """."
        End If

        cabId = bCab(b)
        If bCtrlCab(b) = 0 And bDioOwner(b) = 0 And bKind(b) = "M" Then
            If Ўкаф— онтроллером»лиDIO(cabId) Then
                Err.Raise vbObjectError + 76, , _
                    "–еле без назначени€ попало в шкаф с P410 или DIO."
            End If
        End If

        For i = 1 To gTotalMods
            If mBundle(i) = b Then
                If rCab(mRail(i)) <> cabId Then
                    Err.Raise vbObjectError + 64, , _
                        "—в€зка """ & »м€—в€зки(b) & _
                        """ разорвана между шкафами."
                End If
            End If
        Next i

        If bDioOwner(b) > 0 Then
            If rCab(mRail(bDioOwner(b))) <> cabId Then
                Err.Raise vbObjectError + 65, , _
                    "DIO и назначенное ему реле оказались " & _
                    "в разных шкафах."
            End If

            If bCtrlCab(b) > 0 Then
                Err.Raise vbObjectError + 66, , _
                    "ќдно реле одновременно назначено P410 и DIO."
            End If
        End If

        If bCtrlCab(b) > 0 Then
            If bCtrlCab(b) <> cabId Then
                Err.Raise vbObjectError + 67, , _
                    "–еле контроллера размещено не в шкафу P410."
            End If

            If cabCtrl(cabId) <= 0 Then
                Err.Raise vbObjectError + 68, , _
                    "–еле назначено шкафу без P410."
            End If
        End If
    Next b

    ' »нвариант рейки: суммарна€ ширина размещЄнных элементов не может
    ' превышать полезную длину рейки. —умма считаетс€ независимо по
    ' элементам, а не по накопленному учЄту, поэтому проверка ловит и
    ' расхождение rUsed с суммой ширин. ƒопуск PLAN_EPS на элемент Ч
    ' PlaceModule допускает такое превышение Ємкости дл€ последнего элемента.
    If railCount >= 1 Then
        ReDim sumLen(1 To railCount)
        ReDim cntRail(1 To railCount)

        For i = 1 To gTotalMods
            sumLen(mRail(i)) = sumLen(mRail(i)) + mLen(i)
            cntRail(mRail(i)) = cntRail(mRail(i)) + 1
        Next i

        For i = 1 To railCount
            tol = PLAN_EPS * (cntRail(i) + 1)

            If sumLen(i) > rCap(i) + tol Then
                Err.Raise vbObjectError + 77, , _
                    "–ейка " & i & " шкафа " & rCab(i) & _
                    " переполнена: " & Format(sumLen(i), "0") & _
                    " мм при Ємкости " & Format(rCap(i), "0") & " мм."
            End If

            If Abs(sumLen(i) - rUsed(i)) > tol Then
                Err.Raise vbObjectError + 78, , _
                    "”чЄт зан€тости рейки " & i & " разошЄлс€ с суммой " & _
                    "ширины элементов: " & Format(rUsed(i), "0") & _
                    " мм против " & Format(sumLen(i), "0") & " мм."
            End If
        Next i
    End If

    ' «азор CLU22: в каждом шкафу число CLU22-реек равно числу реек-зазоров
    ' (зазор назначаетс€ атомарно с первой посадкой CLU22 Ч см. CommitPlan).
    For c = 1 To cabCount
        nClu = 0
        nClr = 0

        For i = 1 To railCount
            If rCab(i) = c Then
                If rClu(i) Then nClu = nClu + 1
                If rClear(i) Then nClr = nClr + 1
            End If
        Next i

        If nClu <> nClr Then
            Err.Raise vbObjectError + 79, , _
                "«азор CLU22: в шкафу " & c & " CLU22-реек: " & nClu & _
                ", реек-зазоров: " & nClr & "."
        End If
    Next c
End Sub

Private Sub –азместитьќдиночный(ByVal idx As Long)
    Dim kind As String
    Dim ri As Long
    Dim inPlan() As Boolean
    Dim taken() As Boolean
    Dim t As Long

    If mPlaced(idx) Then Exit Sub

    kind = IIf(mSep(idx), "S", "M")
    ri = Ќайти–ейку(kind, mLen(idx), idx)

    If ri = 0 Then
        ƒобавитьЎкаф kind
        ri = Ќайти–ейку(kind, mLen(idx), idx)
    End If

    If ri = 0 Then
        Err.Raise vbObjectError + 69, , _
            "Ќе найдено место дл€ """ & mName(idx) & _
            """ даже в новом шкафу."
    End If

    PlaceModule idx, ri

    ' «азор CLU22: рейка найдена с учЄтом зазора Ч назначаем его так же,
    ' как в CommitPlan (несовпадение поймает инвариант 79).
    If “ребует«азора(idx) And Not rClu(ri) Then
        rClu(ri) = True
        ReDim inPlan(1 To railCount)
        ReDim taken(1 To railCount)
        t = Ќайти–ейку«азора(ri, inPlan, taken)

        If t > 0 Then
            taken(t) = True
            rClear(t) = True
            rCap(t) = 0
        End If
    End If
End Sub

Private Sub PlaceModule(ByVal idx As Long, ByVal ri As Long)
    If idx < 1 Or idx > gTotalMods Then
        Err.Raise vbObjectError + 70, , _
            "Ќеверный индекс размещаемого элемента."
    End If

    If mPlaced(idx) Then
        Err.Raise vbObjectError + 71, , _
            "ѕовторное размещение элемента: " & _
            mName(idx) & "."
    End If

    If ri < 1 Or ri > railCount Then
        Err.Raise vbObjectError + 72, , _
            "Ќе найдена рейка дл€ """ & mName(idx) & """."
    End If

    If rUsed(ri) + mLen(idx) > rCap(ri) + PLAN_EPS Then
        Err.Raise vbObjectError + 73, , _
            "ѕереполнение рейки шкафа " & rCab(ri) & _
            " элементом """ & mName(idx) & """." & vbCrLf & _
            "—вободно " & _
            Format(rCap(ri) - rUsed(ri), "0") & _
            " мм, требуетс€ " & _
            Format(mLen(idx), "0") & " мм."
    End If

    mRail(idx) = ri
    mPos(idx) = rUsed(ri)
    rUsed(ri) = rUsed(ri) + mLen(idx)
    mPlaced(idx) = True
End Sub

Private Sub ƒобавить¬—писок( _
    ByVal idx As Long, ByRef items() As Long, ByRef n As Long)

    n = n + 1

    If n > UBound(items) Then
        ReDim Preserve items(1 To n + 32)
    End If

    items(n) = idx
End Sub

Private Sub ƒобавить¬—писокЅлк( _
    ByVal idx As Long, ByVal blk As Long, _
    ByRef items() As Long, ByRef blocks() As Long, _
    ByRef n As Long)

    n = n + 1

    If n > UBound(items) Then
        ReDim Preserve items(1 To n + 32)
        ReDim Preserve blocks(1 To n + 32)
    End If

    items(n) = idx
    blocks(n) = blk
End Sub

Private Function ≈сть¬—емействе( _
    ByVal fam As Long, ByVal barriers As Boolean) As Boolean

    Dim i As Long

    For i = 1 To gTotalMods
        If mFam(i) = fam And mIsBar(i) = barriers Then
            ≈сть¬—емействе = True
            Exit Function
        End If
    Next i
End Function

' ≈сть барьеры общего пула AI/AO (строка 52) и TC-модуль с выходами AO:
' при D13=NO такие барьеры сад€тс€ на эти выходы (Ё“јѕ 2.2).
Private Function Ѕарьеры52Ќа¬ыходахTC() As Boolean
    Dim i As Long
    Dim hasBar As Boolean
    Dim hasAO As Boolean

    For i = 1 To gTotalMods
        If mIsBar(i) Then
            If mAnDir(i) = DIR_AI_AO Then hasBar = True
        ElseIf mFam(i) = FAM_TC Then
            If mCapAO(i) > 0 Then hasAO = True
        End If
    Next i

    Ѕарьеры52Ќа¬ыходахTC = hasBar And hasAO
End Function

Private Sub —ортировать„астьѕоƒлине( _
    ByRef items() As Long, _
    ByVal firstIdx As Long, ByVal lastIdx As Long)

    Dim i As Long
    Dim j As Long
    Dim tmp As Long

    If firstIdx >= lastIdx Then Exit Sub

    For i = firstIdx + 1 To lastIdx
        tmp = items(i)
        j = i - 1

        Do While j >= firstIdx
            If mLen(items(j)) >= mLen(tmp) Then Exit Do

            items(j + 1) = items(j)
            j = j - 1
        Loop

        items(j + 1) = tmp
    Next i
End Sub

' ѕор€док элементов аналоговой группы на рейке физический: модуль, затем его
' мультиплексор (строка 47), затем барьеры. ”кладчик ставит элементы на
' рейку в пор€дке items (CommitPlan), а пор€док блоков ему безразличен,
' поэтому перестановка ни на укладку, ни на еЄ стоимость не вли€ет.
' ѕерестановка устойчива€: сортировка барьеров по ширине сохран€етс€.
Private Sub ”пор€дочитьјналоговую√руппу( _
    ByRef items() As Long, ByVal n As Long)

    Dim sorted() As Long
    Dim j As Long
    Dim m As Long

    If n < 2 Then Exit Sub

    ReDim sorted(1 To n)
    m = 0

    For j = 1 To n
        If Not mIsBar(items(j)) And Not mIsMux(items(j)) Then
            m = m + 1
            sorted(m) = items(j)
        End If
    Next j

    For j = 1 To n
        If mIsMux(items(j)) Then
            m = m + 1
            sorted(m) = items(j)
        End If
    Next j

    For j = 1 To n
        If mIsBar(items(j)) Then
            m = m + 1
            sorted(m) = items(j)
        End If
    Next j

    For j = 1 To n
        items(j) = sorted(j)
    Next j
End Sub

Private Function —уммаƒлин( _
    ByRef items() As Long, ByVal n As Long) As Double

    Dim j As Long

    For j = 1 To n
        —уммаƒлин = —уммаƒлин + mLen(items(j))
    Next j
End Function

Private Function “ребует«азора(ByVal idx As Long) As Boolean
    If idx < 1 Or idx > gTotalMods Then Exit Function

    “ребует«азора = _
        InStr(1, mName(idx), CLEARANCE_TAG, vbTextCompare) > 0
End Function

' –ейка-зазор дл€ рейки ri в еЄ шкафу: пуста€, не зан€та€ планом (inPlan),
' не зональна€ (rCtrl/rSwitch), не CLU22-рейка, ещЄ не назначенна€ (taken).
' ѕредпочтение: сосед сверху, сосед снизу, остальные рейки той же стороны,
' затем противоположной; при равном предпочтении Ч меньший индекс.
Private Function Ќайти–ейку«азора( _
    ByVal ri As Long, ByRef inPlan() As Boolean, _
    ByRef taken() As Boolean) As Long

    Dim cab As Long
    Dim side As String
    Dim sidx As Long
    Dim pref As Long
    Dim bestPref As Long
    Dim best As Long
    Dim t As Long

    cab = rCab(ri)
    side = rSide(ri)
    sidx = rSideIdx(ri)
    best = 0
    bestPref = 5

    For t = 1 To railCount
        If rCab(t) = cab And t <> ri Then
            If rUsed(t) <= PLAN_EPS And Not rClear(t) And _
               Not rClu(t) And Not rCtrl(t) And Not rSwitch(t) And _
               Not inPlan(t) And Not taken(t) Then

                If rSide(t) <> side Then
                    pref = 4
                ElseIf rSideIdx(t) = sidx - 1 Then
                    pref = 1
                ElseIf rSideIdx(t) = sidx + 1 Then
                    pref = 2
                Else
                    pref = 3
                End If

                If pref < bestPref Then
                    best = t
                    bestPref = pref
                End If
            End If
        End If
    Next t

    Ќайти–ейку«азора = best
End Function

' –ейка дл€ одиночного элемента: перва€ подход€ща€ по kind и длине. ћодулю
' с зазором CLU22 нужна сво€ рейка-зазор, если на рейке ещЄ нет CLU22 Ч
' иначе зазор уже оплачен и не ищетс€.
Private Function Ќайти–ейку( _
    ByVal kind As String, ByVal length As Double, _
    ByVal idx As Long) As Long

    Dim i As Long
    Dim inPlan() As Boolean
    Dim taken() As Boolean

    ReDim inPlan(1 To railCount)
    ReDim taken(1 To railCount)

    For i = 1 To railCount
        If rKind(i) = kind Then
            If rUsed(i) + length <= rCap(i) + PLAN_EPS Then
                If Not “ребует«азора(idx) Or rClu(i) Then
                    Ќайти–ейку = i
                    Exit Function
                End If

                If Ќайти–ейку«азора(i, inPlan, taken) <> 0 Then
                    Ќайти–ейку = i
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Private Function ¬идЎкафа(ByVal cabId As Long) As String
    Dim i As Long

    For i = 1 To railCount
        If rCab(i) = cabId Then
            ¬идЎкафа = rKind(i)
            Exit Function
        End If
    Next i
End Function

'=============================================================================
' —ќ«ƒјЌ»≈ Ў ј‘ќ¬ » –≈≈ 
'=============================================================================

Private Sub –асширитьћассивы–еек(ByVal need As Long)
    Dim newSize As Long

    newSize = UBound(rCab)
    If newSize >= need Then Exit Sub

    Do While newSize < need
        newSize = newSize * 2
    Loop

    ReDim Preserve rCab(1 To newSize)
    ReDim Preserve rKind(1 To newSize)
    ReDim Preserve rSide(1 To newSize)
    ReDim Preserve rSideIdx(1 To newSize)
    ReDim Preserve rCap(1 To newSize)
    ReDim Preserve rUsed(1 To newSize)
    ReDim Preserve rPhys(1 To newSize)
    ReDim Preserve rCtrl(1 To newSize)
    ReDim Preserve rSwitch(1 To newSize)
    ReDim Preserve rClear(1 To newSize)
    ReDim Preserve rClu(1 To newSize)
    ReDim Preserve cabCtrl(1 To newSize)
End Sub

Private Sub ƒобавитьЎкаф(ByVal kind As String)
    Dim frontN As Long
    Dim backN As Long
    Dim kk As Long
    Dim firstRail As Long
    Dim nThis As Long
    Dim placedC As Long
    Dim doneSw As Long
    Dim i As Long

    –асширитьћассивы–еек railCount + gRailsTotal + 4

    cabCount = cabCount + 1
    cabCtrl(cabCount) = 0
    firstRail = railCount + 1

    ' ¬ј∆Ќќ: frontN + backN = D18.
    ' ƒополнительных реек дл€ шкафа S не создаЄм.
    If gTwoSided Then
        frontN = gRailsTotal \ 2
        backN = gRailsTotal \ 2
    Else
        frontN = gRailsTotal
        backN = 0
    End If

    For kk = 1 To frontN
        railCount = railCount + 1

        rCab(railCount) = cabCount
        rKind(railCount) = kind
        rSide(railCount) = "F"
        rSideIdx(railCount) = kk

        rPhys(railCount) = gRailLen
        rCap(railCount) = gRailLen * (1 - gFreeFrac)
        rUsed(railCount) = 0
        rCtrl(railCount) = False
        rSwitch(railCount) = False
        rClear(railCount) = False
        rClu(railCount) = False
    Next kk

    For kk = 1 To backN
        railCount = railCount + 1

        rCab(railCount) = cabCount
        rKind(railCount) = kind
        rSide(railCount) = "B"
        rSideIdx(railCount) = kk

        rPhys(railCount) = gRailLen
        rCap(railCount) = gRailLen * (1 - gFreeFrac)
        rUsed(railCount) = 0
        rCtrl(railCount) = False
        rSwitch(railCount) = False
        rClear(railCount) = False
        rClu(railCount) = False
    Next kk

    If railCount - firstRail + 1 <> gRailsTotal Then
        Err.Raise vbObjectError + 80, , _
            "„исло созданных реек не совпадает с D18."
    End If

    ' ¬ерхн€€ зона резервируетс€ немедленно при создании шкафа P410.
    If kind = "M" And gCtrlRemain > 0 Then
        nThis = gCtrlPerBlock
        If gCtrlRemain < nThis Then nThis = gCtrlRemain

        placedC = 0
        doneSw = 0

        For i = firstRail To railCount
            If rSide(i) = "F" Then
                If placedC < nThis Then
                    rCtrl(i) = True
                    rCap(i) = rCap(i) - CTRL_ZONE_MM
                    placedC = placedC + 1

                Else
                    If SWITCH_RESERVE_ALL_RAILS Or _
                       doneSw < SWITCH_RAILS Then

                        rSwitch(i) = True
                        rCap(i) = rCap(i) - CTRL_ZONE_MM
                        doneSw = doneSw + 1
                    End If
                End If

            ElseIf rSide(i) = "B" And _
                   SWITCH_RESERVE_BACK_RAILS Then

                rSwitch(i) = True
                rCap(i) = rCap(i) - CTRL_ZONE_MM
            End If

            If rCap(i) < 0 Then rCap(i) = 0
        Next i

        If placedC <> nThis Then
            Err.Raise vbObjectError + 81, , _
                "Ќе хватило фронтальных реек дл€ P410."
        End If

        cabCtrl(cabCount) = nThis
        gCtrlRemain = gCtrlRemain - nThis
    End If
End Sub

'=============================================================================
' „“≈Ќ»≈ ƒјЌЌџ’ »  Ћј——»‘» ј÷»я
'=============================================================================

Private Function ƒа(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function

    ƒа = (UCase$(Trim$(CStr(v))) = "YES")
End Function

Private Function ¬—писке( _
    ByVal r As Long, ByVal lst As String) As Boolean

    ¬—писке = (InStr( _
        1, "," & Replace(lst, " ", "") & ",", _
        "," & CStr(r) & ",") > 0)
End Function

Private Function —емейство(ByVal r As Long) As Long
    If ¬—писке(r, FAM_TC_MOD) Or _
       ¬—писке(r, FAM_TC_BAR) Then

        —емейство = FAM_TC

    ElseIf ¬—писке(r, FAM_AI_MOD) Or _
           ¬—писке(r, FAM_AI_BAR) Then

        —емейство = FAM_AI

    ElseIf ¬—писке(r, FAM_DIO_REL) Or _
           ¬—писке(r, FAM_DIO_BAR) Then

        —емейство = FAM_DIO
    End If
End Function

' Ѕарьер садитс€ на каналы реле или аналогового модул€ по своему семейству.
' —трока 47 (мультиплексор) барьером Ќ≈ €вл€етс€: семейства у неЄ нет, а
' каналов она не занимает Ч параллельна€ съЄмка, 0 каналов из общего пула.
Private Function ЁтоЅарьер(ByVal r As Long) As Boolean
    ЁтоЅарьер = ¬—писке(r, FAM_TC_BAR) Or _
                ¬—писке(r, FAM_AI_BAR) Or _
                ¬—писке(r, FAM_DIO_BAR)
End Function

Private Function Ётоћультиплексор(ByVal r As Long) As Boolean
    Ётоћультиплексор = ¬—писке(r, ROWS_MUX)
End Function

Private Function ќпределить“ип( _
    ByVal r As Long, ByVal nm As String) As Long

    If ¬—писке(r, ROWS_KDI) Then
        ќпределить“ип = TYP_DI
        Exit Function
    End If

    If ¬—писке(r, ROWS_KDO) Then
        ќпределить“ип = TYP_DO
        Exit Function
    End If

    If ¬—писке(r, ROWS_DIO) Then
        If InStr(1, nm, "32", vbTextCompare) > 0 Then
            ќпределить“ип = TYP_DIO32

        ElseIf InStr(1, nm, "64", vbTextCompare) > 0 Then
            ќпределить“ип = TYP_DIO64

        Else
            ќпределить“ип = TYP_DIO64

            gWarn = gWarn & vbCrLf & _
                "  Х —трока " & r & " (""" & nm & _
                """): не найдено 32/64; прин€то DIO64."
        End If
    End If
End Function

Private Function Ќормализовать»м€(ByVal nm As String) As String
    Dim s As String
    Dim i As Long
    Dim delimiters As String

    s = UCase$(nm)
    delimiters = "-._/\(),:;+"

    For i = 1 To Len(delimiters)
        s = Replace(s, Mid$(delimiters, i, 1), " ")
    Next i

    Do While InStr(1, s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop

    Ќормализовать»м€ = " " & Trim$(s) & " "
End Function

' Ќапр€жение питани€ элемента св€зки: True Ч 220 ¬, False Ч 24 ¬.
' –еле Ч по строке (34/36 Ч 220 ¬, 35/37 Ч 24 ¬), см. ROWS_RELAY_220.
' Ѕарьер DIO Ч по наименованию: подстрока Ђ220ї Ч 220 ¬, иначе (Ђ24ї
' или без напр€жени€) Ч 24 ¬. Ѕарьер прив€зываетс€ только к реле с тем
' же напр€жением Ч см. ‘ормировать—в€зки“ипа.
Private Function ѕитание220¬(ByVal idx As Long) As Boolean
    If mIsBar(idx) Then
        ѕитание220¬ = (InStr(1, UCase$(mName(idx)), "220") > 0)
    Else
        ѕитание220¬ = ¬—писке(mRow(idx), ROWS_RELAY_220)
    End If
End Function

Private Function “ипЅарьераDIO( _
    ByVal r As Long, ByVal nm As String) As Long

    Dim s As String
    Dim hasDI As Boolean
    Dim hasDO As Boolean

    ' —троки 54Ц55 относ€тс€ к KDI.
    If r <> 53 Then
        “ипЅарьераDIO = TYP_DI
        Exit Function
    End If

    s = Ќормализовать»м€(nm)

    hasDI = (InStr(1, s, " KDI ") > 0 Or _
             InStr(1, s, " DI ") > 0 Or _
             InStr(1, s, " NAMUR") > 0 Or _
             InStr(1, s, " „ј—“") > 0 Or _
             InStr(1, s, " ¬’") > 0 Or _
             InStr(1, s, " FREQ") > 0)

    hasDO = (InStr(1, s, " KDO ") > 0 Or _
             InStr(1, s, " DO ") > 0 Or _
             InStr(1, s, " ¬џ’") > 0)

    If hasDI And Not hasDO Then
        “ипЅарьераDIO = TYP_DI
    ElseIf hasDO And Not hasDI Then
        “ипЅарьераDIO = TYP_DO
    Else
        ' Ќапример, ЂЋѕј-340-100ї: назначим экземпл€ры после чтени€ AA10.
        “ипЅарьераDIO = TYP_NONE
    End If
End Function

Private Sub –аспределитьќбщиеЅарьерыDIO(ByVal sigAA10 As Double)
    Dim i As Long
    Dim remainingDO As Double

    remainingDO = sigAA10

    ' ”читываем барьеры, €вно обозначенные как KDO.
    For i = 1 To gTotalMods
        If mIsBar(i) And mFam(i) = FAM_DIO Then
            If mBarType(i) = TYP_DO Then
                remainingDO = remainingDO - mCh(i)
            End If
        End If
    Next i

    ' ”ниверсальные барьеры строки 53: сначала под DO (AA10), остальные Ч под KDI.
    For i = 1 To gTotalMods
        If mIsBar(i) And mFam(i) = FAM_DIO Then
            If mBarType(i) = TYP_NONE Then
                If mRow(i) <> 53 Then
                    Err.Raise vbObjectError + 75, , _
                        "Ќе определЄн тип барьера DIO в строке " & mRow(i) & "."
                End If

                If remainingDO > PLAN_EPS Then
                    mBarType(i) = TYP_DO
                    remainingDO = remainingDO - mCh(i)
                Else
                    mBarType(i) = TYP_DI
                End If
            End If
        End If
    Next i
End Sub


'=============================================================================
' јЌјЋќ√ќ¬џ≈ Ѕј–№≈–џ: ®ћ ќ—“№ ћќƒ”Ћ≈… » –ј—ѕ–≈ƒ≈Ћ≈Ќ»≈
'=============================================================================

' ѕерва€ строка Service, где E = nm и D = категори€.
' ƒопускаетс€ 0 каналов (модуль не поддерживает это направление).
Private Function  аналыѕо атегории( _
    ByVal wsS As Worksheet, ByVal nm As String, _
    ByVal cat As String, ByRef found As Boolean) As Long

    Dim lastRow As Long
    Dim r As Long
    Dim key As String
    Dim v As Variant
    Dim nameValue As Variant
    Dim catValue As Variant
    Dim d As Double

    found = False
    key = Ќорм»м€Service(nm)
    If Len(key) = 0 Then Exit Function

    lastRow = wsS.Cells(wsS.Rows.count, SVC_COL_NAME).End(xlUp).Row

    For r = 1 To lastRow
        nameValue = wsS.Cells(r, SVC_COL_NAME).Value2
        catValue = wsS.Cells(r, SVC_COL_CAT).Value2

        If Not IsError(nameValue) And Not IsError(catValue) Then
            If Ќорм»м€Service(CStr(nameValue)) = key And _
               Ќорм атегори€(CStr(catValue)) = cat Then

                v = wsS.Cells(r, SVC_COL_CH).Value2

                If Not IsError(v) And Not IsEmpty(v) Then
                    If IsNumeric(v) Then
                        d = CDbl(v)

                        If d >= 0 And d <= MAX_LONG And d = Fix(d) Then
                             аналыѕо атегории = CLng(d)
                            found = True
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Next r
End Function

Private Function Ќорм атегори€(ByVal s As String) As String
    s = Ќорм»м€Service(s)

    Do While InStr(1, s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop

    Ќорм атегори€ = s
End Function

Private Sub ®мкостьјналогћодул€( _
    ByVal wsS As Worksheet, ByVal nm As String, _
    ByVal rowIn1 As Long, _
    ByRef capAI As Long, ByRef capAO As Long)

    Dim fAI As Boolean
    Dim fAO As Boolean

    capAI =  аналыѕо атегории(wsS, nm, SVC_CAT_AI, fAI)
    capAO =  аналыѕо атегории(wsS, nm, SVC_CAT_AO, fAO)

    If Not fAI And Not fAO Then
        capAI = ANALOG_CH_DEFAULT
        capAO = 0

        gWarn = gWarn & vbCrLf & _
            "  Х """ & nm & """ (строка " & rowIn1 & _
            "): нет в Service с категорией module AI/AO; " & _
            "прин€то AI x" & ANALOG_CH_DEFAULT & " кан."
    End If
End Sub

' Ќаправление определ€етс€ только номером строки (им€ не используетс€).
Private Function ЌаправлениејналогЅарьера( _
    ByVal r As Long) As Long

    If ¬—писке(r, ROWS_BAR_AI_AO) Then
        ЌаправлениејналогЅарьера = DIR_AI_AO
    Else
        ' TC/RTD и RTD>AI относ€тс€ к входным каналам.
        ЌаправлениејналогЅарьера = DIR_AI
    End If
End Function

' Ќазначает свободные элементы модул€м с подход€щими каналами: аналоговые
' барьеры семейства fam направлени€ dirType. ћультиплексор (строка 47) здесь
' не участвует: это параллельна€ съЄмка с 0 каналов, еЄ размещает
' –аспределитьћультиплексоры.
'  ритерий: минимальна€ загрузка (used + ch) / cap после назначени€.
' ѕри равенстве Ч модуль с меньшим числом назначенных элементов, затем больший.
' Ѕарьерам без подход€щих каналов Ч предупреждение (размест€тс€ отдельно).
Private Sub –аспределитьјналоговыеЅарьеры( _
    ByVal fam As Long, ByVal dirType As Long)

    Dim mods() As Long
    Dim bars() As Long
    Dim capA() As Long
    Dim usedA() As Long
    Dim cntA() As Long

    Dim nMod As Long
    Dim nBar As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim tmp As Long
    Dim curCap As Long
    Dim ch As Long
    Dim best As Long

    Dim score As Double
    Dim bestScore As Double
    Dim totalCap As Double
    Dim totalNeed As Double
    Dim overflow As Double

    Dim better As Boolean
    Dim countOld As Boolean
    Dim oldAI As Long
    Dim oldCnt As Long
    Dim groupName As String
    Dim itemsName As String

    If gTotalMods <= 0 Then Exit Sub

    ReDim mods(1 To gTotalMods)
    ReDim bars(1 To gTotalMods)
    ReDim capA(1 To gTotalMods)
    ReDim usedA(1 To gTotalMods)
    ReDim cntA(1 To gTotalMods)

    If dirType = DIR_AI_AO Then
        groupName = "AI/AO"
        itemsName = "барьеров"

    ElseIf fam = FAM_TC Then
        groupName = "TC/RTD"
        itemsName = "барьеров"

    Else
        groupName = "AI, включа€ RTD>AI"
        itemsName = "барьеров"
    End If

    For i = 1 To gTotalMods
        If mIsBar(i) And Not mPlaced(i) And Not mSep(i) And _
           mFam(i) = fam And mAnDir(i) = dirType And _
           mAnalogOwner(i) = 0 Then

            nBar = nBar + 1
            bars(nBar) = i
            totalNeed = totalNeed + mCh(i)
        End If
    Next i

    ' ѕул модулей: аналоговые модули со свободными каналами нужного
    ' направлени€ (барьеры строки 52 дел€т общий пул AI/AO).
    For i = 1 To gTotalMods
        If Not mPlaced(i) And Not mSep(i) And _
           Not mIsBar(i) And Not mIsMux(i) Then

            curCap = 0

            If dirType = DIR_AI_AO Then

                Select Case mFam(i)
                    Case FAM_AI
                        curCap = mCapAI(i) + mCapAO(i)

                    Case FAM_TC
                        ' “емпературные входы зан€ты строками
                        ' 49-50: общему пулу доступны только
                        ' выходы AO этого модул€.
                        curCap = mCapAO(i)
                End Select

            ElseIf mFam(i) = fam Then

                curCap = mCapAI(i)
            End If

            If curCap > 0 Then
                nMod = nMod + 1
                mods(nMod) = i
                capA(nMod) = curCap
                totalCap = totalCap + curCap
            End If
        End If
    Next i

    If nBar = 0 Then Exit Sub

    If nMod = 0 Then
        gWarn = gWarn & vbCrLf & _
            "  Х " & groupName & _
            ": у модулей нет подход€щих каналов. " & _
            "Ѕарьеры (" & nBar & _
            " шт.) будут размещены отдельно."

        Exit Sub
    End If

    ' ”читываем ранее назначенные элементы: в общем пуле AI/AO часть входов AI
    ' уже зан€та RTD>AI, а температурные барьеры выходы AO температурного
    ' модул€ не занимают. —трока 51 подключаетс€ только ко входам AI,
    ' поэтому еЄ вклад в общий пул ограничен mCapAI: выходы AO остаютс€ свободными,
    ' а превышение прохода 51 не дублируетс€ в overflow прохода 52.
    For k = 1 To nMod
        oldAI = 0
        oldCnt = 0

        For i = 1 To gTotalMods

            If mAnalogOwner(i) = mods(k) Then

                If dirType = DIR_AI_AO Then
                    ' P0-1: в общем пуле oldAI считают только по проходу 2
                    ' (строка 51, RTD>AI Ч входы AI). ћультиплексор (строка
                    ' 47) Ч параллельна€ съЄмка, 0 каналов, в oldAI не входит.
                    countOld = (mIsBar(i) And mFam(i) = FAM_AI And _
                                mAnDir(i) = DIR_AI)
                Else
                    countOld = (mFam(i) = fam And _
                                mAnDir(i) = dirType)
                End If

                If countOld Then
                    oldAI = oldAI + mCh(i)
                    oldCnt = oldCnt + 1
                End If
            End If
        Next i

        ' oldAI tracks ONLY Pass 2 (row 51, RTD>AI) channels, which consume AI inputs exclusively.
        ' Cap at mCapAI so an AI-only overflow does not eat into AO outputs
        ' or double-report warnings. Row 47 (HART MUX) is a parallel tap
        ' consuming 0 module channels and is intentionally excluded.
        If dirType = DIR_AI_AO Then
            ' —вободный остаток дл€ строки 52: Max(0, mCapAI - oldAI) + mCapAO.
            If oldAI > mCapAI(mods(k)) Then
                oldAI = mCapAI(mods(k))
            End If
        End If

        usedA(k) = oldAI
        cntA(k) = oldCnt
        totalNeed = totalNeed + oldAI
    Next k

    For i = 2 To nBar
        tmp = bars(i)
        j = i - 1

        Do While j >= 1
            If mCh(bars(j)) >= mCh(tmp) Then Exit Do

            bars(j + 1) = bars(j)
            j = j - 1
        Loop

        bars(j + 1) = tmp
    Next i

    ' Ќазначение элементов: барьер или мультиплексор Ч ровно одному владельцу.
    For i = 1 To nBar
        ch = mCh(bars(i))
        best = 0
        bestScore = 1E+30

        ' —начала ищем назначение без превышени€ Ємкости.
        For k = 1 To nMod
            If capA(k) - usedA(k) >= ch Then

                score = (usedA(k) + ch) / capA(k)
                better = False

                If best = 0 Then
                    better = True

                ElseIf score < bestScore - PLAN_EPS Then
                    better = True

                ElseIf Abs(score - bestScore) <= PLAN_EPS Then

                    If cntA(k) < cntA(best) Then
                        better = True

                    ElseIf cntA(k) = cntA(best) And _
                           capA(k) > capA(best) Then

                        better = True
                    End If
                End If

                If better Then
                    best = k
                    bestScore = score
                End If
            End If
        Next k

        ' ≈сли назначить без превышени€ не удалось Ч условное распределение,
        ' после назначени€ будет выдано предупреждение.
        If best = 0 Then
            bestScore = 1E+30

            For k = 1 To nMod
                score = (usedA(k) + ch) / capA(k)

                If score < bestScore Then
                    best = k
                    bestScore = score
                End If
            Next k
        End If

        mAnalogOwner(bars(i)) = mods(best)
        usedA(best) = usedA(best) + ch
        cntA(best) = cntA(best) + 1
    Next i

    For k = 1 To nMod
        If usedA(k) > capA(k) Then
            overflow = overflow + usedA(k) - capA(k)
        End If
    Next k

    If overflow > 0 Then
        gWarn = gWarn & vbCrLf & _
            "  Х " & groupName & _
            ": учтено " & itemsName & " на " & _
            Format(totalNeed, "0") & " кан.; " & _
            "Ємкость модулей Ч " & _
            Format(totalCap, "0") & " кан. " & _
            "ѕревышение по отдельным модул€м: " & _
            Format(overflow, "0") & " кан. " & _
            "–азмещение выполнено условно; " & _
            "проверьте количество модулей и распределение каналов."
    End If
End Sub

' ѕроход 3 (Ё“јѕ 2.2): Hart-мультиплексор (строка 47) Ч параллельна€ съЄмка
' с AI/AO-сигналов, из каналов модулей не занимает ни одного (0 каналов).
'  аждый экземпл€р прив€зываетс€ к владельцу Ч аналоговому модулю 28-32 Ч
' и размещаетс€ в том же шкафу: группой с владельцем (Ё“јѕ 2.2), а инвариант
' Ђвладелец и элемент в одном шкафуї провер€ет ѕроверить–азмещение.
' ¬ладелец Ч “ќЋ№ ќ модуль AIO.1/AIO.3: с остальными аналоговыми модул€ми
' (AIO.2.32 и др.) съЄмку не группируют. –аспределение детерминированное
' и сбалансированное: модулю с наименьшим числом прив€занных
' мультиплексоров; при равенстве Ч с наименьшей суммарной шириной
' прив€занных; затем Ч по пор€дку индексов, чтобы съЄмки не
' набивались на один модуль/рейку. Ќет ни одного AIO.1/AIO.3 Ч ошибка 85:
' расчЄт прерываетс€ (сирот-предупреждений больше нет).
Private Sub –аспределитьћультиплексоры()
    Dim i As Long
    Dim k As Long
    Dim best As Long
    Dim nMod As Long
    Dim nMux As Long
    Dim mods() As Long
    Dim muxCnt() As Long
    Dim muxLen() As Double

    If gTotalMods <= 0 Then Exit Sub

    ReDim mods(1 To gTotalMods)
    ReDim muxCnt(1 To gTotalMods)
    ReDim muxLen(1 To gTotalMods)

    ' ¬озможные владельцы Ч “ќЋ№ ќ модули AIO.1/AIO.3 (строки 28-32,
    ' TC/RTD и AI/AO): не барьеры, не мультиплексоры, не размещЄнные и не
    ' отделЄнные. AIO.2.32 и прочие аналоговые модули под съЄмку не идут.
    For i = 1 To gTotalMods
        If Not mPlaced(i) And Not mSep(i) And _
           Not mIsBar(i) And Not mIsMux(i) Then

            If mFam(i) = FAM_TC Or mFam(i) = FAM_AI Then
                If Ётоƒопустимый¬ладелецћультиплексора(mName(i)) Then
                    nMod = nMod + 1
                    mods(nMod) = i
                End If
            End If
        End If
    Next i

    ' ¬се съЄмки без владельца считаем заранее: число входит в текст
    ' ошибки 85.
    For i = 1 To gTotalMods
        If mIsMux(i) And Not mPlaced(i) And Not mSep(i) And _
           mAnalogOwner(i) = 0 Then
            nMux = nMux + 1
        End If
    Next i

    For i = 1 To gTotalMods
        If mIsMux(i) And Not mPlaced(i) And Not mSep(i) And _
           mAnalogOwner(i) = 0 Then

            If nMod = 0 Then
                ' —ъЄмку группировать можно только с AIO.1/AIO.3 Ч
                ' других владельцев нет: конфигураци€ невалидна.
                Err.Raise vbObjectError + 85, , _
                    "Hart-мультиплексоры (строка 47, " & nMux & _
                    " шт.): нет модулей ј– —400.AIO.1 или ј– —400.AIO.3 Ч " & _
                    "съЄмку можно группировать только с ними. ƒобавьте " & _
                    "такие модули (строки 28-32) либо уберите строку 47."
            End If

            ' Ќаименьшее число прив€занных; при равенстве Ч наименьша€
            ' суммарна€ ширина прив€занных; затем Ч меньший индекс.
            best = 1
            For k = 2 To nMod
                If muxCnt(k) < muxCnt(best) Then
                    best = k
                ElseIf muxCnt(k) = muxCnt(best) Then
                    If muxLen(k) < muxLen(best) - PLAN_EPS Then
                        best = k
                    ElseIf Abs(muxLen(k) - muxLen(best)) <= PLAN_EPS And _
                           mods(k) < mods(best) Then
                        best = k
                    End If
                End If
            Next k

            mAnalogOwner(i) = mods(best)
            muxCnt(best) = muxCnt(best) + 1
            muxLen(best) = muxLen(best) + mLen(i)
        End If
    Next i
End Sub

' ѕринимает короткое им€ AIO.1/AIO.3 и полное с префиксом ј– —400.
' “очка после номера семейства исключает ложное совпадение с AIO.10 и т.п.
Private Function Ётоƒопустимый¬ладелецћультиплексора( _
    ByVal nm As String) As Boolean

    Dim key As String

    key = UCase$(Trim$(nm))
    If Left$(key, Len(MUX_OWNER_MANUFACTURER_PREFIX)) = _
       MUX_OWNER_MANUFACTURER_PREFIX Then
        key = Mid$(key, Len(MUX_OWNER_MANUFACTURER_PREFIX) + 1)
    End If

    Ётоƒопустимый¬ладелецћультиплексора = _
        (Left$(key, Len(MUX_OWNER_PREFIX_AIO1)) = _
            MUX_OWNER_PREFIX_AIO1 Or _
         Left$(key, Len(MUX_OWNER_PREFIX_AIO3)) = _
            MUX_OWNER_PREFIX_AIO3)
End Function

Private Function Ќорм»м€Service(ByVal nm As String) As String
    Ќорм»м€Service = UCase$( _
        Trim$(Replace(nm, ChrW$(160), " ")))
End Function

Private Function Ўирина»зService( _
    ByVal wsS As Worksheet, ByVal nm As String, _
    ByVal fallback As Double, ByVal rowIn1 As Long) As Double

    Dim lastRow As Long
    Dim r As Long
    Dim key As String
    Dim v As Variant
    Dim nameValue As Variant

    key = Ќорм»м€Service(nm)

    If Len(key) > 0 Then
        lastRow = wsS.Cells( _
            wsS.Rows.count, SVC_COL_NAME).End(xlUp).Row

        For r = 1 To lastRow
            nameValue = wsS.Cells(r, SVC_COL_NAME).Value2

            If Not IsError(nameValue) Then
                If Ќорм»м€Service(CStr(nameValue)) = key Then
                    v = wsS.Cells(r, SVC_COL_WIDTH).Value2

                    If Not IsError(v) Then
                        If IsNumeric(v) Then
                            If CDbl(v) > 0 Then
                                Ўирина»зService = CDbl(v)
                                Exit Function
                            End If
                        End If
                    End If
                End If
            End If
        Next r
    End If

    gWarn = gWarn & vbCrLf & _
        "  Х """ & nm & """ (строка " & rowIn1 & _
        "): нет положительной ширины в Service!H; " & _
        "вз€то " & fallback & " мм."

    Ўирина»зService = fallback
End Function

Private Function  аналы»зService( _
    ByVal wsS As Worksheet, ByVal nm As String, _
    ByVal fallback As Long, ByVal rowIn1 As Long, _
    ByVal what As String) As Long

    Dim lastRow As Long
    Dim r As Long
    Dim key As String
    Dim v As Variant
    Dim nameValue As Variant
    Dim d As Double

    key = Ќорм»м€Service(nm)

    If Len(key) > 0 Then
        lastRow = wsS.Cells( _
            wsS.Rows.count, SVC_COL_NAME).End(xlUp).Row

        For r = 1 To lastRow
            nameValue = wsS.Cells(r, SVC_COL_NAME).Value2

            If Not IsError(nameValue) Then
                If Ќорм»м€Service(CStr(nameValue)) = key Then
                    v = wsS.Cells(r, SVC_COL_CH).Value2

                    If Not IsError(v) Then
                        If IsNumeric(v) Then
                            d = CDbl(v)

                            If d > 0 And d <= MAX_LONG Then
                                If d = Fix(d) Then
                                     аналы»зService = CLng(d)
                                    Exit Function
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Next r
    End If

    gWarn = gWarn & vbCrLf & _
        "  Х """ & nm & """ (строка " & rowIn1 & _
        "): нет целого положительного числа каналов " & _
        "в Service!F; прин€то " & fallback & _
        " кан. на " & what & "."

     аналы»зService = fallback
End Function

Private Function „итать ол( _
    ByVal ws As Worksheet, ByVal r As Long) As Long

    ' —ам факт разбора текста отмечает ѕроверитьячейку ол.
    „итать ол =  ол»з«начени€(ws.Range(COL_QTY & r).Value2)
End Function

'  оличество из значени€ €чейки столбца D. –азбор общий с D18 и €чейками
' сигналов: IsNumeric -> CDbl, иначе „исло»з“екста, дробь режетс€ Fix,
' диапазон ограничен MAX_LONG. ќшибка €чейки, пуста€ €чейка и булево дают
' 0 Ч строка не участвует. ќтрицательное количество Ч тоже 0.
' ¬ыделено из „итать ол, чтобы самопроверка в Excel гон€ла те же векторы,
' что tools/parse-spec.py, не трога€ лист.
Private Function  ол»з«начени€(ByVal v As Variant) As Long
     ол»з«начени€ = »звлечь„исло(v)

    If  ол»з«начени€ < 0 Then  ол»з«начени€ = 0
End Function

' —толбец D об€зан содержать число. ≈сли там текст, количество берЄтс€ из
' первой группы цифр Ч и об€зательно попадает в предупреждение, чтобы тиха€
' подмена (или тихий пропуск строки) не осталась незаметной. „исло, пуста€
' €чейка, пробелы и ошибка Ч молча; на строку одно сообщение.  оличество
' больше MAX_QTY (числом или текстом) Ч ошибка 29: опечатка вроде 1000000
' вместо 10 иначе дала бы Overflow, Out of memory или многочасовой расчЄт.
Private Sub ѕроверитьячейку ол(ByVal ws As Worksheet, ByVal r As Long)
    Dim v As Variant
    Dim t As String
    Dim q As Long

    v = ws.Range(COL_QTY & r).Value2

    If IsError(v) Then Exit Sub
    If IsEmpty(v) Then Exit Sub

    q = „итать ол(ws, r)

    If q > MAX_QTY Then
        Err.Raise vbObjectError + 29, , _
            "—трока " & r & ", столбец " & COL_QTY & ": количество " & _
            q & " больше предела " & MAX_QTY & " шт. на строку." & _
            vbCrLf & "ѕроверьте €чейку Ч похоже на опечатку."
    End If

    If IsNumeric(v) Then Exit Sub

    t = Trim$(CStr(v))
    If Len(t) = 0 Then Exit Sub

    If q > 0 Then
        gWarn = gWarn & vbCrLf & _
            "  Х —трока " & r & ", столбец " & COL_QTY & _
            ": количество записано текстом (""" & t & """); " & _
            "прин€то " & q & "."
    Else
        gWarn = gWarn & vbCrLf & _
            "  Х —трока " & r & ", столбец " & COL_QTY & _
            ": """ & t & """ Ч не число; строка не участвует в расчЄте."
    End If
End Sub

' D21 ЂЎкафовї Ч формула-оценка листа Ђ1ї (от неЄ считает D45): после
' успешного расчЄта в неЄ пишетс€ фактическое число шкафов раскладки.
' “олько при подписи ЂЎкафовї в C21, чтобы не затереть чужую €чейку;
' защищЄнный лист Ч предупреждение, а не ошибка: раскладка уже готова.
Private Sub «аписать„ислоЎкафов(ByVal ws As Worksheet, ByVal n As Long)
    Dim lbl As Variant
    Dim errText As String

    lbl = ws.Range(ADDR_CAB_LABEL).Value2

    If IsError(lbl) Then Exit Sub
    If UCase$(Trim$(CStr(lbl))) <> UCase$(CAB_LABEL) Then Exit Sub

    On Error Resume Next
    Err.Clear
    ws.Range(ADDR_CAB_COUNT).Value2 = n
    errText = Err.Description
    On Error GoTo 0

    If Len(errText) > 0 Then
        gWarn = gWarn & vbCrLf & _
            "  Х " & ADDR_CAB_COUNT & " не обновлена (" & errText & _
            "); шкафов по раскладке: " & n & "."
    End If
End Sub

' –езерв D19: дол€ свободного места на рейке. „исло > 1 Ч проценты
' (20 -> 0.2), <= 1 Ч дол€ (0.2 -> 0.2). ѕоэтому 1 Ч это 100 %, а не 1 %:
' и числом, и текстом (Ђ1 %ї) даЄт 0.9 после ограничени€; 1 % задаЄтс€
' только долей 0.01. ќтрицательное -> 0, всЄ >= 90 % -> 0.9 (clamped).
' wasText Ч значение было непустым нечисловым текстом (вызывающий предупреждает).
' ¬ыделено из —оздать онфигуратор, чтобы правило гон€лось векторами в Excel
' и в tools/parse-spec.py: поведение здесь намеренно сохранено, а не Ђисправленої.
Private Function –езервƒол€(ByVal v As Variant, _
    ByRef wasText As Boolean, ByRef clamped As Boolean, _
    ByRef wasOne As Boolean) As Double

    Dim fv As Double
    Dim t As String

    fv = 0
    wasText = False
    clamped = False
    wasOne = False

    If Not IsError(v) And Not IsEmpty(v) Then
        If IsNumeric(v) Then
            fv = CDbl(v)
        Else
            t = Trim$(CStr(v))
            wasText = Len(t) > 0
            If wasText Then fv = „исло»з“екста(t)
        End If
    End If

    If fv > 1 Then
        –езервƒол€ = fv / 100#
    Else
        –езервƒол€ = fv
    End If

    If –езервƒол€ < 0 Then –езервƒол€ = 0

    If –езервƒол€ >= 0.9 Then
        –езервƒол€ = 0.9
        clamped = True
    End If

    ' –овно единица Ч сама€ часта€ ошибка ввода: имели в виду 1 %, а по
    ' правилу D19 это 100 %. ќтдельный признак, чтобы предупреждение
    ' назвало причину, а не только следствие (Ђограничен 90 %ї).
    wasOne = Abs(fv - 1) < PLAN_EPS
End Function

Private Function „итать„исло( _
    ByVal ws As Worksheet, ByVal addr As String) As Double

    Dim v As Variant

    v = ws.Range(addr).Value2

    If IsError(v) Or IsEmpty(v) Then Exit Function

    If IsNumeric(v) Then
        „итать„исло = CDbl(v)
    Else
        „итать„исло = „исло»з“екста(CStr(v))
    End If

    If „итать„исло < 0 Then „итать„исло = 0
End Function

Private Function ќчистить»м€( _
    ByVal s As String, ByVal r As Long) As String

    Dim p As Long
    Dim pref As String

    pref = "ј– —400."
    p = InStr(1, s, pref, vbTextCompare)

    If p > 0 Then
        ќчистить»м€ = Trim$(Mid$(s, p + Len(pref)))
    Else
        ќчистить»м€ = Trim$(s)
    End If

    If Len(ќчистить»м€) = 0 Then
        ќчистить»м€ = "Mod" & r
    End If
End Function

' „исло из текста. ѕравила (локаль не участвует: цифры накапливаютс€
' арифметически). ¬екторы сверки Ч tools/parse-spec.py:
'   - нормализаци€: NBSP U+00A0 и тонкие пробелы U+2009/U+200A/U+202F ->
'     обычный пробел, минус U+2212 -> Ђ-ї;
'   - Ђ-ї/Ђ+ї в начале строки или после пробела Ч знак; дефис внутри
'     наименовани€ (ЂLPA-340-100ї) знаком не считаетс€;
'   - одиночный пробел между цифрами Ч разделитель групп разр€дов, если
'     дальше ровно 3 цифры (Ђ1 500ї, Ђ1 500 000ї; перва€ группа Ч 1-3);
'   - Ђ,ї и Ђ.ї Ч всегда дес€тичный разделитель (Ђ1,500ї = 1,5);
'   - текст после числа игнорируетс€ (Ђ2000 ммї = 2000, Ђ5 шт 160ї = 5);
'   - если цифр нет Ч 0. –анние Exit Function возвращают 0 Ч значение
'     Double по умолчанию, €вного присваивани€ нет.
Private Function „исло»з“екста(ByVal s As String) As Double
    Dim n As Long
    Dim i As Long
    Dim c As String
    Dim d As Double
    Dim scale As Double
    Dim intDigits As Long
    Dim groups As Long
    Dim decSeen As Boolean
    Dim neg As Boolean
    Dim signOK As Boolean

    s = Replace(s, ChrW$(160), " ")
    s = Replace(s, ChrW$(8239), " ")
    s = Replace(s, ChrW$(8201), " ")
    s = Replace(s, ChrW$(8202), " ")
    s = Replace(s, ChrW$(8722), "-")

    n = Len(s)
    If n = 0 Then Exit Function

    i = 1

    Do While i <= n
        c = Mid$(s, i, 1)

        If c >= "0" And c <= "9" Then
            Exit Do
        End If

        If c = "-" Or c = "+" Then
            If i = 1 Then
                signOK = True
            Else
                signOK = (Mid$(s, i - 1, 1) = " ")
            End If

            If signOK And i < n Then
                If Mid$(s, i + 1, 1) >= "0" Then
                    If Mid$(s, i + 1, 1) <= "9" Then
                        neg = (c = "-")
                        i = i + 1
                        Exit Do
                    End If
                End If
            End If
        End If

        i = i + 1
    Loop

    If i > n Then Exit Function

    ' ÷ела€ часть и группы разр€дов через пробел.
    Do While i <= n
        c = Mid$(s, i, 1)

        If c >= "0" And c <= "9" Then
            d = d * 10# + CDbl(AscW(c) - 48)
            intDigits = intDigits + 1
            i = i + 1

        ElseIf c = " " Then
            If Not ≈сть√руппа–азр€дов(s, i, n, intDigits, groups) Then
                Exit Do
            End If

            i = i + 1
            d = d * 1000#
            d = d + CDbl(AscW(Mid$(s, i, 1)) - 48) * 100#
            d = d + CDbl(AscW(Mid$(s, i + 1, 1)) - 48) * 10#
            d = d + CDbl(AscW(Mid$(s, i + 2, 1)) - 48)
            intDigits = 0
            groups = groups + 1
            i = i + 3

        ElseIf c = "," Or c = "." Then
            decSeen = True
            i = i + 1
            Exit Do

        Else
            Exit Do
        End If
    Loop

    If decSeen Then
        scale = 10#

        Do While i <= n
            c = Mid$(s, i, 1)

            If c < "0" Or c > "9" Then Exit Do

            d = d + CDbl(AscW(c) - 48) / scale
            scale = scale * 10#
            i = i + 1
        Loop
    End If

    If neg Then d = -d

    „исло»з“екста = d
End Function

' ѕробел на позиции i раздел€ет группы разр€дов, если дальше идут ровно
' 3 цифры, не продолженные цифрой (перва€ группа Ч 1-3). –анние выходы
' возвращают False Ч значение Boolean по умолчанию.
Private Function ≈сть√руппа–азр€дов( _
    ByVal s As String, ByVal i As Long, ByVal n As Long, _
    ByVal intDigits As Long, ByVal groups As Long) As Boolean

    Dim d1 As String
    Dim d2 As String
    Dim d3 As String

    If i + 3 > n Then Exit Function

    d1 = Mid$(s, i + 1, 1)
    d2 = Mid$(s, i + 2, 1)
    d3 = Mid$(s, i + 3, 1)

    If d1 < "0" Or d1 > "9" Then Exit Function
    If d2 < "0" Or d2 > "9" Then Exit Function
    If d3 < "0" Or d3 > "9" Then Exit Function

    If i + 4 <= n Then
        If Mid$(s, i + 4, 1) >= "0" Then
            If Mid$(s, i + 4, 1) <= "9" Then Exit Function
        End If
    End If

    If groups = 0 Then
        ≈сть√руппа–азр€дов = (intDigits >= 1 And intDigits <= 3)
    Else
        ≈сть√руппа–азр€дов = True
    End If
End Function

' ÷елочисленный доступ к чтению €чейки: сначала IsNumeric и CDbl (ветка
' локально-зависима), иначе „исло»з“екста; дробна€ часть отбрасываетс€
' (Fix, без округлени€); выход за диапазон Long
' ограничиваетс€; ошибка или пуста€ €чейка Ч 0 без присваивани€.
Private Function »звлечь„исло(ByVal v As Variant) As Long
    Dim d As Double

    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function

    ' Ѕулево в €чейке Ч не число: иначе IsNumeric даЄт CDbl(TRUE) = -1.
    If VarType(v) = vbBoolean Then Exit Function

    If IsNumeric(v) Then
        d = CDbl(v)
    Else
        d = „исло»з“екста(CStr(v))
    End If

    d = Fix(d)

    If d > MAX_LONG Then
        d = MAX_LONG
    ElseIf d < -MAX_LONG Then
        d = -MAX_LONG
    End If

    »звлечь„исло = CLng(d)
End Function

' —амопроверка разбора чисел пр€мо в Excel (VBA в CI не запускаетс€): те же
' векторы, что в tools/parse-spec.py, Ч их совпадение свер€ет
' tools/check-sync.py. «апуск: Alt+F11 -> курсор внутри процедуры -> F5.
Private Sub “ест–азбора„исел()
    Dim n As Long
    Dim bad As String

    ' „исло»з“екста: текст -> Double, локаль не участвует.
    “ест„исла "2000", 2000, n, bad
    “ест„исла "1 500", 1500, n, bad
    “ест„исла "1 500 мм", 1500, n, bad
    “ест„исла "-500", -500, n, bad
    “ест„исла ChrW(8722) & "500", -500, n, bad
    “ест„исла "2000,5", 2000.5, n, bad
    “ест„исла "2000.5", 2000.5, n, bad
    “ест„исла "5 шт 160", 5, n, bad
    “ест„исла "4", 4, n, bad
    “ест„исла "D18 = 4", 18, n, bad
    “ест„исла "нет", 0, n, bad
    “ест„исла "", 0, n, bad
    “ест„исла "1 500 000", 1500000, n, bad
    “ест„исла "1  500", 1, n, bad
    “ест„исла "1,234", 1.234, n, bad
    “ест„исла "12 345", 12345, n, bad
    “ест„исла "1 000", 1000, n, bad
    “ест„исла "2000,", 2000, n, bad
    “ест„исла "LPA-340-100", 340, n, bad
    “ест„исла "1.234.567", 1.234, n, bad
    “ест„исла "0,9", 0.9, n, bad
    “ест„исла "5-3", 5, n, bad
    “ест„исла "12345 678", 12345, n, bad
    “ест„исла ChrW(160) & "1" & ChrW(160) & "500", 1500, n, bad
    “ест„исла "+6", 6, n, bad
    “ест„исла "20 %", 20, n, bad
    “ест„исла "резерв 15%", 15, n, bad

    ' »звлечь„исло: Fix и предел Long; сначала ветка IsNumeric -> CDbl.
    “ест÷елого "2000", 2000, n, bad
    “ест÷елого "-500", -500, n, bad
    “ест÷елого "2000,5", 2000, n, bad
    “ест÷елого "3,6", 3, n, bad
    “ест÷елого "99999999999", MAX_LONG, n, bad
    “ест÷елого "-99999999999", -MAX_LONG, n, bad
    “ест÷елого "1 500", 1500, n, bad
    “ест÷елого "нет", 0, n, bad
    “ест÷елого "", 0, n, bad
    ' float() берЄт "nan"/"1_000", IsNumeric Ч нет: разбор идЄт текстом.
    “ест÷елого "nan", 0, n, bad
    “ест÷елого "1_000", 1, n, bad

    '  ол»з«начени€: количество столбца D, отрицательное -> 0.
    “ест оличества "4", 4, n, bad
    “ест оличества "0", 0, n, bad
    “ест оличества "-1", 0, n, bad
    “ест оличества "-500", 0, n, bad
    “ест оличества "нет", 0, n, bad
    “ест оличества "", 0, n, bad
    “ест оличества "5 шт", 5, n, bad
    “ест оличества "1_000", 1, n, bad
    “ест оличества "99999999999", MAX_LONG, n, bad
    “ест оличества ChrW(160) & "5", 5, n, bad

    ' –езервƒол€: правило D19 Ч дол€ и три признака (текст, ограничен,
    ' единица). Ђ1ї и Ђ1 %ї Ч 100 %, а не 1 %. ѕор€док: дол€, текст,
    ' ограничен, единица.
    “ест–езерва "1", 0.9, False, True, True, n, bad
    “ест–езерва "0", 0, False, False, False, n, bad
    “ест–езерва "20", 0.2, False, False, False, n, bad
    “ест–езерва "90", 0.9, False, True, False, n, bad
    “ест–езерва "91", 0.9, False, True, False, n, bad
    “ест–езерва "100", 0.9, False, True, False, n, bad
    “ест–езерва "150", 0.9, False, True, False, n, bad
    “ест–езерва "-5", 0, False, False, False, n, bad
    “ест–езерва "1 %", 0.9, True, True, True, n, bad
    “ест–езерва "20 %", 0.2, True, False, False, n, bad
    “ест–езерва "нет", 0, True, False, False, n, bad
    “ест–езерва "", 0, False, False, False, n, bad
    “ест–езерва ChrW(160) & "5", 0.05, True, False, False, n, bad

    If Len(bad) = 0 Then
        MsgBox "–азбор чисел: " & n & " векторов, расхождений нет.", _
               vbInformation
        Exit Sub
    End If

    ' ƒес€тична€ точка в системе: IsNumeric -> CDbl читает Ђ2000,5ї как
    ' 20005 Ч известна€ зависимость от локали, а не ошибка разбора.
    If InStr(CStr(1.5), ",") = 0 Then
        bad = bad & vbCrLf & vbCrLf & _
            "ƒес€тичный разделитель системы Ч точка: векторы »звлечь„исло " & _
            "с зап€той здесь не сход€тс€ (ветка IsNumeric -> CDbl, README, " & _
            "Ђ–азбор чисел из текстаї)."
    End If

    MsgBox "–азбор чисел: " & n & " векторов, расхождени€:" & bad, vbCritical
End Sub

Private Sub “ест„исла(ByVal s As String, ByVal want As Double, _
                      ByRef n As Long, ByRef bad As String)
    Dim got As Double

    n = n + 1
    got = „исло»з“екста(s)

    If Abs(got - want) > 0.000000001 Then
        bad = bad & vbCrLf & "  „исло»з“екста(""" & s & """) = " & got & _
              ", ожидалось " & want
    End If
End Sub

Private Sub “ест÷елого(ByVal s As String, ByVal want As Double, _
                       ByRef n As Long, ByRef bad As String)
    Dim got As Long

    n = n + 1
    got = »звлечь„исло(s)

    If got <> want Then
        bad = bad & vbCrLf & "  »звлечь„исло(""" & s & """) = " & got & _
              ", ожидалось " & want
    End If
End Sub

Private Sub “ест оличества(ByVal s As String, ByVal want As Double, _
                           ByRef n As Long, ByRef bad As String)
    Dim got As Long

    n = n + 1
    got =  ол»з«начени€(s)

    If got <> want Then
        bad = bad & vbCrLf & "   ол»з«начени€(""" & s & """) = " & got & _
              ", ожидалось " & want
    End If
End Sub

Private Sub “ест–езерва(ByVal s As String, ByVal want As Double, _
                        ByVal wantText As Boolean, _
                        ByVal wantClamped As Boolean, _
                        ByVal wantOne As Boolean, _
                        ByRef n As Long, ByRef bad As String)
    Dim got As Double
    Dim wasText As Boolean
    Dim clamped As Boolean
    Dim wasOne As Boolean

    n = n + 1
    got = –езервƒол€(s, wasText, clamped, wasOne)

    If Abs(got - want) > 0.000000001 Then
        bad = bad & vbCrLf & "  –езервƒол€(""" & s & """) = " & got & _
              ", ожидалось " & want
    End If

    If wasText <> wantText Or clamped <> wantClamped Or wasOne <> wantOne Then
        bad = bad & vbCrLf & "  –езервƒол€(""" & s & """) признаки: текст=" & _
              wasText & ", ограничен=" & clamped & ", единица=" & wasOne & _
              "; ожидалось текст=" & wantText & ", ограничен=" & wantClamped & _
              ", единица=" & wantOne
    End If
End Sub

'=============================================================================
' ќ“–»—ќ¬ ј
'=============================================================================

Private Sub Ќарисовать–асположение( _
    ByVal wl As Worksheet, _
    ByRef legName() As String, ByRef legLen() As Double, _
    ByRef legQty() As Long, ByRef legColor() As Long, _
    ByVal legN As Long, ByVal ctrlCount As Long, _
    ByRef usedCnt As Long)

    Const MM As Double = 0.25
    Const RAILW As Double = 78
    Const RAILGAP As Double = 6
    Const SIDEGAP As Double = 22
    Const CABGAP As Double = 55
    Const TOPY As Double = 120
    Const LEFTX As Double = 40

    Dim cabUsed() As Boolean
    Dim drawList() As Long
    Dim railX() As Double

    Dim si As Long
    Dim i As Long
    Dim c As Long
    Dim rr As Long
    Dim idx As Long
    Dim dN As Long

    Dim x As Double
    Dim maxH As Double
    Dim minX As Double
    Dim maxX As Double
    Dim hPx As Double
    Dim capPx As Double
    Dim modH As Double
    Dim yOff As Double
    Dim legX As Double
    Dim legY As Double
    Dim clearCnt As Long

    Dim kindC As String
    Dim txtCol As Long
    Dim rb As Shape

    ' ћасштаб отрисовки об€зан быть согласован с высотой верхней зоны:
    ' CTRL_ZONE_MM мм при MM px/мм дают ровно CTRL_OFFSET_PX пикселей, иначе
    ' полоса Ђрезервї и стартова€ позици€ модулей разойдутс€.
    If Abs(CTRL_OFFSET_PX - CTRL_ZONE_MM * MM) > 0.001 Then
        Err.Raise vbObjectError + 82, , _
            "—лужебна€ ошибка: масштаб отрисовки не согласован " & _
            "(CTRL_ZONE_MM = " & CTRL_ZONE_MM & " мм, MM = " & MM & _
            ", CTRL_OFFSET_PX = " & CTRL_OFFSET_PX & " px)."
    End If


    If cabCount < 1 Or railCount < 1 Then
        Err.Raise vbObjectError + 90, , _
            "Ќет шкафов дл€ отрисовки."
    End If

    For si = wl.Shapes.count To 1 Step -1
        wl.Shapes(si).Delete
    Next si

    wl.Cells.Clear

    ReDim cabUsed(1 To cabCount)

    For i = 1 To railCount
        If rUsed(i) > 0 Then
            cabUsed(rCab(i)) = True
        End If
    Next i

    For i = 1 To cabCount
        If cabCtrl(i) > 0 Then
            cabUsed(i) = True
        End If
    Next i

    ReDim drawList(1 To railCount)
    dN = 0

    For i = 1 To railCount
        If cabUsed(rCab(i)) Then
            dN = dN + 1
            drawList(dN) = i
        End If
    Next i

    ReDim railX(1 To railCount)

    x = LEFTX

    For i = 1 To dN
        If i > 1 Then
            x = x + RAILW + RAILGAP

            If rCab(drawList(i)) <> rCab(drawList(i - 1)) Then
                x = x + CABGAP

            ElseIf rSide(drawList(i)) <> _
                   rSide(drawList(i - 1)) Then

                x = x + SIDEGAP
            End If
        End If

        railX(drawList(i)) = x
    Next i

    maxH = gRailLen * MM

    ƒоб“екст wl, LEFTX, 5, 500, 15, _
        " ќЌ‘»√”–ј“ќ– –ј—ѕќЋќ∆≈Ќ»я ћќƒ”Ћ≈…", _
        14, True, RGB(0, 0, 0), msoAlignLeft

    For c = 1 To cabCount
        If cabUsed(c) Then
            minX = 1E+30
            maxX = -1E+30
            kindC = "M"

            For i = 1 To railCount
                If rCab(i) = c Then
                    If railX(i) < minX Then minX = railX(i)
                    If railX(i) > maxX Then maxX = railX(i)

                    kindC = rKind(i)
                End If
            Next i

            ƒоб–ект wl, minX - 14, TOPY - 36, _
                (maxX + RAILW + 14) - (minX - 14), _
                maxH + 52, _
                RGB(248, 249, 251), _
                RGB(120, 130, 145), 1.5

            ƒоб“екст wl, minX - 14, TOPY - 56, _
                maxX - minX + RAILW + 28, 18, _
                "Ўкаф " & c & " Ч " & _
                IIf(kindC = "S", _
                    "отдельный барьерный/релейный", _
                    IIf(gTwoSided, _
                        "двухсторонний", _
                        "односторонний")), _
                10, True, RGB(20, 40, 80), _
                msoAlignLeft
        End If
    Next c

    For i = 1 To dN
        rr = drawList(i)
        hPx = rPhys(rr) * MM
        capPx = rPhys(rr) * (1 - gFreeFrac) * MM

        ƒоб–ект wl, railX(rr), TOPY, RAILW, hPx, _
            RGB(232, 235, 240), _
            RGB(150, 160, 175), 0.75

        If hPx - capPx > 1 Then
            Set rb = ƒоб–ект( _
                wl, railX(rr), TOPY + capPx, _
                RAILW, hPx - capPx, _
                RGB(255, 244, 204), _
                RGB(220, 180, 60), 0.5)

            rb.line.DashStyle = msoLineDash

            If hPx - capPx > 16 Then
                ƒоб“екст wl, railX(rr), _
                    TOPY + capPx, _
                    RAILW, hPx - capPx, "резерв", _
                    6, False, RGB(150, 110, 0), _
                    msoAlignCenter
            End If
        End If

        If rClear(rr) Then
            ' ¬с€ рейка Ч зазор CLU22: модулей нет, Ємкость 0.
            ƒоб–ект wl, railX(rr), TOPY, _
                RAILW, hPx, _
                RGB(255, 235, 217), _
                RGB(190, 120, 40), 0.75

            ƒоб“екст wl, railX(rr), TOPY, _
                RAILW, hPx, "зазор CLU22", _
                7, True, RGB(140, 80, 0), _
                msoAlignCenter

        ElseIf rCtrl(rr) Then
            ƒоб–ект wl, railX(rr), TOPY, _
                RAILW, CTRL_BLOCK_PX, _
                RGB(46, 125, 50), _
                RGB(27, 70, 30), 0.75

            ƒоб“екст wl, railX(rr), TOPY, _
                RAILW, CTRL_BLOCK_PX, "P410", _
                8, True, RGB(255, 255, 255), _
                msoAlignCenter

        ElseIf rSwitch(rr) Then
            ƒоб–ект wl, railX(rr), TOPY, _
                RAILW, CTRL_BLOCK_PX, _
                RGB(21, 101, 192), _
                RGB(13, 60, 115), 0.75

            ƒоб“екст wl, railX(rr), TOPY, _
                RAILW, CTRL_BLOCK_PX, _
                " оммутаторы и Ѕѕ", _
                7.5, True, RGB(255, 255, 255), _
                msoAlignCenter
        End If

        ƒоб“екст wl, railX(rr), TOPY - 30, _
            RAILW, 28, _
            IIf(rSide(rr) = "F", _
                "‘ронтальна€", "«адн€€") & _
            " Ј –" & rSideIdx(rr) & vbLf & _
            Format(rUsed(rr), "0") & "/" & _
            Format(rCap(rr), "0") & " мм", _
            7, True, RGB(40, 40, 40), _
            msoAlignCenter
    Next i

    For idx = 1 To gTotalMods
        rr = mRail(idx)

        If rr >= 1 And rr <= railCount Then
            yOff = 0

            If rCtrl(rr) Or rSwitch(rr) Then
                yOff = CTRL_OFFSET_PX
            End If

            modH = mLen(idx) * MM

            ƒоб–ект wl, railX(rr) + 1, _
                TOPY + yOff + mPos(idx) * MM, _
                RAILW - 2, modH, mColor(idx), _
                RGB(60, 60, 60), 0.25

            If modH >= 13 Then
                txtCol = “екст÷вет(mColor(idx))

                ƒоб“екст wl, railX(rr) + 1, _
                    TOPY + yOff + mPos(idx) * MM, _
                    RAILW - 2, modH, mName(idx), _
                    6, False, txtCol, msoAlignCenter
            End If
        End If
    Next idx

    legX = LEFTX
    legY = TOPY + maxH + 50

    ƒоб“екст wl, legX, legY, 400, 18, _
        "Ћ≈√≈Ќƒј", 11, True, _
        RGB(0, 0, 0), msoAlignLeft

    legY = legY + 24

    For i = 1 To legN
        ƒоб–ект wl, legX, legY, 16, 14, _
            legColor(i), RGB(60, 60, 60), 0.5

        ƒоб“екст wl, legX + 22, legY - 2, _
            460, 18, _
            legName(i) & "   (" & _
            Format(legLen(i), "0") & " мм x " & _
            legQty(i) & " шт)", _
            8.5, False, RGB(30, 30, 30), _
            msoAlignLeft

        legY = legY + 19
    Next i

    legY = legY + 8

    ƒоб–ект wl, legX, legY, 16, 14, _
        RGB(255, 244, 204), _
        RGB(220, 180, 60), 0.5

    ƒоб“екст wl, legX + 22, legY - 2, _
        500, 18, _
        "—вободное место / резерв: " & _
        Format(gFreeFrac, "0%"), _
        8.5, True, RGB(120, 90, 0), _
        msoAlignLeft

    legY = legY + 22

    If ctrlCount > 0 Then
        ƒоб–ект wl, legX, legY, 16, 14, _
            RGB(46, 125, 50), _
            RGB(27, 70, 30), 0.5

        ƒоб“екст wl, legX + 22, legY - 2, _
            600, 18, " онтроллер P410", _
            8.5, True, RGB(20, 70, 30), _
            msoAlignLeft

        legY = legY + 22

        ƒоб–ект wl, legX, legY, 16, 14, _
            RGB(21, 101, 192), _
            RGB(13, 60, 115), 0.5

        ƒоб“екст wl, legX + 22, legY - 2, _
            600, 18, " оммутаторы и Ѕѕ", _
            8.5, True, RGB(15, 70, 130), _
            msoAlignLeft
    End If

    clearCnt = 0

    For i = 1 To railCount
        If rClear(i) Then clearCnt = clearCnt + 1
    Next i

    If clearCnt > 0 Then
        ƒоб–ект wl, legX, legY, 16, 14, _
            RGB(255, 235, 217), _
            RGB(190, 120, 40), 0.5

        ƒоб“екст wl, legX + 22, legY - 2, _
            600, 18, "«азор CLU22 (рейка не используетс€)", _
            8.5, True, RGB(140, 80, 0), _
            msoAlignLeft

        legY = legY + 22
    End If

    usedCnt = 0

    For c = 1 To cabCount
        If cabUsed(c) Then usedCnt = usedCnt + 1
    Next c

    wl.Activate
    wl.Range("A1").Select
End Sub

Private Function ѕалитра(ByVal i As Long) As Long
    Static colors(1 To 20) As Long
    Static initialized As Boolean

    If Not initialized Then
        colors(1) = RGB(31, 119, 180)
        colors(2) = RGB(255, 127, 14)
        colors(3) = RGB(44, 160, 44)
        colors(4) = RGB(214, 39, 40)
        colors(5) = RGB(148, 103, 189)
        colors(6) = RGB(140, 86, 75)
        colors(7) = RGB(227, 119, 194)
        colors(8) = RGB(127, 127, 127)
        colors(9) = RGB(188, 189, 34)
        colors(10) = RGB(23, 190, 207)
        colors(11) = RGB(174, 199, 232)
        colors(12) = RGB(255, 187, 120)
        colors(13) = RGB(152, 223, 138)
        colors(14) = RGB(255, 152, 150)
        colors(15) = RGB(197, 176, 213)
        colors(16) = RGB(196, 156, 148)
        colors(17) = RGB(247, 182, 210)
        colors(18) = RGB(199, 199, 199)
        colors(19) = RGB(219, 219, 141)
        colors(20) = RGB(158, 218, 229)

        initialized = True
    End If

    If i < 1 Then i = 1

    ѕалитра = colors(((i - 1) Mod 20) + 1)
End Function

Private Function “екст÷вет(ByVal bg As Long) As Long
    Dim rr As Long
    Dim gg As Long
    Dim bb As Long
    Dim lum As Double

    rr = bg Mod 256
    gg = (bg \ 256) Mod 256
    bb = (bg \ 65536) Mod 256

    lum = 0.299 * rr + 0.587 * gg + 0.114 * bb

    If lum < 140 Then
        “екст÷вет = RGB(255, 255, 255)
    Else
        “екст÷вет = RGB(0, 0, 0)
    End If
End Function

Private Function ƒоб–ект( _
    ByVal wl As Worksheet, _
    ByVal l As Double, ByVal t As Double, _
    ByVal w As Double, ByVal h As Double, _
    ByVal fillCol As Long, ByVal lineCol As Long, _
    Optional ByVal lineW As Single = 0.75) As Shape

    Dim s As Shape

    If w < 1 Then w = 1
    If h < 1 Then h = 1

    Set s = wl.Shapes.AddShape( _
        msoShapeRectangle, l, t, w, h)

    s.fill.ForeColor.RGB = fillCol
    s.fill.Visible = msoTrue

    If lineCol < 0 Then
        s.line.Visible = msoFalse
    Else
        s.line.Visible = msoTrue
        s.line.ForeColor.RGB = lineCol
        s.line.Weight = lineW
    End If

    On Error Resume Next
    s.Shadow.Visible = msoFalse
    On Error GoTo 0

    Set ƒоб–ект = s
End Function

Private Sub ƒоб“екст( _
    ByVal wl As Worksheet, _
    ByVal l As Double, ByVal t As Double, _
    ByVal w As Double, ByVal h As Double, _
    ByVal txt As String, ByVal sz As Single, _
    ByVal isBold As Boolean, ByVal col As Long, _
    Optional ByVal align As Long = 1)

    Dim s As Shape

    If w < 1 Then w = 1
    If h < 1 Then h = 1

    Set s = wl.Shapes.AddTextbox( _
        msoTextOrientationHorizontal, l, t, w, h)

    s.fill.Visible = msoFalse
    s.line.Visible = msoFalse

    With s.TextFrame2
        .MarginLeft = 1
        .MarginRight = 1
        .MarginTop = 0
        .MarginBottom = 0
        .WordWrap = msoTrue
        .VerticalAnchor = msoAnchorMiddle

        With .TextRange
            .Text = txt
            .Font.Size = sz
            .Font.bold = isBold
            .Font.fill.ForeColor.RGB = col
            .ParagraphFormat.Alignment = align
        End With
    End With
End Sub

