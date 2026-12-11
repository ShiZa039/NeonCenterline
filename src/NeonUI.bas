Attribute VB_Name = "NeonUI"
' =====================================================================
'  NeonCenterline — интерфейс плагина: кнопки панели, настройки, «О программе»,
'  проверка обновлений. Расчёт — в модулях NeonMono (моноширинные шрифты) и
'  NeonScript (курсив); здесь только вызов и сообщения.
'
'  Команды для кнопок панели (AppUI.xslt):
'    NeonCenterline.NeonUI.RunMono      — центральная линия, «Моно»
'    NeonCenterline.NeonUI.RunScript    — центральная линия, «Курсив»
'    NeonCenterline.NeonUI.ShowSettings — настройки
'    NeonCenterline.NeonUI.CheckUpdates — проверить обновления
'    NeonCenterline.NeonUI.ShowAbout    — о программе
'  Инструменты — в модулях NeonTools (длина, выделить линии, упростить контур) и NeonCut.
'                                                        SAB:CORE, 2026
' =====================================================================
Option Explicit

Public Const NEON_VERSION As String = "1.1.4"
' адрес файла с описанием последней версии (см. update.json в репозитории)
Public Const NEON_UPDATE_URL As String = "https://raw.githubusercontent.com/ShiZa039/NeonCenterline/main/update.json"
' запасные адреса того же файла (raw.githubusercontent.com бывает недоступен у части провайдеров)
Public Const NEON_UPDATE_URL2 As String = "https://cdn.jsdelivr.net/gh/ShiZa039/NeonCenterline@main/update.json"
Public Const NEON_UPDATE_URL3 As String = "https://github.com/ShiZa039/NeonCenterline/raw/main/update.json"
' страница поддержки автора: НЕ сам сервис донатов, а DONATE.md в репозитории — ссылки там можно менять без выпуска новой версии (пусто — пункт не показывается)
Public Const NEON_DONATE_URL As String = "https://github.com/ShiZa039/NeonCenterline/blob/main/DONATE.md"
Private Const REG_APP As String = "NeonCenterline"
' результат окна перед расчётом (frmNeonRun): True — «Построить» / «Упростить»
Public NeonRunConfirmed As Boolean
' режим окна frmNeonRun: 0 — центральные линии, 1 — упрощение контура, 2 — люверсы, 3 — раскладка, 4 — лапша,
' 5 — окно хода работы, 6 — кубик, 7 — сохранить по правилам, 8 — импорт DXF пачкой
Public NeonRunMode As Long
' сохранить по правилам: окно перечитать (поменялись правила); выбранный полный путь файла
Public NeonRunReopen As Boolean, NeonNmPath As String
' окно центральных линий (режим 0) открыто кнопкой «Курсив»: только тогда в нём строка «шрифт как образец»
Public NeonRunScript As Boolean
' версия набора кнопок панели «Неон». Поднимать вместе с меткой [NeonToolbar N] в
' addon/NeonCenterline/AppUI.xslt, когда меняется состав панели (tools/gen_addon.py сверяет)
Public Const NEON_TOOLBAR_VER As String = "15"
' файлы панели обновлены в этом сеансе (InstallToolbar): в памяти CorelDRAW ещё старый состав
' панели, сбрасывать её можно только после перезапуска
Public NeonTbInstalled As Boolean
' событиям окон (ThisMacroStorage) в этом сеансе панель больше проверять не нужно
Private NeonTbQuiet As Boolean
' окно хода работы: задание, идёт ли оно, окно, начало, последнее обновление, этап, число шагов, заголовок
Private gJob As String, gJobOn As Boolean, gProg As Object, gProgT0 As Single, gProgLast As Single
Private gProgText As String, gProgTotal As Long, gProgTitle As String, gProgCnt As Long

' ---------------------------------------------------------------------
'  Кнопки
' ---------------------------------------------------------------------
Public Sub RunMono()
    RunMode 0
End Sub

Public Sub RunScript()
    RunMode 1
End Sub

Public Sub ShowSettings()
    Dim f As Object
    NeonToolbarCheck
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmNeonSettings")
    On Error GoTo 0
    If f Is Nothing Then
        SettingsFallback
    Else
        f.Show
        Set f = Nothing
    End If
End Sub

Public Sub CheckUpdates()
    NeonUpdateCheck False
End Sub

Public Sub ShowAbout()
    Dim msg As String
    msg = NeonLF("about", NEON_VERSION)
    If Len(NEON_DONATE_URL) > 0 Then
        If MsgBox(msg & NeonL("about_donate"), vbYesNo + vbInformation, NeonL("app_title")) = vbYes Then
            OpenUrl NEON_DONATE_URL
        End If
    Else
        MsgBox msg, vbInformation, NeonL("app_title")
    End If
End Sub

' ---------------------------------------------------------------------
'  Запуск расчёта
' ---------------------------------------------------------------------
Private Sub RunMode(ByVal mode As Long)
    Dim tool As Double, rc As Long, nIn As Long, nOut As Long
    Dim tAll As Double, tCore As Double, errText As String, mname As String
    Dim before As Collection, cutRep As String, newCol As Collection, eo As String
    Dim thinW As Double, thinRep As String, eoEff As Double

    ' сначала окно параметров, потом сам расчёт — при окне хода работы (RunMono / RunScript ещё раз)
    If Not NeonInJob(IIf(mode = 0, "mono", "script")) Then
        If GetSetting(REG_APP, "UI", "AskTool", "1") = "1" Then
            If Not AskRunParams(mode) Then
                Exit Sub
            End If
        End If
        NeonJobRun IIf(mode = 0, "mono", "script"), NeonL("center_title")
        Exit Sub
    End If
    tool = NeonGetTool()

    Set before = Nothing
    If NeonCutFitOn() And NeonCutStep() > 0 And Not ActiveDocument Is Nothing Then
        Set before = NeonLineIds()
    End If
    ' отступ свободного конца: пусто — D/2; в режиме «образец» у курсива концы задаёт сам режим
    eo = GetSetting(REG_APP, "Params", "EndOff", "")
    If Len(eo) > 0 Then
        NeonMonoSetEndOff ParseNum(eo)
        NeonScriptSetEndOff ParseNum(eo)
    Else
        NeonMonoSetEndOff -1
        NeonScriptSetEndOff -1
    End If
    If mode = 1 And Val(GetSetting(REG_APP, "Script", "RefEnd", "1")) > 0 Then
        NeonScriptSetEndOff -1
    End If
    If mode = 0 Then
        mname = NeonL("mode_mono")
        rc = NeonMonoRun(tool, nIn, nOut, tAll, tCore, errText)
        ' фреза шире штриха (мелкий текст, гравировка): сказать, почему линии короткие или пропали
        If rc = 0 Then
            thinW = NeonMonoThinW()
            If thinW > 0 Then
                eoEff = tool / 2
                If Len(eo) > 0 Then
                    eoEff = ParseNum(eo)
                End If
                thinRep = vbCrLf & vbCrLf & NeonLF("warn_thin", FmtNum(Round(thinW, 2)), FmtNum(Round(eoEff, 2)), NeonMonoDropped())
            End If
        End If
    Else
        mname = NeonL("mode_script")
        NeonScriptSetRef CLng(Val(GetSetting(REG_APP, "Script", "RefEnd", "1")))
        rc = NeonScriptRun(tool, nIn, nOut, tAll, tCore, errText)
        ' то же предупреждение, что у «Моно»; в режиме «образец» концы от фрезы не зависят — его там нет
        If rc = 0 Then
            thinW = NeonScriptThinW()
            If thinW > 0 Then
                eoEff = tool / 2
                If Len(eo) > 0 Then
                    eoEff = ParseNum(eo)
                End If
                thinRep = vbCrLf & vbCrLf & NeonLF("warn_thin", FmtNum(Round(thinW, 2)), FmtNum(Round(eoEff, 2)), NeonScriptDropped())
            End If
        End If
    End If

    ' подгонка новых линий под кратность реза
    If rc = 0 And Not before Is Nothing Then
        On Error Resume Next
        Set newCol = NeonLinesNew(before)
        If Not newCol Is Nothing Then
            If newCol.Count > 0 Then
                ActiveDocument.BeginCommandGroup NeonL("cut_title")
                cutRep = vbCrLf & vbCrLf & NeonCutFitShapes(newCol)
                ActiveDocument.EndCommandGroup
            End If
        End If
        If Err.Number <> 0 Then
            cutRep = vbCrLf & vbCrLf & NeonLF("err_fail", Err.Description)
        End If
        On Error GoTo 0
    End If

    NeonProgEnd
    Select Case rc
    Case 0
        If mode = 1 Then
            MsgBox NeonLF("done", mname, FmtNum(tool), nIn, nOut, Format$(tAll, "0.0"), Format$(tCore, "0.0")) & thinRep & cutRep & _
                   NeonL("script_beta"), vbExclamation, NeonL("center_title")
        Else
            MsgBox NeonLF("done", mname, FmtNum(tool), nIn, nOut, Format$(tAll, "0.0"), Format$(tCore, "0.0")) & thinRep & cutRep, _
                   IIf(Len(thinRep) > 0, vbExclamation, vbInformation), NeonL("center_title")
        End If
    Case 1
        MsgBox NeonL("err_nodoc"), vbExclamation, NeonL("center_title")
    Case 2
        MsgBox NeonL("err_nosel"), vbExclamation, NeonL("center_title")
    Case 3
        MsgBox NeonL("err_noclosed"), vbExclamation, NeonL("center_title")
    Case Else
        MsgBox NeonLF("err_fail", errText), vbCritical, NeonL("center_title")
    End Select

    ' раз в день — тихая проверка обновлений (после расчёта, чтобы не задерживать работу)
    If rc = 0 Then
        NeonToolbarCheck
        NeonDailyUpdateCheck
    End If
End Sub

' окно параметров перед расчётом; без собранной формы — прежний вопрос о диаметре
Private Function AskRunParams(ByVal mode As Long) As Boolean
    Dim f As Object, s As String, tool As Double
    NeonRunMode = 0
    NeonRunScript = (mode = 1)
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmNeonRun")
    On Error GoTo 0
    If Not f Is Nothing Then
        NeonRunConfirmed = False
        f.Show
        AskRunParams = NeonRunConfirmed
        Unload f
        Exit Function
    End If
    s = InputBox(NeonL("prompt_tool"), NeonL("center_title"), FmtNum(NeonGetTool()))
    If Len(Trim$(s)) = 0 Then
        Exit Function
    End If
    tool = ParseNum(s)
    If tool <= 0 Or tool > 100 Then
        MsgBox NeonL("bad_tool"), vbExclamation, NeonL("center_title")
        Exit Function
    End If
    SaveSetting REG_APP, "Params", "Tool", FmtNum(tool)
    AskRunParams = True
End Function

' ---------------------------------------------------------------------
'  Обновление панели «Неон» после обновления плагина.
'  CorelDRAW вписывает кнопки дополнения в рабочее пространство один раз и сам новые кнопки
'  в стоящую панель не добавляет. Поэтому, если в Addons лежат файлы панели этой версии, а панель
'  ещё не обновлялась, — сброс только панели «Неон» к составу из AppUI.xslt (как «Сброс» в
'  настройке панелей; остальное рабочее пространство не трогается):
'    - при запуске CorelDRAW (ThisMacroStorage, src = 1) — сразу, но не засчитывая: рабочее
'      пространство может догрузиться позже и вернуть панели прежний состав;
'    - при открытии окна документа (src = 2) и при командах плагина (src = 0): если на панели нет
'      кнопок нового набора (NeonBarProbe) — сброс; засчитывается, когда кнопки на месте (или
'      CorelDRAW не даёт их проверить); три неудачные попытки — больше не пытаться.
'  Не в том сеансе, где файлы только что обновлены (NeonTbInstalled).
'  Если файлы панели в Addons старые (или нет значков этого набора) — при команде плагина один раз
'  предложить обновить их (InstallToolbar, права администратора) и перезапустить CorelDRAW.
'  Вручную: макрос ResetToolbar (сброс и отчёт, что найдено).
' ---------------------------------------------------------------------
Public Sub NeonToolbarCheck(Optional ByVal src As Long = 0)
    Dim st As Long, rep As String, pr As Long, n As Long, t As String
    If src = 2 And NeonTbQuiet Then
        Exit Sub
    End If
    If GetSetting(REG_APP, "UI", "ToolbarVer", "") = NEON_TOOLBAR_VER Then
        NeonTbQuiet = True
        Exit Sub
    End If
    On Error GoTo Quit
    st = NeonToolbarFilesState()
    If st = 0 Then
        ' панель не ставилась (кнопки добавлены вручную или не нужны) — нечего обновлять
        SaveSetting REG_APP, "UI", "ToolbarVer", NEON_TOOLBAR_VER
        NeonTbQuiet = True
    ElseIf st = 1 Then
        ' предлагать обновить файлы — только при командах плагина
        If src = 0 And GetSetting(REG_APP, "UI", "ToolbarAsked", "") <> NEON_TOOLBAR_VER Then
            SaveSetting REG_APP, "UI", "ToolbarAsked", NEON_TOOLBAR_VER
            If MsgBox(NeonL("tb_outdated"), vbYesNo + vbQuestion, NeonL("app_title")) = vbYes Then
                InstallToolbar
            End If
        End If
        If src <> 0 Then
            NeonTbQuiet = True
        End If
    ElseIf NeonTbInstalled Then
        NeonTbQuiet = True
    ElseIf src = 1 Then
        ResetNeonBar rep
    Else
        pr = NeonBarProbe()
        If pr <> 1 Then
            If Not ResetNeonBar(rep) Then
                ' панели «Неон» нет (закрыта или удалена) — событиям окон до перезапуска не искать
                NeonTbQuiet = True
                Exit Sub
            End If
            pr = NeonBarProbe()
        End If
        If pr = 0 Then
            ' после сброса кнопок нового набора на панели нет — попробовать позже (не чаще раза
            ' за сеанс от событий окон), после трёх попыток оставить как есть
            NeonTbQuiet = True
            t = GetSetting(REG_APP, "UI", "ToolbarTries", "")
            If Left$(t, Len(NEON_TOOLBAR_VER) + 1) = NEON_TOOLBAR_VER & ":" Then
                n = Val(Mid$(t, Len(NEON_TOOLBAR_VER) + 2))
            End If
            n = n + 1
            SaveSetting REG_APP, "UI", "ToolbarTries", NEON_TOOLBAR_VER & ":" & n
            If n < 3 Then
                Exit Sub
            End If
        End If
        SaveSetting REG_APP, "UI", "ToolbarVer", NEON_TOOLBAR_VER
        NeonTbQuiet = True
    End If
Quit:
End Sub

' есть ли на панели «Неон» все кнопки этого набора (NeonTbProbeItems: GUID кнопки, GUID списка
' кнопки-группы, подпись): 1 — все, 0 — каких-то нет, -1 — не понять (панели нет или CorelDRAW
' не отдаёт ни кодов, ни подписей кнопок)
Private Function NeonBarProbe() As Long
    Dim cb As Object, ctl As Object, nm As String, nl As String, have As String, i As Long, n As Long
    Dim items As Variant, it As Variant, f As Variant, j As Long, s As String, c As String, known As Boolean, hit As Boolean
    On Error Resume Next
    NeonBarProbe = -1
    For Each cb In Application.CommandBars
        nm = "": nl = ""
        nm = cb.Name
        nl = cb.NameLocal
        If InStr(1, nm, "NeonCenterline", vbTextCompare) > 0 Or InStr(1, nl, "NeonCenterline", vbTextCompare) > 0 Then
            n = 0
            n = cb.Controls.Count
            For i = 1 To n
                Set ctl = Nothing
                Set ctl = cb.Controls(i)
                If Not ctl Is Nothing Then
                    s = "": c = ""
                    s = ctl.ID
                    c = ctl.Caption
                    If Len(s) > 0 Or Len(c) > 0 Then
                        known = True
                    End If
                    have = have & "|" & LCase$(s) & "|" & LCase$(c) & "|"
                End If
            Next i
        End If
    Next cb
    If Not known Then
        Exit Function
    End If
    ' коды — частью строки (могут прийти в скобках), подпись — целиком
    items = NeonTbProbeItems()
    For Each it In items
        hit = False
        f = Split(it, vbTab)
        For j = 0 To UBound(f)
            c = LCase$(f(j))
            If Len(c) > 0 Then
                If j = 2 Then
                    c = "|" & c & "|"
                End If
                If InStr(1, have, c, vbBinaryCompare) > 0 Then
                    hit = True
                End If
            End If
        Next j
        If Not hit Then
            NeonBarProbe = 0
            Exit Function
        End If
    Next it
    NeonBarProbe = 1
End Function

' сбросить панель «Неон» вручную: Инструменты > Макросы > NeonCenterline.NeonUI.ResetToolbar.
' Показывает, какие панели найдены и что на них после сброса (для проверки)
Public Sub ResetToolbar()
    Dim rep As String, ok As Boolean
    If NeonToolbarFilesState() <> 2 Then
        ' в Addons файлы панели старой версии (или их нет): сброс вернёт старый набор кнопок
        If MsgBox(NeonLF("tb_files_old", ToolbarFilesInfo(), NEON_TOOLBAR_VER), vbYesNo + vbQuestion, NeonL("app_title")) = vbYes Then
            InstallToolbar
        End If
        Exit Sub
    End If
    ok = ResetNeonBar(rep, True)
    rep = rep & "probe: " & NeonBarProbe() & vbLf & vbLf & ToolbarFilesInfo() & vbLf & _
          "NeonCenterline.gms: [NeonToolbar " & NEON_TOOLBAR_VER & "], " & NeonAddonDll()
    If ok Then
        SaveSetting REG_APP, "UI", "ToolbarVer", NEON_TOOLBAR_VER
        NeonTbQuiet = True
        MsgBox NeonLF("tb_reset_done", rep), vbInformation, NeonL("app_title")
    Else
        MsgBox NeonLF("tb_reset_none", rep), vbExclamation, NeonL("app_title")
    End If
End Sub

' файлы панели в Addons текущего CorelDRAW: 0 — нет, 1 — старые, 2 — этой версии (метка в AppUI.xslt
' и файл значков этого набора, NeonAddonDll, целиком)
Public Function NeonToolbarFilesState() As Long
    Dim p As String, f As Integer, txt As String, n As Long
    On Error GoTo Fail
    p = Application.AddonPath
    If Right$(p, 1) <> "\" Then
        p = p & "\"
    End If
    p = p & "NeonCenterline\"
    If Len(Dir$(p & "AppUI.xslt")) = 0 Then
        Exit Function
    End If
    f = FreeFile
    Open p & "AppUI.xslt" For Binary Access Read As #f
    txt = Space$(LOF(f))
    Get #f, , txt
    Close #f
    NeonToolbarFilesState = 1
    If InStr(1, txt, "[NeonToolbar " & NEON_TOOLBAR_VER & "]", vbBinaryCompare) > 0 Then
        On Error Resume Next
        n = -1
        n = FileLen(p & NeonAddonDll())
        If n = NeonAddonDllSize() Then
            NeonToolbarFilesState = 2
        End If
    End If
    Exit Function
Fail:
    NeonToolbarFilesState = 0
End Function

' установка файлов панели не удалась — при следующей команде плагина спросить снова
Public Sub NeonTbAskAgain()
    On Error Resume Next
    SaveSetting REG_APP, "UI", "ToolbarAsked", ""
End Sub

' файлы панели в Addons текущего CorelDRAW: путь, метка набора кнопок, дата, файлы значков (для отчёта ResetToolbar)
Private Function ToolbarFilesInfo() As String
    Dim p As String, f As Integer, txt As String, k As Long, e As Long, r As String
    On Error GoTo Fail
    p = Application.AddonPath
    If Right$(p, 1) <> "\" Then
        p = p & "\"
    End If
    p = p & "NeonCenterline\AppUI.xslt"
    r = p & ": "
    If Len(Dir$(p)) = 0 Then
        ToolbarFilesInfo = r & "-"
        Exit Function
    End If
    f = FreeFile
    Open p For Binary Access Read As #f
    txt = Space$(LOF(f))
    Get #f, , txt
    Close #f
    k = InStr(1, txt, "[NeonToolbar ", vbBinaryCompare)
    If k > 0 Then
        e = InStr(k, txt, "]", vbBinaryCompare)
    End If
    If k > 0 And e > k Then
        r = r & Mid$(txt, k, e - k + 1)
    Else
        r = r & "[NeonToolbar 1]"
    End If
    r = r & ", " & Format$(FileDateTime(p), "yyyy-mm-dd hh:nn")
    p = Left$(p, Len(p) - Len("AppUI.xslt"))
    txt = Dir$(p & "Resources*.dll")
    Do While Len(txt) > 0
        r = r & vbLf & txt & ": " & FileLen(p & txt) & ", " & Format$(FileDateTime(p & txt), "yyyy-mm-dd hh:nn")
        txt = Dir$()
    Loop
    ToolbarFilesInfo = r
    Exit Function
Fail:
    ToolbarFilesInfo = r & Err.Description
End Function

' сбросить панель «Неон» к составу из AppUI.xslt; True — панель найдена и сброшена.
' rep — отчёт: имя панели, число кнопок до и после сброса (detail — и подписи и коды кнопок)
Private Function ResetNeonBar(ByRef rep As String, Optional ByVal detail As Boolean = False) As Boolean
    Dim cb As Object, nm As String, nl As String, n0 As Long, n1 As Long, i As Long, cap As String, idt As String
    On Error Resume Next
    rep = ""
    For Each cb In Application.CommandBars
        nm = "": nl = ""
        nm = cb.Name
        nl = cb.NameLocal
        If InStr(1, nm, "NeonCenterline", vbTextCompare) > 0 Or InStr(1, nl, "NeonCenterline", vbTextCompare) > 0 Then
            n0 = -1: n1 = -1
            n0 = cb.Controls.Count
            Err.Clear
            cb.Reset
            If Err.Number = 0 Then
                ResetNeonBar = True
                n1 = cb.Controls.Count
                If n1 < 0 Then
                    ' после сброса прежний объект панели может стать недействительным
                    Err.Clear
                    n1 = Application.CommandBars.Item(nm).Controls.Count
                End If
                rep = rep & nm & " / " & nl & ": " & n0 & " -> " & n1 & vbLf
                If detail Then
                    For i = 1 To n1
                        cap = "?": idt = ""
                        cap = Application.CommandBars.Item(nm).Controls(i).Caption
                        idt = Application.CommandBars.Item(nm).Controls(i).ID
                        rep = rep & "    " & i & ". " & cap & "  [" & idt & "]" & vbLf
                    Next i
                End If
            Else
                rep = rep & nm & " / " & nl & ": " & Err.Description & vbLf
                Err.Clear
            End If
        End If
    Next cb
End Function

' окно перед расстановкой люверсов (frmNeonRun в режиме 2): отступ, шаг, диаметр и цвет точки,
' усиление углов. Без собранной формы — отступ и шаг стандартными окнами. False — отмена
Public Function AskGrommetParams() As Boolean
    Dim f As Object, s As String, v As Double
    NeonRunMode = 2
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmNeonRun")
    On Error GoTo 0
    If Not f Is Nothing Then
        NeonRunConfirmed = False
        f.Show
        AskGrommetParams = NeonRunConfirmed
        Unload f
        NeonRunMode = 0
        Exit Function
    End If
    NeonRunMode = 0
    s = InputBox(NeonL("lbl_grom_edge"), NeonL("grom_title"), FmtNum(NeonGromEdge()))
    If Len(Trim$(s)) = 0 Then
        Exit Function
    End If
    v = ParseNum(s)
    If v <= 0 Or v > 500 Then
        MsgBox NeonL("bad_grom"), vbExclamation, NeonL("grom_title")
        Exit Function
    End If
    SaveSetting REG_APP, "Grommet", "Edge", FmtNum(v)
    s = InputBox(NeonL("lbl_grom_step"), NeonL("grom_title"), FmtNum(NeonGromStep()))
    If Len(Trim$(s)) = 0 Then
        Exit Function
    End If
    v = ParseNum(s)
    If v < 20 Or v > 10000 Then
        MsgBox NeonL("bad_grom"), vbExclamation, NeonL("grom_title")
        Exit Function
    End If
    SaveSetting REG_APP, "Grommet", "Step", FmtNum(v)
    AskGrommetParams = True
End Function

' окно перед раскладкой на листы (frmNeonRun в режиме 3): лист, поле, зазор, по цвету, ширина по
' раскладке. Без собранной формы — размер листа стандартным окном, остальное — как было. False — отмена
Public Function AskNestParams() As Boolean
    Dim f As Object, s As String, w As Double, h As Double
    NeonRunMode = 3
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmNeonRun")
    On Error GoTo 0
    If Not f Is Nothing Then
        NeonRunConfirmed = False
        f.Show
        AskNestParams = NeonRunConfirmed
        Unload f
        NeonRunMode = 0
        Exit Function
    End If
    NeonRunMode = 0
    s = InputBox(NeonL("prompt_nest_size"), NeonL("nest_title"), NeonNestSize())
    If Len(Trim$(s)) = 0 Then
        Exit Function
    End If
    If Not NeonNestParse(s, w, h) Then
        MsgBox NeonL("bad_nest"), vbExclamation, NeonL("nest_title")
        Exit Function
    End If
    SaveSetting REG_APP, "Nest", "Size", FmtNum(w) & "x" & FmtNum(h)
    AskNestParams = True
End Function

' окно перед лапшой (frmNeonRun в режиме 4): длина, ширина, количество, выход реза. Без собранной формы —
' стандартными окнами длина, ширина и количество, выход — как был. False — отмена
Public Function AskNoodleParams() As Boolean
    Dim f As Object, s As String, v As Double, i As Long, keys As Variant, lbl As Variant
    NeonRunMode = 4
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmNeonRun")
    On Error GoTo 0
    If Not f Is Nothing Then
        NeonRunConfirmed = False
        f.Show
        AskNoodleParams = NeonRunConfirmed
        Unload f
        NeonRunMode = 0
        Exit Function
    End If
    NeonRunMode = 0
    keys = Array("Length", "Width", "Count")
    lbl = Array("lbl_noodle_len", "lbl_noodle_wid", "lbl_noodle_cnt")
    For i = 0 To 2
        s = InputBox(NeonL(lbl(i)), NeonL("noodle_title"), FmtNum(NeonNoodleNum(keys(i), Choose(i + 1, 300, 12, 10))))
        If Len(Trim$(s)) = 0 Then
            Exit Function
        End If
        v = ParseNum(s)
        If v <= 0 Or v > 100000 Or (i = 2 And (v <> Int(v) Or v > 1000)) Then
            MsgBox NeonL("bad_noodle"), vbExclamation, NeonL("noodle_title")
            Exit Function
        End If
        SaveSetting REG_APP, "Noodle", keys(i), FmtNum(v)
    Next i
    AskNoodleParams = True
End Function

' окно перед кубиком (frmNeonRun в режиме 6): размеры, толщина, ступенька, зазор, выход линий. Без собранной
' формы — стандартными окнами размеры, толщина и ступенька, зазор и выход — как были. False — отмена
Public Function AskBoxParams() As Boolean
    Dim f As Object, s As String, v(0 To 4) As Double, i As Long, keys As Variant, lbl As Variant, c As Double
    NeonRunMode = 6
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmNeonRun")
    On Error GoTo 0
    If Not f Is Nothing Then
        NeonRunConfirmed = False
        f.Show
        AskBoxParams = NeonRunConfirmed
        Unload f
        NeonRunMode = 0
        Exit Function
    End If
    NeonRunMode = 0
    keys = Array("L", "W", "H", "T", "Step")
    lbl = Array("lbl_box_l", "lbl_box_w", "lbl_box_h", "lbl_box_t", "lbl_box_e")
    For i = 0 To 4
        s = InputBox(NeonL(lbl(i)), NeonL("box_title"), FmtNum(NeonBoxNum(keys(i), Choose(i + 1, 500, 500, 500, 5, 2))))
        If Len(Trim$(s)) = 0 Then
            Exit Function
        End If
        v(i) = ParseNum(s)
    Next i
    c = NeonBoxNum("Clear", 0.2)
    If Not NeonBoxOk(v(0), v(1), v(2), v(3), v(4), c, NeonBoxNum("Over", 2)) Then
        MsgBox NeonL("bad_box"), vbExclamation, NeonL("box_title")
        Exit Function
    End If
    For i = 0 To 4
        SaveSetting REG_APP, "Box", keys(i), FmtNum(v(i))
    Next i
    AskBoxParams = True
End Function

' кубик: можно ли строить (размеры 10–10000, толщина до 100, ступенька больше 0 и меньше толщины,
' зазор 0–10, выход 0–100, каждый размер больше двух ширин ступеньки t + c)
Public Function NeonBoxOk(ByVal l As Double, ByVal w As Double, ByVal h As Double, ByVal t As Double, _
                          ByVal e As Double, ByVal c As Double, ByVal o As Double) As Boolean
    If l < 10 Or l > 10000 Or w < 10 Or w > 10000 Or h < 10 Or h > 10000 Then
        Exit Function
    End If
    If t <= 0 Or t > 100 Or e <= 0 Or e >= t Or c < 0 Or c > 10 Or o < 0 Or o > 100 Then
        Exit Function
    End If
    If 2 * (t + c) >= l Or 2 * (t + c) >= w Or 2 * (t + c) >= h Then
        Exit Function
    End If
    NeonBoxOk = True
End Function

' окно «Сохранить по правилам» (frmNeonRun в режиме 7) -> полный путь файла, "" — отмена. После «Правила…»
' окно открывается заново с новыми правилами. Без собранной формы — имя стандартным окном, папка — по умолчанию
Public Function AskNameParams() As String
    Dim f As Object, s As String, d As String
    Do
        NeonRunMode = 7
        NeonRunReopen = False
        NeonNmPath = ""
        Set f = Nothing
        On Error Resume Next
        Set f = VBA.UserForms.Add("frmNeonRun")
        On Error GoTo 0
        If f Is Nothing Then
            Exit Do
        End If
        NeonRunConfirmed = False
        f.Show
        Unload f
        NeonRunMode = 0
        If Not NeonRunReopen Then
            If NeonRunConfirmed Then
                AskNameParams = NeonNmPath
            End If
            Exit Function
        End If
    Loop
    NeonRunMode = 0
    d = NeonNmStartDir()
    s = NmClean(InputBox(NeonLF("nm_ask", d), NeonL("nm_title"), ""))
    If Len(s) = 0 Then
        Exit Function
    End If
    If LCase$(Right$(s, 4)) <> ".cdr" Then
        s = s & ".cdr"
    End If
    s = d & "\" & s
    If NeonNmOverwriteOk(s) Then
        AskNameParams = s
    End If
End Function
' окно перед импортом DXF пачкой (frmNeonRun в режиме 8): папка, единицы, узлы, группы, расстояние. Без
' собранной формы — папка стандартным окном выбора, остальное — как было. False — отмена
Public Function AskDxfParams() As Boolean
    Dim f As Object, d As String, fl() As String
    NeonRunMode = 8
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmNeonRun")
    On Error GoTo 0
    If Not f Is Nothing Then
        NeonRunConfirmed = False
        f.Show
        AskDxfParams = NeonRunConfirmed
        Unload f
        NeonRunMode = 0
        Exit Function
    End If
    NeonRunMode = 0
    d = NeonNmPickFolder(NeonDxfStartDir(), NeonL("dxf_pick"))
    If Len(d) = 0 Then
        Exit Function
    End If
    If NeonDxfList(d, fl) = 0 Then
        MsgBox NeonLF("dxf_nofiles", d), vbExclamation, NeonL("dxf_title")
        Exit Function
    End If
    SaveSetting REG_APP, "Dxf", "Dir", d
    AskDxfParams = True
End Function

' папка DXF по умолчанию: последняя, иначе папка документа, иначе «Документы»
Public Function NeonDxfStartDir() As String
    Dim d As String
    d = GetSetting(REG_APP, "Dxf", "Dir", "")
    If Len(d) > 0 Then
        If Not NeonNmDirOk(d) Then
            d = ""
        End If
    End If
    If Len(d) = 0 Then
        d = NeonNmStartDir()
    End If
    NeonDxfStartDir = d
End Function
' окно перед упрощением контура (то же окно frmNeonRun в режиме 1): допуск, показывать ли окно;
' без собранной формы — вопрос о допуске стандартным окном. False — отмена
Public Function AskSimplifyParams() As Boolean
    Dim f As Object, s As String, t As Double
    If GetSetting(REG_APP, "Simplify", "Ask", "1") <> "1" Then
        AskSimplifyParams = True
        Exit Function
    End If
    NeonRunMode = 1
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmNeonRun")
    On Error GoTo 0
    If Not f Is Nothing Then
        NeonRunConfirmed = False
        f.Show
        AskSimplifyParams = NeonRunConfirmed
        Unload f
        NeonRunMode = 0
        Exit Function
    End If
    NeonRunMode = 0
    s = InputBox(NeonL("prompt_simp"), NeonL("simp_title"), FmtNum(NeonSimplifyTol()))
    If Len(Trim$(s)) = 0 Then
        Exit Function
    End If
    t = ParseNum(s)
    If t < 0.01 Or t > 5 Then
        MsgBox NeonL("bad_simp"), vbExclamation, NeonL("simp_title")
        Exit Function
    End If
    SaveSetting REG_APP, "Simplify", "Tol", FmtNum(t)
    AskSimplifyParams = True
End Function

' ---------------------------------------------------------------------
'  Настройки (общие для обеих кнопок; диаметр — тот же ключ, что у прежнего макроса)
' ---------------------------------------------------------------------
Public Function NeonGetTool() As Double
    Dim t As Double
    t = ParseNum(GetSetting(REG_APP, "Params", "Tool", "8"))
    If t <= 0 Then
        t = 8
    End If
    NeonGetTool = t
End Function

' без формы настроек (не собрана): по шагам через стандартные окна
Private Sub SettingsFallback()
    Dim s As String, t As Double, r As Long
    s = InputBox(NeonL("prompt_tool"), NeonL("settings_title"), FmtNum(NeonGetTool()))
    If Len(Trim$(s)) > 0 Then
        t = ParseNum(s)
        If t > 0 And t <= 100 Then
            SaveSetting REG_APP, "Params", "Tool", FmtNum(t)
        Else
            MsgBox NeonL("bad_tool"), vbExclamation, NeonL("settings_title")
        End If
    End If
    s = InputBox(NeonL("prompt_simp"), NeonL("settings_title"), FmtNum(NeonSimplifyTol()))
    If Len(Trim$(s)) > 0 Then
        t = ParseNum(s)
        If t >= 0.01 And t <= 5 Then
            SaveSetting REG_APP, "Simplify", "Tol", FmtNum(t)
        Else
            MsgBox NeonL("bad_simp"), vbExclamation, NeonL("settings_title")
        End If
    End If
    r = MsgBox(NeonL("fallback_ask"), vbYesNo + vbQuestion, NeonL("settings_title"))
    SaveSetting REG_APP, "UI", "AskTool", IIf(r = vbYes, "1", "0")
    r = MsgBox(NeonL("fallback_lang"), vbYesNoCancel + vbQuestion, NeonL("settings_title"))
    If r = vbYes Then
        SaveSetting REG_APP, "UI", "Lang", "ru"
    ElseIf r = vbNo Then
        SaveSetting REG_APP, "UI", "Lang", "en"
    Else
        SaveSetting REG_APP, "UI", "Lang", ""
    End If
    r = MsgBox(NeonL("fallback_upd"), vbYesNo + vbQuestion, NeonL("settings_title"))
    SaveSetting REG_APP, "Update", "Daily", IIf(r = vbYes, "1", "0")
End Sub

' число из строки: и запятая, и точка — десятичный разделитель
Public Function ParseNum(ByVal s As String) As Double
    s = Replace(Trim$(s), ",", ".")
    If Len(s) = 0 Then
        ParseNum = 0
    Else
        ParseNum = Val(s)
    End If
End Function

' ---------------------------------------------------------------------
'  Окно хода работы: долгие инструменты идут при открытом окне с этапом, полосой и временем —
'  видно, что плагин работает, а не CorelDRAW завис. Окно модальное (пока идёт работа, документ
'  не трогают); работа запускается из его Activate: команда -> NeonJobRun -> окно -> NeonJobGo ->
'  та же команда ещё раз, уже с NeonInJob = True (окно параметров второй раз не показывается).
'  Без собранной формы — сразу, без окна.
' ---------------------------------------------------------------------
Public Sub NeonJobRun(ByVal job As String, ByVal ttl As String)
    Dim f As Object
    gJob = job: gProgTitle = ttl: gJobOn = False
    NeonRunMode = 5
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmNeonRun")
    On Error GoTo 0
    If f Is Nothing Then
        NeonRunMode = 0
        NeonJobGo
    Else
        Set gProg = f
        f.Show
        Set gProg = Nothing
        NeonRunMode = 0
        On Error Resume Next
        Unload f
        On Error GoTo 0
    End If
    gJob = "": gJobOn = False
End Sub

' из окна хода работы (его Activate) или сразу: команда задания — уже внутри задания
Public Sub NeonJobGo()
    If gJobOn Then
        Exit Sub
    End If
    gJobOn = True
    gProgT0 = Timer: gProgLast = -1: gProgText = "": gProgTotal = 0
    Select Case gJob
    Case "mono"
        RunMono
    Case "script"
        RunScript
    Case "nest"
        NestSheets
    Case "split"
        SplitLetters
    Case "simp"
        SimplifyContours
    Case "clean"
        CleanContours
    Case "same"
        GroupSame
    Case "len"
        MeasureLength
    Case "sel"
        SelectNeonLines
    Case "grom"
        PlaceGrommets
    Case "noodle"
        MakeNoodles
    Case "box"
        MakeBox
    Case "dxf"
        ImportDxfBatch
    Case "cut"
        FitToCut
    End Select
    gJobOn = False
    NeonProgEnd
End Sub

' идёт ли сейчас задание job (команда вызвана из окна хода работы)
Public Function NeonInJob(ByVal job As String) As Boolean
    If gJobOn Then
        NeonInJob = (gJob = job)
    End If
End Function

Public Function NeonJobTitle() As String
    NeonJobTitle = gProgTitle
End Function

' новый этап: подпись и число шагов (0 — без счёта)
Public Sub NeonProgPhase(ByVal txt As String, ByVal total As Long)
    gProgText = txt: gProgTotal = total: gProgLast = -1: gProgCnt = 0
    NeonProgStep 0
End Sub

' ещё один шаг этапа без известного итога (обход объектов, групп): в окне — сколько уже
Public Sub NeonProgTick()
    gProgCnt = gProgCnt + 1
    NeonProgStep gProgCnt
End Sub

' шаг i этапа: окно обновляется не чаще 5 раз в секунду, тогда же DoEvents — окно не «зависает»
Public Sub NeonProgStep(ByVal i As Long)
    Dim t As Single, s As String, fr As Double
    If gProg Is Nothing Then
        Exit Sub
    End If
    t = Timer
    If gProgLast >= 0 And t >= gProgLast Then
        If t - gProgLast < 0.2 Then
            Exit Sub
        End If
    End If
    gProgLast = t
    fr = -1
    s = gProgText
    If gProgTotal <= 0 And i > 0 Then
        s = NeonLF("prog_count", gProgText, i)
    End If
    If gProgTotal > 0 Then
        If i > gProgTotal Then
            i = gProgTotal
        End If
        fr = i / gProgTotal
        s = NeonLF("prog_step", gProgText, i, gProgTotal)
    End If
    t = t - gProgT0
    If t < 0 Then
        t = t + 86400
    End If
    On Error Resume Next
    gProg.ProgShow s, fr, NeonLF("prog_time", Format$(t, "0"))
    DoEvents
    On Error GoTo 0
End Sub

' работа кончилась (дальше — отчёт или ошибка): окно хода работы убрать
Public Sub NeonProgEnd()
    If gProg Is Nothing Then
        Exit Sub
    End If
    On Error Resume Next
    gProg.Hide
    On Error GoTo 0
    Set gProg = Nothing
End Sub

' окно после действия: ОК — оставить, Отмена (и Esc, крестик) — отменить действие целиком, как Ctrl+Z
' (действие — одна группа отмены). canUndo = False — ничего не поменялось: только ОК
Public Sub NeonReport(ByVal msg As String, ByVal ttl As String, ByVal canUndo As Boolean)
    Dim d As Object
    NeonProgEnd
    If Not canUndo Then
        MsgBox msg, vbInformation, ttl
        Exit Sub
    End If
    If MsgBox(msg & vbCrLf & vbCrLf & NeonL("rep_undo"), vbOKCancel + vbInformation + vbDefaultButton1, ttl) <> vbCancel Then
        Exit Sub
    End If
    On Error Resume Next
    Set d = ActiveDocument
    d.Undo
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        MsgBox NeonL("rep_undo_fail"), vbExclamation, ttl
        Exit Sub
    End If
    ActiveWindow.Refresh
    On Error GoTo 0
End Sub

Public Function FmtNum(ByVal v As Double) As String
    Dim s As String
    s = Trim$(Str$(v))
    If Left$(s, 1) = "." Then
        s = "0" & s
    End If
    FmtNum = s
End Function

Public Sub OpenUrl(ByVal url As String)
    On Error Resume Next
    CreateObject("Shell.Application").ShellExecute url
End Sub
