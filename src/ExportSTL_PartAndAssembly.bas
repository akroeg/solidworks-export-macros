Attribute VB_Name = "Сохранение_в_стл_с_именам"
Option Explicit

' =============================================================================
' Экспорт в .stl с именами:
' - Деталь (*.sldprt): сохраняет видимые твёрдые тела (или только выделенные)
'   в подпапку STL_Bodies\<ИмяДетали>\
' - Сборка (*.sldasm): сохраняет уникальные видимые неподавленные детали
'   (или только выделенные компоненты/подсборки) в STL_Parts\<ИмяСборки>\
'   Имя файла: имя детали (+ _<конфигурация> при нескольких конфигурациях).
' - Пропускает конверты и Toolbox (настраивается флагами ниже).
' - При необходимости разбивает многотельные детали внутри сборки (флаг ниже).
' - Перед экспортом активирует нужный документ (обязательно для STL).
' - В финальном окне две кнопки: «ОК» и «Посмотреть» (открывает папку).
' =============================================================================

' === Настройки ===
Private Const PART_SUBFOLDER As String = "STL_Bodies"
Private Const ASSY_SUBFOLDER As String = "STL_Parts"
Private Const FILE_EXTENSION As String = ".stl"
Private Const IS_STL As Boolean = True
Private Const VISIBLE_ONLY As Boolean = True          ' Для детали: True = только видимые твёрдые тела
Private Const SKIP_ENVELOPES As Boolean = True        ' Для сборки: True = пропускать конверты
Private Const SKIP_TOOLBOX As Boolean = True          ' Для сборки: True = пропускать детали Toolbox
Private Const SPLIT_MULTIBODY_PARTS As Boolean = False ' Для сборки: True = разбивать многотельные детали на отдельные тела
Private Const EXPORT_STL_UNITS As Long = 0            ' 0 = мм (swMM), 3 = дюймы (swINCHES), -1 = оставить текущую настройку SW
Private Const EXPORT_STL_QUALITY As Long = -1         ' -1 = оставить настройку SW, 1 = черновая, 2 = точная

Private Const MAX_WIN_PATH As Long = 255
Private Const SW_NOT_TOOLBOX_PART As Long = 0

' WinAPI для кнопок финального окна («ОК» / «Посмотреть») и открытия папки
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type POINTAPI
    x As Long
    y As Long
End Type

Private Const WH_CBT As Long = 5
Private Const HCBT_ACTIVATE As Long = 5
Private Const IDYES As Long = 6
Private Const IDNO As Long = 7
Private Const SW_SHOWNORMAL As Long = 1

#If VBA7 Then
    Private Declare PtrSafe Function SetWindowsHookExW Lib "user32" (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
    Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal hhk As LongPtr) As Long
    Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal hhk As LongPtr, ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
    Private Declare PtrSafe Function GetDlgItem Lib "user32" (ByVal hDlg As LongPtr, ByVal nIDDlgItem As Long) As LongPtr
    Private Declare PtrSafe Function SetDlgItemTextW Lib "user32" (ByVal hDlg As LongPtr, ByVal nIDDlgItem As Long, ByVal lpString As LongPtr) As Long
    Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, ByRef lpRect As RECT) As Long
    Private Declare PtrSafe Function ScreenToClient Lib "user32" (ByVal hwnd As LongPtr, ByRef lpPoint As POINTAPI) As Long
    Private Declare PtrSafe Function MoveWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
    Private Declare PtrSafe Function GetClassNameW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpClassName As LongPtr, ByVal nMaxCount As Long) As Long
    Private Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
    Private Declare PtrSafe Function ShellExecuteW Lib "shell32" (ByVal hwnd As LongPtr, ByVal lpOperation As LongPtr, ByVal lpFile As LongPtr, ByVal lpParameters As LongPtr, ByVal lpDirectory As LongPtr, ByVal nShowCmd As Long) As LongPtr
    Private m_hHook As LongPtr
#Else
    Private Declare Function SetWindowsHookExW Lib "user32" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
    Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hhk As Long) As Long
    Private Declare Function CallNextHookEx Lib "user32" (ByVal hhk As Long, ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
    Private Declare Function GetDlgItem Lib "user32" (ByVal hDlg As Long, ByVal nIDDlgItem As Long) As Long
    Private Declare Function SetDlgItemTextW Lib "user32" (ByVal hDlg As Long, ByVal nIDDlgItem As Long, ByVal lpString As Long) As Long
    Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, ByRef lpRect As RECT) As Long
    Private Declare Function ScreenToClient Lib "user32" (ByVal hwnd As Long, ByRef lpPoint As POINTAPI) As Long
    Private Declare Function MoveWindow Lib "user32" (ByVal hwnd As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
    Private Declare Function GetClassNameW Lib "user32" (ByVal hwnd As Long, ByVal lpClassName As Long, ByVal nMaxCount As Long) As Long
    Private Declare Function GetWindowTextW Lib "user32" (ByVal hwnd As Long, ByVal lpString As Long, ByVal nMaxCount As Long) As Long
    Private Declare Function ShellExecuteW Lib "shell32" (ByVal hwnd As Long, ByVal lpOperation As Long, ByVal lpFile As Long, ByVal lpParameters As Long, ByVal lpDirectory As Long, ByVal nShowCmd As Long) As Long
    Private m_hHook As Long
#End If
Private m_ExpectedTitle As String

' Сохранение/восстановление пользовательских настроек SolidWorks
Private m_PrefsSaved As Boolean
Private m_OrigStlUnits As Long
Private m_OrigStlQuality As Long
Private m_OrigStlShowInfo As Boolean
Private m_OrigStlSingleFile As Boolean

Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "Нет открытого документа!", vbExclamation, "Экспорт в STL"
        Exit Sub
    End If

    Select Case swModel.GetType
        Case swDocumentTypes_e.swDocPART
            ExportPartBodies swApp, swModel
        Case swDocumentTypes_e.swDocASSEMBLY
            ExportAssemblyParts swApp, swModel
        Case Else
            MsgBox "Макрос работает только с деталями (*.sldprt) и сборками (*.sldasm).", vbExclamation, "Экспорт в STL"
    End Select
End Sub

' =============================================================================
' Режим 1: Экспорт твёрдых тел детали (выделенных или всех видимых)
' =============================================================================
Private Sub ExportPartBodies(ByVal swApp As SldWorks.SldWorks, ByVal swModel As SldWorks.ModelDoc2)
    Dim modelPath As String
    modelPath = swModel.GetPathName
    If modelPath = "" Then
        MsgBox "Сначала сохраните деталь на диск, чтобы определить папку для экспорта.", vbExclamation, "Экспорт в STL"
        Exit Sub
    End If

    Dim templatePath As String
    templatePath = swApp.GetUserPreferenceStringValue(swUserPreferenceStringValue_e.swDefaultTemplatePart)
    If templatePath = "" Or Dir(templatePath) = "" Then
        MsgBox "Не найден шаблон детали по умолчанию:" & vbCrLf & templatePath & vbCrLf & _
               "Укажите его в: Параметры -> Настройки пользователя -> Шаблоны по умолчанию.", _
               vbCritical, "Экспорт в STL"
        Exit Sub
    End If

    Dim bodyList As Collection
    Set bodyList = GetTargetBodiesForPart(swModel)
    If bodyList.Count = 0 Then
        MsgBox "В детали нет твёрдых тел для экспорта.", vbInformation, "Экспорт в STL"
        Exit Sub
    End If

    Dim partFolderName As String
    partFolderName = SanitizeFileName(GetFileNameWithoutExt(modelPath))

    Dim baseFolder As String
    baseFolder = Left(modelPath, InStrRev(modelPath, "\")) & PART_SUBFOLDER & "\" & partFolderName
    If Not EnsureFolderExists(baseFolder) Then
        MsgBox "Не удалось создать папку для сохранения:" & vbCrLf & baseFolder, vbCritical, "Экспорт в STL"
        Exit Sub
    End If

    Dim saveDir As String
    saveDir = baseFolder & "\"

    Dim origDocTitle As String
    origDocTitle = swModel.GetTitle

    Dim origVisible As Object
    Dim touchedTitles As Object
    Set origVisible = SnapshotVisibleDocs(swApp)
    Set touchedTitles = CreateObject("Scripting.Dictionary")
    touchedTitles.CompareMode = vbTextCompare

    Dim swView As SldWorks.ModelView
    Dim origGfx As Boolean
    Dim hasGfx As Boolean
    origGfx = True
    hasGfx = False
    On Error Resume Next
    Set swView = swModel.ActiveView
    If Not swView Is Nothing Then
        origGfx = swView.EnableGraphicsUpdate
        swView.EnableGraphicsUpdate = False
        hasGfx = True
    End If
    On Error GoTo 0

    ApplyExportPreferences swApp

    Dim pb As SldWorks.UserProgressBar
    Dim hasPB As Boolean
    On Error Resume Next
    hasPB = swApp.GetUserProgressBar(pb)
    If hasPB And Not pb Is Nothing Then
        pb.Start 0, bodyList.Count, "Экспорт в STL"
    End If
    On Error GoTo 0

    Dim usedNames As Object
    Set usedNames = CreateObject("Scripting.Dictionary")
    usedNames.CompareMode = vbTextCompare

    Dim i As Long
    Dim savedCount As Long
    Dim failedCount As Long
    Dim errReport As String
    Dim errShown As Long
    Dim cancelled As Boolean

    For i = 1 To bodyList.Count
        Dim swBody As SldWorks.Body2
        Dim rawName As String
        Dim safeName As String
        Dim filePath As String
        Dim bodyErr As String

        Set swBody = bodyList(i)
        rawName = swBody.Name
        safeName = GetUniqueFileName(usedNames, SanitizeFileName(rawName))
        filePath = saveDir & safeName & FILE_EXTENSION

        If hasPB And Not pb Is Nothing Then
            On Error Resume Next
            pb.UpdateTitle "Экспорт в STL (" & i & "/" & bodyList.Count & "): " & rawName
            If pb.UpdateProgress(i) = swUpdateProgressError_e.swUpdateProgressError_UserCancel Then
                On Error GoTo 0
                cancelled = True
                Exit For
            End If
            On Error GoTo 0
        End If

        bodyErr = ExportSingleBody(swApp, swBody, templatePath, filePath, touchedTitles)
        If bodyErr = "" Then
            savedCount = savedCount + 1
        Else
            failedCount = failedCount + 1
            If errShown < 10 Then
                errReport = errReport & vbCrLf & "- " & rawName & ": " & bodyErr
                errShown = errShown + 1
            End If
        End If
    Next i

    ' Восстановление состояния SolidWorks до показа окна
    On Error Resume Next
    If hasPB And Not pb Is Nothing Then
        pb.End
        Set pb = Nothing
    End If
    ' Закрываем все временные/промежуточные документы до показа финального окна
    CloseTouchedIntermediateDocs swApp, origVisible, touchedTitles
    RestoreExportPreferences swApp
    Dim actErr As Long
    If IS_STL Or StrComp(GetActiveDocTitle(swApp), origDocTitle, vbTextCompare) <> 0 Then
        swApp.ActivateDoc3 origDocTitle, False, swRebuildOnActivation_e.swDontRebuildActiveDoc, actErr
    End If
    If hasGfx And Not swView Is Nothing Then
        swView.EnableGraphicsUpdate = origGfx
    End If
    On Error GoTo 0

    ShowSummaryDialog savedCount, bodyList.Count, saveDir, baseFolder, failedCount, errReport, errShown, "тел", cancelled
End Sub

Private Function GetTargetBodiesForPart(ByVal swModel As SldWorks.ModelDoc2) As Collection
    Dim result As New Collection
    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare

    ' Сначала проверяем выделенные твёрдые тела
    Dim swSelMgr As SldWorks.SelectionMgr
    Set swSelMgr = swModel.SelectionManager
    If Not swSelMgr Is Nothing Then
        Dim selCount As Long
        Dim j As Long
        selCount = swSelMgr.GetSelectedObjectCount2(-1)
        For j = 1 To selCount
            If swSelMgr.GetSelectedObjectType3(j, -1) = swSelectType_e.swSelSOLIDBODIES Then
                Dim selBody As SldWorks.Body2
                Set selBody = swSelMgr.GetSelectedObject6(j, -1)
                If Not selBody Is Nothing Then
                    If Not seen.Exists(selBody.Name) Then
                        seen.Add selBody.Name, True
                        result.Add selBody
                    End If
                End If
            End If
        Next j
    End If

    ' Если тела не выделены — берём все видимые твёрдые тела
    If result.Count = 0 Then
        Dim swPart As SldWorks.PartDoc
        Dim swBodyArr As Variant
        Dim k As Long
        Set swPart = swModel
        swBodyArr = swPart.GetBodies2(swBodyType_e.swSolidBody, VISIBLE_ONLY)
        If Not IsEmpty(swBodyArr) Then
            For k = LBound(swBodyArr) To UBound(swBodyArr)
                Dim b As SldWorks.Body2
                Set b = swBodyArr(k)
                If Not b Is Nothing Then
                    result.Add b
                End If
            Next k
        End If
    End If

    Set GetTargetBodiesForPart = result
End Function

Private Function ExportSingleBody(ByVal swApp As SldWorks.SldWorks, ByVal swBody As SldWorks.Body2, _
                                  ByVal templatePath As String, ByVal filePath As String, _
                                  ByVal touchedTitles As Object) As String
    Dim swTempDoc As SldWorks.ModelDoc2
    Dim swTempPart As SldWorks.PartDoc
    Dim swBodyCopy As Object
    Dim swFeat As Object
    Dim lErrors As Long
    Dim lWarnings As Long
    Dim actErr As Long
    Dim bRet As Boolean
    Dim errMsg As String
    Dim tempTitle As String

    If Len(filePath) > MAX_WIN_PATH Then
        ExportSingleBody = "путь превышает " & MAX_WIN_PATH & " символов (" & Len(filePath) & ")"
        Exit Function
    End If

    On Error GoTo BodyErr

    Set swBodyCopy = swBody.Copy
    If swBodyCopy Is Nothing Then
        errMsg = "не удалось скопировать геометрию тела"
        GoTo BodyCleanup
    End If

    Set swTempDoc = swApp.NewDocument(templatePath, 0, 0, 0)
    If swTempDoc Is Nothing Then
        errMsg = "не удалось создать временный документ детали"
        GoTo BodyCleanup
    End If
    tempTitle = swTempDoc.GetTitle
    If Not touchedTitles Is Nothing And tempTitle <> "" Then
        If Not touchedTitles.Exists(tempTitle) Then touchedTitles.Add tempTitle, True
    End If

    Set swTempPart = swTempDoc
    Set swFeat = swTempPart.CreateFeatureFromBody3(swBodyCopy, False, swCreateFeatureBodyOpts_e.swCreateFeatureBodySimplify)
    If swFeat Is Nothing Then
        errMsg = "не удалось вставить тело во временную деталь"
        GoTo BodyCleanup
    End If

    ' Для STL обязательно активируем временный документ (SaveAs3 берёт ActiveDoc).
    ' Для STEP не переключаем окна, чтобы не перегружать интерфейс SolidWorks.
    If IS_STL Then
        swApp.ActivateDoc3 tempTitle, False, swRebuildOnActivation_e.swDontRebuildActiveDoc, actErr
        Dim swActiveNow As SldWorks.ModelDoc2
        Set swActiveNow = swApp.ActiveDoc
        If swActiveNow Is Nothing Then
            errMsg = "не удалось активировать временный документ (actErr=" & actErr & ")"
            GoTo BodyCleanup
        ElseIf StrComp(swActiveNow.GetTitle, tempTitle, vbTextCompare) <> 0 Then
            errMsg = "не удалось переключить активное окно на временную деталь (actErr=" & actErr & ")"
            GoTo BodyCleanup
        End If
    End If

    lErrors = 0
    lWarnings = 0
    bRet = swTempDoc.Extension.SaveAs3(filePath, _
        swSaveAsVersion_e.swSaveAsCurrentVersion, _
        swSaveAsOptions_e.swSaveAsOptions_Silent, _
        Nothing, Nothing, lErrors, lWarnings)

    If (bRet <> False) And (lErrors = 0) Then
        ' OK
    Else
        errMsg = "ошибка SaveAs3 (" & DescribeSaveErrors(lErrors, lWarnings) & ")"
    End If

BodyCleanup:
    On Error Resume Next
    If Not swTempDoc Is Nothing Then
        Dim finalTempTitle As String
        finalTempTitle = swTempDoc.GetTitle
        If Not touchedTitles Is Nothing And finalTempTitle <> "" Then
            If Not touchedTitles.Exists(finalTempTitle) Then touchedTitles.Add finalTempTitle, True
        End If
        If finalTempTitle <> "" Then swApp.CloseDoc finalTempTitle
        If tempTitle <> "" And StrComp(tempTitle, finalTempTitle, vbTextCompare) <> 0 Then
            swApp.CloseDoc tempTitle
        End If
        Set swTempPart = Nothing
        Set swTempDoc = Nothing
    End If
    Set swBodyCopy = Nothing
    Set swFeat = Nothing
    On Error GoTo 0

    ExportSingleBody = errMsg
    Exit Function

BodyErr:
    errMsg = "исключение VBA " & Err.Number & ": " & Err.Description
    Resume BodyCleanup
End Function

' =============================================================================
' Режим 2: Экспорт уникальных видимых деталей сборки (рекурсивно / по выделению)
' =============================================================================
Private Sub ExportAssemblyParts(ByVal swApp As SldWorks.SldWorks, ByVal swModel As SldWorks.ModelDoc2)
    Dim assyPath As String
    assyPath = swModel.GetPathName
    If assyPath = "" Then
        MsgBox "Сначала сохраните сборку на диск, чтобы определить папку для экспорта.", vbExclamation, "Экспорт в STL"
        Exit Sub
    End If

    Dim templatePath As String
    If SPLIT_MULTIBODY_PARTS Then
        templatePath = swApp.GetUserPreferenceStringValue(swUserPreferenceStringValue_e.swDefaultTemplatePart)
        If templatePath = "" Or Dir(templatePath) = "" Then
            MsgBox "Для разбивки многотельных деталей не найден шаблон детали по умолчанию:" & vbCrLf & templatePath, _
                   vbCritical, "Экспорт в STL"
            Exit Sub
        End If
    End If

    Dim swAssy As SldWorks.AssemblyDoc
    Set swAssy = swModel

    ' Проверяем, есть ли выделенные компоненты/подсборки
    Dim targetComps As Collection
    Dim usedSelection As Boolean
    Set targetComps = GetTargetComponentsForAssembly(swAssy, swModel, usedSelection)

    If targetComps.Count = 0 Then
        MsgBox "В сборке нет компонентов для экспорта.", vbInformation, "Экспорт в STL"
        Exit Sub
    End If

    ' Проход 1: собираем уникальные видимые детали (ключ = путь|конфигурация)
    Dim uniqueItems As Object
    Dim cfgCounts As Object
    Set uniqueItems = CreateObject("Scripting.Dictionary")
    Set cfgCounts = CreateObject("Scripting.Dictionary")
    uniqueItems.CompareMode = vbTextCompare
    cfgCounts.CompareMode = vbTextCompare

    Dim i As Long
    Dim swComp As SldWorks.Component2
    Dim swCompDoc As SldWorks.ModelDoc2
    Dim compPath As String
    Dim cfgName As String
    Dim baseKey As String
    Dim fullKey As String
    Dim baseFileName As String
    Dim isVirtual As Boolean
    Dim isPart As Boolean
    Dim skipComp As Boolean
    Dim itemInfo As Variant

    For i = 1 To targetComps.Count
        Set swComp = targetComps(i)
        If Not swComp Is Nothing Then
            skipComp = False
            If usedSelection Then
                If swComp.IsSuppressed Then skipComp = True
                If Not skipComp And SKIP_ENVELOPES Then
                    If swComp.IsEnvelope Then skipComp = True
                End If
            Else
                If Not IsComponentEffectivelyVisible(swComp) Then skipComp = True
            End If

            If Not skipComp Then
                compPath = swComp.GetPathName
                isVirtual = swComp.IsVirtual

                isPart = False
                Set swCompDoc = swComp.GetModelDoc2
                If Not swCompDoc Is Nothing Then
                    isPart = (swCompDoc.GetType = swDocumentTypes_e.swDocPART)
                ElseIf compPath <> "" Then
                    isPart = (LCase(Right(compPath, 7)) = ".sldprt")
                End If

                ' Проверка Toolbox, если документ уже загружен
                If isPart And SKIP_TOOLBOX And Not swCompDoc Is Nothing Then
                    If IsToolboxDocument(swCompDoc) Then isPart = False
                End If

                If isPart Then
                    cfgName = swComp.ReferencedConfiguration
                    If isVirtual Or compPath = "" Then
                        If Not swCompDoc Is Nothing Then
                            baseFileName = StripExtension(swCompDoc.GetTitle)
                        Else
                            baseFileName = swComp.Name2
                        End If
                        baseKey = "virtual|" & LCase(baseFileName)
                    Else
                        baseFileName = GetFileNameWithoutExt(compPath)
                        baseKey = LCase(compPath)
                    End If

                    fullKey = baseKey & "|" & LCase(cfgName)
                    If Not uniqueItems.Exists(fullKey) Then
                        ' (0)=compPath, (1)=cfgName, (2)=baseFileName, (3)=baseKey, (4)=swComp, (5)=isVirtual
                        uniqueItems.Add fullKey, Array(compPath, cfgName, baseFileName, baseKey, swComp, isVirtual)
                        If cfgCounts.Exists(baseKey) Then
                            cfgCounts(baseKey) = cfgCounts(baseKey) + 1
                        Else
                            cfgCounts.Add baseKey, 1
                        End If
                    End If
                End If
            End If
        End If
    Next i

    If uniqueItems.Count = 0 Then
        MsgBox "В сборке нет видимых неподавленных деталей для экспорта.", vbInformation, "Экспорт в STL"
        Exit Sub
    End If

    Dim assyFolderName As String
    assyFolderName = SanitizeFileName(GetFileNameWithoutExt(assyPath))

    Dim baseFolder As String
    baseFolder = Left(assyPath, InStrRev(assyPath, "\")) & ASSY_SUBFOLDER & "\" & assyFolderName
    If Not EnsureFolderExists(baseFolder) Then
        MsgBox "Не удалось создать папку для сохранения:" & vbCrLf & baseFolder, vbCritical, "Экспорт в STL"
        Exit Sub
    End If

    Dim saveDir As String
    saveDir = baseFolder & "\"

    Dim origDocTitle As String
    origDocTitle = swModel.GetTitle

    Dim origVisible As Object
    Dim touchedTitles As Object
    Set origVisible = SnapshotVisibleDocs(swApp)
    Set touchedTitles = CreateObject("Scripting.Dictionary")
    touchedTitles.CompareMode = vbTextCompare

    Dim swView As SldWorks.ModelView
    Dim origGfx As Boolean
    Dim hasGfx As Boolean
    origGfx = True
    hasGfx = False
    On Error Resume Next
    Set swView = swModel.ActiveView
    If Not swView Is Nothing Then
        origGfx = swView.EnableGraphicsUpdate
        swView.EnableGraphicsUpdate = False
        hasGfx = True
    End If
    On Error GoTo 0

    ApplyExportPreferences swApp

    Dim pb As SldWorks.UserProgressBar
    Dim hasPB As Boolean
    On Error Resume Next
    hasPB = swApp.GetUserProgressBar(pb)
    If hasPB And Not pb Is Nothing Then
        pb.Start 0, uniqueItems.Count, "Экспорт в STL"
    End If
    On Error GoTo 0

    Dim usedNames As Object
    Set usedNames = CreateObject("Scripting.Dictionary")
    usedNames.CompareMode = vbTextCompare

    Dim keys As Variant
    keys = uniqueItems.Keys

    Dim savedCount As Long
    Dim totalCount As Long
    Dim failedCount As Long
    Dim errReport As String
    Dim errShown As Long
    Dim cancelled As Boolean
    Dim anySplit As Boolean

    ' Проход 2: экспортируем каждую уникальную пару (деталь, конфигурация)
    For i = LBound(keys) To UBound(keys)
        itemInfo = uniqueItems(keys(i))
        compPath = CStr(itemInfo(0))
        cfgName = CStr(itemInfo(1))
        baseFileName = CStr(itemInfo(2))
        baseKey = CStr(itemInfo(3))
        Set swComp = itemInfo(4)
        isVirtual = CBool(itemInfo(5))

        Dim rawName As String
        Dim safeName As String
        Dim filePath As String
        Dim compErr As String
        Dim lErrors As Long
        Dim lWarnings As Long
        Dim actErr As Long
        Dim bRet As Boolean
        Dim openedHere As Boolean
        Dim wasVisible As Boolean
        Dim needRestoreCfg As Boolean
        Dim origCfg As String
        Dim swExportDoc As SldWorks.ModelDoc2
        Dim exportTitle As String
        Dim skippedToolboxLate As Boolean

        rawName = baseFileName
        If cfgCounts(baseKey) > 1 And cfgName <> "" Then
            rawName = baseFileName & "_" & cfgName
        End If

        If hasPB And Not pb Is Nothing Then
            On Error Resume Next
            pb.UpdateTitle "Экспорт в STL (" & (i - LBound(keys) + 1) & "/" & uniqueItems.Count & "): " & rawName
            If pb.UpdateProgress(i - LBound(keys) + 1) = swUpdateProgressError_e.swUpdateProgressError_UserCancel Then
                On Error GoTo 0
                cancelled = True
                Exit For
            End If
            On Error GoTo 0
        End If

        compErr = ""
        lErrors = 0
        lWarnings = 0
        actErr = 0
        openedHere = False
        wasVisible = False
        needRestoreCfg = False
        origCfg = ""
        exportTitle = ""
        skippedToolboxLate = False
        Set swExportDoc = Nothing

        On Error GoTo CompError

        Set swExportDoc = swComp.GetModelDoc2
        If swExportDoc Is Nothing Then
            If Not isVirtual And compPath <> "" Then
                Dim wasOpen As Boolean
                wasOpen = Not (swApp.GetOpenDocumentByName(compPath) Is Nothing)
                Set swExportDoc = swApp.OpenDoc6(compPath, _
                    swDocumentTypes_e.swDocPART, _
                    swOpenDocOptions_e.swOpenDocOptions_Silent Or swOpenDocOptions_e.swOpenDocOptions_ReadOnly, _
                    cfgName, lErrors, lWarnings)
                If Not swExportDoc Is Nothing And Not wasOpen Then
                    openedHere = True
                End If
            End If
        End If

        If swExportDoc Is Nothing Then
            If isVirtual Then
                compErr = "виртуальный компонент не загружен в память"
            Else
                compErr = "не удалось загрузить документ детали (Errors=" & lErrors & ", Warnings=" & lWarnings & ")"
            End If
            totalCount = totalCount + 1
            GoTo CompDone
        End If

        ' Повторная проверка Toolbox для деталей, которые были сокращены/закрыты в проходе 1
        If SKIP_TOOLBOX Then
            If IsToolboxDocument(swExportDoc) Then
                skippedToolboxLate = True
                GoTo CompDone
            End If
        End If

        exportTitle = swExportDoc.GetTitle
        If openedHere Then
            wasVisible = False
        Else
            wasVisible = origVisible.Exists(exportTitle)
        End If
        If Not wasVisible And exportTitle <> "" Then
            If Not touchedTitles.Exists(exportTitle) Then touchedTitles.Add exportTitle, True
        End If

        ' Если у детали открыта другая конфигурация — временно переключаем и потом вернём
        If cfgName <> "" Then
            Dim swCfgMgr As SldWorks.ConfigurationManager
            Dim swActiveCfg As SldWorks.Configuration
            Set swCfgMgr = swExportDoc.ConfigurationManager
            If Not swCfgMgr Is Nothing Then
                Set swActiveCfg = swCfgMgr.ActiveConfiguration
                If Not swActiveCfg Is Nothing Then
                    origCfg = swActiveCfg.Name
                    If StrComp(origCfg, cfgName, vbTextCompare) <> 0 Then
                        If swExportDoc.ShowConfiguration2(cfgName) Then
                            needRestoreCfg = True
                        Else
                            totalCount = totalCount + 1
                            compErr = "не удалось активировать конфигурацию '" & cfgName & "'"
                            GoTo CompDone
                        End If
                    End If
                End If
            End If
        End If

        ' Проверка режима разбивки многотельных деталей внутри сборки
        Dim didSplit As Boolean
        didSplit = False
        If SPLIT_MULTIBODY_PARTS Then
            Dim swExportPart As SldWorks.PartDoc
            Dim vBodies As Variant
            Set swExportPart = swExportDoc
            vBodies = swExportPart.GetBodies2(swBodyType_e.swSolidBody, VISIBLE_ONLY)
            If Not IsEmpty(vBodies) Then
                If (UBound(vBodies) - LBound(vBodies) + 1) > 1 Then
                    didSplit = True
                    anySplit = True
                    Dim bi As Long
                    For bi = LBound(vBodies) To UBound(vBodies)
                        Dim mbBody As SldWorks.Body2
                        Dim mbRaw As String
                        Dim mbSafe As String
                        Dim mbPath As String
                        Dim mbErr As String
                        Set mbBody = vBodies(bi)
                        mbRaw = rawName & "_" & mbBody.Name
                        mbSafe = GetUniqueFileName(usedNames, SanitizeFileName(mbRaw))
                        mbPath = saveDir & mbSafe & FILE_EXTENSION
                        totalCount = totalCount + 1
                        mbErr = ExportSingleBody(swApp, mbBody, templatePath, mbPath, touchedTitles)
                        If mbErr = "" Then
                            savedCount = savedCount + 1
                        Else
                            failedCount = failedCount + 1
                            If errShown < 10 Then
                                errReport = errReport & vbCrLf & "- " & mbRaw & ": " & mbErr
                                errShown = errShown + 1
                            End If
                        End If
                    Next bi
                End If
            End If
        End If

        If Not didSplit Then
            totalCount = totalCount + 1
            safeName = GetUniqueFileName(usedNames, SanitizeFileName(rawName))
            filePath = saveDir & safeName & FILE_EXTENSION

            If Len(filePath) > MAX_WIN_PATH Then
                compErr = "путь превышает " & MAX_WIN_PATH & " символов (" & Len(filePath) & ")"
                GoTo CompDone
            End If

            ' Для STL обязательно активируем документ детали (SaveAs3 всегда берёт ActiveDoc!).
            ' Для STEP не переключаем окна, чтобы не перегружать интерфейс SolidWorks.
            If IS_STL Then
                swApp.ActivateDoc3 exportTitle, False, swRebuildOnActivation_e.swDontRebuildActiveDoc, actErr
                Dim swActivePart As SldWorks.ModelDoc2
                Set swActivePart = swApp.ActiveDoc
                If swActivePart Is Nothing Then
                    compErr = "не удалось активировать окно детали (actErr=" & actErr & ")"
                    GoTo CompDone
                ElseIf StrComp(swActivePart.GetTitle, exportTitle, vbTextCompare) <> 0 Then
                    compErr = "не удалось переключить активное окно на деталь (actErr=" & actErr & ")"
                    GoTo CompDone
                End If
            End If

            lErrors = 0
            lWarnings = 0
            bRet = swExportDoc.Extension.SaveAs3(filePath, _
                swSaveAsVersion_e.swSaveAsCurrentVersion, _
                swSaveAsOptions_e.swSaveAsOptions_Silent, _
                Nothing, Nothing, lErrors, lWarnings)

            If (bRet <> False) And (lErrors = 0) Then
                savedCount = savedCount + 1
            Else
                compErr = "ошибка SaveAs3 (" & DescribeSaveErrors(lErrors, lWarnings) & ")"
            End If
        End If

CompDone:
        On Error Resume Next
        If needRestoreCfg And Not swExportDoc Is Nothing And origCfg <> "" Then
            swExportDoc.ShowConfiguration2 origCfg
        End If
        If (openedHere Or Not wasVisible) And Not swExportDoc Is Nothing Then
            Dim curExpTitle As String
            curExpTitle = swExportDoc.GetTitle
            If curExpTitle <> "" Then swApp.CloseDoc curExpTitle
            If exportTitle <> "" And StrComp(exportTitle, curExpTitle, vbTextCompare) <> 0 Then
                swApp.CloseDoc exportTitle
            End If
            If Not swExportDoc Is Nothing Then
                If swExportDoc.Visible Then swExportDoc.Visible = False
            End If
        End If
        Set swExportDoc = Nothing
        On Error GoTo 0

        If Not skippedToolboxLate And compErr <> "" Then
            failedCount = failedCount + 1
            If errShown < 10 Then
                errReport = errReport & vbCrLf & "- " & rawName & ": " & compErr
                errShown = errShown + 1
            End If
        End If
        GoTo NextComp

CompError:
        compErr = "исключение VBA " & Err.Number & ": " & Err.Description
        Resume CompDone

NextComp:
    Next i

    ' Восстановление состояния SolidWorks до показа окна
    On Error Resume Next
    If hasPB And Not pb Is Nothing Then
        pb.End
        Set pb = Nothing
    End If
    ' Закрываем все временные/промежуточные окна документов до показа финального уведомления
    CloseTouchedIntermediateDocs swApp, origVisible, touchedTitles
    RestoreExportPreferences swApp
    Dim restoreActErr As Long
    If IS_STL Or anySplit Or StrComp(GetActiveDocTitle(swApp), origDocTitle, vbTextCompare) <> 0 Then
        swApp.ActivateDoc3 origDocTitle, False, swRebuildOnActivation_e.swDontRebuildActiveDoc, restoreActErr
    End If
    If hasGfx And Not swView Is Nothing Then
        swView.EnableGraphicsUpdate = origGfx
    End If
    On Error GoTo 0

    Dim unitWord As String
    If anySplit Then
        unitWord = "файлов"
    Else
        unitWord = "деталей"
    End If

    ShowSummaryDialog savedCount, totalCount, saveDir, baseFolder, failedCount, errReport, errShown, unitWord, cancelled
End Sub

Private Function GetTargetComponentsForAssembly(ByVal swAssy As SldWorks.AssemblyDoc, _
                                                ByVal swModel As SldWorks.ModelDoc2, _
                                                ByRef usedSelection As Boolean) As Collection
    Dim result As New Collection
    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    usedSelection = False

    Dim swSelMgr As SldWorks.SelectionMgr
    Set swSelMgr = swModel.SelectionManager
    If Not swSelMgr Is Nothing Then
        Dim selCount As Long
        Dim j As Long
        selCount = swSelMgr.GetSelectedObjectCount2(-1)
        For j = 1 To selCount
            If swSelMgr.GetSelectedObjectType3(j, -1) = swSelectType_e.swSelCOMPONENTS Then
                Dim selComp As SldWorks.Component2
                Set selComp = swSelMgr.GetSelectedObject6(j, -1)
                If Not selComp Is Nothing Then
                    CollectComponentRecursive selComp, result, seen
                End If
            End If
        Next j
    End If

    If result.Count > 0 Then
        usedSelection = True
    Else
        Dim vComps As Variant
        Dim k As Long
        vComps = swAssy.GetComponents(False)
        If Not IsEmpty(vComps) Then
            For k = LBound(vComps) To UBound(vComps)
                Dim c As SldWorks.Component2
                Set c = vComps(k)
                If Not c Is Nothing Then
                    result.Add c
                End If
            Next k
        End If
    End If

    Set GetTargetComponentsForAssembly = result
End Function

Private Sub CollectComponentRecursive(ByVal swComp As SldWorks.Component2, _
                                      ByVal result As Collection, ByVal seen As Object)
    If swComp Is Nothing Then Exit Sub
    If swComp.IsSuppressed Then Exit Sub
    If SKIP_ENVELOPES Then
        If swComp.IsEnvelope Then Exit Sub
    End If

    Dim compName As String
    compName = swComp.Name2
    If Not seen.Exists(compName) Then
        seen.Add compName, True
        result.Add swComp
    End If

    Dim vChildren As Variant
    vChildren = swComp.GetChildren
    If Not IsEmpty(vChildren) Then
        Dim idx As Long
        For idx = LBound(vChildren) To UBound(vChildren)
            Dim child As SldWorks.Component2
            Set child = vChildren(idx)
            If Not child Is Nothing Then
                If child.Visible <> swComponentVisibilityState_e.swComponentHidden Then
                    CollectComponentRecursive child, result, seen
                End If
            End If
        Next idx
    End If
End Sub

Private Function IsComponentEffectivelyVisible(ByVal swComp As SldWorks.Component2) As Boolean
    Dim cur As SldWorks.Component2
    Set cur = swComp
    Do While Not cur Is Nothing
        If cur.IsSuppressed Then Exit Function
        If cur.Visible = swComponentVisibilityState_e.swComponentHidden Then Exit Function
        If SKIP_ENVELOPES Then
            If cur.IsEnvelope Then Exit Function
        End If
        Set cur = cur.GetParent
    Loop
    IsComponentEffectivelyVisible = True
End Function

Private Function SnapshotVisibleDocs(ByVal swApp As SldWorks.SldWorks) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    On Error Resume Next
    Dim vDocs As Variant
    vDocs = swApp.GetDocuments
    If Not IsEmpty(vDocs) Then
        Dim idx As Long
        For idx = LBound(vDocs) To UBound(vDocs)
            Dim d As SldWorks.ModelDoc2
            Set d = vDocs(idx)
            If Not d Is Nothing Then
                If d.Visible Then
                    Dim t As String
                    t = d.GetTitle
                    If t <> "" And Not dict.Exists(t) Then dict.Add t, True
                End If
            End If
        Next idx
    End If
    On Error GoTo 0

    Set SnapshotVisibleDocs = dict
End Function

Private Sub CloseTouchedIntermediateDocs(ByVal swApp As SldWorks.SldWorks, _
                                         ByVal origVisible As Object, _
                                         ByVal touchedTitles As Object)
    If touchedTitles Is Nothing Then Exit Sub
    If touchedTitles.Count = 0 Then Exit Sub

    On Error Resume Next
    Dim tKeys As Variant
    tKeys = touchedTitles.Keys
    Dim idx As Long
    For idx = LBound(tKeys) To UBound(tKeys)
        Dim tName As String
        tName = CStr(tKeys(idx))
        If tName <> "" And Not origVisible.Exists(tName) Then
            swApp.CloseDoc tName
        End If
    Next idx

    ' Страховка: если какое-то из затронутых нами окон всё ещё видимо — скрываем его
    Dim vDocs As Variant
    vDocs = swApp.GetDocuments
    If Not IsEmpty(vDocs) Then
        For idx = LBound(vDocs) To UBound(vDocs)
            Dim d As SldWorks.ModelDoc2
            Set d = vDocs(idx)
            If Not d Is Nothing Then
                If d.Visible Then
                    Dim curT As String
                    curT = d.GetTitle
                    If curT <> "" And touchedTitles.Exists(curT) And Not origVisible.Exists(curT) Then
                        d.Visible = False
                    End If
                End If
            End If
        Next idx
    End If
    On Error GoTo 0
End Sub

Private Function GetActiveDocTitle(ByVal swApp As SldWorks.SldWorks) As String
    On Error Resume Next
    Dim d As SldWorks.ModelDoc2
    Set d = swApp.ActiveDoc
    If Not d Is Nothing Then GetActiveDocTitle = d.GetTitle
    On Error GoTo 0
End Function

Private Function IsToolboxDocument(ByVal swDoc As SldWorks.ModelDoc2) As Boolean
    On Error Resume Next
    If Not swDoc Is Nothing Then
        IsToolboxDocument = (swDoc.Extension.ToolboxPartType <> SW_NOT_TOOLBOX_PART)
    End If
    On Error GoTo 0
End Function

Private Sub ApplyExportPreferences(ByVal swApp As SldWorks.SldWorks)
    On Error Resume Next
    If IS_STL Then
        m_OrigStlUnits = swApp.GetUserPreferenceIntegerValue(swUserPreferenceIntegerValue_e.swExportStlUnits)
        m_OrigStlQuality = swApp.GetUserPreferenceIntegerValue(swUserPreferenceIntegerValue_e.swSTLQuality)
        m_OrigStlShowInfo = swApp.GetUserPreferenceToggle(swUserPreferenceToggle_e.swSTLShowInfoOnSave)
        m_OrigStlSingleFile = swApp.GetUserPreferenceToggle(swUserPreferenceToggle_e.swSTLComponentsIntoOneFile)
        m_PrefsSaved = True

        If EXPORT_STL_UNITS >= 0 Then
            swApp.SetUserPreferenceIntegerValue swUserPreferenceIntegerValue_e.swExportStlUnits, EXPORT_STL_UNITS
        End If
        If EXPORT_STL_QUALITY > 0 Then
            swApp.SetUserPreferenceIntegerValue swUserPreferenceIntegerValue_e.swSTLQuality, EXPORT_STL_QUALITY
        End If
        swApp.SetUserPreferenceToggle swUserPreferenceToggle_e.swSTLShowInfoOnSave, False
        swApp.SetUserPreferenceToggle swUserPreferenceToggle_e.swSTLComponentsIntoOneFile, True
    Else
        ' STEP-настройки не применяются в STL-макросе
    End If
    On Error GoTo 0
End Sub

Private Sub RestoreExportPreferences(ByVal swApp As SldWorks.SldWorks)
    If Not m_PrefsSaved Then Exit Sub
    On Error Resume Next
    If IS_STL Then
        swApp.SetUserPreferenceIntegerValue swUserPreferenceIntegerValue_e.swExportStlUnits, m_OrigStlUnits
        swApp.SetUserPreferenceIntegerValue swUserPreferenceIntegerValue_e.swSTLQuality, m_OrigStlQuality
        swApp.SetUserPreferenceToggle swUserPreferenceToggle_e.swSTLShowInfoOnSave, m_OrigStlShowInfo
        swApp.SetUserPreferenceToggle swUserPreferenceToggle_e.swSTLComponentsIntoOneFile, m_OrigStlSingleFile
    Else
        ' STEP-настройки не применяются в STL-макросе
    End If
    m_PrefsSaved = False
    On Error GoTo 0
End Sub

Private Function DescribeSaveErrors(ByVal errMask As Long, ByVal warnMask As Long) As String
    Dim parts As String
    If (errMask And 1) <> 0 Then parts = AppendMsg(parts, "общая ошибка сохранения")
    If (errMask And 2) <> 0 Then parts = AppendMsg(parts, "только для чтения")
    If (errMask And 4) <> 0 Then parts = AppendMsg(parts, "пустое имя файла")
    If (errMask And 8) <> 0 Then parts = AppendMsg(parts, "символ '@' в имени")
    If (errMask And 16) <> 0 Then parts = AppendMsg(parts, "ошибка блокировки файла")
    If (errMask And 32) <> 0 Then parts = AppendMsg(parts, "формат недоступен")
    If (errMask And 64) <> 0 Then parts = AppendMsg(parts, "ошибка перестроения")
    If (errMask And 128) <> 0 Then parts = AppendMsg(parts, "запрещена перезапись")
    If (errMask And 256) <> 0 Then parts = AppendMsg(parts, "недопустимое расширение")
    If (errMask And 512) <> 0 Then parts = AppendMsg(parts, "нет выделенной геометрии")
    If (errMask And 2048) <> 0 Then parts = AppendMsg(parts, "слишком длинный путь")
    If (errMask And 4096) <> 0 Then parts = AppendMsg(parts, "экспорт не поддерживается")
    If (errMask And 8192) <> 0 Then parts = AppendMsg(parts, "требуется сохранить ссылки")
    If parts = "" And errMask <> 0 Then parts = "Errors=" & errMask
    If warnMask <> 0 Then
        parts = AppendMsg(parts, "Warnings=" & warnMask)
    End If
    If parts = "" Then parts = "неизвестная ошибка"
    DescribeSaveErrors = parts
End Function

Private Function AppendMsg(ByVal baseText As String, ByVal addition As String) As String
    If baseText = "" Then
        AppendMsg = addition
    Else
        AppendMsg = baseText & "; " & addition
    End If
End Function

Private Function GetFileNameWithoutExt(ByVal fullPath As String) As String
    Dim sepPos As Long
    Dim fileName As String
    sepPos = InStrRev(fullPath, "\")
    If sepPos > 0 Then
        fileName = Mid(fullPath, sepPos + 1)
    Else
        fileName = fullPath
    End If
    GetFileNameWithoutExt = StripExtension(fileName)
End Function

Private Function StripExtension(ByVal fileName As String) As String
    Dim dotPos As Long
    dotPos = InStrRev(fileName, ".")
    If dotPos > 1 Then
        StripExtension = Left(fileName, dotPos - 1)
    Else
        StripExtension = fileName
    End If
End Function

Private Sub ShowSummaryDialog(ByVal savedCount As Long, ByVal totalCount As Long, _
                              ByVal saveDir As String, ByVal baseFolder As String, _
                              ByVal failedCount As Long, ByVal errReport As String, _
                              ByVal errShown As Long, ByVal unitWord As String, _
                              ByVal cancelled As Boolean)
    Dim summary As String
    Dim iconStyle As VbMsgBoxStyle

    summary = "Сохранено " & unitWord & ": " & savedCount & " из " & totalCount
    If cancelled Then summary = summary & " (прервано пользователем)"
    summary = summary & vbCrLf & "Папка: " & saveDir

    If failedCount > 0 Then
        summary = summary & vbCrLf & vbCrLf & "Ошибок: " & failedCount & errReport
        If failedCount > errShown Then
            summary = summary & vbCrLf & "... и ещё " & (failedCount - errShown)
        End If
        iconStyle = vbExclamation
    Else
        iconStyle = vbInformation
    End If

    If ShowDoneDialog(summary, iconStyle, "Экспорт в STL") = vbNo Then
        OpenFolderInExplorer baseFolder
    End If
End Sub

Private Function ShowDoneDialog(ByVal messageText As String, ByVal iconStyle As VbMsgBoxStyle, ByVal titleText As String) As VbMsgBoxResult
    ' vbYesNo: кнопка X в заголовке отключена, поэтому случайное закрытие не откроет папку.
    ' Хук WH_CBT ждёт именно наш диалог (#32770 + заголовок + кнопки IDYES/IDNO),
    ' переименовывает кнопки: IDYES -> «ОК», IDNO -> «Посмотреть» и снимает себя.
    m_ExpectedTitle = titleText
    m_hHook = SetWindowsHookExW(WH_CBT, AddressOf MsgBoxHookProc, 0, GetCurrentThreadId())
    ShowDoneDialog = MsgBox(messageText, vbYesNo Or iconStyle Or vbDefaultButton1, titleText)
    If m_hHook <> 0 Then
        UnhookWindowsHookEx m_hHook
        m_hHook = 0
    End If
End Function

#If VBA7 Then
Private Function MsgBoxHookProc(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim hHook As LongPtr
    Dim hYes As LongPtr
    Dim hNo As LongPtr
#Else
Private Function MsgBoxHookProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Dim hHook As Long
    Dim hYes As Long
    Dim hNo As Long
#End If
    hHook = m_hHook

    If nCode = HCBT_ACTIVATE Then
        On Error Resume Next
        Dim clsBuf As String
        Dim ttlBuf As String
        Dim clsLen As Long
        Dim ttlLen As Long
        Dim isTarget As Boolean

        clsBuf = String$(64, vbNullChar)
        clsLen = GetClassNameW(wParam, StrPtr(clsBuf), 64)
        If clsLen > 0 Then
            If Left$(clsBuf, clsLen) = "#32770" Then
                ttlBuf = String$(256, vbNullChar)
                ttlLen = GetWindowTextW(wParam, StrPtr(ttlBuf), 256)
                hYes = GetDlgItem(wParam, IDYES)
                hNo = GetDlgItem(wParam, IDNO)
                If hYes <> 0 And hNo <> 0 Then
                    If m_ExpectedTitle = "" Or (ttlLen > 0 And Left$(ttlBuf, ttlLen) = m_ExpectedTitle) Then
                        isTarget = True
                    End If
                End If
            End If
        End If

        If isTarget Then
            SetDlgItemTextW wParam, IDYES, StrPtr("ОК")
            SetDlgItemTextW wParam, IDNO, StrPtr("Посмотреть")

            Dim rcYes As RECT
            Dim rcNo As RECT
            Dim ptYes As POINTAPI
            Dim ptNo As POINTAPI
            Dim yesW As Long, yesH As Long
            Dim noW As Long, noH As Long
            Dim minNoW As Long, delta As Long

            GetWindowRect hYes, rcYes
            GetWindowRect hNo, rcNo
            yesW = rcYes.Right - rcYes.Left
            yesH = rcYes.Bottom - rcYes.Top
            noW = rcNo.Right - rcNo.Left
            noH = rcNo.Bottom - rcNo.Top
            minNoW = CLng(noH * 4.6)

            If noW < minNoW Then
                delta = minNoW - noW
                ptYes.x = rcYes.Left
                ptYes.y = rcYes.Top
                ptNo.x = rcNo.Left
                ptNo.y = rcNo.Top
                ScreenToClient wParam, ptYes
                ScreenToClient wParam, ptNo
                If ptYes.x - delta >= 8 Then
                    MoveWindow hYes, ptYes.x - delta, ptYes.y, yesW, yesH, 1
                    MoveWindow hNo, ptNo.x - delta, ptNo.y, minNoW, noH, 1
                End If
            End If
            On Error GoTo 0

            If hHook <> 0 Then
                MsgBoxHookProc = CallNextHookEx(hHook, nCode, wParam, lParam)
                UnhookWindowsHookEx hHook
                m_hHook = 0
            End If
            Exit Function
        End If
        On Error GoTo 0
    End If

    If hHook <> 0 Then
        MsgBoxHookProc = CallNextHookEx(hHook, nCode, wParam, lParam)
    End If
End Function

Private Sub OpenFolderInExplorer(ByVal folderPath As String)
    If Len(folderPath) > 3 And Right(folderPath, 1) = "\" Then
        folderPath = Left(folderPath, Len(folderPath) - 1)
    End If
    ShellExecuteW 0, StrPtr("open"), StrPtr(folderPath), 0, 0, SW_SHOWNORMAL
End Sub

Private Function EnsureFolderExists(ByVal folderPath As String) As Boolean
    Dim cleanPath As String
    Dim parentPath As String
    Dim sepPos As Long

    cleanPath = folderPath
    Do While Len(cleanPath) > 3 And Right(cleanPath, 1) = "\"
        cleanPath = Left(cleanPath, Len(cleanPath) - 1)
    Loop
    If cleanPath = "" Then Exit Function

    On Error GoTo ErrHandler
    If Dir(cleanPath, vbDirectory) <> "" Then
        EnsureFolderExists = True
        Exit Function
    End If

    sepPos = InStrRev(cleanPath, "\")
    If sepPos > 3 Then
        parentPath = Left(cleanPath, sepPos - 1)
        If Not EnsureFolderExists(parentPath) Then Exit Function
    End If

    MkDir cleanPath
    EnsureFolderExists = (Dir(cleanPath, vbDirectory) <> "")
    Exit Function
ErrHandler:
    EnsureFolderExists = False
End Function

Private Function SanitizeFileName(ByVal rawName As String) As String
    Dim badChars As Variant
    Dim ch As Variant
    Dim result As String

    result = Trim(rawName)
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each ch In badChars
        result = Replace(result, ch, "_")
    Next ch

    Do While Len(result) > 0 And (Right(result, 1) = "." Or Right(result, 1) = " ")
        result = Left(result, Len(result) - 1)
    Loop

    If result = "" Then result = "Item"
    SanitizeFileName = result
End Function

Private Function GetUniqueFileName(ByVal usedNames As Object, ByVal baseName As String) As String
    Dim candidate As String
    Dim counter As Long

    candidate = baseName
    counter = 2
    Do While usedNames.Exists(candidate)
        candidate = baseName & " (" & counter & ")"
        counter = counter + 1
    Loop

    usedNames.Add candidate, True
    GetUniqueFileName = candidate
End Function
