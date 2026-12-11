Option Explicit
' Merge declarations into the top of the target UserForm code module.
Private pMRObserver As Object
Private pMRToken As String

Private mProcessRunning As Boolean
Private mLockedControls As Collection, mEnabledStates As Collection
Private mPresenter As AAPresenter
Private mUpdatingQuantity As Boolean
Private mUpdatingRotation As Boolean
Private mRotationModes As Variant
Private mUpdatingPair As Boolean
Private mQuantityIndex As Long
Private mHintReady As Boolean
Private mUpdatingHint As Boolean
Private mHintActive(1 To 5) As Boolean
Private mInputColor(1 To 5) As Long
Private mFocusedInput As String
Private mModeReady As Boolean
Private mChangingMode As Boolean
Private mMediumActive As Boolean
Private mMediumVisited As Boolean
Private mMinimumGapH As String, mMinimumGapV As String
Private mMediumGapH As String, mMediumGapV As String
Private mDefaultPreferences As AADefaultPreferences
Private mAreaModel As Long
Private mCustomAreaWidth As String, mCustomAreaHeight As String
Private mAreaEditing As Boolean
Private mApplyingJobPreset As Boolean
Private mJobPresetName As String

Private Sub cmbCutPartner_Change()
    Dim i As Long, cutID As Long
    If mProcessRunning Or mUpdatingPair Or mUpdatingQuantity Or mUpdatingRotation Then Exit Sub
    If mPresenter Is Nothing Then Exit Sub
    If mPresenter.HasPendingDraft Then Exit Sub
    If cmbCutPartner.ListIndex < 0 Then Exit Sub
    cutID = CLng(cmbCutPartner.List(cmbCutPartner.ListIndex, 1))
    If cutID < 0 Then Exit Sub ' Status Campuran/hilang bukan pilihan pasangan.
    On Error GoTo InvalidPair
    mUpdatingPair = True
    For i = 0 To lbxObjects.ListCount - 1
        If lbxObjects.selected(i) Then
            If mPresenter.ObjectRoleAt(i) = AA_ROLE_DESIGN Then
                mPresenter.SetObjectCutPartner i, cutID
                lbxObjects.List(i) = mPresenter.ObjectListText(i)
            End If
        End If
    Next i
    mUpdatingPair = False
    AAUpdatePairEditor
    Exit Sub
InvalidPair:
    mUpdatingPair = False
    MsgBox Err.description, vbExclamation, "Auto Align"
    AAUpdatePairEditor
End Sub

Private Sub AAUpdatePairEditor()
    Dim i As Long, commonID As Long, designCount As Long, mixed As Boolean
    Dim selectedOption As Long, cutID As Long
    If mProcessRunning Or mUpdatingPair Or mUpdatingQuantity Or mUpdatingRotation Then Exit Sub
    If mPresenter Is Nothing Then Exit Sub
    For i = 0 To lbxObjects.ListCount - 1
        If lbxObjects.selected(i) Then
            If mPresenter.ObjectRoleAt(i) = AA_ROLE_DESIGN Then
                If designCount = 0 Then
                    commonID = mPresenter.ObjectCutPartnerIDAt(i)
                ElseIf commonID <> mPresenter.ObjectCutPartnerIDAt(i) Then
                    mixed = True
                End If
                designCount = designCount + 1
            End If
        End If
    Next i
    mUpdatingPair = True
    cmbCutPartner.clear
    cmbCutPartner.Style = fmStyleDropDownList
    cmbCutPartner.ColumnCount = 2
    cmbCutPartner.ColumnWidths = "170 pt;0 pt"
    cmbCutPartner.AddItem "Tanpa Cut Line"
    cmbCutPartner.List(0, 1) = "0"
    selectedOption = -1
    If commonID = 0 Then selectedOption = 0
    For i = 0 To mPresenter.ObjectCount - 1
        If mPresenter.ObjectRoleAt(i) = AA_ROLE_CUT_LINE Then
            cutID = mPresenter.ObjectIDAt(i)
            cmbCutPartner.AddItem "Cut /" & CStr(cutID)
            cmbCutPartner.List(cmbCutPartner.ListCount - 1, 1) = CStr(cutID)
            If cutID = commonID Then selectedOption = cmbCutPartner.ListCount - 1
        End If
    Next i
    If designCount > 0 Then
        If mixed Or selectedOption < 0 Then
            If mixed Then
                cmbCutPartner.AddItem "Campuran"
            Else
                cmbCutPartner.AddItem "Pasangan hilang /" & CStr(commonID)
            End If
            selectedOption = cmbCutPartner.ListCount - 1
            cmbCutPartner.List(selectedOption, 1) = "-1"
        End If
        cmbCutPartner.ListIndex = selectedOption
    Else
        cmbCutPartner.ListIndex = -1
    End If
    cmbCutPartner.enabled = (designCount > 0 And Not mPresenter.HasPendingDraft)
    cmbCutPartner.ControlTipText = "Pasangan untuk Design terpilih; Ctrl/Shift untuk mengatur beberapa Design."
    If mPresenter.HasPendingDraft Then
        cmdSelectPair.Caption = "Lihat Pasangan"
        cmdSelectPair.enabled = True
        cmdSelectPair.ControlTipText = "Pilih satu Cut Line di kanvas draft untuk melihat Design yang mengikutinya."
    Else
        cmdSelectPair.Caption = "Pilih Pasangan"
        cmdSelectPair.enabled = (designCount = 1)
        cmdSelectPair.ControlTipText = "Pilih satu baris Design untuk menyeleksi Design beserta Cut Line-nya di dokumen."
    End If
    mUpdatingPair = False
End Sub

Private Sub cmbRotation_Change()
    Dim i As Long, mode As Long
    If mProcessRunning Or mUpdatingRotation Or mUpdatingQuantity Or mUpdatingPair Then Exit Sub
    If mPresenter Is Nothing Then Exit Sub
    If mPresenter.HasPendingDraft Then Exit Sub
    If Not IsArray(mRotationModes) Then Exit Sub
    If cmbRotation.ListIndex < LBound(mRotationModes) Or _
       cmbRotation.ListIndex > UBound(mRotationModes) Then Exit Sub
    mode = CLng(mRotationModes(cmbRotation.ListIndex))
    On Error GoTo InvalidRotation
    mUpdatingRotation = True
    For i = 0 To lbxObjects.ListCount - 1
        If lbxObjects.selected(i) Then
            If mPresenter.ObjectRoleAt(i) = AA_ROLE_DESIGN Then
                mPresenter.SetObjectRotationMode i, mode
                lbxObjects.List(i) = mPresenter.ObjectListText(i)
            End If
        End If
    Next i
    mUpdatingRotation = False
    AAUpdateRotationEditor
    Exit Sub
InvalidRotation:
    mUpdatingRotation = False
    MsgBox Err.description, vbExclamation, "Auto Align"
    AAUpdateRotationEditor
End Sub

Private Sub AAInitializeRotationEditor()
    Dim i As Long
    mUpdatingRotation = True
    cmbRotation.clear
    cmbRotation.Style = fmStyleDropDownList
    mRotationModes = Array(AA_ROTATION_AUTO, AA_ROTATION_NONE, AA_ROTATION_HALF, _
        AA_ROTATION_90_270, AA_ROTATION_QUARTER)
    For i = LBound(mRotationModes) To UBound(mRotationModes)
        cmbRotation.AddItem AARotationText(CLng(mRotationModes(i)))
    Next i
    cmbRotation.ListIndex = -1
    cmbRotation.enabled = False
    cmbRotation.ControlTipText = "Sudut tambahan terhadap orientasi sumber saat Process; Minimum tetap 0 derajat."
    mUpdatingRotation = False
End Sub

Private Sub AAUpdateRotationEditor()
    Dim i As Long, commonMode As Long, hasDesign As Boolean, mixed As Boolean
    If mProcessRunning Or mUpdatingQuantity Or mUpdatingRotation Or mUpdatingPair Then Exit Sub
    If mPresenter Is Nothing Then Exit Sub
    If Not IsArray(mRotationModes) Then Exit Sub
    For i = 0 To lbxObjects.ListCount - 1
        If lbxObjects.selected(i) Then
            If mPresenter.ObjectRoleAt(i) = AA_ROLE_DESIGN Then
                If Not hasDesign Then
                    commonMode = mPresenter.ObjectRotationModeAt(i)
                    hasDesign = True
                ElseIf commonMode <> mPresenter.ObjectRotationModeAt(i) Then
                    mixed = True
                End If
            End If
        End If
    Next i
    mUpdatingRotation = True
    cmbRotation.enabled = (hasDesign And Not mPresenter.HasPendingDraft)
    lblRotation.Caption = "Rotasi Design"
    If hasDesign And Not mixed Then
        cmbRotation.ListIndex = -1
        For i = LBound(mRotationModes) To UBound(mRotationModes)
            If CLng(mRotationModes(i)) = commonMode Then
                cmbRotation.ListIndex = i
                Exit For
            End If
        Next i
    Else
        cmbRotation.ListIndex = -1
        If mixed Then lblRotation.Caption = "Rotasi Design (Campuran)"
    End If
    mUpdatingRotation = False
End Sub

Private Sub cmdCustomMarginSettings_Click()
    Dim editor As CustomMarginSettings, settings As AASettings, doc As Document, message As String
    If mProcessRunning Or AAProgressRunning Or mAreaEditing Then Exit Sub
    On Error GoTo Failed
    If Not optCustom.value Then Err.Raise vbObjectError + 5458, "AutoAlignMenu", "Pilih model Custom terlebih dahulu."
    If Application.Documents.count = 0 Then Err.Raise vbObjectError + 5459, "AutoAlignMenu", "Tidak ada dokumen aktif."
    Set doc = ActiveDocument
    Set settings = New AASettings
    settings.Configure AA_MODEL_CUSTOM, AAInputText(txbAreaWidth), AAInputText(txbAreaHeight), "", ""
    settings.ApplyJobDefaults mPresenter.JobPreset, AAInputText(txbAreaWidth), AAInputText(txbAreaHeight)
    Set editor = VBA.UserForms.Add("CustomMarginSettings")
    editor.Configure Me, mPresenter.CustomAreaDraft(doc, doc.ActivePage.index), doc, doc.ActivePage.index, _
        settings.FullAreaWidthMM, settings.FullAreaHeightMM
    mAreaEditing = True
    Me.Hide
    editor.Show vbModeless
    Set editor = Nothing
    Exit Sub
Failed:
    message = Err.description
    On Error Resume Next
    If Not editor Is Nothing Then Unload editor
    Set editor = Nothing
    mAreaEditing = False
    If Not Me.Visible Then Me.Show vbModeless
    On Error GoTo 0
    MsgBox message, vbExclamation, "Custom Margin Settings"
End Sub

Public Sub AACloseAreaEditor(ByVal draft As AACustomArea, ByVal apply As Boolean)
    If apply Then mPresenter.SetCustomArea draft
    mAreaEditing = False
    Me.Show vbModeless
End Sub

Private Sub cmdDefaultSetting_Click()
    Dim settingsForm As DefaultSettings, owner As Object, message As String
    Dim ownerWasVisible As Boolean, saved As Boolean
    If mProcessRunning Or AAProgressRunning Then Exit Sub
    On Error GoTo OpenFailed
    ' Pertahankan instance utama selama dialog modal milik host terbuka.
    Set owner = Me
    ownerWasVisible = owner.Visible
    Set settingsForm = VBA.UserForms.Add("DefaultSettings")
    settingsForm.SelectModel AACurrentModel()
    AADebugWrite "Defaults", "open; owner visible=" & CStr(owner.Visible)
    settingsForm.Show vbModal
    saved = settingsForm.saved
    AADebugWrite "Defaults", "dialog returned; saved=" & CStr(saved) & _
        "; owner visible=" & CStr(owner.Visible)
    Unload settingsForm
    Set settingsForm = Nothing
    If saved Then AARefreshHints
    ' Guard untuk owner modeless yang tersembunyi setelah modal selesai.
    ' Pulihkan Me yang sama, bukan default instance baru yang kehilangan daftar.
    If ownerWasVisible And Not owner.Visible Then owner.Show vbModeless
    AADebugWrite "Defaults", "closed; owner visible=" & CStr(owner.Visible)
    Set owner = Nothing
    Exit Sub
OpenFailed:
    message = Err.description
    On Error Resume Next
    If Not settingsForm Is Nothing Then Unload settingsForm
    Set settingsForm = Nothing
    If Not owner Is Nothing Then
        If ownerWasVisible And Not owner.Visible Then owner.Show vbModeless
    End If
    Set owner = Nothing
    On Error GoTo 0
    MsgBox message, vbExclamation, "Default Settings"
End Sub

Private Sub cmdJobPresets_Click()
    Dim editor As Object, owner As Object, ownerWasVisible As Boolean, description As String
    If mProcessRunning Or AAProgressRunning Or mAreaEditing Then Exit Sub
    On Error GoTo Failed
    Set owner = Me: ownerWasVisible = owner.Visible
    Set editor = VBA.UserForms.Add("JobPresets")
    editor.Configure Me
    editor.Show vbModal
    Set editor = Nothing
    If ownerWasVisible And Not owner.Visible Then owner.Show vbModeless
    Set owner = Nothing
    Exit Sub
Failed:
    description = Err.description
    On Error Resume Next
    If Not editor Is Nothing Then Unload editor
    Set editor = Nothing
    If Not owner Is Nothing Then
        If ownerWasVisible And Not owner.Visible Then owner.Show vbModeless
    End If
    Set owner = Nothing
    On Error GoTo 0
    MsgBox "Preset pekerjaan tidak dapat dibuka: " & description, vbExclamation, "Job Presets"
End Sub

Public Function AACaptureJobPreset(ByRef excludedZones As Long) As AAJobPreset
    Dim settings As New AASettings, area As AACustomArea, result As New AAJobPreset
    Dim modelMode As Long, layoutMode As Long, doc As Document
    excludedZones = 0
    modelMode = AACurrentModel()
    layoutMode = AA_MODE_MINIMUM
    If optMedium.value Then layoutMode = AA_MODE_MEDIUM
    settings.Configure modelMode, AAInputText(txbAreaWidth), AAInputText(txbAreaHeight), _
        AAInputText(txbGapHorizontal), AAInputText(txbGapVertical)
    settings.ApplyJobDefaults mPresenter.JobPreset, AAInputText(txbAreaWidth), AAInputText(txbAreaHeight)
    If modelMode = AA_MODEL_CUSTOM Then
        If Application.Documents.count = 0 Then Err.Raise vbObjectError + 5484, _
            "AutoAlignMenu", "Buka dokumen untuk menyimpan pengaturan Custom."
        Set doc = ActiveDocument
        Set area = mPresenter.CustomAreaDraft(doc, doc.ActivePage.index)
        settings.ApplyCustomArea area, doc, doc.ActivePage.index
        excludedZones = area.ZoneCount
    End If
    result.Capture settings, layoutMode, area
    Set AACaptureJobPreset = result
End Function

Public Sub AAApplyJobPreset(ByVal preset As AAJobPreset, ByVal presetName As String)
    Dim area As AACustomArea, doc As Document, snapshot As AAJobPreset
    Dim widthText As String, heightText As String, gapH As String, gapV As String
    Dim number As Long, description As String
    If mProcessRunning Or AAProgressRunning Or mAreaEditing Then Err.Raise vbObjectError + 5485, _
        "AutoAlignMenu", "Tunggu operasi AA selesai."
    If preset Is Nothing Then
        mPresenter.SetJobPreset Nothing
        mJobPresetName = vbNullString
        AARefreshHints
        Exit Sub
    End If
    ' Selesaikan seluruh validasi dan konversi sebelum mengubah form/presenter.
    Set snapshot = preset.Copy
    If Application.Documents.count > 0 Then Set doc = ActiveDocument
    Set area = mPresenter.JobAreaDraft(snapshot, doc)
    widthText = snapshot.widthText: heightText = snapshot.heightText
    gapH = snapshot.horizontalText: gapV = snapshot.verticalText
    If AACurrentModel() = AA_MODEL_CUSTOM Then
        mCustomAreaWidth = AAInputText(txbAreaWidth): mCustomAreaHeight = AAInputText(txbAreaHeight)
    End If
    On Error GoTo Failed
    mApplyingJobPreset = True
    mChangingMode = True
    mPresenter.SetJobPreset snapshot
    If Not area Is Nothing Then mPresenter.SetCustomArea area
    mJobPresetName = presetName
    optCustom.value = (snapshot.modelMode = AA_MODEL_CUSTOM)
    optKissA.value = (snapshot.modelMode = AA_MODEL_KISS_A)
    optDieA.value = (snapshot.modelMode = AA_MODEL_DIE_A)
    optMinimum.value = (snapshot.layoutMode = AA_MODE_MINIMUM)
    optMedium.value = (snapshot.layoutMode = AA_MODE_MEDIUM)
    mAreaModel = snapshot.modelMode
    If snapshot.modelMode = AA_MODEL_CUSTOM Then
        mCustomAreaWidth = widthText: mCustomAreaHeight = heightText
        mUpdatingHint = True
        mHintActive(3) = False: mHintActive(4) = False
        txbAreaWidth.ForeColor = mInputColor(3): txbAreaHeight.ForeColor = mInputColor(4)
        txbAreaWidth.text = widthText: txbAreaHeight.text = heightText
        mUpdatingHint = False
    End If
    AASetModeGapText gapH, gapV
    mMediumActive = optMedium.value
    If mMediumActive Then
        mMediumVisited = True
        mMediumGapH = gapH: mMediumGapV = gapV
    Else
        mMinimumGapH = gapH: mMinimumGapV = gapV
    End If
    mChangingMode = False
    mApplyingJobPreset = False
    AAUpdateModelControls
    Exit Sub
Failed:
    number = Err.number: description = Err.description
    mUpdatingHint = False: mChangingMode = False: mApplyingJobPreset = False
    Err.Raise number, "AutoAlignMenu.AAApplyJobPreset", description
End Sub

Private Sub cmdSelectPair_Click()
    Dim i As Long, designIndex As Long, designCount As Long
    If mProcessRunning Or AAProgressRunning Then Exit Sub
    If mPresenter Is Nothing Then Exit Sub
    On Error GoTo SelectFailed
    If mPresenter.HasPendingDraft Then
        AAShowDraftSelection
        Exit Sub
    End If
    For i = 0 To lbxObjects.ListCount - 1
        If lbxObjects.selected(i) Then
            If mPresenter.ObjectRoleAt(i) = AA_ROLE_DESIGN Then
                designIndex = i: designCount = designCount + 1
            End If
        End If
    Next i
    If designCount = 1 Then mPresenter.SelectObjectPair designIndex
    Exit Sub
SelectFailed:
    MsgBox Err.description, vbExclamation, cmdSelectPair.Caption
End Sub

Private Sub AAShowDraftSelection()
    Dim highlights As Collection, overlays As New Collection
    Dim member As Shape, overlay As OnScreenCurve, summary As String
    Dim errorNumber As Long, errorSource As String, errorText As String
    summary = mPresenter.DescribeDraftSelection(highlights)
    On Error GoTo ShowFailed
    For Each member In highlights
        AAAddDraftHighlight member, overlays
    Next member
    MsgBox summary, vbInformation, "Lihat Pasangan"
    GoTo ClearHighlights
ShowFailed:
    errorNumber = Err.Number: errorSource = Err.Source: errorText = Err.Description
ClearHighlights:
    On Error Resume Next
    For Each overlay In overlays
        overlay.Hide
    Next overlay
    On Error GoTo 0
    If errorNumber <> 0 Then Err.Raise errorNumber, errorSource, errorText
End Sub

Private Sub AAAddDraftHighlight(ByVal member As Shape, ByVal overlays As Collection)
    Dim overlay As OnScreenCurve
    ' Ringkasan tetap tersedia bila efek visual gagal di host.
    On Error GoTo HighlightUnavailable
    Set overlay = Application.CreateOnScreenCurve
    overlay.SetCurve member.DisplayCurve
    overlay.SetPen RGB(0, 255, 255), 3, cdrOnScreenCurvePenSolid
    overlay.SetNoBrush
    overlays.Add overlay
    overlay.Show
HighlightUnavailable:
End Sub

Private Sub frmProgress_Click()
' Progress bar hanya untuk tampilan; mengekliknya tidak memicu tindakan apa pun.
End Sub

Private Sub lblProgressDetail_Click()
' Progress detail label hanya untuk tampilan; mengekliknya tidak memicu tindakan apa pun.
End Sub

Private Sub lblProgressFill_Click()
' Progress fill label hanya untuk tampilan; mengekliknya tidak memicu tindakan apa pun.
End Sub

Private Sub lblProgressStage_Click()
' Progress stage label hanya untuk tampilan; mengekliknya tidak memicu tindakan apa pun.
End Sub

Private Sub lblProgressTime_Click()
' Progress time label hanya untuk tampilan; mengekliknya tidak memicu tindakan apa pun.
End Sub

Private Sub lbxObjects_Click()
    AAUpdateQuantityEditor
End Sub

Private Sub lbxObjects_Change()
    AAUpdateQuantityEditor
End Sub

Private Sub optCustom_Click()
    If mApplyingJobPreset Then Exit Sub
    If optCustom.value Then
        optKissA.value = False
        optDieA.value = False
    End If
    AAUpdateModelControls
End Sub

Private Sub optDieA_Click()
    If mApplyingJobPreset Then Exit Sub
    If optDieA.value Then
        optCustom.value = False
        optKissA.value = False
    End If
    AAUpdateModelControls
End Sub

Private Sub optKissA_Click()
    If mApplyingJobPreset Then Exit Sub
    If optKissA.value Then
        optCustom.value = False
        optDieA.value = False
    End If
    AAUpdateModelControls
End Sub

Private Sub cmdOptimize_Click() ' Kontrol ini masih dalam tahap pengembangan.
    Dim modelMode As Long, feedback As String, feedbackStyle As VbMsgBoxStyle
    Dim layoutMode As Long
    Dim completed As Boolean
    Dim errorNumber As Long, errorSource As String, errorDescription As String

    If mProcessRunning Or AAProgressRunning Then Exit Sub
    If AANeedsFinalizedDraft() Then Exit Sub
    If optCustom.value Then
        modelMode = AA_MODEL_CUSTOM
    ElseIf optKissA.value Then
        modelMode = AA_MODEL_KISS_A
    ElseIf optDieA.value Then
        modelMode = AA_MODEL_DIE_A
    Else
        MsgBox "Pilih model area terlebih dahulu.", vbExclamation, "Auto Align"
        Exit Sub
    End If
    layoutMode = AA_MODE_MINIMUM
    If optMedium.value Then layoutMode = AA_MODE_MEDIUM
    If mPresenter Is Nothing Then Set mPresenter = New AAPresenter
    mProcessRunning = True
    On Error GoTo OptimizeFailed
    AALockInputs
    AAProgressBegin Me
    mPresenter.OptimizeLayout modelMode, AAInputText(txbAreaWidth), AAInputText(txbAreaHeight), _
        AAInputText(txbGapHorizontal), AAInputText(txbGapVertical), completed, feedback, feedbackStyle, layoutMode
    AARefreshObjects
    AAProgressEnd completed
    AAUnlockInputs
    mProcessRunning = False
    AAUpdateQuantityEditor
    If Len(feedback) > 0 Then MsgBox feedback, feedbackStyle, "Auto Align Optimize"
    Exit Sub

OptimizeFailed:
    errorNumber = Err.number: errorSource = Err.source: errorDescription = Err.description
    On Error Resume Next
    AAProgressBeginCleanup (errorNumber = AA_ERROR_CANCELLED)
    AAProgressEnd False
    AAUnlockInputs
    mProcessRunning = False
    AAUpdateQuantityEditor
    On Error GoTo 0
    If errorNumber = AA_ERROR_CANCELLED Then Exit Sub
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

Private Sub optMaximum_Click()
' Pending: Implementasikan fungsionalitas mode maksimum. Saat ini, fitur tersebut dinonaktifkan di UI.
End Sub

Private Sub cmdProductionSummary_Click()
    Dim report As AAProductionReport, resultView As Object
    Dim owner As Object, ownerWasVisible As Boolean, description As String
    If mProcessRunning Or AAProgressRunning Or mAreaEditing Then Exit Sub
    If mPresenter Is Nothing Then Set mPresenter = New AAPresenter
    Set report = mPresenter.ProductionReport
    If report Is Nothing Then
        MsgBox "Belum ada ringkasan. Selesaikan Process dan Finalize dalam sesi AA ini.", _
            vbInformation, "Production Summary"
        Exit Sub
    End If
    On Error GoTo SummaryFailed
    Set owner = Me
    ownerWasVisible = owner.Visible
    Set resultView = VBA.UserForms.Add("ProductionSummary")
    resultView.LoadReport report
    resultView.Show vbModal
    Set resultView = Nothing
    If ownerWasVisible And Not owner.Visible Then owner.Show vbModeless
    Set owner = Nothing
    Exit Sub
SummaryFailed:
    description = Err.description
    On Error Resume Next
    If Not resultView Is Nothing Then Unload resultView
    Set resultView = Nothing
    If Not owner Is Nothing Then
        If ownerWasVisible And Not owner.Visible Then owner.Show vbModeless
    End If
    Set owner = Nothing
    On Error GoTo 0
    MsgBox "Ringkasan tidak dapat dibuka: " & description, vbExclamation, "Production Summary"
End Sub

Private Sub cmdRefill_Click()
' Pending: Implementasikan fungsionalitas refill. Saat ini, fitur tersebut dinonaktifkan di UI.
End Sub

Private Sub cmdCheckLayout_Click()
    Dim modelMode As Long, report As AAInspectionReport, resultView As Object
    Dim description As String, owner As Object, ownerWasVisible As Boolean
    If mProcessRunning Or AAProgressRunning Then Exit Sub
    If AANeedsFinalizedDraft() Then Exit Sub
    If optCustom.value Then
        modelMode = AA_MODEL_CUSTOM
    ElseIf optKissA.value Then
        modelMode = AA_MODEL_KISS_A
    ElseIf optDieA.value Then
        modelMode = AA_MODEL_DIE_A
    Else
        MsgBox "Pilih model area terlebih dahulu.", vbExclamation, "Inspection Results"
        Exit Sub
    End If
    On Error GoTo InspectionFailed
    If mPresenter Is Nothing Then Set mPresenter = New AAPresenter
    mProcessRunning = True
    AALockInputs
    AAProgressBegin Me
    Set report = mPresenter.CheckLayout(modelMode, AAInputText(txbAreaWidth), AAInputText(txbAreaHeight), _
        AAInputText(txbGapHorizontal), AAInputText(txbGapVertical))
    AAProgressEnd report.completed
    AAUnlockInputs
    mProcessRunning = False
    ' Hasil modal menjaga daftar/setting tetap selama hasil diperiksa.
    ' Pilih Objek tetap dapat membuat selection di dokumen; edit setelah Tutup.
    Set owner = Me
    ownerWasVisible = owner.Visible
    Set resultView = VBA.UserForms.Add("InspectionResults")
    resultView.LoadReport report
    resultView.Show vbModal
    Set resultView = Nothing
    If ownerWasVisible And Not owner.Visible Then owner.Show vbModeless
    Set owner = Nothing
    Exit Sub
InspectionFailed:
    description = Err.description
    On Error Resume Next
    AAProgressBeginCleanup
    AAProgressEnd False
    AAUnlockInputs
    mProcessRunning = False
    If Not resultView Is Nothing Then Unload resultView
    Set resultView = Nothing
    If Not owner Is Nothing Then
        If ownerWasVisible And Not owner.Visible Then owner.Show vbModeless
    End If
    Set owner = Nothing
    On Error GoTo 0
    MsgBox "Pemeriksaan belum selesai: " & description, vbExclamation, "Inspection Results"
End Sub

Private Sub optMedium_Click()
    AAUpdateModeControls
End Sub

Private Sub optMinimum_Click()
    AAUpdateModeControls
End Sub

Private Sub txbQuantity_Change()
    Dim i As Long

    If mProcessRunning Then Exit Sub
    If mUpdatingHint Or mUpdatingQuantity Or mQuantityIndex < 0 Then Exit Sub
    If mPresenter Is Nothing Then Exit Sub
    If mPresenter.HasPendingDraft Then Exit Sub
    On Error GoTo InvalidQuantity
    mUpdatingQuantity = True
    For i = 0 To lbxObjects.ListCount - 1
        If lbxObjects.selected(i) Then
            If mPresenter.ObjectRoleAt(i) = AA_ROLE_DESIGN Then
                mPresenter.SetObjectQuantityText i, AAInputText(txbQuantity)
                lbxObjects.List(i) = mPresenter.ObjectListText(i)
            End If
        End If
    Next i
    mUpdatingQuantity = False
    Exit Sub
InvalidQuantity:
    MsgBox Err.description, vbExclamation, "Auto Align"
    mUpdatingQuantity = False
    AAUpdateQuantityEditor
End Sub

Private Sub UserForm_Initialize()
    Set mPresenter = New AAPresenter
    AAUpdateDraftControls
    AAInitializeRotationEditor
    Set mDefaultPreferences = New AADefaultPreferences
    mDefaultPreferences.Load
    mQuantityIndex = -1
    lbxObjects.MultiSelect = fmMultiSelectExtended
    mInputColor(1) = txbGapHorizontal.ForeColor
    mInputColor(2) = txbGapVertical.ForeColor
    mInputColor(3) = txbAreaWidth.ForeColor
    mInputColor(4) = txbAreaHeight.ForeColor
    mInputColor(5) = txbQuantity.ForeColor
    mHintReady = True
    optCustom.GroupName = "AAModels"
    optKissA.GroupName = "AAModels"
    optDieA.GroupName = "AAModels"
    optMinimum.GroupName = "AAModes"
    optMedium.GroupName = "AAModes"
    optMaximum.GroupName = "AAModes"
    optKissA.value = True
    optDieA.value = False
    optCustom.value = False
    optMinimum.value = True
    optMedium.enabled = True
    optMaximum.enabled = False
    AAUpdateModelControls
    txbGapHorizontal.enabled = True
    txbGapVertical.enabled = True
    mModeReady = True
    AAUpdateModeControls
    AARefreshObjects
    AAProgressRender "Siap", "", 0, 1, 0#
End Sub

Private Sub cmdClear_Click()
    If mProcessRunning Or mPresenter.HasPendingDraft Then Exit Sub
    mPresenter.ClearObjects
    AARefreshObjects
End Sub

Private Sub cmdClose_Click()
    Dim feedback As String

    If mProcessRunning Or AAProgressRunning Then
        If AAProgressRequestCancel() Then
            cmdClose.Caption = "Membatalkan..."
            cmdClose.enabled = False
            Me.Repaint
        End If
        Exit Sub
    End If
    If mAreaEditing Then Exit Sub
    If mPresenter.HasPendingDraft Then
        If mPresenter.TryReturnToSettings(feedback) Then
            AAUpdateDraftControls
            AAUpdateQuantityEditor
        End If
        If Len(feedback) > 0 Then MsgBox feedback, vbInformation, "Auto Align"
        Exit Sub
    End If
    Unload Me
End Sub

Private Sub cmdProcess_Click()
    Dim modelMode As Long

    If mProcessRunning Or AAProgressRunning Or mAreaEditing Then Exit Sub
    If mPresenter Is Nothing Then Set mPresenter = New AAPresenter
    If mPresenter.HasPendingDraft Then
        AARunMode 0, True
        Exit Sub
    End If
    If Not optMinimum.value And Not optMedium.value Then
        MsgBox "Pilih mode Minimum atau Medium terlebih dahulu.", vbExclamation, "Auto Align"
        Exit Sub
    End If
    If optCustom.value Then
        modelMode = AA_MODEL_CUSTOM
    ElseIf optKissA.value Then
        modelMode = AA_MODEL_KISS_A
    ElseIf optDieA.value Then
        modelMode = AA_MODEL_DIE_A
    Else
        MsgBox "Pilih model area terlebih dahulu.", vbExclamation, "Auto Align"
        Exit Sub
    End If

    AARunMode modelMode
End Sub

Private Sub cmdRemove_Click()
    Dim i As Long

    If mProcessRunning Or mPresenter.HasPendingDraft Then Exit Sub
    For i = lbxObjects.ListCount - 1 To 0 Step -1
        If lbxObjects.selected(i) Then mPresenter.RemoveObjectAt i
    Next i
    AARefreshObjects
End Sub

Private Sub cmdPair_Click()
    Dim feedback As String, feedbackStyle As VbMsgBoxStyle
    If mProcessRunning Or AAProgressRunning Then Exit Sub
    If mPresenter Is Nothing Then Exit Sub
    If mPresenter.HasPendingDraft Then Exit Sub
    mPresenter.RegisterSelectedPairs feedback, feedbackStyle
    AARefreshObjects
    If Len(feedback) > 0 Then MsgBox feedback, feedbackStyle, "Auto Align"
End Sub

Private Sub cmdSetCutLine_Click()
    If mProcessRunning Then Exit Sub
    AARegisterObjects AA_ROLE_CUT_LINE
End Sub

Private Sub cmdSetDesign_Click()
    If mProcessRunning Then Exit Sub
    AARegisterObjects AA_ROLE_DESIGN
End Sub

Private Sub AAUpdateModelControls()
    If mApplyingJobPreset Then Exit Sub
    txbAreaWidth.enabled = optCustom.value
    txbAreaHeight.enabled = optCustom.value
    cmdProcess.enabled = True
    AARefreshHints
End Sub

Private Sub AAUpdateModeControls()
    If Not mModeReady Or mChangingMode Then Exit Sub
    mChangingMode = True
    If optMedium.value <> mMediumActive Then
        If optMedium.value Then
            mMinimumGapH = AAInputText(txbGapHorizontal)
            mMinimumGapV = AAInputText(txbGapVertical)
            ' Kedua mode memakai mm; teruskan input pada kunjungan pertama.
            If Not mMediumVisited Then
                mMediumGapH = mMinimumGapH
                mMediumGapV = mMinimumGapV
                mMediumVisited = True
            End If
            AASetModeGapText mMediumGapH, mMediumGapV
        Else
            mMediumGapH = AAInputText(txbGapHorizontal)
            mMediumGapV = AAInputText(txbGapVertical)
            AASetModeGapText mMinimumGapH, mMinimumGapV
        End If
        mMediumActive = optMedium.value
    End If
    mChangingMode = False
    AARefreshHints
End Sub

Private Sub AASetModeGapText(ByVal horizontalText As String, ByVal verticalText As String)
    mUpdatingHint = True
    mHintActive(1) = False: mHintActive(2) = False
    txbGapHorizontal.ForeColor = mInputColor(1)
    txbGapVertical.ForeColor = mInputColor(2)
    txbGapHorizontal.text = horizontalText
    txbGapVertical.text = verticalText
    mUpdatingHint = False
End Sub

Private Sub AAUpdateQuantityEditor()
    Dim i As Long
    Dim commonText As String
    Dim mixedQuantity As Boolean

    If mProcessRunning Then Exit Sub
    If mUpdatingQuantity Or mUpdatingRotation Or mUpdatingPair Or mPresenter Is Nothing Then Exit Sub
    mQuantityIndex = -1
    For i = 0 To lbxObjects.ListCount - 1
        If lbxObjects.selected(i) Then
            If mPresenter.ObjectRoleAt(i) = AA_ROLE_DESIGN Then
                If mQuantityIndex < 0 Then
                    mQuantityIndex = i
                    commonText = mPresenter.ObjectQuantityTextAt(i)
                ElseIf commonText <> mPresenter.ObjectQuantityTextAt(i) Then
                    mixedQuantity = True
                End If
            End If
        End If
    Next i
    mUpdatingQuantity = True
    If mHintReady Then
        mHintActive(5) = False
        txbQuantity.ForeColor = mInputColor(5)
    End If
    txbQuantity.enabled = (mQuantityIndex >= 0 And Not mPresenter.HasPendingDraft)
    If mQuantityIndex >= 0 And Not mixedQuantity Then
        txbQuantity.text = commonText
    Else
        txbQuantity.text = vbNullString
    End If
    mUpdatingQuantity = False
    AAShowHint txbQuantity
    AAUpdateRotationEditor
    AAUpdatePairEditor
End Sub

Private Sub AARunMode(ByVal modelMode As Long, Optional ByVal finalize As Boolean = False)
    Dim feedback As String
    Dim feedbackStyle As VbMsgBoxStyle
    Dim layoutMode As Long, completed As Boolean
    Dim errorNumber As Long, errorSource As String, errorDescription As String

    If mProcessRunning Or AAProgressRunning Then Exit Sub
    If mPresenter Is Nothing Then Set mPresenter = New AAPresenter
    layoutMode = AA_MODE_MINIMUM
    If optMedium.value Then layoutMode = AA_MODE_MEDIUM
    mProcessRunning = True
    MRNotifyProcessTiming True
    On Error GoTo ProcessFailed
    AALockInputs
    AAProgressBegin Me
    If finalize Then
        mPresenter.FinalizeDraft completed, feedback, feedbackStyle
    Else
        mPresenter.RunLayout modelMode, AAInputText(txbAreaWidth), AAInputText(txbAreaHeight), _
            AAInputText(txbGapHorizontal), AAInputText(txbGapVertical), _
            feedback, feedbackStyle, layoutMode
        completed = (Len(feedback) = 0 And mPresenter.HasPendingDraft)
    End If
    AARefreshObjects
    AAProgressEnd completed
    AAUnlockInputs
    mProcessRunning = False
    AAUpdateQuantityEditor
    On Error GoTo 0
    MRNotifyProcessTiming False
    If Len(feedback) > 0 Then MsgBox feedback, feedbackStyle, "Auto Align"
    Exit Sub

ProcessFailed:
    errorNumber = Err.number
    errorSource = Err.source
    errorDescription = Err.description
    On Error Resume Next
    AAProgressBeginCleanup (errorNumber = AA_ERROR_CANCELLED)
    AAProgressEnd False
    AAUnlockInputs
    mProcessRunning = False
    AAUpdateQuantityEditor
    MRNotifyProcessTiming False
    On Error GoTo 0
    If errorNumber = AA_ERROR_CANCELLED Then Exit Sub
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

Private Sub AALockInputs()
    Set mLockedControls = New Collection
    Set mEnabledStates = New Collection
    AALockContainer Me
    cmdClose.Caption = "Cancel"
    cmdClose.enabled = True
End Sub

Private Sub AALockContainer(ByVal container As Object)
    Dim control As Object
    For Each control In container.Controls
        If control.name <> "frmProgress" And control.name <> "cmdClose" Then
            If TypeName(control) = "Frame" Then
                ' Frame tetap aktif agar Close di dalamnya dapat menerima klik.
                AALockContainer control
            ElseIf TypeName(control) <> "Label" Then
                mLockedControls.Add control
                mEnabledStates.Add CBool(control.enabled)
                control.enabled = False
            End If
        End If
    Next control
End Sub

Private Sub AAUnlockInputs()
    Dim i As Long
    If mLockedControls Is Nothing Then Exit Sub
    For i = 1 To mLockedControls.count
        mLockedControls(i).enabled = mEnabledStates(i)
    Next i
    Set mLockedControls = Nothing
    Set mEnabledStates = Nothing
    AAUpdateDraftControls
    cmdClose.enabled = True
End Sub

Private Function AANeedsFinalizedDraft() As Boolean
    If mPresenter Is Nothing Then Exit Function
    If Not mPresenter.HasPendingDraft Then Exit Function
    MsgBox "Selesaikan Finalize sebelum memakai Optimize atau Periksa Susunan.", _
        vbInformation, "Auto Align"
    AANeedsFinalizedDraft = True
End Function

Private Sub AAUpdateDraftControls()
    Dim editable As Boolean
    editable = Not mPresenter.HasPendingDraft
    cmdSetDesign.enabled = editable
    cmdSetCutLine.enabled = editable
    cmdPair.enabled = editable
    cmdRemove.enabled = editable
    cmdClear.enabled = editable
    If Not editable Then
        cmdProcess.Caption = "Finalize"
        cmdClose.Caption = "Undo Process"
    Else
        cmdProcess.Caption = "Process"
        cmdClose.Caption = "Close"
    End If
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Dim feedback As String

    If mProcessRunning Or AAProgressRunning Or mAreaEditing Then
        Cancel = True
        Exit Sub
    End If
    If CloseMode <> vbFormControlMenu And CloseMode <> vbFormCode Then Exit Sub
    If mPresenter Is Nothing Then Exit Sub
    If mPresenter.HasPendingDraft Then
        Cancel = (MsgBox("Draft belum difinalisasi. Tutup Auto Align dan lepaskan draft ini?", _
            vbYesNo Or vbExclamation Or vbDefaultButton2, "Auto Align") <> vbYes)
        If Cancel Then Exit Sub
        Cancel = Not mPresenter.TryReturnToSettings(feedback)
        If Len(feedback) > 0 Then MsgBox feedback, vbExclamation, "Auto Align"
    End If
End Sub

' Dipanggil AAProgress hanya saat repaint, bukan pada setiap pemeriksaan segmen.
Public Sub AAProgressRender(ByVal stage As String, ByVal detail As String, _
                            ByVal done As Long, ByVal total As Long, ByVal elapsed As Double)
    Dim available As Single, fillWidth As Single, position As Double
    Dim seconds As Long
    lblProgressStage.Caption = stage
    If total > 0 And stage <> "Selesai" And stage <> "Siap" And _
       stage <> "Proses dihentikan" And stage <> "Dibatalkan" Then
        If Len(detail) > 0 Then detail = detail & " | "
        detail = detail & CStr(done) & " / " & CStr(total)
    End If
    lblProgressDetail.Caption = detail
    seconds = CLng(Fix(elapsed))
    lblProgressTime.Caption = CStr(seconds \ 60) & ":" & Format$(seconds Mod 60, "00")
    available = frmProgress.InsideWidth - 6!
    If available < 1! Then available = 1!
    lblProgressFill.AutoSize = False
    lblProgressFill.BackStyle = fmBackStyleOpaque
    lblProgressFill.Caption = vbNullString
    lblProgressFill.Left = 3!
    If total > 0 Then
        position = CDbl(done) / CDbl(total)
        If position < 0# Then position = 0#
        If position > 1# Then position = 1#
        fillWidth = available * position
    Else
        ' Aktivitas berjalan; bukan persentase keseluruhan Process.
        fillWidth = available / 4!
        position = elapsed / 2# - Fix(elapsed / 2#)
        lblProgressFill.Left = 3! + (available - fillWidth) * position
    End If
    lblProgressFill.width = fillWidth
    lblProgressFill.Visible = (fillWidth > 0!)
    Me.Repaint
End Sub

Private Sub MRNotifyProcessTiming(ByVal started As Boolean)
    If pMRObserver Is Nothing Then Exit Sub
    On Error GoTo NotifyFailed
    If started Then
        CallByName pMRObserver, "AutoAlignProcessStarted", VbMethod, pMRToken
    Else
        CallByName pMRObserver, "AutoAlignProcessFinished", VbMethod, pMRToken
    End If
    Exit Sub
NotifyFailed:
    MsgBox "Gagal mencatat durasi Auto Align di Macro Runner (" & CStr(Err.number) & "): " & _
        Err.description, vbExclamation, "Macro Runner"
End Sub

' Placeholder hanya presentasi; AAInputText selalu mengembalikannya sebagai kosong.
Private Function AAInputIndex(ByVal box As MSForms.TextBox) As Long
    Select Case box.name
        Case "txbGapHorizontal": AAInputIndex = 1
        Case "txbGapVertical": AAInputIndex = 2
        Case "txbAreaWidth": AAInputIndex = 3
        Case "txbAreaHeight": AAInputIndex = 4
        Case "txbQuantity": AAInputIndex = 5
    End Select
End Function

Private Function AAInputText(ByVal box As MSForms.TextBox) As String
    If mHintReady Then
        If mHintActive(AAInputIndex(box)) Then Exit Function
    End If
    AAInputText = box.text
End Function

Private Function AAHintText(ByVal box As MSForms.TextBox) As String
    Dim modelMode As Long, preset As AAJobPreset
    modelMode = AACurrentModel()
    If Not mPresenter Is Nothing Then Set preset = mPresenter.JobPreset
    If Not preset Is Nothing Then
        If preset.modelMode = modelMode Then
            Select Case AAInputIndex(box)
                Case 1: AAHintText = CStr(preset.DefaultHorizontalGapMM)
                Case 2: AAHintText = CStr(preset.DefaultVerticalGapMM)
                Case 3: AAHintText = preset.widthText
                Case 4: AAHintText = preset.heightText
                Case 5: AAHintText = "-"
            End Select
            Exit Function
        End If
    End If
    Select Case AAInputIndex(box)
        Case 1: AAHintText = CStr(mDefaultPreferences.GapHorizontalMM(modelMode))
        Case 2: AAHintText = CStr(mDefaultPreferences.GapVerticalMM(modelMode))
        Case 3: AAHintText = CStr(mDefaultPreferences.AreaWidthMM(modelMode))
        Case 4: AAHintText = CStr(mDefaultPreferences.AreaHeightMM(modelMode))
        Case 5: AAHintText = "-"
    End Select
End Function

Private Function AACurrentModel() As Long
    AACurrentModel = AA_MODEL_KISS_A
    If optDieA.value Then AACurrentModel = AA_MODEL_DIE_A
    If optCustom.value Then AACurrentModel = AA_MODEL_CUSTOM
End Function

Private Sub AAUpdateAreaDisplay()
    Dim modelMode As Long
    modelMode = AACurrentModel()
    If modelMode <> mAreaModel Then
        If mAreaModel = AA_MODEL_CUSTOM Then
            mCustomAreaWidth = AAInputText(txbAreaWidth)
            mCustomAreaHeight = AAInputText(txbAreaHeight)
        End If
        If modelMode = AA_MODEL_CUSTOM Then
            mUpdatingHint = True
            mHintActive(3) = False: mHintActive(4) = False
            txbAreaWidth.ForeColor = mInputColor(3): txbAreaHeight.ForeColor = mInputColor(4)
            txbAreaWidth.text = mCustomAreaWidth: txbAreaHeight.text = mCustomAreaHeight
            mUpdatingHint = False
        End If
        mAreaModel = modelMode
    End If
    If modelMode <> AA_MODEL_CUSTOM Then
        ' Area preset menampilkan preferensi aktif; input Custom tetap disimpan.
        mUpdatingHint = True
        mHintActive(3) = True: mHintActive(4) = True
        txbAreaWidth.ForeColor = RGB(128, 128, 128): txbAreaHeight.ForeColor = RGB(128, 128, 128)
        txbAreaWidth.text = AAHintText(txbAreaWidth): txbAreaHeight.text = AAHintText(txbAreaHeight)
        mUpdatingHint = False
    End If
End Sub

Private Sub AAShowHint(ByVal box As MSForms.TextBox)
    Dim index As Long
    If Not mHintReady Then Exit Sub
    If mFocusedInput = box.name Then Exit Sub
    index = AAInputIndex(box)
    If Not mHintActive(index) And Len(box.text) > 0 Then Exit Sub
    mUpdatingHint = True
    mHintActive(index) = True
    box.ForeColor = RGB(128, 128, 128)
    box.text = AAHintText(box)
    mUpdatingHint = False
End Sub

Private Sub AARefreshHints()
    If Not mHintReady Then Exit Sub
    mDefaultPreferences.Load
    AAUpdateAreaDisplay
    AAShowHint txbGapHorizontal
    AAShowHint txbGapVertical
    AAShowHint txbAreaWidth
    AAShowHint txbAreaHeight
    AAShowHint txbQuantity
    txbGapHorizontal.ControlTipText = "Gap kontur mm, minimal 0. Default KissA/DieA mengikuti Default Settings; Custom 0 mm. Rectangle bersudut runcing pada preset memakai 0 mm. Input manual diutamakan."
    txbGapVertical.ControlTipText = "Gap kontur mm, minimal 0. Sebaris memakai H, sekolom V, diagonal terbesar H/V. Default KissA/DieA mengikuti Default Settings; Custom 0 mm. Rectangle bersudut runcing pada preset memakai 0 mm. Input manual diutamakan."
    txbQuantity.ControlTipText = "Kosong (-): filler. 0: lewati. /n: kelompok seimbang. /n 80, /n:80, /n=80: target per Design; sisa diteruskan. *: tolak kelompok lain. &: ambil filler kelompok berikutnya. Berlaku pada Design terpilih."
    cmdDefaultSetting.ControlTipText = "Default Settings - Atur default Area dan Gap H/V untuk model KissA dan DieA."
    cmdCustomMarginSettings.ControlTipText = "Custom Margin Settings - Atur margin dan zona terlarang untuk area model Custom."
    cmdProductionSummary.ControlTipText = "Production Summary - Lihat ringkasan jumlah Design, Cut Line, dan area dari Process terakhir yang berhasil."
    cmdPair.ControlTipText = "Daftarkan pasangan: pilih Design satu per satu, lalu Cut Line terakhir. Semua Design terpilih memakai Cut Line yang sama."
    If Len(mJobPresetName) > 0 Then
        cmdJobPresets.ControlTipText = "Simpan atau terapkan preset pekerjaan. Default tersimpan: " & mJobPresetName & _
            ". Berlaku pada model preset tersebut. Pilih Tanpa preset untuk kembali ke DefaultSettings."
        txbGapHorizontal.ControlTipText = txbGapHorizontal.ControlTipText & _
            " Jika model cocok, nilai default mengikuti preset pekerjaan tersimpan."
        txbGapVertical.ControlTipText = txbGapVertical.ControlTipText & _
            " Jika model cocok, nilai default mengikuti preset pekerjaan tersimpan."
    Else
        cmdJobPresets.ControlTipText = "Job Presets - Simpan atau terapkan preset pekerjaan bernama."
    End If
End Sub

Private Sub AAEnterInput(ByVal box As MSForms.TextBox)
    Dim index As Long
    If Not mHintReady Then Exit Sub
    mFocusedInput = box.name
    index = AAInputIndex(box)
    mUpdatingHint = True
    If mHintActive(index) Then box.text = vbNullString
    mHintActive(index) = False
    box.ForeColor = mInputColor(index)
    mUpdatingHint = False
End Sub

Private Sub AAExitInput(ByVal box As MSForms.TextBox)
    mFocusedInput = vbNullString
    AAShowHint box
End Sub

Private Sub txbGapHorizontal_Enter()
    AAEnterInput txbGapHorizontal
End Sub

Private Sub txbGapHorizontal_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    AAExitInput txbGapHorizontal
End Sub

Private Sub txbGapVertical_Enter()
    AAEnterInput txbGapVertical
End Sub

Private Sub txbGapVertical_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    AAExitInput txbGapVertical
End Sub

Private Sub txbAreaWidth_Enter()
    AAEnterInput txbAreaWidth
End Sub

Private Sub txbAreaWidth_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    AAExitInput txbAreaWidth
End Sub

Private Sub txbAreaHeight_Enter()
    AAEnterInput txbAreaHeight
End Sub

Private Sub txbAreaHeight_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    AAExitInput txbAreaHeight
End Sub

Private Sub txbQuantity_Enter()
    AAEnterInput txbQuantity
End Sub

Private Sub txbQuantity_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Dim i As Long
    On Error GoTo InvalidQuantity
    For i = 0 To lbxObjects.ListCount - 1
        If lbxObjects.selected(i) Then
            If mPresenter.ObjectRoleAt(i) = AA_ROLE_DESIGN Then _
                mPresenter.ValidateObjectQuantity i
        End If
    Next i
    AAExitInput txbQuantity
    Exit Sub
InvalidQuantity:
    Cancel = True
    MsgBox Err.description, vbExclamation, "Auto Align"
End Sub

Private Sub AARegisterObjects(ByVal roleLabel As String)
    Dim feedback As String
    Dim feedbackStyle As VbMsgBoxStyle

    If mPresenter.HasPendingDraft Then Exit Sub
    mPresenter.RegisterSelected roleLabel, feedback, feedbackStyle
    AARefreshObjects
    If Len(feedback) > 0 Then MsgBox feedback, feedbackStyle, "Auto Align"
End Sub

Private Sub AARefreshObjects()
    Dim i As Long

    mUpdatingQuantity = True
    lbxObjects.clear
    For i = 0 To mPresenter.ObjectCount - 1
        lbxObjects.AddItem mPresenter.ObjectListText(i)
    Next i
    mUpdatingQuantity = False
    AAUpdateQuantityEditor
End Sub

' Called only by MRTargetBridge; normal menu entry points remain unchanged.
Public Sub MRBindRunner(ByVal observer As Object, ByVal token As String)
    Set pMRObserver = observer
    pMRToken = token
End Sub

Public Sub MRDetachRunner()
    Set pMRObserver = Nothing
    pMRToken = vbNullString
End Sub

Private Sub UserForm_Terminate()
    Dim observer As Object, token As String
    On Error GoTo NotifyFailed
    Set observer = pMRObserver
    token = pMRToken
    MRDetachRunner
    If Not observer Is Nothing Then CallByName observer, "MacroUnloaded", VbMethod, token
    Exit Sub
NotifyFailed:
    MsgBox "Gagal memberitahu Macro Runner bahwa form sudah ditutup (" & CStr(Err.number) & "): " & _
        Err.description, vbExclamation, "Macro Runner"
End Sub
