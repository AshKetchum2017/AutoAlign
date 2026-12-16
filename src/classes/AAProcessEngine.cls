Option Explicit

Private Type AAPagePose
    Index As Long
    WidthMM As Double
    HeightMM As Double
    CenterXMM As Double
    CenterYMM As Double
End Type

Private mProductionReport As AAProductionReport
Private mDraft As AAResultBuilder, mDraftReport As AAProductionReport
Private mDraftDocument As Document, mProductionDocument As Document
Private mDraftPage As AAPagePose, mProductionPage As AAPagePose
Private mDraftPlan As AALayoutPlan, mDraftSettings As AASettings
Private mDraftCutOwnerIndex As Long
Private mDraftStartedAt As Date, mDraftLayoutMode As Long, mDraftModelMode As Long
Private mExperimentID As String
Private mFinalizeGroupOpen As Boolean

Friend Property Get HasPendingDraft() As Boolean
    HasPendingDraft = Not mDraft Is Nothing
End Property

Public Property Get ProductionReport() As AAProductionReport
    Set ProductionReport = mProductionReport
End Property

Public Sub Run(ByVal objects As AAObjectStore, ByVal modelMode As Long, _
               ByVal areaWidthText As String, ByVal areaHeightText As String, _
               ByVal horizontalGapText As String, ByVal verticalGapText As String, _
               ByRef lastProcessCompleted As Boolean, ByRef feedback As String, _
               ByRef feedbackStyle As VbMsgBoxStyle, _
               Optional ByVal layoutMode As Long = AA_MODE_MINIMUM, _
               Optional ByVal customArea As AACustomArea = Nothing, _
               Optional ByVal jobPreset As AAJobPreset = Nothing)
    Dim settings As AASettings
    Dim doc As Document, draftDoc As Document
    Dim targetPage As Page, draftPage As Page
    Dim sourceShapes() As Shape, draftSources() As Shape
    Dim models() As AAModel
    Dim quantities() As Long
    Dim designIndexes() As Long
    Dim layoutDesignIndexes() As Long
    Dim cutIndexes() As Long
    Dim entryCount As Long
    Dim designCount As Long
    Dim layoutDesignCount As Long
    Dim cutCount As Long
    Dim cutSourceCount As Long, hasSharedCutGroups As Boolean
    Dim entryIndex As Long
    Dim roleIndex As Long
    Dim cutIndex As Long
    Dim sharedCutOwnerIndex As Long
    Dim planner As AAPlanner
    Dim plan As AALayoutPlan
    Dim builder As AAResultBuilder
    Dim resultSelection As ShapeRange
    Dim originalSelection As ShapeRange, selectionIDs() As Long, selectionCount As Long
    Dim previousUnit As cdrUnit
    Dim previousHUnit As cdrUnit
    Dim previousVUnit As cdrUnit
    Dim unitsSaved As Boolean
    Dim cancelled As Boolean
    Dim cleanupFailed As Boolean
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String
    Dim operation As String
    Dim hasQuantityGroups As Boolean, hasExtendedQuantities As Boolean
    Dim perfStarted As Double, perfStage As String
    Dim productionDraft As AAProductionReport, startedAt As Date
    Dim cutModels As Object, cutKey As String, cutModelIndex As Long
    Dim placementStarted As Double, placementMS As Long, runStarted As Double, runStatus As String

    If HasPendingDraft Then Err.Raise vbObjectError + 5392, "AAProcessEngine", _
        "Selesaikan draft aktif sebelum menjalankan Process."
    Set mProductionReport = Nothing
    startedAt = Now
    feedback = vbNullString
    feedbackStyle = vbExclamation
    On Error GoTo RunFailed
    mExperimentID = AAExperimentStart()
    runStarted = Timer
    AAProgressStage "Memeriksa input"
    AADebugProcessStart layoutMode, modelMode
    perfStage = "Setup"
    perfStarted = AADebugPerfBegin()

    entryCount = objects.Count
    If entryCount = 0 Then
        feedback = "Daftarkan object Design terlebih dahulu."
        AADebugWrite "Process", "stopped: no registered objects"
        AADebugStageEnd perfStage, perfStarted
        AADebugPerfFinish "stopped"
        AAExperimentWrite mExperimentID, "process", "blocked", layoutMode, modelMode, _
            0, 0, runStarted, 0, 0, 0
        Exit Sub
    End If

    operation = "memeriksa area dan gap"
    If layoutMode <> AA_MODE_MINIMUM And layoutMode <> AA_MODE_MEDIUM Then Err.Raise _
        vbObjectError + 5329, "AAProcessEngine", "Mode penyusunan belum tersedia."
    Set settings = New AASettings
    settings.Configure modelMode, areaWidthText, areaHeightText, _
        horizontalGapText, verticalGapText
    settings.ApplyJobDefaults jobPreset, areaWidthText, areaHeightText

    operation = "memeriksa dokumen dan halaman sumber"
    If Application.Documents.Count = 0 Then Err.Raise vbObjectError + 5310, _
        "AAProcessEngine", "Tidak ada dokumen aktif."
    Set doc = ActiveDocument
    Set targetPage = doc.ActivePage
    If Not (doc Is objects.SourceDocument) Then Err.Raise vbObjectError + 5311, _
        "AAProcessEngine", "Aktifkan dokumen tempat object didaftarkan."
    If targetPage.Index <> objects.SourcePageIndex Then Err.Raise vbObjectError + 5312, _
        "AAProcessEngine", "Aktifkan halaman tempat object didaftarkan."
    settings.ApplyCustomArea customArea, doc, targetPage.Index
    AADebugSettings settings
    Set originalSelection = ActiveSelectionRange
    selectionCount = originalSelection.Count
    If selectionCount > 0 Then
        ReDim selectionIDs(1 To selectionCount)
        For entryIndex = 1 To selectionCount
            selectionIDs(entryIndex) = CLng(originalSelection(entryIndex).StaticID)
        Next entryIndex
    End If

    ReDim sourceShapes(0 To entryCount - 1)
    ReDim models(0 To entryCount - 1)
    ReDim quantities(0 To entryCount - 1)
    operation = "mencari semua object terdaftar"
    For entryIndex = 0 To entryCount - 1
        objects.ValidateQuantityAt entryIndex
        If objects.QuantityGroupAt(entryIndex) > 0 Then hasQuantityGroups = True
        If objects.HasExtendedQuantityAt(entryIndex) Then hasExtendedQuantities = True
        Set sourceShapes(entryIndex) = FindTopLevelShape(targetPage, _
            objects.StaticIDAt(entryIndex))
        If sourceShapes(entryIndex) Is Nothing Then
            If lastProcessCompleted Then Err.Raise vbObjectError + 5317, _
                "AAProcessEngine", _
                "Batalkan Finalize dan Process yang sudah dijalankan sampai objek sumber kembali tersedia."
            Err.Raise vbObjectError + 5313, "AAProcessEngine", _
                "Obj. ID: /" & CStr(objects.StaticIDAt(entryIndex)) & _
                " tidak ditemukan pada halaman sumber. Perbarui daftar."
        End If
        If Not sourceShapes(entryIndex).Layer.Editable Then Err.Raise _
            vbObjectError + 5314, "AAProcessEngine", _
            "Layer Obj. ID: /" & CStr(objects.StaticIDAt(entryIndex)) & _
            " tidak dapat diedit."
        quantities(entryIndex) = objects.QuantityAt(entryIndex)
        If objects.RoleAt(entryIndex) = AA_ROLE_CUT_LINE Then cutSourceCount = cutSourceCount + 1
    Next entryIndex
    operation = "memeriksa pasangan Design dan Cut Line"
    objects.BuildProcessPairing designIndexes, designCount, cutIndexes, cutCount
    If designCount = 0 Then Err.Raise vbObjectError + 5318, _
        "AAProcessEngine", "Process memerlukan sedikitnya satu Design."
    AADebugWrite "Model", "Design=" & CStr(designCount) & " Cut=" & CStr(cutSourceCount)
    hasSharedCutGroups = HasSharedCutReferences(cutIndexes, cutCount)

    operation = "menyiapkan unit untuk membaca geometri"
    previousUnit = doc.Unit
    previousHUnit = doc.Rulers.HUnits
    previousVUnit = doc.Rulers.VUnits
    unitsSaved = True
    doc.Unit = cdrMillimeter
    doc.Rulers.HUnits = cdrMillimeter
    doc.Rulers.VUnits = cdrMillimeter

    CapturePagePose targetPage, doc.Unit, mProductionPage

    operation = "membaca kurva sumber"
    AADebugStageEnd perfStage, perfStarted
    perfStage = "Prepare geometry"
    perfStarted = AADebugPerfBegin()
    AAProgressStage "Membaca geometri", "Design dan Cut Line", 0, designCount
    Set cutModels = CreateObject("Scripting.Dictionary")
    For roleIndex = 0 To designCount - 1
        AAProgressStep roleIndex, designCount
        entryIndex = designIndexes(roleIndex)
        cutIndex = -1
        If cutCount = 1 Then
            cutIndex = cutIndexes(0)
        ElseIf cutCount = designCount Then
            cutIndex = cutIndexes(roleIndex)
        End If
        Set models(entryIndex) = New AAModel
        If cutIndex >= 0 Then
            models(entryIndex).Prepare sourceShapes(entryIndex), _
                sourceShapes(cutIndex), settings
        Else
            models(entryIndex).Prepare sourceShapes(entryIndex), Nothing, settings
        End If
        ' Minimum tetap 0 derajat; jangan ubah keputusan reuse template Minimum.
        If layoutMode = AA_MODE_MEDIUM Then _
            models(entryIndex).SetAllowedRotations AARotationMask(objects.RotationModeAt(entryIndex))
        AADebugWrite "Rotation", "Design ID=" & CStr(objects.StaticIDAt(entryIndex)) & _
            "; pilihan=" & AARotationText(objects.RotationModeAt(entryIndex))
        AADebugModel entryIndex, models(entryIndex), quantities(entryIndex)
        If cutIndex >= 0 Then
            cutKey = CStr(cutIndex)
            If cutModels.Exists(cutKey) Then
                cutModelIndex = CLng(cutModels(cutKey))
                If Not models(entryIndex).CanShareCutWith(models(cutModelIndex)) Then Err.Raise _
                    vbObjectError + 5326, "AAProcessEngine", _
                    "Design yang memakai Cut /" & CStr(objects.StaticIDAt(cutIndex)) & _
                    " bersama memerlukan bentuk yang sama dan selisih ukuran dalam batas 2 mm. Gunakan pasangan Cut Line masing-masing."
            Else
                cutModels.Add cutKey, entryIndex
            End If
        End If
    Next roleIndex

    If cutCount = 1 Then RestrictSharedCutRotations models, designIndexes, designCount, quantities
    If hasSharedCutGroups Then RestrictCutGroupRotations models, designIndexes, designCount, _
        cutIndexes, quantities
    ReDim layoutDesignIndexes(0 To designCount - 1)
    AADebugStageEnd perfStage, perfStarted
    AADebugMemory "After prepare geometry"
    perfStage = vbNullString
    For roleIndex = 0 To designCount - 1
        layoutDesignIndexes(roleIndex) = designIndexes(roleIndex)
    Next roleIndex
    layoutDesignCount = designCount
    If Not hasQuantityGroups And Not hasExtendedQuantities And cutCount = 1 And designCount > 1 Then
        For roleIndex = 0 To designCount - 1
            entryIndex = designIndexes(roleIndex)
            If quantities(entryIndex) <> 0 Then
                layoutDesignIndexes(0) = entryIndex
                layoutDesignCount = 1
                Exit For
            End If
        Next roleIndex
    End If
    AADebugWrite "Model", "LayoutDesign=" & CStr(layoutDesignCount)

    AAProgressStage "Mencari susunan terbaik"
    operation = "merencanakan collision dan Quantity"
    perfStage = "Planning total"
    perfStarted = AADebugPerfBegin()
    Set planner = New AAPlanner
    If hasExtendedQuantities Then
        operation = "merencanakan Quantity dan sisa kelompok"
        Set plan = BuildExtendedQuantityGroups(objects, models, designIndexes, designCount, _
            cutIndexes, cutCount, quantities, settings, doc, layoutMode, planner)
    ElseIf hasQuantityGroups Then
        operation = "merencanakan kelompok Quantity"
        Set plan = BuildQuantityGroups(objects, models, designIndexes, designCount, _
            cutIndexes, cutCount, quantities, settings, doc, layoutMode, planner)
    ElseIf hasSharedCutGroups Then
        Set plan = BuildLegacyCutGroups(models, designIndexes, designCount, cutIndexes, _
            quantities, settings, doc, layoutMode, planner)
    ElseIf layoutMode = AA_MODE_MEDIUM Then
        Set plan = planner.BuildMedium(models, layoutDesignIndexes, layoutDesignCount, _
            cutIndexes, cutCount, quantities, settings, doc)
    Else
        Set plan = planner.BuildMinimum(models, layoutDesignIndexes, layoutDesignCount, _
            cutIndexes, cutCount, quantities, settings, doc)
    End If
    AADebugStageEnd perfStage, perfStarted
    perfStage = vbNullString
    AADebugMemory "After planning"
    AADebugPlan "Process layout", plan
    If plan.DesignCount = 0 Then
        feedback = "Tidak ada Design yang dapat ditempatkan pada area."
        AADebugWrite "Process", "no objects placed"
        GoTo CleanExit
    End If
    sharedCutOwnerIndex = -1
    If Not hasQuantityGroups And Not hasExtendedQuantities And cutCount = 1 And designCount > 1 Then
        AAProgressStage "Menyiapkan Cut Line bersama"
        operation = "menyamakan susunan Cut Line bersama"
        perfStage = "Expand shared Cut Line"
        perfStarted = AADebugPerfBegin()
        Set plan = ShareCutLayout(plan, models, designIndexes, designCount, _
            quantities, planner, settings, doc, sharedCutOwnerIndex)
        AADebugPlan "Shared Cut Line expanded", plan
        AADebugStageEnd perfStage, perfStarted
        AADebugMemory "After shared Cut Line expansion"
        perfStage = vbNullString
    End If

    ValidatePlanRotations plan, models
    AAProgressCheckCancelled
    Set builder = New AAResultBuilder
    builder.CaptureUndoSources sourceShapes

    operation = "membuat lembar kerja draft"
    Set productionDraft = New AAProductionReport
    productionDraft.Configure objects, settings, layoutMode, doc.Name, targetPage.Index, _
        startedAt, (cutCount = 1 And designCount > 1)
    perfStage = "Build draft"
    perfStarted = AADebugPerfBegin()
    placementStarted = Timer
    builder.BuildDraftSources objects, sourceShapes, doc, mProductionPage.WidthMM, _
        mProductionPage.HeightMM, draftDoc, draftSources
    RestoreLayoutUnits doc, previousUnit, previousHUnit, previousVUnit
    unitsSaved = False
    ActivateLayoutDocument draftDoc, "draft"
    Set draftPage = draftDoc.ActivePage
    CapturePagePose draftPage, draftDoc.Unit, mDraftPage
    builder.PlaceDraftCatalogue draftDoc, settings
    Set resultSelection = builder.PlaceDraft(plan, draftSources, entryCount, settings, _
        mDraftPage.CenterXMM, mDraftPage.CenterYMM, sharedCutOwnerIndex, Nothing, draftDoc)
    placementMS = AAExperimentElapsedMS(placementStarted)
    operation = "memilih objek draft"
    EnsureLayoutPickTool
    If resultSelection.Count > 0 Then
        resultSelection.CreateSelection
    Else
        draftDoc.ClearSelection
    End If
    AADebugStageEnd perfStage, perfStarted
    AADebugMemory "After build draft"
    perfStage = vbNullString
    lastProcessCompleted = True

CleanExit:
    AAProgressCheckCancelled
    AAProgressBeginCleanup
    AAProgressStage "Memulihkan dokumen"
    perfStage = "Restore document"
    perfStarted = AADebugPerfBegin()
    operation = "memulihkan unit dokumen dan ruler"
    If unitsSaved Then
        RestoreLayoutUnits doc, previousUnit, previousHUnit, previousVUnit
        unitsSaved = False
    End If
    AADebugStageEnd perfStage, perfStarted
    perfStage = vbNullString
    AADebugPerfFinish "OK"
    AADebugWrite "Process", "OK"
    ' Draft dipublikasikan tanpa menempatkan objek di dokumen produksi.
    If Not builder Is Nothing Then
        Set mDraft = builder
        Set mDraftReport = productionDraft
        Set mDraftDocument = draftDoc
        Set mProductionDocument = doc
        Set mDraftPlan = plan
        Set mDraftSettings = settings
        mDraftCutOwnerIndex = sharedCutOwnerIndex
        mDraftStartedAt = startedAt
        mDraftLayoutMode = layoutMode: mDraftModelMode = modelMode
        AAExperimentWrite mExperimentID, "process", "draft_ready", layoutMode, modelMode, _
            builder.DesignCount, builder.CutCount, runStarted, placementMS, 0, 0
    Else
        AAExperimentWrite mExperimentID, "process", "no_layout", layoutMode, modelMode, _
            0, 0, runStarted, 0, 0, 0
    End If
    Exit Sub

RunFailed:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    cancelled = (errorNumber = AA_ERROR_CANCELLED)
    AAProgressBeginCleanup cancelled
    AADebugCandidateEnd
    If cancelled Then
        If Len(perfStage) > 0 Then AADebugStageEnd perfStage & " (cancelled)", perfStarted
        AADebugWrite "Process", "CANCELLED during " & operation
    Else
        If Len(perfStage) > 0 Then AADebugStageEnd perfStage & " (failed)", perfStarted
        AADebugWrite "Process", "FAILED during " & operation & "; Error " & _
            CStr(errorNumber) & " (" & errorSource & "): " & errorDescription
    End If
    On Error Resume Next
    Err.Clear
    If unitsSaved Then RestoreLayoutUnits doc, previousUnit, previousHUnit, previousVUnit
    If Err.Number <> 0 Then cleanupFailed = True
    Err.Clear
    CloseOwnedDraft draftDoc
    If Err.Number <> 0 Then cleanupFailed = True
    If Not draftDoc Is Nothing Then
        Err.Clear
        If LayoutDocumentIsOpen(doc) Then doc.Activate
        If Err.Number <> 0 Then cleanupFailed = True
    End If
    If cancelled And Not doc Is Nothing Then
        Err.Clear
        RestoreCancelledSelection doc, targetPage, selectionIDs, selectionCount
        If Err.Number <> 0 Then cleanupFailed = True
    End If
    On Error GoTo 0

    runStatus = "failed"
    If cancelled Then runStatus = "cancelled"
    AAExperimentWrite mExperimentID, "process", runStatus, layoutMode, modelMode, _
        0, 0, runStarted, placementMS, 0, errorNumber
    If cancelled Then
        AADebugPerfFinish "CANCELLED; completed checks only"
        lastProcessCompleted = False
        feedbackStyle = vbInformation
        feedback = vbNullString
        If cleanupFailed Then
            feedbackStyle = vbCritical
            feedback = "Pemrosesan dibatalkan, tetapi pemulihan perubahan belum lengkap. Periksa Undo dan dokumen."
        End If
        Exit Sub
    End If
    AADebugPerfFinish "FAILED; completed checks only"
    lastProcessCompleted = False
    feedbackStyle = vbCritical
    feedback = "Auto Align gagal saat " & operation & "." & vbCrLf & _
        "Error " & CStr(errorNumber) & " (" & errorSource & "): " & _
        errorDescription
    If cleanupFailed Then feedback = feedback & vbCrLf & "Periksa dokumen kerja dan unit."
End Sub

Friend Sub FinalizeDraft(ByRef completed As Boolean, ByRef feedback As String, _
                         ByRef feedbackStyle As VbMsgBoxStyle)
    Dim doc As Document, draftDoc As Document, targetPage As Page, draftPage As Page
    Dim designs() As Shape, cuts() As Shape, sources() As Shape
    Dim draftMoves As Collection, unusedMoves As Collection, resultSelection As ShapeRange
    Dim draftCopies As New Collection, finalPlan As AALayoutPlan
    Dim resultBuilder As AAResultBuilder, validation As AADraftValidation
    Dim draftIDs() As Long, warnings As String
    Dim started As Double, groupingStarted As Double, groupingMS As Long
    Dim mutationStarted As Boolean, attemptStarted As Boolean, unitsSaved As Boolean
    Dim validatingGeometry As Boolean
    Dim previousUnit As cdrUnit, previousHUnit As cdrUnit, previousVUnit As cdrUnit
    Dim previousApplyToDuplicate As Boolean
    Dim errorNumber As Long, status As String
    Dim designCount As Long, cutCount As Long, survivingCount As Long

    completed = False
    feedback = vbNullString
    feedbackStyle = vbExclamation
    If Not HasPendingDraft Then Exit Sub
    started = Timer
    designCount = mDraft.DesignCount: cutCount = mDraft.CutCount
    On Error GoTo FinalizeFailed
    If mFinalizeGroupOpen Then Err.Raise vbObjectError + 5393, "AAProcessEngine", _
        "CommandGroup Finalize sebelumnya belum tertutup. Periksa dokumen sebelum melanjutkan."
    AAProgressStage "Memeriksa draft", "Design dan Cut Line", 0, designCount
    If Not LayoutDocumentIsOpen(mDraftDocument) Then Err.Raise vbObjectError + 5394, _
        "AAProcessEngine", "Dokumen draft sudah ditutup. Klik Undo Process untuk kembali ke pengaturan."
    If Not ActiveDocument Is mDraftDocument Then Err.Raise vbObjectError + 5394, _
        "AAProcessEngine", "Aktifkan dokumen draft sebelum Finalize."
    Set draftDoc = mDraftDocument
    Set draftPage = draftDoc.ActivePage
    If Not PagePoseMatches(draftPage, draftDoc.Unit, mDraftPage) Then Err.Raise _
        vbObjectError + 5396, "AAProcessEngine", "Pulihkan ukuran dan posisi halaman draft."
    If draftDoc.Pages.Count <> 1 Then _
        Err.Raise vbObjectError + 5398, "AAProcessEngine", _
        "Jumlah halaman draft berubah. Pulihkan halaman sebelum Finalize."
    mDraft.ResolveDraft draftPage, draftDoc.Unit, designs, cuts, draftMoves, draftCopies, draftDoc

    If Not LayoutDocumentIsOpen(mProductionDocument) Then Err.Raise vbObjectError + 5394, _
        "AAProcessEngine", "Dokumen produksi sudah ditutup. Buka draft untuk meninjau susunan atau klik Undo Process."
    Set doc = mProductionDocument
    ActivateLayoutDocument doc, "produksi"
    If mProductionPage.Index > doc.Pages.Count Then Err.Raise vbObjectError + 5395, _
        "AAProcessEngine", "Halaman produksi tidak tersedia."
    Set targetPage = doc.Pages(mProductionPage.Index)
    If doc.ActivePage.Index <> mProductionPage.Index Then targetPage.Activate
    If doc.ActivePage.Index <> mProductionPage.Index Then Err.Raise vbObjectError + 5395, _
        "AAProcessEngine", "Halaman produksi tidak dapat diaktifkan."
    If Not PagePoseMatches(targetPage, doc.Unit, mProductionPage) Then Err.Raise vbObjectError + 5396, _
        "AAProcessEngine", "Pulihkan ukuran dan posisi halaman produksi."
    mDraft.ResolveProductionSources targetPage, doc.Unit, sources
    AAProgressCheckCancelled

    previousUnit = doc.Unit
    previousHUnit = doc.Rulers.HUnits
    previousVUnit = doc.Rulers.VUnits
    previousApplyToDuplicate = doc.ApplyToDuplicate
    validatingGeometry = True
    If previousUnit <> cdrMillimeter Then
        unitsSaved = True
        doc.Unit = cdrMillimeter
    End If
    ' Translate memakai matriks terikat ke dokumen aktif. Delta draft sudah mm.
    Set finalPlan = FinalizePlanWithCopies(designs, draftCopies, draftMoves, survivingCount)
    If finalPlan.DesignCount = 0 Then Err.Raise vbObjectError + 5399, "AAProcessEngine", _
        "Tidak ada slot tersisa untuk Finalize. Pulihkan Cut Line di draft atau klik Undo Process."
    mDraft.DraftValidationIDs designs, cuts, draftCopies, finalPlan.DesignCount, draftIDs
    Set validation = New AADraftValidation
    warnings = validation.Check(finalPlan, draftMoves, survivingCount, draftIDs, _
        mDraftSettings, doc, mProductionPage.CenterXMM, mProductionPage.CenterYMM)
    If unitsSaved Then
        RestoreLayoutUnits doc, previousUnit, previousHUnit, previousVUnit
        unitsSaved = False
    End If
    AAProgressCheckCancelled
    If Len(warnings) > 0 Then
        ' Dialog modal dan kunci jendela mempertahankan snapshot sampai Apply.
        If MsgBox(warnings & vbCrLf & vbCrLf & _
            "Lanjutkan Finalize dengan peringatan ini? Pilih Tidak untuk kembali ke draft.", _
            vbYesNo Or vbExclamation Or vbDefaultButton2, "Auto Align Finalize") <> vbYes Then
            AADebugWrite "Finalize validation", "warnings declined"
            ActivateLayoutDocument draftDoc, "draft"
            validation.SelectFirstWarning draftPage
            AAProgressBeginCleanup
            AAExperimentWrite mExperimentID, "finalize", "warnings_declined", mDraftLayoutMode, _
                mDraftModelMode, designCount, cutCount, started, 0, 0, 0
            Exit Sub
        End If
        AADebugWrite "Finalize validation", "warnings accepted"
    End If
    AAProgressCheckCancelled
    If Not ActiveDocument Is doc Then Err.Raise vbObjectError + 5394, _
        "AAProcessEngine", "Dokumen produksi berubah saat validasi. Klik Finalize untuk memeriksa ulang."
    If Not PagePoseMatches(doc.ActivePage, doc.Unit, mProductionPage) Then Err.Raise vbObjectError + 5396, _
        "AAProcessEngine", "Halaman produksi berubah saat validasi. Pulihkan halaman sebelum Finalize."
    validatingGeometry = False
    mDraftReport.ResetPlacementCounts
    EnsureLayoutPickTool
    doc.BeginCommandGroup "Auto Align Finalize"
    mFinalizeGroupOpen = True
    attemptStarted = True
    unitsSaved = True
    doc.Unit = cdrMillimeter
    doc.ApplyToDuplicate = False
    Set resultBuilder = New AAResultBuilder
    mutationStarted = True
    Set resultSelection = resultBuilder.PlaceDraft(finalPlan, sources, UBound(sources) + 1, _
        mDraftSettings, mProductionPage.CenterXMM, mProductionPage.CenterYMM, _
        mDraftCutOwnerIndex, mDraftReport, Nothing)
    resultBuilder.ResolveDraft targetPage, doc.Unit, designs, cuts, unusedMoves, Nothing, Nothing
    resultBuilder.ApplyDraftTransforms designs, cuts, draftMoves, _
        mProductionPage.CenterXMM, mProductionPage.CenterYMM, mDraftSettings
    groupingStarted = Timer
    Set resultSelection = resultBuilder.GroupDraft(designs, cuts, survivingCount, mutationStarted)
    groupingMS = AAExperimentElapsedMS(groupingStarted)
    resultSelection.CreateSelection
    AAProgressCheckCancelled
    AAProgressBeginCleanup
    doc.ApplyToDuplicate = previousApplyToDuplicate
    RestoreLayoutUnits doc, previousUnit, previousHUnit, previousVUnit
    unitsSaved = False
    doc.EndCommandGroup
    mFinalizeGroupOpen = False

    designCount = resultBuilder.DesignCount
    cutCount = resultBuilder.CutCount
    mDraftReport.Complete Now
    Set mProductionReport = mDraftReport
    ClearDraftState
    completed = True
    On Error Resume Next
    Err.Clear
    CloseOwnedDraft draftDoc
    If Err.Number <> 0 Then feedback = "Hasil sudah diterapkan. Tutup lembar kerja draft secara manual."
    On Error GoTo 0
    AAExperimentWrite mExperimentID, "finalize", "finalized", mDraftLayoutMode, mDraftModelMode, _
        designCount, cutCount, started, groupingMS, DateDiff("s", mDraftStartedAt, Now), 0
    Exit Sub

FinalizeFailed:
    errorNumber = Err.Number
    feedback = Err.Description
    status = "blocked"
    If attemptStarted Then status = "failed"
    If errorNumber = AA_ERROR_CANCELLED Then status = "cancelled"
    AAProgressBeginCleanup (errorNumber = AA_ERROR_CANCELLED)
    On Error Resume Next
    Err.Clear
    If unitsSaved Then
        If attemptStarted Then doc.ApplyToDuplicate = previousApplyToDuplicate
        RestoreLayoutUnits doc, previousUnit, previousHUnit, previousVUnit
    End If
    If Err.Number <> 0 Then
        feedbackStyle = vbCritical
        feedback = feedback & vbCrLf & "Periksa unit dan pengaturan duplikasi dokumen produksi."
        status = "recovery"
    End If
    If attemptStarted And mFinalizeGroupOpen Then
        Err.Clear
        doc.EndCommandGroup
        If Err.Number = 0 Then mFinalizeGroupOpen = False
    End If
    If validatingGeometry Then
        Err.Clear
        ActivateLayoutDocument draftDoc, "draft"
        If Err.Number <> 0 Then
            feedback = feedback & vbCrLf & "Aktifkan kembali dokumen draft secara manual."
            status = "recovery"
        End If
    End If
    On Error GoTo 0
    If mFinalizeGroupOpen Then
        feedbackStyle = vbCritical
        feedback = feedback & vbCrLf & "CommandGroup belum tertutup. Periksa dokumen dan Undo."
        status = "recovery"
    ElseIf mutationStarted Then
        feedbackStyle = vbCritical
        feedback = feedback & vbCrLf & _
            "Jika hasil berubah sebagian, Undo Auto Align Finalize sebelum mencoba lagi."
        status = "recovery"
    ElseIf errorNumber = AA_ERROR_CANCELLED And status <> "recovery" Then
        feedback = vbNullString
    End If
    AAExperimentWrite mExperimentID, "finalize", status, mDraftLayoutMode, mDraftModelMode, _
        designCount, cutCount, started, groupingMS, 0, errorNumber
End Sub

Friend Function SelectDraftLinks() As String
    Dim selected As ShapeRange, targets As ShapeRange
    If Not LayoutDocumentIsOpen(mDraftDocument) Then Err.Raise vbObjectError + 5394, _
        "AAProcessEngine", "Dokumen draft sudah ditutup."
    If Not ActiveDocument Is mDraftDocument Then Err.Raise vbObjectError + 5394, _
        "AAProcessEngine", "Aktifkan dokumen draft untuk melihat pasangan."
    If mDraftDocument.ActivePage.Index <> mDraftPage.Index Then Err.Raise vbObjectError + 5395, _
        "AAProcessEngine", "Aktifkan halaman draft untuk melihat pasangan."
    Set selected = mDraftDocument.SelectionRange
    If selected.Count <> 1 Then Err.Raise vbObjectError + 5247, _
        "AAProcessEngine", "Pilih satu thumbnail, Cut Line, atau Design standalone di kanvas draft."
    SelectDraftLinks = mDraft.DescribeDraftSelection(mDraftDocument.ActivePage, selected(1), targets)
    If targets.Count = 0 Then Exit Function
    targets.CreateSelection
End Function

Friend Function TryReturnToSettings(ByRef feedback As String) As Boolean
    On Error GoTo DiscardFailed
    feedback = vbNullString
    If Not HasPendingDraft Then Exit Function
    If mFinalizeGroupOpen Then
        feedback = "CommandGroup Finalize belum tertutup. Periksa dokumen sebelum melanjutkan."
        Exit Function
    End If
    CloseOwnedDraft mDraftDocument
    If LayoutDocumentIsOpen(mProductionDocument) Then mProductionDocument.Activate
    ClearDraftState
    TryReturnToSettings = True
    Exit Function

DiscardFailed:
    feedback = "Gagal melepas draft sementara. " & Err.Description
End Function

Private Sub ClearDraftState()
    Set mDraft = Nothing
    Set mDraftReport = Nothing
    Set mDraftDocument = Nothing
    Set mProductionDocument = Nothing
    Set mDraftPlan = Nothing
    Set mDraftSettings = Nothing
End Sub

Private Sub CapturePagePose(ByVal pageItem As Page, ByVal unit As cdrUnit, ByRef pose As AAPagePose)
    pose.Index = pageItem.Index
    pose.WidthMM = Application.ConvertUnits(pageItem.SizeWidth, unit, cdrMillimeter)
    pose.HeightMM = Application.ConvertUnits(pageItem.SizeHeight, unit, cdrMillimeter)
    pose.CenterXMM = Application.ConvertUnits(pageItem.CenterX, unit, cdrMillimeter)
    pose.CenterYMM = Application.ConvertUnits(pageItem.CenterY, unit, cdrMillimeter)
End Sub

Private Function PagePoseMatches(ByVal pageItem As Page, ByVal unit As cdrUnit, _
                                 ByRef pose As AAPagePose) As Boolean
    PagePoseMatches = pageItem.Index = pose.Index And _
        Abs(Application.ConvertUnits(pageItem.SizeWidth, unit, cdrMillimeter) - pose.WidthMM) <= 0.0001 And _
        Abs(Application.ConvertUnits(pageItem.SizeHeight, unit, cdrMillimeter) - pose.HeightMM) <= 0.0001 And _
        Abs(Application.ConvertUnits(pageItem.CenterX, unit, cdrMillimeter) - pose.CenterXMM) <= 0.0001 And _
        Abs(Application.ConvertUnits(pageItem.CenterY, unit, cdrMillimeter) - pose.CenterYMM) <= 0.0001
End Function

Private Function LayoutDocumentIsOpen(ByVal doc As Document) As Boolean
    Dim candidate As Document
    If doc Is Nothing Then Exit Function
    For Each candidate In Application.Documents
        If candidate Is doc Then
            LayoutDocumentIsOpen = True
            Exit Function
        End If
    Next candidate
End Function

Private Sub CloseOwnedDraft(ByVal draftDoc As Document)
    If Not LayoutDocumentIsOpen(draftDoc) Then Exit Sub
    ' Pertahankan dokumen yang sengaja sudah disimpan pengguna.
    If Len(draftDoc.FilePath) <> 0 Then Exit Sub
    AAProgressUnlockDocument draftDoc
    draftDoc.Dirty = False
    draftDoc.Close
End Sub

Private Function FinalizePlanWithCopies(ByRef draftDesigns() As Shape, ByVal draftCopies As Collection, _
                                        ByRef draftMoves As Collection, ByRef survivingCount As Long) As AALayoutPlan
    Dim result As AALayoutPlan, basePlacements As Collection, members As Collection
    Dim placement As AAPlacement, source As AAPlacement, owner As AAPlacement
    Dim remappedMoves As Collection, slotIndex() As Long
    Dim copyInfo As Variant, memberIndex As Variant, movement As Variant
    Dim i As Long, newIndex As Long, copyIndex As Long
    Dim dxMM As Double, dyMM As Double, angle As Double
    Set basePlacements = mDraftPlan.Placements
    survivingCount = basePlacements.Count
    For i = 1 To basePlacements.Count
        AAProgressPulse
        If draftDesigns(i) Is Nothing Then survivingCount = survivingCount - 1
    Next i
    If draftCopies.Count = 0 And survivingCount = basePlacements.Count Then
        Set FinalizePlanWithCopies = mDraftPlan
        Exit Function
    End If

    Set result = New AALayoutPlan
    result.Configure mDraftPlan.LayoutMode
    ReDim slotIndex(1 To basePlacements.Count)
    For i = 1 To basePlacements.Count
        AAProgressPulse
        If Not draftDesigns(i) Is Nothing Then
            result.Add basePlacements(i)
            slotIndex(i) = result.DesignCount
        End If
    Next i
    If survivingCount < basePlacements.Count Then
        Set remappedMoves = New Collection
        For Each movement In draftMoves
            AAProgressPulse
            newIndex = slotIndex(CLng(movement(0)))
            If newIndex > 0 Then
                movement(0) = newIndex
                remappedMoves.Add movement
            End If
        Next movement
        Set draftMoves = remappedMoves
    End If
    For Each copyInfo In draftCopies
        Set members = copyInfo(0)
        dxMM = CDbl(copyInfo(1)): dyMM = CDbl(copyInfo(2)): angle = CDbl(copyInfo(3))
        Set owner = Nothing
        For Each memberIndex In members
            AAProgressPulse
            Set source = basePlacements(CLng(memberIndex))
            Set placement = source.CopyForPlan()
            If angle = 0# Then placement.Translate dxMM, dyMM
            If owner Is Nothing Then
                Set owner = placement
            Else
                placement.SuppressCutLine
                placement.SetCutTemplateOwner owner
            End If
            result.Add placement
            If angle <> 0# Then
                ' Putar salinan setelah penempatan di pose awal miliknya.
                copyIndex = result.DesignCount
                draftMoves.Add Array(copyIndex, False, dxMM, dyMM, angle, owner.AreaIndex, placement.AreaIndex)
                If placement.CutIndex >= 0 And placement.CreatesCutLine Then _
                    draftMoves.Add Array(copyIndex, True, dxMM, dyMM, angle, owner.AreaIndex, placement.AreaIndex)
            End If
        Next memberIndex
    Next copyInfo
    Set FinalizePlanWithCopies = result
End Function

Private Sub ActivateLayoutDocument(ByVal doc As Document, ByVal role As String)
    Dim errorNumber As Long, errorSource As String, errorDescription As String
    If ActiveDocument Is doc Then Exit Sub

    ' Jendela target boleh menerima aktivasi sebelum pemeriksaan dan mutasi.
    On Error GoTo ActivationFailed
    AAProgressUnlockDocument doc
    doc.Activate
    If Not ActiveDocument Is doc Then
        If doc.Windows.Count > 0 Then doc.Windows(1).Activate
    End If
    If AAProgressWaitForDocument(doc) Then
        AAProgressLockDocument doc
        If ActiveDocument Is doc Then Exit Sub
    End If
    Err.Raise vbObjectError + 5394, "AAProcessEngine", _
        "Dokumen " & role & " Auto Align tidak dapat diaktifkan."

ActivationFailed:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    On Error Resume Next
    If LayoutDocumentIsOpen(doc) Then AAProgressLockDocument doc
    On Error GoTo 0
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

Private Sub EnsureLayoutPickTool()
    If Application.ActiveTool <> cdrToolPick Then Application.ActiveTool = cdrToolPick
    If Application.ActiveTool <> cdrToolPick Then Err.Raise vbObjectError + 5332, _
        "AAProcessEngine", "Pick Tool tidak dapat diaktifkan."
End Sub

Private Sub RestoreLayoutUnits(ByVal doc As Document, ByVal unit As cdrUnit, _
                               ByVal horizontalUnit As cdrUnit, ByVal verticalUnit As cdrUnit)
    doc.Rulers.VUnits = verticalUnit
    doc.Rulers.HUnits = horizontalUnit
    doc.Unit = unit
End Sub

Private Sub RestoreCancelledSelection(ByVal doc As Document, ByVal targetPage As Page, _
                                      ByRef ids() As Long, ByVal count As Long)
    Dim restored As New ShapeRange, selected As Shape, i As Long
    If count = 0 Then
        doc.ClearSelection
        Exit Sub
    End If
    For i = 1 To count
        ' Undo dapat mengganti wrapper COM; cari kembali melalui StaticID.
        Set selected = FindSelectionShape(targetPage, ids(i))
        If selected Is Nothing Then Err.Raise vbObjectError + 5391, "AAProcessEngine", _
            "Seleksi awal tidak dapat dipulihkan."
        restored.Add selected
    Next i
    restored.CreateSelection
End Sub

Private Function FindSelectionShape(ByVal parent As Object, ByVal staticID As Long) As Shape
    Dim candidate As Shape, found As Shape
    For Each candidate In parent.Shapes
        If CLng(candidate.StaticID) = staticID Then
            Set FindSelectionShape = candidate
            Exit Function
        End If
        If candidate.Type = cdrGroupShape Then
            Set found = FindSelectionShape(candidate, staticID)
            If Not found Is Nothing Then
                Set FindSelectionShape = found
                Exit Function
            End If
        End If
    Next candidate
End Function

Private Function HasSharedCutReferences(ByRef cutIndexes() As Long, ByVal cutCount As Long) As Boolean
    Dim seen As Object, i As Long, key As String
    If cutCount < 2 Then Exit Function
    Set seen = CreateObject("Scripting.Dictionary")
    For i = 0 To cutCount - 1
        If cutIndexes(i) >= 0 Then
            key = CStr(cutIndexes(i))
            If seen.Exists(key) Then
                HasSharedCutReferences = True
                Exit Function
            End If
            seen.Add key, True
        End If
    Next i
End Function

' Referensi Cut sudah sejajar dengan setiap Design; urutan kelompok mengikuti
' kemunculan pertama dalam daftar, bukan urutan key Dictionary.
Private Function GroupDesignsByCut(ByRef designIndexes() As Long, ByVal designCount As Long, _
                                   ByRef cutIndexes() As Long, ByRef cutOrder As Collection) As Object
    Dim groups As Object, members As Collection, i As Long, key As String
    Set groups = CreateObject("Scripting.Dictionary")
    Set cutOrder = New Collection
    For i = 0 To designCount - 1
        key = CStr(cutIndexes(i))
        If Not groups.Exists(key) Then
            Set members = New Collection
            groups.Add key, members
            cutOrder.Add cutIndexes(i)
        End If
        Set members = groups(key)
        members.Add designIndexes(i)
    Next i
    Set GroupDesignsByCut = groups
End Function

Private Sub RestrictCutGroupRotations(ByRef models() As AAModel, _
                                      ByRef designIndexes() As Long, ByVal designCount As Long, _
                                      ByRef cutIndexes() As Long, ByRef quantities() As Long)
    Dim groups As Object, cutOrder As Collection, members As Collection, key As Variant
    Dim selected() As Long, i As Long
    Set groups = GroupDesignsByCut(designIndexes, designCount, cutIndexes, cutOrder)
    For Each key In cutOrder
        Set members = groups(CStr(key))
        If CLng(key) >= 0 And members.Count > 1 Then
            ReDim selected(0 To members.Count - 1)
            For i = 0 To members.Count - 1
                selected(i) = CLng(members(i + 1))
            Next i
            RestrictSharedCutRotations models, selected, members.Count, quantities
        End If
    Next key
End Sub

Private Function BuildLegacyLayout(ByRef models() As AAModel, _
                                    ByRef designIndexes() As Long, ByVal designCount As Long, _
                                    ByRef cutIndexes() As Long, ByVal cutCount As Long, _
                                    ByRef quantities() As Long, ByVal settings As AASettings, _
                                    ByVal sourceDocument As Document, ByVal layoutMode As Long, _
                                    ByVal planner As AAPlanner, ByRef cutOwner As Long) As AALayoutPlan
    Dim layoutDesigns() As Long, layoutCount As Long, i As Long, result As AALayoutPlan
    ' -1 melambangkan standalone; tidak boleh menjadi template satu Cut bersama.
    If cutCount = 1 Then
        If cutIndexes(0) < 0 Then cutCount = 0
    End If
    ReDim layoutDesigns(0 To designCount - 1)
    layoutCount = designCount: cutOwner = -1
    For i = 0 To designCount - 1
        layoutDesigns(i) = designIndexes(i)
    Next i
    If cutCount = 1 And designCount > 1 Then
        For i = 0 To designCount - 1
            If quantities(designIndexes(i)) <> 0 Then
                layoutDesigns(0) = designIndexes(i): layoutCount = 1
                Exit For
            End If
        Next i
    End If
    If layoutMode = AA_MODE_MEDIUM Then
        Set result = planner.BuildMedium(models, layoutDesigns, layoutCount, cutIndexes, _
            cutCount, quantities, settings, sourceDocument)
    Else
        Set result = planner.BuildMinimum(models, layoutDesigns, layoutCount, cutIndexes, _
            cutCount, quantities, settings, sourceDocument)
    End If
    If cutCount = 1 And designCount > 1 And result.DesignCount > 0 Then _
        Set result = ShareCutLayout(result, models, designIndexes, designCount, quantities, _
            planner, settings, sourceDocument, cutOwner)
    Set BuildLegacyLayout = result
End Function

Private Function BuildLegacyCutGroups(ByRef models() As AAModel, _
                                       ByRef designIndexes() As Long, ByVal designCount As Long, _
                                       ByRef cutIndexes() As Long, ByRef quantities() As Long, _
                                       ByVal settings As AASettings, ByVal sourceDocument As Document, _
                                       ByVal layoutMode As Long, ByVal planner As AAPlanner) As AALayoutPlan
    Dim groups As Object, cutOrder As Collection, members As Collection, key As Variant
    Dim selected() As Long, oneCut(0 To 0) As Long, i As Long, cutOwner As Long, oneCutCount As Long
    Dim result As AALayoutPlan, part As AALayoutPlan
    Set groups = GroupDesignsByCut(designIndexes, designCount, cutIndexes, cutOrder)
    Set result = New AALayoutPlan
    result.Configure layoutMode: result.SetRegularPattern True
    For Each key In cutOrder
        AAProgressPulse
        Set members = groups(CStr(key))
        ReDim selected(0 To members.Count - 1)
        For i = 0 To members.Count - 1
            selected(i) = CLng(members(i + 1))
        Next i
        oneCut(0) = CLng(key)
        oneCutCount = 1
        If oneCut(0) < 0 Then oneCutCount = 0
        AADebugWrite "Pair group", "Cut index=" & CStr(key) & "; Design=" & CStr(members.Count)
        Set part = BuildLegacyLayout(models, selected, members.Count, oneCut, oneCutCount, _
            quantities, settings, sourceDocument, layoutMode, planner, cutOwner)
        AppendQuantityPlan result, part, cutOwner
    Next key
    SuppressDuplicateCutTemplates result
    If Not planner.FinalPlanFits(result, settings, sourceDocument) Then Err.Raise _
        vbObjectError + 5331, "AAProcessEngine", "Kelompok Cut Line tidak memenuhi batas area atau mark."
    Set BuildLegacyCutGroups = result
End Function

Private Function BuildExtendedQuantityGroups(ByVal objects As AAObjectStore, ByRef models() As AAModel, _
                                             ByRef designs() As Long, ByVal designCount As Long, _
                                             ByRef cuts() As Long, ByVal cutCount As Long, _
                                             ByRef quantities() As Long, ByVal settings As AASettings, _
                                             ByVal doc As Document, ByVal layoutMode As Long, _
                                             ByVal planner As AAPlanner) As AALayoutPlan
    Dim flow As AAQuantityFlow, result As AALayoutPlan, part As AALayoutPlan
    Dim selected() As Long, selectedCuts() As Long, count As Long, i As Long
    Dim selectedCutCount As Long, cutOwner As Long, sameCut As Boolean
    Set flow = New AAQuantityFlow
    Set result = flow.Build(objects, models, designs, designCount, cuts, cutCount, _
        settings, doc, layoutMode, planner)
    ' Quantity biasa tanpa modifier tetap memakai workflow/template sebelumnya.
    ReDim selected(0 To designCount - 1): ReDim selectedCuts(0 To designCount - 1)
    For i = 0 To designCount - 1
        If objects.QuantityGroupAt(designs(i)) = 0 And Not objects.HasExtendedQuantityAt(designs(i)) Then
            selected(count) = designs(i)
            If cutCount > 1 Then selectedCuts(count) = cuts(i)
            count = count + 1
        End If
    Next i
    If count > 0 Then
        If cutCount = 1 Then
            selectedCuts(0) = cuts(0): selectedCutCount = 1
        ElseIf cutCount > 1 Then
            selectedCutCount = count: sameCut = True
            For i = 1 To count - 1
                If selectedCuts(i) <> selectedCuts(0) Then sameCut = False
            Next i
            If sameCut Then
                selectedCutCount = 0
                If selectedCuts(0) >= 0 Then selectedCutCount = 1
            End If
        End If
        If HasSharedCutReferences(selectedCuts, selectedCutCount) Then
            Set part = BuildLegacyCutGroups(models, selected, count, selectedCuts, quantities, _
                settings, doc, layoutMode, planner)
            cutOwner = -1
        Else
            Set part = BuildLegacyLayout(models, selected, count, selectedCuts, selectedCutCount, _
                quantities, settings, doc, layoutMode, planner, cutOwner)
        End If
        AppendQuantityPlan result, part, cutOwner
    End If
    ValidateExtendedSourceLimits result, objects.Count
    If cutCount > 0 Then SuppressDuplicateCutTemplates result
    If Not planner.FinalPlanFits(result, settings, doc) Then Err.Raise vbObjectError + 5331, _
        "AAProcessEngine", "Kelompok Quantity tidak memenuhi batas area atau mark."
    Set BuildExtendedQuantityGroups = result
End Function

Private Sub ValidateExtendedSourceLimits(ByVal plan As AALayoutPlan, ByVal entryCount As Long)
    Dim counts() As Long, placed As AAPlacement
    ReDim counts(0 To entryCount - 1)
    For Each placed In plan.Placements
        counts(placed.DesignIndex) = counts(placed.DesignIndex) + 1
        If counts(placed.DesignIndex) > 5000 Then Err.Raise vbObjectError + 5210, _
            "AAProcessEngine", "Satu Design melebihi batas 5000 objek, termasuk filler lintas kelompok."
    Next placed
End Sub

Private Function BuildQuantityGroups(ByVal objects As AAObjectStore, ByRef models() As AAModel, _
                                     ByRef designIndexes() As Long, ByVal designCount As Long, _
                                     ByRef cutIndexes() As Long, ByVal cutCount As Long, _
                                     ByRef quantities() As Long, ByVal settings As AASettings, _
                                     ByVal sourceDocument As Document, ByVal layoutMode As Long, _
                                     ByVal planner As AAPlanner) As AALayoutPlan
    Dim groups As Object, groupNumbers() As Long, keys As Variant
    Dim selectedDesigns() As Long, selectedCuts() As Long
    Dim result As AALayoutPlan, part As AALayoutPlan, balanced As AAQuantityPlanner
    Dim roleIndex As Long, i As Long, j As Long, groupNumber As Long, swap As Long
    Dim selectedCount As Long, selectedCutCount As Long, cutOwner As Long, sameCut As Boolean
    Set groups = CreateObject("Scripting.Dictionary")
    For roleIndex = 0 To designCount - 1
        groupNumber = objects.QuantityGroupAt(designIndexes(roleIndex))
        If groupNumber > 0 Then groups(CStr(groupNumber)) = groupNumber
    Next roleIndex
    keys = groups.Keys
    ReDim groupNumbers(0 To groups.Count - 1)
    For i = 0 To groups.Count - 1
        groupNumbers(i) = CLng(keys(i))
    Next i
    For i = 1 To UBound(groupNumbers)
        j = i
        Do While j > 0
            If groupNumbers(j - 1) <= groupNumbers(j) Then Exit Do
            swap = groupNumbers(j - 1)
            groupNumbers(j - 1) = groupNumbers(j)
            groupNumbers(j) = swap
            j = j - 1
        Loop
    Next i
    Set result = New AALayoutPlan
    result.Configure layoutMode
    result.SetRegularPattern True
    Set balanced = New AAQuantityPlanner
    ' /n diproses menurut nomor; Quantity lama diproses sesudahnya, terpisah.
    For i = 0 To groups.Count
        groupNumber = 0
        If i < groups.Count Then groupNumber = groupNumbers(i)
        ReDim selectedDesigns(0 To designCount - 1)
        ReDim selectedCuts(0 To designCount - 1)
        selectedCount = 0: selectedCutCount = 0
        For roleIndex = 0 To designCount - 1
            If objects.QuantityGroupAt(designIndexes(roleIndex)) = groupNumber Then
                selectedDesigns(selectedCount) = designIndexes(roleIndex)
                If cutCount = designCount And cutCount > 1 Then _
                    selectedCuts(selectedCount) = cutIndexes(roleIndex)
                selectedCount = selectedCount + 1
            End If
        Next roleIndex
        If selectedCount = 0 Then GoTo NextGroup
        If groupNumber > 0 Then
            AAProgressGroup "Kelompok /" & CStr(groupNumber)
        Else
            AAProgressGroup "Quantity biasa"
        End If
        If cutCount = 1 Then
            selectedCuts(0) = cutIndexes(0)
            selectedCutCount = 1
        ElseIf cutCount > 1 Then
            selectedCutCount = selectedCount
            sameCut = True
            For j = 1 To selectedCount - 1
                If selectedCuts(j) <> selectedCuts(0) Then sameCut = False
            Next j
            If sameCut Then
                selectedCutCount = 0
                If selectedCuts(0) >= 0 Then selectedCutCount = 1
            End If
        End If
        If groupNumber > 0 Then
            AADebugWrite "Quantity", "group=/" & CStr(groupNumber) & "; members=" & CStr(selectedCount)
        Else
            AADebugWrite "Quantity", "legacy quantities; members=" & CStr(selectedCount)
        End If
        cutOwner = -1
        If groupNumber > 0 Then
            If AADebugProfiling Then balanced.SetDebugQuotaContext _
                "legacy /" & CStr(groupNumber), result.AreaCount
            Set part = balanced.BuildGroup(models, selectedDesigns, selectedCount, _
                selectedCuts, selectedCutCount, settings, sourceDocument, layoutMode, planner)
            If part.AreaCount <> 1 Then Err.Raise vbObjectError + 5334, "AAProcessEngine", _
                "Kelompok /" & CStr(groupNumber) & " harus menghasilkan tepat satu container."
        Else
            If HasSharedCutReferences(selectedCuts, selectedCutCount) Then
                Set part = BuildLegacyCutGroups(models, selectedDesigns, selectedCount, selectedCuts, _
                    quantities, settings, sourceDocument, layoutMode, planner)
            Else
                Set part = BuildLegacyLayout(models, selectedDesigns, selectedCount, selectedCuts, _
                    selectedCutCount, quantities, settings, sourceDocument, layoutMode, planner, cutOwner)
            End If
        End If
        AppendQuantityPlan result, part, cutOwner
NextGroup:
    Next i
    If cutCount > 0 Then SuppressDuplicateCutTemplates result
    If Not planner.FinalPlanFits(result, settings, sourceDocument) Then Err.Raise _
        vbObjectError + 5331, "AAProcessEngine", "Kelompok Quantity tidak memenuhi batas area atau mark."
    Set BuildQuantityGroups = result
End Function

Private Sub AppendQuantityPlan(ByVal result As AALayoutPlan, ByVal part As AALayoutPlan, _
                               ByVal cutOwner As Long)
    Dim placed As AAPlacement, areaBase As Long
    If part.DesignCount = 0 Then Exit Sub
    areaBase = result.AreaCount
    result.SetRegularPattern result.HasRegularPattern And part.HasRegularPattern
    For Each placed In part.Placements
        placed.SetAreaIndex areaBase + placed.AreaIndex
        ' Cut template Quantity lama hanya dicetak pada Design pemiliknya.
        If cutOwner >= 0 And placed.DesignIndex <> cutOwner Then placed.SuppressCutLine
        result.Add placed
    Next placed
End Sub

Private Sub SuppressDuplicateCutTemplates(ByVal plan As AALayoutPlan)
    Dim templates As Collection, slots As Object, reference As Object
    Dim copies As Collection
    Dim placed As AAPlacement, key As String, areaIndex As Long, i As Long
    Dim duplicate As Boolean
    Set templates = New Collection
    For areaIndex = 0 To plan.AreaCount - 1
        Set slots = CreateObject("Scripting.Dictionary")
        For Each placed In plan.Placements
            If placed.AreaIndex = areaIndex And placed.CutIndex >= 0 And placed.CreatesCutLine Then
                ' Susunan dibandingkan tanpa urutan Design; jangan menyamakan
                ' layout yang hanya punya jumlah sama atau posisi yang mendekati.
                key = CStr(placed.CutIndex) & "|" & Format$(placed.CutLeft, "0.000000000") & _
                    "|" & Format$(placed.CutTop, "0.000000000")
                If Not slots.Exists(key) Then
                    Set copies = New Collection
                    slots.Add key, copies
                End If
                Set copies = slots(key)
                copies.Add placed
            End If
        Next placed
        If slots.Count > 0 Then
            duplicate = False
            For i = 1 To templates.Count
                Set reference = templates(i)
                If MatchCutSlots(slots, reference) Then
                    duplicate = True
                    Exit For
                End If
            Next i
            If duplicate Then
                For Each placed In plan.Placements
                    If placed.AreaIndex = areaIndex Then placed.SuppressCutLine
                Next placed
                AADebugWrite "Cut", "area=" & CStr(areaIndex) & "; reused template=" & CStr(i)
            Else
                templates.Add slots
                AADebugWrite "Cut", "area=" & CStr(areaIndex) & "; new template=" & CStr(templates.Count)
            End If
        End If
    Next areaIndex
End Sub

Private Function MatchCutSlots(ByVal first As Object, ByVal second As Object) As Boolean
    Dim key As Variant
    Dim a As Collection, b As Collection, matched() As Boolean
    Dim i As Long, j As Long, found As Boolean
    Dim firstPlacement As AAPlacement, secondPlacement As AAPlacement
    Dim matchedSlots As Collection, matchedOwners As Collection
    If first.Count <> second.Count Then Exit Function
    Set matchedSlots = New Collection
    Set matchedOwners = New Collection
    For Each key In first.Keys
        If Not second.Exists(key) Then Exit Function
        Set a = first(key): Set b = second(key)
        If a.Count <> b.Count Then Exit Function
        ReDim matched(1 To b.Count)
        For i = 1 To a.Count
            Set firstPlacement = a(i)
            found = False
            For j = 1 To b.Count
                If Not matched(j) Then
                    Set secondPlacement = b(j)
                    ' Rotasi berbeda masih bisa identik pada bentuk simetris.
                    found = (firstPlacement.RotationDelta = secondPlacement.RotationDelta)
                    If Not found Then found = firstPlacement.CollisionFootprint.SameGeometry( _
                        secondPlacement.CollisionFootprint)
                    If found Then
                        matched(j) = True
                        matchedSlots.Add firstPlacement
                        matchedOwners.Add secondPlacement
                        found = True
                        Exit For
                    End If
                End If
            Next j
            If Not found Then Exit Function
        Next i
    Next key
    ' Simpan pemetaan hanya setelah template cocok sepenuhnya.
    For i = 1 To matchedSlots.Count
        Set firstPlacement = matchedSlots(i)
        Set secondPlacement = matchedOwners(i)
        firstPlacement.SetCutTemplateOwner secondPlacement
    Next i
    MatchCutSlots = True
End Function

Private Function ShareCutLayout(ByVal sourcePlan As AALayoutPlan, _
                                ByRef models() As AAModel, _
                                ByRef designIndexes() As Long, _
                                ByVal designCount As Long, _
                                ByRef quantities() As Long, _
                                ByVal planner As AAPlanner, _
                                ByVal settings As AASettings, _
                                ByVal sourceDocument As Document, _
                                ByRef cutOwnerIndex As Long) As AALayoutPlan
    Dim template As Collection
    Dim result As AALayoutPlan
    Dim placed As AAPlacement
    Dim copiedPlacement As AAPlacement
    Dim activeCount As Long, firstIndex As Long
    Dim firstArea As Long, areaSpan As Long
    Dim roleIndex As Long, areaIndex As Long, sourceOrdinal As Long

    Set ShareCutLayout = sourcePlan
    firstIndex = -1
    For roleIndex = 0 To designCount - 1
        If quantities(designIndexes(roleIndex)) <> 0 Then
            activeCount = activeCount + 1
            If firstIndex < 0 Then firstIndex = designIndexes(roleIndex)
        End If
    Next roleIndex
    If activeCount < 2 Then Exit Function

    Set template = sourcePlan.Placements
    firstArea = sourcePlan.AreaCount
    For Each placed In template
        If placed.DesignIndex <> firstIndex Then Err.Raise vbObjectError + 5330, _
            "AAProcessEngine", "Susunan Cut Line bersama memiliki Design acuan yang berbeda."
        If placed.AreaIndex < firstArea Then firstArea = placed.AreaIndex
    Next placed
    If template.Count = 0 Then Err.Raise vbObjectError + 5330, _
        "AAProcessEngine", "Design pertama tidak memiliki susunan untuk Cut Line bersama."
    areaSpan = sourcePlan.AreaCount - firstArea

    Set result = New AALayoutPlan
    result.Configure sourcePlan.LayoutMode
    result.SetRegularPattern sourcePlan.HasRegularPattern
    For roleIndex = 0 To designCount - 1
        If quantities(designIndexes(roleIndex)) <> 0 Then
            For Each placed In template
                If sourceOrdinal = 0 Then
                    result.Add placed
                Else
                    areaIndex = sourceOrdinal * areaSpan + placed.AreaIndex - firstArea
                    Set copiedPlacement = CopySharedCutPlacement(placed, models(designIndexes(roleIndex)), _
                        designIndexes(roleIndex), areaIndex)
                    copiedPlacement.SetCutTemplateOwner placed
                    result.Add copiedPlacement
                End If
            Next placed
            sourceOrdinal = sourceOrdinal + 1
        End If
    Next roleIndex
    If Not planner.FinalPlanFits(result, settings, sourceDocument) Then Err.Raise _
        vbObjectError + 5331, "AAProcessEngine", _
        "Design tidak dapat memakai susunan Cut Line bersama pada batas area dan mark."
    cutOwnerIndex = firstIndex
    Set ShareCutLayout = result
End Function

Private Function CopySharedCutPlacement(ByVal source As AAPlacement, _
                                        ByVal model As AAModel, _
                                        ByVal designIndex As Long, _
                                        ByVal areaIndex As Long) As AAPlacement
    Dim orientation As AARotationVariant
    Dim leftX As Double, topY As Double
    Dim result As AAPlacement

    If source.UsesCenter Then
        Set orientation = model.RotationVariant(source.RotationDelta)
        leftX = source.CutLeft - orientation.InsetX
        topY = source.CutTop + orientation.InsetY
        Set result = orientation.MakePlacement(designIndex, _
            source.CutIndex, areaIndex, leftX, topY, source.GapH, source.GapV)
    Else
        leftX = source.CutLeft - (model.DesignWidth - model.CutWidth) / 2#
        topY = source.CutTop + (model.DesignHeight - model.CutHeight) / 2#
        Set result = model.MakePlacement(designIndex, _
            source.CutIndex, areaIndex, leftX, topY)
    End If
    result.SetCollisionFootprint source.CollisionFootprint
    result.SetContourData source.Contour, source.GapH, source.GapV, source.UsesContourGap
    result.SetContourPose source.ContourDeltaX, source.ContourDeltaY
    result.SetContourGeometry source.ContourGeometry
    result.SetMarkAreaAllowance source.UsesMarkAreaAllowance
    Set CopySharedCutPlacement = result
End Function

' Seluruh pemakai Cut Line bersama memakai irisan sudut yang sama pada run ini.
' Pilihan asli di ObjectStore tetap; Quantity 0 tidak membatasi Design aktif.
Private Sub RestrictSharedCutRotations(ByRef models() As AAModel, ByRef indexes() As Long, _
                                       ByVal count As Long, ByRef quantities() As Long)
    Dim i As Long, mask As Long
    mask = 255
    For i = 0 To count - 1
        If quantities(indexes(i)) <> 0 Then mask = mask And models(indexes(i)).RotationMask
    Next i
    If mask = 0 Then Err.Raise vbObjectError + 5423, "AAProcessEngine", _
        "Design yang memakai satu Cut Line bersama tidak memiliki sudut rotasi yang sama. " & _
        "Pilih batas rotasi yang kompatibel pada daftar Objects."
    For i = 0 To count - 1
        If quantities(indexes(i)) <> 0 Then models(indexes(i)).SetAllowedRotations mask
    Next i
    AADebugWrite "Rotation", "Cut Line bersama; effective mask=" & CStr(mask)
End Sub

Private Sub ValidatePlanRotations(ByVal plan As AALayoutPlan, ByRef models() As AAModel)
    Dim placed As AAPlacement
    For Each placed In plan.Placements
        AAProgressPulse
        If Not models(placed.DesignIndex).AllowsRotation(placed.RotationDelta) Then _
            Err.Raise vbObjectError + 5422, "AAProcessEngine", _
                "Rencana melanggar batas rotasi Design; susunan tidak diterapkan."
    Next placed
End Sub

Private Function FindTopLevelShape(ByVal targetPage As Page, _
                                   ByVal staticID As Long) As Shape
    Dim pageShape As Shape
    For Each pageShape In targetPage.Shapes
        If CLng(pageShape.StaticID) = staticID Then
            Set FindTopLevelShape = pageShape
            Exit Function
        End If
    Next pageShape
End Function
