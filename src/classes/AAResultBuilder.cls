Option Explicit

Private Const AA_STRICT_POSE_TOLERANCE_MM As Double = 0.0001
' CorelDRAW dapat membaca bounding box proxy sedikit berbeda setelah Process selesai.
Private Const AA_DRAFT_POSE_TOLERANCE_MM As Double = 0.0005
Private Const AA_DRAFT_ANGLE_TOLERANCE As Double = 0.000001
Private Const AA_DRAFT_LINEAR_TOLERANCE As Double = 0.000001
Private Const AA_DRAFT_RADIANS_PER_DEGREE As Double = 0.0174532925199433
Private Const AA_DRAFT_ORIGIN_FIELD As String = "AADraftOrigin"
Private Const AA_DRAFT_REFERENCE_LAYER As String = "AA Draft Design Reference"
Private Const AA_DRAFT_INSPECT_DETAIL_LIMIT As Long = 10

Private Type AADraftMember
    Present As Boolean
    DraftReference As Boolean
    StaticID As Long
    LayerIndex As Long
    LayerName As String
    AreaIndex As Long
    EntryIndex As Long
    LeftMM As Double
    TopMM As Double
    WidthMM As Double
    HeightMM As Double
    Angle As Double
    Matrix11 As Double
    Matrix12 As Double
    Matrix21 As Double
    Matrix22 As Double
End Type

Private Type AADraftCutSlot
    SourceIndex As Long
    PhysicalOwner As Long
    LeftInAreaMM As Double
    TopInAreaMM As Double
    Angle As Double
End Type

' Indeks Design dalam draft menjadi PairID jika slot Cut terdaftar.
Private mDesigns() As AADraftMember, mCuts() As AADraftMember
Private mUndoSources() As AADraftMember
Private mCutSlots() As AADraftCutSlot
Private mCount As Long, mCutCount As Long
Private mDraftOriginPrefix As String
Private mCatalogue As AADraftCatalog
Private mOutlines() As AADraftOutline

Friend Property Get DesignCount() As Long
    DesignCount = mCount
End Property

Friend Property Get CutCount() As Long
    CutCount = mCutCount
End Property

Friend Sub CaptureUndoSources(ByRef sourceShapes() As Shape)
    Dim index As Long
    ReDim mUndoSources(LBound(sourceShapes) To UBound(sourceShapes))
    For index = LBound(sourceShapes) To UBound(sourceShapes)
        CaptureMember mUndoSources(index), 0, index, sourceShapes(index)
    Next index
End Sub

Friend Sub BuildDraftSources(ByVal objects As AAObjectStore, ByRef sourceShapes() As Shape, _
                             ByVal sourceDoc As Document, _
                             ByVal draftWidth As Double, ByVal draftHeight As Double, _
                             ByRef draftDoc As Document, ByRef proxies() As Shape)
    Dim outlines() As Curve, pageItem As Page
    Dim designLayer As Layer, referenceLayer As Layer, cutLayer As Layer
    Dim targetLayer As Layer, proxy As Shape, i As Long, count As Long

    count = objects.Count
    ReDim outlines(0 To count - 1)
    ReDim proxies(0 To count - 1)
    For i = 0 To count - 1
        AAProgressPulse
        Set outlines(i) = DraftOutline(sourceShapes(i))
    Next i
    Set mCatalogue = New AADraftCatalog
    mCatalogue.Capture sourceDoc, objects, sourceShapes
    Set draftDoc = Application.CreateDocument
    AAProgressLockDocument draftDoc
    draftDoc.Unit = cdrMillimeter
    draftDoc.ApplyToDuplicate = False
    Set pageItem = draftDoc.ActivePage
    pageItem.SetSize draftWidth, draftHeight
    pageItem.Name = "Auto Align Draft"
    Set designLayer = pageItem.CreateLayer("AA Draft Design")
    Set referenceLayer = pageItem.CreateLayer(AA_DRAFT_REFERENCE_LAYER)
    Set cutLayer = pageItem.CreateLayer("AA Draft Cut Line")
    ReDim mOutlines(0 To count - 1)
    AAProgressStage "Menyiapkan lembar kerja draft"
    For i = 0 To count - 1
        AAProgressStep i, count
        Set targetLayer = designLayer
        If objects.RoleAt(i) = AA_ROLE_CUT_LINE Then
            Set targetLayer = cutLayer
        ElseIf objects.CutPartnerIDAt(i) <> 0 Then
            Set targetLayer = referenceLayer
        End If
        With mUndoSources(i)
            If outlines(i) Is Nothing Then
                Set proxy = targetLayer.CreateRectangle2(.LeftMM, .TopMM - .HeightMM, _
                                                         .WidthMM, .HeightMM)
            Else
                outlines(i).BindToDocument draftDoc
                Set proxy = targetLayer.CreateCurve(outlines(i))
            End If
        End With
        proxy.Fill.ApplyNoFill
        proxy.Outline.Width = 0.15
        If targetLayer Is cutLayer Then
            proxy.Outline.Color.RGBAssign 200, 35, 38
        Else
            proxy.Outline.Color.RGBAssign 40, 86, 153
        End If
        Set mOutlines(i) = New AADraftOutline
        mOutlines(i).Capture proxy
        Set proxies(i) = proxy
    Next i
    AAProgressStep count, count
End Sub

Friend Sub PlaceDraftCatalogue(ByVal draftDoc As Document, ByVal settings As AASettings)
    mCatalogue.Place draftDoc, settings
End Sub

Private Function DraftOutline(ByVal source As Shape) As Curve
    Dim display As Curve
    ' Bitmap dan group tanpa DisplayCurve ditampilkan sebagai bounds.
    On Error Resume Next
    Set display = source.DisplayCurve
    If Not display Is Nothing Then Set DraftOutline = display.GetCopy
    On Error GoTo 0
End Function

Friend Function DescribeDraftSelection(ByVal draftPage As Page, ByVal selected As Shape, _
                                       ByRef targets As ShapeRange) As String
    Dim onPage As Shape, design As Shape, selectedThumbnails As Object
    Dim selectedID As Long, origin As String, ownerIndex As Long, entryIndex As Long
    Dim i As Long, matches As Long, unresolved As Long, isCopy As Boolean
    Dim header As String, detail As String, row As String
    Set targets = New ShapeRange
    selectedID = selected.StaticID
    Set onPage = draftPage.FindShape(StaticID:=selectedID, Recursive:=False)
    If onPage Is Nothing Then Err.Raise vbObjectError + 5247, _
        "AAResultBuilder", "Pilih satu thumbnail, Cut Line, atau Design standalone pada halaman draft."
    entryIndex = CatalogueEntryForID(selectedID)
    If entryIndex >= 0 Then
        CollectSourceTargets draftPage, entryIndex, targets
        If targets.Count = 0 Then DescribeDraftSelection = "Design ini belum memiliki pasangan atau hasil yang dapat dipilih di draft."
        Exit Function
    End If
    Set selectedThumbnails = CreateObject("Scripting.Dictionary")
    origin = DraftOrigin(onPage)
    For i = 1 To mCount
        If mCuts(i).Present Then
            If selectedID = mCuts(i).StaticID Or origin = mDraftOriginPrefix & CStr(mCuts(i).StaticID) Then
                ownerIndex = i
                Exit For
            End If
        ElseIf mCutSlots(i).SourceIndex < 0 Then
            If selectedID = mDesigns(i).StaticID Or origin = mDraftOriginPrefix & CStr(mDesigns(i).StaticID) Then
                AddCatalogueTarget draftPage, mDesigns(i).EntryIndex, targets, selectedThumbnails
                DescribeDraftSelection = "Design standalone /" & CStr(selectedID) & _
                    " berasal dari Design /" & CStr(mUndoSources(mDesigns(i).EntryIndex).StaticID) & _
                    " di area " & CStr(mDesigns(i).AreaIndex + 1) & "."
                Exit Function
            End If
        End If
    Next i
    If ownerIndex = 0 Then Err.Raise vbObjectError + 5247, _
        "AAResultBuilder", "Pilih satu thumbnail, Cut Line, atau Design standalone yang dikenali di draft."

    isCopy = (selectedID <> mCuts(ownerIndex).StaticID)
    header = "Cut draft /" & CStr(selectedID) & " dari sumber Cut /" & _
        CStr(mUndoSources(mCuts(ownerIndex).EntryIndex).StaticID)
    If isCopy Then header = header & vbCrLf & "Salinan dari Cut draft /" & CStr(mCuts(ownerIndex).StaticID)
    For i = 1 To mCount
        If mCutSlots(i).PhysicalOwner = ownerIndex Then
            matches = matches + 1
            AddCatalogueTarget draftPage, mDesigns(i).EntryIndex, targets, selectedThumbnails
            row = "Area " & CStr(mDesigns(i).AreaIndex + 1) & _
                " - Design sumber /" & CStr(mUndoSources(mDesigns(i).EntryIndex).StaticID)
            Set design = draftPage.FindShape(StaticID:=mDesigns(i).StaticID, Recursive:=False)
            If design Is Nothing Then
                row = row & " (referensi hilang)"
            ElseIf Not isCopy Then
                row = row & ", draft /" & CStr(mDesigns(i).StaticID)
            End If
            If matches <= AA_DRAFT_INSPECT_DETAIL_LIMIT Then detail = detail & vbCrLf & row
        ElseIf mCutSlots(i).PhysicalOwner = 0 And mCutSlots(i).SourceIndex = mCuts(ownerIndex).EntryIndex Then
            unresolved = unresolved + 1
        End If
    Next i
    If isCopy Then
        If unresolved > 0 Then
            header = header & vbCrLf & "Relasi salinan belum lengkap untuk Finalize."
        Else
            header = header & vbCrLf & CStr(matches) & " Design akan dibuat saat Finalize."
        End If
    Else
        header = header & vbCrLf & CStr(matches) & " Design terhubung."
    End If
    If matches > AA_DRAFT_INSPECT_DETAIL_LIMIT Then _
        detail = detail & vbCrLf & "+ " & CStr(matches - AA_DRAFT_INSPECT_DETAIL_LIMIT) & " Design lainnya."
    If unresolved > 0 Then detail = detail & vbCrLf & _
        CStr(unresolved) & " relasi lain dari sumber Cut ini belum terpetakan."
    DescribeDraftSelection = header & vbCrLf & detail
End Function

Private Function CatalogueEntryForID(ByVal id As Long) As Long
    CatalogueEntryForID = -1
    If Not mCatalogue Is Nothing Then CatalogueEntryForID = mCatalogue.EntryForThumbnail(id)
End Function

Private Sub AddCatalogueTarget(ByVal draftPage As Page, ByVal entryIndex As Long, _
                                ByVal targets As ShapeRange, ByVal selectedEntries As Object)
    Dim thumbnail As Shape
    If mCatalogue Is Nothing Then Exit Sub
    If selectedEntries.Exists(entryIndex) Then Exit Sub
    selectedEntries.Add entryIndex, True
    Set thumbnail = mCatalogue.ThumbnailForEntry(draftPage, entryIndex)
    If Not thumbnail Is Nothing Then
        If thumbnail.Selectable Then targets.Add thumbnail
    End If
End Sub

Private Sub CollectSourceTargets(ByVal draftPage As Page, ByVal entryIndex As Long, ByVal targets As ShapeRange)
    Dim origins As Object, placed As Shape, original As Shape
    Dim i As Long, ownerIndex As Long, id As Long, key As String
    Dim originInfo As Variant
    Set origins = CreateObject("Scripting.Dictionary")
    For i = 1 To mCount
        If mDesigns(i).EntryIndex = entryIndex Then
            id = 0
            ownerIndex = mCutSlots(i).PhysicalOwner
            If mCutSlots(i).SourceIndex < 0 Then
                id = mDesigns(i).StaticID
            Else
                If ownerIndex > 0 Then id = mCuts(ownerIndex).StaticID
            End If
            If id <> 0 Then origins(mDraftOriginPrefix & CStr(id)) = Array(id, ownerIndex > 0)
        End If
    Next i
    If origins.Count = 0 Then Exit Sub
    For Each placed In draftPage.Shapes
        id = placed.StaticID
        If CatalogueEntryForID(id) < 0 And placed.Selectable Then
            key = mDraftOriginPrefix & CStr(id)
            If origins.Exists(key) Then
                targets.Add placed
            Else
                key = DraftOrigin(placed)
                If origins.Exists(key) Then
                    originInfo = origins(key)
                    If CBool(originInfo(1)) Then
                        targets.Add placed
                    Else
                        Set original = draftPage.FindShape(StaticID:=CLng(originInfo(0)), Recursive:=False)
                        If Not original Is Nothing Then targets.Add placed
                    End If
                End If
            End If
        End If
    Next placed
End Sub

Friend Sub ResolveProductionSources(ByVal targetPage As Page, ByVal unit As cdrUnit, _
                                    ByRef sources() As Shape)
    Dim byID As Object, placed As Shape, i As Long
    Set byID = CreateObject("Scripting.Dictionary")
    For Each placed In targetPage.Shapes
        AAProgressPulse
        byID.Add CLng(placed.StaticID), placed
    Next placed
    ReDim sources(LBound(mUndoSources) To UBound(mUndoSources))
    For i = LBound(mUndoSources) To UBound(mUndoSources)
        AAProgressPulse
        Set sources(i) = ResolveMember(mUndoSources(i), byID, unit, AA_STRICT_POSE_TOLERANCE_MM)
    Next i
End Sub

Friend Function PlaceDraft(ByVal plan As AALayoutPlan, ByRef sourceShapes() As Shape, _
                           ByVal entryCount As Long, ByVal settings As AASettings, _
                           ByVal pageCenterX As Double, ByVal pageCenterY As Double, _
                           ByVal sharedCutOwnerIndex As Long, _
                           ByVal productionReport As AAProductionReport, _
                           ByVal draftDoc As Document) As ShapeRange
    Dim placements As Collection, placement As AAPlacement
    Dim design As Shape, cut As Shape, result As ShapeRange
    Dim originField As DataField, referenceLayer As Layer
    Dim used() As Boolean, originalAngles() As Double
    Dim i As Long

    Set placements = plan.Placements
    mCount = placements.Count
    ReDim mDesigns(1 To mCount)
    ReDim mCuts(1 To mCount)
    ReDim mCutSlots(1 To mCount)
    Set result = New ShapeRange
    If Not draftDoc Is Nothing Then
        Set originField = draftDoc.DataFields.Add(AA_DRAFT_ORIGIN_FIELD)
        mDraftOriginPrefix = CStr(ObjPtr(draftDoc)) & "/" & Format$(Now, "yyyymmddhhnnss") & "/"
    End If
    ReDim used(0 To entryCount - 1)
    ReDim originalAngles(0 To entryCount - 1)
    For i = 0 To entryCount - 1
        originalAngles(i) = sourceShapes(i).RotationAngle
    Next i

    AAProgressStage "Membuat objek", "Design dan Cut Line", 0, placements.Count
    For i = 1 To placements.Count
        AAProgressStep i - 1, placements.Count
        Set placement = placements(i)
        Set design = TakeShape(sourceShapes(placement.DesignIndex), _
            used(placement.DesignIndex))
        OrientAndPlace design, placement, False, originalAngles(placement.DesignIndex), _
            settings, pageCenterX, pageCenterY
        CaptureMember mDesigns(i), placement.AreaIndex, placement.DesignIndex, design
        mDesigns(i).DraftReference = (Not draftDoc Is Nothing And _
            mDesigns(i).LayerName = AA_DRAFT_REFERENCE_LAYER)
        If placement.CutIndex < 0 And Not originField Is Nothing Then
            TagDraftOrigin design, originField
            CaptureDraftLinear design, mDesigns(i)
        End If
        If mDesigns(i).DraftReference Then
            If referenceLayer Is Nothing Then Set referenceLayer = design.Layer
        Else
            result.Add design
        End If

        If placement.CutIndex >= 0 And placement.CreatesCutLine And _
           (sharedCutOwnerIndex < 0 Or placement.DesignIndex = sharedCutOwnerIndex) Then
            Set cut = TakeShape(sourceShapes(placement.CutIndex), _
                used(placement.CutIndex))
            OrientAndPlace cut, placement, True, originalAngles(placement.CutIndex), _
                settings, pageCenterX, pageCenterY
            CaptureMember mCuts(i), placement.AreaIndex, placement.CutIndex, cut
            If Not originField Is Nothing Then
                TagDraftOrigin cut, originField
                CaptureDraftLinear cut, mCuts(i)
            End If
            result.Add cut
            mCutCount = mCutCount + 1
        End If
        With mCutSlots(i)
            .SourceIndex = placement.CutIndex
            If .SourceIndex >= 0 Then
                .LeftInAreaMM = placement.CutLeft
                .TopInAreaMM = placement.CutTop
                .Angle = originalAngles(.SourceIndex)
                If placement.UsesCenter Then .Angle = .Angle + placement.RotationDelta
            End If
        End With
        If Not productionReport Is Nothing Then productionReport.RecordCreated placement, mCuts(i).Present
    Next i

    AAProgressStep placements.Count, placements.Count
    BindDraftCutSlots placements
    If Not draftDoc Is Nothing Then
        ' Sisakan hanya kontur yang benar-benar dipakai oleh rencana draft.
        For i = 0 To entryCount - 1
            AAProgressPulse
            If Not used(i) Then sourceShapes(i).Delete
        Next i
        If Not referenceLayer Is Nothing Then referenceLayer.Editable = False
    End If
    Set PlaceDraft = result
End Function

Private Sub TagDraftOrigin(ByVal placed As Shape, ByVal originField As DataField)
    Dim origin As DataItem
    ' PlaceDraft juga bisa menggandakan proxy yang sudah memiliki field ini.
    Set origin = placed.ObjectData.Add(originField)
    origin.Value = mDraftOriginPrefix & CStr(placed.StaticID)
End Sub

Private Sub CaptureDraftLinear(ByVal placed As Shape, ByRef member As AADraftMember)
    Dim unusedX As Double, unusedY As Double
    placed.GetMatrix member.Matrix11, member.Matrix12, member.Matrix21, member.Matrix22, unusedX, unusedY
End Sub

Private Sub BindDraftCutSlots(ByVal placements As Collection)
    Dim physicalSlots As Object, key As String, placed As AAPlacement
    Dim i As Long, ownerIndex As Long
    Dim standaloneCount As Long, directCount As Long, sharedCount As Long, unresolvedCount As Long

    Set physicalSlots = CreateObject("Scripting.Dictionary")
    For i = 1 To mCount
        AAProgressPulse
        If mCuts(i).Present Then
            Set placed = placements(i)
            ' Pointer hanya menjadi key lokal selama collection masih hidup.
            key = CStr(ObjPtr(placed))
            If physicalSlots.Exists(key) Then
                physicalSlots(key) = 0
            Else
                physicalSlots.Add key, i
            End If
        End If
    Next i

    For i = 1 To mCount
        AAProgressPulse
        If mCutSlots(i).SourceIndex < 0 Then
            standaloneCount = standaloneCount + 1
        Else
            If mCuts(i).Present Then
                ownerIndex = i
                directCount = directCount + 1
            Else
                Set placed = placements(i)
                ownerIndex = FindPhysicalCutOwner(placed, physicalSlots)
                If ownerIndex > 0 Then
                    sharedCount = sharedCount + 1
                Else
                    unresolvedCount = unresolvedCount + 1
                End If
            End If
            mCutSlots(i).PhysicalOwner = ownerIndex
            If AADebugDetailsEnabled Then TraceDraftCutSlot i
        End If
    Next i
    If AADebugEnabled Then AADebugWrite "Draft links", "standalone=" & CStr(standaloneCount) & _
        "; direct=" & CStr(directCount) & "; shared=" & CStr(sharedCount) & "; unresolved=" & CStr(unresolvedCount)
End Sub

Private Function FindPhysicalCutOwner(ByVal placed As AAPlacement, ByVal physicalSlots As Object) As Long
    Dim owner As AAPlacement, sourceIndex As Long, key As String
    sourceIndex = placed.CutIndex
    Set owner = placed.CutTemplateOwner
    Do While Not owner Is Nothing
        ' Referensi acuan selalu menuju area lebih awal dalam susunan akhir.
        If owner.CutIndex <> sourceIndex Or owner.AreaIndex >= placed.AreaIndex Then Exit Function
        key = CStr(ObjPtr(owner))
        If physicalSlots.Exists(key) Then
            FindPhysicalCutOwner = CLng(physicalSlots(key))
            Exit Function
        End If
        Set placed = owner
        Set owner = placed.CutTemplateOwner
    Loop
End Function

Private Sub TraceDraftCutSlot(ByVal pairID As Long)
    Dim ownerIndex As Long, cutID As String, ownerArea As String
    ownerIndex = mCutSlots(pairID).PhysicalOwner
    cutID = "unresolved": ownerArea = "-"
    If ownerIndex > 0 Then
        cutID = CStr(mCuts(ownerIndex).StaticID)
        ownerArea = CStr(mCuts(ownerIndex).AreaIndex + 1)
    End If
    With mCutSlots(pairID)
        AADebugWrite "Draft link", "PairID=" & CStr(pairID) & _
            "; Design=" & CStr(mDesigns(pairID).StaticID) & _
            "; area=" & CStr(mDesigns(pairID).AreaIndex + 1) & _
            "; cut-source-index=" & CStr(.SourceIndex) & "; Cut=" & cutID & _
            "; cut-area=" & ownerArea & "; planned X/Y=" & _
            CStr(.LeftInAreaMM) & "/" & CStr(.TopInAreaMM) & "; angle=" & CStr(.Angle)
    End With
End Sub

Private Sub CaptureMember(ByRef member As AADraftMember, ByVal areaIndex As Long, _
                          ByVal entryIndex As Long, ByVal placed As Shape)
    member.Present = True
    member.StaticID = placed.StaticID
    member.LayerIndex = placed.Layer.Index
    member.LayerName = placed.Layer.Name
    member.AreaIndex = areaIndex
    member.EntryIndex = entryIndex
    ' Process sudah memakai mm saat instance dibuat.
    member.LeftMM = placed.LeftX
    member.TopMM = placed.TopY
    member.WidthMM = placed.SizeWidth
    member.HeightMM = placed.SizeHeight
    member.Angle = placed.RotationAngle
End Sub

Friend Sub ResolveDraft(ByVal targetPage As Page, ByVal unit As cdrUnit, _
                        ByRef designs() As Shape, ByRef cuts() As Shape, _
                        ByRef draftMoves As Collection, ByVal draftCopies As Collection, _
                        ByVal draftDoc As Document)
    Dim byID As Object, unresolvedSources As Object, cutTransforms As Object, placed As Shape
    Dim transform As Variant
    Dim i As Long, ownerIndex As Long, sourceIndex As Long, missingCutCount As Long
    Dim dxMM As Double, dyMM As Double, angle As Double, poseToleranceMM As Double
    poseToleranceMM = AA_STRICT_POSE_TOLERANCE_MM
    If Not draftDoc Is Nothing Then poseToleranceMM = AA_DRAFT_POSE_TOLERANCE_MM
    Set byID = CreateObject("Scripting.Dictionary")
    Set unresolvedSources = CreateObject("Scripting.Dictionary")
    Set cutTransforms = CreateObject("Scripting.Dictionary")
    Set draftMoves = New Collection
    ReDim designs(1 To mCount)
    ReDim cuts(1 To mCount)
    For Each placed In targetPage.Shapes
        AAProgressPulse
        If CatalogueEntryForID(CLng(placed.StaticID)) < 0 Then byID.Add CLng(placed.StaticID), placed
    Next placed

    ' Tahan edit Cut dari sumber yang masih memiliki relasi tanpa pemilik fisik.
    For i = 1 To mCount
        AAProgressPulse
        sourceIndex = mCutSlots(i).SourceIndex
        If sourceIndex >= 0 Then
            ownerIndex = mCutSlots(i).PhysicalOwner
            If ownerIndex = 0 Then
                unresolvedSources(sourceIndex) = True
            ElseIf Not mCuts(ownerIndex).Present Then
                Err.Raise vbObjectError + 5246, _
                    "AAResultBuilder", "Cut fisik untuk relasi draft /" & CStr(i) & " tidak ditemukan."
            End If
        End If
    Next i

    For i = 1 To mCount
        AAProgressPulse
        If mCuts(i).Present Then
            sourceIndex = mCutSlots(i).SourceIndex
            If unresolvedSources.Exists(sourceIndex) Then
                Set cuts(i) = ResolveMember(mCuts(i), byID, unit, poseToleranceMM)
            ElseIf Not draftDoc Is Nothing And Not byID.Exists(mCuts(i).StaticID) Then
                RejectMovedDraftCut targetPage, draftDoc, mCuts(i).StaticID
                missingCutCount = missingCutCount + 1
            Else
                Set cuts(i) = ResolveEditedMember(mCuts(i), byID, unit, draftDoc, poseToleranceMM, dxMM, dyMM, angle)
                If dxMM <> 0# Or dyMM <> 0# Or angle <> 0# Then _
                    cutTransforms.Add i, Array(dxMM, dyMM, angle, mCuts(i).AreaIndex)
            End If
            If Not draftDoc Is Nothing And Not cuts(i) Is Nothing Then _
                RequireDraftOutline cuts(i), mCuts(i).EntryIndex, unit
        End If
    Next i

    For i = 1 To mCount
        AAProgressStep i - 1, mCount
        sourceIndex = mCutSlots(i).SourceIndex
        ownerIndex = mCutSlots(i).PhysicalOwner
        If sourceIndex < 0 Then
            Set designs(i) = ResolveEditedMember(mDesigns(i), byID, unit, draftDoc, poseToleranceMM, dxMM, dyMM, angle)
            If dxMM <> 0# Or dyMM <> 0# Or angle <> 0# Then _
                draftMoves.Add Array(i, False, dxMM, dyMM, angle, mDesigns(i).AreaIndex, mDesigns(i).AreaIndex)
        Else
            Set designs(i) = ResolveMember(mDesigns(i), byID, unit, poseToleranceMM)
            If cutTransforms.Exists(ownerIndex) Then
                transform = cutTransforms(ownerIndex)
                draftMoves.Add Array(i, False, transform(0), transform(1), transform(2), _
                    transform(3), mDesigns(i).AreaIndex)
                If i = ownerIndex Then _
                    draftMoves.Add Array(i, True, transform(0), transform(1), transform(2), _
                        transform(3), mCuts(i).AreaIndex)
            End If
        End If
        If Not draftDoc Is Nothing Then RequireDraftOutline designs(i), mDesigns(i).EntryIndex, unit
        If ownerIndex > 0 Then
            ' Slot pengikut dihilangkan hanya jika Cut fisiknya benar-benar hilang.
            If cuts(ownerIndex) Is Nothing Then Set designs(i) = Nothing
        End If
    Next i
    AAProgressStep mCount, mCount
    If Not draftCopies Is Nothing Then
        If byID.Count > mCount + mCutCount - missingCutCount Then _
            ReadDraftCopies targetPage, unit, byID, unresolvedSources, draftCopies, draftDoc, poseToleranceMM
    End If
End Sub

Private Sub RejectMovedDraftCut(ByVal draftPage As Page, ByVal draftDoc As Document, ByVal cutID As Long)
    Dim cut As Shape
    Set cut = draftPage.FindShape(StaticID:=cutID, Recursive:=True)
    If cut Is Nothing Then Set cut = draftDoc.MasterPage.FindShape(StaticID:=cutID, Recursive:=True)
    If Not cut Is Nothing Then Err.Raise vbObjectError + 5243, "AAResultBuilder", _
        "Cut Line draft /" & CStr(cutID) & " masih ada. Pulihkan ke tingkat atas pada layer semula."
End Sub

Private Sub ReadDraftCopies(ByVal targetPage As Page, ByVal unit As cdrUnit, ByVal byID As Object, _
                            ByVal unresolvedSources As Object, ByVal draftCopies As Collection, _
                            ByVal draftDoc As Document, ByVal poseToleranceMM As Double)
    Dim originalIDs As Object, origins As Object, followers As Object, placed As Shape
    Dim copyMember As AADraftMember, origin As String, sourceInfo As Variant, followerIndex As Variant
    Dim members As Collection, linked As Collection
    Dim i As Long, ownerIndex As Long, sourceIndex As Long
    Dim dxMM As Double, dyMM As Double, angle As Double
    Set originalIDs = CreateObject("Scripting.Dictionary")
    Set origins = CreateObject("Scripting.Dictionary")
    Set followers = CreateObject("Scripting.Dictionary")
    For i = 1 To mCount
        AAProgressPulse
        originalIDs.Add mDesigns(i).StaticID, True
        sourceIndex = mCutSlots(i).SourceIndex
        If sourceIndex < 0 Then
            origins.Add mDraftOriginPrefix & CStr(mDesigns(i).StaticID), Array(i, False)
        End If
        If mCuts(i).Present Then
            originalIDs.Add mCuts(i).StaticID, True
            If Not unresolvedSources.Exists(sourceIndex) Then
                origins.Add mDraftOriginPrefix & CStr(mCuts(i).StaticID), Array(i, True)
            End If
        End If
        ownerIndex = mCutSlots(i).PhysicalOwner
        If ownerIndex > 0 And ownerIndex <> i Then
            If followers.Exists(ownerIndex) Then
                Set linked = followers(ownerIndex)
            Else
                Set linked = New Collection
                followers.Add ownerIndex, linked
            End If
            linked.Add i
        End If
    Next i
    For Each placed In targetPage.Shapes
        AAProgressPulse
        If byID.Exists(CLng(placed.StaticID)) And Not originalIDs.Exists(CLng(placed.StaticID)) Then
            origin = DraftOrigin(placed)
            If Not origins.Exists(origin) Then Err.Raise vbObjectError + 5248, _
                "AAResultBuilder", "Objek tambahan /" & CStr(placed.StaticID) & _
                " tidak dikenali. Duplikat Design standalone atau Cut Line dengan pasangan yang terpetakan."
            sourceInfo = origins(origin)
            i = CLng(sourceInfo(0))
            If CBool(sourceInfo(1)) Then
                copyMember = mCuts(i)
            Else
                copyMember = mDesigns(i)
            End If
            copyMember.StaticID = placed.StaticID
            Call ResolveEditedMember(copyMember, byID, unit, draftDoc, poseToleranceMM, dxMM, dyMM, angle)
            RequireDraftOutline placed, copyMember.EntryIndex, unit
            Set members = New Collection
            members.Add i
            If followers.Exists(i) Then
                Set linked = followers(i)
                For Each followerIndex In linked
                    AAProgressPulse
                    members.Add followerIndex
                Next followerIndex
            End If
            draftCopies.Add Array(members, dxMM, dyMM, angle, copyMember.StaticID)
        End If
    Next placed
End Sub

Private Sub RequireDraftOutline(ByVal placed As Shape, ByVal entryIndex As Long, ByVal unit As cdrUnit)
    If mOutlines(entryIndex).Matches(placed, unit) Then Exit Sub
    Err.Raise vbObjectError + 5255, "AAResultBuilder", _
        "Bentuk kontur draft /" & CStr(placed.StaticID) & _
        " berubah. Batalkan edit node atau handle di draft, lalu klik Finalize lagi."
End Sub

Friend Sub DraftValidationIDs(ByRef designs() As Shape, ByRef cuts() As Shape, _
                              ByVal copies As Collection, ByVal placementCount As Long, _
                              ByRef ids() As Long)
    Dim copyInfo As Variant, source As Variant, members As Collection
    Dim i As Long, ordinal As Long, owner As Long
    ReDim ids(1 To placementCount)
    For i = 1 To mCount
        AAProgressPulse
        If Not designs(i) Is Nothing Then
            ordinal = ordinal + 1
            owner = mCutSlots(i).PhysicalOwner
            If owner > 0 Then
                ids(ordinal) = cuts(owner).StaticID
            ElseIf Not cuts(i) Is Nothing Then
                ids(ordinal) = cuts(i).StaticID
            Else
                ids(ordinal) = designs(i).StaticID
            End If
        End If
    Next i
    For Each copyInfo In copies
        Set members = copyInfo(0)
        For Each source In members
            AAProgressPulse
            ordinal = ordinal + 1
            ids(ordinal) = CLng(copyInfo(4))
        Next source
    Next copyInfo
End Sub

Private Function DraftOrigin(ByVal placed As Shape) As String
    Dim item As DataItem
    For Each item In placed.ObjectData
        If item.DataField.Name = AA_DRAFT_ORIGIN_FIELD Then
            If VarType(item.Value) = vbString Then DraftOrigin = CStr(item.Value)
            Exit Function
        End If
    Next item
End Function

Private Function ResolveTranslatedMember(ByRef member As AADraftMember, ByVal byID As Object, _
                                         ByVal unit As cdrUnit, ByVal poseToleranceMM As Double, _
                                         ByRef dxMM As Double, ByRef dyMM As Double) As Shape
    Dim placed As Shape, translated As AADraftMember
    translated = member
    dxMM = 0#: dyMM = 0#
    If byID.Exists(member.StaticID) Then
        Set placed = byID(member.StaticID)
        translated.LeftMM = Application.ConvertUnits(placed.LeftX, unit, cdrMillimeter)
        translated.TopMM = Application.ConvertUnits(placed.TopY, unit, cdrMillimeter)
        dxMM = translated.LeftMM - member.LeftMM
        dyMM = translated.TopMM - member.TopMM
        If Abs(dxMM) <= poseToleranceMM And Abs(dyMM) <= poseToleranceMM Then
            dxMM = 0#: dyMM = 0#
        End If
    End If
    Set ResolveTranslatedMember = ResolveMember(translated, byID, unit, poseToleranceMM)
End Function

Private Function ResolveEditedMember(ByRef member As AADraftMember, ByVal byID As Object, _
                                      ByVal unit As cdrUnit, ByVal draftDoc As Document, _
                                      ByVal poseToleranceMM As Double, ByRef dxMM As Double, _
                                      ByRef dyMM As Double, ByRef angle As Double) As Shape
    Dim placed As Shape
    angle = 0#
    If Not draftDoc Is Nothing Then
        Set placed = FindDraftMember(member, byID)
        angle = DraftAngleDelta(placed.RotationAngle, member.Angle)
        If Abs(angle) > AA_DRAFT_ANGLE_TOLERANCE Then
            ResolveDraftRotation placed, member, draftDoc, unit, angle, dxMM, dyMM
            Set ResolveEditedMember = placed
            Exit Function
        End If
        CheckDraftRotationMatrix placed, member, 1#, 0#
    End If
    angle = 0#
    Set ResolveEditedMember = ResolveTranslatedMember(member, byID, unit, poseToleranceMM, dxMM, dyMM)
End Function

Private Function DraftAngleDelta(ByVal updated As Double, ByVal original As Double) As Double
    Dim delta As Double
    delta = updated - original
    DraftAngleDelta = delta - 360# * Int((delta + 180#) / 360#)
End Function

Private Sub CheckDraftRotationMatrix(ByVal placed As Shape, ByRef member As AADraftMember, _
                                     ByVal cosine As Double, ByVal sine As Double)
    Dim d11 As Double, d12 As Double, d21 As Double, d22 As Double
    Dim unusedX As Double, unusedY As Double
    placed.GetMatrix d11, d12, d21, d22, unusedX, unusedY
    If Abs(d11 - (cosine * member.Matrix11 - sine * member.Matrix21)) > AA_DRAFT_LINEAR_TOLERANCE Or _
       Abs(d12 - (cosine * member.Matrix12 - sine * member.Matrix22)) > AA_DRAFT_LINEAR_TOLERANCE Or _
       Abs(d21 - (sine * member.Matrix11 + cosine * member.Matrix21)) > AA_DRAFT_LINEAR_TOLERANCE Or _
       Abs(d22 - (sine * member.Matrix12 + cosine * member.Matrix22)) > AA_DRAFT_LINEAR_TOLERANCE Then _
        RaiseDraftPoseChanged member.StaticID
End Sub

Private Sub ResolveDraftRotation(ByVal placed As Shape, ByRef member As AADraftMember, _
                                 ByVal draftDoc As Document, ByVal unit As cdrUnit, ByVal angle As Double, _
                                 ByRef dxMM As Double, ByRef dyMM As Double)
    Dim inverseRotation As TransformMatrix, outline As Curve
    Dim draftPage As Page, x As Double, y As Double, width As Double, height As Double
    Dim cosine As Double, sine As Double, localDX As Double, localDY As Double
    cosine = Cos(angle * AA_DRAFT_RADIANS_PER_DEGREE)
    sine = Sin(angle * AA_DRAFT_RADIANS_PER_DEGREE)
    CheckDraftRotationMatrix placed, member, cosine, sine

    ' Pulihkan orientasi pada salinan bebas agar bbox dapat dibandingkan.
    Set draftPage = draftDoc.ActivePage
    Set outline = placed.DisplayCurve.GetCopy
    outline.BindToDocument draftDoc
    Set inverseRotation = Application.Math.CreateTranslationTransformMatrix(0#, 0#)
    inverseRotation.BindToDocument draftDoc
    inverseRotation.RotateAround -angle, draftPage.CenterX, draftPage.CenterY
    outline.ApplyTransformMatrix inverseRotation
    If Not outline.GetBoundingBox(x, y, width, height) Then RaiseDraftPoseChanged member.StaticID
    If Abs(Application.ConvertUnits(width, unit, cdrMillimeter) - member.WidthMM) > _
       AA_DRAFT_POSE_TOLERANCE_MM Or _
       Abs(Application.ConvertUnits(height, unit, cdrMillimeter) - member.HeightMM) > _
       AA_DRAFT_POSE_TOLERANCE_MM Then RaiseDraftPoseChanged member.StaticID

    ' Selisih bbox ini masih berada dalam kerangka yang diputar balik.
    localDX = Application.ConvertUnits(x, unit, cdrMillimeter) - member.LeftMM
    localDY = Application.ConvertUnits(y + height, unit, cdrMillimeter) - member.TopMM
    dxMM = cosine * localDX - sine * localDY
    dyMM = sine * localDX + cosine * localDY
End Sub

Friend Sub ApplyDraftTransforms(ByRef designs() As Shape, ByRef cuts() As Shape, _
                                ByVal draftMoves As Collection, _
                                ByVal pageCenterXMM As Double, ByVal pageCenterYMM As Double, _
                                ByVal settings As AASettings)
    Dim i As Long, movement As Variant, placed As Shape
    Dim pivotXMM As Double, sourceArea As Long, targetArea As Long
    If draftMoves.Count = 0 Then Exit Sub
    AAProgressStage "Menerapkan perubahan draft", "Design dan Cut Line", 0, draftMoves.Count
    For i = 1 To draftMoves.Count
        AAProgressStep i - 1, draftMoves.Count
        movement = draftMoves(i)
        If CBool(movement(1)) Then
            Set placed = cuts(CLng(movement(0)))
        Else
            Set placed = designs(CLng(movement(0)))
        End If
        ' Penerapan memakai mm, terlepas dari unit saat draft diedit.
        If CDbl(movement(4)) <> 0# Then
            sourceArea = CLng(movement(5)): targetArea = CLng(movement(6))
            ' Semua area berbagi origin Y. Geser pivot X ke area pengikut.
            pivotXMM = pageCenterXMM
            If targetArea <> sourceArea Then
                pivotXMM = pivotXMM + (settings.AreaLeft(pageCenterXMM, targetArea) - _
                    settings.AreaLeft(pageCenterXMM, sourceArea))
            End If
            placed.RotateEx CDbl(movement(4)), pivotXMM, pageCenterYMM
        End If
        If CDbl(movement(2)) <> 0# Or CDbl(movement(3)) <> 0# Then _
            placed.Move CDbl(movement(2)), CDbl(movement(3))
    Next i
    AAProgressStep draftMoves.Count, draftMoves.Count
End Sub

Private Function ResolveMember(ByRef member As AADraftMember, ByVal byID As Object, _
                               ByVal unit As cdrUnit, ByVal poseToleranceMM As Double) As Shape
    Dim placed As Shape
    Set placed = FindDraftMember(member, byID)
    If Abs(Application.ConvertUnits(placed.LeftX, unit, cdrMillimeter) - member.LeftMM) > poseToleranceMM Or _
       Abs(Application.ConvertUnits(placed.TopY, unit, cdrMillimeter) - member.TopMM) > poseToleranceMM Or _
       Abs(Application.ConvertUnits(placed.SizeWidth, unit, cdrMillimeter) - member.WidthMM) > poseToleranceMM Or _
       Abs(Application.ConvertUnits(placed.SizeHeight, unit, cdrMillimeter) - member.HeightMM) > poseToleranceMM Or _
       Abs(DraftAngleDelta(placed.RotationAngle, member.Angle)) > AA_DRAFT_ANGLE_TOLERANCE Then _
        RaiseDraftPoseChanged member.StaticID
    Set ResolveMember = placed
End Function

Private Function FindDraftMember(ByRef member As AADraftMember, ByVal byID As Object) As Shape
    Dim placed As Shape
    If Not byID.Exists(member.StaticID) Then Err.Raise vbObjectError + 5243, _
        "AAResultBuilder", "Objek draft /" & CStr(member.StaticID) & _
        " tidak ditemukan di tingkat atas halaman. Periksa Undo atau pulihkan susunan draft."
    Set placed = byID(member.StaticID)
    If Not member.DraftReference And Not placed.Layer.Editable Then Err.Raise vbObjectError + 5244, _
        "AAResultBuilder", "Layer objek draft /" & CStr(member.StaticID) & " tidak dapat diedit."
    If placed.Layer.Index <> member.LayerIndex Or placed.Layer.Name <> member.LayerName Then _
        RaiseDraftPoseChanged member.StaticID
    Set FindDraftMember = placed
End Function

Private Sub RaiseDraftPoseChanged(ByVal staticID As Long)
    Err.Raise vbObjectError + 5245, "AAResultBuilder", "Objek draft /" & CStr(staticID) & _
        " berubah. Pulihkan posisi, ukuran, rotasi, dan layer sebelum Finalize."
End Sub

Friend Function GroupDraft(ByRef designs() As Shape, ByRef cuts() As Shape, _
                           ByVal originalDesignCount As Long, _
                           ByRef mutationStarted As Boolean) As ShapeRange
    Dim i As Long, j As Long
    Dim sourceBuckets As Object, parentBuckets As Object
    Dim sourceOrder As Collection, parentOrder As Collection
    Dim sourceBucket As AAGroupBucket, parentBucket As AAGroupBucket
    Dim key As Variant, result As ShapeRange
    Dim cutParent As AAGroupBucket, designParent As AAGroupBucket

    AAProgressStage "Mengelompokkan hasil"
    ' Pertahankan layer sumber; koreksi hanya pasangan dengan urutan terbalik.
    For i = 1 To mCount
        AAProgressPulse
        If Not cuts(i) Is Nothing Then
            mutationStarted = True
            AAOrderPlacementPair designs(i), cuts(i)
        End If
    Next i

    Set sourceBuckets = CreateObject("Scripting.Dictionary")
    Set sourceOrder = New Collection
    For i = 1 To mCount
        AAProgressPulse
        AddToBucket sourceBuckets, sourceOrder, mDesigns(i).AreaIndex, _
            mDesigns(i).EntryIndex, AA_ROLE_DESIGN, designs(i), (i > originalDesignCount)
        If Not cuts(i) Is Nothing Then _
            AddToBucket sourceBuckets, sourceOrder, mCuts(i).AreaIndex, _
                mCuts(i).EntryIndex, AA_ROLE_CUT_LINE, cuts(i), (i > originalDesignCount)
    Next i

    Set parentBuckets = CreateObject("Scripting.Dictionary")
    Set parentOrder = New Collection
    For Each key In sourceOrder
        AAProgressPulse
        Set sourceBucket = sourceBuckets(CStr(key))
        mutationStarted = True
        sourceBucket.Finish True
        AddToBucket parentBuckets, parentOrder, sourceBucket.AreaIndex, _
            -1, sourceBucket.RoleLabel, sourceBucket.Result
    Next key

    Set result = New ShapeRange
    For Each key In parentOrder
        AAProgressPulse
        Set parentBucket = parentBuckets(CStr(key))
        parentBucket.Finish False
        result.Add parentBucket.Result
    Next key

    ' Semua Cut Line di depan semua Design pada layer yang sama.
    For Each key In parentOrder
        Set cutParent = parentBuckets(CStr(key))
        If cutParent.RoleLabel = AA_ROLE_CUT_LINE Then
            For j = 1 To parentOrder.Count
                Set designParent = parentBuckets(CStr(parentOrder(j)))
                If designParent.RoleLabel = AA_ROLE_DESIGN Then
                    If cutParent.Result.Layer.Index = designParent.Result.Layer.Index Then
                        If Not cutParent.Result.OrderIsInFrontOf(designParent.Result) Then _
                            cutParent.Result.OrderFrontOf designParent.Result
                    End If
                End If
            Next j
        End If
    Next key

    Set GroupDraft = result
End Function

Private Function TakeShape(ByVal sourceShape As Shape, ByRef alreadyUsed As Boolean) As Shape
    If alreadyUsed Then
        Set TakeShape = sourceShape.Duplicate(0#, 0#)
    Else
        Set TakeShape = sourceShape
        alreadyUsed = True
    End If
End Function

Private Sub PlaceShape(ByVal targetShape As Shape, ByVal localLeft As Double, _
                       ByVal localTop As Double, ByVal areaIndex As Long, _
                       ByVal settings As AASettings, ByVal pageCenterX As Double, _
                       ByVal pageCenterY As Double)
    targetShape.LeftX = settings.AreaLeft(pageCenterX, areaIndex) + localLeft
    targetShape.TopY = settings.AreaBottom(pageCenterY) + localTop
End Sub

Private Sub OrientAndPlace(ByVal targetShape As Shape, ByVal placement As AAPlacement, _
                           ByVal isCut As Boolean, ByVal originalAngle As Double, _
                           ByVal settings As AASettings, ByVal pageCenterX As Double, _
                           ByVal pageCenterY As Double)
    Dim delta As Double
    If placement.UsesCenter Then
        ' Sumber pertama juga dipakai sebagai hasil: duplikat berikutnya harus
        ' kembali ke rotasi sumber yang disimpan, bukan menumpuk rotasi sebelumnya.
        delta = originalAngle + placement.RotationDelta - targetShape.RotationAngle
        delta = delta - 360# * Int(delta / 360#)
        If Abs(delta) > 0.000001 Then _
            targetShape.RotateEx delta, targetShape.CenterX, targetShape.CenterY
    End If
    ' Acuan planner adalah bounds sesudah rotasi. Pada bentuk asimetris,
    ' pusat bounds tersebut tidak sama dengan pusat rotasi sumber.
    If isCut Then
        PlaceShape targetShape, placement.CutLeft, placement.CutTop, _
            placement.AreaIndex, settings, pageCenterX, pageCenterY
    Else
        PlaceShape targetShape, placement.DesignLeft, placement.DesignTop, _
            placement.AreaIndex, settings, pageCenterX, pageCenterY
    End If
End Sub

Private Sub AddToBucket(ByVal buckets As Object, ByVal keyOrder As Collection, _
                        ByVal areaIndex As Long, ByVal entryIndex As Long, _
                        ByVal roleLabel As String, ByVal member As Shape, _
                        Optional ByVal orderByPosition As Boolean = False)
    Dim key As String
    Dim bucket As AAGroupBucket

    key = CStr(areaIndex) & "|" & CStr(entryIndex) & "|" & roleLabel & _
        "|" & CStr(member.Layer.Index)
    If Not buckets.Exists(key) Then
        Set bucket = New AAGroupBucket
        bucket.Configure areaIndex, entryIndex, roleLabel, member.Layer
        buckets.Add key, bucket
        keyOrder.Add key
    Else
        Set bucket = buckets(key)
    End If
    bucket.Add member, orderByPosition
End Sub
