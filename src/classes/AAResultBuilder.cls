Option Explicit

Private Const AA_DRAFT_TOLERANCE_MM As Double = 0.0001
Private Const AA_DRAFT_ANGLE_TOLERANCE As Double = 0.000001
Private Const AA_DRAFT_ORIGIN_FIELD As String = "AADraftOrigin"

Private Type AADraftMember
    Present As Boolean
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
                             ByVal draftWidth As Double, ByVal draftHeight As Double, _
                             ByRef draftDoc As Document, ByRef proxies() As Shape)
    Dim outlines() As Curve, pageItem As Page, designLayer As Layer, cutLayer As Layer
    Dim targetLayer As Layer, proxy As Shape, i As Long, count As Long

    count = objects.Count
    ReDim outlines(0 To count - 1)
    ReDim proxies(0 To count - 1)
    For i = 0 To count - 1
        AAProgressPulse
        Set outlines(i) = DraftOutline(sourceShapes(i))
    Next i
    Set draftDoc = Application.CreateDocument
    AAProgressLockDocument draftDoc
    draftDoc.Unit = cdrMillimeter
    draftDoc.ApplyToDuplicate = False
    Set pageItem = draftDoc.ActivePage
    pageItem.SetSize draftWidth, draftHeight
    pageItem.Name = "Auto Align Draft"
    Set designLayer = pageItem.CreateLayer("AA Draft Design")
    Set cutLayer = pageItem.CreateLayer("AA Draft Cut Line")
    AAProgressStage "Menyiapkan lembar kerja draft"
    For i = 0 To count - 1
        AAProgressStep i, count
        Set targetLayer = designLayer
        If objects.RoleAt(i) = AA_ROLE_CUT_LINE Then Set targetLayer = cutLayer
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
        Set proxies(i) = proxy
    Next i
    AAProgressStep count, count
End Sub

Private Function DraftOutline(ByVal source As Shape) As Curve
    Dim display As Curve
    ' Bitmap dan group tanpa DisplayCurve ditampilkan sebagai bounds.
    On Error Resume Next
    Set display = source.DisplayCurve
    If Not display Is Nothing Then Set DraftOutline = display.GetCopy
    On Error GoTo 0
End Function

Friend Sub SelectDraftPair(ByVal draftPage As Page, ByVal entryIndex As Long)
    Dim selected As New ShapeRange, design As Shape, cut As Shape
    Dim i As Long, ownerIndex As Long
    For i = 1 To mCount
        If mDesigns(i).EntryIndex = entryIndex Then
            Set design = draftPage.FindShape(StaticID:=mDesigns(i).StaticID, Recursive:=False)
            If design Is Nothing Then Err.Raise vbObjectError + 5243, "AAResultBuilder", _
                "Design belum ditemukan pada lembar kerja draft."
            selected.Add design
            ownerIndex = mCutSlots(i).PhysicalOwner
            If ownerIndex > 0 Then
                Set cut = draftPage.FindShape(StaticID:=mCuts(ownerIndex).StaticID, Recursive:=False)
                If cut Is Nothing Then Err.Raise vbObjectError + 5246, "AAResultBuilder", _
                    "Cut Line belum ditemukan pada lembar kerja draft."
                selected.Add cut
            End If
            selected.CreateSelection
            Exit Sub
        End If
    Next i
    Err.Raise vbObjectError + 5247, "AAResultBuilder", "Design ini tidak menghasilkan objek pada draft."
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
        Set sources(i) = ResolveMember(mUndoSources(i), byID, unit)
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
    Dim originField As DataField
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
        If placement.CutIndex < 0 And Not originField Is Nothing Then
            TagDraftOrigin design, originField
        End If
        result.Add design

        If placement.CutIndex >= 0 And placement.CreatesCutLine And _
           (sharedCutOwnerIndex < 0 Or placement.DesignIndex = sharedCutOwnerIndex) Then
            Set cut = TakeShape(sourceShapes(placement.CutIndex), _
                used(placement.CutIndex))
            OrientAndPlace cut, placement, True, originalAngles(placement.CutIndex), _
                settings, pageCenterX, pageCenterY
            CaptureMember mCuts(i), placement.AreaIndex, placement.CutIndex, cut
            If Not originField Is Nothing Then
                TagDraftOrigin cut, originField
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
    Set PlaceDraft = result
End Function

Private Sub TagDraftOrigin(ByVal placed As Shape, ByVal originField As DataField)
    Dim origin As DataItem
    ' PlaceDraft juga bisa menggandakan proxy yang sudah memiliki field ini.
    Set origin = placed.ObjectData.Add(originField)
    origin.Value = mDraftOriginPrefix & CStr(placed.StaticID)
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
                        ByRef draftMoves As Collection, ByVal draftCopies As Collection)
    Dim byID As Object, unresolvedSources As Object, placed As Shape
    Dim sharedOwner() As Boolean
    Dim i As Long, ownerIndex As Long, sourceIndex As Long
    Dim dxMM As Double, dyMM As Double
    Set byID = CreateObject("Scripting.Dictionary")
    Set unresolvedSources = CreateObject("Scripting.Dictionary")
    Set draftMoves = New Collection
    ReDim designs(1 To mCount)
    ReDim cuts(1 To mCount)
    ReDim sharedOwner(1 To mCount)
    For Each placed In targetPage.Shapes
        AAProgressPulse
        byID.Add CLng(placed.StaticID), placed
    Next placed

    ' Hanya slot dengan Cut fisik dan satu relasi yang dapat digeser.
    For i = 1 To mCount
        AAProgressPulse
        sourceIndex = mCutSlots(i).SourceIndex
        If sourceIndex >= 0 Then
            ownerIndex = mCutSlots(i).PhysicalOwner
            If ownerIndex = 0 Then
                unresolvedSources(sourceIndex) = True
            Else
                If Not mCuts(ownerIndex).Present Then Err.Raise vbObjectError + 5246, _
                    "AAResultBuilder", "Cut fisik untuk relasi draft /" & CStr(i) & " tidak ditemukan."
                If ownerIndex <> i Then sharedOwner(ownerIndex) = True
            End If
        End If
    Next i

    For i = 1 To mCount
        AAProgressStep i - 1, mCount
        sourceIndex = mCutSlots(i).SourceIndex
        If sourceIndex < 0 Then
            Set designs(i) = ResolveTranslatedMember(mDesigns(i), byID, unit, dxMM, dyMM)
            If dxMM <> 0# Or dyMM <> 0# Then draftMoves.Add Array(i, False, dxMM, dyMM)
        Else
            Set designs(i) = ResolveMember(mDesigns(i), byID, unit)
        End If
        If mCuts(i).Present Then
            If sharedOwner(i) Or unresolvedSources.Exists(sourceIndex) Then
                Set cuts(i) = ResolveMember(mCuts(i), byID, unit)
            Else
                Set cuts(i) = ResolveTranslatedMember(mCuts(i), byID, unit, dxMM, dyMM)
                If dxMM <> 0# Or dyMM <> 0# Then
                    draftMoves.Add Array(i, False, dxMM, dyMM)
                    draftMoves.Add Array(i, True, dxMM, dyMM)
                End If
            End If
        End If
    Next i
    AAProgressStep mCount, mCount
    If Not draftCopies Is Nothing Then
        If byID.Count > mCount + mCutCount Then _
            ReadDraftCopies targetPage, unit, byID, unresolvedSources, draftCopies
    End If
End Sub

Private Sub ReadDraftCopies(ByVal targetPage As Page, ByVal unit As cdrUnit, ByVal byID As Object, _
                            ByVal unresolvedSources As Object, ByVal draftCopies As Collection)
    Dim originalIDs As Object, origins As Object, followers As Object, placed As Shape
    Dim copyMember As AADraftMember, origin As String, sourceInfo As Variant, followerIndex As Variant
    Dim members As Collection, linked As Collection
    Dim i As Long, ownerIndex As Long, sourceIndex As Long
    Dim dxMM As Double, dyMM As Double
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
        If Not originalIDs.Exists(CLng(placed.StaticID)) Then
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
            Call ResolveTranslatedMember(copyMember, byID, unit, dxMM, dyMM)
            Set members = New Collection
            members.Add i
            If followers.Exists(i) Then
                Set linked = followers(i)
                For Each followerIndex In linked
                    AAProgressPulse
                    members.Add followerIndex
                Next followerIndex
            End If
            draftCopies.Add Array(members, dxMM, dyMM)
        End If
    Next placed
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
                                         ByVal unit As cdrUnit, ByRef dxMM As Double, _
                                         ByRef dyMM As Double) As Shape
    Dim placed As Shape, translated As AADraftMember
    translated = member
    dxMM = 0#: dyMM = 0#
    If byID.Exists(member.StaticID) Then
        Set placed = byID(member.StaticID)
        translated.LeftMM = Application.ConvertUnits(placed.LeftX, unit, cdrMillimeter)
        translated.TopMM = Application.ConvertUnits(placed.TopY, unit, cdrMillimeter)
        dxMM = translated.LeftMM - member.LeftMM
        dyMM = translated.TopMM - member.TopMM
        If Abs(dxMM) <= AA_DRAFT_TOLERANCE_MM And Abs(dyMM) <= AA_DRAFT_TOLERANCE_MM Then
            dxMM = 0#: dyMM = 0#
        End If
    End If
    Set ResolveTranslatedMember = ResolveMember(translated, byID, unit)
End Function

Friend Sub ApplyDraftTranslations(ByRef designs() As Shape, ByRef cuts() As Shape, _
                                  ByVal draftMoves As Collection)
    Dim i As Long, movement As Variant, placed As Shape
    If draftMoves.Count = 0 Then Exit Sub
    AAProgressStage "Menerapkan pergeseran draft", "Design dan Cut Line", 0, draftMoves.Count
    For i = 1 To draftMoves.Count
        AAProgressStep i - 1, draftMoves.Count
        movement = draftMoves(i)
        If CBool(movement(1)) Then
            Set placed = cuts(CLng(movement(0)))
        Else
            Set placed = designs(CLng(movement(0)))
        End If
        ' Penerapan memakai mm, terlepas dari unit saat draft diedit.
        placed.Move CDbl(movement(2)), CDbl(movement(3))
    Next i
    AAProgressStep draftMoves.Count, draftMoves.Count
End Sub

Private Function ResolveMember(ByRef member As AADraftMember, ByVal byID As Object, _
                               ByVal unit As cdrUnit) As Shape
    Dim placed As Shape
    If Not byID.Exists(member.StaticID) Then Err.Raise vbObjectError + 5243, _
        "AAResultBuilder", "Objek draft /" & CStr(member.StaticID) & _
        " tidak ditemukan di tingkat atas halaman. Periksa Undo atau pulihkan susunan draft."
    Set placed = byID(member.StaticID)
    If Not placed.Layer.Editable Then Err.Raise vbObjectError + 5244, _
        "AAResultBuilder", "Layer objek draft /" & CStr(member.StaticID) & " tidak dapat diedit."
    If placed.Layer.Index <> member.LayerIndex Or placed.Layer.Name <> member.LayerName Or _
       Abs(Application.ConvertUnits(placed.LeftX, unit, cdrMillimeter) - member.LeftMM) > AA_DRAFT_TOLERANCE_MM Or _
       Abs(Application.ConvertUnits(placed.TopY, unit, cdrMillimeter) - member.TopMM) > AA_DRAFT_TOLERANCE_MM Or _
       Abs(Application.ConvertUnits(placed.SizeWidth, unit, cdrMillimeter) - member.WidthMM) > AA_DRAFT_TOLERANCE_MM Or _
       Abs(Application.ConvertUnits(placed.SizeHeight, unit, cdrMillimeter) - member.HeightMM) > AA_DRAFT_TOLERANCE_MM Or _
       Abs(placed.RotationAngle - member.Angle) > AA_DRAFT_ANGLE_TOLERANCE Then Err.Raise _
        vbObjectError + 5245, "AAResultBuilder", "Objek draft /" & CStr(member.StaticID) & _
        " berubah. Pulihkan posisi, ukuran, rotasi, dan layer sebelum Finalize."
    Set ResolveMember = placed
End Function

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
