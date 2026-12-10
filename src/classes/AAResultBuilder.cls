Option Explicit

Private Const AA_DRAFT_TOLERANCE_MM As Double = 0.0001
Private Const AA_DRAFT_ANGLE_TOLERANCE As Double = 0.000001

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

Friend Function UndoSourcesRestored(ByVal doc As Document, ByVal targetPage As Page) As Boolean
    Dim byID As Object, copies As Object
    Dim placed As Shape, source As Shape, pageItem As Page
    Dim index As Long, unit As cdrUnit

    On Error GoTo CheckFailed
    unit = doc.Unit
    Set byID = CreateObject("Scripting.Dictionary")
    For Each placed In targetPage.Shapes
        byID.Add CLng(placed.StaticID), placed
    Next placed
    For index = LBound(mUndoSources) To UBound(mUndoSources)
        Set source = ResolveMember(mUndoSources(index), byID, unit)
    Next index

    Set copies = CreateObject("Scripting.Dictionary")
    For index = 1 To mCount
        AddUndoCopy copies, mDesigns(index)
        If mCuts(index).Present Then AddUndoCopy copies, mCuts(index)
    Next index
    If copies.Count > 0 Then
        For Each pageItem In doc.Pages
            If ContainsUndoCopy(pageItem.Shapes, copies) Then Exit Function
        Next pageItem
        If ContainsUndoCopy(doc.MasterPage.Shapes, copies) Then Exit Function
    End If
    UndoSourcesRestored = True
    Exit Function

CheckFailed:
    Select Case Err.Number
        Case vbObjectError + 5243, vbObjectError + 5244, vbObjectError + 5245
            Exit Function
        Case Else
            Err.Raise Err.Number, Err.Source, Err.Description
    End Select
End Function

Private Sub AddUndoCopy(ByVal copies As Object, ByRef member As AADraftMember)
    If member.StaticID <> mUndoSources(member.EntryIndex).StaticID Then _
        copies(member.StaticID) = True
End Sub

Private Function ContainsUndoCopy(ByVal items As Shapes, ByVal copies As Object) As Boolean
    Dim item As Shape, clip As PowerClip
    For Each item In items
        If copies.Exists(CLng(item.StaticID)) Then
            ContainsUndoCopy = True
            Exit Function
        End If
        If item.Type = cdrGroupShape Then
            If ContainsUndoCopy(item.Shapes, copies) Then
                ContainsUndoCopy = True
                Exit Function
            End If
        End If
        Set clip = Nothing
        On Error Resume Next
        Set clip = item.PowerClip
        On Error GoTo 0
        If Not clip Is Nothing Then
            If ContainsUndoCopy(clip.Shapes, copies) Then
                ContainsUndoCopy = True
                Exit Function
            End If
        End If
    Next item
End Function

Friend Function PlaceDraft(ByVal plan As AALayoutPlan, ByRef sourceShapes() As Shape, _
                           ByVal entryCount As Long, ByVal settings As AASettings, _
                           ByVal pageCenterX As Double, ByVal pageCenterY As Double, _
                           ByVal sharedCutOwnerIndex As Long, _
                           ByVal productionReport As AAProductionReport) As ShapeRange
    Dim placements As Collection, placement As AAPlacement
    Dim design As Shape, cut As Shape, result As ShapeRange
    Dim used() As Boolean, originalAngles() As Double
    Dim i As Long

    Set placements = plan.Placements
    mCount = placements.Count
    ReDim mDesigns(1 To mCount)
    ReDim mCuts(1 To mCount)
    ReDim mCutSlots(1 To mCount)
    Set result = New ShapeRange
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
        result.Add design

        If placement.CutIndex >= 0 And placement.CreatesCutLine And _
           (sharedCutOwnerIndex < 0 Or placement.DesignIndex = sharedCutOwnerIndex) Then
            Set cut = TakeShape(sourceShapes(placement.CutIndex), _
                used(placement.CutIndex))
            OrientAndPlace cut, placement, True, originalAngles(placement.CutIndex), _
                settings, pageCenterX, pageCenterY
            CaptureMember mCuts(i), placement.AreaIndex, placement.CutIndex, cut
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
        productionReport.RecordCreated placement, mCuts(i).Present
    Next i

    AAProgressStep placements.Count, placements.Count
    BindDraftCutSlots placements
    Set PlaceDraft = result
End Function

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
                        ByRef designs() As Shape, ByRef cuts() As Shape)
    Dim byID As Object, placed As Shape, i As Long, ownerIndex As Long
    Set byID = CreateObject("Scripting.Dictionary")
    ReDim designs(1 To mCount)
    ReDim cuts(1 To mCount)
    For Each placed In targetPage.Shapes
        AAProgressPulse
        byID.Add CLng(placed.StaticID), placed
    Next placed
    For i = 1 To mCount
        AAProgressStep i - 1, mCount
        Set designs(i) = ResolveMember(mDesigns(i), byID, unit)
        If mCuts(i).Present Then Set cuts(i) = ResolveMember(mCuts(i), byID, unit)
    Next i
    For i = 1 To mCount
        AAProgressPulse
        ownerIndex = mCutSlots(i).PhysicalOwner
        If ownerIndex > 0 Then
            If cuts(ownerIndex) Is Nothing Then Err.Raise vbObjectError + 5246, _
                "AAResultBuilder", "Cut fisik untuk relasi draft /" & CStr(i) & " tidak ditemukan."
        End If
    Next i
    AAProgressStep mCount, mCount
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
            mDesigns(i).EntryIndex, AA_ROLE_DESIGN, designs(i)
        If Not cuts(i) Is Nothing Then _
            AddToBucket sourceBuckets, sourceOrder, mCuts(i).AreaIndex, _
                mCuts(i).EntryIndex, AA_ROLE_CUT_LINE, cuts(i)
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
                        ByVal roleLabel As String, ByVal member As Shape)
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
    bucket.Add member
End Sub
