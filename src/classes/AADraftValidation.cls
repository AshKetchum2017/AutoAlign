Option Explicit

Private Const AA_FINALIZE_EDGE_MM As Double = 0.0001
Private Const AA_FINALIZE_DETAIL_LIMIT As Long = 5

Private mWarningCount As Long
Private mFirstID As Long, mSecondID As Long
Private mDetails As String

Friend Function Check(ByVal plan As AALayoutPlan, ByVal movements As Collection, _
                      ByVal originalCount As Long, ByRef draftIDs() As Long, _
                      ByVal settings As AASettings, ByVal productionDoc As Document, _
                      ByVal pageX As Double, ByVal pageY As Double) As String
    Dim planner As AAPlanner, forbidden As Collection, nominal As Collection
    Dim planned As Collection, movement As Variant, movementAt() As Variant
    Dim areas As Object, members As Collection, area As Variant, key As String
    Dim placed As AAPlacement, i As Long, started As Double

    mWarningCount = 0: mDetails = vbNullString
    mFirstID = 0: mSecondID = 0
    started = AADebugPerfBegin()
    Set planner = New AAPlanner
    Set forbidden = planner.ForbiddenFor(settings, productionDoc)
    Set planned = plan.Placements
    ReDim movementAt(1 To planned.Count)
    For Each movement In movements
        ' Design dan Cut pada slot yang sama mengikuti transformasi yang sama.
        ' Design pengikut juga memiliki transformasi, meski Cut fisik hanya satu.
        If Not CBool(movement(1)) Then movementAt(CLng(movement(0))) = movement
    Next movement
    Set areas = CreateObject("Scripting.Dictionary")
    For i = 1 To planned.Count
        AAProgressPulse
        Set placed = planned(i)
        key = CStr(placed.AreaIndex)
        If Not areas.Exists(key) Then
            Set members = New Collection
            areas.Add key, members
        End If
        Set members = areas(key)
        members.Add i
        If placed.UsesMarkAreaAllowance And nominal Is Nothing Then _
            Set nominal = planner.NominalForbiddenFor(settings, productionDoc)
    Next i
    For Each area In areas.Keys
        Set members = areas(area)
        CheckArea planned, members, movementAt, originalCount, draftIDs, settings, _
            forbidden, nominal, pageX, pageY, CLng(area)
    Next area
    AAProgressCheckCancelled
    AADebugWrite "Finalize validation", "warnings=" & CStr(mWarningCount)
    AADebugStageEnd "Draft geometry validation", started
    If mWarningCount = 0 Then Exit Function
    Check = CStr(mWarningCount) & " peringatan pada susunan Finalize." & vbCrLf & mDetails
    If mWarningCount > AA_FINALIZE_DETAIL_LIMIT Then Check = Check & vbCrLf & _
        "Ditampilkan " & CStr(AA_FINALIZE_DETAIL_LIMIT) & " temuan pertama."
End Function

Private Sub CheckArea(ByVal planned As Collection, ByVal members As Collection, _
                      ByRef movementAt() As Variant, ByVal originalCount As Long, _
                      ByRef draftIDs() As Long, ByVal settings As AASettings, _
                      ByVal forbidden As Collection, ByVal nominal As Collection, _
                      ByVal pageX As Double, ByVal pageY As Double, ByVal area As Long)
    Dim occupied As New Collection, index As New AAOccupiedIndex
    Dim geometry As AAGeometry, marks As Collection, obstacle As AAGeometry
    Dim initial As AAPlacement, placed As AAPlacement, other As AAPlacement
    Dim nearby As Collection, changed As Object, row As Variant, movement As Variant
    Dim ordinal As Long, markNumber As Long, gap As Double, allowance As Double
    Dim pivotX As Double, pivotY As Double, moved As Boolean, hasChanges As Boolean, allowanceID As Long
    Dim envelope As New AAGeometry

    Set changed = CreateObject("Scripting.Dictionary")
    For Each row In members
        If Not IsEmpty(movementAt(CLng(row))) Or CLng(row) > originalCount Then changed.Add CLng(row), True
    Next row
    hasChanges = (changed.Count > 0)
    pivotY = pageY - settings.AreaBottom(pageY)
    AAProgressStage "Memvalidasi susunan Finalize", "Area " & CStr(area + 1), 0, members.Count
    For Each row In members
        ordinal = ordinal + 1
        AAProgressStep ordinal - 1, members.Count
        Set initial = planned(CLng(row))
        Set placed = initial
        If hasChanges Then
            movement = movementAt(CLng(row))
            If Not IsEmpty(movement) Then
                ' Pivot Apply digeser sebesar selisih origin area pengikut dan Cut.
                ' Dalam koordinat lokal, seluruh pengikut memakai pivot area Cut asal.
                pivotX = pageX - settings.AreaLeft(pageX, CLng(movement(5)))
            End If
            Set placed = ProjectPlacement(initial, movement, CLng(row), pivotX, pivotY)
        End If
        Set geometry = placed.Footprint
        envelope.AddBounds geometry.LeftX, geometry.BottomY, geometry.RightX, geometry.TopY
        allowance = 0#
        Set marks = forbidden
        If initial.UsesMarkAreaAllowance Then
            allowance = settings.MarkShiftAllowanceMM
            allowanceID = draftIDs(CLng(row))
            Set marks = nominal
        End If
        If geometry.LeftX < -allowance - AA_FINALIZE_EDGE_MM Or _
           geometry.BottomY < -allowance - AA_FINALIZE_EDGE_MM Or _
           geometry.RightX > settings.AreaWidthMM + allowance + AA_FINALIZE_EDGE_MM Or _
           geometry.TopY > settings.AreaHeightMM + allowance + AA_FINALIZE_EDGE_MM Then _
            AddWarning "Batas area", area, draftIDs(CLng(row))

        Set geometry = placed.ForbiddenFootprint
        markNumber = 0
        For Each obstacle In marks
            AAProgressPulse
            markNumber = markNumber + 1
            If geometry.Overlaps(obstacle) Then _
                AddWarning "Mark/zona " & CStr(markNumber), area, draftIDs(CLng(row))
        Next obstacle

        If hasChanges Then
            Set geometry = placed.CollisionFootprint
            gap = placed.GapH
            If placed.GapV > gap Then gap = placed.GapV
            moved = changed.Exists(CLng(row))
            Set nearby = index.Nearby(occupied, geometry.LeftX, geometry.BottomY, _
                geometry.RightX, geometry.TopY, gap)
            For Each other In nearby
                AAProgressPulse
                ' Pasangan tanpa edit memakai hasil pemeriksaan Process.
                If moved Or changed.Exists(other.DesignIndex) Then
                    If geometry.Overlaps(other.CollisionFootprint) Then
                        AddWarning "Collision", area, draftIDs(CLng(row)), draftIDs(other.DesignIndex)
                    ElseIf Not placed.HasClearance(other) Then
                        AddWarning "Gap kurang", area, draftIDs(CLng(row)), draftIDs(other.DesignIndex)
                    End If
                End If
            Next other
            occupied.Add placed
        End If
    Next row
    If allowanceID <> 0 Then
        If envelope.Width > settings.AreaWidthMM + 2# * AA_FINALIZE_EDGE_MM Or _
           envelope.Height > settings.AreaHeightMM + 2# * AA_FINALIZE_EDGE_MM Then _
            AddWarning "Bentang susunan melebihi ukuran area", area, allowanceID
    End If
    AAProgressStep members.Count, members.Count
End Sub

Private Function ProjectPlacement(ByVal initial As AAPlacement, ByVal movement As Variant, _
                                  ByVal ordinal As Long, ByVal pivotX As Double, _
                                  ByVal pivotY As Double) As AAPlacement
    Dim placed As AAPlacement, bounds As AAGeometry, collision As AAGeometry, mark As AAGeometry
    Dim contour As AAContour, x As Double, y As Double, angle As Double
    ' DesignIndex dipakai sebagai ordinal draft saat mencari tetangga.
    If Not IsEmpty(movement) Then
        x = CDbl(movement(2)): y = CDbl(movement(3)): angle = CDbl(movement(4))
    End If
    Set collision = ProjectGeometry(initial.CollisionFootprint, angle, pivotX, pivotY, x, y)
    Set bounds = ProjectGeometry(initial.Footprint, angle, pivotX, pivotY, x, y)
    If initial.CutIndex < 0 And angle <> 0# Then Set bounds = collision
    Set placed = New AAPlacement
    placed.Configure ordinal, initial.CutIndex, initial.AreaIndex, 0#, 0#, 0#, 0#, bounds
    placed.SetCollisionFootprint collision
    Set mark = initial.ForbiddenFootprint
    If mark Is initial.CollisionFootprint Then
        Set mark = collision
    Else
        Set mark = ProjectGeometry(mark, angle, pivotX, pivotY, x, y)
    End If
    placed.SetForbiddenFootprint mark
    If angle = 0# Then
        placed.SetContourData initial.Contour, initial.GapH, initial.GapV
        placed.SetContourPose initial.ContourDeltaX + x, initial.ContourDeltaY + y
        placed.SetContourGeometry initial.ContourGeometry
    Else
        Set contour = New AAContour
        contour.Capture collision
        placed.SetContourData contour, initial.GapH, initial.GapV
    End If
    Set ProjectPlacement = placed
End Function

Private Function ProjectGeometry(ByVal geometry As AAGeometry, ByVal angle As Double, _
                                 ByVal pivotX As Double, ByVal pivotY As Double, _
                                 ByVal x As Double, ByVal y As Double) As AAGeometry
    If angle <> 0# Then Set geometry = geometry.Rotated(angle, pivotX, pivotY)
    If x <> 0# Or y <> 0# Then Set geometry = geometry.Placed(geometry.LeftX + x, geometry.TopY + y)
    Set ProjectGeometry = geometry
End Function

Private Sub AddWarning(ByVal category As String, ByVal area As Long, _
                       ByVal firstID As Long, Optional ByVal secondID As Long = 0)
    Dim detail As String
    mWarningCount = mWarningCount + 1
    If mWarningCount = 1 Then mFirstID = firstID: mSecondID = secondID
    detail = category & " (area " & CStr(area + 1) & ", /" & CStr(firstID)
    If secondID <> 0 Then detail = detail & " dan /" & CStr(secondID)
    detail = detail & ")."
    If mWarningCount <= AA_FINALIZE_DETAIL_LIMIT Then mDetails = mDetails & vbCrLf & detail
    If AADebugDetailsEnabled Then AADebugWrite "Finalize validation", detail
End Sub

Friend Sub SelectFirstWarning(ByVal draftPage As Page)
    Dim selected As New ShapeRange, item As Shape
    Set item = draftPage.FindShape(StaticID:=mFirstID, Recursive:=False)
    If Not item Is Nothing Then
        If item.Selectable Then selected.Add item
    End If
    If mSecondID <> 0 And mSecondID <> mFirstID Then
        Set item = draftPage.FindShape(StaticID:=mSecondID, Recursive:=False)
        If Not item Is Nothing Then
            If item.Selectable Then selected.Add item
        End If
    End If
    If selected.Count > 0 Then selected.CreateSelection
End Sub
