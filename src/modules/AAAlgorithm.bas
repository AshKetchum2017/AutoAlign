Option Explicit
Option Private Module

Private Const AA_SHAPE_ROW_TOLERANCE_MM As Double = 1#

Public Const AA_MODE_DENSE As Long = 1
Public Const AA_MODE_STRAIGHT As Long = 2
Public Const AA_MODE_ZIGZAG As Long = 3
Public Const AA_MODE_AUTO As Long = 4
Public Const AA_MODE_MINIMUM As Long = 4
Public Const AA_MODE_MEDIUM As Long = 5
Public Const AA_MODEL_CUSTOM As Long = 1
Public Const AA_MODEL_KISS_A As Long = 2
Public Const AA_MODEL_DIE_A As Long = 3
Public Const AA_ROLE_DESIGN As String = "Design"
Public Const AA_ROLE_CUT_LINE As String = "Cut Line"

Public Const AA_ROTATION_AUTO As Long = 0
Public Const AA_ROTATION_NONE As Long = 1
Public Const AA_ROTATION_HALF As Long = 2
Public Const AA_ROTATION_QUARTER As Long = 3
Public Const AA_ROTATION_90_270 As Long = 4

' Bit ke-n menyatakan sudut n*45 derajat relatif terhadap sumber.
Public Function AARotationMask(ByVal mode As Long) As Long
    Select Case mode
        Case AA_ROTATION_AUTO: AARotationMask = 255
        Case AA_ROTATION_NONE: AARotationMask = 1
        Case AA_ROTATION_HALF: AARotationMask = 17
        Case AA_ROTATION_QUARTER: AARotationMask = 85
        Case AA_ROTATION_90_270: AARotationMask = 68
        Case Else: Err.Raise vbObjectError + 5420, "AutoAlign", "Pilihan rotasi tidak valid."
    End Select
End Function

Public Function AARotationText(ByVal mode As Long) As String
    Select Case mode
        Case AA_ROTATION_AUTO: AARotationText = "Otomatis"
        Case AA_ROTATION_NONE: AARotationText = "Tanpa rotasi"
        Case AA_ROTATION_HALF: AARotationText = "0 / 180"
        Case AA_ROTATION_QUARTER: AARotationText = "Kelipatan 90"
        Case AA_ROTATION_90_270: AARotationText = "90 / 270"
        Case Else: Err.Raise vbObjectError + 5420, "AutoAlign", "Pilihan rotasi tidak valid."
    End Select
End Function

Public Function AARotationAllowed(ByVal mask As Long, ByVal angle As Double) As Boolean
    Dim normalized As Double, slot As Long
    ' Otomatis tidak memperluas/mengubah sudut yang dihasilkan planner.
    If mask = 255 Then AARotationAllowed = True: Exit Function
    normalized = angle - 360# * Int(angle / 360#)
    slot = CLng(normalized / 45#)
    If Abs(normalized - CDbl(slot) * 45#) > 0.00000001 Then Exit Function
    slot = slot Mod 8
    AARotationAllowed = ((mask And CLng(2 ^ slot)) <> 0)
End Function

Public Sub AAOrderPlacementPair(ByVal designShape As Shape, ByVal cutShape As Shape)
    Dim designLayer As Layer
    Dim cutLayer As Layer

    Set designLayer = designShape.Layer
    Set cutLayer = cutShape.Layer
    If AAIsNumberedLayer(designLayer.Name) And AAIsNumberedLayer(cutLayer.Name) Then
        If Val(Mid$(cutLayer.Name, 7)) < Val(Mid$(designLayer.Name, 7)) Then
            designShape.MoveToLayer cutLayer
            cutShape.MoveToLayer designLayer
            If designShape.Layer.Index <> cutLayer.Index Or _
                cutShape.Layer.Index <> designLayer.Index Then Err.Raise _
                vbObjectError + 5316, "AAOrderPlacementPair", _
                "Pertukaran layer Design dan Cut Line tidak selesai."
        End If
    ElseIf cutLayer.Index > designLayer.Index Then
        cutLayer.MoveAbove designLayer
    End If
    If cutShape.Layer.Index = designShape.Layer.Index Then
        If Not cutShape.OrderIsInFrontOf(designShape) Then _
            cutShape.OrderFrontOf designShape
    End If
End Sub

Private Function AAIsNumberedLayer(ByVal layerName As String) As Boolean
    Dim numberText As String

    If LCase$(Left$(layerName, 6)) <> "layer " Then Exit Function
    numberText = Mid$(layerName, 7)
    If Len(numberText) = 0 Then Exit Function
    AAIsNumberedLayer = Not (numberText Like "*[!0-9]*")
End Function

Public Sub AABuildShapeRowOrder(ByVal selectedShapes As ShapeRange, _
                                ByVal sourceUnit As cdrUnit, ByRef order() As Long)
    Dim leftX() As Double, centerY() As Double, staticIDs() As Long
    Dim selectedShape As Shape
    Dim x As Double, y As Double, width As Double, height As Double
    Dim itemCount As Long, i As Long, j As Long, candidate As Long
    Dim firstInRow As Long, lastInRow As Long, rowY As Double

    itemCount = selectedShapes.Count
    ReDim order(1 To itemCount)
    order(1) = 1
    If itemCount = 1 Then Exit Sub
    ReDim leftX(1 To itemCount)
    ReDim centerY(1 To itemCount)
    ReDim staticIDs(1 To itemCount)
    For i = 1 To itemCount
        AAProgressPulse
        Set selectedShape = selectedShapes(i)
        selectedShape.GetBoundingBox x, y, width, height
        leftX(i) = Application.ConvertUnits(x, sourceUnit, cdrMillimeter)
        centerY(i) = Application.ConvertUnits(y + height / 2#, sourceUnit, cdrMillimeter)
        staticIDs(i) = CLng(selectedShape.StaticID)
        order(i) = i
    Next i

    ' Y tertinggi menetapkan awal tiap baris. Posisi sama memakai StaticID
    ' agar urutan tetap konsisten meskipun urutan SelectionRange berbeda.
    For i = 2 To itemCount
        AAProgressPulse
        candidate = order(i)
        j = i - 1
        Do While j >= 1
            If centerY(order(j)) > centerY(candidate) Then Exit Do
            If centerY(order(j)) = centerY(candidate) Then
                If staticIDs(order(j)) <= staticIDs(candidate) Then Exit Do
            End If
            order(j + 1) = order(j)
            j = j - 1
        Loop
        order(j + 1) = candidate
    Next i

    firstInRow = 1
    Do While firstInRow <= itemCount
        rowY = centerY(order(firstInRow))
        lastInRow = firstInRow
        Do While lastInRow < itemCount
            ' Cadangan 1e-9 mm hanya mengatasi pembulatan konversi tepat 1 mm.
            If rowY - centerY(order(lastInRow + 1)) > _
                AA_SHAPE_ROW_TOLERANCE_MM + 0.000000001 Then Exit Do
            lastInRow = lastInRow + 1
        Loop
        For i = firstInRow + 1 To lastInRow
            AAProgressPulse
            candidate = order(i)
            j = i - 1
            Do While j >= firstInRow
                If leftX(order(j)) < leftX(candidate) Then Exit Do
                If leftX(order(j)) = leftX(candidate) Then
                    If centerY(order(j)) > centerY(candidate) Then Exit Do
                    If centerY(order(j)) = centerY(candidate) Then
                        If staticIDs(order(j)) <= staticIDs(candidate) Then Exit Do
                    End If
                End If
                order(j + 1) = order(j)
                j = j - 1
            Loop
            order(j + 1) = candidate
        Next i
        firstInRow = lastInRow + 1
    Loop
End Sub

Public Sub AAOrderGroupMembers(ByVal groupShape As Shape, ByVal plannedMembers As Collection)
    Dim member As Shape
    Dim previous As Shape
    Dim parent As Shape
    Dim memberCount As Long
    Dim i As Long

    If plannedMembers Is Nothing Then Err.Raise vbObjectError + 5209, _
        "AAOrderGroupMembers", "Urutan object dari rencana tidak tersedia."
    memberCount = plannedMembers.Count
    If groupShape.Shapes.Count <> memberCount Then Err.Raise vbObjectError + 5209, _
        "AAOrderGroupMembers", "Jumlah anggota group tidak sesuai dengan rencana."

    ' Koleksi anggota mengikuti urutan yang disiapkan untuk group.
    For i = 1 To memberCount
        Set member = plannedMembers(i)
        Set parent = member.ParentGroup
        If parent Is Nothing Then Err.Raise vbObjectError + 5206, _
            "AAOrderGroupMembers", "Anggota keluar dari group setelah pengurutan Z-Order."
        If Not (parent Is groupShape) Then Err.Raise vbObjectError + 5206, _
            "AAOrderGroupMembers", "Anggota masuk ke group lain setelah pengurutan Z-Order."
    Next i

    If memberCount < 2 Then Exit Sub
    Set previous = plannedMembers(1)
    For i = 2 To memberCount
        Set member = plannedMembers(i)
        If Not member.OrderIsInFrontOf(previous) Then member.OrderFrontOf previous
        Set parent = member.ParentGroup
        If parent Is Nothing Then Err.Raise vbObjectError + 5206, _
            "AAOrderGroupMembers", "Anggota keluar dari group setelah pengurutan Z-Order."
        If Not (parent Is groupShape) Then Err.Raise vbObjectError + 5206, _
            "AAOrderGroupMembers", "Anggota masuk ke group lain setelah pengurutan Z-Order."
        If Not member.OrderIsInFrontOf(previous) Then Err.Raise vbObjectError + 5207, _
            "AAOrderGroupMembers", "Urutan Z-Order anggota group tidak sesuai."
        Set previous = member
    Next i
End Sub
