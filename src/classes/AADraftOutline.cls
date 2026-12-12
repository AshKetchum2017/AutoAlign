Option Explicit

Private Const AA_OUTLINE_TOLERANCE_MM As Double = 0.0005
Private Const AA_RADIANS_PER_DEGREE As Double = 0.0174532925199433
Private mElements() As CurveElement
Private mClosed() As Boolean
Private mAngle As Double

' Dipanggil sekali per sumber, sebelum proxy ditempatkan dalam draft (mm).
Friend Sub Capture(ByVal proxy As Shape)
    Dim outline As Curve, paths As SubPaths, i As Long
    Set outline = proxy.DisplayCurve
    mElements = outline.GetCurveInfo()
    Set paths = outline.SubPaths
    ReDim mClosed(1 To paths.Count)
    For i = 1 To paths.Count
        mClosed(i) = paths(i).Closed
    Next i
    mAngle = proxy.RotationAngle
End Sub

Friend Function Matches(ByVal proxy As Shape, ByVal unit As cdrUnit) As Boolean
    Dim outline As Curve, paths As SubPaths, elements() As CurveElement
    Dim radians As Double, mmPerUnit As Double, i As Long
    Set outline = proxy.DisplayCurve
    If outline Is Nothing Then Exit Function
    Set paths = outline.SubPaths
    If paths.Count <> UBound(mClosed) Then Exit Function
    For i = 1 To paths.Count
        If paths(i).Closed <> mClosed(i) Then Exit Function
    Next i
    elements = outline.GetCurveInfo()
    radians = (proxy.RotationAngle - mAngle) * AA_RADIANS_PER_DEGREE
    mmPerUnit = Application.ConvertUnits(1#, unit, cdrMillimeter)
    Matches = SameElements(elements, mmPerUnit, Cos(radians), Sin(radians))
End Function

Private Function SameElements(ByRef elements() As CurveElement, ByVal mmPerUnit As Double, _
                              ByVal cosine As Double, ByVal sine As Double) As Boolean
    Dim start As Long, referenceStart As Long, i As Long, j As Long
    Dim x As Double, y As Double, referenceX As Double, referenceY As Double
    start = LBound(elements): referenceStart = LBound(mElements)
    If UBound(elements) - start <> UBound(mElements) - referenceStart Then Exit Function
    ' Origin pada node pertama menghilangkan translasi. Rotasi balik vektor
    ' ke orientasi awal juga berlaku untuk handle dan lintasan lain.
    For i = start To UBound(elements)
        j = referenceStart + i - start
        If elements(i).ElementType <> mElements(j).ElementType Then Exit Function
        x = (elements(i).PositionX - elements(start).PositionX) * mmPerUnit
        y = (elements(i).PositionY - elements(start).PositionY) * mmPerUnit
        referenceX = mElements(j).PositionX - mElements(referenceStart).PositionX
        referenceY = mElements(j).PositionY - mElements(referenceStart).PositionY
        If Abs(cosine * x + sine * y - referenceX) > AA_OUTLINE_TOLERANCE_MM Or _
           Abs(cosine * y - sine * x - referenceY) > AA_OUTLINE_TOLERANCE_MM Then Exit Function
    Next i
    SameElements = True
End Function
