Option Explicit

Private Const CATALOG_COLUMNS As Long = 5
Private Const CATALOG_TILE_MM As Double = 26#
Private Const CATALOG_GAP_MM As Double = 4#
Private Const CATALOG_MARGIN_MM As Double = 10#
Private Const CATALOG_MAX_PIXELS As Long = 160

Private mFileSystem As Object
Private mTempFolder As String
Private mPaths() As String, mReady() As Boolean
Private mSourceIDs() As Long, mThumbnailIDs() As Long
Private mEntryCount As Long, mDesignCount As Long
Private mEntriesByThumbnail As Object

Private Sub Class_Initialize()
    Set mEntriesByThumbnail = CreateObject("Scripting.Dictionary")
End Sub

Friend Sub Capture(ByVal sourceDoc As Document, ByVal objects As AAObjectStore, ByRef sources() As Shape)
    Dim previousSelection As ShapeRange, previousLayer As Layer
    Dim options As StructExportOptions, palette As StructPaletteOptions, folder As String
    Dim i As Long, errorNumber As Long, errorSource As String, errorText As String
    Dim started As Double

    mEntryCount = objects.Count
    ReDim mPaths(0 To mEntryCount - 1)
    ReDim mReady(0 To mEntryCount - 1)
    ReDim mSourceIDs(0 To mEntryCount - 1)
    ReDim mThumbnailIDs(0 To mEntryCount - 1)
    Set mFileSystem = CreateObject("Scripting.FileSystemObject")
    folder = mFileSystem.BuildPath(mFileSystem.GetSpecialFolder(2).Path, "AA-" & mFileSystem.GetTempName())
    mFileSystem.CreateFolder folder
    mTempFolder = folder
    Set options = New StructExportOptions
    Set palette = New StructPaletteOptions
    options.ImageType = cdrRGBColorImage
    options.MaintainAspect = True
    options.AntiAliasingType = cdrNormalAntiAliasing
    options.Transparent = True
    Set previousSelection = sourceDoc.SelectionRange
    Set previousLayer = sourceDoc.ActiveLayer

    On Error GoTo CaptureFailed
    started = AADebugPerfBegin()
    AAProgressStage "Menyiapkan katalog Design"
    For i = 0 To mEntryCount - 1
        AAProgressPulse
        If objects.RoleAt(i) = AA_ROLE_DESIGN Then
            mDesignCount = mDesignCount + 1
            mSourceIDs(i) = objects.StaticIDAt(i)
            mPaths(i) = mFileSystem.BuildPath(folder, CStr(i) & ".png")
            mReady(i) = TryExportThumbnail(sourceDoc, sources(i), options, palette, mPaths(i))
        End If
    Next i
    GoTo RestoreSelection
CaptureFailed:
    errorNumber = Err.Number: errorSource = Err.Source: errorText = Err.Description
RestoreSelection:
    On Error GoTo 0
    If Not previousLayer Is sourceDoc.ActiveLayer Then previousLayer.Activate
    If previousSelection.Count > 0 Then
        previousSelection.CreateSelection
    Else
        sourceDoc.ClearSelection
    End If
    If errorNumber <> 0 Then Err.Raise errorNumber, errorSource, errorText
    AADebugStageEnd "Draft catalogue capture", started
End Sub

Private Function TryExportThumbnail(ByVal sourceDoc As Document, ByVal design As Shape, _
                                     ByVal options As StructExportOptions, ByVal palette As StructPaletteOptions, _
                                     ByVal path As String) As Boolean
    Dim width As Double, height As Double, pixelsPerUnit As Double, filter As Object
    Dim pixelWidth As Long, pixelHeight As Long
    On Error GoTo ExportUnavailable
    width = design.SizeWidth: height = design.SizeHeight
    If width <= 0# Or height <= 0# Then Exit Function
    If width >= height Then
        pixelsPerUnit = CATALOG_MAX_PIXELS / width
    Else
        pixelsPerUnit = CATALOG_MAX_PIXELS / height
    End If
    pixelWidth = CLng(width * pixelsPerUnit): pixelHeight = CLng(height * pixelsPerUnit)
    If pixelWidth < 1 Then pixelWidth = 1
    If pixelHeight < 1 Then pixelHeight = 1
    options.SizeX = pixelWidth: options.SizeY = pixelHeight
    design.CreateSelection
    Set filter = sourceDoc.ExportEx(path, cdrPNG, cdrSelection, options, palette)
    filter.Transparency = 2 ' Masked area pada filter PNG.
    filter.Finish
    TryExportThumbnail = mFileSystem.FileExists(path)
ExportUnavailable:
End Function

Friend Sub Place(ByVal draftDoc As Document, ByVal settings As AASettings)
    Dim draftPage As Page, catalogueLayer As Layer, previousLayer As Layer
    Dim thumbnail As Shape, options As StructImportOptions
    Dim i As Long, ordinal As Long, rightX As Double, topY As Double, tileRight As Double, tileTop As Double
    Dim frameLeft As Double, frameRight As Double, frameTop As Double, frameBottom As Double
    Dim firstAreaLeft As Double, firstAreaBottom As Double, firstAreaTop As Double
    Dim activeView As ActiveView
    Dim started As Double
    If mDesignCount = 0 Then Exit Sub
    Set draftPage = draftDoc.ActivePage
    Set previousLayer = draftDoc.ActiveLayer
    Set catalogueLayer = draftPage.CreateLayer("AA Draft Design Catalogue")
    catalogueLayer.Printable = False
    Set options = New StructImportOptions
    firstAreaLeft = settings.AreaLeft(draftPage.CenterX, 0)
    firstAreaBottom = settings.AreaBottom(draftPage.CenterY)
    firstAreaTop = firstAreaBottom + settings.AreaHeightMM
    rightX = draftPage.LeftX - CATALOG_MARGIN_MM
    If firstAreaLeft - CATALOG_MARGIN_MM < rightX Then rightX = firstAreaLeft - CATALOG_MARGIN_MM
    topY = draftPage.TopY
    If firstAreaTop > topY Then topY = firstAreaTop
    frameLeft = rightX: frameTop = topY: frameBottom = draftPage.BottomY: frameRight = draftPage.RightX
    If firstAreaBottom < frameBottom Then frameBottom = firstAreaBottom
    If firstAreaLeft + settings.AreaWidthMM > frameRight Then frameRight = firstAreaLeft + settings.AreaWidthMM

    started = AADebugPerfBegin()
    AAProgressStage "Menempatkan katalog Design"
    For i = 0 To mEntryCount - 1
        AAProgressPulse
        If mSourceIDs(i) <> 0 Then
            Set thumbnail = Nothing
            If mReady(i) Then Set thumbnail = ImportThumbnail(draftDoc, catalogueLayer, options, mPaths(i))
            If thumbnail Is Nothing Then Set thumbnail = catalogueLayer.CreateArtisticText(0#, 0#, _
                "Design /" & CStr(mSourceIDs(i)))
            FitThumbnail thumbnail
            ThumbnailPosition ordinal, mDesignCount, rightX, topY, tileRight, tileTop
            thumbnail.RightX = tileRight
            thumbnail.TopY = tileTop
            thumbnail.Name = "Design /" & CStr(mSourceIDs(i))
            mThumbnailIDs(i) = thumbnail.StaticID
            mEntriesByThumbnail.Add mThumbnailIDs(i), i
            If thumbnail.LeftX < frameLeft Then frameLeft = thumbnail.LeftX
            If thumbnail.BottomY < frameBottom Then frameBottom = thumbnail.BottomY
            ordinal = ordinal + 1
        End If
    Next i
    If Not previousLayer Is draftDoc.ActiveLayer Then previousLayer.Activate
    DeleteFiles
    Set activeView = Application.ActiveWindow.ActiveView
    activeView.Type = cdrNormalView
    activeView.ToFitArea frameLeft - CATALOG_GAP_MM, frameTop + CATALOG_GAP_MM, _
        frameRight + CATALOG_GAP_MM, frameBottom - CATALOG_GAP_MM
    AADebugStageEnd "Draft catalogue placement", started
End Sub

Private Function ImportThumbnail(ByVal draftDoc As Document, ByVal targetLayer As Layer, _
                                 ByVal options As StructImportOptions, ByVal path As String) As Shape
    Dim filter As ImportFilter, selected As ShapeRange
    Dim beforeCount As Long, errorNumber As Long, errorText As String
    beforeCount = draftDoc.ActivePage.Shapes.Count
    On Error GoTo ImportFailed
    draftDoc.ClearSelection
    Set filter = targetLayer.ImportEx(path, cdrPNG, options)
    filter.Finish
    Set selected = draftDoc.SelectionRange
    If selected.Count <> 1 Then Err.Raise vbObjectError + 5233, "AADraftCatalog", _
        "Impor thumbnail tidak menghasilkan satu objek draft."
    If selected(1).Type <> cdrBitmapShape Or Not (selected(1).Layer Is targetLayer) Then _
        Err.Raise vbObjectError + 5233, "AADraftCatalog", "Objek thumbnail berada di luar layer katalog."
    Set ImportThumbnail = selected(1)
    Exit Function
ImportFailed:
    errorNumber = Err.Number: errorText = Err.Description
    On Error GoTo 0
    If draftDoc.ActivePage.Shapes.Count <> beforeCount Then Err.Raise errorNumber, "AADraftCatalog", errorText
End Function

Private Sub FitThumbnail(ByVal thumbnail As Shape)
    Dim width As Double, height As Double, factor As Double
    width = thumbnail.SizeWidth: height = thumbnail.SizeHeight
    If width <= 0# Or height <= 0# Then Exit Sub
    If width >= height Then
        factor = CATALOG_TILE_MM / width
    Else
        factor = CATALOG_TILE_MM / height
    End If
    thumbnail.SetSize width * factor, height * factor
End Sub

Private Sub ThumbnailPosition(ByVal ordinal As Long, ByVal count As Long, _
                              ByVal rightX As Double, ByVal topY As Double, _
                              ByRef tileRight As Double, ByRef tileTop As Double)
    Dim row As Long, column As Long, inRow As Long, pitch As Double
    row = ordinal \ CATALOG_COLUMNS
    column = ordinal Mod CATALOG_COLUMNS
    inRow = count - row * CATALOG_COLUMNS
    If inRow > CATALOG_COLUMNS Then inRow = CATALOG_COLUMNS
    pitch = CATALOG_TILE_MM + CATALOG_GAP_MM
    tileRight = rightX - (inRow - column - 1) * pitch
    tileTop = topY - row * pitch
End Sub

Friend Function EntryForThumbnail(ByVal id As Long) As Long
    EntryForThumbnail = -1
    If mEntriesByThumbnail.Exists(id) Then EntryForThumbnail = CLng(mEntriesByThumbnail(id))
End Function

Friend Function ThumbnailForEntry(ByVal draftPage As Page, ByVal index As Long) As Shape
    If mThumbnailIDs(index) = 0 Then Exit Function
    Set ThumbnailForEntry = draftPage.FindShape(StaticID:=mThumbnailIDs(index), Recursive:=False)
End Function

Private Sub DeleteFiles()
    Dim i As Long
    If mFileSystem Is Nothing Then Exit Sub
    On Error Resume Next
    For i = 0 To mEntryCount - 1
        If Len(mPaths(i)) > 0 Then
            If mFileSystem.FileExists(mPaths(i)) Then mFileSystem.DeleteFile mPaths(i)
        End If
    Next i
    If Len(mTempFolder) > 0 Then RmDir mTempFolder
    On Error GoTo 0
End Sub

Private Sub Class_Terminate()
    DeleteFiles
End Sub
