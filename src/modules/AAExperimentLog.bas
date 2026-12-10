Option Explicit
Option Private Module

Private Const REG_APP As String = "RinCorelMacros"
Private Const REG_SECTION As String = "AutoAlignExperiment"
Private Const REG_KEY As String = "Enabled"
Private mSequence As Long

Public Function AAExperimentStart() As String
    On Error GoTo Unavailable
    If GetSetting(REG_APP, REG_SECTION, REG_KEY, "0") <> "1" Then Exit Function
    mSequence = mSequence + 1
    AAExperimentStart = Format$(Now, "yyyymmdd-hhnnss") & "-" & _
        Hex$(CLng(CDbl(Timer) * 1000#)) & "-" & CStr(mSequence)
Unavailable:
End Function

Public Function AAExperimentElapsedMS(ByVal started As Double) As Long
    Dim elapsed As Double
    elapsed = CDbl(Timer) - started
    If elapsed < 0# Then elapsed = elapsed + 86400#
    AAExperimentElapsedMS = CLng(elapsed * 1000#)
End Function

Public Sub AAExperimentWrite(ByVal jobID As String, ByVal action As String, _
                             ByVal status As String, ByVal layoutMode As Long, _
                             ByVal modelMode As Long, ByVal designCount As Long, _
                             ByVal cutCount As Long, ByVal started As Double, _
                             ByVal workMS As Long, ByVal readySeconds As Long, _
                             ByVal errorNumber As Long)
    Dim folder As String, elapsedMS As Long, handle As Integer
    Dim path As String, files As Object, newFile As Boolean, opened As Boolean
    If Len(jobID) = 0 Then Exit Sub
    On Error GoTo LogFailed
    elapsedMS = AAExperimentElapsedMS(started)
    folder = Environ$("LOCALAPPDATA")
    If Len(folder) = 0 Then Exit Sub
    Set files = CreateObject("Scripting.FileSystemObject")
    folder = files.BuildPath(folder, REG_APP)
    If Not files.FolderExists(folder) Then files.CreateFolder folder
    folder = files.BuildPath(folder, "AutoAlign")
    If Not files.FolderExists(folder) Then files.CreateFolder folder
    folder = files.BuildPath(folder, "Logs")
    If Not files.FolderExists(folder) Then files.CreateFolder folder
    path = files.BuildPath(folder, "experiment-v1.tsv")
    handle = FreeFile
    Open path For Append Access Write Lock Write As #handle
    opened = True
    newFile = (LOF(handle) = 0)
    If newFile Then Print #handle, Join(Array("job_id", "at_local", "action", "status", _
        "layout_mode", "model_mode", "design_count", "cut_count", "elapsed_ms", _
        "placement_or_grouping_ms", "ready_seconds", "error_number"), vbTab)
    Print #handle, Join(Array(jobID, Format$(Now, "yyyy-mm-dd hh:nn:ss"), action, status, _
        CStr(layoutMode), CStr(modelMode), CStr(designCount), CStr(cutCount), CStr(elapsedMS), _
        CStr(workMS), CStr(readySeconds), CStr(errorNumber)), vbTab)
    Close #handle
    Exit Sub
LogFailed:
    Debug.Print "[AA][Experiment] Log tidak dapat ditulis. Error " & CStr(Err.Number)
    On Error Resume Next
    If opened Then Close #handle
End Sub
