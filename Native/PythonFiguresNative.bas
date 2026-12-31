Attribute VB_Name = "PythonFiguresNative"
Option Explicit
Private busy As Boolean
Private Const SourcePrefix As String = "PythonFigures:v1:"
Private Const SourceTag As String = "PYTHONFIGURES_V1"

Public Sub PFNativeVisible(ByVal control As Office.IRibbonControl, ByRef visible)
    Dim plugin As Office.COMAddIn
    visible = True
    For Each plugin In Application.COMAddIns
        If LCase$(plugin.ProgId) = "pythonfigures.connect" Then
            visible = Not plugin.Connect
            Exit For
        End If
    Next
End Sub

Public Sub PFCommandLabel(ByVal control As Office.IRibbonControl, ByRef result)
    Dim labels As Variant
    labels = Split(control.Tag, "|")
    result = labels(0)
    If CreateObject("Scripting.FileSystemObject").FileExists(Environ$("LOCALAPPDATA") & "\PythonFigures\portuguese.txt") Then result = labels(1)
End Sub

Public Sub PFNativeClick(ByVal control As Office.IRibbonControl)
    Select Case control.Id
        Case "pfNativeDiagnostics": CreateObject("WScript.Shell").Run """" & Environ$("LOCALAPPDATA") & "\PythonFigures\app\FigureStudio.exe"" --diagnostics", 1, False
        Case "pfNativeSeqTable": PFSeqTable
        Case "pfNativeSeqFigure": PFSeqFigure
        Case "pfNativeSeqChart": PFSeqChart
        Case "pfNativeSeqExhibit": PFSeqExhibit
        Case "pfNativeCite": PFCite
        Case "pfNativeUpdate": PFUpdate
        Case "pfNativeManage": PFManage
        Case "pfNativeData": PFFromData
        Case "pfNativeLibrary": PFLibrary
        Case "pfNativeGallery": PFGallery
        Case "pfNativeDefaults": PFDefaults
        Case "pfNativePlot": PFMatplotlib
        Case "pfNativeCircuit": PFSchemdraw
        Case "pfNativeHelp": PFHelp
        Case "pfNativeCopy": PFCopyCode
        Case "pfNativeReplace": PFReplacePNG
    End Select
End Sub

Public Sub PFSeqTable()
    PFReference "SeqTable"
End Sub

Public Sub PFSeqFigure()
    PFReference "SeqFigure"
End Sub

Public Sub PFSeqChart()
    PFReference "SeqChart"
End Sub

Public Sub PFSeqExhibit()
    PFReference "SeqExhibit"
End Sub

Public Sub PFCite()
    PFReference "Cite"
End Sub

Public Sub PFUpdate()
    PFReference "Update"
End Sub

Public Sub PFManage()
    PFReference "Manage"
End Sub

Private Sub PFReference(ByVal action As String)
    Dim root As String, host As Object, kind As String, handle As Long
    On Error GoTo Failed
    Set host = Application
    If InStr(host.Name, "Word") > 0 Then
        kind = "Word"
        handle = host.ActiveWindow.Hwnd
    Else
        If InStr(host.Name, "PowerPoint") > 0 Then
            kind = "PowerPoint"
            action = action & " """ & host.ActivePresentation.Name & """"
        Else
            kind = "Excel"
            handle = host.Hwnd
        End If
    End If
    root = Environ$("LOCALAPPDATA") & "\PythonFigures\app\"
    If Not CreateObject("Scripting.FileSystemObject").FileExists(root & "native-editor-1.5.1.txt") Then Err.Raise 5, , "Run PrepareEditor.cmd from the 1.5.1 package first."
    CreateObject("WScript.Shell").Run """" & root & "FigureStudio.exe"" --office " & kind & " " & CStr(handle) & " " & action, 1, False
    Exit Sub
Failed:
    MsgBox Err.Description, vbInformation, "Python Figures"
End Sub

Public Sub PFFromData()
    RenderPicture "Data"
End Sub

Public Sub PFLibrary()
    RenderPicture "Library"
End Sub

Private Sub SaveSelection(ByVal cellsRange As Object, ByVal folder As String)
    Dim values As Variant, r As Long, c As Long, txt As String, output As Object
    If TypeName(cellsRange) <> "Range" Then Err.Raise 5, , "Select cells first."
    If cellsRange.Areas.Count <> 1 Or cellsRange.Rows.Count > 1000 Or cellsRange.Columns.Count > 32 Then Err.Raise 5, , "Select one range up to 1,000 rows by 32 columns."
    If cellsRange.Rows.Count < 2 Or cellsRange.Columns.Count < 2 Then Exit Sub
    values = cellsRange.Value2
    Set output = CreateObject("ADODB.Stream")
    output.Type = 2
    output.Charset = "utf-8"
    output.Open
    For r = 1 To UBound(values, 1)
        For c = 1 To UBound(values, 2)
            If IsError(values(r, c)) Then Err.Raise 5, , "Resolve Excel errors before importing."
            If c > 1 Then output.WriteText vbTab
            txt = CStr(values(r, c))
            If VarType(values(r, c)) = vbDouble Then txt = Trim$(Str$(values(r, c)))
            output.WriteText """" & Replace(txt, """", """""") & """"
        Next c
        output.WriteText vbCrLf
    Next r
    output.SaveToFile folder & "\selection.tsv", 2
    output.Close
End Sub

Public Sub PFGallery()
    RenderPicture "Gallery"
End Sub

Public Sub PFDefaults()
    Dim root As String
    On Error GoTo Failed
    root = Environ$("LOCALAPPDATA") & "\PythonFigures\app\"
    If Not CreateObject("Scripting.FileSystemObject").FileExists(root & "native-editor-1.5.1.txt") Then
        Err.Raise 5, , "Run PrepareEditor.cmd from the 1.5.1 package first."
    End If
    CreateObject("WScript.Shell").Run """" & root & "FigureStudio.exe"" --defaults", 1, False
    Exit Sub
Failed:
    MsgBox Err.Description, vbInformation, "Python Figures"
End Sub

Public Sub PFHelp()
    Dim guide As String
    On Error GoTo Failed
    guide = Environ$("LOCALAPPDATA") & "\PythonFigures\app\Help.html"
    If Not CreateObject("Scripting.FileSystemObject").FileExists(guide) Then
        Err.Raise 5, , "Run PrepareEditor.cmd from the latest Python Figures ZIP to install the offline guide."
    End If
    CreateObject("Shell.Application").ShellExecute guide, "", "", "open", 1
    Exit Sub
Failed:
    MsgBox Err.Description, vbInformation, "Python Figures"
End Sub

Public Sub PFMatplotlib()
    RenderPicture "Matplotlib"
End Sub

Public Sub PFSchemdraw()
    RenderPicture "Schemdraw"
End Sub

Public Sub PFCopyCode()
    RenderPicture "Copy"
End Sub

Public Sub PFReplacePNG()
    RenderPicture "Replace"
End Sub

Public Function PFNativeVersion() As String
    PFNativeVersion = "Python Figures 1.5.1 - " & Application.Name
End Function

Private Function Encoded(ByVal node As Object, ByVal kind As String, ByRef bytes() As Byte) As String
    node.DataType = kind
    node.nodeTypedValue = bytes
    Encoded = Replace(Replace(node.Text, vbCr, ""), vbLf, "")
End Function

Private Sub RestoreSource(ByVal pic As Object, ByVal slides As Boolean, ByVal path As String)
    Dim node As Object, data As String, bytes() As Byte, handle As Integer
    Set node = CreateObject("MSXML2.DOMDocument.6.0").createElement("source")
    data = pic.Title
    If Left$(data, Len(SourcePrefix)) = SourcePrefix Then
        node.DataType = "bin.base64"
        node.Text = Mid$(data, Len(SourcePrefix) + 1)
    ElseIf slides Then
        data = pic.Tags.Item(SourceTag)
        If Len(data) = 0 Then Exit Sub
        node.DataType = "bin.hex"
        node.Text = data
    Else
        Exit Sub
    End If
    bytes = node.nodeTypedValue
    handle = FreeFile
    On Error GoTo WriteFailed
    Open path For Binary Access Write As #handle
    Put #handle, , bytes
    Close #handle
    Exit Sub
WriteFailed:
    On Error Resume Next
    Close #handle
    On Error GoTo 0
    Err.Raise 5, , "Could not restore the embedded script."
End Sub

Private Sub EmbedSource(ByVal pic As Object, ByVal slides As Boolean, ByVal path As String)
    Dim node As Object, bytes() As Byte, handle As Integer, data As String
    Set node = CreateObject("MSXML2.DOMDocument.6.0").createElement("source")
    handle = FreeFile
    On Error GoTo ReadFailed
    Open path For Binary Access Read As #handle
    ReDim bytes(0 To LOF(handle) - 1)
    Get #handle, , bytes
    Close #handle
    On Error GoTo 0
    data = SourcePrefix & Encoded(node, "bin.base64", bytes)
    pic.Title = data
    If pic.Title <> data Then Err.Raise 5, , "Office did not preserve the entire Python script."
    If slides Then pic.Tags.Add SourceTag, UCase$(Encoded(node, "bin.hex", bytes))
    Exit Sub
ReadFailed:
    On Error Resume Next
    Close #handle
    On Error GoTo 0
    Err.Raise 5, , "Could not read the updated script."
End Sub

Private Sub RenderPicture(ByVal mode As String)
    Dim host As Object, target As Object, oldPic As Object, pic As Object
    Dim page As Object, cell As Object, fs As Object, shell As Object
    Dim isWord As Boolean, isSlides As Boolean, replacing As Boolean, undo As Boolean
    Dim editor As String, root As String, folder As String, pictureFile As String
    Dim status As Long, widthPt As Single, maxW As Single, maxH As Single
    Dim x As Single, y As Single, heightPt As Single, working As Boolean
    Dim sourcePath As String, pending As Boolean
    Dim msg As String, chosen As Object
    If busy Then Exit Sub
    busy = True
    On Error GoTo Failed
    Set host = Application
    isWord = InStr(host.Name, "Word") > 0
    isSlides = InStr(host.Name, "PowerPoint") > 0
    replacing = (mode = "Replace" Or mode = "Copy")
    maxW = 1400
    maxH = 1400
    If isWord Then
        If host.Documents.Count = 0 Then Err.Raise 5, , "Open a document first."
        Set target = host.Selection.Range.Duplicate
        If replacing Then
            If target.InlineShapes.Count <> 1 Then Err.Raise 5, , "Select one inline picture."
            Set oldPic = target.InlineShapes(1)
            If oldPic.Type <> 3 And oldPic.Type <> 17 Then Err.Raise 5, , "Select one embedded picture."
            Set target = oldPic.Range.Duplicate
        End If
        target.Collapse 0
        Set page = target.Sections(1).PageSetup
        maxW = page.TextColumns(1).Width
        maxH = page.PageHeight - page.TopMargin - page.BottomMargin
        If target.Information(12) Then
            Set cell = target.Cells(1)
            maxW = cell.Width - cell.LeftPadding - cell.RightPadding
        End If
    ElseIf isSlides Then
        If host.Presentations.Count = 0 Then Err.Raise 5, , "Open a presentation first."
        If host.ActivePresentation.Slides.Count = 0 Then Err.Raise 5, , "Add a slide first."
        Set target = host.ActiveWindow.View.Slide
        Set page = host.ActivePresentation.PageSetup
        maxW = page.SlideWidth
        maxH = page.SlideHeight
        If replacing Then
            If host.ActiveWindow.Selection.Type <> 2 Then Err.Raise 5, , "Select one picture."
            Set chosen = host.ActiveWindow.Selection.ShapeRange
        End If
    Else
        If host.Workbooks.Count = 0 Then Err.Raise 5, , "Open a workbook first."
        Set target = host.ActiveSheet
        If TypeName(target) <> "Worksheet" Then Err.Raise 5, , "Select a worksheet first."
        If replacing Then
            On Error Resume Next
            Set chosen = host.Selection.ShapeRange
            On Error GoTo Failed
            If chosen Is Nothing Then Err.Raise 5, , "Select one picture."
        Else
            x = host.ActiveCell.Left
            y = host.ActiveCell.Top
        End If
    End If
    If replacing And Not isWord Then
        If chosen.Count <> 1 Then Err.Raise 5, , "Select one picture."
        Set oldPic = chosen.Item(1)
        If oldPic.Type <> 13 And oldPic.Type <> 28 Then Err.Raise 5, , "Select one embedded picture."
        x = oldPic.Left
        y = oldPic.Top
    End If
    Set fs = CreateObject("Scripting.FileSystemObject")
    root = Environ$("LOCALAPPDATA") & "\PythonFigures"
    editor = root & "\app\FigureStudio.exe"
    If Not fs.FileExists(editor) Or Not fs.FileExists(root & "\python313\ready.txt") Then
        Err.Raise 5, , "Run PrepareEditor.cmd from the Python Figures package once on this PC."
    End If
    If Not fs.FileExists(root & "\app\native-editor-1.5.1.txt") Then
        Err.Raise 5, , "Run PrepareEditor.cmd from the updated native ZIP before editing figures."
    End If
    folder = fs.BuildPath(fs.GetSpecialFolder(2), "PF-" & fs.GetTempName)
    fs.CreateFolder folder
    working = True
    If mode = "Data" And Not isWord And Not isSlides Then SaveSelection host.Selection, folder
    sourcePath = folder & "\figure.txt"
    If replacing Then RestoreSource oldPic, isSlides, sourcePath
    Set shell = CreateObject("WScript.Shell")
    status = shell.Run("""" & editor & """ """ & folder & """ " & mode, 1, True)
    If status = 1 Then GoTo Finish
    If mode = "Copy" And status = 0 Then GoTo Finish
    pictureFile = folder & "\figure.png"
    If fs.FileExists(folder & "\figure.svg") Then pictureFile = folder & "\figure.svg"
    If status <> 0 Or Not fs.FileExists(pictureFile) Then Err.Raise 5, , "The editor did not return an image."
    If Not fs.FileExists(sourcePath) Then Err.Raise 5, , "Update the editor by running PrepareEditor.cmd from the new ZIP."
    If replacing Then
        widthPt = oldPic.Width
    Else
        widthPt = 120 * 72 / 25.4
    End If
    If Not replacing And widthPt > maxW Then widthPt = maxW
    If isWord Then
        host.UndoRecord.StartCustomRecord "Python Figures"
        undo = True
        Set pic = target.InlineShapes.AddPicture(pictureFile, False, True, target)
    Else
        Set pic = target.Shapes.AddPicture(pictureFile, 0, -1, x, y, -1, -1)
    End If
    pending = True
    EmbedSource pic, isSlides, sourcePath
    pic.LockAspectRatio = -1
    pic.Width = widthPt
    If Not replacing And pic.Height > maxH Then pic.Height = maxH
    If replacing Then
        pic.AlternativeText = oldPic.AlternativeText
    Else
        pic.AlternativeText = "Python figure"
    End If
    If isSlides And Not replacing Then
        pic.Left = (maxW - pic.Width) / 2
        pic.Top = (maxH - pic.Height) / 2
    End If
    If replacing Then oldPic.Delete
    pending = False
    If isWord Then
        pic.Range.Select
    Else
        pic.Select
    End If
Finish:
    On Error Resume Next
    If pending Then pic.Delete
    If undo Then host.UndoRecord.EndCustomRecord
    If working Then fs.DeleteFolder folder, True
    busy = False
    If Len(msg) > 0 Then MsgBox msg, vbInformation, "Python Figures"
    Exit Sub
Failed:
    msg = Err.Description
    Resume Finish
End Sub
