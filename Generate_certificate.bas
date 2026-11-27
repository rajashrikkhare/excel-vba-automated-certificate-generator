
Option Explicit

Sub Generate_Candidate_Certificates()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long

    Dim WordApp As Object
    Dim WordDoc As Object
    Dim WordShape As Object
    Dim WordRange As Object

    Dim TemplatePath As Variant
    Dim OutputFolder As String
    Dim PDFPath As String

    Dim CandidateID As String
    Dim CandidateName As String
    Dim CertificateDate As String
    Dim CertificateID As String

    Dim fso As Object

    On Error GoTo ErrorHandler

    'Select Excel worksheet
    Set ws = ThisWorkbook.ActiveSheet

    'Find last candidate row
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then
        MsgBox "No candidate records found!", vbExclamation
        Exit Sub
    End If

    'STEP 1: Select Word certificate template
    TemplatePath = Application.GetOpenFilename( _
        FileFilter:="Word Documents (*.docx;*.docm;*.doc),*.docx;*.docm;*.doc", _
        Title:="Select Certificate Design Word File")

    If TemplatePath = False Then Exit Sub

    'STEP 2: Select destination folder
    With Application.FileDialog(msoFileDialogFolderPicker)

        .Title = "Select Folder to Save PDF Certificates"

        If .Show <> -1 Then Exit Sub

        OutputFolder = .SelectedItems(1)

    End With

    'Create File System Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    'STEP 3: Open Microsoft Word
    Set WordApp = CreateObject("Word.Application")

    WordApp.Visible = False

    'STEP 4: Process each candidate
    For i = 2 To lastRow

        CandidateID = Trim(CStr(ws.Cells(i, "A").Value))
        CandidateName = Trim(CStr(ws.Cells(i, "B").Value))

        If IsDate(ws.Cells(i, "C").Value) Then
            CertificateDate = Format(ws.Cells(i, "C").Value, "dd-mm-yyyy")
        Else
            CertificateDate = Trim(CStr(ws.Cells(i, "C").Value))
        End If

        CertificateID = Trim(CStr(ws.Cells(i, "D").Value))

        'Skip incomplete records
        If CandidateID <> "" And CandidateName <> "" Then

            'Open a fresh copy of the Word template
            Set WordDoc = WordApp.Documents.Open( _
                FileName:=CStr(TemplatePath), _
                ReadOnly:=True, _
                AddToRecentFiles:=False)

            'Replace placeholders in document text
            Call ReplaceInWordRange(WordDoc.Content, _
                "<<CANDIDATE NAME>>", CandidateName)

            Call ReplaceInWordRange(WordDoc.Content, _
                "<<DATE>>", CertificateDate)

            Call ReplaceInWordRange(WordDoc.Content, _
                "<<CERTIFICATE ID>>", CertificateID)

            'Replace placeholders inside textboxes/shapes
            For Each WordShape In WordDoc.Shapes

                If WordShape.TextFrame.HasText Then

                    Call ReplaceInWordRange( _
                        WordShape.TextFrame.TextRange, _
                        "<<CANDIDATE NAME>>", CandidateName)

                    Call ReplaceInWordRange( _
                        WordShape.TextFrame.TextRange, _
                        "<<DATE>>", CertificateDate)

                    Call ReplaceInWordRange( _
                        WordShape.TextFrame.TextRange, _
                        "<<CERTIFICATE ID>>", CertificateID)

                End If

            Next WordShape

            'Also process textboxes in headers and footers
            Dim Section As Object
            Dim HeaderFooter As Object

            For Each Section In WordDoc.Sections

                For Each HeaderFooter In Section.Headers

                    Call ReplaceInShapes(HeaderFooter, _
                        CandidateName, CertificateDate, CertificateID)

                Next HeaderFooter

                For Each HeaderFooter In Section.Footers

                    Call ReplaceInShapes(HeaderFooter, _
                        CandidateName, CertificateDate, CertificateID)

                Next HeaderFooter

            Next Section

            'STEP 5: Generate PDF filename
            PDFPath = OutputFolder & "\" & CandidateID & "_Certificate.pdf"

            'STEP 6: Export Word document as PDF
            WordDoc.ExportAsFixedFormat _
                OutputFileName:=PDFPath, _
                ExportFormat:=17

            'Close document without saving Word changes
            WordDoc.Close SaveChanges:=False

            Set WordDoc = Nothing

        End If

    Next i

    'STEP 7: Close Word
    WordApp.Quit

    Set WordApp = Nothing
    Set fso = Nothing

    MsgBox "Certificates generated successfully!" & vbCrLf & _
           "Total candidates processed: " & _
           (lastRow - 1) & vbCrLf & _
           "Saved in: " & OutputFolder, vbInformation

    Exit Sub

ErrorHandler:

    On Error Resume Next

    If Not WordDoc Is Nothing Then
        WordDoc.Close SaveChanges:=False
    End If

    If Not WordApp Is Nothing Then
        WordApp.Quit
    End If

    Set WordDoc = Nothing
    Set WordApp = Nothing

    MsgBox "An error occurred:" & vbCrLf & _
           Err.Description, vbCritical

End Sub


'Replace placeholder text in a Word range
Sub ReplaceInWordRange(ByVal WordRange As Object, _
                       ByVal FindText As String, _
                       ByVal ReplaceText As String)

    With WordRange.Find

        .ClearFormatting
        .Replacement.ClearFormatting

        .Text = FindText
        .Replacement.Text = ReplaceText

        .Forward = True
        .Wrap = 1
        .Format = False
        .MatchCase = True
        .MatchWholeWord = False

        .Execute Replace:=2

    End With

End Sub


'Replace placeholders inside header/footer textboxes
Sub ReplaceInShapes(ByVal HeaderFooter As Object, _
                    ByVal CandidateName As String, _
                    ByVal CertificateDate As String, _
                    ByVal CertificateID As String)

    Dim shp As Object

    For Each shp In HeaderFooter.Shapes

        If shp.TextFrame.HasText Then

            Call ReplaceInWordRange( _
                shp.TextFrame.TextRange, _
                "<<CANDIDATE NAME>>", CandidateName)

            Call ReplaceInWordRange( _
                shp.TextFrame.TextRange, _
                "<<DATE>>", CertificateDate)

            Call ReplaceInWordRange( _
                shp.TextFrame.TextRange, _
                "<<CERTIFICATE ID>>", CertificateID)

        End If

    Next shp

End Sub
