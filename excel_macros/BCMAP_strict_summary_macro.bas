Attribute VB_Name = "Module1"
Option Explicit

'=================================================
' Merge the Signature_Dist sheets from Strict-analyzed files
'=================================================
Sub CreateSummaryWorkbook()

    Dim folderPath As String
    Dim savePath As String
    Dim firstInputFile As String

    Dim fso As Object
    Dim file As Object

    Dim wbSrc As Workbook
    Dim wbDst As Workbook

    Dim wsSrc As Worksheet
    Dim wsDst As Worksheet

    Dim lastRow As Long
    Dim lastCol As Long
    Dim colIndex As Long
    Dim rowIndex As Long

    Dim firstFile As Boolean
    Dim titleName As String
    Dim labelName As String

    '=============================
    ' Select folder
    '=============================
    With Application.FileDialog(msoFileDialogFolderPicker)

        .Title = "Select the folder to process"

        If .Show <> -1 Then Exit Sub

        folderPath = .SelectedItems(1)

    End With

    Set fso = CreateObject("Scripting.FileSystemObject")

    '=============================
    ' Get the name of the first analyzed file
    '=============================
    firstInputFile = Dir(folderPath & "\*_Strict_Analyzed.xlsx")

    If firstInputFile = "" Then

        MsgBox "No analyzed files found.", vbExclamation
        Exit Sub

    End If

    '=============================
    ' Specify the save destination
    '=============================
    savePath = Application.GetSaveAsFilename( _
        InitialFileName:=folderPath & "\" & _
            fso.GetBaseName(firstInputFile) & "_summary.xlsx", _
        FileFilter:="Excel Files (*.xlsx), *.xlsx")

    If savePath = "False" Then Exit Sub

    '=============================
    ' Create the summary workbook
    '=============================
    Set wbDst = Workbooks.Add

    Application.DisplayAlerts = False

    Do While wbDst.Sheets.Count > 1
        wbDst.Sheets(2).Delete
    Loop

    Application.DisplayAlerts = True

    Set wsDst = wbDst.Sheets(1)
    wsDst.Name = "Signature_Dist"

    '=============================
    ' Process files
    '=============================
    firstFile = True

    For Each file In fso.GetFolder(folderPath).Files

        If LCase$(file.Name) Like "*_strict_analyzed.xlsx" Then

            Set wbSrc = Workbooks.Open( _
                file.Path, _
                ReadOnly:=True)

            Set wsSrc = Nothing

            On Error Resume Next
            Set wsSrc = wbSrc.Sheets("Signature_Dist")
            On Error GoTo 0

            If Not wsSrc Is Nothing Then

                lastRow = wsSrc.Cells( _
                    wsSrc.Rows.Count, 1).End(xlUp).Row

                'Copy the category labels (column A) only from the first file
                If firstFile Then

                    wsDst.Range("A1:A" & lastRow).Value = _
                        wsSrc.Range("A1:A" & lastRow).Value

                End If

                colIndex = wsDst.Cells( _
                    1, wsDst.Columns.Count).End(xlToLeft).Column + 1

                'Remove "_Analyzed" from the source file name
                'Keep the .xlsx extension
                titleName = Replace( _
                    file.Name, _
                    "_Analyzed", _
                    "")

                wsDst.Cells(1, colIndex).Value = titleName

                wsDst.Range( _
                    wsDst.Cells(2, colIndex), _
                    wsDst.Cells(lastRow, colIndex) _
                ).Value = _
                wsSrc.Range( _
                    wsSrc.Cells(2, 2), _
                    wsSrc.Cells(lastRow, 2) _
                ).Value

            End If

            Set wsSrc = Nothing

            wbSrc.Close SaveChanges:=False

            firstFile = False

        End If

    Next file

    '=============================
    ' Rename labels and delete unnecessary rows
    '=============================
    lastRow = wsDst.Cells( _
        wsDst.Rows.Count, 1).End(xlUp).Row

    For rowIndex = lastRow To 2 Step -1

        labelName = Trim$(CStr( _
            wsDst.Cells(rowIndex, 1).Value))

        Select Case labelName

            Case "BJ"

                wsDst.Cells(rowIndex, 1).Value = _
                    "Blunt joining"

            Case "1-bpj"

                wsDst.Cells(rowIndex, 1).Value = _
                    "1-bp overlap"

            Case "Junction Insertion"

                wsDst.Cells(rowIndex, 1).Value = _
                    "Junction with insertion"

            Case "Other", "Error"

                wsDst.Rows(rowIndex).Delete

        End Select

    Next rowIndex

    '=============================
    ' Add Sum row
    '=============================
    lastRow = wsDst.Cells( _
        wsDst.Rows.Count, 1).End(xlUp).Row

    lastCol = wsDst.Cells( _
        1, wsDst.Columns.Count).End(xlToLeft).Column

    wsDst.Cells(lastRow + 1, 1).Value = "Sum"

    For colIndex = 2 To lastCol

        wsDst.Cells(lastRow + 1, colIndex).Formula = _
            "=SUM(" & _
            wsDst.Cells(2, colIndex).Address & ":" & _
            wsDst.Cells(lastRow, colIndex).Address & ")"

    Next colIndex

    '=============================
    ' Save
    '=============================
    wbDst.SaveAs _
        Filename:=savePath, _
        FileFormat:=xlOpenXMLWorkbook

    MsgBox _
        "The summary workbook was created successfully.", _
        vbInformation

End Sub
