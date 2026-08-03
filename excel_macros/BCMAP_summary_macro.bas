Attribute VB_Name = "Module1"
Option Explicit

'=================================================
' Merge the Signature_Dist, MH_Length_Dist, and Deletion_Length_Dist sheets from analyzed files
'=================================================

Sub CreateSummaryWorkbook()

    Dim folderPath As String
    Dim savePath As Variant
    Dim firstInputFile As String

    Dim fso As Object
    Dim file As Object

    Dim wbSrc As Workbook
    Dim wbDst As Workbook

    Dim wsSrc As Worksheet
    Dim wsDst As Worksheet

    Dim sheetNames As Variant

    Dim i As Long
    Dim colIndex As Long
    Dim lastRow As Long
    Dim lastCol As Long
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
    firstInputFile = Dir(folderPath & "\*_Analyzed.xlsx")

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

    If VarType(savePath) = vbBoolean Then Exit Sub

    '=============================
    ' Create the summary workbook
    '=============================
    Set wbDst = Workbooks.Add

    sheetNames = Array( _
        "Signature_Dist", _
        "MH_Length_Dist", _
        "Deletion_Length_Dist")

    Application.DisplayAlerts = False

    Do While wbDst.Sheets.Count > 1
        wbDst.Sheets(2).Delete
    Loop

    Application.DisplayAlerts = True

    For i = LBound(sheetNames) To UBound(sheetNames)

        wbDst.Sheets.Add After:=wbDst.Sheets(wbDst.Sheets.Count)

        wbDst.Sheets(wbDst.Sheets.Count).Name = sheetNames(i)

    Next i

    Application.DisplayAlerts = False
    wbDst.Sheets(1).Delete
    Application.DisplayAlerts = True

    '=============================
    ' Process files
    '=============================
    firstFile = True

    For Each file In fso.GetFolder(folderPath).Files

        If LCase$(file.Name) Like "*_analyzed.xlsx" Then

            Set wbSrc = Workbooks.Open( _
                file.Path, _
                ReadOnly:=True)

            For i = LBound(sheetNames) To UBound(sheetNames)

                Set wsSrc = Nothing

                On Error Resume Next
                Set wsSrc = wbSrc.Sheets(sheetNames(i))
                On Error GoTo 0

                If Not wsSrc Is Nothing Then

                    Set wsDst = wbDst.Sheets(sheetNames(i))

                    lastRow = wsSrc.Cells( _
                        wsSrc.Rows.Count, 1).End(xlUp).Row

                    'Copy column A (only on the first pass)
                    If firstFile Then

                        wsDst.Range("A1:A" & lastRow).Value = _
                            wsSrc.Range("A1:A" & lastRow).Value

                    End If

                    colIndex = wsDst.Cells( _
                        1, wsDst.Columns.Count).End(xlToLeft).Column + 1

                    titleName = Replace(file.Name, "_Analyzed", "")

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

            Next i

            wbSrc.Close SaveChanges:=False

            firstFile = False

        End If

    Next file

    '=============================
    ' Post-processing of Signature_Dist
    '=============================
    Set wsDst = wbDst.Sheets("Signature_Dist")

    lastRow = wsDst.Cells( _
        wsDst.Rows.Count, 1).End(xlUp).Row

    'Delete the Other and Error rows by label
    For rowIndex = lastRow To 2 Step -1

        labelName = Trim$(CStr( _
            wsDst.Cells(rowIndex, 1).Value))

        If labelName = "Other" Or _
           labelName = "Error" Then

            wsDst.Rows(rowIndex).Delete

        End If

    Next rowIndex

    'Rename the category labels
    lastRow = wsDst.Cells( _
        wsDst.Rows.Count, 1).End(xlUp).Row

    For rowIndex = 2 To lastRow

        labelName = Trim$(CStr( _
            wsDst.Cells(rowIndex, 1).Value))

        Select Case labelName

            Case "BJ/1-bpj"

                wsDst.Cells(rowIndex, 1).Value = _
                    "Blunt joining/1-bp overlap"

            Case ">=2-bpj w/o M"

                wsDst.Cells(rowIndex, 1).Value = _
                    ChrW(&H2265) & _
                    "2-bp microhomology without mismatches"

            Case ">=3-bpj w M"

                wsDst.Cells(rowIndex, 1).Value = _
                    ChrW(&H2265) & _
                    "3-bp microhomology with mismatches"

            Case "Junction Insertion"

                wsDst.Cells(rowIndex, 1).Value = _
                    "Junction with insertion"

        End Select

    Next rowIndex

    'Sum row for Signature_Dist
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
    ' Sum row for MH_Length_Dist
    '=============================
    Set wsDst = wbDst.Sheets("MH_Length_Dist")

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
    ' Sum row for Deletion_Length_Dist
    '=============================
    Set wsDst = wbDst.Sheets("Deletion_Length_Dist")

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
        Filename:=CStr(savePath), _
        FileFormat:=xlOpenXMLWorkbook

    MsgBox "The summary workbook was created successfully.", vbInformation

End Sub

