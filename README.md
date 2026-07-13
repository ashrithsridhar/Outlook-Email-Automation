# CreateDraftsFromCSV — Outlook VBA macro (multi-CSV)

Reads every `.csv` in a `csvs` folder next to your `.oft` template, fills
`{email}` and `{password}` from **columns 2 and 3** (by position, so header
names and unused columns don't matter), and saves one **draft** per row.
Nothing is sent — you review and send each one yourself.

## Folder layout

```
SomeFolder\
  template.oft
  csvs\
    file1.csv
    file2.csv
    ...
```

## How to use

1. In Outlook press **Alt+F11** to open the VBA editor.
2. **Insert → Module**, paste in all the code below.
3. Set `TEMPLATE_PATH` to your `.oft` (the `csvs` folder is found automatically).
4. Put your `.oft` template and a `csvs` folder side by side, drop your CSV files in.
5. Click inside `CreateDraftsFromCSV` and press **F5**. Drafts appear in Drafts.

## CSV format

- Column 2 = email, column 3 = password. Columns 1 and 4 are ignored.
- The first row of each file is treated as a header and skipped.
- Any password containing a comma or quote must be double-quoted in the CSV
  (Excel exports do this automatically).

## Macro

```vba
Sub CreateDraftsFromCSV()

    ' ================= CONFIG - edit these =================
    Const TEMPLATE_PATH As String = "C:\Users\yourname\Documents\template.oft"
    Const CC_SELF As String = ""                 ' your address to CC yourself, or ""
    Const EMAIL_COL As Long = 2                  ' 1-based column number: email
    Const PASSWORD_COL As Long = 3               ' 1-based column number: password
    Const EMAIL_TAG As String = "{email}"        ' tag in template for the email
    Const PASSWORD_TAG As String = "{password}"  ' tag in template for the password
    ' The macro reads every .csv inside a "csvs" folder next to the .oft file.
    ' ======================================================

    Dim fso As Object, fld As Object, fil As Object, ts As Object
    Dim csvFolder As String, line As String
    Dim fields() As String
    Dim emailVal As String, pwVal As String
    Dim mail As Object, subj As String, body As String
    Dim created As Long, filesDone As Long, isHeader As Boolean

    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FileExists(TEMPLATE_PATH) Then
        MsgBox "Template not found:" & vbCrLf & TEMPLATE_PATH, vbExclamation: Exit Sub
    End If

    csvFolder = fso.BuildPath(fso.GetParentFolderName(TEMPLATE_PATH), "csvs")
    If Not fso.FolderExists(csvFolder) Then
        MsgBox "csvs folder not found:" & vbCrLf & csvFolder, vbExclamation: Exit Sub
    End If

    created = 0: filesDone = 0
    Set fld = fso.GetFolder(csvFolder)

    For Each fil In fld.Files
        If LCase(fso.GetExtensionName(fil.Name)) = "csv" Then
            filesDone = filesDone + 1
            Set ts = fso.OpenTextFile(fil.Path, 1)   ' 1 = ForReading
            isHeader = True

            Do While Not ts.AtEndOfStream
                line = ts.ReadLine
                If isHeader Then
                    isHeader = False                 ' skip the header row
                ElseIf Trim(line) <> "" Then
                    fields = ParseCSVLine(line)

                    emailVal = "": pwVal = ""
                    If UBound(fields) >= (EMAIL_COL - 1) Then emailVal = Trim(fields(EMAIL_COL - 1))
                    If UBound(fields) >= (PASSWORD_COL - 1) Then pwVal = fields(PASSWORD_COL - 1)

                    If emailVal <> "" Then
                        Set mail = Application.CreateItemFromTemplate(TEMPLATE_PATH)
                        subj = mail.Subject
                        body = mail.HTMLBody

                        subj = Replace(subj, EMAIL_TAG, emailVal)
                        subj = Replace(subj, PASSWORD_TAG, pwVal)
                        body = Replace(body, EMAIL_TAG, HtmlEncode(emailVal))
                        body = Replace(body, PASSWORD_TAG, HtmlEncode(pwVal))

                        mail.To = emailVal
                        If CC_SELF <> "" Then mail.CC = CC_SELF
                        mail.Subject = subj
                        mail.HTMLBody = body
                        mail.Save                    ' -> Drafts. Does NOT send.
                        created = created + 1
                    End If
                End If
            Loop
            ts.Close
        End If
    Next fil

    MsgBox created & " draft(s) created from " & filesDone & " CSV file(s)." & vbCrLf & _
           "They're in your Drafts folder for review.", vbInformation

End Sub


' --- Splits one CSV line into fields, handling "quoted, fields" ---
Function ParseCSVLine(ByVal line As String) As String()
    Dim result() As String
    Dim count As Long, i As Long
    Dim ch As String, cur As String
    Dim inQuotes As Boolean

    ReDim result(0 To 0)
    count = 0: cur = "": inQuotes = False

    i = 1
    Do While i <= Len(line)
        ch = Mid(line, i, 1)
        If inQuotes Then
            If ch = """" Then
                If i < Len(line) And Mid(line, i + 1, 1) = """" Then
                    cur = cur & """": i = i + 1
                Else
                    inQuotes = False
                End If
            Else
                cur = cur & ch
            End If
        Else
            If ch = """" Then
                inQuotes = True
            ElseIf ch = "," Then
                ReDim Preserve result(0 To count)
                result(count) = cur: count = count + 1: cur = ""
            Else
                cur = cur & ch
            End If
        End If
        i = i + 1
    Loop
    ReDim Preserve result(0 To count)
    result(count) = cur
    ParseCSVLine = result
End Function


' --- Escapes &, <, > so values don't break the HTML body ---
Function HtmlEncode(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    HtmlEncode = s
End Function
```

## Security note

Do **not** commit the CSV files to your repo — they hold real passwords. Keep
them only on the work laptop, and delete them once your drafts are sent. This
`.md` (the macro) contains no secrets and is safe to store.