# CreateDraftsFromCSV — Outlook VBA macro (folder-picker, multi-CSV)

No paths to edit. On run, it pops up a folder picker — choose the folder that
holds your `.oft` template and a `csvs` subfolder. It finds the template, reads
every `.csv` in `csvs`, fills `{email}` and `{password}` from **columns 2 and 3**
(by position, so header names and unused columns don't matter), and saves one
**draft** per row. Nothing is sent — you review and send each one yourself.

## Folder layout

```
AnyFolder\
  template.oft        (any name, just one .oft)
  csvs\
    file1.csv
    file2.csv
    ...
```

## How to use (share this with colleagues)

1. Put a `.oft` template and a `csvs` subfolder together in one folder.
2. In Outlook press **Alt+F11** → **Insert → Module** → paste the code below.
3. Click inside `CreateDraftsFromCSV`, press **F5**.
4. When the picker appears, select your folder from step 1.
5. Drafts appear in the Drafts folder for review. No code editing needed.

## CSV format

- Column 2 = email, column 3 = password. Columns 1 and 4 are ignored.
- The first row of each file is treated as a header and skipped.
- Any password containing a comma or quote must be double-quoted (Excel does this).

## Macro

```vba
Sub CreateDraftsFromCSV()

    ' No paths to edit. When you run it, you pick your working folder.
    ' That folder must contain:
    '   - your .oft template (a single .oft file, any name)
    '   - a subfolder named "csvs" holding your .csv files
    Const CC_SELF As String = ""                 ' your address to CC yourself, or ""
    Const EMAIL_COL As Long = 2                  ' 1-based column: email
    Const PASSWORD_COL As Long = 3               ' 1-based column: password
    Const EMAIL_TAG As String = "{email}"
    Const PASSWORD_TAG As String = "{password}"

    Dim fso As Object, fld As Object, fil As Object, ts As Object
    Dim baseFolder As String, templatePath As String, csvFolder As String
    Dim line As String, fields() As String
    Dim emailVal As String, pwVal As String
    Dim mail As Object, subj As String, body As String
    Dim created As Long, filesDone As Long, isHeader As Boolean

    Set fso = CreateObject("Scripting.FileSystemObject")

    ' --- ask the user to pick the working folder ---
    baseFolder = PickFolder("Select the folder with your .oft template and the 'csvs' folder")
    If baseFolder = "" Then Exit Sub             ' cancelled

    ' --- find the .oft template inside that folder ---
    templatePath = ""
    For Each fil In fso.GetFolder(baseFolder).Files
        If LCase(fso.GetExtensionName(fil.Name)) = "oft" Then
            templatePath = fil.Path: Exit For
        End If
    Next fil
    If templatePath = "" Then
        MsgBox "No .oft template found in:" & vbCrLf & baseFolder, vbExclamation: Exit Sub
    End If

    ' --- find the csvs subfolder ---
    csvFolder = fso.BuildPath(baseFolder, "csvs")
    If Not fso.FolderExists(csvFolder) Then
        MsgBox "No 'csvs' folder found in:" & vbCrLf & baseFolder, vbExclamation: Exit Sub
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
                    isHeader = False                 ' skip header row
                ElseIf Trim(line) <> "" Then
                    fields = ParseCSVLine(line)
                    emailVal = "": pwVal = ""
                    If UBound(fields) >= (EMAIL_COL - 1) Then emailVal = Trim(fields(EMAIL_COL - 1))
                    If UBound(fields) >= (PASSWORD_COL - 1) Then pwVal = fields(PASSWORD_COL - 1)

                    If emailVal <> "" Then
                        Set mail = Application.CreateItemFromTemplate(templatePath)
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


' --- Native folder-picker dialog (no extra software needed) ---
Function PickFolder(prompt As String) As String
    Dim shell As Object, folder As Object
    Set shell = CreateObject("Shell.Application")
    Set folder = shell.BrowseForFolder(0, prompt, 0)
    PickFolder = ""
    If Not folder Is Nothing Then
        On Error Resume Next
        PickFolder = folder.Self.Path
        On Error GoTo 0
    End If
End Function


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
them only on the machine, and delete them once the drafts are sent. This `.md`
(the macro) contains no secrets and is safe to store.