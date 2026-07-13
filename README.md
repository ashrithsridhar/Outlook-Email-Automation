# Outlook-Email-Automation

# CreateDraftsFromCSV — Outlook VBA macro

Opens a formatted `.oft` template, fills `{placeholders}` from a CSV, and saves
one **draft** per row. Nothing is sent — you review and send each one yourself.
No Python, no installs, no admin rights.

## How to use

1. In Outlook press **Alt+F11** to open the VBA editor.
2. **Insert → Module**, then paste in all the code below.
3. Edit the CONFIG lines (paths, email column, CC).
4. Click inside `CreateDraftsFromCSV` and press **F5** to run.
5. Drafts appear in your Drafts folder for review.

## CSV format

- Header row must be exactly: `email,password` (no space after the comma).
- One row per recipient, e.g. `alice@corp.com,Xy7$kp2Q`
- Wrap any field containing a comma or quote in double quotes.

## Template

- Save your message as **Outlook Template (\*.oft)** with the To/CC fields cleared.
- Placeholders like `{email}` and `{password}` must be intact plain text
  (retype in one pass if a tag fails to replace; apply coloring afterward).

## Macro

```vba
' =====================================================================
'  CreateDraftsFromCSV  -  Outlook VBA macro
'  Fills a .oft template from a CSV and saves one DRAFT per row.
'  Nothing is sent -- you review & send each one yourself.
' =====================================================================

Sub CreateDraftsFromCSV()

    ' ================= CONFIG - edit these =================
    Const CSV_PATH As String = "C:\Users\YOURNAME\Documents\recipients.csv"
    Const TEMPLATE_PATH As String = "C:\Users\YOURNAME\Documents\template.oft"
    Const EMAIL_COLUMN As String = "email"   ' CSV column with the To: address
    Const CC_SELF As String = ""             ' your address to CC yourself, or ""
    Const PH_OPEN As String = "{"            ' placeholder start, e.g. {name}
    Const PH_CLOSE As String = "}"           ' placeholder end
    ' ======================================================

    Dim fso As Object, ts As Object
    Dim headers() As String, fields() As String
    Dim line As String
    Dim i As Long, emailIdx As Long, created As Long
    Dim mail As Object
    Dim subj As String, body As String
    Dim token As String, val As String, toAddr As String

    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FileExists(CSV_PATH) Then
        MsgBox "CSV not found:" & vbCrLf & CSV_PATH, vbExclamation: Exit Sub
    End If
    If Not fso.FileExists(TEMPLATE_PATH) Then
        MsgBox "Template not found:" & vbCrLf & TEMPLATE_PATH, vbExclamation: Exit Sub
    End If

    Set ts = fso.OpenTextFile(CSV_PATH, 1)   ' 1 = ForReading

    If ts.AtEndOfStream Then
        MsgBox "The CSV is empty.", vbExclamation: ts.Close: Exit Sub
    End If

    ' --- read header row, find the email column ---
    headers = ParseCSVLine(ts.ReadLine)
    emailIdx = -1
    For i = 0 To UBound(headers)
        If LCase(Trim(headers(i))) = LCase(EMAIL_COLUMN) Then emailIdx = i
    Next i
    If emailIdx = -1 Then
        MsgBox "No '" & EMAIL_COLUMN & "' column in the CSV header.", vbExclamation
        ts.Close: Exit Sub
    End If

    ' --- one draft per data row ---
    created = 0
    Do While Not ts.AtEndOfStream
        line = ts.ReadLine
        If Trim(line) <> "" Then
            fields = ParseCSVLine(line)

            toAddr = ""
            If emailIdx <= UBound(fields) Then toAddr = Trim(fields(emailIdx))

            If toAddr <> "" Then
                Set mail = Application.CreateItemFromTemplate(TEMPLATE_PATH)
                subj = mail.Subject
                body = mail.HTMLBody

                For i = 0 To UBound(headers)
                    token = PH_OPEN & Trim(headers(i)) & PH_CLOSE
                    If i <= UBound(fields) Then val = fields(i) Else val = ""
                    subj = Replace(subj, token, val)
                    body = Replace(body, token, HtmlEncode(val))
                Next i

                mail.To = toAddr
                If CC_SELF <> "" Then mail.CC = CC_SELF
                mail.Subject = subj
                mail.HTMLBody = body
                mail.Save                 ' -> Drafts folder. Does NOT send.
                ' mail.Display            ' <- uncomment to pop each one open instead
                created = created + 1
            End If
        End If
    Loop

    ts.Close
    MsgBox created & " draft(s) created in your Drafts folder." & vbCrLf & _
           "Review each one and send it yourself.", vbInformation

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