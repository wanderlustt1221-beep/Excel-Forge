// Each lesson builds a standalone standard module. Private helpers are included on demand.
export const macros: string[][] = [];
const helpers: Record<string, string> = {
  Reject: `Private Sub Reject(ByVal reason As String)
    Err.Raise vbObjectError + 701, "ExcelForge", reason
End Sub`,
  DataBox: `Private Function DataBox(ByVal sh As Worksheet) As Range
    Dim hit As Range, lastRow As Long
    ' Find by formulas, ignoring stale formatting and previous Find settings.
    Set hit = sh.Cells.Find("*", sh.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious, False, False, False)
    If hit Is Nothing Then Exit Function
    lastRow = hit.Row
    Set hit = sh.Cells.Find("*", sh.Cells(1, 1), xlFormulas, xlPart, xlByColumns, xlPrevious, False, False, False)
    Set DataBox = sh.Range("A1", sh.Cells(lastRow, hit.Column))
End Function`,
  GridOf: `Private Function GridOf(ByVal sh As Worksheet, Optional ByVal minCols As Long = 1, Optional ByVal minRows As Long = 2) As Variant
    Dim block As Range, singleCell(1 To 1, 1 To 1) As Variant
    Set block = DataBox(sh)
    If block Is Nothing Then Reject "Empty sheet: " & sh.Name
    If block.Rows.Count < minRows Or block.Columns.Count < minCols Then Reject "Check dimensions on " & sh.Name
    If block.CountLarge > 2000000 Then Reject "Split the input first (2 million cell limit): " & sh.Name
    If block.CountLarge = 1 Then
        singleCell(1, 1) = block.Value2
        GridOf = singleCell
    Else
        GridOf = block.Value2
    End If
End Function`,
  AsText: `Private Function AsText(ByVal v As Variant) As String
    If IsError(v) Then Reject "Correct error cells in key or text fields."
    AsText = Trim$(CStr(v))
End Function`,
  Required: `Private Function Required(ByVal v As Variant, ByVal rowNo As Long) As String
    Required = AsText(v)
    If Len(Required) = 0 Then Reject "Missing value in row " & rowNo
End Function`,
  AmountOf: `Private Function AmountOf(ByVal v As Variant, ByVal rowNo As Long) As Double
    If IsError(v) Or IsEmpty(v) Or VarType(v) = vbBoolean Then Reject "Expected number in row " & rowNo
    If Not IsNumeric(v) Then Reject "Expected number in row " & rowNo
    AmountOf = CDbl(v)
End Function`,
  TokenOf: `Private Function TokenOf(ByVal v As Variant) As String
    Dim raw As String
    raw = CStr(v)
    TokenOf = CStr(VarType(v)) & ":" & Len(raw) & ":" & raw
End Function`,
  NewMap: `Private Function NewMap() As Object
    Dim lookup As Object
    Set lookup = CreateObject("Scripting.Dictionary")
    lookup.CompareMode = vbTextCompare
    Set NewMap = lookup
End Function`,
  LiteralOf: `Private Function LiteralOf(ByVal v As Variant) As Variant
    ' Keep text such as =1+1 and 00123 literal on write.
    If VarType(v) = vbString Then
        If Len(v) > 32766 Then Reject "Text too long to write safely."
        LiteralOf = "'" & v
    Else
        LiteralOf = v
    End If
End Function`,
  PutGrid: `Private Sub PutGrid(ByVal dest As Range, ByVal matrix As Variant, Optional ByVal usedRows As Long = 0)
    Dim rr As Long, cc As Long, width As Long
    If usedRows = 0 Then usedRows = UBound(matrix, 1)
    width = UBound(matrix, 2)
    If usedRows > dest.Worksheet.Rows.Count - dest.Row + 1 Or width > dest.Worksheet.Columns.Count - dest.Column + 1 Then Reject "Result exceeds sheet limits."
    For rr = 1 To usedRows
        For cc = 1 To width
            matrix(rr, cc) = LiteralOf(matrix(rr, cc))
        Next cc
    Next rr
    dest.Resize(usedRows, width).Value2 = matrix
End Sub`,
  PutRow: `Private Sub PutRow(ByVal target As Range, ParamArray fields() As Variant)
    Dim ix As Long, lineData() As Variant
    ReDim lineData(1 To 1, 1 To UBound(fields) + 1)
    For ix = 0 To UBound(fields)
        lineData(1, ix + 1) = fields(ix)
    Next ix
    PutGrid target, lineData
End Sub`,
  FreshName: `Private Function FreshName(ByVal book As Workbook, ByVal label As String) As String
    Dim bad As Variant, attempt As Long, suffix As String, candidate As String, existing As Object
    For Each bad In Array("/", Chr$(92), ":", "*", "?", "[", "]", "'")
        label = Replace(label, CStr(bad), "_")
    Next bad
    label = Trim$(Application.WorksheetFunction.Clean(label))
    If label = "" Or LCase$(label) = "history" Then label = "Group"
    Do
        candidate = Left$(label, 31 - Len(suffix)) & suffix
        Set existing = Nothing
        On Error Resume Next
        Set existing = book.Sheets(candidate)
        On Error GoTo 0
        If existing Is Nothing Then Exit Do
        attempt = attempt + 1
        suffix = "_" & attempt
    Loop
    FreshName = candidate
End Function`,
  NewTab: `Private Function NewTab(ByVal book As Workbook, ByVal label As String) As Worksheet
    Set NewTab = book.Worksheets.Add(After:=book.Sheets(book.Sheets.Count))
    NewTab.Name = FreshName(book, label)
End Function`,
  NewFolder: `Private Function NewFolder(ByVal book As Workbook) As String
    Dim folder As String
    If Len(book.Path) = 0 Or InStr(book.Path, "://") > 0 Then Reject "Save the input workbook to a local directory first."
    folder = book.Path & Application.PathSeparator & "Forge_" & Format$(Now, "yyyymmdd_hhnnss")
    ' MkDir fails on collisions instead of overwriting an existing batch.
    MkDir folder
    NewFolder = folder & Application.PathSeparator
End Function`,
  AddTable: `Private Sub AddTable(ByVal sh As Worksheet, ByVal dest As Worksheet, ByRef written As Long, ByRef headings As Variant)
    Dim matrix As Variant, cc As Long, rr As Long, first As Long, records() As Variant
    If sh.Visible <> xlSheetVisible Then Exit Sub
    If DataBox(sh) Is Nothing Then Exit Sub
    matrix = GridOf(sh, 1, 1)
    If written = 0 Then
        ReDim headings(1 To UBound(matrix, 2))
        For cc = 1 To UBound(matrix, 2)
            headings(cc) = Required(matrix(1, cc), 1)
        Next cc
        first = 1
    Else
        If UBound(matrix, 2) <> UBound(headings) Then Reject "Width differs: " & sh.Name
        For cc = 1 To UBound(headings)
            If AsText(matrix(1, cc)) <> headings(cc) Then Reject "Header mismatch: " & sh.Name
        Next cc
        first = 2
    End If
    If first > UBound(matrix) Then Exit Sub
    ReDim records(1 To UBound(matrix) - first + 1, 1 To UBound(matrix, 2))
    For rr = first To UBound(matrix)
        For cc = 1 To UBound(matrix, 2)
            records(rr - first + 1, cc) = matrix(rr, cc)
        Next cc
    Next rr
    PutGrid dest.Cells(written + 1, 1), records
    written = written + UBound(records)
End Sub`,
  AtCell: `Private Function AtCell(ByRef matrix As Variant, ByVal rr As Long, ByVal cc As Long) As Variant
    If rr <= UBound(matrix) And cc <= UBound(matrix, 2) Then AtCell = matrix(rr, cc)
End Function`,
  Buckets: `Private Function Buckets(ByRef matrix As Variant) As Object
    Dim groups As Object, rr As Long, label As String, members As Collection
    Set groups = NewMap()
    For rr = 2 To UBound(matrix)
        label = Required(matrix(rr, 1), rr)
        If Not groups.Exists(label) Then
            Set members = New Collection
            groups.Add label, members
        End If
        groups(label).Add rr
    Next rr
    Set Buckets = groups
End Function`,
  GroupGrid: `Private Function GroupGrid(ByRef matrix As Variant, ByVal members As Collection) As Variant
    Dim batch() As Variant, cc As Long, rr As Long, sourceRow As Variant
    ReDim batch(1 To members.Count + 1, 1 To UBound(matrix, 2))
    For cc = 1 To UBound(matrix, 2)
        batch(1, cc) = matrix(1, cc)
    Next cc
    rr = 1
    For Each sourceRow In members
        rr = rr + 1
        For cc = 1 To UBound(matrix, 2)
            batch(rr, cc) = matrix(sourceRow, cc)
        Next cc
    Next sourceRow
    GroupGrid = batch
End Function`,
};
const outBook = `Set resultBook = Workbooks.Add(xlWBATWorksheet)
Set target = resultBook.Worksheets(1)`;
const merge = `Dim written As Long, headings As Variant
${outBook}
target.Name = FreshName(resultBook, "Master")`;
const checkMerge = `If written < 2 Then Reject "No records to merge."
notice = CStr(written - 1) & " records merged."`;
const confirm = (action: string) =>
  `If MsgBox("${action}", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then GoTo Finish`;
const add = (
  category: string,
  name: string,
  difficulty: string,
  estimate: string,
  description: string,
  use: string,
  body: string,
  usage: string,
  sample: string,
  expected: string,
  troubleshoot: string,
  compatibility = "",
) => {
  const id = String(macros.length + 1).padStart(2, "0");
  const external = body.includes("inputFile");
  const manual = !["08", "09", "10", "27", "30"].includes(id);
  const declarations = [
    "sh As Worksheet",
    "resultBook As Workbook",
    "target As Worksheet",
    "data As Variant",
    "output() As Variant",
    "r As Long",
    "c As Long",
    "n As Long",
    "k As Variant",
    "groups As Object",
    "folder As String",
  ]
    .filter((def) =>
      new RegExp("\\b" + def.split(/[ (]/)[0] + "\\b").test(body),
    )
    .map((def) => "Dim " + def)
    .join("\n    ");
  let source = `Option Explicit

Public Sub Forge${id}()
    ' ${name}
    Dim book As Workbook, src As Worksheet
    ${declarations}
    Dim oldEvents As Boolean, oldScreen As Boolean, oldCalc As XlCalculation
    Dim captured As Boolean, failure As String, notice As String${external ? "\n    Dim inputFile As Workbook, oldSecurity As Long" : ""}
    On Error GoTo Failed
    Set book = ActiveWorkbook
    If book Is Nothing Then Reject "Open the source workbook first."
    If Not TypeOf book.ActiveSheet Is Worksheet Then Reject "Activate a worksheet first."
    Set src = book.ActiveSheet
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    oldCalc = Application.Calculation${external ? "\n    oldSecurity = Application.AutomationSecurity" : ""}
    captured = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False${manual ? "\n    If oldCalc <> xlCalculationManual And book.PivotCaches.Count = 0 Then Application.Calculation = xlCalculationManual" : ""}
    notice = "Finished. Review the results before saving."

    ' ${description.replace(/[^ -~]/g, "'")}
    ${body.trim().replaceAll("\n", "\n    ")}

Finish:
    ' Restore Excel even after an error or cancelled prompt.
    On Error Resume Next${external ? "\n    If Not inputFile Is Nothing Then inputFile.Close SaveChanges:=False\n    If captured Then Application.AutomationSecurity = oldSecurity" : ""}
    If captured Then
        If Application.Calculation <> oldCalc Then Application.Calculation = oldCalc
        Application.EnableEvents = oldEvents
        Application.ScreenUpdating = oldScreen
    End If
    On Error GoTo 0
    If failure <> "" Then
        MsgBox failure & vbCrLf & "Review any partial output before retrying.", vbExclamation
    ElseIf notice <> "" Then
        MsgBox notice, vbInformation
    End If
    Exit Sub
Failed:
    failure = "Error " & Err.Number & ": " & Err.Description
    Resume Finish
End Sub`;
  const included = new Set<string>();
  for (let count = 0; count < Object.keys(helpers).length; count++) {
    for (const [key, fn] of Object.entries(helpers)) {
      if (!included.has(key) && source.includes(key)) {
        source += "\n\n" + fn;
        included.add(key);
      }
    }
  }
  // Avoid names that look like VBA file I/O statements.
  source = source.replace(
    /"[^"\n]*"|\b(output|width|label|Required)\b/g,
    (token) => {
      switch (token) {
        case "output":
          return "resultGrid";
        case "width":
          return "columnCount";
        case "label":
          return "groupLabel";
        case "Required":
          return "RequiredText";
        default:
          return token;
      }
    },
  );
  const dict = included.has("NewMap");
  macros.push([
    category,
    name,
    difficulty,
    estimate,
    description,
    use,
    source,
    usage +
      (included.has("GridOf")
        ? " Read range starts at A1 and includes hidden and filtered rows. Recalculate first. Limit each sheet to 2 million cells including gaps. Values use underlying numbers, including date serials."
        : "") +
      (body.includes("Workbooks.Add")
        ? " Review the new unsaved workbook separately."
        : ""),
    sample,
    expected,
    troubleshoot,
    "Windows desktop Excel 2016–2024 or Microsoft 365. " +
      (dict
        ? "Uses late-bound Scripting.Dictionary on Windows. No reference to add. Mac requires a compatible dictionary replacement. "
        : compatibility.includes("Windows only")
          ? ""
          : "Uses built-in Excel VBA types. No additional references. Mac shortcuts and file permissions may differ. ") +
      compatibility,
  ]);
};
const basic = "Beginner",
  mid = "Intermediate",
  expert = "Advanced";
const combine = "Consolidation",
  clean = "Data cleaning",
  reports = "Reporting",
  files = "Files & PDF",
  finance = "Business",
  audit = "Auditing",
  tools = "Productivity";
const short = "1–10 sec",
  medium = "5–60 sec";
const grouped = `data = GridOf(src)
Set groups = Buckets(data)
If groups.Count > 200 Then Reject "Limit each run to 200 groups."
${outBook}`;
add(
  combine,
  "Split Data into Multiple Worksheets by Unique Values",
  mid,
  medium,
  "Group rows by the first column, trim keys and merge case variants. Write a header and records to each new tab.",
  "Send regional teams their own order extracts after checking the group labels.",
  `${grouped}
PutRow target.Range("A1"), "Group", "Sheet", "Rows"
n = 1
For Each k In groups.Keys
    Set sh = NewTab(resultBook, CStr(k))
    PutGrid sh.Range("A1"), GroupGrid(data, groups(k))
    n = n + 1
    PutRow target.Cells(n, 1), k, sh.Name, groups(k).Count
Next k`,
  "Put headers in row 1 and a nonblank group in column A. Run on that tab. Check the first tab for the mapping to sanitized sheet names.",
  "Region | Order → East | 12, West | 13, east | 14",
  "Index plus East (2 rows) and West (1 row).",
  "Fill missing keys. Split inputs above 200 groups into batches.",
);
add(
  combine,
  "Merge Multiple Worksheets into One Master Sheet",
  mid,
  medium,
  "Stack visible nonempty sheets in workbook order after checking column names and width.",
  "Combine monthly attendance logs into one annual table.",
  `${merge}
For Each sh In book.Worksheets
    AddTable sh, target, written, headings
Next sh
${checkMerge}`,
  "Use identical nonblank headers in row 1. Hide cover and summary tabs. Run from any worksheet, then reconcile row totals.",
  "Jan and Feb each contain Staff | Hours with two records.",
  "One Master tab, one header and four records. Repeated transactions stay intact.",
  "Resolve header spelling or column order mismatches. Discard partial results before retrying.",
);
add(
  combine,
  "Merge Multiple Excel Workbooks from a Folder",
  expert,
  "10 sec–5 min",
  "Read the first worksheet of each closed .xlsx file in a chosen local folder and append values under a common header.",
  "Combine standardized branch exports without changing input files.",
  `Dim fileSystem As Object, item As Object, sourceDir As String, opened As Workbook
With Application.FileDialog(4)
    If .Show <> -1 Then
        notice = ""
        GoTo Finish
    End If
    sourceDir = .SelectedItems(1)
End With
Set fileSystem = CreateObject("Scripting.FileSystemObject")
${merge}
For Each item In fileSystem.GetFolder(sourceDir).Files
    If LCase$(fileSystem.GetExtensionName(item.Name)) = "xlsx" And Left$(item.Name, 2) <> "~$" And StrComp(item.Path, book.FullName, vbTextCompare) <> 0 Then
        For Each opened In Application.Workbooks
            If StrComp(opened.Name, item.Name, vbTextCompare) = 0 Then Reject "Close " & item.Name & " before importing."
        Next opened
        Application.AutomationSecurity = 3
        Set inputFile = Application.Workbooks.Open(Filename:=item.Path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
        Application.AutomationSecurity = oldSecurity
        If inputFile.Worksheets(1).Visible <> xlSheetVisible Then Reject "Hidden first sheet: " & item.Name
        AddTable inputFile.Worksheets(1), target, written, headings
        inputFile.Close SaveChanges:=False
        Set inputFile = Nothing
    End If
Next item
${checkMerge}`,
  "Place only trusted .xlsx exports in a local folder. Close them. Use a separate controller workbook, choose the folder, then check the combined count. Headers in row 1 must match.",
  "A.xlsx and B.xlsx each have Name | Amount on the first sheet and one sale.",
  "Two records beneath one header. Subfolders and lock files are excluded.",
  "Close same-name files, remove encrypted exports and inspect the first tab of each workbook. File order depends on the folder enumeration.",
  "Windows only. Uses late-bound FileSystemObject and Office folder picker without adding references.",
);
const dedup = `Dim signature As String, signatures() As String
data = GridOf(src)
Set groups = NewMap()
groups.CompareMode = vbBinaryCompare
ReDim signatures(1 To UBound(data))
' Length-prefixed, type-aware fields avoid delimiter collisions.
For r = 2 To UBound(data)
    signature = ""
    For c = 1 To UBound(data, 2)
        signature = signature & TokenOf(data(r, c))
    Next c
    signatures(r) = signature
    If Not groups.Exists(signature) Then groups.Add signature, r
Next r
${outBook}`;
add(
  clean,
  "Remove Duplicate Records",
  basic,
  medium,
  "Keep the first occurrence of each entire row, comparing values and data types exactly.",
  "Remove repeated imports without discarding two different orders for one customer.",
  `${dedup}
ReDim output(1 To groups.Count + 1, 1 To UBound(data, 2))
For r = 1 To UBound(data)
    If r = 1 Or groups.Exists(signatures(r)) Then
        n = n + 1
        For c = 1 To UBound(data, 2)
            output(n, c) = data(r, c)
        Next c
        If r > 1 Then groups.Remove signatures(r)
    End If
Next r
PutGrid target.Range("A1"), output
notice = CStr(UBound(data) - n) & " repeated rows excluded."`,
  "Keep one header row. Run on the raw list, then compare the count with the source. All columns participate.",
  "Order | Value → A | 2, A | 2, A | 3",
  "A | 2 and A | 3.",
  "Check case, trailing spaces and text versus numeric IDs when rows look identical.",
);
add(
  clean,
  "Advanced Data Cleaning Automation",
  mid,
  medium,
  "Normalize nonbreaking spaces, tabs, line breaks, repeated spaces and ASCII control characters in text fields.",
  "Prepare copied customer names for matching.",
  `Dim valueText As String
data = GridOf(src)
For r = 2 To UBound(data)
    For c = 1 To UBound(data, 2)
        If VarType(data(r, c)) = vbString Then
            valueText = Replace(data(r, c), ChrW(160), " ")
            valueText = Replace(Replace(Replace(valueText, vbCr, " "), vbLf, " "), vbTab, " ")
            data(r, c) = Application.WorksheetFunction.Trim(Application.WorksheetFunction.Clean(valueText))
        End If
    Next c
Next r
${outBook}
PutGrid target.Range("A1"), data`,
  "Use one header row. Exclude free-text columns where line breaks matter. Run, then compare cleaned names with the originals.",
  "Customer → ‘  Asha   Rao  ’",
  "Asha Rao with one internal space. Errors and numeric cells are retained.",
  "CLEAN does not remove every Unicode character. Inspect remaining suspicious characters with UNICODE.",
);
add(
  clean,
  "Bulk Find and Replace",
  basic,
  medium,
  "Replace every literal occurrence of a phrase across text values, ignoring case and leaving headers unchanged.",
  "Update legacy product labels in exported descriptions.",
  `Dim needle As String, substituteText As String
needle = InputBox("Text to find (literal, ignores case)")
If needle = "" Then
    notice = ""
    GoTo Finish
End If
substituteText = InputBox("Non-empty replacement text")
If substituteText = "" Then
    notice = ""
    GoTo Finish
End If
data = GridOf(src)
For r = 2 To UBound(data)
    For c = 1 To UBound(data, 2)
        If VarType(data(r, c)) = vbString Then
            If InStr(1, data(r, c), needle, vbTextCompare) > 0 Then
                data(r, c) = Replace(data(r, c), needle, substituteText, 1, -1, vbTextCompare)
                n = n + 1
            End If
        End If
    Next c
Next r
${outBook}
PutGrid target.Range("A1"), data
notice = CStr(n) & " matching cells."`,
  "Activate the table with row 1 headers. Enter a phrase, then its nonempty replacement. Review partial-word matches.",
  "Label → OLD Parts, Old Model. Find old and replace with New.",
  "New Parts and New Model.",
  "An empty prompt cancels. The text is literal, so * does not match arbitrary characters.",
);
const fit = `Dim block As Range
For Each sh In book.Worksheets
    Set block = DataBox(sh)
    If Not block Is Nothing And sh.Visible = xlSheetVisible And Not sh.ProtectContents Then
        ' Avoid exposing hidden rows or columns through AutoFit.
        If Not sh.FilterMode And Not IsNull(block.EntireRow.Hidden) And Not IsNull(block.EntireColumn.Hidden) Then
            If Not block.EntireRow.Hidden And Not block.EntireColumn.Hidden Then
                block.Columns.AutoFit
                block.Rows.AutoFit
                n = n + 1
            End If
        End If
    End If
Next sh
notice = CStr(n) & " sheets resized. Skipped: " & (book.Worksheets.Count - n)`;
add(
  tools,
  "AutoFit All Rows and Columns",
  basic,
  short,
  "Resize populated columns, then rows, across eligible tabs in place.",
  "Make monthly exports readable before a review.",
  `notice = ""
${confirm("Resize rows and columns in this workbook?")}
${fit}`,
  "Save a backup. Remove filters and unhide rows only where desired. Confirm the formatting change. Inspect each tab before saving.",
  "Names clipped in column A and numbers showing #### in B.",
  "Eligible visible tabs resize to their contents.",
  "Protected, filtered or hidden layouts are skipped. Merged cells can still need manual sizing.",
);
const refresh = `book.RefreshAll
notice = "Refresh requested. Check Queries & Connections and wait for background work before using totals."`;
add(
  reports,
  "Refresh All Pivot Tables and Connections",
  mid,
  "10 sec–10 min",
  "Request a workbook-wide refresh of external data and PivotTables through Excel’s Refresh All command.",
  "Update a live reporting workbook before reviewing monthly KPIs.",
  `notice = ""
${confirm("Refresh trusted connections and update workbook data?")}
${refresh}`,
  "Back up the workbook. Verify trusted sources and credentials. Include connections in Refresh All. Confirm, wait for background queries and refresh dependent pivots again if necessary.",
  "A query receives 10 additional orders and feeds a PivotTable.",
  "A refresh request. Verify the 10 orders in query output and pivot totals before publishing.",
  "RefreshAll can return without reporting query failures. Check each connection’s status, refresh order and source range.",
  "Connector availability varies on Mac. This requests refresh and cannot certify successful completion.",
);
const pdf = `folder = NewFolder(book)
book.ExportAsFixedFormat Type:=xlTypePDF, Filename:=folder & "Workbook.pdf", IgnorePrintAreas:=False
notice = "Exported to " & folder`;
add(
  files,
  "Export Entire Workbook to PDF",
  basic,
  medium,
  "Publish visible printable workbook content to one PDF, respecting each print area.",
  "Prepare a management pack from report tabs.",
  pdf,
  "Save locally. Ungroup tabs, check visibility, filters and Print Preview. Run and open the timestamped output folder beside the file.",
  "Two visible one-page reports and a hidden source sheet.",
  "Workbook.pdf with the two printable reports.",
  "Missing rows often come from filters or print areas. Verify write permissions and the PDF exporter.",
);
add(
  files,
  "Export Each Worksheet to Individual PDF Files",
  basic,
  "5 sec–3 min",
  "Write one PDF per visible nonempty worksheet with an index-based filename and a separate mapping.",
  "Distribute reviewed department reports individually.",
  `folder = NewFolder(book)
${outBook}
PutRow target.Range("A1"), "Worksheet", "PDF"
Dim pdfName As String
For Each sh In book.Worksheets
    If sh.Visible = xlSheetVisible And Not DataBox(sh) Is Nothing Then
        n = n + 1
        pdfName = "Tab_" & Format$(sh.Index, "000") & ".pdf"
        sh.ExportAsFixedFormat Type:=xlTypePDF, Filename:=folder & pdfName, IgnorePrintAreas:=False
        PutRow target.Cells(n + 1, 1), sh.Name, pdfName
    End If
Next sh
notice = CStr(n) & " files in " & folder`,
  "Save locally and ungroup tabs. Inspect each print area. Run and match the new PDFs to the index.",
  "First two tabs are East and West with printable data.",
  "Tab_001.pdf and Tab_002.pdf in a timestamped folder.",
  "Tabs with only shapes are skipped. Check print settings and inspect partial exports after failures.",
);
add(
  tools,
  "Automatic Serial Number Generator",
  basic,
  short,
  "Prepend a running sequence only for rows with a populated first field.",
  "Index dispatch records while retaining separator rows.",
  `data = GridOf(src)
If UBound(data, 2) >= src.Columns.Count Then Reject "No space for a serial column."
ReDim output(1 To UBound(data), 1 To UBound(data, 2) + 1)
output(1, 1) = "Serial"
For r = 1 To UBound(data)
    If r > 1 Then
        If AsText(data(r, 1)) <> "" Then
            n = n + 1
            output(r, 1) = n
        End If
    End If
    For c = 1 To UBound(data, 2)
        output(r, c + 1) = data(r, c)
    Next c
Next r
${outBook}
PutGrid target.Range("A1"), output`,
  "Place the identifier in column A with a header. Run after sorting. Review gaps in the new serial column.",
  "Item → Pen, blank, Book",
  "Serial → 1, blank, 2.",
  "Fix error values in A. Rerun after sorting because numbers are a snapshot.",
);
add(
  audit,
  "Highlight Duplicate Records",
  basic,
  medium,
  "Highlight second and later appearances of each exact record on a values-only copy.",
  "Review repeated expense claims before deciding whether to delete them.",
  `${dedup}
PutGrid target.Range("A1"), data
For r = 2 To UBound(data)
    If groups(signatures(r)) <> r Then
        target.Cells(r, 1).Resize(1, UBound(data, 2)).Interior.Color = RGB(255, 222, 135)
        n = n + 1
    End If
Next r
notice = CStr(n) & " repeated records highlighted."`,
  "Keep headers in row 1. Run, then inspect the amber rows alongside the first occurrence.",
  "Expense | Amount → Rail | 50, Rail | 50",
  "Only the second claim is shaded.",
  "Matching includes every column, type and case. Remove unique technical IDs before comparison if appropriate.",
);
const compare = `Dim otherData As Variant, leftValue As Variant, rightValue As Variant, maxRows As Long, maxCols As Long
data = GridOf(src, 1, 1)
otherData = GridOf(sh, 1, 1)
maxRows = Application.Max(UBound(data), UBound(otherData))
maxCols = Application.Max(UBound(data, 2), UBound(otherData, 2))
If CDbl(maxRows) * maxCols > 2000000 Then Reject "Comparison rectangle is too large."
${outBook}
PutRow target.Range("A1"), "Address", "Original", "Compared", "Original type", "Compared type"
For r = 1 To maxRows
    For c = 1 To maxCols
        leftValue = AtCell(data, r, c)
        rightValue = AtCell(otherData, r, c)
        If TokenOf(leftValue) <> TokenOf(rightValue) Then
            n = n + 1
            If n > 100000 Then Reject "Over 100000 differences. Align the tables first."
            PutRow target.Cells(n + 1, 1), src.Cells(r, c).Address(False, False), leftValue, rightValue, TypeName(leftValue), TypeName(rightValue)
        End If
    Next c
Next r
notice = CStr(n) & " differing cells."`;
add(
  audit,
  "Compare Two Worksheets and Identify Differences",
  mid,
  medium,
  "Compare values, error codes and types by address on two tabs. Blank cells beyond the shorter table are treated as empty.",
  "Check revised budgets against an aligned baseline.",
  `Dim tabName As String
tabName = InputBox("Name of the second worksheet")
If tabName = "" Then
    notice = ""
    GoTo Finish
End If
Set sh = book.Worksheets(tabName)
If sh Is src Then Reject "Choose a different worksheet."
${compare}`,
  "Activate the baseline, run and type the comparison tab name. Review each difference by address.",
  "Budget!B4 = 120, Revised!B4 = 140",
  "B4 | 120 | 140 | Double | Double.",
  "Use the exact tab name. Sort both tables alike. Equal formula results are treated as equal.",
);
add(
  audit,
  "Compare Two Workbooks",
  mid,
  medium,
  "Compare the active tab against the same-named worksheet in another open workbook, cell by cell.",
  "Identify changed prices between two releases of a catalog.",
  `Dim fileName As String, otherBook As Workbook
fileName = InputBox("Other open workbook name, including extension")
If fileName = "" Then
    notice = ""
    GoTo Finish
End If
Set otherBook = Application.Workbooks(fileName)
If otherBook Is book Then Reject "Choose a different workbook."
Set sh = otherBook.Worksheets(src.Name)
${compare}`,
  "Open both books in one Excel instance. Align identically named tabs. Run from the old version and enter the new filename including extension. Repeat for other tabs.",
  "Old.xlsx and New.xlsx both contain Rates. C2 changes from 15 to 16.",
  "One C2 difference with old and new values and types.",
  "This compares one matched sheet per run. Check tab names and sort order. Formatting and formula text are outside the comparison.",
);
add(
  reports,
  "Automatic Summary Dashboard Generator",
  mid,
  medium,
  "Calculate count, sum and mean by group and chart the totals in a new workbook.",
  "Build a sales snapshot by branch.",
  `Dim total As Double, rowID As Variant, plot As ChartObject
data = GridOf(src, 2)
Set groups = Buckets(data)
If groups.Count > 50 Then Reject "Use 50 or fewer categories for readability."
${outBook}
PutRow target.Range("A1"), "Group", "Total", "Count", "Average"
n = 1
For Each k In groups.Keys
    total = 0
    For Each rowID In groups(k)
        total = total + AmountOf(data(rowID, 2), rowID)
    Next rowID
    n = n + 1
    PutRow target.Cells(n, 1), k, total, groups(k).Count, total / groups(k).Count
Next k
target.Range("A1:D1").Font.Bold = True
target.Columns("A:D").ColumnWidth = 16
Set plot = target.ChartObjects.Add(target.Range("F2").Left, 20, 480, 300)
With plot.Chart
    .ChartType = xlColumnClustered
    .SetSourceData Source:=target.Range("A1:B" & n), PlotBy:=xlColumns
    .HasTitle = True
    .ChartTitle.Text = "Totals by group"
End With`,
  "Enter category in A and amount in B beneath headers. Run and check the total column against the original sum.",
  "Branch | Sales → East | 25, East | 35, West | 10",
  "East totals 60 across two entries, averaging 30. West totals 10.",
  "Blank labels or nonnumeric amounts stop generation. Aggregate small categories before charting.",
);
add(
  reports,
  "Automatic Pivot Table Generator",
  expert,
  medium,
  "Create a PivotCache from a clean two-column snapshot and summarize the second column by the first.",
  "Explore revenue by category with a reusable PivotTable.",
  `Dim cache As PivotCache, report As PivotTable, addressText As String
data = GridOf(src, 2)
ReDim output(1 To UBound(data), 1 To 2)
output(1, 1) = "Category"
output(1, 2) = "Amount"
For r = 2 To UBound(data)
    output(r, 1) = Required(data(r, 1), r)
    output(r, 2) = AmountOf(data(r, 2), r)
Next r
${outBook}
PutGrid target.Range("A1"), output
addressText = target.Range("A1:B" & UBound(data)).Address(ReferenceStyle:=xlR1C1, External:=True)
Set sh = NewTab(resultBook, "Summary")
Set cache = resultBook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=addressText)
Set report = cache.CreatePivotTable(TableDestination:=sh.Range("A3"))
report.PivotFields("Category").Orientation = xlRowField
report.AddDataField report.PivotFields("Amount"), "Total amount", xlSum
sh.Columns("A:B").AutoFit`,
  "Arrange A as category and B as amount, with row 1 headers. Run, then inspect the Summary tab. Only A:B feed the snapshot.",
  "Type | Amount → Retail | 10, Retail | 15",
  "Retail total 25 in a new pivot.",
  "Check numeric fields. Editing the original will not update the copy. Refresh the pivot after changing copied values inside its source range.",
);
add(
  tools,
  "Bulk Rename Worksheets",
  mid,
  short,
  "Add a common prefix to visible worksheet names, resolving invalid characters, collisions and the 31-character limit.",
  "Mark current-year reporting sheets before consolidating files.",
  `Dim prefixText As String
prefixText = Trim$(InputBox("Prefix, maximum 12 characters"))
notice = ""
If prefixText = "" Then GoTo Finish
If Len(prefixText) > 12 Or book.ProtectStructure Then Reject "Check prefix length or workbook protection."
${confirm("Rename visible worksheets in place? Text references may break.")}
For Each sh In book.Worksheets
    If sh.Visible = xlSheetVisible Then
        sh.Name = FreshName(book, prefixText & "_" & sh.Name)
        n = n + 1
    End If
Next sh
notice = CStr(n) & " worksheets renamed."`,
  "Save a backup. Check formulas using INDIRECT and macros with hard-coded names. Enter a short prefix and confirm. Review all links before saving.",
  "Jan, Feb with prefix FY26",
  "FY26_Jan, FY26_Feb.",
  "Structure protection prevents renaming. Restore the backup if execution stops after some tabs change.",
);
add(
  clean,
  "Delete Blank Rows and Columns",
  mid,
  medium,
  "Compact a copy by excluding rows and columns that contain only blanks or ordinary spaces.",
  "Remove spacer bands from a formatted export.",
  `Dim keepRow() As Boolean, keepCol() As Boolean, width As Long, j As Long
data = GridOf(src, 1, 1)
ReDim keepRow(1 To UBound(data))
ReDim keepCol(1 To UBound(data, 2))
For r = 1 To UBound(data)
    For c = 1 To UBound(data, 2)
        If Len(Trim$(CStr(data(r, c)))) > 0 Then
            If Not keepRow(r) Then n = n + 1
            If Not keepCol(c) Then width = width + 1
            keepRow(r) = True
            keepCol(c) = True
        End If
    Next c
Next r
If n = 0 Then Reject "No values to retain."
ReDim output(1 To n, 1 To width)
n = 0
For r = 1 To UBound(data)
    If keepRow(r) Then
        n = n + 1
        j = 0
        For c = 1 To UBound(data, 2)
            If keepCol(c) Then
                j = j + 1
                output(n, j) = data(r, c)
            End If
        Next c
    End If
Next r
${outBook}
PutGrid target.Range("A1"), output`,
  "Activate the export. Run and compare the resulting dimensions. Empty formula results count as blank. Errors and zeroes count as values.",
  "A1 = ID, C1 = Price, A3 = A, C3 = 2",
  "A two-by-two result without column B or row 2 of the original.",
  "A header alone retains its column. Tabs and nonbreaking spaces also count as content.",
);
add(
  reports,
  "Extract Unique Values and Count Occurrences",
  basic,
  short,
  "Count trimmed, nonempty first-column labels without regard to case.",
  "Rank frequently repeated complaint categories.",
  `data = GridOf(src)
Set groups = NewMap()
For r = 2 To UBound(data)
    k = AsText(data(r, 1))
    If k <> "" Then groups(k) = groups(k) + 1
Next r
If groups.Count = 0 Then Reject "No labels in column A."
ReDim output(1 To groups.Count + 1, 1 To 2)
output(1, 1) = "Label"
output(1, 2) = "Frequency"
n = 1
For Each k In groups.Keys
    n = n + 1
    output(n, 1) = k
    output(n, 2) = groups(k)
Next k
${outBook}
PutGrid target.Range("A1"), output`,
  "Place a header above the list in A. Run and sort the frequency column descending to rank labels.",
  "Type → Late, late, Wrong",
  "Late | 2 and Wrong | 1.",
  "Correct source errors first. Numeric 1 and text 1 are counted together.",
);
const scan = (auditMode: boolean) => `${
  auditMode
    ? "Dim problem As Range"
    : `Dim needle As String
needle = InputBox("Literal text to locate, ignoring case")
If needle = "" Then
    notice = ""
    GoTo Finish
End If`
}
${outBook}
PutRow target.Range("A1"), "Sheet", "Address", "Value"${auditMode ? ', "Formula"' : ""}
For Each sh In book.Worksheets
    If Not DataBox(sh) Is Nothing Then
        data = GridOf(sh, 1, 1)
        For r = 1 To UBound(data)
            For c = 1 To UBound(data, 2)
                If ${auditMode ? "IsError(data(r, c))" : "Not IsEmpty(data(r, c))"} Then
                    ${auditMode ? "Set problem = sh.Cells(r, c)\n                    If problem.HasFormula Then" : "If InStr(1, CStr(data(r, c)), needle, vbTextCompare) > 0 Then"}
                        n = n + 1
                        If n > 100000 Then Reject "More than 100000 hits. Narrow the input."
                        PutRow target.Cells(n + 1, 1), sh.Name, sh.Cells(r, c).Address(False, False), ${auditMode ? "problem.Text, problem.Formula" : "data(r, c)"}
                    End If
                End If
            Next c
        Next r
    End If
Next sh
notice = CStr(n) & " matches."`;
add(
  audit,
  "Search Data Across All Worksheets",
  basic,
  medium,
  "Search underlying values with a literal case-insensitive substring and return each matching cell.",
  "Locate an order reference across monthly ledgers.",
  scan(false),
  "Check access to all tabs, including hidden ones. Enter the reference and inspect the address list. Keep results private.",
  "Jan!A2 = AB-5, Feb!D4 = ab-50. Search AB-5.",
  "Both addresses and values appear.",
  "Dates use serial values. Search for values rather than formatting or formula text.",
);
add(
  finance,
  "Bulk Invoice Generator",
  expert,
  "5 sec–2 min",
  "Create one printable invoice sheet per unique ID for single-line orders. Unit prices exclude tax.",
  "Prepare draft service invoices for review before release.",
  `Dim qty As Double, price As Double, customer As String
data = GridOf(src, 5)
If UBound(data) > 201 Then Reject "Process at most 200 invoices per batch."
Set groups = NewMap()
${outBook}
PutRow target.Range("A1"), "Invoice", "Sheet", "Amount"
For r = 2 To UBound(data)
    k = Required(data(r, 1), r)
    If groups.Exists(k) Then Reject "Repeated invoice: " & k
    groups.Add k, True
    customer = Required(data(r, 2), r)
    qty = AmountOf(data(r, 4), r)
    price = AmountOf(data(r, 5), r)
    If qty <= 0 Or price < 0 Then Reject "Check quantity and price at row " & r
    Set sh = NewTab(resultBook, "INV_" & k)
    PutRow sh.Range("A1"), "INVOICE", k
    PutRow sh.Range("A3"), "Bill to", customer
    PutRow sh.Range("A5"), "Description", "Quantity", "Unit price", "Amount"
    PutRow sh.Range("A6"), Required(data(r, 3), r), qty, price, Application.WorksheetFunction.Round(qty * price, 2)
    sh.Range("A1:D1,A5:D5").Font.Bold = True
    sh.Range("C6:D6").NumberFormat = "#,##0.00"
    sh.Columns("A:D").ColumnWidth = 18
    sh.Columns("A").ColumnWidth = 28
    sh.Range("A6,B3").WrapText = True
    sh.Rows("1:6").AutoFit
    PutRow target.Cells(r, 1), k, sh.Name, sh.Range("D6").Value2
Next r`,
  "Use A:E with headers for ID, customer, item, quantity and unit price. Run, check the index and add company, tax and payment details before issuing.",
  "F01 | Rao | Consulting | 3 | 500",
  "INV_F01 draft for 1,500.00 and one index entry.",
  "Use one row per ID. Multi-line orders require grouping. Inspect print width and legal fields separately.",
);
add(
  files,
  "Bulk PDF Report Generator",
  expert,
  "10 sec–5 min",
  "Group one master list by column A and publish each group as a separate landscape PDF.",
  "Prepare branch-level sales reports from a central ledger.",
  `Dim pdfName As String
folder = NewFolder(book)
${grouped}
Set sh = NewTab(resultBook, "Report")
PutRow target.Range("A1"), "Group", "Report"
For Each k In groups.Keys
    n = n + 1
    pdfName = "Report_" & Format$(n, "000") & ".pdf"
    sh.UsedRange.Clear
    PutGrid sh.Range("A1"), GroupGrid(data, groups(k))
    sh.Rows(1).Font.Bold = True
    DataBox(sh).Columns.AutoFit
    With sh.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$1:$1"
        .PrintArea = DataBox(sh).Address
    End With
    sh.ExportAsFixedFormat Type:=xlTypePDF, Filename:=folder & pdfName
    PutRow target.Cells(n + 1, 1), k, pdfName
Next k
notice = CStr(n) & " reports in " & folder`,
  "Save locally. Put nonblank report keys in A under headers. Run. Match the PDFs to the generated index and check privacy before distributing. Report tab holds the last group.",
  "Branch | Sales → Pune | 10, Delhi | 20, Pune | 15",
  "Two PDFs beside the workbook in a new folder. Pune includes both rows.",
  "Use at most 200 groups. Check page setup and printer availability. Convert dates to display text first.",
);
add(
  finance,
  "Bank Statement Reconciliation Tool",
  expert,
  medium,
  "Match bank and ledger entries one-to-one by trimmed reference and signed amount rounded to cents. Each match consumes one occurrence.",
  "Identify missing postings and duplicate transactions before investigating the bank balance.",
  `Dim ledger As Variant, pending As Collection, taken() As Boolean, idx As Long
Dim refText As String, amount As Double
data = GridOf(book.Worksheets("Bank"), 2)
ledger = GridOf(book.Worksheets("Ledger"), 2)
ReDim taken(1 To UBound(ledger))
Set groups = NewMap()
' Queue ledger row numbers so duplicate amounts cannot be reused.
For r = 2 To UBound(ledger)
    refText = Required(ledger(r, 1), r)
    amount = Application.WorksheetFunction.Round(AmountOf(ledger(r, 2), r), 2)
    k = TokenOf(refText) & "|" & CStr(CCur(amount))
    If Not groups.Exists(k) Then
        Set pending = New Collection
        groups.Add k, pending
    End If
    groups(k).Add r
Next r
ReDim output(1 To UBound(data) + UBound(ledger), 1 To 5)
n = 1
output(1, 1) = "Reference"
output(1, 2) = "Amount"
output(1, 3) = "Bank row"
output(1, 4) = "Ledger row"
output(1, 5) = "Status"
For r = 2 To UBound(data)
    refText = Required(data(r, 1), r)
    amount = Application.WorksheetFunction.Round(AmountOf(data(r, 2), r), 2)
    k = TokenOf(refText) & "|" & CStr(CCur(amount))
    n = n + 1
    output(n, 1) = refText
    output(n, 2) = amount
    output(n, 3) = r
    output(n, 5) = "Bank only"
    If groups.Exists(k) Then
        Set pending = groups(k)
        idx = pending(1)
        pending.Remove 1
        If pending.Count = 0 Then groups.Remove k
        taken(idx) = True
        output(n, 4) = idx
        output(n, 5) = "Matched"
    End If
Next r
For r = 2 To UBound(ledger)
    If Not taken(r) Then
        n = n + 1
        output(n, 1) = ledger(r, 1)
        output(n, 2) = ledger(r, 2)
        output(n, 4) = r
        output(n, 5) = "Ledger only"
    End If
Next r
${outBook}
PutGrid target.Range("A1"), output, n`,
  "Create Bank and Ledger tabs with Reference in A and Amount in B under headers. Use one currency and the same sign convention. Run and inspect unmatched rows on both sides.",
  "Bank has X | 100 twice. Ledger has X | 100 and Y | 40.",
  "One match, one bank-only X and one ledger-only Y.",
  "Preserve leading zeros as text. Amount differences produce two exceptions. No fuzzy or split-transaction matching.",
);
add(
  finance,
  "Inventory and Stock Management Automation",
  mid,
  medium,
  "Sum receipts and issues by SKU and flag balances at or below the specified reorder point.",
  "Prepare a purchasing review from stock movements.",
  `Dim balances As Object, limits As Object, inbound As Double, outbound As Double, threshold As Double
data = GridOf(src, 4)
Set balances = NewMap()
Set limits = NewMap()
For r = 2 To UBound(data)
    k = Required(data(r, 1), r)
    inbound = AmountOf(data(r, 2), r)
    outbound = AmountOf(data(r, 3), r)
    threshold = AmountOf(data(r, 4), r)
    If inbound < 0 Or outbound < 0 Or threshold < 0 Then Reject "Negative quantity at row " & r
    If limits.Exists(k) Then
        If limits(k) <> threshold Then Reject "Conflicting reorder levels for " & k
    End If
    limits(k) = threshold
    balances(k) = balances(k) + inbound - outbound
Next r
ReDim output(1 To balances.Count + 1, 1 To 4)
output(1, 1) = "SKU"
output(1, 2) = "On hand"
output(1, 3) = "Reorder point"
output(1, 4) = "Action"
n = 1
For Each k In balances.Keys
    n = n + 1
    output(n, 1) = k
    output(n, 2) = balances(k)
    output(n, 3) = limits(k)
    output(n, 4) = IIf(balances(k) < 0, "Check shortage", IIf(balances(k) <= limits(k), "Reorder", "OK"))
Next k
${outBook}
PutGrid target.Range("A1"), output`,
  "Use SKU, In, Out, Reorder in A:D under headers. Record opening quantities as receipts. Enter zero for unused directions. Run and review shortages first.",
  "P01 | 20 | 0 | 5 then P01 | 0 | 16 | 5",
  "P01 | 4 | 5 | Reorder.",
  "Use one unit and one reorder level per SKU. Each row counts as a movement, so verify repeated imports.",
);
add(
  finance,
  "Attendance and Payroll Calculator",
  mid,
  medium,
  "Count present days and paid leave from daily codes. Calculate gross pay from a daily rate without deductions.",
  "Check a draft payroll register against an attendance sheet.",
  `Dim rate As Double, worked As Long, paidLeave As Long
data = GridOf(src, 3)
Set groups = NewMap()
ReDim output(1 To UBound(data), 1 To 4)
output(1, 1) = "Employee"
output(1, 2) = "Present"
output(1, 3) = "Paid leave"
output(1, 4) = "Gross"
For r = 2 To UBound(data)
    k = Required(data(r, 1), r)
    If groups.Exists(k) Then Reject "Duplicate employee " & k
    groups.Add k, True
    rate = AmountOf(data(r, 2), r)
    If rate < 0 Then Reject "Negative rate at row " & r
    worked = 0
    paidLeave = 0
    For c = 3 To UBound(data, 2)
        Select Case UCase$(Required(data(r, c), r))
            Case "P"
                worked = worked + 1
            Case "L"
                paidLeave = paidLeave + 1
            Case "A", "O"
                ' Unpaid absence or unpaid day off.
            Case Else
                Reject "Unknown attendance at " & src.Cells(r, c).Address
        End Select
    Next c
    output(r, 1) = k
    output(r, 2) = worked
    output(r, 3) = paidLeave
    output(r, 4) = Application.WorksheetFunction.Round((worked + paidLeave) * rate, 2)
Next r
${outBook}
PutGrid target.Range("A1"), output`,
  "Use A for employee ID, B for daily rate, C onward for one day per column. Put dates in row 1. Enter P for present, L for paid leave, A or O for unpaid days. Run and reconcile days.",
  "E01 | 500 | P | P | L | A",
  "E01 | 2 | 1 | 1500.",
  "Do not include totals after the date columns. Verify payroll rules separately. This excludes overtime, tax and deductions.",
);
add(
  tools,
  "Outlook Email Automation",
  expert,
  "5 sec–2 min",
  "Create unsent plain-text drafts from a reviewed list using classic Outlook. Never sends messages.",
  "Stage personalized appointment reminders for manual review.",
  `Dim outlookApp As Object, draft As Object, recipient As String, subjectText As String, messageText As String
data = GridOf(src, 3)
If UBound(data) > 101 Then Reject "Limit batches to 100 drafts."
Set groups = NewMap()
' Validate the entire list before creating drafts.
For r = 2 To UBound(data)
    recipient = Required(data(r, 1), r)
    subjectText = Required(data(r, 2), r)
    messageText = Required(data(r, 3), r)
    If Not recipient Like "?*@?*.?*" Or recipient Like "*[ ;,]*" Or UBound(Split(recipient, "@")) <> 1 Then Reject "Check address at row " & r
    If InStr(recipient, vbCr) Or InStr(recipient, vbLf) Or InStr(recipient, vbTab) Then Reject "Control character in recipient."
    If groups.Exists(recipient) Then Reject "Duplicate address: " & recipient
    groups.Add recipient, True
Next r
notice = ""
${confirm("Create drafts in the default classic Outlook mailbox?")}
Set outlookApp = CreateObject("Outlook.Application")
For r = 2 To UBound(data)
    Set draft = outlookApp.CreateItem(0)
    draft.To = AsText(data(r, 1))
    draft.Subject = AsText(data(r, 2))
    draft.Body = CStr(data(r, 3))
    draft.Save
    n = n + 1
Next r
notice = CStr(n) & " drafts saved. Verify each address before sending."`,
  "Open classic Outlook with the intended profile. Put one address, subject and body per row under headers in A:C. Confirm draft creation. Review the Drafts folder.",
  "learner@example.com | Review | Please check the report.",
  "One unsent message in Drafts.",
  "Basic address checks cannot verify delivery. Check existing drafts after any interruption to prevent duplicates. Respect Outlook security prompts.",
  "Windows only. Late-bound Outlook.Application requires classic Outlook with COM automation and a configured mailbox. No Outlook reference needed.",
);
const backup = `folder = NewFolder(book)
book.SaveCopyAs folder & book.Name
notice = "Backup created in " & folder`;
add(
  files,
  "Automatic Workbook Backup System",
  basic,
  medium,
  "Save a timestamped copy, including current edits, without changing the active file’s name or location.",
  "Create a recovery point before running a cleanup routine.",
  backup,
  "Save the original locally once. Run before major edits or assign to a worksheet button. Open the dated copy separately to verify it. Each run creates one backup.",
  "Local file Sales.xlsm",
  "A new Forge_yyyymmdd_hhmmss folder containing Sales.xlsm.",
  "Close the original before opening a same-named copy. Check disk space and permissions. This runs on demand and does not schedule unattended backups.",
);
add(
  audit,
  "Formula Error Detection and Audit Tool",
  mid,
  medium,
  "List formulas returning Excel errors across all tabs with address, displayed error and formula text.",
  "Investigate broken references before closing a reporting period.",
  scan(true),
  "Recalculate the workbook and run. Review the address and literal formula text for each result. Keep the report private because hidden tabs are included.",
  "Sales!D3 contains =1/0",
  "Sales | D3 | #DIV/0! | =1/0",
  "Constant errors are excluded. Displayed errors depend on column width. IFERROR may mask underlying failures.",
);
add(
  tools,
  "Bulk Hyperlink Generator",
  mid,
  medium,
  "Build a clickable directory from trusted HTTPS addresses and labels without evaluating worksheet formulas.",
  "Organize reviewed product documentation links.",
  `Dim urlText As String, captionText As String
data = GridOf(src, 2)
${outBook}
PutRow target.Range("A1"), "Resource", "Address"
For r = 2 To UBound(data)
    captionText = Required(data(r, 1), r)
    urlText = Required(data(r, 2), r)
    If LCase$(Left$(urlText, 8)) <> "https://" Or Len(urlText) < 9 Or Len(urlText) > 255 Then Reject "Check HTTPS address at row " & r
    If InStr(urlText, " ") Or InStr(urlText, "@") Or InStr(urlText, "#") Or Application.WorksheetFunction.Clean(urlText) <> urlText Then Reject "Unsupported URL at row " & r
    If InStr("=+-@", Left$(captionText, 1)) > 0 Or Len(captionText) > 255 Then Reject "Check label at row " & r
    target.Hyperlinks.Add Anchor:=target.Cells(r, 1), Address:=urlText, TextToDisplay:=captionText
    target.Cells(r, 2).Value2 = LiteralOf(urlText)
Next r
target.Columns("A:B").AutoFit`,
  "Put reviewed labels in A and complete HTTPS URLs in B beneath headers. Run. Inspect the displayed destinations before clicking.",
  "Excel | https://support.microsoft.com/excel",
  "A clickable Excel label alongside the full address.",
  "Use encoded spaces, no fragments and short links. HTTPS alone does not establish trust. Repeated rows remain separate.",
);
const nest = (s: string) =>
  s
    .split("\n")
    .map((l) => "        " + l)
    .join("\n");
add(
  tools,
  "Master Excel Automation Controller",
  expert,
  "1 sec–10 min",
  "Choose backup, AutoFit, data refresh or PDF export from a single self-contained macro. The four routines are included.",
  "Give report owners one worksheet button for common close-of-week actions.",
  `Dim choice As String
choice = Trim$(InputBox("1 Backup | 2 AutoFit | 3 Refresh | 4 PDF"))
notice = ""
Select Case choice
    Case ""
        GoTo Finish
    Case "1"
${nest(backup)}
    Case "2"
        ${confirm("Resize eligible sheets in place?")}
${nest(fit)}
    Case "3"
        ${confirm("Refresh trusted workbook connections?")}
${nest(refresh)}
    Case "4"
${nest(pdf)}
    Case Else
        Reject "Enter a number from 1 to 4."
End Select`,
  "Save locally. Run option 1 for a backup. Run again for one action at a time. Wait for refresh completion before PDF export and verify print areas.",
  "Enter 1, then rerun and enter 4 after at least one second.",
  "Separate dated folders containing a workbook copy and Workbook.pdf.",
  "AutoFit skips hidden, filtered and protected layouts. Refresh depends on connector settings. Wait a second between file operations to avoid folder collisions.",
);
