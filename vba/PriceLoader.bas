Attribute VB_Name = "PriceLoader"
'==============================================================================
' PriceLoader - Smurfit Westrock CIMA P1 price variance model
' Loads 24 monthly prices per driver into the "Prices" sheet from:
'   - Bloomberg  : BDH daily PX_LAST averaged by month, x multiplier (Config col C).
'                  Drivers with an empty Bloomberg ticker fall back to FRED.
'   - Free (FRED): fred.stlouisfed.org CSV (no API key).
' Config!MaterialTable columns: 1 Driver | 2 Bloomberg ticker | 3 Multiplier | 4 FRED series | 5 Unit
' Driver i is written to Prices column i+1.
' Entry point: LoadPrices (Alt+F8). Windows only (MSXML2, Scripting.Dictionary).
'==============================================================================
Option Explicit

Private Const PRICES_SHEET As String = "Prices"
Private Const CONFIG_SHEET As String = "Config"
Private Const RAW_SHEET As String = "BBG_Raw"
Private Const FIRST_ROW As Long = 2
Private Const N_MONTHS As Long = 24
Private Const BBG_MAX_TRIES As Long = 24        ' 24 x 5 s = 2 minutes

Private mTries As Long
Private mMissing As String
Private mSources As String

'------------------------------------------------------------------------------
Public Sub LoadPrices()
    Dim tbl As Range, i As Long, useBbg As Boolean, anyBbg As Boolean
    Dim src As String, ticker As String

    src = Trim$(CStr(Cfg().Range("DataSource").Value))
    If src <> "Bloomberg" And src <> "Free (FRED)" Then
        MsgBox "Choose 'Bloomberg' or 'Free (FRED)' in Config!B3.", vbExclamation
        Exit Sub
    End If

    Set tbl = Cfg().Range("MaterialTable")
    mMissing = "": mSources = ""

    On Error GoTo Fail
    For i = 1 To tbl.Rows.Count
        ticker = Trim$(CStr(tbl.Cells(i, 2).Value))
        useBbg = (src = "Bloomberg" And Len(ticker) > 0)
        If useBbg Then
            anyBbg = True
        Else
            Application.StatusBar = "Downloading " & tbl.Cells(i, 1).Value & " from FRED..."
            LoadOneFromFRED i, tbl
        End If
    Next i
    On Error GoTo 0

    If anyBbg Then
        StartBloomberg tbl
    Else
        FinishLoad
    End If
    Exit Sub
Fail:
    Application.StatusBar = False
    MsgBox "FRED download failed: " & Err.Description & vbCrLf & _
           "Check your internet connection or corporate proxy.", vbCritical
End Sub

'==============================================================================
' FRED
'==============================================================================
Private Sub LoadOneFromFRED(ByVal i As Long, ByVal tbl As Range)
    Dim series As String, url As String, startD As Date, endD As Date

    startD = Cfg().Range("StartDate").Value
    endD = DateSerial(Year(startD), Month(startD) + N_MONTHS - 1, 1)
    series = Trim$(CStr(tbl.Cells(i, 4).Value))
    If Len(series) = 0 Then Err.Raise vbObjectError + 2, , "No FRED series for " & tbl.Cells(i, 1).Value

    url = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=" & series & _
          "&cosd=" & Format$(startD, "yyyy-mm-dd") & "&coed=" & Format$(endD, "yyyy-mm-dd")
    mMissing = mMissing & WriteMonthly(i + 1, ParseFredCsv(HttpGet(url)), 1#, tbl.Cells(i, 1).Value)
    mSources = mSources & vbCrLf & "  " & tbl.Cells(i, 1).Value & ": FRED " & series
End Sub

Private Function HttpGet(ByVal url As String) As String
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP")      ' uses Windows proxy settings
    http.Open "GET", url, False
    http.Send
    If http.Status <> 200 Then Err.Raise vbObjectError + 1, , "HTTP " & http.Status & " for " & url
    HttpGet = http.responseText
End Function

' "yyyy-mm" -> value. Skips the header and "." (missing).
Private Function ParseFredCsv(ByVal csv As String) As Object
    Dim d As Object, lines() As String, p() As String, k As Long, ln As String
    Set d = CreateObject("Scripting.Dictionary")
    lines = Split(Replace(csv, vbCr, ""), vbLf)
    For k = 1 To UBound(lines)
        ln = Trim$(lines(k))
        If Len(ln) > 0 Then
            p = Split(ln, ",")
            If UBound(p) >= 1 Then
                If p(1) <> "." And Len(p(0)) >= 7 Then d(Left$(p(0), 7)) = Val(p(1))  ' Val is locale-safe
            End If
        End If
    Next k
    Set ParseFredCsv = d
End Function

'==============================================================================
' BLOOMBERG
'==============================================================================
Private Sub StartBloomberg(ByVal tbl As Range)
    Dim raw As Worksheet, i As Long, col As Long, ticker As String
    Dim startD As Date, endD As Date

    startD = Cfg().Range("StartDate").Value
    endD = DateSerial(Year(startD), Month(startD) + N_MONTHS, 0)   ' last day of month 24

    Set raw = GetOrCreateRawSheet()
    raw.Cells.Clear
    For i = 1 To tbl.Rows.Count
        ticker = Trim$(CStr(tbl.Cells(i, 2).Value))
        If Len(ticker) > 0 Then
            col = (i - 1) * 3 + 1                  ' dates | values | gap
            raw.Cells(1, col).Value = ticker
            raw.Cells(2, col).Formula = "=BDH(""" & ticker & """,""PX_LAST"",""" & _
                Format$(startD, "yyyymmdd") & """,""" & Format$(endD, "yyyymmdd") & _
                """,""Per=D"",""Days=T"")"
        End If
    Next i

    mTries = 0
    Application.StatusBar = "Waiting for Bloomberg data..."
    Application.OnTime Now + TimeSerial(0, 0, 5), "PriceLoader.CheckBloomberg"
End Sub

' Called by OnTime until BDH has returned (BDH is asynchronous).
Public Sub CheckBloomberg()
    Dim tbl As Range, raw As Worksheet, i As Long, col As Long, v As Variant

    Set tbl = Cfg().Range("MaterialTable")
    Set raw = ThisWorkbook.Worksheets(RAW_SHEET)
    mTries = mTries + 1

    For i = 1 To tbl.Rows.Count
        If Len(Trim$(CStr(tbl.Cells(i, 2).Value))) > 0 Then
            col = (i - 1) * 3 + 1
            v = raw.Cells(2, col).Value
            If IsError(v) Then                     ' #NAME? -> add-in not loaded
                Application.StatusBar = False
                MsgBox "BDH is not available. Open the Bloomberg Terminal and enable the " & _
                       "Excel add-in, or switch Config!B3 to 'Free (FRED)'.", vbCritical
                Exit Sub
            End If
            If InStr(1, CStr(v), "Requesting", vbTextCompare) > 0 Then
                If mTries < BBG_MAX_TRIES Then
                    Application.OnTime Now + TimeSerial(0, 0, 5), "PriceLoader.CheckBloomberg"
                Else
                    Application.StatusBar = False
                    MsgBox "Bloomberg did not respond within 2 minutes.", vbExclamation
                End If
                Exit Sub
            End If
            If Left$(CStr(v), 3) = "#N/" Then        ' e.g. "#N/A Invalid Security"
                Application.StatusBar = False
                MsgBox "Bloomberg error for " & raw.Cells(1, col).Value & ": " & CStr(v), vbCritical
                Exit Sub
            End If
        End If
    Next i

    AggregateBloomberg raw, tbl
    FinishLoad
End Sub

Private Sub AggregateBloomberg(ByVal raw As Worksheet, ByVal tbl As Range)
    Dim i As Long, col As Long, r As Long, k As String, mult As Double
    Dim sums As Object, cnts As Object, avgs As Object, key As Variant

    For i = 1 To tbl.Rows.Count
        If Len(Trim$(CStr(tbl.Cells(i, 2).Value))) > 0 Then
            col = (i - 1) * 3 + 1
            mult = 1#
            If IsNumeric(tbl.Cells(i, 3).Value) And Not IsEmpty(tbl.Cells(i, 3).Value) Then mult = CDbl(tbl.Cells(i, 3).Value)
            Set sums = CreateObject("Scripting.Dictionary")
            Set cnts = CreateObject("Scripting.Dictionary")
            r = 2
            Do While Not IsEmpty(raw.Cells(r, col).Value)
                If IsDate(raw.Cells(r, col).Value) And Not IsEmpty(raw.Cells(r, col + 1).Value) _
                   And IsNumeric(raw.Cells(r, col + 1).Value) Then
                    k = Format$(raw.Cells(r, col).Value, "yyyy-mm")
                    sums(k) = sums(k) + CDbl(raw.Cells(r, col + 1).Value)
                    cnts(k) = cnts(k) + 1
                End If
                r = r + 1
            Loop
            Set avgs = CreateObject("Scripting.Dictionary")
            For Each key In sums.Keys
                avgs(key) = sums(key) / cnts(key)
            Next key
            mMissing = mMissing & WriteMonthly(i + 1, avgs, mult, tbl.Cells(i, 1).Value)
            mSources = mSources & vbCrLf & "  " & tbl.Cells(i, 1).Value & ": Bloomberg " & _
                       tbl.Cells(i, 2).Value & IIf(mult <> 1#, " x " & mult, "")
        End If
    Next i
End Sub

Private Function GetOrCreateRawSheet() As Worksheet
    On Error Resume Next
    Set GetOrCreateRawSheet = ThisWorkbook.Worksheets(RAW_SHEET)
    On Error GoTo 0
    If GetOrCreateRawSheet Is Nothing Then
        Set GetOrCreateRawSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetOrCreateRawSheet.Name = RAW_SHEET
    End If
End Function

'==============================================================================
' SHARED
'==============================================================================
Private Function Cfg() As Worksheet
    Set Cfg = ThisWorkbook.Worksheets(CONFIG_SHEET)
End Function

' Writes "yyyy-mm" -> value (x mult) into Prices column `col`. Returns missing months.
Private Function WriteMonthly(ByVal col As Long, ByVal data As Object, ByVal mult As Double, _
                              ByVal drvName As String) As String
    Dim ws As Worksheet, r As Long, k As String, miss As String
    Set ws = ThisWorkbook.Worksheets(PRICES_SHEET)
    For r = FIRST_ROW To FIRST_ROW + N_MONTHS - 1
        k = Format$(ws.Cells(r, 1).Value, "yyyy-mm")
        If data.Exists(k) Then
            ws.Cells(r, col).Value = data(k) * mult
        Else
            ws.Cells(r, col).ClearContents
            miss = miss & " " & k
        End If
    Next r
    If Len(miss) > 0 Then WriteMonthly = vbCrLf & drvName & ":" & miss
End Function

Private Sub FinishLoad()
    Cfg().Range("LoadStatus").Value = "Loaded " & Format$(Now, "dd-mmm-yyyy hh:nn") & _
        " -" & Replace(mSources, vbCrLf & "  ", " | ")
    Application.Calculate
    Application.StatusBar = False
    If Len(mMissing) > 0 Then
        MsgBox "Prices loaded, but some months have no data (not yet published?):" & mMissing, vbExclamation
    Else
        MsgBox "Prices loaded:" & mSources, vbInformation
    End If
End Sub
