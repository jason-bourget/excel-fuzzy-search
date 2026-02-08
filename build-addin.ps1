<#
.SYNOPSIS
    Builds FuzzySearch.xlam — a native Excel Add-in for fuzzy cell searching.
.DESCRIPTION
    Creates a .xlam file with VBA code. No web server needed.
    Install via: File > Options > Add-ins > Manage: Excel Add-ins > Go > Browse.
#>

$ErrorActionPreference = "Stop"
$OutputPath = Join-Path $PSScriptRoot "FuzzySearch.xlam"

# ═══════════════════════════════════════════════════════════════════════════════
# VBA: Fuzzy Search Engine (Levenshtein distance, token matching, Soundex)
# ═══════════════════════════════════════════════════════════════════════════════
$vbaFuzzyEngine = @'
Option Explicit

' Levenshtein edit distance between two strings (case-insensitive)
Public Function LevDist(ByVal s1 As String, ByVal s2 As String) As Long
    Dim n As Long, m As Long, d() As Long
    Dim i As Long, j As Long, cost As Long
    s1 = LCase$(s1): s2 = LCase$(s2)
    n = Len(s1): m = Len(s2)
    If n = 0 Then LevDist = m: Exit Function
    If m = 0 Then LevDist = n: Exit Function
    ReDim d(0 To n, 0 To m)
    For i = 0 To n: d(i, 0) = i: Next
    For j = 0 To m: d(0, j) = j: Next
    For i = 1 To n
        For j = 1 To m
            If Mid$(s1, i, 1) = Mid$(s2, j, 1) Then cost = 0 Else cost = 1
            d(i, j) = MinOf3(d(i - 1, j) + 1, d(i, j - 1) + 1, d(i - 1, j - 1) + cost)
        Next j
    Next i
    LevDist = d(n, m)
End Function

Private Function MinOf3(a As Long, b As Long, c As Long) As Long
    MinOf3 = a
    If b < MinOf3 Then MinOf3 = b
    If c < MinOf3 Then MinOf3 = c
End Function

' Token-set score: compare words in any order, best word-to-word match (0-100)
' Includes a quality gate: if no word pair reaches 50%, returns 0 (noise rejection)
Public Function TokenScore(ByVal q As String, ByVal t As String) As Double
    Dim wq() As String, wt() As String
    Dim i As Long, j As Long, best As Double, sc As Double
    Dim total As Double, cnt As Long, mx As Long
    Dim overallBest As Double
    wq = Split(LCase$(Trim$(q)))
    wt = Split(LCase$(Trim$(t)))
    If UBound(wq) < LBound(wq) Or UBound(wt) < LBound(wt) Then
        TokenScore = 0: Exit Function
    End If
    overallBest = 0
    For i = LBound(wq) To UBound(wq)
        If Len(wq(i)) = 0 Then GoTo NxtQ
        best = 0
        For j = LBound(wt) To UBound(wt)
            If Len(wt(j)) = 0 Then GoTo NxtT
            mx = Len(wq(i)): If Len(wt(j)) > mx Then mx = Len(wt(j))
            If mx > 0 Then
                sc = (1 - LevDist(wq(i), wt(j)) / mx) * 100
                If sc > best Then best = sc
            End If
NxtT:
        Next j
        If best > overallBest Then overallBest = best
        total = total + best: cnt = cnt + 1
NxtQ:
    Next i
    ' Quality gate: reject if no word pair achieves >= 50% match
    If overallBest < 50 Then TokenScore = 0: Exit Function
    If cnt > 0 Then TokenScore = total / cnt Else TokenScore = 0
End Function

' Soundex phonetic code (returns 4-char code like "S530")
Public Function SoundexCode(ByVal s As String) As String
    Dim r As String, code As String, prev As String, i As Long
    s = UCase$(Trim$(s))
    If Len(s) = 0 Then SoundexCode = "": Exit Function
    r = Left$(s, 1): prev = SxDigit(r)
    For i = 2 To Len(s)
        code = SxDigit(Mid$(s, i, 1))
        If code <> "0" And code <> prev Then r = r & code
        If Len(r) >= 4 Then Exit For
        If code <> "0" Then prev = code
    Next
    SoundexCode = Left$(r & "000", 4)
End Function

Private Function SxDigit(ByVal c As String) As String
    Select Case c
        Case "B", "F", "P", "V": SxDigit = "1"
        Case "C", "G", "J", "K", "Q", "S", "X", "Z": SxDigit = "2"
        Case "D", "T": SxDigit = "3"
        Case "L": SxDigit = "4"
        Case "M", "N": SxDigit = "5"
        Case "R": SxDigit = "6"
        Case Else: SxDigit = "0"
    End Select
End Function

' Combined fuzzy score (0-100): best of direct + token match, with phonetic boost
Public Function FuzzyScore(ByVal query As String, ByVal target As String) As Long
    Dim q As String, t As String, mx As Long
    Dim dScore As Double, tScore As Double, best As Double
    q = LCase$(Trim$(query)): t = LCase$(Trim$(target))
    If Len(q) = 0 Or Len(t) = 0 Then FuzzyScore = 0: Exit Function
    If q = t Then FuzzyScore = 100: Exit Function
    mx = Len(q): If Len(t) > mx Then mx = Len(t)
    dScore = (1# - LevDist(q, t) / mx) * 100#
    tScore = TokenScore(q, t)
    ' Coverage penalty: only for weak token matches (<80%) where query has far fewer words.
    ' Strong matches (>=80%) mean the user found their word -- no penalty needed.
    Dim qwc As Long, twc As Long, cov As Double
    qwc = UBound(Split(q, " ")) + 1
    twc = UBound(Split(t, " ")) + 1
    If tScore < 80 And twc > qwc Then
        cov = (qwc / twc) * 2#
        If cov > 1# Then cov = 1#
        tScore = tScore * cov
    End If
    best = dScore: If tScore > best Then best = tScore
    If Len(q) >= 2 And Len(t) >= 2 Then
        If SoundexCode(q) = SoundexCode(t) And Len(SoundexCode(q)) > 0 Then
            best = best + 15
        End If
    End If
    If best > 100 Then best = 100
    If best < 0 Then best = 0
    FuzzyScore = CLng(best)
End Function
'@

# ═══════════════════════════════════════════════════════════════════════════════
# VBA: Main entry points (Auto_Open, toolbar, keyboard shortcut)
# ═══════════════════════════════════════════════════════════════════════════════
$vbaMain = @'
Option Explicit

Public Sub ShowFuzzySearch()
    frmSearch.Show vbModeless
End Sub

Public Sub Auto_Open()
    Application.OnKey "^+f", "ShowFuzzySearch"
    
    On Error Resume Next
    Application.CommandBars("Fuzzy Search").Delete
    On Error GoTo 0
    
    Dim bar As CommandBar
    Set bar = Application.CommandBars.Add(Name:="Fuzzy Search", Temporary:=True)
    Dim btn As CommandBarButton
    Set btn = bar.Controls.Add(msoControlButton)
    btn.Caption = " Fuzzy Search "
    btn.Style = msoButtonCaption
    btn.OnAction = "ShowFuzzySearch"
    btn.TooltipText = "Find cells with fuzzy/phonetic search (Ctrl+Shift+F)"
    bar.Visible = True
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    Application.OnKey "^+f"
    Application.CommandBars("Fuzzy Search").Delete
    On Error GoTo 0
End Sub
'@

# ═══════════════════════════════════════════════════════════════════════════════
# VBA: Search Form class — creates the UI dynamically and handles events
# ═══════════════════════════════════════════════════════════════════════════════
$vbaSearchClass = @'
Option Explicit

Private Type TResult
    Text As String
    SheetName As String
    Addr As String
    Score As Long
End Type

Private WithEvents m_btnSearch As MSForms.CommandButton
Private WithEvents m_btnGoTo As MSForms.CommandButton
Private WithEvents m_txtSearch As MSForms.TextBox
Private WithEvents m_lstResults As MSForms.ListBox
Private m_Form As Object
Private m_optSheet As MSForms.OptionButton
Private m_lblStatus As MSForms.Label
Private m_Results() As TResult
Private m_Count As Long

Public Sub Setup(frm As Object)
    Set m_Form = frm
    frm.Caption = "Fuzzy Search"
    frm.Width = 400
    frm.Height = 446
    frm.BackColor = &HF3F3F3
    
    Dim ctrl As Object
    
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblTitle", True)
    With ctrl
        .Caption = "Search:"
        .Left = 14: .Top = 10: .Width = 90: .Height = 16
        .Font.Name = "Segoe UI": .Font.Size = 9
        .BackStyle = 0
    End With
    
    Set m_txtSearch = frm.Controls.Add("Forms.TextBox.1", "txtSearch", True)
    With m_txtSearch
        .Left = 14: .Top = 28: .Width = 278: .Height = 24
        .Font.Name = "Segoe UI": .Font.Size = 10
    End With
    
    Set m_btnSearch = frm.Controls.Add("Forms.CommandButton.1", "btnSearch", True)
    With m_btnSearch
        .Left = 298: .Top = 28: .Width = 82: .Height = 24
        .Caption = "Search"
        .Font.Name = "Segoe UI": .Font.Size = 9
    End With
    
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblScope", True)
    With ctrl
        .Caption = "Scope:"
        .Left = 14: .Top = 62: .Width = 44: .Height = 16
        .Font.Name = "Segoe UI": .Font.Size = 9
        .BackStyle = 0
    End With
    
    Set m_optSheet = frm.Controls.Add("Forms.OptionButton.1", "optSheet", True)
    With m_optSheet
        .Caption = "Current sheet"
        .Left = 62: .Top = 60: .Width = 120: .Height = 20
        .Font.Name = "Segoe UI": .Font.Size = 9
        .BackStyle = 0
        .Value = True
    End With
    
    Set ctrl = frm.Controls.Add("Forms.OptionButton.1", "optWorkbook", True)
    With ctrl
        .Caption = "Entire workbook"
        .Left = 192: .Top = 60: .Width = 140: .Height = 20
        .Font.Name = "Segoe UI": .Font.Size = 9
        .BackStyle = 0
    End With
    
    ' Column header bar
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblHdrBg", True)
    With ctrl
        .Caption = ""
        .Left = 14: .Top = 88: .Width = 366: .Height = 18
        .BackColor = &HE8E6E4
        .BackStyle = 1
        .BorderStyle = 0
    End With
    
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblHdrCell", True)
    With ctrl
        .Caption = "Cell Value"
        .Left = 16: .Top = 89: .Width = 163: .Height = 16
        .Font.Name = "Segoe UI": .Font.Size = 8: .Font.Bold = True
        .ForeColor = &H3A3836
        .BackStyle = 0
    End With
    
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblHdrSheet", True)
    With ctrl
        .Caption = "Worksheet"
        .Left = 181: .Top = 89: .Width = 118: .Height = 16
        .Font.Name = "Segoe UI": .Font.Size = 8: .Font.Bold = True
        .ForeColor = &H3A3836
        .BackStyle = 0
    End With
    
    Set ctrl = frm.Controls.Add("Forms.Label.1", "lblHdrMatch", True)
    With ctrl
        .Caption = "Match"
        .Left = 321: .Top = 89: .Width = 56: .Height = 16
        .Font.Name = "Segoe UI": .Font.Size = 8: .Font.Bold = True
        .ForeColor = &H3A3836
        .BackStyle = 0
    End With
    
    Set m_lstResults = frm.Controls.Add("Forms.ListBox.1", "lstResults", True)
    With m_lstResults
        .Left = 14: .Top = 106: .Width = 366: .Height = 258
        .Font.Name = "Segoe UI": .Font.Size = 9
        .ColumnCount = 3
        .ColumnWidths = "165;120;60"
        .BorderStyle = 1
    End With
    
    Set m_lblStatus = frm.Controls.Add("Forms.Label.1", "lblStatus", True)
    With m_lblStatus
        .Caption = "Enter a search term and press Search or Enter."
        .Left = 14: .Top = 374: .Width = 240: .Height = 16
        .Font.Name = "Segoe UI": .Font.Size = 8
        .ForeColor = &H5C5E60
        .BackStyle = 0
    End With
    
    Set m_btnGoTo = frm.Controls.Add("Forms.CommandButton.1", "btnGoTo", True)
    With m_btnGoTo
        .Left = 264: .Top = 370: .Width = 116: .Height = 26
        .Caption = "Go To Cell"
        .Font.Name = "Segoe UI": .Font.Size = 9
    End With
    
    m_Count = 0
    m_txtSearch.SetFocus
End Sub

Private Sub m_btnSearch_Click()
    DoSearch
End Sub

Private Sub m_txtSearch_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then
        DoSearch
        KeyCode = 0
    End If
End Sub

Private Sub m_lstResults_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    GoToSelected
End Sub

Private Sub m_btnGoTo_Click()
    GoToSelected
End Sub

Private Sub DoSearch()
    Dim query As String
    query = Trim$(m_txtSearch.Text)
    If Len(query) = 0 Then
        m_lblStatus.Caption = "Please enter a search term."
        Exit Sub
    End If
    
    m_lblStatus.Caption = "Searching..."
    m_lstResults.Clear
    m_Count = 0
    DoEvents
    
    Dim tempR() As TResult
    Dim tc As Long
    ReDim tempR(1 To 5000)
    tc = 0
    
    If m_optSheet.Value Then
        CollectFromSheet ActiveSheet, query, tempR, tc
    Else
        Dim si As Long
        For si = 1 To ActiveWorkbook.Worksheets.Count
            CollectFromSheet ActiveWorkbook.Worksheets(si), query, tempR, tc
        Next si
    End If
    
    ' Find the top score, then keep only results within 15 points of it
    Dim topScore As Long
    topScore = 0
    Dim idx2 As Long
    For idx2 = 1 To tc
        If tempR(idx2).Score > topScore Then topScore = tempR(idx2).Score
    Next idx2
    
    Dim cutoff As Long
    cutoff = topScore - 15
    If cutoff < 40 Then cutoff = 40
    
    ' Filter to only results >= cutoff
    Dim filtR() As TResult, fc As Long
    fc = 0
    If tc > 0 Then
        ReDim filtR(1 To tc)
        For idx2 = 1 To tc
            If tempR(idx2).Score >= cutoff Then
                fc = fc + 1
                filtR(fc) = tempR(idx2)
            End If
        Next idx2
    End If
    
    ' Partial selection sort — only find top 50
    If fc > 0 Then
        ReDim Preserve filtR(1 To fc)
        Dim maxSort As Long, ii As Long, jj As Long, bestIdx As Long, tmp As TResult
        maxSort = fc: If maxSort > 50 Then maxSort = 50
        For ii = 1 To maxSort
            bestIdx = ii
            For jj = ii + 1 To fc
                If filtR(jj).Score > filtR(bestIdx).Score Then bestIdx = jj
            Next jj
            If bestIdx <> ii Then
                tmp = filtR(ii): filtR(ii) = filtR(bestIdx): filtR(bestIdx) = tmp
            End If
        Next ii
    End If
    
    Dim maxShow As Long
    maxShow = fc: If maxShow > 50 Then maxShow = 50
    m_Count = maxShow
    If maxShow > 0 Then ReDim m_Results(1 To maxShow)
    
    Dim k As Long
    For k = 1 To maxShow
        m_Results(k) = filtR(k)
        m_lstResults.AddItem filtR(k).Text
        m_lstResults.List(k - 1, 1) = filtR(k).SheetName & "!" & filtR(k).Addr
        m_lstResults.List(k - 1, 2) = filtR(k).Score & "%"
    Next k
    
    If maxShow = 0 Then
        m_lblStatus.Caption = "No matches for """ & query & """."
    ElseIf maxShow = 1 Then
        m_lblStatus.Caption = "1 result."
    Else
        m_lblStatus.Caption = maxShow & " results."
    End If
End Sub

Private Sub CollectFromSheet(ws As Worksheet, query As String, ByRef arr() As TResult, ByRef cnt As Long)
    Dim rng As Range
    On Error Resume Next
    Set rng = ws.UsedRange
    On Error GoTo 0
    If rng Is Nothing Then Exit Sub
    
    Dim vals As Variant
    If rng.Cells.Count = 1 Then
        ReDim vals(1 To 1, 1 To 1)
        vals(1, 1) = rng.Value
    Else
        vals = rng.Value
    End If
    
    Dim r As Long, c As Long, cellText As String, score As Long
    For r = 1 To UBound(vals, 1)
        For c = 1 To UBound(vals, 2)
            If Not IsError(vals(r, c)) Then
                cellText = Trim$(CStr(vals(r, c) & ""))
            Else
                cellText = ""
            End If
            If Len(cellText) > 0 And Len(cellText) < 300 Then
                score = FuzzyScore(query, cellText)
                If score >= 40 Then
                    cnt = cnt + 1
                    If cnt > UBound(arr) Then ReDim Preserve arr(1 To cnt + 5000)
                    arr(cnt).Text = Left$(cellText, 120)
                    arr(cnt).SheetName = ws.Name
                    arr(cnt).Addr = rng.Cells(r, c).Address(False, False)
                    arr(cnt).Score = score
                End If
            End If
        Next c
    Next r
End Sub

Private Sub GoToSelected()
    If m_lstResults.ListIndex < 0 Then
        m_lblStatus.Caption = "Select a result first."
        Exit Sub
    End If
    Dim idx As Long: idx = m_lstResults.ListIndex + 1
    If idx < 1 Or idx > m_Count Then Exit Sub
    
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets(m_Results(idx).SheetName)
    If Not ws Is Nothing Then
        ws.Activate
        ws.Range(m_Results(idx).Addr).Select
        m_lblStatus.Caption = ">> " & m_Results(idx).SheetName & "!" & m_Results(idx).Addr
    Else
        m_lblStatus.Caption = "Sheet not found."
    End If
    On Error GoTo 0
End Sub
'@

# ═══════════════════════════════════════════════════════════════════════════════
# VBA: UserForm code (bare form — UI created dynamically by clsSearchForm)
# ═══════════════════════════════════════════════════════════════════════════════
$vbaFormCode = @'
Option Explicit

Private m_Handler As clsSearchForm

Private Sub UserForm_Initialize()
    Set m_Handler = New clsSearchForm
    m_Handler.Setup Me
End Sub

Private Sub UserForm_Terminate()
    Set m_Handler = Nothing
End Sub
'@

# ═══════════════════════════════════════════════════════════════════════════════
# Build the .xlam
# ═══════════════════════════════════════════════════════════════════════════════

Write-Host ""
Write-Host "Building FuzzySearch.xlam..." -ForegroundColor Cyan
Write-Host ""

# Ensure VBOM (VBA project object model) access is enabled
$regPath = "HKCU:\Software\Microsoft\Office\16.0\Excel\Security"
if (-not (Test-Path $regPath)) { New-Item -Path $regPath -Force | Out-Null }
$origVBOM = $null
try { $origVBOM = (Get-ItemProperty -Path $regPath -Name "AccessVBOM" -ErrorAction Stop).AccessVBOM } catch {}
Set-ItemProperty -Path $regPath -Name "AccessVBOM" -Value 1 -Type DWord -Force
Write-Host "[OK] Enabled VBA project object model access" -ForegroundColor Green

$excel = $null
$wb = $null

try {
    # Close any running Excel first to avoid conflicts
    Write-Host "[..] Starting Excel automation..."
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    Write-Host "[OK] Excel COM started" -ForegroundColor Green

    $wb = $excel.Workbooks.Add()
    $vbp = $wb.VBProject

    # 1. Add UserForm first (adds MSForms reference to the project)
    Write-Host "[..] Adding UserForm..."
    $frm = $vbp.VBComponents.Add(3)   # 3 = vbext_ct_MSForm
    $frm.Name = "frmSearch"
    $cm = $frm.CodeModule
    if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
    $cm.AddFromString($vbaFormCode)
    Write-Host "[OK] frmSearch UserForm added" -ForegroundColor Green

    # 2. Add fuzzy search engine module
    Write-Host "[..] Adding fuzzy search engine..."
    $mod1 = $vbp.VBComponents.Add(1)   # 1 = vbext_ct_StdModule
    $mod1.Name = "modFuzzyEngine"
    $mod1.CodeModule.AddFromString($vbaFuzzyEngine)
    Write-Host "[OK] modFuzzyEngine added" -ForegroundColor Green

    # 3. Add main entry points module
    Write-Host "[..] Adding main module..."
    $mod2 = $vbp.VBComponents.Add(1)
    $mod2.Name = "modMain"
    $mod2.CodeModule.AddFromString($vbaMain)
    Write-Host "[OK] modMain added" -ForegroundColor Green

    # 4. Add search form class (dynamic UI + event handling)
    Write-Host "[..] Adding search form class..."
    $cls = $vbp.VBComponents.Add(2)    # 2 = vbext_ct_ClassModule
    $cls.Name = "clsSearchForm"
    $cls.CodeModule.AddFromString($vbaSearchClass)
    Write-Host "[OK] clsSearchForm added" -ForegroundColor Green

    # 5. Remove default empty sheets' modules (optional cleanup)
    # The workbook still has Sheet1, but that's fine for an .xlam

    # 6. Save as .xlam
    $outFull = [System.IO.Path]::GetFullPath($OutputPath)
    if (Test-Path $outFull) { Remove-Item $outFull -Force }
    $wb.SaveAs($outFull, 55)   # 55 = xlOpenXMLAddIn
    Write-Host ""
    Write-Host "[OK] Add-in saved: $outFull" -ForegroundColor Green

} catch {
    Write-Host ""
    Write-Host "[ERROR] $($_.Exception.Message)" -ForegroundColor Red
    Write-Host $_.ScriptStackTrace -ForegroundColor DarkRed
} finally {
    if ($wb) { try { $wb.Close($false) } catch {} }
    if ($excel) {
        try { $excel.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    }
    [GC]::Collect()

    # Restore original VBOM setting
    if ($null -ne $origVBOM) {
        Set-ItemProperty -Path $regPath -Name "AccessVBOM" -Value $origVBOM -Type DWord -Force
    } else {
        Remove-ItemProperty -Path $regPath -Name "AccessVBOM" -ErrorAction SilentlyContinue
    }
    Write-Host "[OK] Restored VBOM setting" -ForegroundColor Green
}

Write-Host ""
Write-Host "=== Installation ===" -ForegroundColor Yellow
Write-Host "1. Open Excel"
Write-Host "2. File > Options > Add-ins"
Write-Host "3. At the bottom: Manage: Excel Add-ins > Go"
Write-Host "4. Click Browse, select: $outFull"
Write-Host "5. Check the box next to 'FuzzySearch' and click OK"
Write-Host ""
Write-Host "Then use Ctrl+Shift+F or the 'Fuzzy Search' button in the Add-Ins tab."
Write-Host ""
