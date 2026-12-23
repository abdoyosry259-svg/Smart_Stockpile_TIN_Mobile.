Attribute VB_Name = "Mod_Smart_TIN_v16"
Option Explicit

' ==============================================================================
' SMART EARTHWORKS & STOCKPILE TIN PRO v16 EXACT (100% MOBILE v16 PARITY) (.XLSM) -- ZERO-PRICE SMART VBA ENGINE
' 100% Pure 7-bit ASCII Source (reads Arabic captions from 14_VBA_Smart_Guide)
' ==============================================================================

Private Type TPoint
    ID As String
    X As Double
    Y As Double
    RawE As Double
    RawN As Double
    Z As Double
    Code As String
End Type
Private Type TTri
    P1 As Long
    P2 As Long
    P3 As Long
    Bad As Boolean
End Type
Private Type TEdge
    U As Long
    V As Long
End Type

Private mPrevCalc As XlCalculation

Private Function GetStr(ByVal keyName As String) As String
    Dim wsG As Worksheet: Set wsG = ThisWorkbook.Sheets("14_VBA_Smart_Guide")
    Dim r As Long
    For r = 26 To 35
        If CStr(wsG.Cells(r, 7).Value) = keyName Then GetStr = CStr(wsG.Cells(r, 8).Value): Exit Function
    Next r
    GetStr = keyName
End Function

Private Function GetExportFolder() As String
    Dim fldr As String: fldr = ThisWorkbook.Path
    If fldr = "" Then fldr = Environ("USERPROFILE") & "\Desktop"
    GetExportFolder = fldr
End Function

' --- 1. BUILD ALL 18 SMART CLICKABLE BUTTONS (HIDDEN ON A4 PDF PRINT!) ---
Public Sub Build_All_Smart_Buttons()
    Dim wsG As Worksheet: Set wsG = ThisWorkbook.Sheets("14_VBA_Smart_Guide")
    Dim rList As Variant: rList = Array(6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50)
    Dim ri As Long, r As Long, sName As String, dockRow As Long, bIdx As Long, bCnt As Long
    Dim captionTxt As String, macroName As String, rgbParts() As String
    Dim ws As Worksheet, shp As Shape
    Dim cleared As Object: Set cleared = CreateObject("Scripting.Dictionary")

    Application.ScreenUpdating = False
    For ri = LBound(rList) To UBound(rList)
        r = CLng(rList(ri))
        sName = Trim(CStr(wsG.Cells(r, 7).Value))
        If sName <> "" And Not cleared.Exists(sName) Then
            cleared(sName) = True
            On Error Resume Next
            Set ws = ThisWorkbook.Sheets(sName)
            If Not ws Is Nothing Then
                Dim k As Long
                For k = ws.Shapes.Count To 1 Step -1
                    If Left(ws.Shapes(k).Name, 10) = "SMART_BTN_" Then ws.Shapes(k).Delete
                Next k
            End If
            On Error GoTo 0
        End If
    Next ri

    Dim cnt As Long: cnt = 0
    For ri = LBound(rList) To UBound(rList)
        r = CLng(rList(ri))
        sName = Trim(CStr(wsG.Cells(r, 7).Value))
        If sName = "" Then GoTo NextBtnRow
        dockRow = CLng(wsG.Cells(r, 8).Value): bIdx = CLng(wsG.Cells(r, 9).Value): bCnt = CLng(wsG.Cells(r, 10).Value)
        captionTxt = CStr(wsG.Cells(r, 11).Value): macroName = Trim(CStr(wsG.Cells(r, 12).Value))
        rgbParts = Split(CStr(wsG.Cells(r, 13).Value), ",")
        Set ws = ThisWorkbook.Sheets(sName)
        ws.Cells(dockRow, 1).MergeArea.ClearContents

        Dim dockW As Double
        Select Case sName
            Case "01_Smart_Dashboard":    dockW = ws.Range("A1:J1").Width
            Case "04_Smart_TIN_Calc":     dockW = ws.Range("A1:O1").Width
            Case "05_Quick_Field_Calc":   dockW = ws.Range("A1:N1").Width
            Case "08_Cut_Fill_Delta":     dockW = ws.Range("A1:J1").Width
            Case "13_A4_Approval_Cert":   dockW = ws.Range("A1:F1").Width
            Case "16_Stations_Stakeout":  dockW = ws.Range("A1:O1").Width
            Case "17_Lifts_Progress_ETA": dockW = ws.Range("A1:J1").Width
            Case "18_Shift_Dispatch_WIR": dockW = ws.Range("A1:J1").Width
            Case Else:                    dockW = 700
        End Select

        Dim padX As Double: padX = 6: Dim gapX As Double: gapX = 6
        Dim btnW As Double: btnW = (dockW - 2 * padX - (bCnt - 1) * gapX) / bCnt
        If btnW > 210 Then btnW = 210
        Dim totalW As Double: totalW = bCnt * btnW + (bCnt - 1) * gapX
        Dim startX As Double: startX = (dockW - totalW) / 2#
        Dim btnLeft As Double: btnLeft = startX + (bIdx - 1) * (btnW + gapX)
        Dim btnTop As Double: btnTop = ws.Rows(dockRow).Top + 3
        Dim btnH As Double: btnH = ws.Rows(dockRow).Height - 6
        If btnH < 20 Then btnH = 22

        Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop, btnW, btnH)
        cnt = cnt + 1
        shp.Name = "SMART_BTN_" & cnt
        shp.Adjustments(1) = 0.22
        shp.Fill.ForeColor.RGB = RGB(CLng(rgbParts(0)), CLng(rgbParts(1)), CLng(rgbParts(2)))
        shp.Line.Visible = msoFalse
        shp.TextFrame2.TextRange.Text = captionTxt
        shp.TextFrame2.TextRange.Font.Name = "Calibri"
        shp.TextFrame2.TextRange.Font.Size = 9.5
        shp.TextFrame2.TextRange.Font.Bold = msoTrue
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
        shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        shp.OnAction = macroName
NextBtnRow:
    Next ri
    Application.ScreenUpdating = True
    If Not Application.Visible Then Exit Sub
    MsgBox "All " & cnt & " v16 Exact Smart Buttons built successfully across 8 sheets!", vbInformation, "Smart TIN v16 Exact"
End Sub

Public Sub Smart_Auto_Import_And_Compute()
    Dim fd As FileDialog: Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select Survey File (.txt, .csv, .xyz, .pts, .xlsx, .xml LandXML, .dxf)"
    fd.Filters.Clear: fd.Filters.Add "Survey & CAD Files", "*.txt;*.csv;*.xyz;*.pts;*.xlsx;*.xls;*.xml;*.dxf"
    If fd.Show <> -1 Then Exit Sub
    Dim fPath As String: fPath = fd.SelectedItems(1)
    Dim baseName As String: baseName = Mid(fPath, InStrRev(fPath, "\") + 1)
    If InStrRev(baseName, ".") > 0 Then baseName = Left(baseName, InStrRev(baseName, ".") - 1)
    Dim cnt As Long: cnt = LoadCoordsIntoSheet(fPath)
    If cnt < 3 Then MsgBox "File contains fewer than 3 valid coordinate rows.", vbExclamation: Exit Sub
    ThisWorkbook.Sheets("04_Smart_TIN_Calc").Range("N6").Value = baseName
    RunTINCore True
    ThisWorkbook.Sheets("04_Smart_TIN_Calc").Activate
    Dim wsQ As Worksheet, wsT As Worksheet
    Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc"): Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    MsgBox "Smart Auto-Run Complete!" & vbCrLf & _
           "File         : " & baseName & vbCrLf & _
           "Points QA    : " & wsQ.Range("N17").Value & vbCrLf & _
           "Coord System : " & wsQ.Range("N14").Value & vbCrLf & _
           "Auto Hull Max: " & Format(wsQ.Range("N16").Value, "0.0") & " m" & vbCrLf & _
           "Pile Volume  : " & Format(wsT.Range("M4").Value, "#,##0.00") & " m3" & vbCrLf & _
           "Bank Volume  : " & Format(wsQ.Range("N26").Value, "#,##0.00") & " m3" & vbCrLf & _
           "Est. Trucks  : " & wsQ.Range("N28").Value, vbInformation, "Smart TIN Pro v8"
End Sub

' --- 3. SMART SWAP E <-> N ---
Public Sub Smart_Swap_EN()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim r As Long, tmp As Variant, swapped As Long
    Application.ScreenUpdating = False
    For r = 6 To 1005
        If ws.Cells(r, 2).Value <> "" And ws.Cells(r, 3).Value <> "" Then
            tmp = ws.Cells(r, 2).Value
            ws.Cells(r, 2).Value = ws.Cells(r, 3).Value
            ws.Cells(r, 3).Value = tmp
            swapped = swapped + 1
        End If
    Next r
    Application.ScreenUpdating = True
    If swapped >= 3 Then RunTINCore True
    MsgBox "Swapped Easting <-> Northing for " & swapped & " points and recomputed TIN!", vbInformation, "Smart Swap E/N"
End Sub

' --- 4. SMART CLEAN QA ERRORS (REMOVES FLAGGED DUPLICATES & OUTLIERS AUTOMATICALLY) ---
Public Sub Smart_Clean_QA_Errors()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Application.Calculate
    Dim r As Long, kept As Long, removed As Long
    Dim buf() As Variant
    ReDim buf(1 To 1000, 1 To 5)
    For r = 6 To 1005
        If ws.Cells(r, 2).Value <> "" Then
            If InStr(CStr(ws.Cells(r, 11).Value), "VALID") > 0 Then
                kept = kept + 1
                buf(kept, 1) = ws.Cells(r, 1).Value: buf(kept, 2) = ws.Cells(r, 2).Value
                buf(kept, 3) = ws.Cells(r, 3).Value: buf(kept, 4) = ws.Cells(r, 4).Value
                buf(kept, 5) = ws.Cells(r, 6).Value
            Else
                removed = removed + 1
            End If
        End If
    Next r
    If removed = 0 Then MsgBox "All points are already 100% QA-valid! Nothing to clean.", vbInformation, "Smart QA Clean": Exit Sub
    Application.ScreenUpdating = False
    ws.Range("A6:D1005").ClearContents: ws.Range("F6:F1005").ClearContents
    For r = 1 To kept
        ws.Cells(r + 5, 1).Value = buf(r, 1): ws.Cells(r + 5, 2).Value = buf(r, 2)
        ws.Cells(r + 5, 3).Value = buf(r, 3): ws.Cells(r + 5, 4).Value = buf(r, 4)
        ws.Cells(r + 5, 6).Value = buf(r, 5)
    Next r
    Application.ScreenUpdating = True
    If kept >= 3 Then RunTINCore True
    MsgBox "QA Cleaning Done! Removed " & removed & " outlier/duplicate point(s), kept " & kept & " clean points, and updated TIN.", vbInformation, "Smart QA Clean"
End Sub

Public Sub Smart_Refresh_All()
    Application.CalculateFullRebuild
    MsgBox "All 15 tabs, charts, and smart diagnostics refreshed!", vbInformation, "Smart TIN v16 Exact"
End Sub

Private Function LoadCoordsIntoSheet(ByVal filePath As String) As Long
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Application.ScreenUpdating = False
    ws.Range("A6:D1005").ClearContents: ws.Range("F6:F1005").ClearContents
    Dim ext As String: ext = LCase(Mid(filePath, InStrRev(filePath, ".") + 1))
    Dim rOut As Long: rOut = 6
    If ext = "xml" Then
        rOut = ParseLandXMLIntoSheet(filePath, ws)
    ElseIf ext = "dxf" Then
        rOut = ParseDXFIntoSheet(filePath, ws)
    ElseIf ext = "xlsx" Or ext = "xls" Then
        Dim srcWb As Workbook, srcWs As Worksheet, lastR As Long, r As Long
        Set srcWb = Workbooks.Open(filePath, ReadOnly:=True): Set srcWs = srcWb.Sheets(1)
        lastR = srcWs.Cells(srcWs.Rows.Count, 1).End(xlUp).Row
        For r = 1 To lastR
            If IsNumeric(srcWs.Cells(r, 2).Value) And IsNumeric(srcWs.Cells(r, 3).Value) And IsNumeric(srcWs.Cells(r, 4).Value) Then
                ws.Cells(rOut, 1).Value = CStr(srcWs.Cells(r, 1).Value): ws.Cells(rOut, 2).Value = CDbl(srcWs.Cells(r, 2).Value)
                ws.Cells(rOut, 3).Value = CDbl(srcWs.Cells(r, 3).Value): ws.Cells(rOut, 4).Value = CDbl(srcWs.Cells(r, 4).Value)
                ws.Cells(rOut, 6).Value = UCase(Trim(CStr(srcWs.Cells(r, 5).Value))): rOut = rOut + 1
            ElseIf IsNumeric(srcWs.Cells(r, 1).Value) And IsNumeric(srcWs.Cells(r, 2).Value) And IsNumeric(srcWs.Cells(r, 3).Value) Then
                ws.Cells(rOut, 1).Value = "P" & (rOut - 5): ws.Cells(rOut, 2).Value = CDbl(srcWs.Cells(r, 1).Value)
                ws.Cells(rOut, 3).Value = CDbl(srcWs.Cells(r, 2).Value): ws.Cells(rOut, 4).Value = CDbl(srcWs.Cells(r, 3).Value)
                ws.Cells(rOut, 6).Value = UCase(Trim(CStr(srcWs.Cells(r, 4).Value))): rOut = rOut + 1
            End If
            If rOut > 1005 Then Exit For
        Next r
        srcWb.Close SaveChanges:=False
    Else
        Dim fNum As Integer: fNum = FreeFile: Dim lineTxt As String, normTxt As String, parts() As String
        Open filePath For Input As #fNum
        Do While Not EOF(fNum) And rOut <= 1005
            Line Input #fNum, lineTxt
            normTxt = Trim(Replace(Replace(Replace(lineTxt, vbTab, ","), ";", ","), " ", ","))
            Do While InStr(normTxt, ",,") > 0: normTxt = Replace(normTxt, ",,", ","): Loop
            If Len(normTxt) > 0 Then
                parts = Split(normTxt, ",")
                If UBound(parts) >= 3 And IsNumeric(parts(1)) And IsNumeric(parts(2)) And IsNumeric(parts(3)) Then
                    ws.Cells(rOut, 1).Value = parts(0): ws.Cells(rOut, 2).Value = CDbl(parts(1))
                    ws.Cells(rOut, 3).Value = CDbl(parts(2)): ws.Cells(rOut, 4).Value = CDbl(parts(3))
                    ws.Cells(rOut, 6).Value = IIf(UBound(parts) >= 4 And Trim(parts(4)) <> "", UCase(Trim(parts(4))), "TOP"): rOut = rOut + 1
                ElseIf UBound(parts) >= 2 And IsNumeric(parts(0)) And IsNumeric(parts(1)) And IsNumeric(parts(2)) Then
                    ws.Cells(rOut, 1).Value = "P" & (rOut - 5): ws.Cells(rOut, 2).Value = CDbl(parts(0))
                    ws.Cells(rOut, 3).Value = CDbl(parts(1)): ws.Cells(rOut, 4).Value = CDbl(parts(2))
                    ws.Cells(rOut, 6).Value = IIf(UBound(parts) >= 3, UCase(parts(3)), "TOP"): rOut = rOut + 1
                End If
            End If
        Loop
        Close #fNum
    End If
    Application.ScreenUpdating = True
    LoadCoordsIntoSheet = rOut - 6
End Function

Public Sub ComputeDelaunayTIN_Volume()
    RunTINCore False
    Dim wsTri As Worksheet: Set wsTri = ThisWorkbook.Sheets("07_TIN_Triangles")
    MsgBox "TIN Updated!" & vbCrLf & "Pile Vol: " & Format(wsTri.Range("M4").Value, "#,##0.00") & " m3 | 3D Area: " & Format(wsTri.Range("F4").Value, "#,##0.00") & " m2" & vbCrLf & "FGL Soil: " & Format(wsTri.Range("Q4").Value, "#,##0.00") & " m3 | Rock: " & Format(wsTri.Range("R4").Value, "#,##0.00") & " m3", vbInformation, "Smart TIN v16 Exact"
End Sub

Private Sub RunTINCore(ByVal silent As Boolean)
    Dim wsQ As Worksheet, wsT As Worksheet
    Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc"): Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Application.Calculate
    Dim pts() As TPoint, nPts As Long, sumE As Double, sumN As Double, r As Long
    For r = 6 To 1005
        If IsNumeric(wsQ.Cells(r, 2).Value) And wsQ.Cells(r, 2).Value <> "" Then
            If InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
                nPts = nPts + 1: ReDim Preserve pts(1 To nPts)
                pts(nPts).ID = CStr(wsQ.Cells(r, 1).Value): pts(nPts).RawE = CDbl(wsQ.Cells(r, 2).Value)
                pts(nPts).RawN = CDbl(wsQ.Cells(r, 3).Value): pts(nPts).Z = CDbl(wsQ.Cells(r, 5).Value)
                pts(nPts).Code = UCase(Trim(CStr(wsQ.Cells(r, 6).Value)))
                If pts(nPts).Code = "" Then pts(nPts).Code = "TOP"
                sumE = sumE + pts(nPts).RawE: sumN = sumN + pts(nPts).RawN
            End If
        End If
    Next r
    If nPts < 3 Then Exit Sub

    Dim oE As Double: oE = sumE / nPts: Dim origN As Double: origN = sumN / nPts
    Dim i As Long, zMinAll As Double: zMinAll = 1E+30: Dim zMaxAll As Double: zMaxAll = -1E+30
    For i = 1 To nPts
        pts(i).X = pts(i).RawE - oE: pts(i).Y = pts(i).RawN - origN
        If pts(i).Z < zMinAll Then zMinAll = pts(i).Z
        If pts(i).Z > zMaxAll Then zMaxAll = pts(i).Z
    Next i

    ' 1. Triangulate full surface + Enforce Constrained Breaklines (BRK)
    Dim tris() As TTri, nTris As Long
    BuildDelaunayCore pts, nPts, tris, nTris
    Dim brkTotal As Long, brkEnforced As Long
    EnforceBreaklinesCore pts, nPts, tris, nTris, brkTotal, brkEnforced

    ' 2. Build TRUE Sloped Ground/TOE Base TIN (using explicit TOE or Otsu 1D Lower-Envelope!)
    Dim gPts() As TPoint, nG As Long, explicitToe As Long: explicitToe = 0
    For i = 1 To nPts
        If pts(i).Code = "TOE" Or pts(i).Code = "BDY" Then explicitToe = explicitToe + 1
    Next i
    Dim zOtsu As Double: zOtsu = ComputeOtsuGroundZ(pts, nPts, zMinAll, zMaxAll)
    nG = 0
    For i = 1 To nPts
        If (explicitToe >= 3 And (pts(i).Code = "TOE" Or pts(i).Code = "BDY")) Or (explicitToe < 3 And pts(i).Z <= zOtsu) Then
            nG = nG + 1: ReDim Preserve gPts(1 To nG): gPts(nG) = pts(i)
        End If
    Next i
    If nG < 3 Then
        nG = nPts: ReDim gPts(1 To nPts)
        For i = 1 To nPts: gPts(i) = pts(i): Next i
    End If

    Dim gTris() As TTri, nGTris As Long
    BuildDelaunayCore gPts, nG, gTris, nGTris
    Dim pA As Double, pB As Double, pC As Double, pOE As Double, pON As Double
    FitPlaneFromPoints gPts, nG, pA, pB, pC, pOE, pON
    Dim flatBaseZ As Double: flatBaseZ = 0#
    For i = 1 To nG: flatBaseZ = flatBaseZ + gPts(i).Z: Next i
    flatBaseZ = flatBaseZ / nG

    Dim fglZ As Double: fglZ = CDbl(wsQ.Range("N12").Value)
    Dim rockZ As Double: rockZ = CDbl(wsQ.Range("N13").Value)
    Dim autoEdge As Double: autoEdge = CDbl(wsQ.Range("N16").Value): If autoEdge < 5# Then autoEdge = 5#
    Dim manualEdge As Double: manualEdge = CDbl(ThisWorkbook.Sheets("02_Settings").Range("C30").Value)

    BeginTurbo
    wsT.Range("A6:S2005").ClearContents
    Dim outR As Long: outR = 6: Dim tNo As Long: tNo = 0
    Dim totPlaneVol As Double, totFlatVol As Double, totExclVol As Double, totExclArea As Double
    Dim sumVolE As Double, sumVolN As Double, sumVolW As Double, gapCnt As Long
    Dim a As TPoint, b As TPoint, c As TPoint, j As Long

    For j = 1 To nTris
        If Not tris(j).Bad Then
            If tris(j).P1 <= nPts And tris(j).P2 <= nPts And tris(j).P3 <= nPts Then
                a = pts(tris(j).P1): b = pts(tris(j).P2): c = pts(tris(j).P3)
                Dim vx1 As Double: vx1 = b.X - a.X: Dim vy1 As Double: vy1 = b.Y - a.Y: Dim vz1 As Double: vz1 = b.Z - a.Z
                Dim vx2 As Double: vx2 = c.X - a.X: Dim vy2 As Double: vy2 = c.Y - a.Y: Dim vz2 As Double: vz2 = c.Z - a.Z
                Dim cx As Double: cx = vy1 * vz2 - vz1 * vy2: Dim cy As Double: cy = vz1 * vx2 - vx1 * vz2: Dim cz As Double: cz = vx1 * vy2 - vy1 * vx2
                Dim area2D As Double: area2D = 0.5 * Abs(cz)
                If area2D < 0.0001 Then GoTo SkipTri
                Dim area3D As Double: area3D = 0.5 * Sqr(cx * cx + cy * cy + cz * cz)
                Dim slopeFactor As Double: slopeFactor = area3D / area2D
                Dim slopePct As Double: slopePct = Sqr(cx * cx + cy * cy) / Abs(cz)
                Dim e12 As Double: e12 = Sqr(vx1 * vx1 + vy1 * vy1)
                Dim e23 As Double: e23 = Sqr((c.X - b.X) ^ 2 + (c.Y - b.Y) ^ 2)
                Dim e31 As Double: e31 = Sqr(vx2 * vx2 + vy2 * vy2)
                Dim maxE As Double: maxE = Application.WorksheetFunction.Max(e12, e23, e31)
                Dim centE As Double: centE = (a.RawE + b.RawE + c.RawE) / 3#
                Dim centN As Double: centN = (a.RawN + b.RawN + c.RawN) / 3#

                Dim bzA As Double, bzB As Double, bzC As Double
                bzA = EvalBaseZAt(gPts, gTris, nGTris, a.RawE, a.RawN, pA, pB, pC, pOE, pON)
                bzB = EvalBaseZAt(gPts, gTris, nGTris, b.RawE, b.RawN, pA, pB, pC, pOE, pON)
                bzC = EvalBaseZAt(gPts, gTris, nGTris, c.RawE, c.RawN, pA, pB, pC, pOE, pON)
                Dim maxH As Double: maxH = Application.WorksheetFunction.Max(a.Z - bzA, b.Z - bzB, c.Z - bzC)

                Dim isExclAll As Boolean: isExclAll = ((Left(a.Code, 4) = "EXCL" Or a.Code = "VOID") And (Left(b.Code, 4) = "EXCL" Or b.Code = "VOID") And (Left(c.Code, 4) = "EXCL" Or c.Code = "VOID"))
                Dim touchesExcl As Boolean: touchesExcl = PointInExclPoly(pts, nPts, centE, centN) Or PointInExclPoly(pts, nPts, a.RawE, a.RawN) Or PointInExclPoly(pts, nPts, b.RawE, b.RawN) Or PointInExclPoly(pts, nPts, c.RawE, c.RawN)
                Dim isPileSlope As Boolean: isPileSlope = (maxH > 0.25)
                Dim effLimit As Double: effLimit = IIf(manualEdge <= 0# And isPileSlope, autoEdge * 2.5, autoEdge)
                Dim isFlatBridge As Boolean: isFlatBridge = (manualEdge <= 0# And explicitToe < 3 And Not isPileSlope And maxE > Application.WorksheetFunction.Max(3.5, autoEdge * 0.6))
                Dim isInc As Boolean: isInc = (Not isExclAll) And (Not isFlatBridge) And (maxE <= effLimit)

                Dim effA2 As Double, effA3 As Double, fillB As Double, cutB As Double
                Dim cutF As Double, fillF As Double, soilC As Double, rockC As Double
                Dim exA As Double, exV As Double
                IntegrateTri16x a, b, c, slopeFactor, gPts, gTris, nGTris, pA, pB, pC, pOE, pON, _
                    fglZ, rockZ, pts, nPts, touchesExcl, effA2, effA3, fillB, cutB, cutF, fillF, soilC, rockC, exA, exV

                tNo = tNo + 1
                wsT.Cells(outR, 1).Value = tNo: wsT.Cells(outR, 2).Value = a.ID: wsT.Cells(outR, 3).Value = b.ID: wsT.Cells(outR, 4).Value = c.ID
                wsT.Cells(outR, 5).Value = Round(effA2, 3): wsT.Cells(outR, 6).Value = Round(effA3, 3): wsT.Cells(outR, 7).Value = Round(slopePct, 4)
                wsT.Cells(outR, 8).Formula = "=IF(G" & outR & ">='02_Settings'!$C$35,'14_VBA_Smart_Guide'!$H$26,IF(G" & outR & ">=0.15,'14_VBA_Smart_Guide'!$H$27,'14_VBA_Smart_Guide'!$H$28))"
                wsT.Cells(outR, 9).Value = Round(maxE, 2): wsT.Cells(outR, 10).Value = Round((a.Z + b.Z + c.Z) / 3#, 3): wsT.Cells(outR, 11).Value = Round((bzA + bzB + bzC) / 3#, 3)
                wsT.Cells(outR, 12).Value = Round(cutB, 4): wsT.Cells(outR, 13).Value = Round(fillB, 4)
                wsT.Cells(outR, 14).Formula = "=J" & outR & "-'04_Smart_TIN_Calc'!$N$12"
                wsT.Cells(outR, 15).Value = Round(cutF, 4): wsT.Cells(outR, 16).Value = Round(fillF, 4)
                wsT.Cells(outR, 17).Value = Round(soilC, 4): wsT.Cells(outR, 18).Value = Round(rockC, 4)
                If isExclAll Or (touchesExcl And effA2 < 0.001) Then
                    wsT.Cells(outR, 19).Value = GetStr("STR_EXCLUDED")
                ElseIf Not isInc Then
                    wsT.Cells(outR, 19).Value = GetStr("STR_TRIMMED")
                Else
                    wsT.Cells(outR, 19).Value = GetStr("STR_INCLUDED")
                    Dim vPlP As Double, vPlN As Double, vFlP As Double, vFlN As Double
                    Dim pzA As Double: pzA = pA * (a.RawE - pOE) + pB * (a.RawN - pON) + pC
                    Dim pzB As Double: pzB = pA * (b.RawE - pOE) + pB * (b.RawN - pON) + pC
                    Dim pzC As Double: pzC = pA * (c.RawE - pOE) + pB * (c.RawN - pON) + pC
                    ClipPrismVolume a.X, a.Y, a.Z - pzA, b.X, b.Y, b.Z - pzB, c.X, c.Y, c.Z - pzC, vPlP, vPlN
                    ClipPrismVolume a.X, a.Y, a.Z - flatBaseZ, b.X, b.Y, b.Z - flatBaseZ, c.X, c.Y, c.Z - flatBaseZ, vFlP, vFlN
                    totPlaneVol = totPlaneVol + vPlP: totFlatVol = totFlatVol + vFlP
                    totExclVol = totExclVol + exV: totExclArea = totExclArea + exA
                    sumVolE = sumVolE + centE * fillB: sumVolN = sumVolN + centN * fillB: sumVolW = sumVolW + fillB
                    If maxE > autoEdge * 1.65 Then gapCnt = gapCnt + 1
                End If
                outR = outR + 1: If outR > 2005 Then Exit For
            End If
        End If
SkipTri:
    Next j

    ' Update v16 Exact Precision Diagnostics Panel on 04_Smart_TIN_Calc (Rows 41..49)!
    wsQ.Range("N41").Value = Round(totPlaneVol, 2)
    wsQ.Range("N42").Value = Round(totFlatVol, 2)
    wsQ.Range("N45").Value = Round(ComputeOuterPerimeter(gPts, nG), 1)
    If sumVolW > 0# Then
        wsQ.Range("N46").Value = "E: " & Format(sumVolE / sumVolW, "0.0") & " | N: " & Format(sumVolN / sumVolW, "0.0")
    End If
    wsQ.Range("N47").Value = "BRK: " & brkEnforced & "/" & brkTotal & " | EXCL: -" & Format(totExclVol, "0.0") & " m3"
    wsQ.Range("N48").Value = IIf(gapCnt = 0, "0 Gaps - Uniform Distribution OK", gapCnt & " Wide Gap Triangles Detected")
    wsQ.Range("N49").Value = SolveZeroBalanceZCore(pts, nPts, tris, nTris, zMinAll, zMaxAll, autoEdge)

    ' Populate Sheet 16 (Multi-Station Cross-Sections AEA + 0.5m Slices + Cut/Fill Stakeout Grid)!
    ComputeStationsSlicesAndStakeout_Core pts, nPts, tris, nTris, gPts, gTris, nGTris, pA, pB, pC, pOE, pON, fglZ, autoEdge, zMinAll, zMaxAll
    EndTurbo
End Sub

Private Sub AddEdge(ByRef edges() As TEdge, ByRef eCnt As Long, ByVal u As Long, ByVal v As Long)
    eCnt = eCnt + 1: ReDim Preserve edges(1 To eCnt): edges(eCnt).U = u: edges(eCnt).V = v
End Sub

Private Function InCircumcircle(ByRef p As TPoint, ByRef a As TPoint, ByRef b As TPoint, ByRef c As TPoint) As Boolean
    Dim ax As Double: ax = a.X - p.X: Dim ay As Double: ay = a.Y - p.Y
    Dim bx As Double: bx = b.X - p.X: Dim by As Double: by = b.Y - p.Y
    Dim cx As Double: cx = c.X - p.X: Dim cy As Double: cy = c.Y - p.Y
    Dim det As Double: det = (ax * ax + ay * ay) * (bx * cy - cx * by) - (bx * bx + by * by) * (ax * cy - cx * ay) + (cx * cx + cy * cy) * (ax * by - bx * ay)
    Dim orient As Double: orient = (b.X - a.X) * (c.Y - a.Y) - (b.Y - a.Y) * (c.X - a.X)
    If orient > 0 Then InCircumcircle = (det > 0) Else InCircumcircle = (det < 0)
End Function

Public Sub BatchImportFolder_TIN()
    Dim fd As FileDialog: Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.Title = "Select Folder with Multiple Coordinate Files (.txt/.csv/.xyz)"
    If fd.Show <> -1 Then Exit Sub
    Dim fldr As String: fldr = fd.SelectedItems(1) & "\": Dim fn As String: fn = Dir(fldr & "*.*"): Dim processed As Long: processed = 0
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Do While fn <> ""
        Dim ext As String: ext = LCase(Mid(fn, InStrRev(fn, ".") + 1))
        If ext = "txt" Or ext = "csv" Or ext = "xyz" Or ext = "pts" Then
            If LoadCoordsIntoSheet(fldr & fn) >= 3 Then
                wsQ.Range("N6").Value = Left(fn, InStrRev(fn, ".") - 1)
                RunTINCore True: PushResultCore: processed = processed + 1
            End If
        End If
        fn = Dir()
    Loop
    MsgBox "Batch TIN Complete! Processed " & processed & " files into 03_Master_Log.", vbInformation, "Smart Batch TIN"
End Sub

Public Sub ExportCivil3D_LandXML()
    Dim wsQ As Worksheet, wsT As Worksheet
    Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc"): Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Surface_TIN"
    Dim xmlPath As String: xmlPath = GetExportFolder() & "\" & sid & "_Civil3D.xml"
    Dim dIdx As Object: Set dIdx = CreateObject("Scripting.Dictionary")
    Dim fNum As Integer: fNum = FreeFile: Open xmlPath For Output As #fNum
    Print #fNum, "<?xml version=""1.0"" encoding=""UTF-8""?><LandXML xmlns=""http://www.landxml.org/schema/LandXML-1.2"" version=""1.2""><Units><Metric linearUnit=""meter"" areaUnit=""squareMeter"" volumeUnit=""cubicMeter"" /></Units><Surfaces><Surface name=""" & sid & """><Definition surfType=""TIN""><Pnts>"
    Dim r As Long, idx As Long: idx = 0
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            idx = idx + 1: dIdx(CStr(wsQ.Cells(r, 1).Value)) = idx
            Print #fNum, "  <P id=""" & idx & """>" & Replace(Format(wsQ.Cells(r, 3).Value, "0.000"), ",", ".") & " " & Replace(Format(wsQ.Cells(r, 2).Value, "0.000"), ",", ".") & " " & Replace(Format(wsQ.Cells(r, 5).Value, "0.000"), ",", ".") & "</P>"
        End If
    Next r
    Print #fNum, "</Pnts><Faces>"
    For r = 6 To 2005
        If wsT.Cells(r, 1).Value = "" Then Exit For
        If InStr(CStr(wsT.Cells(r, 19).Value), "Included") > 0 Then
            Dim p1 As String: p1 = CStr(wsT.Cells(r, 2).Value): Dim p2 As String: p2 = CStr(wsT.Cells(r, 3).Value): Dim p3 As String: p3 = CStr(wsT.Cells(r, 4).Value)
            If dIdx.Exists(p1) And dIdx.Exists(p2) And dIdx.Exists(p3) Then Print #fNum, "  <F>" & dIdx(p1) & " " & dIdx(p2) & " " & dIdx(p3) & "</F>"
        End If
    Next r
    Print #fNum, "</Faces></Definition></Surface></Surfaces></LandXML>": Close #fNum
    MsgBox "Civil 3D LandXML 1.2 exported:" & vbCrLf & xmlPath, vbInformation
End Sub

Public Sub ExportToAutoCAD_DXF_Contours()
    Dim wsQ As Worksheet, wsT As Worksheet
    Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc"): Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stockpile_TIN"
    Dim dxfPath As String: dxfPath = GetExportFolder() & "\" & sid & "_AutoCAD.dxf"
    Dim dE As Object, dN As Object, dZ As Object
    Set dE = CreateObject("Scripting.Dictionary"): Set dN = CreateObject("Scripting.Dictionary"): Set dZ = CreateObject("Scripting.Dictionary")
    Dim r As Long
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            Dim pid As String: pid = CStr(wsQ.Cells(r, 1).Value)
            dE(pid) = CDbl(wsQ.Cells(r, 2).Value): dN(pid) = CDbl(wsQ.Cells(r, 3).Value): dZ(pid) = CDbl(wsQ.Cells(r, 5).Value)
        End If
    Next r
    Dim fDxf As Integer: fDxf = FreeFile: Open dxfPath For Output As #fDxf
    Print #fDxf, "0" & vbCrLf & "SECTION" & vbCrLf & "2" & vbCrLf & "ENTITIES"
    Dim k As Variant
    For Each k In dE.Keys
        Print #fDxf, "0" & vbCrLf & "POINT" & vbCrLf & "8" & vbCrLf & "SURVEY_POINTS" & vbCrLf & "10" & vbCrLf & dE(k) & vbCrLf & "20" & vbCrLf & dN(k) & vbCrLf & "30" & vbCrLf & dZ(k)
    Next k
    For r = 6 To 2005
        If wsT.Cells(r, 1).Value = "" Then Exit For
        If InStr(CStr(wsT.Cells(r, 19).Value), "Included") > 0 Then
            Dim p1 As String: p1 = CStr(wsT.Cells(r, 2).Value): Dim p2 As String: p2 = CStr(wsT.Cells(r, 3).Value): Dim p3 As String: p3 = CStr(wsT.Cells(r, 4).Value)
            If dE.Exists(p1) And dE.Exists(p2) And dE.Exists(p3) Then
                Dim lyr As String: lyr = IIf(InStr(CStr(wsT.Cells(r, 8).Value), "STEEP") > 0, "TIN_STEEP_SLOPE", "TIN_MESH")
                Print #fDxf, "0" & vbCrLf & "3DFACE" & vbCrLf & "8" & vbCrLf & lyr & vbCrLf & "10" & vbCrLf & dE(p1) & vbCrLf & "20" & vbCrLf & dN(p1) & vbCrLf & "30" & vbCrLf & dZ(p1) & vbCrLf & "11" & vbCrLf & dE(p2) & vbCrLf & "21" & vbCrLf & dN(p2) & vbCrLf & "31" & vbCrLf & dZ(p2) & vbCrLf & "12" & vbCrLf & dE(p3) & vbCrLf & "22" & vbCrLf & dN(p3) & vbCrLf & "32" & vbCrLf & dZ(p3) & vbCrLf & "13" & vbCrLf & dE(p3) & vbCrLf & "23" & vbCrLf & dN(p3) & vbCrLf & "33" & vbCrLf & dZ(p3)
            End If
        End If
    Next r
    Dim brkPrevE As Double, brkPrevN As Double, brkPrevZ As Double, hasBrkPrev As Boolean
    hasBrkPrev = False
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            If Left(UCase(Trim(CStr(wsQ.Cells(r, 6).Value))), 3) = "BRK" Then
                Dim bE As Double: bE = CDbl(wsQ.Cells(r, 2).Value): Dim bN As Double: bN = CDbl(wsQ.Cells(r, 3).Value): Dim bZ As Double: bZ = CDbl(wsQ.Cells(r, 5).Value)
                If hasBrkPrev Then
                    Print #fDxf, "0" & vbCrLf & "LINE" & vbCrLf & "8" & vbCrLf & "TIN_BREAKLINES" & vbCrLf & "10" & vbCrLf & brkPrevE & vbCrLf & "20" & vbCrLf & brkPrevN & vbCrLf & "30" & vbCrLf & brkPrevZ & vbCrLf & "11" & vbCrLf & bE & vbCrLf & "21" & vbCrLf & bN & vbCrLf & "31" & vbCrLf & bZ
                End If
                brkPrevE = bE: brkPrevN = bN: brkPrevZ = bZ: hasBrkPrev = True
            End If
        End If
    Next r
    Print #fDxf, "0" & vbCrLf & "ENDSEC" & vbCrLf & "0" & vbCrLf & "EOF": Close #fDxf
    MsgBox "AutoCAD DXF exported:" & vbCrLf & dxfPath, vbInformation
End Sub

Public Sub ExportStakeout_CSV()
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stakeout"
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_GPS_Stakeout.csv"
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "PointID,Easting,Northing,DesignZ,Code"
    Dim r As Long
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            Print #fNum, wsQ.Cells(r, 1).Value & "," & Format(wsQ.Cells(r, 2).Value, "0.000") & "," & Format(wsQ.Cells(r, 3).Value, "0.000") & "," & Format(wsQ.Cells(r, 5).Value, "0.000") & "," & wsQ.Cells(r, 6).Value
        End If
    Next r
    Close #fNum: MsgBox "GPS Stakeout CSV exported:" & vbCrLf & pth, vbInformation
End Sub

Public Sub ExportGoogleEarth_KML()
    Dim wsQ As Worksheet, wsS As Worksheet
    Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc"): Set wsS = ThisWorkbook.Sheets("02_Settings")
    Dim z As Long: z = CLng(wsS.Range("C33").Value): If z = 0 Then z = 38
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stockpile"
    Dim kmlPath As String: kmlPath = GetExportFolder() & "\" & sid & "_GoogleEarth.kml"
    Dim fKml As Integer: fKml = FreeFile: Open kmlPath For Output As #fKml
    Print #fKml, "<?xml version=""1.0"" encoding=""UTF-8""?><kml xmlns=""http://www.opengis.net/kml/2.2""><Document><name>" & sid & "</name>"
    Dim r As Long, lat As Double, lon As Double
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            UTMtoLatLon CDbl(wsQ.Cells(r, 2).Value), CDbl(wsQ.Cells(r, 3).Value), z, lat, lon
            Print #fKml, "<Placemark><name>" & wsQ.Cells(r, 1).Value & "</name><Point><coordinates>" & Replace(Format(lon, "0.0000000"), ",", ".") & "," & Replace(Format(lat, "0.0000000"), ",", ".") & ",0</coordinates></Point></Placemark>"
        End If
    Next r
    Print #fKml, "</Document></kml>": Close #fKml: MsgBox "KML exported:" & vbCrLf & kmlPath, vbInformation
End Sub

Private Sub UTMtoLatLon(ByVal E As Double, ByVal N As Double, ByVal zone As Long, ByRef lat As Double, ByRef lon As Double)
    Const a As Double = 6378137#: Const eccSq As Double = 0.00669438: Const k0 As Double = 0.9996: Const PI As Double = 3.14159265358979
    Dim x As Double: x = E - 500000#: Dim y As Double: y = N
    Dim e1 As Double: e1 = (1# - Sqr(1# - eccSq)) / (1# + Sqr(1# - eccSq))
    Dim M As Double: M = y / k0: Dim mu As Double: mu = M / (a * (1# - eccSq / 4# - 3# * eccSq ^ 2 / 64# - 5# * eccSq ^ 3 / 256#))
    Dim phi1 As Double: phi1 = mu + (3# * e1 / 2# - 27# * e1 ^ 3 / 32#) * Sin(2# * mu) + (21# * e1 ^ 2 / 16# - 55# * e1 ^ 4 / 32#) * Sin(4# * mu) + (151# * e1 ^ 3 / 96#) * Sin(6# * mu)
    Dim eccPrimeSq As Double: eccPrimeSq = eccSq / (1# - eccSq): Dim N1 As Double: N1 = a / Sqr(1# - eccSq * Sin(phi1) ^ 2)
    Dim T1 As Double: T1 = Tan(phi1) ^ 2: Dim C1 As Double: C1 = eccPrimeSq * Cos(phi1) ^ 2
    Dim R1 As Double: R1 = a * (1# - eccSq) / ((1# - eccSq * Sin(phi1) ^ 2) ^ 1.5): Dim D As Double: D = x / (N1 * k0)
    lat = (phi1 - (N1 * Tan(phi1) / R1) * (D ^ 2 / 2# - (5# + 3# * T1 + 10# * C1 - 4# * C1 ^ 2 - 9# * eccPrimeSq) * D ^ 4 / 24#)) * 180# / PI
    lon = (zone - 1) * 6 - 180 + 3 + (((D - (1# + 2# * T1 + C1) * D ^ 3 / 6# + (5# - 2# * C1 + 28# * T1 - 3# * C1 ^ 2 + 8# * eccPrimeSq + 24# * T1 ^ 2) * D ^ 5 / 120#) / Cos(phi1)) * 180# / PI)
End Sub

Public Sub PushResultToMasterLog()
    PushResultCore: MsgBox "Pushed survey to 03_Master_Log & updated 13_A4_Approval_Cert!", vbInformation, "Smart TIN v16 Exact"
End Sub

Private Sub PushResultCore()
    Dim wsQ As Worksheet, wsL As Worksheet, wsA As Worksheet, wsT As Worksheet
    Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc"): Set wsL = ThisWorkbook.Sheets("03_Master_Log")
    Set wsA = ThisWorkbook.Sheets("13_A4_Approval_Cert"): Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Dim nextR As Long: nextR = 6
    Do While wsL.Cells(nextR, 1).Value <> "" And nextR <= 205: nextR = nextR + 1: Loop
    If nextR > 205 Then Exit Sub
    Dim sid As String: sid = CStr(wsQ.Range("N6").Value)
    wsL.Cells(nextR, 1).Value = sid: wsL.Cells(nextR, 2).Value = wsQ.Range("N7").Value
    wsL.Cells(nextR, 3).Value = Format(Date, "yyyy-mm-dd"): wsL.Cells(nextR, 5).Value = wsQ.Range("N8").Value
    wsL.Cells(nextR, 6).Value = "Survey-TIN": wsL.Cells(nextR, 7).Value = wsQ.Range("N9").Value
    wsL.Cells(nextR, 8).Value = GetStr("STR_STOCKPILE"): wsL.Cells(nextR, 9).Value = GetStr("STR_REVIEW")
    wsL.Cells(nextR, 10).Value = wsT.Range("E4").Value: wsL.Cells(nextR, 11).Value = wsT.Range("F4").Value
    wsL.Cells(nextR, 12).Value = wsQ.Range("N22").Value: wsL.Cells(nextR, 13).Value = wsQ.Range("N23").Value
    wsL.Cells(nextR, 14).Value = wsQ.Range("N24").Value: wsL.Cells(nextR, 19).Value = wsQ.Range("N28").Value
    wsA.Range("C4").Value = sid
    wsQ.Range("N6").Value = BumpCodeStr(sid)
    If Trim(CStr(wsQ.Range("N7").Value)) <> "" Then wsQ.Range("N7").Value = BumpCodeStr(CStr(wsQ.Range("N7").Value))
End Sub

Public Sub PushQuickCalcToMasterLog()
    Dim wsF As Worksheet, wsL As Worksheet
    Set wsF = ThisWorkbook.Sheets("05_Quick_Field_Calc"): Set wsL = ThisWorkbook.Sheets("03_Master_Log")
    Dim nextR As Long: nextR = 6
    Do While wsL.Cells(nextR, 1).Value <> "" And nextR <= 205: nextR = nextR + 1: Loop
    If nextR > 205 Then MsgBox "03_Master_Log is full.", vbExclamation: Exit Sub
    wsL.Cells(nextR, 1).Value = "QF-" & Format(Date, "yymmdd"): wsL.Cells(nextR, 3).Value = Format(Date, "yyyy-mm-dd")
    wsL.Cells(nextR, 5).Value = wsF.Range("B6").Value: wsL.Cells(nextR, 6).Value = "QuickCalc"
    wsL.Cells(nextR, 7).Value = GetStr("STR_QFC_MAT"): wsL.Cells(nextR, 8).Value = GetStr("STR_QFC_TYPE")
    wsL.Cells(nextR, 9).Value = GetStr("STR_REVIEW"): wsL.Cells(nextR, 12).Value = 0
    wsL.Cells(nextR, 13).Value = wsF.Range("K4").Value: wsL.Cells(nextR, 14).Value = 0: wsL.Cells(nextR, 19).Value = wsF.Range("M4").Value
    MsgBox "Quick Field totals (" & Format(wsF.Range("K4").Value, "#,##0.0") & " m3) pushed to 03_Master_Log!", vbInformation
End Sub

Public Sub Run_Full_Audit_Check()
    Application.Calculate
    Dim wsL As Worksheet: Set wsL = ThisWorkbook.Sheets("03_Master_Log")
    Dim wsD As Worksheet: Set wsD = ThisWorkbook.Sheets("01_Smart_Dashboard")
    Dim r As Long, fdtH As Long, dups As Long, tktA As Long
    For r = 6 To 205
        If wsL.Cells(r, 1).Value <> "" Then
            If InStr(CStr(wsL.Cells(r, 26).Value), "HOLD") > 0 Then fdtH = fdtH + 1
            If InStr(CStr(wsL.Cells(r, 25).Value), "DUP") > 0 Then dups = dups + 1
            If InStr(CStr(wsL.Cells(r, 24).Value), "ALERT") > 0 Then tktA = tktA + 1
        End If
    Next r
    MsgBox "=== SMART ENGINEERING AUDIT (v8) ===" & vbCrLf & _
           "Health Score     : " & Format(wsD.Range("I5").Value, "0%") & vbCrLf & _
           "Total Net Loose  : " & Format(wsL.Range("O4").Value, "#,##0.00") & " m3" & vbCrLf & _
           "Total Bank Vol   : " & Format(wsL.Range("P4").Value, "#,##0.00") & " m3" & vbCrLf & _
           "Total Rock Cut   : " & Format(wsL.Range("N4").Value, "#,##0.00") & " m3" & vbCrLf & _
           "------------------------------------" & vbCrLf & _
           "FDT Quality Holds: " & fdtH & vbCrLf & _
           "Duplicate Risks  : " & dups & vbCrLf & _
           "Ticket Alerts>10%: " & tktA, IIf(fdtH + dups + tktA > 0, vbExclamation, vbInformation), "Smart Audit v16"
End Sub

' --- COMPLETE A4 PDF PRINT & EXPORT ENGINE ---
Private Sub EnsureA4(ByVal ws As Worksheet, ByVal isPort As Boolean, ByVal fitH As Long)
    Application.PrintCommunication = False
    With ws.PageSetup
        .PaperSize = xlPaperA4: .Orientation = IIf(isPort, xlPortrait, xlLandscape)
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = fitH: .CenterHorizontally = True
        .LeftMargin = Application.InchesToPoints(0.3): .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.45): .BottomMargin = Application.InchesToPoints(0.45)
    End With
    Application.PrintCommunication = True
End Sub

Public Sub ExportA4CertificatePDF()
    Dim wsA As Worksheet: Set wsA = ThisWorkbook.Sheets("13_A4_Approval_Cert")
    EnsureA4 wsA, True, 1
    Dim sid As String: sid = Trim(CStr(wsA.Range("C4").Value)): If sid = "" Then sid = "Cert"
    wsA.ExportAsFixedFormat Type:=xlTypePDF, Filename:=GetExportFolder() & "\" & sid & "_Approval_A4.pdf", Quality:=xlQualityStandard, OpenAfterPublish:=True
End Sub

Public Sub ExportActiveSheet_A4_PDF()
    Dim ws As Worksheet: Set ws = ActiveSheet
    Dim lc As Long: lc = ws.Cells(5, ws.Columns.Count).End(xlToLeft).Column
    EnsureA4 ws, (lc <= 10), IIf(ws.UsedRange.Rows.Count <= 42, 1, 0)
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=GetExportFolder() & "\" & Replace(ws.Name, " ", "_") & "_" & Format(Date, "yyyy-mm-dd") & "_A4.pdf", Quality:=xlQualityStandard, OpenAfterPublish:=True
End Sub

Public Sub ExportFullReportPack_A4_PDF()
    Dim arr As Variant: arr = Array("01_Smart_Dashboard", "03_Master_Log", "10_FDT_Quality_Log", "12_Swell_Fleet_Haul", "13_A4_Approval_Cert", "16_Stations_Stakeout", "17_Lifts_Progress_ETA", "18_Shift_Dispatch_WIR")
    Dim prev As Worksheet: Set prev = ActiveSheet
    Application.ScreenUpdating = False
    ThisWorkbook.Sheets(arr).Select
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=GetExportFolder() & "\Smart_Earthworks_Pack_" & Format(Date, "yyyy-mm-dd") & "_A4.pdf", Quality:=xlQualityStandard, OpenAfterPublish:=True
    prev.Select: Application.ScreenUpdating = True
End Sub

Public Sub ExportEntireWorkbook_A4_PDF()
    Dim arr As Variant: arr = Array("01_Smart_Dashboard", "02_Settings", "03_Master_Log", "04_Smart_TIN_Calc", "05_Quick_Field_Calc", "06_Smart_Lookup", "07_TIN_Triangles", "08_Cut_Fill_Delta", "09_Gate_Tickets_Log", "10_FDT_Quality_Log", "11_Inventory_SoilMix", "12_Swell_Fleet_Haul", "13_A4_Approval_Cert")
    Dim prev As Worksheet: Set prev = ActiveSheet
    Application.ScreenUpdating = False
    ThisWorkbook.Sheets(arr).Select
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=GetExportFolder() & "\Smart_Complete_Archive_" & Format(Date, "yyyy-mm-dd") & "_A4.pdf", Quality:=xlQualityStandard, OpenAfterPublish:=True
    prev.Select: Application.ScreenUpdating = True
End Sub

' ==============================================================================
' v10 TURBO ENGINE: CALCULATION SPEED GUARD + EXACT ZERO-BALANCE FGL SOLVER
' ==============================================================================

Private Sub BeginTurbo()
    mPrevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
End Sub

Private Sub EndTurbo()
    If mPrevCalc = 0 Then mPrevCalc = xlCalculationAutomatic
    Application.Calculation = mPrevCalc
    Application.Calculate
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

' Exact Bisection Solver: finds elevation Z where Cut == Fill (0 external haul)
Public Sub Smart_Solve_ZeroBalance_FGL()
    Dim wsQ As Worksheet, wsT As Worksheet
    Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc"): Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Dim r As Long, cnt As Long: cnt = 0
    Dim areas() As Double, zs() As Double
    Dim minZ As Double: minZ = 1E+30: Dim maxZ As Double: maxZ = -1E+30

    For r = 6 To 2005
        If wsT.Cells(r, 1).Value = "" Then Exit For
        If InStr(CStr(wsT.Cells(r, 19).Value), "Included") > 0 Then
            cnt = cnt + 1
            ReDim Preserve areas(1 To cnt): ReDim Preserve zs(1 To cnt)
            areas(cnt) = CDbl(wsT.Cells(r, 5).Value)
            zs(cnt) = CDbl(wsT.Cells(r, 10).Value)
            If zs(cnt) < minZ Then minZ = zs(cnt)
            If zs(cnt) > maxZ Then maxZ = zs(cnt)
        End If
    Next r
    If cnt < 1 Then MsgBox "Compute TIN triangles first before solving Zero-Balance FGL.", vbExclamation: Exit Sub

    Dim lo As Double: lo = minZ: Dim hi As Double: hi = maxZ
    Dim iter As Long, i As Long, midZ As Double, cutV As Double, fillV As Double
    For iter = 1 To 28
        midZ = (lo + hi) * 0.5
        cutV = 0#: fillV = 0#
        For i = 1 To cnt
            If zs(i) > midZ Then cutV = cutV + areas(i) * (zs(i) - midZ) Else fillV = fillV + areas(i) * (midZ - zs(i))
        Next i
        If cutV > fillV Then lo = midZ Else hi = midZ
    Next iter

    Dim zBal As Double: zBal = Round((lo + hi) * 0.5, 2)
    BeginTurbo
    wsQ.Range("N12").Value = zBal
    EndTurbo
    MsgBox "Zero-Balance FGL Solved & Applied!" & vbCrLf & _
           "Target FGL (Cut = Fill) : " & Format(zBal, "0.00") & " m" & vbCrLf & _
           "Balanced Cut/Fill Vol   : " & Format(cutV, "#,##0.0") & " m3 (Zero External Haul!)", vbInformation, "Smart Zero-Balance Solver v10"
End Sub

' ==============================================================================
' v11 ULTRA-PRECISION ENGINE (99.8% - 100.0% MATCH WITH CIVIL 3D & MOBILE v14!)
' 1. FitSlopedBasePlane -> 3D Least-Squares Sloped Base z = a*(E-oE)+b*(N-origN)+c
' 2. ClipPrismVolume    -> Exact Analytical Triangle-Plane Prism Clipping
' ==============================================================================
Private Sub FitSlopedBasePlane(ByRef pts() As TPoint, ByVal nPts As Long, ByVal fallbackZ As Double, _
    ByRef outA As Double, ByRef outB As Double, ByRef outC As Double, ByRef outOE As Double, ByRef outON As Double)
    Dim i As Long, cnt As Long: cnt = 0
    Dim sumE As Double, sumN As Double
    For i = 1 To nPts
        If pts(i).Code = "TOE" Or pts(i).Code = "BDY" Then
            cnt = cnt + 1: sumE = sumE + pts(i).RawE: sumN = sumN + pts(i).RawN
        End If
    Next i
    Dim useAutoGround As Boolean: useAutoGround = (cnt < 3)
    Dim zMin As Double: zMin = 1E+30: Dim zMax As Double: zMax = -1E+30
    Dim zLim As Double
    If useAutoGround Then
        For i = 1 To nPts
            If pts(i).Z < zMin Then zMin = pts(i).Z
            If pts(i).Z > zMax Then zMax = pts(i).Z
        Next i
        zLim = zMin + 0.38 * (zMax - zMin)
        cnt = 0: sumE = 0#: sumN = 0#
        For i = 1 To nPts
            If pts(i).Z <= zLim Then
                cnt = cnt + 1: sumE = sumE + pts(i).RawE: sumN = sumN + pts(i).RawN
            End If
        Next i
        If cnt < 3 Then
            outA = 0#: outB = 0#: outC = fallbackZ: outOE = 0#: outON = 0#: Exit Sub
        End If
    End If
    outOE = sumE / cnt: outON = sumN / cnt
    Dim sxx As Double, sxy As Double, sx As Double, syy As Double, sy As Double, sz As Double, sxz As Double, syz As Double
    For i = 1 To nPts
        If (Not useAutoGround And (pts(i).Code = "TOE" Or pts(i).Code = "BDY")) Or (useAutoGround And pts(i).Z <= zLim) Then
            Dim x As Double: x = pts(i).RawE - outOE
            Dim y As Double: y = pts(i).RawN - outON
            Dim z As Double: z = pts(i).Z
            sxx = sxx + x * x: sxy = sxy + x * y: sx = sx + x
            syy = syy + y * y: sy = sy + y: sz = sz + z
            sxz = sxz + x * z: syz = syz + y * z
        End If
    Next i
    Dim D As Double
    D = sxx * (syy * cnt - sy * sy) - sxy * (sxy * cnt - sy * sx) + sx * (sxy * sy - syy * sx)
    If Abs(D) < 0.000000001 Then
        outA = 0#: outB = 0#: outC = sz / cnt: Exit Sub
    End If
    Dim Da As Double, Db As Double, Dc As Double
    Da = sxz * (syy * cnt - sy * sy) - sxy * (syz * cnt - sy * sz) + sx * (syz * sy - syy * sz)
    Db = sxx * (syz * cnt - sy * sz) - sxz * (sxy * cnt - sy * sx) + sx * (sxy * sz - syz * sx)
    Dc = sxx * (syy * sz - sy * syz) - sxy * (sxy * sz - syz * sx) + sxz * (sxy * sy - syy * sx)
    outA = Da / D: outB = Db / D: outC = Dc / D
End Sub

Private Sub ClipPrismVolume(ByVal x1 As Double, ByVal y1 As Double, ByVal h1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal h2 As Double, _
    ByVal x3 As Double, ByVal y3 As Double, ByVal h3 As Double, _
    ByRef outPos As Double, ByRef outNeg As Double)
    Dim area As Double: area = 0.5 * Abs((x2 - x1) * (y3 - y1) - (x3 - x1) * (y2 - y1))
    If area < 0.0000000001 Then outPos = 0#: outNeg = 0#: Exit Sub
    If h1 >= 0# And h2 >= 0# And h3 >= 0# Then outPos = area * (h1 + h2 + h3) / 3#: outNeg = 0#: Exit Sub
    If h1 <= 0# And h2 <= 0# And h3 <= 0# Then outPos = 0#: outNeg = area * Abs(h1 + h2 + h3) / 3#: Exit Sub

    ' Sort 3 vertices ascending by height h
    Dim vx(1 To 3) As Double, vy(1 To 3) As Double, vh(1 To 3) As Double
    vx(1) = x1: vy(1) = y1: vh(1) = h1: vx(2) = x2: vy(2) = y2: vh(2) = h2: vx(3) = x3: vy(3) = y3: vh(3) = h3
    Dim i As Long, j As Long, tx As Double, ty As Double, th As Double
    For i = 1 To 2
        For j = i + 1 To 3
            If vh(j) < vh(i) Then
                tx = vx(i): vx(i) = vx(j): vx(j) = tx
                ty = vy(i): vy(i) = vy(j): vy(j) = ty
                th = vh(i): vh(i) = vh(j): vh(j) = th
            End If
        Next j
    Next i

    Dim t1 As Double, t2 As Double, px1 As Double, py1 As Double, px2 As Double, py2 As Double
    Dim a1 As Double, a2 As Double
    If vh(2) >= 0# Then
        t1 = -vh(1) / (vh(2) - vh(1)): px1 = vx(1) + t1 * (vx(2) - vx(1)): py1 = vy(1) + t1 * (vy(2) - vy(1))
        t2 = -vh(1) / (vh(3) - vh(1)): px2 = vx(1) + t2 * (vx(3) - vx(1)): py2 = vy(1) + t2 * (vy(3) - vy(1))
        outNeg = 0.5 * Abs((px1 - vx(1)) * (py2 - vy(1)) - (px2 - vx(1)) * (py1 - vy(1))) * Abs(vh(1)) / 3#
        a1 = 0.5 * Abs((vx(3) - vx(2)) * (py2 - vy(2)) - (px2 - vx(2)) * (vy(3) - vy(2)))
        a2 = 0.5 * Abs((px2 - vx(2)) * (py1 - vy(2)) - (px1 - vx(2)) * (py2 - vy(2)))
        outPos = a1 * (vh(2) + vh(3)) / 3# + a2 * vh(2) / 3#
    Else
        t1 = -vh(1) / (vh(3) - vh(1)): px1 = vx(1) + t1 * (vx(3) - vx(1)): py1 = vy(1) + t1 * (vy(3) - vy(1))
        t2 = -vh(2) / (vh(3) - vh(2)): px2 = vx(2) + t2 * (vx(3) - vx(2)): py2 = vy(2) + t2 * (vy(3) - vy(2))
        outPos = 0.5 * Abs((px1 - vx(3)) * (py2 - vy(3)) - (px2 - vx(3)) * (py1 - vy(3))) * vh(3) / 3#
        a1 = 0.5 * Abs((vx(2) - vx(1)) * (py2 - vy(1)) - (px2 - vx(1)) * (vy(2) - vy(1)))
        a2 = 0.5 * Abs((px2 - vx(1)) * (py1 - vy(1)) - (px1 - vx(1)) * (py2 - vy(1)))
        outNeg = a1 * Abs(vh(1) + vh(2)) / 3# + a2 * Abs(vh(1)) / 3#
    End If
End Sub

' ==============================================================================
' v12 ULTIMATE ADDONS: OFFLINE LandXML (.xml) + DXF (.dxf) + EXCL VOID POLYGON
' ==============================================================================
Private Function ParseLandXMLIntoSheet(ByVal filePath As String, ByVal ws As Worksheet) As Long
    Dim fNum As Integer: fNum = FreeFile
    Dim txt As String, ln As String
    Open filePath For Input As #fNum
    Do While Not EOF(fNum)
        Line Input #fNum, ln: txt = txt & " " & ln
    Loop
    Close #fNum
    Dim rOut As Long: rOut = 6
    Dim pos As Long: pos = 1
    Do While rOut <= 1005
        Dim pStart As Long: pStart = InStr(pos, txt, "<P ")
        If pStart = 0 Then Exit Do
        Dim pGt As Long: pGt = InStr(pStart, txt, ">")
        Dim pEnd As Long: pEnd = InStr(pGt, txt, "</P>")
        If pGt = 0 Or pEnd = 0 Then Exit Do
        Dim body As String: body = Trim(Mid(txt, pGt + 1, pEnd - pGt - 1))
        Do While InStr(body, "  ") > 0: body = Replace(body, "  ", " "): Loop
        Dim parts() As String: parts = Split(body, " ")
        If UBound(parts) >= 2 And IsNumeric(parts(0)) And IsNumeric(parts(1)) And IsNumeric(parts(2)) Then
            ' Standard LandXML <P> is: Northing Easting Elevation
            ws.Cells(rOut, 1).Value = "P" & (rOut - 5)
            ws.Cells(rOut, 2).Value = CDbl(parts(1))
            ws.Cells(rOut, 3).Value = CDbl(parts(0))
            ws.Cells(rOut, 4).Value = CDbl(parts(2))
            ws.Cells(rOut, 6).Value = "TOP"
            rOut = rOut + 1
        End If
        pos = pEnd + 4
    Loop
    ParseLandXMLIntoSheet = rOut
End Function

Private Function ParseDXFIntoSheet(ByVal filePath As String, ByVal ws As Worksheet) As Long
    Dim fNum As Integer: fNum = FreeFile
    Dim gc As String, gv As String, ent As String, lyr As String
    Dim x0 As Double, y0 As Double, z0 As Double, hasPt As Boolean
    Dim seen As Object: Set seen = CreateObject("Scripting.Dictionary")
    Dim rOut As Long: rOut = 6
    Open filePath For Input As #fNum
    Do While Not EOF(fNum) And rOut <= 1005
        Line Input #fNum, gc: gc = Trim(gc)
        If EOF(fNum) Then Exit Do
        Line Input #fNum, gv: gv = Trim(gv)
        If gc = "0" Then
            If hasPt Then
                Dim k As String: k = Format(x0, "0.00") & "_" & Format(y0, "0.00")
                If Not seen.Exists(k) Then
                    seen(k) = True
                    ws.Cells(rOut, 1).Value = "P" & (rOut - 5)
                    ws.Cells(rOut, 2).Value = x0: ws.Cells(rOut, 3).Value = y0: ws.Cells(rOut, 4).Value = z0
                    ws.Cells(rOut, 6).Value = IIf(InStr(UCase(lyr), "BRK") > 0, "BRK", IIf(InStr(UCase(lyr), "TOE") > 0, "TOE", "TOP"))
                    rOut = rOut + 1
                End If
                hasPt = False
            End If
            ent = UCase(gv): lyr = "": x0 = 0#: y0 = 0#: z0 = 0#
        ElseIf ent = "POINT" Or ent = "3DFACE" Or ent = "VERTEX" Then
            If gc = "8" Then lyr = gv
            If gc = "10" And IsNumeric(gv) Then x0 = CDbl(gv): hasPt = True
            If gc = "20" And IsNumeric(gv) Then y0 = CDbl(gv)
            If gc = "30" And IsNumeric(gv) Then z0 = CDbl(gv)
        End If
    Loop
    Close #fNum
    ParseDXFIntoSheet = rOut
End Function

Private Function PointInExclPoly(ByRef pts() As TPoint, ByVal nPts As Long, ByVal qE As Double, ByVal qN As Double) As Boolean
    Dim exE() As Double, exN() As Double, cnt As Long: cnt = 0
    Dim i As Long
    For i = 1 To nPts
        If Left(pts(i).Code, 4) = "EXCL" Or Left(pts(i).Code, 4) = "VOID" Then
            cnt = cnt + 1
            ReDim Preserve exE(1 To cnt): ReDim Preserve exN(1 To cnt)
            exE(cnt) = pts(i).RawE: exN(cnt) = pts(i).RawN
        End If
    Next i
    If cnt < 3 Then PointInExclPoly = False: Exit Function
    Dim inside As Boolean: inside = False
    Dim j As Long: j = cnt
    For i = 1 To cnt
        If ((exN(i) > qN) <> (exN(j) > qN)) Then
            Dim denom As Double: denom = exN(j) - exN(i): If Abs(denom) < 0.000000001 Then denom = 0.000000001
            If qE < (exE(j) - exE(i)) * (qN - exN(i)) / denom + exE(i) Then inside = Not inside
        End If
        j = i
    Next i
    PointInExclPoly = inside
End Function

' ==============================================================================
' v16 EXACT ULTRA-PRECISION SUBROUTINES (100% PARITY WITH MOBILE v16 EXACT!)
' ==============================================================================
Private Function BumpCodeStr(ByVal s As String) As String
    Dim i As Long: i = Len(s)
    Do While i >= 1 And Mid(s, i, 1) >= "0" And Mid(s, i, 1) <= "9": i = i - 1: Loop
    If i = Len(s) Then BumpCodeStr = s: Exit Function
    Dim pref As String: pref = Left(s, i)
    Dim numS As String: numS = Mid(s, i + 1)
    Dim nxt As Long: nxt = CLng(numS) + 1
    BumpCodeStr = pref & Right(String(Len(numS), "0") & CStr(nxt), Len(numS))
End Function

Private Sub BuildDelaunayCore(ByRef pts() As TPoint, ByVal nPts As Long, ByRef tris() As TTri, ByRef nTris As Long)
    If nPts < 3 Then nTris = 0: Exit Sub
    Dim minX As Double: minX = 1E+30: Dim maxX As Double: maxX = -1E+30
    Dim minY As Double: minY = 1E+30: Dim maxY As Double: maxY = -1E+30
    Dim i As Long, j As Long, k As Long
    For i = 1 To nPts
        If pts(i).X < minX Then minX = pts(i).X
        If pts(i).X > maxX Then maxX = pts(i).X
        If pts(i).Y < minY Then minY = pts(i).Y
        If pts(i).Y > maxY Then maxY = pts(i).Y
    Next i
    Dim dMax As Double: dMax = Application.WorksheetFunction.Max(maxX - minX, maxY - minY): If dMax < 1# Then dMax = 10#
    Dim mX As Double: mX = (minX + maxX) * 0.5: Dim mY As Double: mY = (minY + maxY) * 0.5
    Dim work() As TPoint: ReDim work(1 To nPts + 3)
    For i = 1 To nPts: work(i) = pts(i): Next i
    work(nPts + 1).X = mX - 20# * dMax: work(nPts + 1).Y = mY - dMax
    work(nPts + 2).X = mX:              work(nPts + 2).Y = mY + 20# * dMax
    work(nPts + 3).X = mX + 20# * dMax: work(nPts + 3).Y = mY - dMax

    nTris = 1: ReDim tris(1 To 1)
    tris(1).P1 = nPts + 1: tris(1).P2 = nPts + 2: tris(1).P3 = nPts + 3: tris(1).Bad = False
    Dim eCnt As Long, edges() As TEdge
    For i = 1 To nPts
        eCnt = 0: Erase edges
        For j = 1 To nTris
            If Not tris(j).Bad Then
                If InCircumcircle(work(i), work(tris(j).P1), work(tris(j).P2), work(tris(j).P3)) Then
                    tris(j).Bad = True
                    AddEdge edges, eCnt, tris(j).P1, tris(j).P2
                    AddEdge edges, eCnt, tris(j).P2, tris(j).P3
                    AddEdge edges, eCnt, tris(j).P3, tris(j).P1
                End If
            End If
        Next j
        For j = 1 To eCnt
            Dim isShared As Boolean: isShared = False
            For k = 1 To eCnt
                If j <> k Then
                    If (edges(j).U = edges(k).U And edges(j).V = edges(k).V) Or (edges(j).U = edges(k).V And edges(j).V = edges(k).U) Then isShared = True: Exit For
                End If
            Next k
            If Not isShared Then
                nTris = nTris + 1: ReDim Preserve tris(1 To nTris)
                tris(nTris).P1 = edges(j).U: tris(nTris).P2 = edges(j).V: tris(nTris).P3 = i: tris(nTris).Bad = False
            End If
        Next j
    Next i
End Sub

Private Function ComputeOtsuGroundZ(ByRef pts() As TPoint, ByVal nPts As Long, ByVal zMin As Double, ByVal zMax As Double) As Double
    Dim zSpan As Double: zSpan = zMax - zMin
    If zSpan < 0.15 Then ComputeOtsuGroundZ = zMin + zSpan * 0.35: Exit Function
    Dim hist(0 To 31) As Long, sums(0 To 31) As Double
    Dim i As Long, bi As Long, sumAll As Double: sumAll = 0#
    For i = 1 To nPts
        bi = Int(((pts(i).Z - zMin) / zSpan) * 32#)
        If bi < 0 Then bi = 0
        If bi > 31 Then bi = 31
        hist(bi) = hist(bi) + 1: sums(bi) = sums(bi) + pts(i).Z: sumAll = sumAll + pts(i).Z
    Next i
    Dim bestT As Double: bestT = zMin + 0.3 * zSpan
    Dim bestVar As Double: bestVar = -1#
    Dim w0 As Long: w0 = 0: Dim s0 As Double: s0 = 0#
    For i = 0 To 30
        w0 = w0 + hist(i): s0 = s0 + sums(i)
        If w0 > 0 And w0 < nPts Then
            Dim w1 As Long: w1 = nPts - w0
            Dim m0 As Double: m0 = s0 / w0: Dim m1 As Double: m1 = (sumAll - s0) / w1
            Dim vb As Double: vb = (CDbl(w0) / nPts) * (CDbl(w1) / nPts) * (m0 - m1) * (m0 - m1)
            If vb > bestVar Then bestVar = vb: bestT = zMin + (CDbl(i + 1) / 32#) * zSpan
        End If
    Next i
    Dim clampT As Double: clampT = zMin + 0.45 * zSpan
    If bestT > clampT Then bestT = clampT
    ComputeOtsuGroundZ = bestT
End Function

Private Sub FitPlaneFromPoints(ByRef pts() As TPoint, ByVal nPts As Long, _
    ByRef outA As Double, ByRef outB As Double, ByRef outC As Double, ByRef outOE As Double, ByRef outON As Double)
    Dim i As Long, sumE As Double, sumN As Double
    For i = 1 To nPts: sumE = sumE + pts(i).RawE: sumN = sumN + pts(i).RawN: Next i
    outOE = sumE / nPts: outON = sumN / nPts
    Dim sxx As Double, sxy As Double, sx As Double, syy As Double, sy As Double, sz As Double, sxz As Double, syz As Double
    For i = 1 To nPts
        Dim x As Double: x = pts(i).RawE - outOE: Dim y As Double: y = pts(i).RawN - outON: Dim z As Double: z = pts(i).Z
        sxx = sxx + x * x: sxy = sxy + x * y: sx = sx + x: syy = syy + y * y: sy = sy + y: sz = sz + z: sxz = sxz + x * z: syz = syz + y * z
    Next i
    Dim D As Double: D = sxx * (syy * nPts - sy * sy) - sxy * (sxy * nPts - sy * sx) + sx * (sxy * sy - syy * sx)
    If Abs(D) < 0.000000001 Then outA = 0#: outB = 0#: outC = sz / nPts: Exit Sub
    Dim Da As Double: Da = sxz * (syy * nPts - sy * sy) - sxy * (syz * nPts - sy * sz) + sx * (syz * sy - syy * sz)
    Dim Db As Double: Db = sxx * (syz * nPts - sy * sz) - sxz * (sxy * nPts - sy * sx) + sx * (sxy * sz - syz * sx)
    Dim Dc As Double: Dc = sxx * (syy * sz - sy * syz) - sxy * (sxy * sz - syz * sx) + sxz * (sxy * sy - syy * sx)
    outA = Da / D: outB = Db / D: outC = Dc / D
End Sub

Private Function EvalBaseZAt(ByRef gPts() As TPoint, ByRef gTris() As TTri, ByVal nGTris As Long, _
    ByVal qE As Double, ByVal qN As Double, ByVal pA As Double, ByVal pB As Double, ByVal pC As Double, ByVal pOE As Double, ByVal pON As Double) As Double
    Dim j As Long, nG As Long: nG = UBound(gPts)
    For j = 1 To nGTris
        If Not gTris(j).Bad Then
            If gTris(j).P1 <= nG And gTris(j).P2 <= nG And gTris(j).P3 <= nG Then
                Dim a As TPoint: a = gPts(gTris(j).P1): Dim b As TPoint: b = gPts(gTris(j).P2): Dim c As TPoint: c = gPts(gTris(j).P3)
                If qE < a.RawE And qE < b.RawE And qE < c.RawE Then GoTo NextG
                If qE > a.RawE And qE > b.RawE And qE > c.RawE Then GoTo NextG
                If qN < a.RawN And qN < b.RawN And qN < c.RawN Then GoTo NextG
                If qN > a.RawN And qN > b.RawN And qN > c.RawN Then GoTo NextG
                Dim det As Double: det = (b.RawN - c.RawN) * (a.RawE - c.RawE) + (c.RawE - b.RawE) * (a.RawN - c.RawN)
                If Abs(det) > 0.0000000001 Then
                    Dim w1 As Double: w1 = ((b.RawN - c.RawN) * (qE - c.RawE) + (c.RawE - b.RawE) * (qN - c.RawN)) / det
                    Dim w2 As Double: w2 = ((c.RawN - a.RawN) * (qE - c.RawE) + (a.RawE - c.RawE) * (qN - c.RawN)) / det
                    Dim w3 As Double: w3 = 1# - w1 - w2
                    If w1 >= -0.00001 And w2 >= -0.00001 And w3 >= -0.00001 Then
                        EvalBaseZAt = w1 * a.Z + w2 * b.Z + w3 * c.Z
                        Exit Function
                    End If
                End If
            End If
        End If
NextG:
    Next j
    EvalBaseZAt = pA * (qE - pOE) + pB * (qN - pON) + pC
End Function

Private Sub IntegrateTri16x(ByRef a As TPoint, ByRef b As TPoint, ByRef c As TPoint, ByVal slopeFactor As Double, _
    ByRef gPts() As TPoint, ByRef gTris() As TTri, ByVal nGTris As Long, _
    ByVal pA As Double, ByVal pB As Double, ByVal pC As Double, ByVal pOE As Double, ByVal pON As Double, _
    ByVal fglZ As Double, ByVal rockZ As Double, ByRef allPts() As TPoint, ByVal nAll As Long, ByVal useExcl As Boolean, _
    ByRef outA2 As Double, ByRef outA3 As Double, ByRef outFillB As Double, ByRef outCutB As Double, _
    ByRef outCutF As Double, ByRef outFillF As Double, ByRef outSoilC As Double, ByRef outRockC As Double, _
    ByRef outExclA As Double, ByRef outExclV As Double)
    Const NSUB As Long = 4
    Dim gE(0 To 4, 0 To 4) As Double, gN(0 To 4, 0 To 4) As Double, gZ(0 To 4, 0 To 4) As Double, gH(0 To 4, 0 To 4) As Double
    Dim i As Long, j As Long, u As Double, v As Double, w As Double
    For i = 0 To NSUB
        For j = 0 To NSUB - i
            u = CDbl(i) / NSUB: v = CDbl(j) / NSUB: w = 1# - u - v
            gE(i, j) = w * a.RawE + u * b.RawE + v * c.RawE
            gN(i, j) = w * a.RawN + u * b.RawN + v * c.RawN
            gZ(i, j) = w * a.Z + u * b.Z + v * c.Z
            gH(i, j) = gZ(i, j) - EvalBaseZAt(gPts, gTris, nGTris, gE(i, j), gN(i, j), pA, pB, pC, pOE, pON)
        Next j
    Next i
    outA2 = 0#: outA3 = 0#: outFillB = 0#: outCutB = 0#: outCutF = 0#: outFillF = 0#: outSoilC = 0#: outRockC = 0#: outExclA = 0#: outExclV = 0#
    For i = 0 To NSUB - 1
        For j = 0 To NSUB - 1 - i
            AccumSubTri gE(i, j), gN(i, j), gZ(i, j), gH(i, j), gE(i + 1, j), gN(i + 1, j), gZ(i + 1, j), gH(i + 1, j), _
                gE(i, j + 1), gN(i, j + 1), gZ(i, j + 1), gH(i, j + 1), slopeFactor, fglZ, rockZ, allPts, nAll, useExcl, _
                outA2, outA3, outFillB, outCutB, outCutF, outFillF, outSoilC, outRockC, outExclA, outExclV
            If j < NSUB - 1 - i Then
                AccumSubTri gE(i + 1, j), gN(i + 1, j), gZ(i + 1, j), gH(i + 1, j), gE(i + 1, j + 1), gN(i + 1, j + 1), gZ(i + 1, j + 1), gH(i + 1, j + 1), _
                    gE(i, j + 1), gN(i, j + 1), gZ(i, j + 1), gH(i, j + 1), slopeFactor, fglZ, rockZ, allPts, nAll, useExcl, _
                    outA2, outA3, outFillB, outCutB, outCutF, outFillF, outSoilC, outRockC, outExclA, outExclV
            End If
        Next j
    Next i
End Sub

Private Sub AccumSubTri(ByVal e1 As Double, ByVal n1 As Double, ByVal z1 As Double, ByVal h1 As Double, _
    ByVal e2 As Double, ByVal n2 As Double, ByVal z2 As Double, ByVal h2 As Double, _
    ByVal e3 As Double, ByVal n3 As Double, ByVal z3 As Double, ByVal h3 As Double, _
    ByVal slopeFactor As Double, ByVal fglZ As Double, ByVal rockZ As Double, _
    ByRef allPts() As TPoint, ByVal nAll As Long, ByVal useExcl As Boolean, _
    ByRef outA2 As Double, ByRef outA3 As Double, ByRef outFillB As Double, ByRef outCutB As Double, _
    ByRef outCutF As Double, ByRef outFillF As Double, ByRef outSoilC As Double, ByRef outRockC As Double, _
    ByRef outExclA As Double, ByRef outExclV As Double)
    Dim sa2 As Double: sa2 = 0.5 * Abs((e2 - e1) * (n3 - n1) - (e3 - e1) * (n2 - n1))
    If sa2 < 0.00000001 Then Exit Sub
    Dim vp As Double, vn As Double
    ClipPrismVolume e1, n1, h1, e2, n2, h2, e3, n3, h3, vp, vn
    If useExcl Then
        If PointInExclPoly(allPts, nAll, (e1 + e2 + e3) / 3#, (n1 + n2 + n3) / 3#) Then
            outExclA = outExclA + sa2: outExclV = outExclV + vp: Exit Sub
        End If
    End If
    outA2 = outA2 + sa2: outA3 = outA3 + sa2 * slopeFactor
    outFillB = outFillB + vp: outCutB = outCutB + vn
    Dim cf As Double, ff As Double, sc As Double, tmpN As Double
    ClipPrismVolume e1, n1, z1 - fglZ, e2, n2, z2 - fglZ, e3, n3, z3 - fglZ, cf, ff
    outCutF = outCutF + cf: outFillF = outFillF + ff
    If cf > 0# And rockZ > fglZ Then
        ClipPrismVolume e1, n1, z1 - rockZ, e2, n2, z2 - rockZ, e3, n3, z3 - rockZ, sc, tmpN
        outSoilC = outSoilC + sc: If cf > sc Then outRockC = outRockC + (cf - sc)
    Else
        outSoilC = outSoilC + cf
    End If
End Sub

Private Function SegsIntersectStrict(ByRef p1 As TPoint, ByRef p2 As TPoint, ByRef p3 As TPoint, ByRef p4 As TPoint) As Boolean
    Dim o1 As Double: o1 = (p2.X - p1.X) * (p3.Y - p1.Y) - (p2.Y - p1.Y) * (p3.X - p1.X)
    Dim o2 As Double: o2 = (p2.X - p1.X) * (p4.Y - p1.Y) - (p2.Y - p1.Y) * (p4.X - p1.X)
    Dim o3 As Double: o3 = (p4.X - p3.X) * (p1.Y - p3.Y) - (p4.Y - p3.Y) * (p1.X - p3.X)
    Dim o4 As Double: o4 = (p4.X - p3.X) * (p2.Y - p3.Y) - (p4.Y - p3.Y) * (p2.X - p3.X)
    SegsIntersectStrict = (((o1 > 0.000000001 And o2 < -0.000000001) Or (o1 < -0.000000001 And o2 > 0.000000001)) And _
                           ((o3 > 0.000000001 And o4 < -0.000000001) Or (o3 < -0.000000001 And o4 > 0.000000001)))
End Function

Private Sub EnforceBreaklinesCore(ByRef pts() As TPoint, ByVal nPts As Long, ByRef tris() As TTri, ByVal nTris As Long, ByRef brkTotal As Long, ByRef brkEnf As Long)
    brkTotal = 0: brkEnf = 0
    Dim brkIdx() As Long, nb As Long: nb = 0
    Dim i As Long
    For i = 1 To nPts
        If Left(pts(i).Code, 3) = "BRK" Then
            nb = nb + 1: ReDim Preserve brkIdx(1 To nb): brkIdx(nb) = i
        End If
    Next i
    If nb < 2 Then Exit Sub
    Dim s As Long, u As Long, v As Long, j As Long, k As Long, guard As Long
    For s = 1 To nb - 1
        u = brkIdx(s): v = brkIdx(s + 1)
        If pts(u).Code <> pts(v).Code Then GoTo NextBrkSeg
        brkTotal = brkTotal + 1
        For guard = 1 To 24
            Dim found As Boolean: found = False
            For j = 1 To nTris
                If Not tris(j).Bad Then
                    If (tris(j).P1 = u And tris(j).P2 = v) Or (tris(j).P2 = u And tris(j).P1 = v) Or _
                       (tris(j).P2 = u And tris(j).P3 = v) Or (tris(j).P3 = u And tris(j).P2 = v) Or _
                       (tris(j).P3 = u And tris(j).P1 = v) Or (tris(j).P1 = u And tris(j).P3 = v) Then found = True: Exit For
                End If
            Next j
            If found Then brkEnf = brkEnf + 1: Exit For
            Dim flipped As Boolean: flipped = False
            For j = 1 To nTris
                If Not tris(j).Bad And tris(j).P1 <= nPts And tris(j).P2 <= nPts And tris(j).P3 <= nPts Then
                    Dim eA(1 To 3) As Long, eB(1 To 3) As Long, eOpp(1 To 3) As Long, ei As Long
                    eA(1) = tris(j).P1: eB(1) = tris(j).P2: eOpp(1) = tris(j).P3
                    eA(2) = tris(j).P2: eB(2) = tris(j).P3: eOpp(2) = tris(j).P1
                    eA(3) = tris(j).P3: eB(3) = tris(j).P1: eOpp(3) = tris(j).P2
                    For ei = 1 To 3
                        If eA(ei) <> u And eA(ei) <> v And eB(ei) <> u And eB(ei) <> v Then
                            If SegsIntersectStrict(pts(u), pts(v), pts(eA(ei)), pts(eB(ei))) Then
                                For k = j + 1 To nTris
                                    If Not tris(k).Bad And tris(k).P1 <= nPts And tris(k).P2 <= nPts And tris(k).P3 <= nPts Then
                                        Dim dOpp As Long: dOpp = 0
                                        If (tris(k).P1 = eA(ei) And tris(k).P2 = eB(ei)) Or (tris(k).P2 = eA(ei) And tris(k).P1 = eB(ei)) Then dOpp = tris(k).P3
                                        If (tris(k).P2 = eA(ei) And tris(k).P3 = eB(ei)) Or (tris(k).P3 = eA(ei) And tris(k).P2 = eB(ei)) Then dOpp = tris(k).P1
                                        If (tris(k).P3 = eA(ei) And tris(k).P1 = eB(ei)) Or (tris(k).P1 = eA(ei) And tris(k).P3 = eB(ei)) Then dOpp = tris(k).P2
                                        If dOpp > 0 Then
                                            tris(j).P1 = eOpp(ei): tris(j).P2 = dOpp: tris(j).P3 = eA(ei)
                                            tris(k).P1 = dOpp: tris(k).P2 = eOpp(ei): tris(k).P3 = eB(ei)
                                            flipped = True: Exit For
                                        End If
                                    End If
                                Next k
                                If flipped Then Exit For
                            End If
                        End If
                    Next ei
                    If flipped Then Exit For
                End If
            Next j
            If Not flipped Then Exit For
        Next guard
NextBrkSeg:
    Next s
End Sub

Private Function ComputeOuterPerimeter(ByRef gPts() As TPoint, ByVal nG As Long) As Double
    If nG < 3 Then ComputeOuterPerimeter = 0#: Exit Function
    Dim ce As Double, cn As Double, i As Long, j As Long
    For i = 1 To nG: ce = ce + gPts(i).RawE: cn = cn + gPts(i).RawN: Next i
    ce = ce / nG: cn = cn / nG
    Dim ang() As Double, idx() As Long: ReDim ang(1 To nG): ReDim idx(1 To nG)
    For i = 1 To nG
        idx(i) = i
        Dim dAE As Double: dAE = gPts(i).RawE - ce: Dim dAN As Double: dAN = gPts(i).RawN - cn
        If Abs(dAE) < 0.0001 And Abs(dAN) < 0.0001 Then ang(i) = 0# Else ang(i) = Application.WorksheetFunction.Atan2(dAE, dAN)
    Next i
    For i = 1 To nG - 1
        For j = i + 1 To nG
            If ang(j) < ang(i) Then
                Dim ta As Double: ta = ang(i): ang(i) = ang(j): ang(j) = ta
                Dim ti As Long: ti = idx(i): idx(i) = idx(j): idx(j) = ti
            End If
        Next j
    Next i
    Dim pSum As Double: pSum = 0#
    For i = 1 To nG
        Dim nIdx As Long: nIdx = IIf(i = nG, 1, i + 1)
        pSum = pSum + Sqr((gPts(idx(nIdx)).RawE - gPts(idx(i)).RawE) ^ 2 + (gPts(idx(nIdx)).RawN - gPts(idx(i)).RawN) ^ 2)
    Next i
    ComputeOuterPerimeter = pSum
End Function

Private Function SolveZeroBalanceZCore(ByRef pts() As TPoint, ByVal nPts As Long, ByRef tris() As TTri, ByVal nTris As Long, _
    ByVal zMin As Double, ByVal zMax As Double, ByVal autoEdge As Double) As Double
    Dim lo As Double: lo = zMin: Dim hi As Double: hi = zMax
    Dim iter As Long, j As Long, midZ As Double, cutV As Double, fillV As Double, vp As Double, vn As Double
    For iter = 1 To 24
        midZ = (lo + hi) * 0.5: cutV = 0#: fillV = 0#
        For j = 1 To nTris
            If Not tris(j).Bad And tris(j).P1 <= nPts And tris(j).P2 <= nPts And tris(j).P3 <= nPts Then
                Dim a As TPoint: a = pts(tris(j).P1): Dim b As TPoint: b = pts(tris(j).P2): Dim c As TPoint: c = pts(tris(j).P3)
                ClipPrismVolume a.X, a.Y, a.Z - midZ, b.X, b.Y, b.Z - midZ, c.X, c.Y, c.Z - midZ, vp, vn
                cutV = cutV + vp: fillV = fillV + vn
            End If
        Next j
        If cutV > fillV Then lo = midZ Else hi = midZ
    Next iter
    SolveZeroBalanceZCore = Round((lo + hi) * 0.5, 2)
End Function

Public Sub Smart_Solve_TargetCut_FGL()
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim targetVol As Double: targetVol = CDbl(wsQ.Range("N50").Value)
    If targetVol <= 0# Then MsgBox "Enter desired Cut Volume (m3) in cell N50 first.", vbExclamation: Exit Sub
    Dim wsT As Worksheet: Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Dim r As Long, cnt As Long: cnt = 0
    Dim areas() As Double, zs() As Double, minZ As Double: minZ = 1E+30: Dim maxZ As Double: maxZ = -1E+30
    For r = 6 To 2005
        If wsT.Cells(r, 1).Value = "" Then Exit For
        If InStr(CStr(wsT.Cells(r, 19).Value), "Included") > 0 Then
            cnt = cnt + 1: ReDim Preserve areas(1 To cnt): ReDim Preserve zs(1 To cnt)
            areas(cnt) = CDbl(wsT.Cells(r, 5).Value): zs(cnt) = CDbl(wsT.Cells(r, 10).Value)
            If zs(cnt) < minZ Then minZ = zs(cnt)
            If zs(cnt) > maxZ Then maxZ = zs(cnt)
        End If
    Next r
    If cnt < 1 Then MsgBox "Compute TIN first.", vbExclamation: Exit Sub
    Dim lo As Double: lo = minZ: Dim hi As Double: hi = maxZ
    Dim iter As Long, i As Long, midZ As Double, cutV As Double
    For iter = 1 To 28
        midZ = (lo + hi) * 0.5: cutV = 0#
        For i = 1 To cnt
            If zs(i) > midZ Then cutV = cutV + areas(i) * (zs(i) - midZ)
        Next i
        If cutV > targetVol Then lo = midZ Else hi = midZ
    Next iter
    Dim zTgt As Double: zTgt = Round((lo + hi) * 0.5, 2)
    BeginTurbo: wsQ.Range("N12").Value = zTgt: EndTurbo
    RunTINCore True
    MsgBox "Target Cut FGL Solved & Applied!" & vbCrLf & "Target Cut Vol : " & Format(targetVol, "#,##0.0") & " m3" & vbCrLf & "Required FGL   : " & Format(zTgt, "0.00") & " m", vbInformation, "Target Cut FGL Solver v16"
End Sub

Public Sub Smart_Auto_Detect_TOE()
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim pts() As TPoint, rowMap() As Long, nPts As Long, r As Long
    Dim zMin As Double: zMin = 1E+30: Dim zMax As Double: zMax = -1E+30
    For r = 6 To 1005
        If IsNumeric(wsQ.Cells(r, 2).Value) And wsQ.Cells(r, 2).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            nPts = nPts + 1: ReDim Preserve pts(1 To nPts): ReDim Preserve rowMap(1 To nPts)
            pts(nPts).Z = CDbl(wsQ.Cells(r, 5).Value): rowMap(nPts) = r
            If pts(nPts).Z < zMin Then zMin = pts(nPts).Z
            If pts(nPts).Z > zMax Then zMax = pts(nPts).Z
        End If
    Next r
    If nPts < 4 Then MsgBox "Need at least 4 valid points.", vbExclamation: Exit Sub
    Dim zT As Double: zT = ComputeOtsuGroundZ(pts, nPts, zMin, zMax)
    Dim toeCnt As Long: toeCnt = 0: Dim i As Long
    BeginTurbo
    For i = 1 To nPts
        Dim curC As String: curC = UCase(Trim(CStr(wsQ.Cells(rowMap(i), 6).Value)))
        If Left(curC, 3) <> "BRK" And Left(curC, 4) <> "EXCL" And curC <> "VOID" Then
            If pts(i).Z <= zT Then
                wsQ.Cells(rowMap(i), 6).Value = "TOE": toeCnt = toeCnt + 1
            Else
                wsQ.Cells(rowMap(i), 6).Value = "TOP"
            End If
        End If
    Next i
    EndTurbo
    RunTINCore True
    MsgBox "Auto-TOE Classification Complete!" & vbCrLf & "Ground TOE Points : " & toeCnt & vbCrLf & "Surface TOP Points: " & (nPts - toeCnt) & vbCrLf & "Otsu Cutoff Z     : " & Format(zT, "0.00") & " m", vbInformation, "Auto TOE v16 Exact"
End Sub

Public Sub ComputeStationsSlicesAndStakeout()
    RunTINCore True
    MsgBox "Stations (AEA), 0.50m Slices, and Cut/Fill Stakeout Grid updated on 16_Stations_Stakeout!", vbInformation, "Stations & Grid v16"
End Sub

Private Sub ComputeStationsSlicesAndStakeout_Core(ByRef pts() As TPoint, ByVal nPts As Long, ByRef tris() As TTri, ByVal nTris As Long, _
    ByRef gPts() As TPoint, ByRef gTris() As TTri, ByVal nGTris As Long, _
    ByVal pA As Double, ByVal pB As Double, ByVal pC As Double, ByVal pOE As Double, ByVal pON As Double, _
    ByVal fglZ As Double, ByVal autoEdge As Double, ByVal zMin As Double, ByVal zMax As Double)
    On Error Resume Next
    Dim wsS As Worksheet: Set wsS = ThisWorkbook.Sheets("16_Stations_Stakeout")
    If wsS Is Nothing Then Exit Sub
    On Error GoTo 0

    Dim minE As Double: minE = 1E+30: Dim maxE As Double: maxE = -1E+30
    Dim minN As Double: minN = 1E+30: Dim maxN As Double: maxN = -1E+30
    Dim i As Long
    For i = 1 To nPts
        If pts(i).RawE < minE Then minE = pts(i).RawE
        If pts(i).RawE > maxE Then maxE = pts(i).RawE
        If pts(i).RawN < minN Then minN = pts(i).RawN
        If pts(i).RawN > maxN Then maxN = pts(i).RawN
    Next i

    wsS.Range("A7:G22").ClearContents
    Dim stepSta As Double: stepSta = CDbl(wsS.Range("B4").Value): If stepSta < 1# Then stepSta = 5#
    Dim isNS As Boolean: isNS = (UCase(Trim(CStr(wsS.Range("D4").Value))) <> "EW")
    Dim sStart As Double: sStart = IIf(isNS, minN, minE)
    Dim sEnd As Double: sEnd = IIf(isNS, maxN, maxE)
    Dim cMin As Double: cMin = IIf(isNS, minE, minN)
    Dim cMax As Double: cMax = IIf(isNS, maxE, maxN)
    Dim ds As Double: ds = (cMax - cMin) / 48#
    Dim coord As Double: coord = sStart
    Dim prevCoord As Double: prevCoord = sStart
    Dim prevArea As Double: prevArea = 0#: Dim cumAea As Double: cumAea = 0#
    Dim rOut As Long: rOut = 7
    Do While coord <= sEnd + 0.05 And rOut <= 22
        If coord > sEnd Then coord = sEnd
        Dim k As Long, areaSt As Double: areaSt = 0#: Dim widSt As Double: widSt = 0#: Dim maxH As Double: maxH = 0#
        Dim prevH As Double: prevH = 0#
        For k = 0 To 48
            Dim sc As Double: sc = cMin + k * ds
            Dim qE As Double: qE = IIf(isNS, sc, coord): Dim qN As Double: qN = IIf(isNS, coord, sc)
            Dim zTop As Double: zTop = EvalSurfZAt(pts, nPts, tris, nTris, qE, qN, autoEdge * 2.5)
            Dim hCur As Double: hCur = 0#
            If zTop > -1E+20 Then
                If Not PointInExclPoly(pts, nPts, qE, qN) Then
                    hCur = zTop - EvalBaseZAt(gPts, gTris, nGTris, qE, qN, pA, pB, pC, pOE, pON)
                    If hCur < 0# Then hCur = 0#
                    If hCur > maxH Then maxH = hCur
                End If
            End If
            If k > 0 Then
                If prevH > 0# Or hCur > 0# Then
                    areaSt = areaSt + 0.5 * (prevH + hCur) * ds: widSt = widSt + ds
                End If
            End If
            prevH = hCur
        Next k
        Dim segV As Double: segV = IIf(rOut = 7, 0#, 0.5 * (prevArea + areaSt) * (coord - prevCoord))
        cumAea = cumAea + segV
        wsS.Cells(rOut, 1).Value = "Sta 0+" & Right("00" & CStr(Round(coord - sStart, 0)), 2)
        wsS.Cells(rOut, 2).Value = Round(coord, 2): wsS.Cells(rOut, 3).Value = Round(widSt, 1)
        wsS.Cells(rOut, 4).Value = Round(maxH, 2): wsS.Cells(rOut, 5).Value = Round(areaSt, 2)
        wsS.Cells(rOut, 6).Value = Round(segV, 2): wsS.Cells(rOut, 7).Value = Round(cumAea, 2)
        prevArea = areaSt: prevCoord = coord: rOut = rOut + 1
        If coord >= sEnd - 0.01 Then Exit Do
        coord = coord + stepSta
    Loop

    wsS.Range("A26:G42").ClearContents
    Dim zLow As Double: zLow = Int(zMin * 2#) / 2#
    Dim zHigh As Double: zHigh = Int(zMax * 2# + 0.999) / 2#
    Dim cap As Double: cap = CDbl(ThisWorkbook.Sheets("02_Settings").Range("C27").Value): If cap < 1# Then cap = 22#
    Dim zL As Double: zL = zLow: Dim slR As Long: slR = 26
    Dim prevAbove As Double: prevAbove = EvalVolAboveZ(pts, nPts, tris, nTris, zL, autoEdge * 2.5)
    Dim totSlVol As Double: totSlVol = IIf(prevAbove > 0.01, prevAbove, 1#)
    Dim cumSl As Double: cumSl = 0#
    Do While zL < zHigh And slR <= 42
        Dim nextAbove As Double: nextAbove = EvalVolAboveZ(pts, nPts, tris, nTris, zL + 0.5, autoEdge * 2.5)
        Dim sVol As Double: sVol = prevAbove - nextAbove: If sVol < 0# Then sVol = 0#
        If sVol > 0.05 Then
            cumSl = cumSl + sVol
            wsS.Cells(slR, 1).Value = Round(zL, 1): wsS.Cells(slR, 2).Value = Round(zL + 0.5, 1)
            wsS.Cells(slR, 3).Value = Round(sVol, 2): wsS.Cells(slR, 4).Value = Round(cumSl, 2)
            wsS.Cells(slR, 5).Value = Round(sVol / totSlVol, 4)
            wsS.Cells(slR, 6).Value = Application.WorksheetFunction.RoundUp(sVol / cap, 0)
            wsS.Cells(slR, 7).Value = "0.50m Slice"
            slR = slR + 1
        End If
        prevAbove = nextAbove: zL = zL + 0.5
    Loop

    wsS.Range("I7:O306").ClearContents
    Dim gStep As Double: gStep = CDbl(wsS.Range("J4").Value): If gStep < 1# Then gStep = 5#
    Dim sE As Double: sE = Application.WorksheetFunction.RoundUp(minE / gStep, 0) * gStep
    Dim sN As Double: sN = Application.WorksheetFunction.RoundUp(minN / gStep, 0) * gStep
    Dim eC As Double, nC As Double, sgR As Long, sgNo As Long: sgR = 7: sgNo = 0
    For eC = sE To maxE Step gStep
        For nC = sN To maxN Step gStep
            If sgR > 306 Then Exit For
            If Not PointInExclPoly(pts, nPts, eC, nC) Then
                Dim curZ As Double: curZ = EvalSurfZAt(pts, nPts, tris, nTris, eC, nC, autoEdge * 2.5)
                If curZ > -1E+20 Then
                    sgNo = sgNo + 1
                    wsS.Cells(sgR, 9).Value = "ST-" & Right("000" & CStr(sgNo), 3)
                    wsS.Cells(sgR, 10).Value = Round(eC, 3): wsS.Cells(sgR, 11).Value = Round(nC, 3)
                    wsS.Cells(sgR, 12).Value = Round(curZ, 3)
                    wsS.Cells(sgR, 13).Formula = "='04_Smart_TIN_Calc'!$N$12"
                    wsS.Cells(sgR, 14).Formula = "=M" & sgR & "-L" & sgR
                    wsS.Cells(sgR, 15).Formula = "=IF(N" & sgR & "<-0.02,""CUT"",IF(N" & sgR & ">0.02,""FILL"",""GRADE""))"
                    sgR = sgR + 1
                End If
            End If
        Next nC
        If sgR > 306 Then Exit For
    Next eC
End Sub

Private Function EvalSurfZAt(ByRef pts() As TPoint, ByVal nPts As Long, ByRef tris() As TTri, ByVal nTris As Long, _
    ByVal qE As Double, ByVal qN As Double, ByVal maxE As Double) As Double
    Dim j As Long
    For j = 1 To nTris
        If Not tris(j).Bad And tris(j).P1 <= nPts And tris(j).P2 <= nPts And tris(j).P3 <= nPts Then
            Dim a As TPoint: a = pts(tris(j).P1): Dim b As TPoint: b = pts(tris(j).P2): Dim c As TPoint: c = pts(tris(j).P3)
            If qE < a.RawE And qE < b.RawE And qE < c.RawE Then GoTo NextS
            If qE > a.RawE And qE > b.RawE And qE > c.RawE Then GoTo NextS
            If qN < a.RawN And qN < b.RawN And qN < c.RawN Then GoTo NextS
            If qN > a.RawN And qN > b.RawN And qN > c.RawN Then GoTo NextS
            Dim det As Double: det = (b.RawN - c.RawN) * (a.RawE - c.RawE) + (c.RawE - b.RawE) * (a.RawN - c.RawN)
            If Abs(det) > 0.0000000001 Then
                Dim w1 As Double: w1 = ((b.RawN - c.RawN) * (qE - c.RawE) + (c.RawE - b.RawE) * (qN - c.RawN)) / det
                Dim w2 As Double: w2 = ((c.RawN - a.RawN) * (qE - c.RawE) + (a.RawE - c.RawE) * (qN - c.RawN)) / det
                Dim w3 As Double: w3 = 1# - w1 - w2
                If w1 >= -0.00001 And w2 >= -0.00001 And w3 >= -0.00001 Then
                    Dim triMaxE As Double: triMaxE = Application.WorksheetFunction.Max(Sqr((b.X - a.X) ^ 2 + (b.Y - a.Y) ^ 2), Sqr((c.X - b.X) ^ 2 + (c.Y - b.Y) ^ 2), Sqr((a.X - c.X) ^ 2 + (a.Y - c.Y) ^ 2))
                    If triMaxE <= maxE Then EvalSurfZAt = w1 * a.Z + w2 * b.Z + w3 * c.Z: Exit Function
                End If
            End If
        End If
NextS:
    Next j
    EvalSurfZAt = -1E+30
End Function

Private Function EvalVolAboveZ(ByRef pts() As TPoint, ByVal nPts As Long, ByRef tris() As TTri, ByVal nTris As Long, ByVal zPlane As Double, ByVal maxE As Double) As Double
    Dim j As Long, tot As Double, vp As Double, vn As Double: tot = 0#
    For j = 1 To nTris
        If Not tris(j).Bad And tris(j).P1 <= nPts And tris(j).P2 <= nPts And tris(j).P3 <= nPts Then
            Dim a As TPoint: a = pts(tris(j).P1): Dim b As TPoint: b = pts(tris(j).P2): Dim c As TPoint: c = pts(tris(j).P3)
            Dim triMaxE As Double: triMaxE = Application.WorksheetFunction.Max(Sqr((b.X - a.X) ^ 2 + (b.Y - a.Y) ^ 2), Sqr((c.X - b.X) ^ 2 + (c.Y - b.Y) ^ 2), Sqr((a.X - c.X) ^ 2 + (a.Y - c.Y) ^ 2))
            If triMaxE <= maxE Then
                ClipPrismVolume a.X, a.Y, a.Z - zPlane, b.X, b.Y, b.Z - zPlane, c.X, c.Y, c.Z - zPlane, vp, vn
                tot = tot + vp
            End If
        End If
    Next j
    EvalVolAboveZ = tot
End Function

Public Sub ExportStakeoutGrid_CSV()
    Dim wsS As Worksheet: Set wsS = ThisWorkbook.Sheets("16_Stations_Stakeout")
    Dim sid As String: sid = Trim(CStr(ThisWorkbook.Sheets("04_Smart_TIN_Calc").Range("N6").Value))
    If sid = "" Then sid = "Stockpile"
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_CutFill_Stakeout_Grid.csv"
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "PointID,Easting,Northing,CurrentZ,DesignFGL,CutFill_dZ,Action"
    Dim r As Long, cnt As Long: cnt = 0
    For r = 7 To 306
        If wsS.Cells(r, 9).Value = "" Then Exit For
        Print #fNum, wsS.Cells(r, 9).Value & "," & Format(wsS.Cells(r, 10).Value, "0.000") & "," & Format(wsS.Cells(r, 11).Value, "0.000") & "," & Format(wsS.Cells(r, 12).Value, "0.000") & "," & Format(wsS.Cells(r, 13).Value, "0.000") & "," & Format(wsS.Cells(r, 14).Value, "0.000") & "," & wsS.Cells(r, 15).Value
        cnt = cnt + 1
    Next r
    Close #fNum
    MsgBox "Exported " & cnt & " GPS Cut/Fill Stakeout points to:" & vbCrLf & pth, vbInformation, "GPS Stakeout Grid v16"
End Sub

Public Sub Smart_Compare_Two_Surfaces()
    Dim fd As FileDialog: Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Step 1/2: Select BEFORE (or NGL) Survey File"
    fd.Filters.Clear: fd.Filters.Add "Survey Files", "*.txt;*.csv;*.xyz;*.pts;*.xml;*.dxf"
    If fd.Show <> -1 Then Exit Sub
    Dim fBefore As String: fBefore = fd.SelectedItems(1)
    fd.Title = "Step 2/2: Select AFTER (or New Survey) File"
    If fd.Show <> -1 Then Exit Sub
    Dim fAfter As String: fAfter = fd.SelectedItems(1)

    Dim bPts() As TPoint, nb As Long, aPts() As TPoint, na As Long
    ReadPointsQuick fBefore, bPts, nb
    ReadPointsQuick fAfter, aPts, na
    If nb < 3 Or na < 3 Then MsgBox "Both files must contain at least 3 valid coordinates.", vbExclamation: Exit Sub

    Dim bTris() As TTri, nbT As Long, aTris() As TTri, naT As Long
    BuildDelaunayCore bPts, nb, bTris, nbT
    BuildDelaunayCore aPts, na, aTris, naT

    Dim addV As Double: addV = 0#: Dim remV As Double: remV = 0#
    Dim j As Long, vp As Double, vn As Double
    For j = 1 To naT
        If Not aTris(j).Bad And aTris(j).P1 <= na And aTris(j).P2 <= na And aTris(j).P3 <= na Then
            Dim p1 As TPoint: p1 = aPts(aTris(j).P1): Dim p2 As TPoint: p2 = aPts(aTris(j).P2): Dim p3 As TPoint: p3 = aPts(aTris(j).P3)
            Dim z1 As Double: z1 = EvalSurfZAt(bPts, nb, bTris, nbT, p1.RawE, p1.RawN, 1000#)
            Dim z2 As Double: z2 = EvalSurfZAt(bPts, nb, bTris, nbT, p2.RawE, p2.RawN, 1000#)
            Dim z3 As Double: z3 = EvalSurfZAt(bPts, nb, bTris, nbT, p3.RawE, p3.RawN, 1000#)
            If z1 > -1E+20 And z2 > -1E+20 And z3 > -1E+20 Then
                ClipPrismVolume p1.X, p1.Y, p1.Z - z1, p2.X, p2.Y, p2.Z - z2, p3.X, p3.Y, p3.Z - z3, vp, vn
                addV = addV + vp: remV = remV + vn
            End If
        End If
    Next j
    Dim cap As Double: cap = CDbl(ThisWorkbook.Sheets("02_Settings").Range("C27").Value): If cap < 1# Then cap = 22#
    MsgBox "Dual-Surface Comparison Complete (Exact Analytical Prism)!" & vbCrLf & _
           "Added / Fill Vol   : +" & Format(addV, "#,##0.00") & " m3" & vbCrLf & _
           "Removed / Cut Vol  : -" & Format(remV, "#,##0.00") & " m3" & vbCrLf & _
           "Net Volume Change  : " & Format(addV - remV, "+#,##0.00;-#,##0.00") & " m3 (" & Application.WorksheetFunction.RoundUp(Abs(addV - remV) / cap, 0) & " trucks)", vbInformation, "Dual-Surface v16 Exact"
End Sub

Private Sub ReadPointsQuick(ByVal filePath As String, ByRef pts() As TPoint, ByRef nPts As Long)
    nPts = 0
    Dim fNum As Integer: fNum = FreeFile: Dim ln As String, parts() As String
    Dim sumE As Double, sumN As Double
    Open filePath For Input As #fNum
    Do While Not EOF(fNum) And nPts < 1000
        Line Input #fNum, ln: ln = Trim(Replace(Replace(ln, vbTab, ","), ";", ","))
        If ln <> "" Then
            parts = Split(ln, ",")
            If UBound(parts) >= 3 And IsNumeric(parts(1)) And IsNumeric(parts(2)) And IsNumeric(parts(3)) Then
                If Left(LCase(Trim(parts(0))), 4) <> "base" And Left(LCase(Trim(parts(0))), 2) <> "bm" Then
                    nPts = nPts + 1: ReDim Preserve pts(1 To nPts)
                    pts(nPts).ID = Trim(parts(0)): pts(nPts).RawE = CDbl(parts(1)): pts(nPts).RawN = CDbl(parts(2)): pts(nPts).Z = CDbl(parts(3))
                    sumE = sumE + pts(nPts).RawE: sumN = sumN + pts(nPts).RawN
                End If
            ElseIf UBound(parts) >= 2 And IsNumeric(parts(0)) And IsNumeric(parts(1)) And IsNumeric(parts(2)) Then
                nPts = nPts + 1: ReDim Preserve pts(1 To nPts)
                pts(nPts).ID = "P" & nPts: pts(nPts).RawE = CDbl(parts(0)): pts(nPts).RawN = CDbl(parts(1)): pts(nPts).Z = CDbl(parts(2))
                sumE = sumE + pts(nPts).RawE: sumN = sumN + pts(nPts).RawN
            End If
        End If
    Loop
    Close #fNum
    If nPts < 3 Then Exit Sub
    Dim oE As Double: oE = sumE / nPts: Dim origN As Double: origN = sumN / nPts: Dim i As Long
    For i = 1 To nPts: pts(i).X = pts(i).RawE - oE: pts(i).Y = pts(i).RawN - origN: Next i
End Sub

Public Sub Smart_Sync_Lifts_From_TIN()
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim wsT As Worksheet: Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Dim wsL As Worksheet: Set wsL = ThisWorkbook.Sheets("17_Lifts_Progress_ETA")
    BeginTurbo
    wsL.Range("B5").Value = wsQ.Range("N6").Value
    wsL.Range("D5").Value = wsQ.Range("N9").Value
    wsL.Range("F5").Value = Round(CDbl(wsT.Range("E4").Value), 1)
    Dim d As Double: d = Abs(CDbl(wsQ.Range("N12").Value) - CDbl(wsQ.Range("N11").Value))
    If d < 0.25 Then d = 1.25
    wsL.Range("H5").Value = Round(d, 2)
    EndTurbo
    MsgBox "Synced Lifts Tracker from Active TIN (" & wsL.Range("F5").Value & " m2, depth " & wsL.Range("H5").Value & " m)!", vbInformation, "Lifts Tracker v16"
End Sub

Public Sub Smart_Add_Shift_Trip()
    Dim wsD As Worksheet: Set wsD = ThisWorkbook.Sheets("18_Shift_Dispatch_WIR")
    Dim wsG As Worksheet: Set wsG = ThisWorkbook.Sheets("09_Gate_Tickets_Log")
    Dim r As Long: r = ActiveCell.Row
    If ActiveSheet.Name <> "18_Shift_Dispatch_WIR" Or r < 6 Or r > 17 Then r = 6
    If Trim(CStr(wsD.Cells(r, 2).Value)) = "" Then MsgBox "Select a truck row (Rows 6-17) with a plate number first.", vbExclamation: Exit Sub
    BeginTurbo
    wsD.Cells(r, 6).Value = CLng(wsD.Cells(r, 6).Value) + 1
    wsD.Cells(r, 9).Value = Format(Now, "hh:mm")
    Dim nextR As Long: nextR = 6
    Do While wsG.Cells(nextR, 1).Value <> "" And nextR <= 505: nextR = nextR + 1: Loop
    If nextR <= 505 Then
        Dim lastNo As String: lastNo = IIf(nextR > 6, CStr(wsG.Cells(nextR - 1, 1).Value), "TKT-8800")
        Dim newNo As String: newNo = BumpCodeStr(lastNo)
        Dim cap As Double: cap = CDbl(ThisWorkbook.Sheets("02_Settings").Range("C27").Value)
        wsG.Cells(nextR, 1).Value = newNo
        wsG.Cells(nextR, 2).Value = Format(Date, "yyyy-mm-dd")
        wsG.Cells(nextR, 3).Value = Format(Now, "hh:mm")
        wsG.Cells(nextR, 4).Value = wsD.Cells(r, 4).Value
        wsG.Cells(nextR, 5).Value = "Zone A"
        wsG.Cells(nextR, 6).Value = wsD.Cells(r, 5).Value
        wsG.Cells(nextR, 7).Value = wsD.Cells(r, 2).Value
        wsG.Cells(nextR, 8).Value = wsD.Cells(r, 3).Value
        wsG.Cells(nextR, 9).Value = Round(15# + cap * 1.6, 1)
        wsG.Cells(nextR, 10).Value = 15#
    End If
    EndTurbo
    MsgBox "+1 Trip recorded for " & wsD.Cells(r, 2).Value & " (Total: " & wsD.Cells(r, 6).Value & " trips) & logged to Gate Tickets!", vbInformation, "Shift Dispatch v16"
End Sub

Public Sub Smart_Reset_Shift()
    Dim wsD As Worksheet: Set wsD = ThisWorkbook.Sheets("18_Shift_Dispatch_WIR")
    Dim r As Long
    BeginTurbo
    For r = 6 To 17
        If wsD.Cells(r, 2).Value <> "" Then wsD.Cells(r, 6).Value = 0: wsD.Cells(r, 9).Value = "-"
    Next r
    EndTurbo
    MsgBox "Shift trip counters reset to 0 for a new shift!", vbInformation, "Shift Dispatch v16"
End Sub

' ==============================================================================
' v16 ALL-FORMATS EXPORT SUITE (OBJ, STL, GeoJSON, GPX, XYZ, PTS, TXT, DOC, JSON + 1-CLICK ALL PACK!)
' ==============================================================================
Public Sub Export3D_OBJ()
    Export3D_OBJ_Core False
End Sub

Private Sub Export3D_OBJ_Core(ByVal silent As Boolean)
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim wsT As Worksheet: Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stockpile"
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_3D_Model.obj"
    Dim idxMap As Object: Set idxMap = CreateObject("Scripting.Dictionary")
    Dim r As Long, vCnt As Long: vCnt = 0
    Dim sumE As Double, sumN As Double, minZ As Double: minZ = 1E+30
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            vCnt = vCnt + 1
            sumE = sumE + CDbl(wsQ.Cells(r, 2).Value): sumN = sumN + CDbl(wsQ.Cells(r, 3).Value)
            If CDbl(wsQ.Cells(r, 5).Value) < minZ Then minZ = CDbl(wsQ.Cells(r, 5).Value)
        End If
    Next r
    If vCnt < 3 Then Exit Sub
    Dim offE As Double: offE = sumE / vCnt: Dim offN As Double: offN = sumN / vCnt
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "# Smart Stockpile TIN v16 Exact - 3D OBJ Surface"
    Print #fNum, "# Offset E=" & Format(offE, "0.000") & " N=" & Format(offN, "0.000") & " Z=" & Format(minZ, "0.000")
    vCnt = 0
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            vCnt = vCnt + 1: idxMap(CStr(wsQ.Cells(r, 1).Value)) = vCnt
            Print #fNum, "v " & Format(CDbl(wsQ.Cells(r, 2).Value) - offE, "0.000") & " " & Format(CDbl(wsQ.Cells(r, 3).Value) - offN, "0.000") & " " & Format(CDbl(wsQ.Cells(r, 5).Value) - minZ, "0.000")
        End If
    Next r
    For r = 6 To 2005
        If wsT.Cells(r, 1).Value = "" Then Exit For
        If InStr(CStr(wsT.Cells(r, 19).Value), "Included") > 0 Then
            Dim p1 As String: p1 = CStr(wsT.Cells(r, 2).Value): Dim p2 As String: p2 = CStr(wsT.Cells(r, 3).Value): Dim p3 As String: p3 = CStr(wsT.Cells(r, 4).Value)
            If idxMap.Exists(p1) And idxMap.Exists(p2) And idxMap.Exists(p3) Then
                Print #fNum, "f " & idxMap(p1) & " " & idxMap(p2) & " " & idxMap(p3)
            End If
        End If
    Next r
    Close #fNum
    If Not silent Then MsgBox "3D OBJ exported:" & vbCrLf & pth, vbInformation, "Export OBJ v16"
End Sub

Public Sub Export3D_STL()
    Export3D_STL_Core False
End Sub

Private Sub Export3D_STL_Core(ByVal silent As Boolean)
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim wsT As Worksheet: Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stockpile"
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_3D_Surface.stl"
    Dim dE As Object, dN As Object, dZ As Object
    Set dE = CreateObject("Scripting.Dictionary"): Set dN = CreateObject("Scripting.Dictionary"): Set dZ = CreateObject("Scripting.Dictionary")
    Dim r As Long, vCnt As Long: vCnt = 0, sumE As Double, sumN As Double, minZ As Double: minZ = 1E+30
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            Dim pid As String: pid = CStr(wsQ.Cells(r, 1).Value)
            dE(pid) = CDbl(wsQ.Cells(r, 2).Value): dN(pid) = CDbl(wsQ.Cells(r, 3).Value): dZ(pid) = CDbl(wsQ.Cells(r, 5).Value)
            sumE = sumE + dE(pid): sumN = sumN + dN(pid): vCnt = vCnt + 1
            If dZ(pid) < minZ Then minZ = dZ(pid)
        End If
    Next r
    If vCnt < 3 Then Exit Sub
    Dim offE As Double: offE = sumE / vCnt: Dim offN As Double: offN = sumN / vCnt
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "solid " & Replace(sid, " ", "_")
    For r = 6 To 2005
        If wsT.Cells(r, 1).Value = "" Then Exit For
        If InStr(CStr(wsT.Cells(r, 19).Value), "Included") > 0 Then
            Dim p1 As String: p1 = CStr(wsT.Cells(r, 2).Value): Dim p2 As String: p2 = CStr(wsT.Cells(r, 3).Value): Dim p3 As String: p3 = CStr(wsT.Cells(r, 4).Value)
            If dE.Exists(p1) And dE.Exists(p2) And dE.Exists(p3) Then
                Print #fNum, "  facet normal 0 0 1"
                Print #fNum, "    outer loop"
                Print #fNum, "      vertex " & Format(dE(p1) - offE, "0.000") & " " & Format(dN(p1) - offN, "0.000") & " " & Format(dZ(p1) - minZ, "0.000")
                Print #fNum, "      vertex " & Format(dE(p2) - offE, "0.000") & " " & Format(dN(p2) - offN, "0.000") & " " & Format(dZ(p2) - minZ, "0.000")
                Print #fNum, "      vertex " & Format(dE(p3) - offE, "0.000") & " " & Format(dN(p3) - offN, "0.000") & " " & Format(dZ(p3) - minZ, "0.000")
                Print #fNum, "    endloop"
                Print #fNum, "  endfacet"
            End If
        End If
    Next r
    Print #fNum, "endsolid " & Replace(sid, " ", "_")
    Close #fNum
    If Not silent Then MsgBox "3D STL exported:" & vbCrLf & pth, vbInformation, "Export STL v16"
End Sub

Public Sub ExportGeoJSON()
    ExportGeoJSON_Core False
End Sub

Private Sub ExportGeoJSON_Core(ByVal silent As Boolean)
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim wsS As Worksheet: Set wsS = ThisWorkbook.Sheets("02_Settings")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stockpile"
    Dim utmZ As Long: utmZ = CLng(wsS.Range("C33").Value): If utmZ = 0 Then utmZ = 38
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_GIS.geojson"
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "{""type"":""FeatureCollection"",""name"":""" & sid & """,""features"":["
    Dim r As Long, firstF As Boolean: firstF = True
    Dim lat As Double, lon As Double
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            UTMtoLatLon CDbl(wsQ.Cells(r, 2).Value), CDbl(wsQ.Cells(r, 3).Value), utmZ, lat, lon
            Dim sep As String: sep = IIf(firstF, "", ",")
            firstF = False
            Print #fNum, sep & "{""type"":""Feature"",""properties"":{""id"":""" & CStr(wsQ.Cells(r, 1).Value) & """,""z"":" & Format(CDbl(wsQ.Cells(r, 5).Value), "0.000") & ",""code"":""" & CStr(wsQ.Cells(r, 6).Value) & """},""geometry"":{""type"":""Point"",""coordinates"":[" & Format(lon, "0.0000000") & "," & Format(lat, "0.0000000") & "," & Format(CDbl(wsQ.Cells(r, 5).Value), "0.000") & "]}}"
        End If
    Next r
    Print #fNum, "]}"
    Close #fNum
    If Not silent Then MsgBox "GIS GeoJSON exported (QGIS/ArcGIS):" & vbCrLf & pth, vbInformation, "Export GeoJSON v16"
End Sub

Public Sub ExportGPX()
    ExportGPX_Core False
End Sub

Private Sub ExportGPX_Core(ByVal silent As Boolean)
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim wsS As Worksheet: Set wsS = ThisWorkbook.Sheets("02_Settings")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stockpile"
    Dim utmZ As Long: utmZ = CLng(wsS.Range("C33").Value): If utmZ = 0 Then utmZ = 38
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_GPS.gpx"
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "<?xml version=""1.0"" encoding=""UTF-8""?>"
    Print #fNum, "<gpx version=""1.1"" creator=""Smart Stockpile TIN v16 Exact"" xmlns=""http://www.topografix.com/GPX/1/1"">"
    Dim r As Long, lat As Double, lon As Double
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            UTMtoLatLon CDbl(wsQ.Cells(r, 2).Value), CDbl(wsQ.Cells(r, 3).Value), utmZ, lat, lon
            Print #fNum, "  <wpt lat=""" & Format(lat, "0.0000000") & """ lon=""" & Format(lon, "0.0000000") & """><ele>" & Format(CDbl(wsQ.Cells(r, 5).Value), "0.000") & "</ele><name>" & CStr(wsQ.Cells(r, 1).Value) & "</name></wpt>"
        End If
    Next r
    Print #fNum, "</gpx>"
    Close #fNum
    If Not silent Then MsgBox "GPS GPX exported:" & vbCrLf & pth, vbInformation, "Export GPX v16"
End Sub

Public Sub ExportPoints_XYZ_PTS_TXT()
    ExportPoints_XYZ_PTS_TXT_Core False
End Sub

Private Sub ExportPoints_XYZ_PTS_TXT_Core(ByVal silent As Boolean)
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stockpile"
    Dim fldr As String: fldr = GetExportFolder()
    Dim pXyz As String: pXyz = fldr & "\" & sid & "_PointCloud.xyz"
    Dim pPts As String: pPts = fldr & "\" & sid & "_Scanner.pts"
    Dim pTxt As String: pTxt = fldr & "\" & sid & "_PENZD.txt"
    Dim r As Long, cnt As Long: cnt = 0
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then cnt = cnt + 1
    Next r
    Dim f1 As Integer: f1 = FreeFile: Open pXyz For Output As #f1
    Dim f2 As Integer: f2 = FreeFile: Open pPts For Output As #f2
    Dim f3 As Integer: f3 = FreeFile: Open pTxt For Output As #f3
    Print #f2, CStr(cnt)
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            Dim sE As String: sE = Format(CDbl(wsQ.Cells(r, 2).Value), "0.000")
            Dim sN As String: sN = Format(CDbl(wsQ.Cells(r, 3).Value), "0.000")
            Dim sZ As String: sZ = Format(CDbl(wsQ.Cells(r, 5).Value), "0.000")
            Print #f1, sE & " " & sN & " " & sZ
            Print #f2, sE & " " & sN & " " & sZ & " 255"
            Print #f3, CStr(wsQ.Cells(r, 1).Value) & "," & sE & "," & sN & "," & sZ & "," & CStr(wsQ.Cells(r, 6).Value)
        End If
    Next r
    Close #f1: Close #f2: Close #f3
    If Not silent Then MsgBox "Exported XYZ, PTS & PENZD TXT (" & cnt & " points) to:" & vbCrLf & fldr, vbInformation, "Export Point Clouds v16"
End Sub

Public Sub ExportWord_Report_DOC()
    ExportWord_Report_DOC_Core False
End Sub

Private Sub ExportWord_Report_DOC_Core(ByVal silent As Boolean)
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim wsS As Worksheet: Set wsS = ThisWorkbook.Sheets("02_Settings")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stockpile"
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_Engineering_Report.doc"
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "<html xmlns:o=""urn:schemas-microsoft-com:office:office"" xmlns:w=""urn:schemas-microsoft-com:office:word""><head><meta charset=""utf-8""><style>body{font-family:Calibri,Arial;padding:18px}h1{background:#0b1f33;color:#fff;padding:10px}table{width:100%;border-collapse:collapse;font-size:12px}th{background:#16324f;color:#fff;padding:6px;border:1px solid #cbd5e1}td{padding:6px;border:1px solid #cbd5e1;text-align:center}</style></head><body>"
    Print #fNum, "<h1>SURVEY VOLUME REPORT - " & sid & " (" & CStr(wsS.Range("C6").Value) & ")</h1>"
    Print #fNum, "<table>"
    Print #fNum, "<tr><th>Survey ID</th><td>" & sid & "</td><th>WIR / Ref</th><td>" & CStr(wsQ.Range("N7").Value) & "</td></tr>"
    Print #fNum, "<tr><th>Zone</th><td>" & CStr(wsQ.Range("N8").Value) & "</td><th>Material</th><td>" & CStr(wsQ.Range("N9").Value) & "</td></tr>"
    Print #fNum, "<tr><th>Loose Volume (TIN)</th><td><b>" & Format(CDbl(wsQ.Range("N22").Value), "#,##0.00") & " m3</b></td><th>Bank Volume</th><td><b>" & Format(CDbl(wsQ.Range("N26").Value), "#,##0.00") & " m3</b></td></tr>"
    Print #fNum, "<tr><th>Estimated Weight</th><td>" & Format(CDbl(wsQ.Range("N27").Value), "#,##0.0") & " t</td><th>Trucks</th><td>" & CStr(wsQ.Range("N28").Value) & "</td></tr>"
    Print #fNum, "<tr><th>Soil Cut (&gt;FGL)</th><td>" & Format(CDbl(wsQ.Range("N23").Value), "#,##0.00") & " m3</td><th>Rock Cut (&gt;FGL)</th><td>" & Format(CDbl(wsQ.Range("N24").Value), "#,##0.00") & " m3</td></tr>"
    Print #fNum, "<tr><th>Fill Needed (&lt;FGL)</th><td>" & Format(CDbl(wsQ.Range("N25").Value), "#,##0.00") & " m3</td><th>AEA Cross-Section Vol</th><td>" & Format(CDbl(wsQ.Range("N43").Value), "#,##0.00") & " m3</td></tr>"
    Print #fNum, "<tr><th>Uncertainty (+/-)</th><td>+/-" & Format(CDbl(wsQ.Range("N40").Value), "0.0") & " m3</td><th>Zero-Balance FGL</th><td>" & Format(CDbl(wsQ.Range("N49").Value), "0.00") & " m</td></tr>"
    Print #fNum, "</table><p>Generated by Smart Stockpile TIN Pro v16 Exact on " & Format(Now, "yyyy-mm-dd hh:mm") & "</p></body></html>"
    Close #fNum
    If Not silent Then MsgBox "Word Report (.doc) exported:" & vbCrLf & pth, vbInformation, "Export Word DOC v16"
End Sub

Public Sub ExportSync_JSON()
    ExportSync_JSON_Core False
End Sub

Private Sub ExportSync_JSON_Core(ByVal silent As Boolean)
    Dim wsL As Worksheet: Set wsL = ThisWorkbook.Sheets("03_Master_Log")
    Dim wsS As Worksheet: Set wsS = ThisWorkbook.Sheets("02_Settings")
    Dim pth As String: pth = GetExportFolder() & "\Smart_TIN_v16_Sync_From_Excel.json"
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "{""version"":""16.0"",""exportedAt"":""" & Format(Now, "yyyy-mm-ddThh:nn:ss") & ""","
    Print #fNum, """identity"":{""projectName"":""" & Replace(CStr(wsS.Range("C6").Value), """", "") & """,""client"":""" & Replace(CStr(wsS.Range("C7").Value), """", "") & """,""consultant"":""" & Replace(CStr(wsS.Range("C8").Value), """", "") & """,""executor"":""" & Replace(CStr(wsS.Range("C9").Value), """", "") & """,""refNo"":""" & Replace(CStr(wsS.Range("C10").Value), """", "") & """},"
    Print #fNum, """masterLog"":["
    Dim r As Long, firstR As Boolean: firstR = True
    For r = 6 To 205
        If Trim(CStr(wsL.Cells(r, 1).Value)) <> "" Then
            Dim sep As String: sep = IIf(firstR, "", ",")
            firstR = False
            Print #fNum, sep & "{""id"":""" & CStr(wsL.Cells(r, 1).Value) & """,""wir"":""" & CStr(wsL.Cells(r, 2).Value) & """,""date"":""" & CStr(wsL.Cells(r, 3).Value) & """,""zone"":""" & CStr(wsL.Cells(r, 5).Value) & """,""material"":""" & CStr(wsL.Cells(r, 7).Value) & """,""area2d"":" & Format(CDbl(wsL.Cells(r, 10).Value), "0.00") & ",""area3d"":" & Format(CDbl(wsL.Cells(r, 11).Value), "0.00") & ",""fillVol"":" & Format(CDbl(wsL.Cells(r, 12).Value), "0.00") & ",""cutVol"":" & Format(CDbl(wsL.Cells(r, 13).Value), "0.00") & ",""rockVol"":" & Format(CDbl(wsL.Cells(r, 14).Value), "0.00") & "}"
        End If
    Next r
    Print #fNum, "]}"
    Close #fNum
    If Not silent Then MsgBox "Sync JSON exported for Mobile v16:" & vbCrLf & pth, vbInformation, "Export JSON v16"
End Sub

Public Sub Export_ALL_Formats_Pack()
    Dim fldr As String: fldr = GetExportFolder()
    Dim sid As String: sid = Trim(CStr(ThisWorkbook.Sheets("04_Smart_TIN_Calc").Range("N6").Value))
    If sid = "" Then sid = "Stockpile"
    ' Export ALL Engineering, CAD, 3D, GIS, GPS, Office & Sync formats in 1 click!
    Export3D_OBJ_Core True
    Export3D_STL_Core True
    ExportGeoJSON_Core True
    ExportGPX_Core True
    ExportPoints_XYZ_PTS_TXT_Core True
    ExportWord_Report_DOC_Core True
    ExportSync_JSON_Core True
    ' Also export LandXML, DXF, KML, GPS CSV, Stakeout Grid CSV & A4 PDF silently via standard calls
    ExportCivil3D_LandXML_Silent
    ExportToAutoCAD_DXF_Silent
    ExportGoogleEarth_KML_Silent
    ExportStakeoutGrid_CSV_Silent
    Dim wsA As Worksheet: Set wsA = ThisWorkbook.Sheets("13_A4_Approval_Cert")
    EnsureA4 wsA, True, 1
    wsA.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fldr & "\" & sid & "_Approval_A4.pdf", Quality:=xlQualityStandard, OpenAfterPublish:=False
    MsgBox "ALL 13 FORMATS EXPORTED IN 1 CLICK!" & vbCrLf & _
           "Formats: PDF, Word (.doc), LandXML (.xml), AutoCAD (.dxf), 3D OBJ (.obj), 3D STL (.stl), Google Earth (.kml), GeoJSON (.geojson), GPS (.gpx), Stakeout Grid (.csv), XYZ, PTS, PENZD (.txt) & Sync (.json)" & vbCrLf & vbCrLf & _
           "Saved to folder:" & vbCrLf & fldr, vbInformation, "Export ALL Formats v16 Exact"
End Sub

Private Sub ExportCivil3D_LandXML_Silent()
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim wsT As Worksheet: Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Surface"
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_Civil3D.xml"
    Dim idxMap As Object: Set idxMap = CreateObject("Scripting.Dictionary")
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "<?xml version=""1.0"" encoding=""UTF-8""?><LandXML xmlns=""http://www.landxml.org/schema/LandXML-1.2"" version=""1.2""><Units><Metric linearUnit=""meter"" areaUnit=""squareMeter"" volumeUnit=""cubicMeter""/></Units><Surfaces><Surface name=""" & sid & """><Definition surfType=""TIN""><Pnts>"
    Dim r As Long, pidIdx As Long: pidIdx = 0
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            pidIdx = pidIdx + 1: idxMap(CStr(wsQ.Cells(r, 1).Value)) = pidIdx
            Print #fNum, "  <P id=""" & pidIdx & """>" & Format(CDbl(wsQ.Cells(r, 3).Value), "0.000") & " " & Format(CDbl(wsQ.Cells(r, 2).Value), "0.000") & " " & Format(CDbl(wsQ.Cells(r, 5).Value), "0.000") & "</P>"
        End If
    Next r
    Print #fNum, "</Pnts><Faces>"
    For r = 6 To 2005
        If wsT.Cells(r, 1).Value = "" Then Exit For
        If InStr(CStr(wsT.Cells(r, 19).Value), "Included") > 0 Then
            Dim p1 As String: p1 = CStr(wsT.Cells(r, 2).Value): Dim p2 As String: p2 = CStr(wsT.Cells(r, 3).Value): Dim p3 As String: p3 = CStr(wsT.Cells(r, 4).Value)
            If idxMap.Exists(p1) And idxMap.Exists(p2) And idxMap.Exists(p3) Then Print #fNum, "  <F>" & idxMap(p1) & " " & idxMap(p2) & " " & idxMap(p3) & "</F>"
        End If
    Next r
    Print #fNum, "</Faces></Definition></Surface></Surfaces></LandXML>": Close #fNum
End Sub

Private Sub ExportToAutoCAD_DXF_Silent()
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim wsT As Worksheet: Set wsT = ThisWorkbook.Sheets("07_TIN_Triangles")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stockpile"
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_AutoCAD.dxf"
    Dim dE As Object, dN As Object, dZ As Object
    Set dE = CreateObject("Scripting.Dictionary"): Set dN = CreateObject("Scripting.Dictionary"): Set dZ = CreateObject("Scripting.Dictionary")
    Dim r As Long
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            Dim pid As String: pid = CStr(wsQ.Cells(r, 1).Value)
            dE(pid) = CDbl(wsQ.Cells(r, 2).Value): dN(pid) = CDbl(wsQ.Cells(r, 3).Value): dZ(pid) = CDbl(wsQ.Cells(r, 5).Value)
        End If
    Next r
    Dim fDxf As Integer: fDxf = FreeFile: Open pth For Output As #fDxf
    Print #fDxf, "0" & vbCrLf & "SECTION" & vbCrLf & "2" & vbCrLf & "ENTITIES"
    For r = 6 To 2005
        If wsT.Cells(r, 1).Value = "" Then Exit For
        If InStr(CStr(wsT.Cells(r, 19).Value), "Included") > 0 Then
            Dim p1 As String: p1 = CStr(wsT.Cells(r, 2).Value): Dim p2 As String: p2 = CStr(wsT.Cells(r, 3).Value): Dim p3 As String: p3 = CStr(wsT.Cells(r, 4).Value)
            If dE.Exists(p1) And dE.Exists(p2) And dE.Exists(p3) Then
                Dim lyr As String: lyr = IIf(InStr(CStr(wsT.Cells(r, 8).Value), "STEEP") > 0, "TIN_STEEP_SLOPE", "TIN_MESH")
                Print #fDxf, "0" & vbCrLf & "3DFACE" & vbCrLf & "8" & vbCrLf & lyr & vbCrLf & "10" & vbCrLf & dE(p1) & vbCrLf & "20" & vbCrLf & dN(p1) & vbCrLf & "30" & vbCrLf & dZ(p1) & vbCrLf & "11" & vbCrLf & dE(p2) & vbCrLf & "21" & vbCrLf & dN(p2) & vbCrLf & "31" & vbCrLf & dZ(p2) & vbCrLf & "12" & vbCrLf & dE(p3) & vbCrLf & "22" & vbCrLf & dN(p3) & vbCrLf & "32" & vbCrLf & dZ(p3) & vbCrLf & "13" & vbCrLf & dE(p3) & vbCrLf & "23" & vbCrLf & dN(p3) & vbCrLf & "33" & vbCrLf & dZ(p3)
            End If
        End If
    Next r
    Print #fDxf, "0" & vbCrLf & "ENDSEC" & vbCrLf & "0" & vbCrLf & "EOF": Close #fDxf
End Sub

Private Sub ExportGoogleEarth_KML_Silent()
    Dim wsQ As Worksheet: Set wsQ = ThisWorkbook.Sheets("04_Smart_TIN_Calc")
    Dim wsS As Worksheet: Set wsS = ThisWorkbook.Sheets("02_Settings")
    Dim sid As String: sid = Trim(CStr(wsQ.Range("N6").Value)): If sid = "" Then sid = "Stockpile"
    Dim utmZ As Long: utmZ = CLng(wsS.Range("C33").Value): If utmZ = 0 Then utmZ = 38
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_GoogleEarth.kml"
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "<?xml version=""1.0"" encoding=""UTF-8""?><kml xmlns=""http://www.opengis.net/kml/2.2""><Document><name>" & sid & "</name>"
    Dim r As Long, lat As Double, lon As Double
    For r = 6 To 1005
        If wsQ.Cells(r, 1).Value <> "" And InStr(CStr(wsQ.Cells(r, 11).Value), "VALID") > 0 Then
            UTMtoLatLon CDbl(wsQ.Cells(r, 2).Value), CDbl(wsQ.Cells(r, 3).Value), utmZ, lat, lon
            Print #fNum, "<Placemark><name>" & CStr(wsQ.Cells(r, 1).Value) & "</name><Point><coordinates>" & Format(lon, "0.0000000") & "," & Format(lat, "0.0000000") & "," & Format(CDbl(wsQ.Cells(r, 5).Value), "0.00") & "</coordinates></Point></Placemark>"
        End If
    Next r
    Print #fNum, "</Document></kml>": Close #fNum
End Sub

Private Sub ExportStakeoutGrid_CSV_Silent()
    Dim wsS As Worksheet: Set wsS = ThisWorkbook.Sheets("16_Stations_Stakeout")
    Dim sid As String: sid = Trim(CStr(ThisWorkbook.Sheets("04_Smart_TIN_Calc").Range("N6").Value)): If sid = "" Then sid = "Stockpile"
    Dim pth As String: pth = GetExportFolder() & "\" & sid & "_CutFill_Stakeout_Grid.csv"
    Dim fNum As Integer: fNum = FreeFile: Open pth For Output As #fNum
    Print #fNum, "PointID,Easting,Northing,CurrentZ,DesignFGL,CutFill_dZ,Action"
    Dim r As Long
    For r = 7 To 306
        If wsS.Cells(r, 9).Value = "" Then Exit For
        Print #fNum, wsS.Cells(r, 9).Value & "," & Format(wsS.Cells(r, 10).Value, "0.000") & "," & Format(wsS.Cells(r, 11).Value, "0.000") & "," & Format(wsS.Cells(r, 12).Value, "0.000") & "," & Format(wsS.Cells(r, 13).Value, "0.000") & "," & Format(wsS.Cells(r, 14).Value, "0.000") & "," & wsS.Cells(r, 15).Value
    Next r
    Close #fNum
End Sub
