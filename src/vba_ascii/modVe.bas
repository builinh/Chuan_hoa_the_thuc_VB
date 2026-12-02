Attribute VB_Name = "modVe"
'==============================================================================
' Cac ham dinh dang dung chung: doan van, phong chu, duong ke, do do rong chu.
'==============================================================================
Option Explicit

Private m_WR() As Integer
Private m_WB() As Integer

' Dinh dang phong cho mot vung; bold/italic: -1 giu nguyen, 0 tat, 1 bat
Public Sub FmtFont(ByVal r As Range, ByVal size As Single, Optional ByVal bold As Long = -1, _
                   Optional ByVal italic As Long = -1, Optional ByVal underline As Long = -1)
    With r.Font
        .Name = FONT_VB
        If size > 0 Then .size = size
        If bold >= 0 Then .bold = (bold = 1)
        If italic >= 0 Then .italic = (italic = 1)
        If underline = 0 Then .underline = wdUnderlineNone
    End With
End Sub

' Dinh dang doan: can le, lui dau dong, khoang cach (pt), gian dong don
Public Sub FmtPara(ByVal p As Paragraph, ByVal align As WdParagraphAlignment, _
                   Optional ByVal before As Single = 0, Optional ByVal after As Single = 0, _
                   Optional ByVal firstIndent As Single = 0)
    With p.Format
        .Alignment = align
        .LeftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = firstIndent
        .SpaceBefore = before
        .SpaceAfter = after
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineSpacingRule = wdLineSpaceSingle
    End With
End Sub

' Vung chu cua doan (khong gom dau doan / dau cuoi o)
Public Function ParaTextRange(ByVal p As Paragraph) As Range
    Dim r As Range
    Set r = p.Range.Duplicate
    Do While r.End > r.Start
        Select Case AscW(Right$(r.text, 1))
            Case 13, 7
                r.MoveEnd wdCharacter, -1
            Case Else
                Exit Do
        End Select
    Loop
    Set ParaTextRange = r
End Function

Public Function ParaText(ByVal p As Paragraph) As String
    ParaText = CleanText(ParaTextRange(p).text)
End Function

' Chu cua doan, giu nguyen cac khoang trang ben trong (de so khop chinh xac)
Public Function ParaTextRaw(ByVal p As Paragraph) As String
    Dim s As String
    s = ParaTextRange(p).text
    s = Replace(s, Chr$(11), " ")
    s = Replace(s, ChrW(160), " ")
    ParaTextRaw = Trim$(s)
End Function

' Thay chu cua doan, giu dau doan
Public Sub SetParaText(ByVal p As Paragraph, ByVal txt As String)
    Dim r As Range
    Set r = ParaTextRange(p)
    If r.text <> txt Then r.text = txt
End Sub

Public Function IsEmptyPara(ByVal p As Paragraph) As Boolean
    IsEmptyPara = (Len(ParaText(p)) = 0) And (p.Range.InlineShapes.Count = 0)
End Function

' Doan rong co duong ke duoi (duong ke do add-in tao)
Public Function IsLinePara(ByVal p As Paragraph) As Boolean
    On Error Resume Next
    If Not IsEmptyPara(p) Then Exit Function
    IsLinePara = (p.Format.Borders(wdBorderBottom).LineStyle <> wdLineStyleNone)
End Function

Public Sub ClearBorders(ByVal p As Paragraph)
    On Error Resume Next
    ' Dung ParagraphFormat.Borders: voi doan cuoi trong o, Paragraph.Borders la vien o
    p.Format.Borders(wdBorderTop).LineStyle = wdLineStyleNone
    p.Format.Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    p.Format.Borders(wdBorderLeft).LineStyle = wdLineStyleNone
    p.Format.Borders(wdBorderRight).LineStyle = wdLineStyleNone
End Sub

' So dong hien thi cua doan
Public Function SoDong(ByVal p As Paragraph) As Long
    On Error Resume Next
    SoDong = ParaTextRange(p).ComputeStatistics(wdStatisticLines)
    If SoDong < 1 Then SoDong = 1
End Function

' Do rong ky tu (1/1000 em) cua Times New Roman, ma ASCII 32-126 (do tren Liberation Serif, tuong thich metric)
Private Sub NapDoRong()
    Dim a As Variant, i As Long, s As String
    If m_WR(0) <> 0 Then Exit Sub
    s = ""
    s = s & "250,333,408,500,500,833,778,180,333,333,500,564,250,333,250,278,500,500,500,500,500,500,"
    s = s & "500,500,500,500,278,278,564,564,564,444,921,722,667,667,722,611,556,722,722,333,389,722,"
    s = s & "611,889,722,722,556,722,667,556,611,722,722,944,722,722,611,333,278,333,469,500,333,444,"
    s = s & "500,444,500,444,333,500,500,278,278,500,278,778,500,500,500,500,333,389,278,500,500,722,"
    s = s & "500,500,444,480,200,480,541"
    a = Split(s, ",")
    For i = 0 To UBound(a)
        m_WR(i) = CInt(a(i))
    Next i
    s = ""
    s = s & "250,333,555,500,500,1000,833,278,333,333,500,570,250,333,250,278,500,500,500,500,500,500,"
    s = s & "500,500,500,500,333,333,570,570,570,500,930,722,667,722,722,667,611,778,778,389,500,778,"
    s = s & "667,944,722,778,611,778,722,556,667,722,722,1000,722,722,667,333,278,333,581,500,333,500,"
    s = s & "556,444,556,444,333,500,556,278,333,556,278,833,556,500,556,556,444,389,333,556,500,722,"
    s = s & "500,500,444,394,220,394,520"
    a = Split(s, ",")
    For i = 0 To UBound(a)
        m_WB(i) = CInt(a(i))
    Next i
End Sub

' Uoc luong do rong (pt) dong chu Times New Roman theo bang do rong that
Public Function UocLuongDoRong(ByVal s As String, ByVal size As Single, ByVal bold As Boolean) As Single
    Dim i As Long, c As Long, f As String, tong As Long
    Static ok As Boolean
    If Not ok Then
        ReDim m_WR(0 To 94)
        ReDim m_WB(0 To 94)
        NapDoRong
        ok = True
    End If
    f = Fold(s, True)
    For i = 1 To Len(f)
        c = AscW(Mid$(f, i, 1))
        If c < 32 Or c > 126 Then c = 109 ' ky tu la: lay do rong chu m
        If bold Then tong = tong + m_WB(c - 32) Else tong = tong + m_WR(c - 32)
    Next i
    UocLuongDoRong = tong * size / 1000
End Function

' Do do rong that (pt) cua doan mot dong; dung uoc luong neu khong do duoc
Public Function DoRongChu(ByVal p As Paragraph) As Single
    Dim r As Range, x1 As Single, x2 As Single, y1 As Single, y2 As Single, lastC As Range
    Dim est As Single
    Set r = ParaTextRange(p)
    est = UocLuongDoRong(r.text, r.Characters(1).Font.size, (r.Characters(1).Font.bold = True))
    DoRongChu = est
    If Len(r.text) = 0 Then Exit Function
    On Error GoTo Het
    x1 = r.Characters(1).Information(wdHorizontalPositionRelativeToPage)
    y1 = r.Characters(1).Information(wdVerticalPositionRelativeToPage)
    Set lastC = r.Characters(r.Characters.Count)
    x2 = lastC.Information(wdHorizontalPositionRelativeToPage)
    y2 = lastC.Information(wdVerticalPositionRelativeToPage)
    If x1 < 0 Or x2 < 0 Or y1 <> y2 Then Exit Function
    x2 = x2 + UocLuongDoRong(lastC.text, lastC.Font.size, (lastC.Font.bold = True))
    ' Vi tri do duoc trong o bang doi khi sai (tai lieu an): chi tin khi gan voi uoc luong
    If x2 - x1 > 5 And Abs((x2 - x1) - est) <= est * 0.1 Then DoRongChu = x2 - x1
Het:
End Function

' Chieu rong vung chu cua o bang chua doan (hoac vung soan thao neu khong trong bang)
Public Function DoRongVung(ByVal p As Paragraph) As Single
    Dim c As Cell, ps As PageSetup
    On Error Resume Next
    If p.Range.Information(wdWithInTable) Then
        Set c = p.Range.Cells(1)
        DoRongVung = c.Width - c.LeftPadding - c.RightPadding
        If DoRongVung > 0 And DoRongVung < 2000 Then Exit Function
        DoRongVung = c.Width - 10.8
        Exit Function
    End If
    Set ps = p.Range.Sections(1).PageSetup
    DoRongVung = ps.PageWidth - ps.LeftMargin - ps.RightMargin
End Function

'------------------------------------------------------------------------------
' Chen (hoac dung lai) doan rong ngay sau p lam duong ke ngang dai lenPt, can giua
'------------------------------------------------------------------------------
Public Function ChenDuongKe(ByVal p As Paragraph, ByVal lenPt As Single) As Paragraph
    Dim np As Paragraph, areaW As Single, side As Single, sameCell As Boolean, r As Range
    areaW = DoRongVung(p)
    Set np = p.Next
    If Not np Is Nothing Then
        sameCell = CungVung(p, np)
        ' dung lai doan rong lien sau (thuong la cho neo duong ke cu)
        If Not (sameCell And IsEmptyPara(np)) Then Set np = Nothing
    End If
    If np Is Nothing Then
        ClearBorders p
        ' Chen dau doan ngay sau phan chu (InsertParagraphAfter loi 5904 voi doan cuoi trong o bang)
        Set r = ParaTextRange(p)
        r.Collapse wdCollapseEnd
        r.InsertAfter vbCr
        ' p.Next co the la Nothing khi p la doan cuoi van ban: lay doan bat dau ngay sau dau doan vua chen
        Set np = r.Document.Range(r.End, r.End).Paragraphs(1)
    End If
    ClearBorders np
    If lenPt > areaW Then lenPt = areaW
    side = (areaW - lenPt) / 2
    If side < 0 Then side = 0
    With np.Range.Font
        .Name = FONT_VB
        .size = 2
        .bold = False
        .italic = False
    End With
    With np.Format
        .Alignment = wdAlignParagraphCenter
        .FirstLineIndent = 0
        .LeftIndent = side
        .RightIndent = side
        .SpaceBefore = 0
        .SpaceAfter = 0
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 3
        .KeepWithNext = True
    End With
    With np.Format.Borders(wdBorderBottom)
        .LineStyle = wdLineStyleSingle
        .LineWidth = wdLineWidth075pt
        .Color = wdColorAutomatic
    End With
    np.Format.Borders.DistanceFromBottom = 0
    ' Doan ke la doan cuoi trong o bang: them mot doan rat thap phia sau de duong ke
    ' khong bi Word hieu thanh vien duoi cua o (ke ngang het bang)
    If np.Range.Information(wdWithInTable) Then
        If np.Range.End >= np.Range.Cells(1).Range.End Then
            Set r = ParaTextRange(np)
            r.Collapse wdCollapseEnd
            r.InsertAfter vbCr
            With r.Document.Range(r.End, r.End).Paragraphs(1)
                .Format.Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                .Format.LeftIndent = 0
                .Format.RightIndent = 0
                .Format.LineSpacingRule = wdLineSpaceExactly
                .Format.LineSpacing = 1
                .Range.Font.size = 1
            End With
        End If
    End If
    Set ChenDuongKe = np
End Function

' Hai doan co cung o bang (hoac cung nam ngoai bang) hay khong
Public Function CungVung(ByVal a As Paragraph, ByVal b As Paragraph) As Boolean
    Dim ia As Boolean, ib As Boolean
    On Error GoTo Khac
    ia = a.Range.Information(wdWithInTable)
    ib = b.Range.Information(wdWithInTable)
    If ia <> ib Then Exit Function
    If Not ia Then
        CungVung = True
        Exit Function
    End If
    CungVung = (a.Range.Cells(1).Range.Start = b.Range.Cells(1).Range.Start)
    Exit Function
Khac:
    CungVung = False
End Function

'------------------------------------------------------------------------------
' Xoa cac duong ke ve (shape) neo trong vung rng
'------------------------------------------------------------------------------
Public Function XoaDuongKeVe(ByVal doc As Document, ByVal rng As Range) As Long
    Dim i As Long, s As Shape, a As Long
    On Error Resume Next
    For i = doc.Shapes.Count To 1 Step -1
        Set s = doc.Shapes(i)
        a = -1
        a = s.Anchor.Start
        If a >= rng.Start And a <= rng.End Then
            If LaDuongKe(s) Then
                s.Delete
                XoaDuongKeVe = XoaDuongKeVe + 1
            End If
        End If
    Next i
End Function

Private Function LaDuongKe(ByVal s As Shape) As Boolean
    On Error Resume Next
    If s.Type = 9 Then   ' msoLine LaDuongKe = True: Exit Function
    If s.Connector Then LaDuongKe = True: Exit Function
    If s.Type = 1 Then   ' msoAutoShape
        If s.Height <= 3 And s.Width > 10 Then LaDuongKe = True
    End If
End Function

Public Function LaFontKyHieu(ByVal n As String) As Boolean
    Dim f As String
    f = LCase$(n)
    LaFontKyHieu = (f = "symbol" Or Left$(f, 9) = "wingdings" Or Left$(f, 8) = "webdings" _
        Or f = "marlett" Or Left$(f, 13) = "segoe ui symb" Or Left$(f, 11) = "segoe ui em")
End Function

'------------------------------------------------------------------------------
' Dat phong Times New Roman cho ca vung, bo qua phong ky hieu. Tra ve so doan da sua.
'------------------------------------------------------------------------------
Public Function DatPhongVung(ByVal rng As Range) As Long
    Dim p As Paragraph, n As String, w As Range
    For Each p In rng.Paragraphs
        n = p.Range.Font.Name
        If n <> FONT_VB Then
            If Len(n) > 0 And Not LaFontKyHieu(n) Then
                p.Range.Font.Name = FONT_VB
                DatPhongVung = DatPhongVung + 1
            ElseIf Len(n) = 0 Then
                For Each w In p.Range.Words
                    n = w.Font.Name
                    If n <> FONT_VB And Len(n) > 0 And Not LaFontKyHieu(n) Then w.Font.Name = FONT_VB
                Next w
                DatPhongVung = DatPhongVung + 1
            End If
        End If
    Next p
End Function

'------------------------------------------------------------------------------
' So trang: giua le tren, tu trang 2 (trang dau khong hien)
'------------------------------------------------------------------------------
Public Function DatSoTrang(ByVal doc As Document, ByRef ghiChu As String) As Boolean
    Dim sec As Section, h As HeaderFooter, f As HeaderFooter, t As String, r As Range
    Set sec = doc.Sections(1)
    sec.PageSetup.DifferentFirstPageHeaderFooter = True
    ' Trang dau: bo so trang neu co
    Set h = sec.Headers(wdHeaderFooterFirstPage)
    If CoTruongPage(h.Range) And LaChiSoTrang(h.Range) Then h.Range.text = ""
    Set f = sec.Footers(wdHeaderFooterFirstPage)
    If CoTruongPage(f.Range) And LaChiSoTrang(f.Range) Then f.Range.text = ""
    ' Chan trang cac trang sau: bo so trang (ND 30 dat so trang o giua le tren)
    Set f = sec.Footers(wdHeaderFooterPrimary)
    If CoTruongPage(f.Range) And LaChiSoTrang(f.Range) Then f.Range.text = ""
    Set h = sec.Headers(wdHeaderFooterPrimary)
    t = CleanText(h.Range.text)
    If Len(t) > 0 And Not (CoTruongPage(h.Range) And LaChiSoTrang(h.Range)) Then
        ghiChu = U("\u0110\u1EA7u trang \u0111ang c\u00F3 n\u1ED9i dung kh\u00E1c, ch\u01B0a ch\u00E8n s\u1ED1 trang.")
        Exit Function
    End If
    h.Range.text = ""
    Set r = h.Range
    r.Collapse wdCollapseStart
    h.Range.Fields.Add r, wdFieldPage, "", False
    With h.Range
        .Font.Name = FONT_VB
        .Font.size = 14
        .Font.bold = False
        .Font.italic = False
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With
    DatSoTrang = True
End Function

Private Function CoTruongPage(ByVal r As Range) As Boolean
    Dim fl As Field
    For Each fl In r.Fields
        If fl.Type = wdFieldPage Or fl.Type = wdFieldNumPages Then CoTruongPage = True
    Next fl
End Function

' Vung chi co so trang (chu so, "Trang", "/", khoang trang)
Private Function LaChiSoTrang(ByVal r As Range) As Boolean
    Dim t As String, i As Long, c As String
    t = Fold(CleanText(r.text))
    t = Replace(t, "TRANG", "")
    For i = 1 To Len(t)
        c = Mid$(t, i, 1)
        If Not (c Like "[0-9]" Or c = " " Or c = "/" Or c = "-") Then Exit Function
    Next i
    LaChiSoTrang = True
End Function
