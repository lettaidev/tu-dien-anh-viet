Attribute VB_Name = "TuDienAnhViet"
'=====================================================================
' TU DIEN ANH - VIET OFFLINE CHO MICROSOFT WORD  (phien ban 3)
' Tra tu / dich theo tu dien (khong dung AI, khong can Internet).
'
' Can 2 file trong cung thu muc:
'   anh-viet.tsv        - tu dien goc (nghia day du, dung de tra tu)
'   anh-viet-nghia.tsv  - nghia ngan theo tu loai (dung de dich), gom lop
'                         "nghia thong dung" cho ~17.000 tu / cum tu hay gap.
'                         Tao lai bang: python build_tudien.py anh-viet.jsonl
'                         anh-viet-nghia.tsv nghia-thong-dung.tsv
'   bo-sung.tsv         - (tuy chon) nghia uu tien do ban tu sua
'   mau-cau.tsv         - (tuy chon) mau cau: there are -> co, said that -> noi rang ...
'
' Cac macro dung duoc:
'   TraTu          - tra tu / cum tu dang chon (hoac tu tai con tro)
'   DichVanBan     - dich doan dang chon (hoac doan tai con tro) va chen
'                    ban dich ngay ben duoi tung doan (Ctrl+Z de hoan tac)
'   DichCaTaiLieu  - dich ca tai lieu ra tai lieu moi (song ngu)
'   XoaBanDich     - xoa moi ban dich da chen trong tai lieu
'   ChuThichTu     - gan comment nghia vao tu dang chon
'   BangTuVung     - lap bang tu vung cho vung chon / ca tai lieu
'   CaiDatPhimTat  - gan phim tat Ctrl+Alt+Shift + T / D / A / X / C / B
'   NapLaiTuDien   - nap lai cac file tu dien (sau khi sua file)
'   KiemTraDich    - chay bo cau kiem tra test-cau.tsv, ghi ket-qua-kiem-tra.txt
'
' Cach dich: tach tu -> ghep cum tu co trong tu dien -> dua ve dang goc
' (running -> run) -> doan tu loai theo tu dung canh (ca chuoi dong tu,
' ve song song) -> chon nghia thong dung theo tu loai -> dao cum danh tu
' theo trat tu tieng Viet -> giu ten rieng, dich cum viet hoa thong dung.
'=====================================================================
Option Explicit

'------------------------- CAU HINH ---------------------------------
Private Const DUONG_DAN_TU_DIEN As String = "D:\Users\Ngovietduc\Documents\tu-dien-anh-viet-raw\anh-viet.tsv"
Private Const TEN_FILE_NGHIA As String = "anh-viet-nghia.tsv"
Private Const TEN_FILE_BO_SUNG As String = "bo-sung.tsv"
Private Const TEN_FILE_MAU_CAU As String = "mau-cau.tsv"   ' (tuy chon) mau cau: there are -> co ...
Private Const HIEN_BAN_GOC As Boolean = True   ' DichCaTaiLieu: hien cau goc tren ban dich
' Cach hien ban dich khi chay DichVanBan:
'   1 = chen ngay duoi tung doan (mac dinh)
'   2 = hien trong hop thoai truoc, hoi co chen hay khong
Private Const CACH_HIEN_BAN_DICH As Long = 1
Private Const TEN_KIEU_BAN_DICH As String = "B\u1EA3n d\u1ECBch Anh-Vi\u1EC7t"   ' ten kieu doan ban dich
Private Const CUM_TOI_DA As Long = 5           ' so tu toi da cua 1 cum tu
Private Const TEN_FILE_KIEM_TRA As String = "test-cau.tsv"         ' bo cau kiem tra hoi quy
Private Const TEN_FILE_KET_QUA As String = "ket-qua-kiem-tra.txt"  ' ket qua kiem tra (UTF-8)
'--------------------------------------------------------------------

Private Const SEP As String = "\n"
Private Const HT_MASK As Long = &H1FFFFF       ' bang bam 2^21 o
Private Const MB_YESNO As Long = &H4
Private Const MB_ICONINFO As Long = &H40
Private Const MB_ICONWARN As Long = &H30
Private Const IDYES As Long = 6

' Nhom tu chuc nang (co dau cach 2 dau de tim nhanh)
Private Const DS_MAO As String = " a an the "
Private Const DS_DET_TRUOC As String = " some any each every no many much more most several few all both another other multiple various numerous "
Private Const DS_DET_SAU As String = " my your his her its our their this that these those "
Private Const DS_PREP As String = " in on at of for with by from to into through during before after over under about between without within including via across against than per since until upon onto toward towards "
Private Const DS_AUX As String = " am is are was were be been being has have had will would can could shall should may might must do does did "
Private Const DS_PRON As String = " i you he she it we they "
' Pho tu nhan manh di cung tinh tu trong cum danh tu (a very good product -> san pham rat tot)
Private Const DS_NHAN_MANH As String = " very really quite extremely highly too fairly pretty "
' Qua khu don bat quy tac khac dang goc (bo put cut set let hit cost read... trung dang goc)
Private Const DS_QK_BQT As String = " went gave took made said told bought brought thought found built sent spent left kept felt met paid sold" & _
    " began came became ran ate wrote drove spoke broke chose knew grew drew threw flew wore won lost held stood understood" & _
    " taught caught fought sat got forgot fell rose led fed heard meant lent shot slept swam sang rang drank hung hid bit" & _
    " laid stole froze woke shook struck swore tore dug fled forgave withdrew sought bent dealt saw "

#If VBA7 Then
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
#Else
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, ByVal lpCaption As Long, ByVal uType As Long) As Long
#End If

' Bang bam: khoa -> dinh nghia day du (mNghia) + nghia ngan theo tu loai (mGon)
Private mKhoa() As String
Private mNghia() As String
Private mGon() As String
Private mChinhXac() As Boolean
Private mDaNap As Boolean
Private mSoMuc As Long
Private mCoFileNghia As Boolean
Private mUuTien As Object
Private mBoNho As Object
Private mSo As Object
Private mDuongDan As String
' Che do im lang (chay kiem tra khong co nguoi): khong mo hop thoai nao
Private mIm As Boolean
Private mTomTatKT As String   ' tom tat theo nhom cua lan kiem tra gan nhat
' Mau cau (mau-cau.tsv): moi mau la mang o khop + mang dau ra; lop tu @TEN -> " tu tu "
Private mMauO() As Variant, mMauRa() As Variant, mSoMau As Long, mLop As Object

' Token cua doan dang xu ly
Private tBd() As Long, tKt() As Long, tLoai() As Long, tN As Long
' Don vi dich cua doan dang xu ly
Private uSep() As String, uSrc() As String, uLw() As String, uGl() As String
Private uTag() As String, uOut() As String, uKeep() As Boolean, uLoai() As Long, uN As Long
Private uTc() As Boolean   ' thuoc cum viet hoa da dich (Customer Support Agents)

'=====================================================================
'                         MACRO CONG KHAI
'=====================================================================

Public Sub TraTu()
    Dim r As Range, tu As String, khoa As String, def As String
    Dim nd As String, tuGoc As String
    If Not NapTuDien() Then Exit Sub
    Set r = LayVungTu()
    If r Is Nothing Then
        HopThoai VN("H\u00E3y b\u00F4i \u0111en m\u1ED9t t\u1EEB / c\u1EE5m t\u1EEB ti\u1EBFng Anh, ho\u1EB7c \u0111\u1EB7t con tr\u1ECF v\u00E0o m\u1ED9t t\u1EEB, r\u1ED3i ch\u1EA1y l\u1EA1i.")
        Exit Sub
    End If
    tu = LamSachTu(r.Text)
    If Len(tu) > 300 Then
        HopThoai VN("\u0110o\u1EA1n ch\u1ECDn qu\u00E1 d\u00E0i \u0111\u1EC3 tra. H\u00E3y d\u00F9ng macro DichVanBan \u0111\u1EC3 d\u1ECBch c\u1EA3 \u0111o\u1EA1n.")
        Exit Sub
    End If
    khoa = TimKhoa(tu)
    If Len(khoa) > 0 Then def = LayDinhNghia(khoa)
    If Len(def) = 0 Then
        nd = VN("Kh\u00F4ng c\u00F3 """) & tu & VN(""" trong t\u1EEB \u0111i\u1EC3n.")
        If mCoFileNghia Then
            nd = nd & vbCrLf & vbCrLf & VN("D\u1ECBch theo t\u1EEB \u0111i\u1EC3n:") & vbCrLf & DichCau(tu)
        End If
        HopThoai nd, MB_ICONWARN
        Exit Sub
    End If
    nd = TomTat(def, 1400)
    tuGoc = LayTuGoc(def, khoa)
    If LCase$(tuGoc) <> ChuanHoa(tu) Then
        nd = "(" & tu & VN(" \u2192 d\u1EA1ng g\u1ED1c: ") & tuGoc & ")" & vbCrLf & vbCrLf & nd
    End If
    nd = nd & vbCrLf & vbCrLf & VN("Xem b\u1EA3n \u0111\u1EA7y \u0111\u1EE7 (v\u00ED d\u1EE5, th\u00E0nh ng\u1EEF)?")
    If HopThoai(nd, MB_YESNO Or MB_ICONINFO) = IDYES Then XemDayDu def
End Sub

Public Sub DichVanBan()
    Dim nguon As Range
    If Not NapTuDien() Then Exit Sub
    If Not mCoFileNghia Then
        HopThoai VN("Thi\u1EBFu file ") & TEN_FILE_NGHIA & VN(" (ngh\u0129a ng\u1EAFn \u0111\u1EC3 d\u1ECBch). H\u00E3y \u0111\u1EB7t file n\u00E0y c\u00F9ng th\u01B0 m\u1EE5c v\u1EDBi anh-viet.tsv r\u1ED3i ch\u1EA1y NapLaiTuDien."), MB_ICONWARN
        Exit Sub
    End If
    ' Khong boi den: dich doan dang dat con tro
    If Selection.Start = Selection.End Then
        Set nguon = Selection.Paragraphs(1).Range
    Else
        Set nguon = Selection.Range
    End If
    If CACH_HIEN_BAN_DICH = 2 Then
        DichHopThoai nguon
    Else
        ChenBanDich nguon
    End If
End Sub

' Dich ca tai lieu ra tai lieu moi (song ngu)
Public Sub DichCaTaiLieu()
    Dim docKQ As Document, nguon As Range, p As Paragraph, r As Range
    Dim txt As String, dem As Long, tong As Long
    If Not NapTuDien() Then Exit Sub
    If Not mCoFileNghia Then
        HopThoai VN("Thi\u1EBFu file ") & TEN_FILE_NGHIA & VN(" (ngh\u0129a ng\u1EAFn \u0111\u1EC3 d\u1ECBch). H\u00E3y \u0111\u1EB7t file n\u00E0y c\u00F9ng th\u01B0 m\u1EE5c v\u1EDBi anh-viet.tsv r\u1ED3i ch\u1EA1y NapLaiTuDien."), MB_ICONWARN
        Exit Sub
    End If
    Set nguon = ActiveDocument.Content
    tong = nguon.Paragraphs.Count
    Application.ScreenUpdating = False
    Set docKQ = Documents.Add
    ThemDong docKQ, VN("B\u1EA3n d\u1ECBch theo t\u1EEB \u0111i\u1EC3n Anh - Vi\u1EC7t (d\u1ECBch m\u00E1y theo t\u1EEB, ch\u1EC9 \u0111\u1EC3 tham kh\u1EA3o)"), 10
    For Each p In nguon.Paragraphs
        Set r = p.Range.Duplicate
        txt = LamSachDoan(r.Text)
        If Len(Trim$(txt)) > 0 And Not LaDoanBanDich(p) Then
            If HIEN_BAN_GOC Then ThemDong docKQ, txt, 8
            ThemDong docKQ, DichCau(txt), 9
        End If
        dem = dem + 1
        If dem Mod 25 = 0 Then
            Application.StatusBar = VN("\u0110ang d\u1ECBch \u0111o\u1EA1n ") & dem & " / " & tong
            DoEvents
        End If
    Next
    docKQ.Saved = True
    Selection.HomeKey Unit:=6
    Application.ScreenUpdating = True
    Application.StatusBar = VN("\u0110\u00E3 d\u1ECBch xong ") & dem & VN(" \u0111o\u1EA1n.")
End Sub

' Xoa moi doan ban dich da chen (kieu "Ban dich Anh-Viet") trong tai lieu
Public Sub XoaBanDich()
    Dim doc As Object, st As Object, r As Object, dem As Long, gioiHan As Long
    Set doc = ActiveDocument
    On Error Resume Next
    Set st = doc.Styles(VN(TEN_KIEU_BAN_DICH))
    On Error GoTo 0
    If st Is Nothing Then
        HopThoai VN("T\u00E0i li\u1EC7u n\u00E0y ch\u01B0a c\u00F3 b\u1EA3n d\u1ECBch n\u00E0o \u0111\u01B0\u1EE3c ch\u00E8n.")
        Exit Sub
    End If
    BatDauHoanTac VN("X\u00F3a b\u1EA3n d\u1ECBch Anh-Vi\u1EC7t")
    Application.ScreenUpdating = False
    Set r = doc.Content
    With r.Find
        .ClearFormatting
        .Text = ""
        .Style = st
        .Format = True
        .Forward = True
        .Wrap = 0
    End With
    gioiHan = doc.Paragraphs.Count + 10
    Do While r.Find.Execute
        r.Delete
        dem = dem + 1
        If dem > gioiHan Then Exit Do
        r.Collapse 0
    Loop
    Application.ScreenUpdating = True
    KetThucHoanTac
    Application.StatusBar = VN("\u0110\u00E3 x\u00F3a ") & dem & VN(" kh\u1ED1i b\u1EA3n d\u1ECBch.")
End Sub

' Chen ban dich ngay duoi tung doan cua vung chon
Private Sub ChenBanDich(ByVal nguon As Object)
    Dim ps() As Object, n As Long, i As Long, p As Object, r As Object
    Dim txt As String, dich As String, st As Object
    n = 0
    ReDim ps(1 To nguon.Paragraphs.Count)
    For Each p In nguon.Paragraphs
        If Not LaDoanBanDich(p) Then
            n = n + 1
            Set ps(n) = p
        End If
    Next
    If n = 0 Then Exit Sub
    Set st = KieuBanDich(nguon.Document)
    BatDauHoanTac VN("D\u1ECBch Anh-Vi\u1EC7t")
    Application.ScreenUpdating = False
    ' Chen tu doan cuoi len doan dau de vi tri cac doan truoc khong bi xe dich
    For i = n To 1 Step -1
        Set r = ps(i).Range.Duplicate
        If r.Start < nguon.Start Then r.Start = nguon.Start
        If r.End > nguon.End Then r.End = nguon.End
        txt = LamSachDoan(r.Text)
        If Len(Trim$(txt)) > 0 Then
            dich = DichCau(txt)
            Set r = ps(i).Range.Duplicate
            r.MoveEnd 1, -1
            r.Collapse 0
            r.InsertAfter vbCr & dich
            r.MoveStart 1, 1
            On Error Resume Next
            r.ListFormat.RemoveNumbers
            r.Style = st
            On Error GoTo 0
        End If
        If i Mod 20 = 0 Then
            Application.StatusBar = VN("\u0110ang d\u1ECBch \u0111o\u1EA1n ") & (n - i + 1) & " / " & n
            DoEvents
        End If
    Next
    Application.ScreenUpdating = True
    KetThucHoanTac
    Application.StatusBar = VN("\u0110\u00E3 ch\u00E8n b\u1EA3n d\u1ECBch cho ") & n & VN(" \u0111o\u1EA1n. Nh\u1EA5n Ctrl+Z \u0111\u1EC3 ho\u00E0n t\u00E1c, ho\u1EB7c ch\u1EA1y XoaBanDich \u0111\u1EC3 x\u00F3a h\u1EBFt.")
End Sub

' Kieu doan van cho ban dich (tao 1 lan trong moi tai lieu)
Private Function KieuBanDich(ByVal doc As Object) As Object
    Dim st As Object, ten As String
    ten = VN(TEN_KIEU_BAN_DICH)
    On Error Resume Next
    Set st = doc.Styles(ten)
    On Error GoTo 0
    If st Is Nothing Then
        Set st = doc.Styles.Add(ten, 1)            ' 1 = kieu doan van
        On Error Resume Next
        st.BaseStyle = doc.Styles(-1).NameLocal    ' -1 = Normal
        st.Font.Italic = True
        st.Font.Color = RGB(31, 78, 121)
        st.ParagraphFormat.SpaceBefore = 0
        st.ParagraphFormat.SpaceAfter = 8
        On Error GoTo 0
    End If
    Set KieuBanDich = st
End Function

Private Function LaDoanBanDich(ByVal p As Object) As Boolean
    On Error Resume Next
    LaDoanBanDich = (p.Style.NameLocal = VN(TEN_KIEU_BAN_DICH))
End Function

' Gop cac thay doi thanh 1 buoc hoan tac (Word 2010 tro len)
Private Sub BatDauHoanTac(ByVal ten As String)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord ten
End Sub

Private Sub KetThucHoanTac()
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
End Sub

' Hien ban dich trong hop thoai; Yes = chen xuong duoi
Private Sub DichHopThoai(ByVal nguon As Object)
    Dim goc As String, dich As String, nd As String
    GomBanDich nguon, goc, dich
    If Len(dich) = 0 Then Exit Sub
    nd = dich
    If Len(nd) > 2500 Then nd = Left$(nd, 2500) & " ..."
    nd = nd & vbCrLf & vbCrLf & VN("Ch\u00E8n b\u1EA3n d\u1ECBch xu\u1ED1ng d\u01B0\u1EDBi \u0111o\u1EA1n \u0111\u00E3 ch\u1ECDn?")
    If HopThoai(nd, MB_YESNO Or MB_ICONINFO) = IDYES Then ChenBanDich nguon
End Sub

' Dich tung doan cua vung chon, tra ve ban goc va ban dich (moi doan 1 dong)
Private Sub GomBanDich(ByVal nguon As Object, ByRef goc As String, ByRef dich As String)
    Dim p As Object, r As Object, txt As String
    goc = "": dich = ""
    For Each p In nguon.Paragraphs
        If Not LaDoanBanDich(p) Then
            Set r = p.Range.Duplicate
            If r.Start < nguon.Start Then r.Start = nguon.Start
            If r.End > nguon.End Then r.End = nguon.End
            txt = LamSachDoan(r.Text)
            If Len(Trim$(txt)) > 0 Then
                If Len(goc) > 0 Then goc = goc & vbCrLf: dich = dich & vbCrLf
                goc = goc & txt
                dich = dich & DichCau(txt)
            End If
        End If
    Next
End Sub

Public Sub ChuThichTu()
    Dim r As Range, tu As String, khoa As String, def As String, nd As String
    If Not NapTuDien() Then Exit Sub
    Set r = LayVungTu()
    If r Is Nothing Then
        HopThoai VN("H\u00E3y b\u00F4i \u0111en m\u1ED9t t\u1EEB / c\u1EE5m t\u1EEB ti\u1EBFng Anh, ho\u1EB7c \u0111\u1EB7t con tr\u1ECF v\u00E0o m\u1ED9t t\u1EEB, r\u1ED3i ch\u1EA1y l\u1EA1i.")
        Exit Sub
    End If
    tu = LamSachTu(r.Text)
    khoa = TimKhoa(tu)
    If Len(khoa) = 0 Then
        nd = DichCau(tu)
        If nd = tu Then
            HopThoai VN("Kh\u00F4ng c\u00F3 """) & tu & VN(""" trong t\u1EEB \u0111i\u1EC3n."), MB_ICONWARN
            Exit Sub
        End If
        nd = VN("(d\u1ECBch t\u1EEBng t\u1EEB) ") & nd
    Else
        def = LayDinhNghia(khoa)
        nd = LayTuGoc(def, khoa)
        If Len(LayPhienAm(def)) > 0 Then nd = nd & "  " & LayPhienAm(def)
        nd = nd & vbCr & TomTatNgan(def, vbCr)
    End If
    ActiveDocument.Comments.Add Range:=r, Text:=nd
End Sub

Public Sub BangTuVung()
    Dim nguon As Range, txt As String, i As Long
    Dim daCo As Object, w As String, khoa As String, def As String
    Dim dong() As String, dem As Long, doc As Document, tbl As Table
    If Not NapTuDien() Then Exit Sub
    If Selection.Start <> Selection.End Then
        Set nguon = Selection.Range
    Else
        Set nguon = ActiveDocument.Content
    End If
    txt = nguon.Text
    TachToken txt
    Set daCo = CreateObject("Scripting.Dictionary")
    ReDim dong(0 To 64)
    dong(0) = VN("T\u1EEB") & vbTab & VN("Phi\u00EAn \u00E2m") & vbTab & VN("Ngh\u0129a")
    For i = 1 To tN
        w = ChuanHoa(Mid$(txt, tBd(i), tKt(i) - tBd(i)))
        If tLoai(i) = 1 And Len(w) > 1 And Not LaMaoTu(w) Then
            If Not mUuTien.Exists(w) Then
                khoa = TimKhoa(w)
                If Len(khoa) > 0 Then
                    If Not daCo.Exists(khoa) Then
                        daCo.Add khoa, True
                        def = LayDinhNghia(khoa)
                        dem = dem + 1
                        If dem > UBound(dong) Then ReDim Preserve dong(0 To dem * 2)
                        dong(dem) = BoTab(LayTuGoc(def, khoa)) & vbTab & BoTab(LayPhienAm(def)) & vbTab & BoTab(TomTatNgan(def, "; "))
                    End If
                End If
            End If
        End If
        If i Mod 500 = 0 Then
            Application.StatusBar = VN("\u0110ang l\u1EADp b\u1EA3ng t\u1EEB v\u1EF1ng... ") & i & " / " & tN
            DoEvents
        End If
    Next
    If dem = 0 Then
        HopThoai VN("Kh\u00F4ng t\u00ECm th\u1EA5y t\u1EEB n\u00E0o trong t\u1EEB \u0111i\u1EC3n."), MB_ICONWARN
        Exit Sub
    End If
    ReDim Preserve dong(0 To dem)
    Application.ScreenUpdating = False
    Set doc = Documents.Add
    doc.Content.Text = Join(dong, vbCr)
    Set tbl = doc.Content.ConvertToTable(Separator:=1, NumColumns:=3)
    On Error Resume Next
    tbl.Borders.Enable = True
    tbl.Range.Font.Size = 10
    tbl.Rows(1).Range.Font.Bold = True
    tbl.Rows(1).HeadingFormat = True
    tbl.Rows(1).Shading.BackgroundPatternColor = RGB(221, 235, 247)
    tbl.PreferredWidthType = 2
    tbl.PreferredWidth = 100
    tbl.Columns(1).PreferredWidthType = 2: tbl.Columns(1).PreferredWidth = 18
    tbl.Columns(2).PreferredWidthType = 2: tbl.Columns(2).PreferredWidth = 20
    tbl.Columns(3).PreferredWidthType = 2: tbl.Columns(3).PreferredWidth = 62
    On Error GoTo 0
    doc.Saved = True
    Application.ScreenUpdating = True
    Application.StatusBar = VN("B\u1EA3ng t\u1EEB v\u1EF1ng: ") & dem & VN(" t\u1EEB.")
End Sub

Public Sub CaiDatPhimTat()
    CustomizationContext = NormalTemplate
    KeyBindings.Add wdKeyCategoryMacro, "TuDienAnhViet.TraTu", BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyShift, wdKeyT)
    KeyBindings.Add wdKeyCategoryMacro, "TuDienAnhViet.DichVanBan", BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyShift, wdKeyD)
    KeyBindings.Add wdKeyCategoryMacro, "TuDienAnhViet.ChuThichTu", BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyShift, wdKeyC)
    KeyBindings.Add wdKeyCategoryMacro, "TuDienAnhViet.BangTuVung", BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyShift, wdKeyB)
    KeyBindings.Add wdKeyCategoryMacro, "TuDienAnhViet.DichCaTaiLieu", BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyShift, wdKeyA)
    KeyBindings.Add wdKeyCategoryMacro, "TuDienAnhViet.XoaBanDich", BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyShift, wdKeyX)
    NormalTemplate.Save
    HopThoai VN("\u0110\u00E3 g\u00E1n ph\u00EDm t\u1EAFt:") & vbCrLf & _
        "Ctrl+Alt+Shift+T : " & VN("Tra t\u1EEB") & vbCrLf & _
        "Ctrl+Alt+Shift+D : " & VN("D\u1ECBch \u0111o\u1EA1n \u0111ang ch\u1ECDn (ch\u00E8n b\u00EAn d\u01B0\u1EDBi)") & vbCrLf & _
        "Ctrl+Alt+Shift+A : " & VN("D\u1ECBch c\u1EA3 t\u00E0i li\u1EC7u ra t\u00E0i li\u1EC7u m\u1EDBi") & vbCrLf & _
        "Ctrl+Alt+Shift+X : " & VN("X\u00F3a c\u00E1c b\u1EA3n d\u1ECBch \u0111\u00E3 ch\u00E8n") & vbCrLf & _
        "Ctrl+Alt+Shift+C : " & VN("Ch\u00FA th\u00EDch ngh\u0129a (comment)") & vbCrLf & _
        "Ctrl+Alt+Shift+B : " & VN("B\u1EA3ng t\u1EEB v\u1EF1ng")
End Sub

Public Sub NapLaiTuDien()
    mDaNap = False
    Set mBoNho = Nothing
    Erase mKhoa: Erase mNghia: Erase mGon: Erase mChinhXac
    If NapTuDien() Then
        HopThoai VN("\u0110\u00E3 n\u1EA1p l\u1EA1i ") & Format$(mSoMuc, "#,##0") & VN(" m\u1EE5c t\u1EEB.")
    End If
End Sub

'=====================================================================
'                  HIEN BAN DICH DAY DU (TRA TU)
'=====================================================================

' Xem day du 1 muc tu trong hop thoai; muc qua dai thi hoi mo trong tai lieu moi
Private Sub XemDayDu(ByVal def As String)
    Dim nd As String
    nd = VanBanDayDu(def)
    If Len(nd) <= 3000 Then
        HopThoai nd
    Else
        nd = Left$(nd, 3000) & " ..." & vbCrLf & vbCrLf & VN("M\u1EE5c t\u1EEB n\u00E0y r\u1EA5t d\u00E0i. M\u1EDF b\u1EA3n \u0111\u1EA7y \u0111\u1EE7 trong t\u00E0i li\u1EC7u m\u1EDBi?")
        If HopThoai(nd, MB_YESNO Or MB_ICONINFO) = IDYES Then HienDayDu def
    End If
End Sub

' Noi dung day du cua 1 muc tu dang van ban thuong
Private Function VanBanDayDu(ByVal def As String) As String
    Dim ds() As String, i As Long, s As String, c As String, r As String, p As Long, trongTN As Boolean
    ds = Split(def, SEP)
    For i = 0 To UBound(ds)
        s = Trim$(ds(i))
        If Len(s) = 0 Then GoTo TiepTuc
        c = Left$(s, 1)
        Select Case c
        Case "@"
            trongTN = False
            If i = 0 Then
                r = r & Mid$(s, 2)
            ElseIf LaMucChuyenNganh(s) Then
                r = r & vbCrLf & vbCrLf & "[" & Mid$(s, 2) & "]"
            Else
                r = r & vbCrLf & vbCrLf & "----------" & vbCrLf & Mid$(s, 2)
            End If
        Case "*"
            trongTN = False
            r = r & vbCrLf & vbCrLf & ChrW$(9632) & " " & Trim$(Mid$(s, 2))
        Case "-"
            If trongTN Then
                r = r & vbCrLf & "        " & Trim$(Mid$(s, 2))
            Else
                r = r & vbCrLf & "  " & ChrW$(8226) & " " & Trim$(Mid$(s, 2))
            End If
        Case "="
            s = Mid$(s, 2)
            p = InStr(s, "+")
            If p > 0 Then s = Trim$(Left$(s, p - 1)) & "  " & ChrW$(8594) & "  " & Trim$(Mid$(s, p + 1))
            r = r & vbCrLf & "        " & ChrW$(9702) & " " & s
        Case "!"
            trongTN = True
            r = r & vbCrLf & "  " & ChrW$(9733) & " " & Trim$(Mid$(s, 2))
        Case Else
            r = r & vbCrLf & "  " & s
        End Select
TiepTuc:
    Next
    VanBanDayDu = r
End Function

'=====================================================================
'                       NAP TU DIEN
'=====================================================================

Private Function NapTuDien() As Boolean
    Dim duongDan As String, thuMuc As String, t As Single, st As Object
    Dim phan As String, du As String, ds() As String, i As Long, n As Long, dem As Long
    If mDaNap Then NapTuDien = True: Exit Function
    duongDan = mDuongDan
    If Len(duongDan) = 0 Then duongDan = DUONG_DAN_TU_DIEN
    If Not TonTaiFile(duongDan) Then
        duongDan = ChonFileTuDien()
        If Len(duongDan) = 0 Then Exit Function
    End If
    thuMuc = Left$(duongDan, InStrRev(duongDan, "\"))
    t = Timer
    Application.StatusBar = VN("\u0110ang n\u1EA1p t\u1EEB \u0111i\u1EC3n, vui l\u00F2ng \u0111\u1EE3i v\u00E0i gi\u00E2y...")
    DoEvents
    ReDim mKhoa(0 To HT_MASK)
    ReDim mNghia(0 To HT_MASK)
    ReDim mGon(0 To HT_MASK)
    ReDim mChinhXac(0 To HT_MASK)
    mSoMuc = 0
    On Error GoTo Loi
    ' 1. Tu dien goc: nghia day du
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile duongDan
    Do Until st.EOS
        phan = st.ReadText(1048576)
        ds = Split(du & phan, vbLf)
        n = UBound(ds)
        For i = 0 To n - 1
            XuLyDong ds(i)
        Next
        du = ds(n)
        dem = dem + 1
        If dem Mod 4 = 0 Then
            Application.StatusBar = VN("\u0110ang n\u1EA1p t\u1EEB \u0111i\u1EC3n... ") & Format$(mSoMuc, "#,##0") & VN(" m\u1EE5c")
            DoEvents
        End If
    Loop
    If Len(du) > 0 Then XuLyDong du
    st.Close
    ' 2. Nghia ngan theo tu loai (de dich)
    mCoFileNghia = NapFileNghia(thuMuc & TEN_FILE_NGHIA)
    ' 3. Bo sung cua nguoi dung + bang so dem
    NapBoSung thuMuc & TEN_FILE_BO_SUNG
    NapMauCau thuMuc & TEN_FILE_MAU_CAU
    TaoBangSo
    mDuongDan = duongDan
    Set mBoNho = CreateObject("Scripting.Dictionary")
    mDaNap = True
    NapTuDien = True
    Application.StatusBar = VN("\u0110\u00E3 n\u1EA1p ") & Format$(mSoMuc, "#,##0") & VN(" m\u1EE5c t\u1EEB trong ") & Format$(Timer - t, "0.0") & " s"
    Exit Function
Loi:
    Application.StatusBar = ""
    HopThoai VN("L\u1ED7i khi n\u1EA1p t\u1EEB \u0111i\u1EC3n: ") & Err.Description, MB_ICONWARN
    Erase mKhoa: Erase mNghia: Erase mGon: Erase mChinhXac
End Function

Private Function NapFileNghia(ByVal p As String) As Boolean
    Dim st As Object, phan As String, du As String, ds() As String
    Dim i As Long, n As Long, t As Long, h As Long, k As String
    If Not TonTaiFile(p) Then Exit Function
    Application.StatusBar = VN("\u0110ang n\u1EA1p ngh\u0129a ng\u1EAFn \u0111\u1EC3 d\u1ECBch...")
    DoEvents
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile p
    Do Until st.EOS
        phan = st.ReadText(1048576)
        ds = Split(du & phan, vbLf)
        n = UBound(ds)
        For i = 0 To n
            If i = n Then
                du = ds(n)
            Else
                t = InStr(1, ds(i), vbTab, vbBinaryCompare)
                If t > 1 Then
                    k = Left$(ds(i), t - 1)
                    If k <> "khoa" Then
                        h = TimHoacTao(k)
                        mGon(h) = Replace(Mid$(ds(i), t + 1), vbCr, "")
                    End If
                End If
            End If
        Next
    Loop
    If Len(du) > 0 Then
        t = InStr(1, du, vbTab, vbBinaryCompare)
        If t > 1 Then
            h = TimHoacTao(Left$(du, t - 1))
            mGon(h) = Replace(Mid$(du, t + 1), vbCr, "")
        End If
    End If
    st.Close
    NapFileNghia = True
End Function

Private Function TimHoacTao(ByRef k As String) As Long
    Dim h As Long
    h = BamKhoa(k)
    Do While LenB(mKhoa(h)) <> 0
        If mKhoa(h) = k Then TimHoacTao = h: Exit Function
        h = (h + 1) And HT_MASK
    Loop
    mKhoa(h) = k
    mSoMuc = mSoMuc + 1
    TimHoacTao = h
End Function

Private Sub NapBoSung(ByVal p As String)
    ' Moi dong: tu <TAB> nghia   hoac   tu <TAB> n:...|v:...|a:...
    Dim s As String, ds() As String, i As Long, t As Long, k As String, v As String
    Set mUuTien = CreateObject("Scripting.Dictionary")
    If Not TonTaiFile(p) Then Exit Sub
    s = DocFileUtf8(p)
    ds = Split(s, vbLf)
    For i = 0 To UBound(ds)
        t = InStr(1, ds(i), vbTab, vbBinaryCompare)
        If t > 1 And Left$(ds(i), 1) <> "#" Then
            k = LCase$(Trim$(Left$(ds(i), t - 1)))
            v = Trim$(Replace(Mid$(ds(i), t + 1), vbCr, ""))
            If Len(k) > 0 And Len(v) > 0 And k <> "word" Then
                If Not CoMaDau(v) Then v = "x:" & v
                mUuTien(k) = v
            End If
        End If
    Next
End Sub

' Mau cau: dong "@TEN<TAB>tu tu" = lop tu ; dong "o1 o2<TAB>ra1|ra2" = mau. Dong sai dinh dang bi bo qua.
Private Sub NapMauCau(ByVal p As String)
    Dim s As String, ds() As String, i As Long, k As Long, cot() As String, o() As String, ra() As String
    Set mLop = CreateObject("Scripting.Dictionary")
    mSoMau = 0
    If Not TonTaiFile(p) Then Exit Sub
    ds = Split(Replace(DocFileUtf8(p), ChrW$(&HFEFF), ""), vbLf)
    If UBound(ds) < 0 Then Exit Sub   ' file rong
    ReDim mMauO(1 To UBound(ds) + 1)
    ReDim mMauRa(1 To UBound(ds) + 1)
    For i = 0 To UBound(ds)
        s = Trim$(Replace(ds(i), vbCr, ""))
        If Len(s) = 0 Or Left$(s, 1) = "#" Then GoTo TiepTuc
        cot = Split(s, vbTab)
        If UBound(cot) <> 1 Then GoTo TiepTuc
        cot(0) = LCase$(GopKhoangTrang(Trim$(cot(0))))
        If Left$(cot(0), 1) = "@" And InStr(cot(0), " ") = 0 Then
            mLop(cot(0)) = " " & LCase$(GopKhoangTrang(Trim$(cot(1)))) & " "
        Else
            o = Split(cot(0), " ")
            ra = Split(Trim$(cot(1)), "|")
            For k = 0 To UBound(ra)
                ra(k) = Trim$(ra(k))
            Next
            If UBound(o) = UBound(ra) And MauHopLe(o) Then
                mSoMau = mSoMau + 1
                mMauO(mSoMau) = o
                mMauRa(mSoMau) = ra
            End If
        End If
TiepTuc:
    Next
End Sub

' Cac o cua 1 mau deu doc duoc: {TAG} dong ngoac, @TEN / tu khong rong
Private Function MauHopLe(ByRef o() As String) As Boolean
    Dim k As Long, oi As String
    For k = 0 To UBound(o)
        oi = o(k)
        If Left$(oi, 1) = "^" Then oi = Mid$(oi, 2)
        If Len(oi) = 0 Or oi = "@" Then Exit Function
        If Left$(oi, 1) = "{" Then
            If Len(oi) < 3 Or Right$(oi, 1) <> "}" Then Exit Function
        End If
    Next
    MauHopLe = True
End Function

' Chuoi co bat dau bang ma tu loai (n: / vt: / a: ...) hay khong
Private Function CoMaDau(ByVal v As String) As Boolean
    Dim p As Long
    p = InStr(v, ":")
    If p < 2 Or p > 3 Then Exit Function
    CoMaDau = (Left$(v, p - 1) = LCase$(Left$(v, p - 1))) And LaChu(Left$(v, 1))
End Function

Private Sub TaoBangSo()
    Set mSo = CreateObject("Scripting.Dictionary")
    mSo("hundred") = VN("tr\u0103m"): mSo("thousand") = VN("ngh\u00ECn"): mSo("million") = VN("tri\u1EC7u")
    mSo("billion") = VN("t\u1EF7"): mSo("trillion") = VN("ngh\u00ECn t\u1EF7")
    mSo("one") = VN("m\u1ED9t"): mSo("two") = "hai": mSo("three") = "ba": mSo("four") = VN("b\u1ED1n")
    mSo("five") = VN("n\u0103m"): mSo("six") = VN("s\u00E1u"): mSo("seven") = VN("b\u1EA3y"): mSo("eight") = VN("t\u00E1m")
    mSo("nine") = VN("ch\u00EDn"): mSo("ten") = VN("m\u01B0\u1EDDi")
    mSo("dozens") = VN("h\u00E0ng ch\u1EE5c"): mSo("hundreds") = VN("h\u00E0ng tr\u0103m")
    mSo("thousands") = VN("h\u00E0ng ngh\u00ECn"): mSo("millions") = VN("h\u00E0ng tri\u1EC7u")
End Sub

Private Sub XuLyDong(ByRef dong As String)
    Dim t As Long, goc As String, v As String
    t = InStr(1, dong, vbTab, vbBinaryCompare)
    If t < 2 Then Exit Sub
    goc = Trim$(Left$(dong, t - 1))
    If Len(goc) = 0 Then Exit Sub
    v = Mid$(dong, t + 1)
    If Right$(v, 1) = vbCr Then v = Left$(v, Len(v) - 1)
    If goc = "word" And v = "definition" Then Exit Sub
    ThemMuc goc, v
End Sub

Private Sub ThemMuc(ByRef goc As String, ByRef v As String)
    ' Khoa = chu thuong. Tu viet HOA toan bo (NASA, AND...) luu rieng voi tien to "^"
    ' de khong lan voi tu thuong (vd "AND" mach logic va "and").
    Dim k As String, h As Long, chinhXac As Boolean
    k = LCase$(goc)
    chinhXac = (StrComp(goc, k, vbBinaryCompare) = 0)
    If Len(goc) > 1 And Not chinhXac Then
        If StrComp(goc, UCase$(goc), vbBinaryCompare) = 0 Then k = "^" & k
    End If
    h = BamKhoa(k)
    Do While LenB(mKhoa(h)) <> 0
        If mKhoa(h) = k Then
            If chinhXac And Not mChinhXac(h) Then
                mNghia(h) = v & SEP & mNghia(h)
                mChinhXac(h) = True
            Else
                mNghia(h) = mNghia(h) & SEP & v
            End If
            Exit Sub
        End If
        h = (h + 1) And HT_MASK
    Loop
    mKhoa(h) = k
    mNghia(h) = v
    mChinhXac(h) = chinhXac
    mSoMuc = mSoMuc + 1
End Sub

Private Function DocFileUtf8(ByVal p As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile p
    DocFileUtf8 = st.ReadText(-1)
    st.Close
End Function

Private Function TonTaiFile(ByVal p As String) As Boolean
    On Error Resume Next
    TonTaiFile = CreateObject("Scripting.FileSystemObject").FileExists(p)
End Function

Private Function ChonFileTuDien() As String
    If mIm Then Exit Function   ' chay kiem tra tu dong: khong mo hop chon file
    HopThoai VN("Kh\u00F4ng th\u1EA5y file t\u1EEB \u0111i\u1EC3n t\u1EA1i:") & vbCrLf & DUONG_DAN_TU_DIEN & vbCrLf & vbCrLf & _
        VN("H\u00E3y ch\u1ECDn file anh-viet.tsv \u1EDF b\u01B0\u1EDBc ti\u1EBFp theo."), MB_ICONWARN
    With Application.FileDialog(3)
        .Title = "anh-viet.tsv"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "TSV", "*.tsv"
        If .Show = -1 Then ChonFileTuDien = .SelectedItems(1)
    End With
End Function

'=====================================================================
'                       BANG BAM (TRA CUU NHANH)
'=====================================================================

Private Function BamKhoa(ByRef k As String) As Long
    Dim b() As Byte, i As Long, h As Long
    If Len(k) = 0 Then Exit Function
    b = k
    h = 5381
    For i = 0 To UBound(b) - 1 Step 2
        h = (((h * 33) Xor (b(i) + CLng(b(i + 1)) * 256)) And HT_MASK)
    Next
    BamKhoa = h
End Function

Private Function ViTri(ByRef k As String) As Long
    Dim h As Long
    ViTri = -1
    If Len(k) = 0 Then Exit Function
    h = BamKhoa(k)
    Do While LenB(mKhoa(h)) <> 0
        If mKhoa(h) = k Then ViTri = h: Exit Function
        h = (h + 1) And HT_MASK
    Loop
End Function

Private Function CoTu(ByVal k As String) As Boolean
    CoTu = (ViTri(k) >= 0)
End Function

Private Function LayDinhNghia(ByVal k As String) As String
    Dim h As Long
    h = ViTri(k)
    If h >= 0 Then LayDinhNghia = mNghia(h)
End Function

'=====================================================================
'                  NGHIA NGAN THEO TU LOAI ("n:..|vt:..|a:..")
'  n danh tu, vt ngoai dong tu, vi noi dong tu, v dong tu, a tinh tu,
'  r pho tu, p gioi tu, c lien tu, d dai tu, i than tu, x khong ro,
'  z chuyen nganh, q dang qua khu bat quy tac
'  b:1 (bo-sung.tsv) dong tu bat loi: bi dong dung "bi" thay "duoc" (was cancelled -> bi huy)
'=====================================================================

Private Function GonCua(ByVal k As String) As String
    Dim h As Long
    h = ViTri(k)
    If h >= 0 Then GonCua = mGon(h)
End Function

' Lay nghia cua 1 ma trong chuoi nghia ngan ("" neu khong co)
Private Function GlCo(ByRef gl As String, ByVal ma As String) As String
    Dim p As Long, b As Long, e As Long
    If Len(gl) = 0 Then Exit Function
    p = InStr(1, "|" & gl, "|" & ma & ":", vbBinaryCompare)
    If p = 0 Then Exit Function
    b = p + Len(ma) + 1
    e = InStr(b, gl, "|", vbBinaryCompare)
    If e = 0 Then GlCo = Mid$(gl, b) Else GlCo = Mid$(gl, b, e - b)
End Function

' Co it nhat 1 ma trong danh sach "n,x,z"
Private Function CoMa(ByRef gl As String, ByVal dsMa As String) As Boolean
    Dim a() As String, i As Long
    If Len(gl) = 0 Then Exit Function
    a = Split(dsMa, ",")
    For i = 0 To UBound(a)
        If InStr(1, "|" & gl, "|" & a(i) & ":", vbBinaryCompare) > 0 Then CoMa = True: Exit Function
    Next
End Function

' Nghia dau tien theo thu tu uu tien "a,x,z"
Private Function GlTheo(ByRef gl As String, ByVal dsMa As String) As String
    Dim a() As String, i As Long, g As String
    a = Split(dsMa, ",")
    For i = 0 To UBound(a)
        g = GlCo(gl, a(i))
        If Len(g) > 0 Then GlTheo = g: Exit Function
    Next
End Function

Private Function GlDau(ByRef gl As String) As String
    GlDau = GlTheo(gl, "n,a,vt,vi,v,r,x,z,p,c,d,i,q")
End Function

Private Sub ThemMa(ByRef gl As String, ByVal ma As String, ByVal g As String)
    If Len(g) = 0 Then Exit Sub
    If Len(GlCo(gl, ma)) > 0 Then Exit Sub
    If Len(gl) > 0 Then gl = gl & "|"
    gl = gl & ma & ":" & g
End Sub

' Danh sach ma tu loai co trong chuoi (bo ma i, u va b = co dong tu bat loi), dang mang
Private Function CacMa(ByRef gl As String) As String()
    Dim a() As String, i As Long, p As Long, r() As String, n As Long, ma As String
    ReDim r(0 To 0)
    If Len(gl) = 0 Then CacMa = r: Exit Function
    a = Split(gl, "|")
    ReDim r(0 To UBound(a))
    n = 0
    For i = 0 To UBound(a)
        p = InStr(a(i), ":")
        If p > 1 Then
            ma = Left$(a(i), p - 1)
            If ma <> "i" And ma <> "u" And ma <> "b" Then
                r(n) = ma
                n = n + 1
            End If
        End If
    Next
    If n = 0 Then
        ReDim r(0 To 0)
    Else
        ReDim Preserve r(0 To n - 1)
    End If
    CacMa = r
End Function

' Ma tu loai dau tien (thong dung nhat) - bo qua i, u, b
Private Function MaDau(ByRef gl As String) As String
    Dim mc() As String
    mc = CacMa(gl)
    MaDau = mc(0)
End Function

' Ma tu loai -> nhan tu loai trong cau
Private Function NhanCuaMa(ByVal ma As String) As String
    Select Case ma
    Case "n", "x", "z": NhanCuaMa = "N"
    Case "a": NhanCuaMa = "A"
    Case "r": NhanCuaMa = "R"
    Case "p": NhanCuaMa = "P"
    Case "c": NhanCuaMa = "C"
    Case "d": NhanCuaMa = "D"
    Case "vt", "vi", "v", "q": NhanCuaMa = "V"
    Case Else: NhanCuaMa = ""
    End Select
End Function

' Moi ma trong chuoi deu thuoc danh sach dsMa
Private Function ChiCoMa(ByRef gl As String, ByVal dsMa As String) As Boolean
    Dim a() As String, i As Long, p As Long
    If Len(gl) = 0 Then Exit Function
    a = Split(gl, "|")
    For i = 0 To UBound(a)
        p = InStr(a(i), ":")
        If p > 1 Then
            If InStr(1, "," & dsMa & ",", "," & Left$(a(i), p - 1) & ",", vbBinaryCompare) = 0 Then Exit Function
        End If
    Next
    ChiCoMa = True
End Function

Private Function ChiCoZ(ByRef gl As String) As Boolean
    Dim a() As String, i As Long
    If Len(gl) = 0 Then ChiCoZ = True: Exit Function
    a = Split(gl, "|")
    For i = 0 To UBound(a)
        If Left$(a(i), 2) <> "z:" Then Exit Function
    Next
    ChiCoZ = True
End Function

' Nghia ngan cua 1 tu (co dua ve dang goc, uu tien bo-sung.tsv va nghia thong dung)
Private Function TraGl(ByVal w As String) As String
    Dim lw As String, d As String, lg As String, them As String, chiZ As Boolean
    Dim c() As String, kd() As String, n As Long, i As Long
    lw = ChuanHoa(w)
    If mBoNho.Exists(lw) Then TraGl = mBoNho(lw): Exit Function
    If mUuTien.Exists(lw) Then
        d = mUuTien(lw)
    Else
        d = GonCua(lw)
        If CoMa(d, "u") Then
            ' Da co nghia thong dung: them nghia dong tu ma dang bien doi che mat (arrested, works)
            ThemNghiaDongTuDangBienDoi lw, d
        Else
            chiZ = ChiCoZ(d)
            TaoUngVien lw, c, kd, n
            For i = 1 To n
                If mUuTien.Exists(c(i)) Then lg = mUuTien(c(i)) Else lg = GonCua(c(i))
                If Not ChiCoZ(lg) Then
                    them = ""
                    Select Case kd(i)
                    Case "v"
                        ThemMa them, "vt", GlCo(lg, "vt")
                        ThemMa them, "vi", GlCo(lg, "vi")
                        ThemMa them, "v", GlCo(lg, "v")
                    Case "s"
                        ThemMa them, "n", GlCo(lg, "n")
                        ThemMa them, "vt", GlCo(lg, "vt")
                        ThemMa them, "vi", GlCo(lg, "vi")
                        ThemMa them, "v", GlCo(lg, "v")
                    Case "a"
                        ThemMa them, "a", GlCo(lg, "a")
                    Case "r"
                        ThemMa them, "r", GlCo(lg, "r")
                        ThemMa them, "r", GlCo(lg, "a")
                    Case "n"
                        ThemMa them, "n", GlCo(lg, "n")
                    End Select
                    If Len(them) > 0 Then
                        ' Nghia thong dung cua tu goc uu tien hon nghia tu dien cua dang bien doi
                        If CoMa(lg, "u") Then them = them & "|u:1": d = ""
                        If chiZ Then d = ""
                        GopGl d, them
                        Exit For
                    End If
                End If
            Next
            If Len(d) = 0 Then d = GonCua("^" & lw)
        End If
    End If
    mBoNho(lw) = d
    TraGl = d
End Function

Private Sub GopGl(ByRef d As String, ByVal them As String)
    Dim a() As String, i As Long, p As Long
    a = Split(them, "|")
    For i = 0 To UBound(a)
        p = InStr(a(i), ":")
        If p > 1 Then ThemMa d, Left$(a(i), p - 1), Mid$(a(i), p + 1)
    Next
End Sub

' Dang bien doi co nghia thong dung nhung khong co nghia dong tu (truoc khi luu vao mBoNho):
'  -ed nghia a: bat dau "da/duoc/bi" (arrested a:bi bat) -> them q: nghia dong tu thong dung cua
'     tu goc (bat giu); tu goc khong co thi bo chu dau (da xoa -> xoa). "bi" -> them b:1
'  -ing/-ed chi co nghia danh tu (showing) -> them nghia dong tu cua tu goc chu yeu la dong tu
'  -s/-es/-ies chi co nghia danh tu (works n:tac pham) -> them nghia dong tu neu tu goc chu yeu
'     la dong tu (work -> lam viec; cost, store chu yeu la danh tu -> khong them)
Private Sub ThemNghiaDongTuDangBienDoi(ByVal lw As String, ByRef d As String)
    Dim c() As String, kd() As String, n As Long, i As Long, lg As String, dau As String
    Dim chu As String, gA As String, g As String
    If CoMa(d, "vt,vi,v,q") Then Exit Sub
    If KetThuc(lw, "ed") Then
        gA = GlCo(d, "a")
        chu = ChuBiDongDau(gA)
    End If
    If Len(chu) > 0 Then
        TaoUngVien lw, c, kd, n
        For i = 1 To n
            If kd(i) = "v" Then
                If mUuTien.Exists(c(i)) Then lg = mUuTien(c(i)) Else lg = GonCua(c(i))
                ' chi lay tu goc chu yeu la dong tu (rated: bo qua rat, rate la danh tu)
                dau = MaDau(lg)
                If CoMa(lg, "u") And (dau = "vt" Or dau = "v" Or dau = "vi") Then g = GlTheo(lg, "vt,v,vi")
                If Len(g) > 0 Then Exit For
            End If
        Next
        If Len(g) = 0 Then g = Mid$(gA, Len(chu) + 1)
        ThemMa d, "q", g
        If chu = VN("b\u1ECB ") Then ThemMa d, "b", "1"
        Exit Sub
    End If
    If Not ChiCoMa(d, "n,u") Then Exit Sub
    If KetThuc(lw, "ing") Or KetThuc(lw, "ed") Then
        dau = "*"
    ElseIf KetThuc(lw, "s") And Not KetThuc(lw, "ss") Then
        dau = "s"
    Else
        Exit Sub
    End If
    TaoUngVien lw, c, kd, n
    For i = 1 To n
        If dau = "*" Or kd(i) = dau Then
            If mUuTien.Exists(c(i)) Then lg = mUuTien(c(i)) Else lg = GonCua(c(i))
            g = MaDau(lg)
            If g = "vt" Or g = "vi" Or g = "v" Then
                ThemMa d, "vt", GlCo(lg, "vt")
                ThemMa d, "vi", GlCo(lg, "vi")
                ThemMa d, "v", GlCo(lg, "v")
                Exit Sub
            End If
        End If
    Next
End Sub

' Chu bi dong / qua khu o dau nghia (da, duoc, bi) kem dau cach; "" neu khong co
Private Function ChuBiDongDau(ByVal s As String) As String
    Dim a() As String, i As Long
    a = Split(VN("\u0111\u00E3 |\u0111\u01B0\u1EE3c |b\u1ECB "), "|")
    For i = 0 To UBound(a)
        If Left$(s, Len(a(i))) = a(i) And Len(s) > Len(a(i)) Then ChuBiDongDau = a(i): Exit Function
    Next
End Function

' Cac dang goc co the co. kd: n=so huu 's, s=so nhieu/ngoi 3, v=dong tu, a=so sanh, r=pho tu
Private Sub TaoUngVien(ByVal w As String, ByRef c() As String, ByRef kd() As String, ByRef n As Long)
    Dim b As String
    ReDim c(1 To 24)
    ReDim kd(1 To 24)
    n = 0
    If KetThuc(w, "'s") Then ThemUV c, kd, n, Left$(w, Len(w) - 2), "n"
    If KetThuc(w, "ies") Then ThemUV c, kd, n, Left$(w, Len(w) - 3) & "y", "s"
    If KetThuc(w, "s") And Not KetThuc(w, "ss") Then ThemUV c, kd, n, Left$(w, Len(w) - 1), "s"
    If KetThuc(w, "es") Then ThemUV c, kd, n, Left$(w, Len(w) - 2), "s"
    If KetThuc(w, "ied") Then ThemUV c, kd, n, Left$(w, Len(w) - 3) & "y", "v"
    If KetThuc(w, "ed") Then
        b = Left$(w, Len(w) - 2)
        ThemUV c, kd, n, b, "v"
        ThemUV c, kd, n, Left$(w, Len(w) - 1), "v"
        If NhanDoi(b) Then ThemUV c, kd, n, Left$(b, Len(b) - 1), "v"
    End If
    If KetThuc(w, "ing") Then
        b = Left$(w, Len(w) - 3)
        ThemUV c, kd, n, b, "v"
        ThemUV c, kd, n, b & "e", "v"
        If NhanDoi(b) Then ThemUV c, kd, n, Left$(b, Len(b) - 1), "v"
    End If
    If KetThuc(w, "ier") Then ThemUV c, kd, n, Left$(w, Len(w) - 3) & "y", "a"
    If KetThuc(w, "iest") Then ThemUV c, kd, n, Left$(w, Len(w) - 4) & "y", "a"
    If KetThuc(w, "er") Then
        ThemUV c, kd, n, Left$(w, Len(w) - 2), "a"
        ThemUV c, kd, n, Left$(w, Len(w) - 1), "a"
    End If
    If KetThuc(w, "est") Then
        ThemUV c, kd, n, Left$(w, Len(w) - 3), "a"
        ThemUV c, kd, n, Left$(w, Len(w) - 2), "a"
    End If
    If KetThuc(w, "ily") Then ThemUV c, kd, n, Left$(w, Len(w) - 3) & "y", "r"
    If KetThuc(w, "ly") Then ThemUV c, kd, n, Left$(w, Len(w) - 2), "r"
End Sub

Private Sub ThemUV(ByRef c() As String, ByRef kd() As String, ByRef n As Long, ByVal x As String, ByVal loai As String)
    If Len(x) < 2 Then Exit Sub
    If n >= UBound(c) Then Exit Sub
    n = n + 1
    c(n) = x
    kd(n) = loai
End Sub

' Tim khoa co dinh nghia day du cho 1 tu / cum tu (dung cho TraTu)
Private Function TimKhoa(ByVal tu As String) As String
    Dim lw As String, c() As String, kd() As String, n As Long, i As Long
    Dim sp As Long, dau As String, conLai As String
    lw = ChuanHoa(tu)
    If Len(LayDinhNghia(lw)) > 0 Then TimKhoa = lw: Exit Function
    sp = InStr(lw, " ")
    If sp > 0 Then
        dau = Left$(lw, sp - 1)
        conLai = Mid$(lw, sp)
        TaoUngVien dau, c, kd, n
        For i = 1 To n
            If Len(LayDinhNghia(c(i) & conLai)) > 0 Then TimKhoa = c(i) & conLai: Exit Function
        Next
    Else
        TaoUngVien lw, c, kd, n
        For i = 1 To n
            If Len(LayDinhNghia(c(i))) > 0 Then TimKhoa = c(i): Exit Function
        Next
    End If
    If Len(LayDinhNghia("^" & lw)) > 0 Then TimKhoa = "^" & lw
End Function

'=====================================================================
'                       DICH THEO TU DIEN
'=====================================================================

Private Function TrongDS(ByVal ds As String, ByVal w As String) As Boolean
    If Len(w) = 0 Or InStr(w, " ") > 0 Then Exit Function
    TrongDS = (InStr(1, ds, " " & w & " ", vbBinaryCompare) > 0)
End Function

Private Function LaTuChucNang(ByVal w As String) As Boolean
    LaTuChucNang = TrongDS(DS_MAO, w) Or TrongDS(DS_DET_TRUOC, w) Or TrongDS(DS_DET_SAU, w) Or _
                   TrongDS(DS_PREP, w) Or TrongDS(DS_AUX, w) Or TrongDS(DS_PRON, w)
End Function

' Chu cai (Latin + tieng Viet)
Private Function LaChuMoi(ByVal ch As String) As Boolean
    Dim a As Long
    If Len(ch) = 0 Then Exit Function
    a = AscW(ch) And &HFFFF&
    If (a >= 65 And a <= 90) Or (a >= 97 And a <= 122) Then
        LaChuMoi = True
    ElseIf a >= 192 And a <= 591 Then
        LaChuMoi = (a <> 215 And a <> 247)
    ElseIf (a >= 768 And a <= 879) Or (a >= 7680 And a <= 7935) Then
        LaChuMoi = True
    End If
End Function

Private Function LaSo(ByVal ch As String) As Boolean
    Dim a As Long
    If Len(ch) = 0 Then Exit Function
    a = AscW(ch)
    LaSo = (a >= 48 And a <= 57)
End Function

Private Function LaAscii(ByVal w As String) As Boolean
    Dim i As Long
    For i = 1 To Len(w)
        If (AscW(Mid$(w, i, 1)) And &HFFFF&) > 127 Then Exit Function
    Next
    LaAscii = True
End Function

Private Function CoHoaBenTrong(ByVal w As String) As Boolean
    Dim i As Long, a As Long
    For i = 2 To Len(w)
        a = AscW(Mid$(w, i, 1))
        If a >= 65 And a <= 90 Then CoHoaBenTrong = True: Exit Function
    Next
End Function

Private Function CoChuHoa(ByVal s As String) As Boolean
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch <> LCase$(ch) Then CoChuHoa = True: Exit Function
    Next
End Function

' Chi gom khoang trang (khong co dau cau)
Private Function LaKT(ByVal s As String) As Boolean
    s = Replace(Replace(s, vbTab, ""), ChrW$(160), "")
    LaKT = (Len(Trim$(s)) = 0)
End Function

' Bo khoang trang, ngoac, ngoac kep o cuoi chuoi
Private Function CatDuoi(ByVal s As String) As String
    Dim ch As String
    Do While Len(s) > 0
        ch = Right$(s, 1)
        Select Case ch
        Case " ", vbTab, """", "'", "(", "[", ChrW$(160), ChrW$(8220), ChrW$(8216)
            s = Left$(s, Len(s) - 1)
        Case Else
            Exit Do
        End Select
    Loop
    CatDuoi = s
End Function

' Don vi idx co dung dau cau khong (dua vao phan phan cach truoc no)
Private Function DauCauDV(ByVal idx As Long) As Boolean
    Dim s As String
    s = CatDuoi(uSep(idx))
    If Len(s) > 0 Then
        DauCauDV = (InStr(".!?:", Right$(s, 1)) > 0)
    Else
        DauCauDV = (idx = 1)
    End If
End Function

' Tach token: tLoai = 1 tu, 2 so
Private Sub TachToken(ByRef txt As String)
    Dim i As Long, L As Long, ch As String, st As Long, loai As Long
    L = Len(txt)
    tN = 0
    ReDim tBd(1 To 64): ReDim tKt(1 To 64): ReDim tLoai(1 To 64)
    i = 1
    Do While i <= L
        ch = Mid$(txt, i, 1)
        loai = 0
        If LaChuMoi(ch) Then
            loai = 1
            st = i
            i = i + 1
            Do While i <= L
                ch = Mid$(txt, i, 1)
                If LaChuMoi(ch) Then
                    i = i + 1
                ElseIf (ch = "'" Or ch = ChrW$(8217) Or ch = "-") And i < L Then
                    If LaChuMoi(Mid$(txt, i + 1, 1)) Then i = i + 2 Else Exit Do
                Else
                    Exit Do
                End If
            Loop
        ElseIf LaSo(ch) Then
            loai = 2
            st = i
            i = i + 1
            Do While i <= L
                ch = Mid$(txt, i, 1)
                If LaSo(ch) Then
                    i = i + 1
                ElseIf (ch = "," Or ch = ".") And i < L Then
                    If LaSo(Mid$(txt, i + 1, 1)) Then i = i + 2 Else Exit Do
                Else
                    Exit Do
                End If
            Loop
        Else
            i = i + 1
        End If
        If loai > 0 Then
            tN = tN + 1
            If tN > UBound(tBd) Then
                ReDim Preserve tBd(1 To tN * 2)
                ReDim Preserve tKt(1 To tN * 2)
                ReDim Preserve tLoai(1 To tN * 2)
            End If
            tBd(tN) = st: tKt(tN) = i: tLoai(tN) = loai
        End If
    Loop
End Sub

Private Sub ThemDV(ByVal sp As String, ByVal src As String, ByVal loai As Long)
    uN = uN + 1
    If uN > UBound(uSep) Then
        ReDim Preserve uSep(0 To uN * 2): ReDim Preserve uSrc(0 To uN * 2)
        ReDim Preserve uLw(0 To uN * 2): ReDim Preserve uGl(0 To uN * 2)
        ReDim Preserve uTag(0 To uN * 2): ReDim Preserve uOut(0 To uN * 2)
        ReDim Preserve uKeep(0 To uN * 2): ReDim Preserve uLoai(0 To uN * 2)
        ReDim Preserve uTc(0 To uN * 2)
    End If
    uSep(uN) = sp: uSrc(uN) = src: uLw(uN) = ChuanHoa(src): uLoai(uN) = loai
    uGl(uN) = "": uTag(uN) = "": uOut(uN) = "": uKeep(uN) = False: uTc(uN) = False
End Sub

' Dich 1 doan van
Private Function DichCau(ByVal txt As String) As String
    Dim pos As Long, i As Long, j As Long, n As Long, k As Long
    Dim src As String, khoa As String, gl As String, w As String, lw As String
    Dim ok As Boolean, dauCau As Boolean, tenRieng As Boolean, duoi As String
    Dim tc() As Long
    txt = MoRongVietTat(txt)
    TachToken txt
    If tN = 0 Then DichCau = txt: Exit Function
    uN = 0
    ' Mang bat dau tu 0: phan tu 0 de trong, de cac phep so sanh voi chi so 0
    ' (prv / nxt / bk = 0) khong gay loi "Subscript out of range" (VBA khong ngat som And/Or).
    ReDim uSep(0 To 64): ReDim uSrc(0 To 64): ReDim uLw(0 To 64): ReDim uGl(0 To 64)
    ReDim uTag(0 To 64): ReDim uOut(0 To 64): ReDim uKeep(0 To 64): ReDim uLoai(0 To 64)
    ReDim uTc(0 To 64)

    ' ---- 1. Don vi + ghep cum tu dai nhat
    pos = 1
    i = 1
    Do While i <= tN
        src = Mid$(txt, tBd(i), tKt(i) - tBd(i))
        ThemDV Mid$(txt, pos, tBd(i) - pos), src, tLoai(i)
        If tLoai(i) = 2 Then
            uKeep(uN) = True: uTag(uN) = "NUM": uOut(uN) = src
            pos = tKt(i): i = i + 1
        ElseIf mSo.Exists(uLw(uN)) Then
            uTag(uN) = "NUM": uOut(uN) = mSo(uLw(uN))
            pos = tKt(i): i = i + 1
        Else
            dauCau = DauCauDV(uN)
            k = 0
            For n = CUM_TOI_DA To 2 Step -1
                If i + n - 1 <= tN Then
                    ok = True
                    khoa = uLw(uN)
                    For j = i + 1 To i + n - 1
                        If tLoai(j) <> 1 Then ok = False: Exit For
                        If Mid$(txt, tKt(j - 1), tBd(j) - tKt(j - 1)) <> " " Then ok = False: Exit For
                        If LaHoa(Mid$(txt, tBd(j), 1)) Then ok = False: Exit For
                        khoa = khoa & " " & ChuanHoa(Mid$(txt, tBd(j), tKt(j) - tBd(j)))
                    Next
                    If ok And LaHoa(src) And Not dauCau Then ok = False
                    If ok Then
                        If mUuTien.Exists(khoa) Then gl = mUuTien(khoa) Else gl = GonCua(khoa)
                        ' Cum bat dau bang tu chuc nang (in stock, at least): chi ghep khi da duoc chon loc
                        If LaTuChucNang(uLw(uN)) And Not mUuTien.Exists(khoa) And Not CoMa(gl, "u") Then gl = ""
                        If Len(gl) > 0 Then k = n: Exit For
                    End If
                End If
            Next
            If k > 0 Then
                uSrc(uN) = Mid$(txt, tBd(i), tKt(i + k - 1) - tBd(i))
                uLw(uN) = khoa
                uGl(uN) = gl
                pos = tKt(i + k - 1)
                i = i + k
            Else
                pos = tKt(i)
                i = i + 1
            End If
        End If
    Loop
    duoi = Mid$(txt, pos)

    ' ---- 2a. Cum viet hoa (Customer Support Agents): dich neu moi tu deu la tu thong dung,
    '          nguoc lai la ten rieng (Ho Chi Minh City) -> giu nguyen ca cum
    ReDim tc(0 To uN)
    i = 1
    Do While i <= uN
        j = i
        Do While j <= uN
            If Not LaTuHoaCum(j) Then Exit Do
            If j > i And uSep(j) <> " " Then Exit Do
            j = j + 1
        Loop
        If j - i >= 2 Then
            ok = True
            For k = i To j - 1
                If Not mUuTien.Exists(uLw(k)) Then
                    If Not CoMa(TraGl(uSrc(k)), "u") Then ok = False: Exit For
                End If
            Next
            For k = i To j - 1
                If ok Then tc(k) = 1 Else tc(k) = 2
            Next
            i = j
        Else
            i = i + 1
        End If
    Loop

    ' ---- 2b. Tra nghia, nhan dien ten rieng
    For i = 1 To uN
        If uLoai(i) = 1 And Len(uGl(i)) = 0 And uTag(i) <> "NUM" Then
            w = uSrc(i): lw = uLw(i)
            If TrongDS(DS_MAO, lw) Then
                ' mao tu: bo o buoc chon nghia
            ElseIf Not LaAscii(w) Then
                uKeep(i) = True
            ElseIf lw <> "i" And CoHoaBenTrong(w) Then
                uKeep(i) = True
            ElseIf tc(i) = 2 Then
                uKeep(i) = True
            Else
                If tc(i) = 1 Then uTc(i) = True
                tenRieng = (tc(i) = 0) And LaHoa(w) And lw <> "i" And Not DauCauDV(i)
                If mUuTien.Exists(lw) And Not tenRieng Then
                    uGl(i) = mUuTien(lw)
                Else
                    gl = TraGl(w)
                    If tenRieng Then gl = LocChuHoa(gl)
                    If Len(gl) = 0 And tenRieng Then
                        uKeep(i) = True
                    Else
                        If Len(gl) = 0 And InStr(lw, "-") > 0 Then gl = DichGachNoi(w)
                        If Len(gl) = 0 Then uKeep(i) = True Else uGl(i) = gl
                    End If
                End If
            End If
        End If
    Next
    GopTenRieng

    ' ---- 3. Doan tu loai, 4. chon nghia, 5. dao cum danh tu, 6. ghep chuoi
    GanTuLoai
    ChonNghia
    DoiCauHoi duoi
    ApDungMauCau
    GiaiTroDongTuVaGioiTu
    DichCau = GhepKetQua() & duoi
End Function

' Mo rong dang viet tat truoc khi tach tu de cac quy tac tro dong tu ap dung duoc:
'   can't / cannot -> can not, don't -> do not, they're -> they are, it's -> it is.
' Nhan ca dau nhay thang (') va nhay cong (U+2019, Word tu doi khi go). Giu chu hoa dau
' (Don't -> Do not). 's so huu (company's, John's) va let's giu nguyen.
Private Function MoRongVietTat(ByVal s As String) As String
    Dim i As Long, L As Long, st As Long, ch As String, w As String, r As String, coNhay As Boolean
    If InStr(s, "'") = 0 And InStr(s, ChrW$(8217)) = 0 And InStr(1, s, "cannot", vbTextCompare) = 0 Then
        MoRongVietTat = s
        Exit Function
    End If
    L = Len(s)
    i = 1
    Do While i <= L
        ch = Mid$(s, i, 1)
        If LaChuMoi(ch) Then
            st = i
            coNhay = False
            i = i + 1
            Do While i <= L
                ch = Mid$(s, i, 1)
                If LaChuMoi(ch) Then
                    i = i + 1
                ElseIf (ch = "'" Or ch = ChrW$(8217)) And i < L Then
                    If LaChuMoi(Mid$(s, i + 1, 1)) Then coNhay = True: i = i + 2 Else Exit Do
                Else
                    Exit Do
                End If
            Loop
            w = Mid$(s, st, i - st)
            If coNhay Or LCase$(w) = "cannot" Then w = MoRongTu(w)
            r = r & w
        Else
            r = r & ch
            i = i + 1
        End If
    Loop
    MoRongVietTat = r
End Function

' Mo rong 1 tu viet tat; tu khong phai viet tat tra ve nguyen ban
Private Function MoRongTu(ByVal w As String) As String
    Dim lw As String, r As String
    lw = ChuanHoa(w)
    Select Case lw
    Case "can't", "cannot": r = "can not"
    Case "won't": r = "will not"
    Case "shan't": r = "shall not"
    Case "ain't": r = "is not"
    Case "it's", "that's", "there's", "here's", "what's", "who's", "where's", "he's", "she's"
        r = Left$(lw, Len(lw) - 2) & " is"
    Case Else
        If KetThuc(lw, "n't") Then
            r = Left$(lw, Len(lw) - 3) & " not"
        ElseIf KetThuc(lw, "'re") Then
            r = Left$(lw, Len(lw) - 3) & " are"
        ElseIf KetThuc(lw, "'ve") Then
            r = Left$(lw, Len(lw) - 3) & " have"
        ElseIf KetThuc(lw, "'ll") Then
            r = Left$(lw, Len(lw) - 3) & " will"
        ElseIf KetThuc(lw, "'m") Then
            r = Left$(lw, Len(lw) - 2) & " am"
        ElseIf KetThuc(lw, "'d") Then
            r = Left$(lw, Len(lw) - 2) & " would"
        Else
            MoRongTu = w
            Exit Function
        End If
    End Select
    If Len(w) > 1 And StrComp(w, UCase$(w), vbBinaryCompare) = 0 Then
        r = UCase$(r)          ' DON'T -> DO NOT
    ElseIf LaHoa(w) Then
        r = VietHoa(r)         ' Don't -> Do not
    End If
    MoRongTu = r
End Function

' Tu viet hoa chu dau, co the thuoc 1 cum viet hoa
Private Function LaTuHoaCum(ByVal j As Long) As Boolean
    If uLoai(j) <> 1 Or Len(uGl(j)) > 0 Or uTag(j) = "NUM" Then Exit Function
    If Not LaAscii(uSrc(j)) Then Exit Function
    If Not LaHoa(uSrc(j)) Or CoHoaBenTrong(uSrc(j)) Then Exit Function
    If LaTuChucNang(uLw(j)) Then Exit Function
    LaTuHoaCum = True
End Function

' Chi giu cac nghia co chu hoa (Vietnamese -> Viet Nam, English -> Anh)
Private Function LocChuHoa(ByVal gl As String) As String
    Dim a() As String, i As Long, p As Long, r As String
    If Len(gl) = 0 Then Exit Function
    a = Split(gl, "|")
    For i = 0 To UBound(a)
        p = InStr(a(i), ":")
        If p > 1 Then
            If CoChuHoa(Mid$(a(i), p + 1)) Then ThemMa r, Left$(a(i), p - 1), Mid$(a(i), p + 1)
        End If
    Next
    LocChuHoa = r
End Function

' Tu co gach noi khong co trong tu dien: third-party, fast-growing, flash-sale
Private Function DichGachNoi(ByVal w As String) As String
    Dim k2 As String, phan() As String, i As Long, g As String, r As String, gp() As String
    k2 = Replace(ChuanHoa(w), "-", " ")
    If mUuTien.Exists(k2) Then DichGachNoi = mUuTien(k2): Exit Function
    r = GonCua(k2)
    If Len(r) > 0 Then DichGachNoi = r: Exit Function
    phan = Split(w, "-")
    ReDim gp(0 To UBound(phan))
    For i = 0 To UBound(phan)
        gp(i) = TraGl(phan(i))
        If Len(gp(i)) = 0 Then Exit Function
    Next
    If UBound(phan) = 1 And KetThuc(LCase$(phan(1)), "ing") Then
        ' fast-growing -> "tang truong nhanh"
        g = GlTheo(gp(1), "vi,v,vt")
        If Len(g) = 0 Then g = GlDau(gp(1))
        r = GlTheo(gp(0), "r,a")
        If Len(r) = 0 Then r = GlDau(gp(0))
        DichGachNoi = "a:" & g & " " & r
    Else
        ' flash-sale -> danh tu ghep, dao trat tu
        r = ""
        For i = UBound(phan) To 0 Step -1
            g = GlCo(gp(i), "n")
            If Len(g) = 0 Then g = GlDau(gp(i))
            If Len(r) > 0 Then r = r & " "
            r = r & g
        Next
        DichGachNoi = "n:" & r
    End If
End Function


' Ghep cac ten rieng lien nhau: Ho Chi Minh City
Private Sub GopTenRieng()
    Dim i As Long, m As Long
    m = 1
    For i = 2 To uN
        If uKeep(i) And uKeep(m) And uLoai(i) = 1 And uLoai(m) = 1 And uSep(i) = " " And uTag(m) <> "NUM" Then
            uSrc(m) = uSrc(m) & " " & uSrc(i)
        Else
            m = m + 1
            If m <> i Then
                uSep(m) = uSep(i): uSrc(m) = uSrc(i): uLw(m) = uLw(i): uGl(m) = uGl(i)
                uTag(m) = uTag(i): uOut(m) = uOut(i): uKeep(m) = uKeep(i): uLoai(m) = uLoai(i)
                uTc(m) = uTc(i)
            End If
        End If
    Next
    If uN > 0 Then uN = m
End Sub

Private Sub GanTuLoai()
    Dim idx As Long, lw As String, g As String, t As String, sp As String
    Dim prv As Long, nxt As Long, bk As Long, j As Long, mc() As String
    Dim dongTu As Boolean, ngat As Boolean, coDauNgat As Boolean, goc As Boolean, ok As Boolean
    Dim song As String, chuoiDT As Boolean, doanTruoc As String
    For idx = 1 To uN
        sp = uSep(idx)
        If InStr(sp, ".") > 0 Or InStr(sp, "!") > 0 Or InStr(sp, "?") > 0 Or InStr(sp, ":") > 0 Then
            chuoiDT = False
            doanTruoc = ""
        End If
        If Len(uTag(idx)) > 0 Then GoTo TiepTuc
        lw = uLw(idx)
        If TrongDS(DS_MAO, lw) Then
            uTag(idx) = "ART"
        ElseIf TrongDS(DS_DET_SAU, lw) Or TrongDS(DS_DET_TRUOC, lw) Then
            uTag(idx) = "DET"
        ElseIf TrongDS(DS_PREP, lw) Then
            uTag(idx) = "P"
        ElseIf TrongDS(DS_AUX, lw) Then
            uTag(idx) = "AUX"
        ElseIf TrongDS(DS_PRON, lw) Then
            uTag(idx) = "PRON"
        ElseIf uKeep(idx) Then
            uTag(idx) = "N"
        Else
            g = uGl(idx)
            prv = 0: nxt = 0: bk = 0
            If idx > 1 Then
                If LaKT(sp) Then prv = idx - 1
            End If
            If idx < uN Then
                If LaKT(uSep(idx + 1)) Then nxt = idx + 1
            End If
            ' lui qua pho tu de tim "to" / tro dong tu
            j = idx - 1
            Do While j >= 1
                If uTag(j) <> "R" Then Exit Do
                If Not LaKT(uSep(j + 1)) Then Exit Do
                j = j - 1
            Loop
            If j >= 1 Then
                If LaKT(uSep(j + 1)) Then bk = j
            End If
            ' ve song song: "browse and search", "A, B and C"
            song = ""
            If prv > 0 And idx >= 3 Then
                If uLw(prv) = "and" Or uLw(prv) = "or" Then song = uTag(idx - 2)
            End If
            coDauNgat = (InStr(sp, ",") > 0 Or InStr(sp, ";") > 0 Or InStr(sp, ChrW$(8212)) > 0 Or InStr(sp, ChrW$(8211)) > 0)
            ngat = coDauNgat
            If prv > 0 Then
                If uLw(prv) = "and" Or uLw(prv) = "or" Then ngat = True
            End If
            goc = Not (KetThuc(lw, "ed") Or KetThuc(lw, "ing") Or (KetThuc(lw, "s") And Not KetThuc(lw, "ss")))
            dongTu = CoMa(g, "vt,vi,v,q")
            mc = CacMa(g)
            t = ""
            If UBound(mc) = 0 And Len(mc(0)) > 0 Then
                t = NhanCuaMa(mc(0))
            ElseIf KetThuc(lw, "ed") And LaDongTuGhep(g) And (Not CoTanNguSau(nxt) Or uTag(prv) = "V") Then
                ' -ed chi co nghia dong tu ghep (bi bat -> bat giu) ma khong co tan ngu theo sau
                ' (injured in, affected by, Founded in) hoac dung ngay sau dong tu: van la tinh tu
                t = "A"
            ElseIf KetThuc(lw, "ly") And CoMa(g, "r") Then
                t = "R"
            ElseIf bk > 0 And (uLw(bk) = "to" Or KetThuc(uLw(bk), " to")) And CoMa(g, "vt,vi,v") Then
                t = "V"
            ElseIf bk > 0 And (uTag(bk) = "AUX" Or uTag(bk) = "PRON") And dongTu Then
                t = "V"
            ElseIf bk > 0 And uTag(bk) = "AUX" And CoMa(g, "a") Then
                t = "A"
            End If
            ' chuoi dong tu: "need to browse ..., view ..., add ..., and track their orders"
            If Len(t) = 0 And chuoiDT And ngat And goc And CoMa(g, "vt,vi,v") And nxt > 0 Then
                If Not TrongDS(DS_PREP, uLw(nxt)) Then
                    ok = TrongDS(DS_MAO, uLw(nxt)) Or TrongDS(DS_DET_SAU, uLw(nxt)) Or TrongDS(DS_DET_TRUOC, uLw(nxt))
                    If Not ok Then ok = (NhanCuaMa(MaDau(uGl(nxt))) = "A")
                    If Not ok Then ok = (doanTruoc = "V")
                    If Not ok Then ok = (doanTruoc <> "N" And NhanCuaMa(MaDau(g)) = "V")
                    If ok Then t = "V"
                End If
            End If
            If Len(t) = 0 Then
                If song = "V" And dongTu Then
                    t = "V"
                ElseIf song = "A" And CoMa(g, "a") Then
                    t = "A"
                ElseIf song = "N" And CoMa(g, "n,x,z") Then
                    t = "N"
                ElseIf prv > 0 And TrongDS(" ART DET NUM A P ", uTag(prv)) Then
                    If CoMa(g, "a") And LaDanhTuSau(nxt) Then
                        t = "A"
                    ElseIf dongTu And (KetThuc(lw, "ed") Or CoMa(g, "q") Or Not CoMa(g, "n,x,z")) And LaDanhTuSau(nxt) Then
                        t = "A"
                    ElseIf CoMa(g, "n,x,z") Then
                        t = "N"
                    ElseIf CoMa(g, "a") Then
                        t = "A"
                    Else
                        t = "V"
                    End If
                ElseIf prv > 0 And (uTag(prv) = "N" Or uTag(prv) = "R") And nxt > 0 And dongTu And _
                       (KetThuc(lw, "s") Or KetThuc(lw, "ed") Or CoMa(g, "q")) And _
                       Not TrongDS(DS_AUX, uLw(nxt)) Then
                    ' (dung truoc tro dong tu la danh tu chinh: Energy drinks are ...)
                    t = "V"
                ElseIf prv = 0 And KetThuc(lw, "ed") And CoMa(g, "a") And LaDanhTuSau(nxt) Then
                    ' -ed dau cau truoc danh tu la tinh tu (Registered customers can ...)
                    t = "A"
                ElseIf (KetThuc(lw, "ing") Or KetThuc(lw, "ed") Or CoMa(g, "q")) And dongTu And _
                       Not (nxt = 0 And CoMa(g, "n")) Then
                    t = "V"
                ElseIf CoMa(g, "a") And nxt > 0 Then
                    If CoMa(uGl(nxt), "n") Then t = "A"
                End If
            End If
            If Len(t) = 0 Then
                ' mac dinh: tu loai thong dung nhat
                t = NhanCuaMa(MaDau(g))
                If Len(t) = 0 Then t = "X"
            End If
            ' cum tu ket thuc bang gioi tu (responsible for): khong ghep vao cum danh tu
            If InStr(lw, " ") > 0 And (t = "A" Or t = "N") Then
                If TrongDS(DS_PREP, Mid$(lw, InStrRev(lw, " ") + 1)) Then t = "X"
            End If
            ' cum viet hoa da dich (Customer Support Agents) la cum danh tu
            If uTc(idx) Then
                If CoMa(g, "n,x,z") Then
                    t = "N"
                ElseIf CoMa(g, "a") Then
                    t = "A"
                End If
            End If
            uTag(idx) = t
            ok = False
            If t = "V" And bk > 0 Then
                ok = (uLw(bk) = "to" Or KetThuc(uLw(bk), " to") Or uTag(bk) = "AUX" Or uTag(bk) = "PRON")
            End If
            If ok Then
                doanTruoc = "V"
                chuoiDT = True
            ElseIf coDauNgat And (t = "N" Or t = "A" Or t = "V") Then
                doanTruoc = t
            End If
        End If
TiepTuc:
    Next
End Sub

' Don vi tiep theo co the la danh tu (va khong phai gioi tu)
Private Function LaDanhTuSau(ByVal nxt As Long) As Boolean
    If nxt = 0 Then Exit Function
    If uTag(nxt) = "P" Then Exit Function
    If CoMa(uGl(nxt), "p") Then Exit Function
    LaDanhTuSau = CoMa(uGl(nxt), "n,z,x")
End Function

Private Sub ChonNghia()
    Dim idx As Long, j As Long, g As String, thuTu As String, v As String
    For idx = 1 To uN
        If uTag(idx) = "NUM" Then
            ' da co uOut
        ElseIf uTag(idx) = "ART" Then
            uOut(idx) = ""
        ElseIf uKeep(idx) Then
            uOut(idx) = uSrc(idx)
        Else
            g = uGl(idx)
            Select Case uTag(idx)
            Case "V"
                j = idx + 1
                Do While j <= uN
                    If uTag(j) <> "R" Or Not LaKT(uSep(j)) Then Exit Do
                    j = j + 1
                Loop
                thuTu = "vt,v,vi,q"
                If j > uN Then
                    thuTu = "vi,v,vt,q"
                ElseIf uTag(j) = "P" Or Not LaKT(uSep(j)) Then
                    thuTu = "vi,v,vt,q"
                End If
                ' Bi dong (were arrested, were opened and damaged): giu nghia tinh tu rieng "bi bat"
                ' (chi khi nghia dong tu do ThemNghiaDongTuDangBienDoi them; is used -> duoc su dung)
                If LaDongTuGhep(g) Then
                    If LaViTriBiDong(idx) Then thuTu = "a,q,vt,v,vi"
                End If
            Case "N": thuTu = "n,x,z"
            Case "A": thuTu = "a,x,z,q,vt,v,vi"
            Case "R": thuTu = "r,a,x"
            Case "P": thuTu = "p"
            Case "C": thuTu = "c"
            Case "D", "DET": thuTu = "d,a"
            Case "X": thuTu = "x,z"
            Case "AUX": thuTu = "v,vi,x"
            Case "PRON": thuTu = "d,x,n"
            Case Else: thuTu = "x"
            End Select
            uOut(idx) = GlTheo(g, thuTu)
            If Len(uOut(idx)) = 0 Then uOut(idx) = GlDau(g)
            If Len(uOut(idx)) = 0 Then uOut(idx) = uSrc(idx)
            If uTag(idx) = "V" Then
                ' Qua khu don chu dong: them "da" (announced -> da thong bao), tru nghia da co da/duoc/bi/dang
                If LaQuaKhuDon(idx) And Len(ChuBiDongDau(uOut(idx))) = 0 And _
                   Left$(uOut(idx), 5) <> VN("\u0111ang ") Then uOut(idx) = VN("\u0111\u00E3 ") & uOut(idx)
            End If
            If uTag(idx) = "A" Then ThemMucSoSanh idx
        End If
    Next
End Sub

' Don vi lien truoc idx, bo qua pho tu xen giua (was not arrested); 0 neu dau cau / sau dau cau
Private Function DonViTruoc(ByVal idx As Long) As Long
    Dim j As Long
    j = idx - 1
    Do While j >= 1
        If Not LaKT(uSep(j + 1)) Then Exit Function
        If uTag(j) <> "R" Then DonViTruoc = j: Exit Function
        j = j - 1
    Loop
End Function

' Dong tu o vi tri bi dong: ngay sau BE (were arrested), hoac sau and/or ma ve trai ngay sau BE
' (are dried and then crushed, is recycled or burned) -> ve phai cung bi dong
Private Function LaViTriBiDong(ByVal idx As Long) As Boolean
    Dim j As Long, k As Long
    j = DonViTruoc(idx)
    If j = 0 Then Exit Function
    If uLw(j) = "and" Or uLw(j) = "or" Then
        k = DonViTruoc(j)
        If k = 0 Then Exit Function
        If uTag(k) <> "V" And uTag(k) <> "A" Then Exit Function
        j = DonViTruoc(k)
        If j = 0 Then Exit Function
    End If
    LaViTriBiDong = TrongDS(" am is are was were be been being get gets got gotten getting become becomes became ", uLw(j))
End Function

' Nghia dong tu chi co do ThemNghiaDongTuDangBienDoi them vao (arrested: a:bi bat + q:bat giu),
' khong phai dong tu san co trong tu dien (used: v:su dung)
Private Function LaDongTuGhep(ByRef g As String) As Boolean
    If Not CoMa(g, "q") Or CoMa(g, "vt,vi,v") Then Exit Function
    LaDongTuGhep = (Len(ChuBiDongDau(GlCo(g, "a"))) > 0)
End Function

' Don vi nxt co the mo dau tan ngu: mao tu, dinh tu, so, dai tu, danh tu (arrested two men)
Private Function CoTanNguSau(ByVal nxt As Long) As Boolean
    If nxt = 0 Then Exit Function
    If uTag(nxt) = "NUM" Or uKeep(nxt) Then CoTanNguSau = True: Exit Function
    If TrongDS(DS_MAO, uLw(nxt)) Or TrongDS(DS_DET_SAU, uLw(nxt)) Or TrongDS(DS_DET_TRUOC, uLw(nxt)) Then CoTanNguSau = True: Exit Function
    If TrongDS(" i you he she it we they me him her us them myself yourself himself herself itself ourselves yourselves themselves ", uLw(nxt)) Then CoTanNguSau = True: Exit Function
    CoTanNguSau = LaDanhTuSau(nxt)
End Function

' Dong tu chia qua khu don: khong dung sau tro dong tu / to (has finished, to finished),
' la dang q, nam trong DS_QK_BQT, hoac -ed co tu goc la dong tu (need, feed khong tinh)
Private Function LaQuaKhuDon(ByVal idx As Long) As Boolean
    Dim j As Long, w As String, c() As String, kd() As String, n As Long, i As Long, lg As String
    j = DonViTruoc(idx)
    If j > 0 Then
        If uTag(j) = "AUX" Or uLw(j) = "to" Or KetThuc(uLw(j), " to") Then Exit Function
    End If
    If LaViTriBiDong(idx) Then Exit Function
    ' never went -> khong bao gio di (khong them "da"); ca khi never dung sau dau phay
    i = idx - 1
    Do While i >= 1
        If uTag(i) <> "R" Or Not LaKT(uSep(i + 1)) Then Exit Do
        If uLw(i) = "never" Then Exit Function
        i = i - 1
    Loop
    If CoMa(uGl(idx), "q") Then LaQuaKhuDon = True: Exit Function
    w = uLw(idx)
    If InStr(w, " ") > 0 Then w = Left$(w, InStr(w, " ") - 1)
    If TrongDS(DS_QK_BQT, w) Then LaQuaKhuDon = True: Exit Function
    If Not KetThuc(w, "ed") Then Exit Function
    TaoUngVien w, c, kd, n
    For i = 1 To n
        If kd(i) = "v" Then
            If mUuTien.Exists(c(i)) Then lg = mUuTien(c(i)) Else lg = GonCua(c(i))
            If CoMa(lg, "vt,vi,v") Then LaQuaKhuDon = True: Exit Function
        End If
    Next
End Function

' Chuoi tro dong tu (has not been + V, is being + V...) va gioi tu dung truoc tu khac
'   (need to + V -> bo "to" ; tools to + V -> de ; in 2022 -> vao nam ; for 47 -> trong)
Private Sub GiaiTroDongTuVaGioiTu()
    Dim idx As Long
    idx = 1
    Do While idx <= uN
        If uTag(idx) = "AUX" Then
            idx = GiaiChuoiTroDongTu(idx)
        Else
            If uTag(idx) = "P" Then GiaiGioiTu idx
            idx = idx + 1
        End If
    Loop
End Sub

' Gioi tu dung truoc so / dong tu: in 2022 -> vao nam ; for 47 -> trong ; to + V -> de / (bo)
Private Sub GiaiGioiTu(ByVal idx As Long)
    Dim j As Long
    j = idx + 1
    Do While j <= uN
        If uTag(j) <> "R" Or Not LaKT(uSep(j)) Then Exit Do
        j = j + 1
    Loop
    If j > uN Then Exit Sub
    If Not LaKT(uSep(j)) Then Exit Sub
    If uTag(j) = "NUM" And uLoai(j) = 2 Then
        If uLw(idx) = "in" And (uSrc(j) Like "####") Then
            If Val(uSrc(j)) >= 1800 And Val(uSrc(j)) <= 2100 Then uOut(idx) = VN("v\u00E0o n\u0103m")
        ElseIf uLw(idx) = "for" Then
            uOut(idx) = "trong"
        End If
    ElseIf uTag(j) = "V" And uLw(idx) = "to" Then
        If idx > 1 And LaKT(uSep(idx)) And (uTag(idx - 1) = "V" Or uTag(idx - 1) = "A") Then
            uOut(idx) = ""
        Else
            uOut(idx) = VN("\u0111\u1EC3")
        End If
    End If
End Sub

' Chuoi tro dong tu: AUX (not | pho tu | AUX)* + dong tu chinh -> 1 cum tieng Viet dat o AUX dau:
'   has not been shipped -> chua duoc ; is being developed -> dang duoc ; will have been fixed -> se duoc
'   can not -> khong the ; did not -> khong ; is (not) ready -> (khong) ; it's been a long day -> da la
'   were fired / was cancelled -> bi (nghia dong tu bat dau bang "bi", hoac tu goc co ma b:1)
' Nghia dong tu chinh da co san "da / duoc / bi / dang" (had bought = "da mua") thi bo phan lap.
' Cac AUX khac va "not" ra rong; pho tu khac (already, still) giu nguyen. Tra ve chi so sau chuoi.
Private Function GiaiChuoiTroDongTu(ByVal idx As Long) As Long
    Dim k As Long, h As Long, cuoi As Long, q As Long, soAux As Long, iModal As Long
    Dim neg As Boolean, perf As Boolean, hadPerf As Boolean, prog As Boolean, bdong As Boolean
    Dim fut As Boolean, laBe As Boolean, dauDT As Boolean, negDung As Boolean, coBi As Boolean
    Dim dau As String, sau As String, chinh As String, w As String, iNever As Long
    ' 1. Pham vi chuoi: cac AUX / pho tu lien nhau sau idx
    k = idx + 1
    Do While k <= uN
        If Not LaKT(uSep(k)) Then Exit Do
        If uTag(k) <> "AUX" And uTag(k) <> "R" Then Exit Do
        k = k + 1
    Loop
    cuoi = idx
    For q = idx To k - 1
        If uTag(q) = "AUX" Then cuoi = q: soAux = soAux + 1
        If uLw(q) = "not" Then neg = True
        If uLw(q) = "never" Then iNever = q
    Next
    laBe = TrongDS(" am is are was were be been being ", uLw(cuoi))
    ' 2. Dong tu chinh ngay sau chuoi (hoac tinh tu vi ngu sau BE: is not ready)
    If k <= uN Then
        If LaKT(uSep(k)) Then
            If uTag(k) = "V" Then
                h = k: dauDT = True
            ElseIf uTag(k) = "A" And (KetThuc(uLw(k), "ed") Or KetThuc(uLw(k), "en")) Then
                h = k: dauDT = True
            ElseIf laBe And (uTag(k) = "A" Or uTag(k) = "X") Then
                h = k
            End If
        End If
    End If
    ' 1 AUX dung truoc danh tu / dai tu (has a car, do you): giu nghia rieng cua AUX
    If h = 0 And soAux = 1 And Not neg Then GiaiChuoiTroDongTu = idx + 1: Exit Function
    ' 3. Thi / the / phu dinh
    For q = idx To cuoi
        If uTag(q) = "AUX" Then
            w = uLw(q)
            Select Case w
            Case "has", "have", "had"
                ' AUX cuoi khong co dong tu chinh la dong tu "co" (has not a car)
                If h > 0 Or q < cuoi Then
                    perf = True
                    If w = "had" Then hadPerf = True
                End If
            Case "been": perf = True
            Case "being": prog = True
            Case "will", "shall", "would": fut = True
            Case "can", "could", "may", "might", "must", "should"
                If iModal = 0 Then iModal = q
            End Select
        End If
    Next
    If dauDT Then
        If KetThuc(uLw(h), "ing") Then
            If laBe Then prog = True
        ElseIf laBe Then
            bdong = True
        End If
    End If
    If bdong Then coBi = (Left$(uOut(h), 3) = VN("b\u1ECB ")) Or CoMaBiDong(h)
    ' has never + V -> chua bao gio
    If iNever > 0 And perf And Not neg Then neg = True: uOut(iNever) = VN("bao gi\u1EDD")
    ' 4. Ghep: modal -> se -> da/chua -> khong dat o AUX dau; dang -> duoc/bi dat o AUX cuoi
    '    (pho tu xen giua giu dung cho: will also be updated -> se cung duoc cap nhat)
    If iModal > 0 Then
        If neg Then
            Select Case uLw(iModal)
            Case "can", "could": dau = VN("kh\u00F4ng th\u1EC3")
            Case "should": dau = VN("kh\u00F4ng n\u00EAn")
            Case "must": dau = VN("kh\u00F4ng \u0111\u01B0\u1EE3c")
            Case Else: dau = uOut(iModal) & VN(" kh\u00F4ng")
            End Select
            negDung = True
        Else
            dau = uOut(iModal)
        End If
    End If
    If fut Then dau = NoiCum(dau, VN("s\u1EBD"))
    If perf And Not fut Then
        If neg And Not negDung Then
            If hadPerf Then dau = NoiCum(dau, VN("\u0111\u00E3 kh\u00F4ng")) Else dau = NoiCum(dau, VN("ch\u01B0a"))
            negDung = True
        ElseIf Not prog Then
            dau = NoiCum(dau, VN("\u0111\u00E3"))
        End If
    End If
    If neg And Not negDung Then dau = NoiCum(dau, VN("kh\u00F4ng")): negDung = True
    If prog Then sau = VN("\u0111ang")
    If bdong Then
        If coBi Then sau = NoiCum(sau, VN("b\u1ECB")) Else sau = NoiCum(sau, VN("\u0111\u01B0\u1EE3c"))
    End If
    ' Khong co dong tu chinh: AUX cuoi la dong tu chinh. BE truoc danh tu -> "la"
    ' (is not a car -> khong phai la); truoc noi chon / pho tu -> bo (is not here -> khong o day)
    If h = 0 Then
        Select Case uLw(cuoi)
        Case "am", "is", "are", "was", "were", "be", "been", "being"
            If LaDanhTuDungSau(k) Then
                If neg And Not perf And Not fut And iModal = 0 Then chinh = VN("ph\u1EA3i l\u00E0") Else chinh = VN("l\u00E0")
            End If
        Case "has", "have", "had"
            chinh = uOut(cuoi)
        End Select
        sau = NoiCum(sau, chinh)
    End If
    For q = idx To k - 1
        If uTag(q) = "AUX" Or uLw(q) = "not" Then uOut(q) = ""
    Next
    If cuoi = idx Then
        uOut(idx) = NoiCum(dau, sau)
    Else
        uOut(idx) = dau
        uOut(cuoi) = sau
    End If
    If dauDT Then
        If Len(dau) + Len(sau) > 0 Then uOut(h) = BoDauThoiThe(uOut(h))
        uTag(h) = "V"   ' khong de dao cum danh tu keo dong tu vao (has finished tests)
    End If
    GiaiChuoiTroDongTu = k
End Function

' Don vi k (ngay sau chuoi) la danh tu / mao tu / dai tu / so
Private Function LaDanhTuDungSau(ByVal k As Long) As Boolean
    If k > uN Then Exit Function
    If Not LaKT(uSep(k)) Then Exit Function
    LaDanhTuDungSau = TrongDS(" ART DET N PRON NUM ", uTag(k))
End Function

Private Function NoiCum(ByVal a As String, ByVal b As String) As String
    If Len(a) = 0 Then NoiCum = b Else If Len(b) = 0 Then NoiCum = a Else NoiCum = a & " " & b
End Function

' Bo 1 tu chi thi/the o dau nghia dong tu khi chuoi tro dong tu da dua ra (da mua -> mua)
Private Function BoDauThoiThe(ByVal s As String) As String
    Dim a() As String, i As Long
    a = Split(VN("\u0111\u00E3 |\u0111\u01B0\u1EE3c |b\u1ECB |\u0111ang "), "|")
    For i = 0 To UBound(a)
        If Left$(s, Len(a(i))) = a(i) And Len(s) > Len(a(i)) Then BoDauThoiThe = Mid$(s, Len(a(i)) + 1): Exit Function
    Next
    BoDauThoiThe = s
End Function

' Dong tu mang nghia bat loi (cancel, delay...): ma b:1 tren chinh tu hoac tren tu goc (bo-sung.tsv)
Private Function CoMaBiDong(ByVal h As Long) As Boolean
    Dim c() As String, kd() As String, n As Long, i As Long, lg As String
    If CoMa(uGl(h), "b") Then CoMaBiDong = True: Exit Function
    TaoUngVien uLw(h), c, kd, n
    For i = 1 To n
        If kd(i) = "v" Then
            If mUuTien.Exists(c(i)) Then lg = mUuTien(c(i)) Else lg = GonCua(c(i))
            If CoMa(lg, "b") Then CoMaBiDong = True: Exit Function
        End If
    Next
End Function

' So sanh hon / nhat cua tinh tu: quieter -> yen tinh hon, smartest -> thong minh nhat,
' more expensive -> dat hon, the most popular -> pho bien nhat (more / most ra rong, thanh pho tu
' de chuoi tro dong tu bo "la": is more expensive -> dat hon). Tu co nghia rieng (faster = nhanh hon,
' honest, clever) khong them. "hon hon" truoc than duoc BoLapTuChucNang gop lai.
Private Sub ThemMucSoSanh(ByVal idx As Long)
    Dim lw As String, muc As String, p As Long, c() As String, kd() As String, n As Long, i As Long, lg As String
    lw = uLw(idx)
    If InStr(lw, " ") > 0 Then Exit Sub
    p = 0
    If idx > 1 Then
        If LaKT(uSep(idx)) Then p = idx - 1
    End If
    If p > 0 Then
        Select Case uLw(p)
        Case "more": muc = VN("h\u01A1n"): uOut(p) = ""
        Case "less": muc = VN("h\u01A1n"): uOut(p) = VN("\u00EDt")
        Case "most": muc = VN("nh\u1EA5t"): uOut(p) = ""
        Case "least": muc = VN("nh\u1EA5t"): uOut(p) = VN("\u00EDt")
        End Select
        If Len(muc) > 0 Then uTag(p) = "R"
    End If
    If Len(muc) = 0 Then
        If KetThuc(lw, "er") Then
            muc = VN("h\u01A1n")
        ElseIf KetThuc(lw, "est") Then
            muc = VN("nh\u1EA5t")
        Else
            Exit Sub
        End If
        If mUuTien.Exists(lw) Or Len(GonCua(lw)) > 0 Then Exit Sub
        TaoUngVien lw, c, kd, n
        For i = 1 To n
            If kd(i) = "a" Then
                If mUuTien.Exists(c(i)) Then lg = mUuTien(c(i)) Else lg = GonCua(c(i))
                If Len(GlCo(lg, "a")) > 0 Then Exit For
            End If
        Next
        If i > n Then Exit Sub
    End If
    If InStr(" " & uOut(idx) & " ", " " & muc & " ") = 0 Then uOut(idx) = uOut(idx) & " " & muc
End Sub

' Pho tu nhan manh (very, really) dung ngay truoc tinh tu
Private Function LaNhanManh(ByVal k As Long) As Boolean
    If k < 1 Or k >= uN Then Exit Function
    If uTag(k) <> "R" Or Not TrongDS(DS_NHAN_MANH, uLw(k)) Then Exit Function
    LaNhanManh = (uTag(k + 1) = "A" And uSep(k + 1) = " ")
End Function

' Ap dung mau-cau.tsv: quet trai -> phai, tai moi vi tri thu cac mau theo thu tu file.
' O thay nghia -> tu loai "PAT" (khong bi dao cum danh tu); o "-" -> rong, thanh pho tu
' (chuoi tro dong tu bo qua duoc: is as fast as -> nhanh nhu); o "=" giu nguyen.
Private Sub ApDungMauCau()
    Dim i As Long, m As Long, k As Long, o As Variant, ra As Variant
    If mSoMau = 0 Then Exit Sub
    i = 1
    Do While i <= uN
        For m = 1 To mSoMau
            If KhopMau(m, i) Then Exit For
        Next
        If m <= mSoMau Then
            o = mMauO(m): ra = mMauRa(m)
            For k = 0 To UBound(o)
                Select Case ra(k)
                Case "="
                Case "-": uOut(i + k) = "": uTag(i + k) = "R"
                Case Else: uOut(i + k) = ra(k): uTag(i + k) = "PAT"
                End Select
            Next
            i = i + UBound(o) + 1
        Else
            i = i + 1
        End If
    Loop
End Sub

Private Function KhopMau(ByVal m As Long, ByVal i As Long) As Boolean
    Dim o As Variant, k As Long, u As Long, oi As String
    o = mMauO(m)
    If i + UBound(o) > uN Then Exit Function
    For k = 0 To UBound(o)
        u = i + k
        If k > 0 Then
            If Not LaKT(uSep(u)) Then Exit Function
        End If
        If uTag(u) = "PAT" Then Exit Function
        oi = o(k)
        ' ^ = o phai dung dau cau (^there @BE: "There are ..." nhung khong "standing there is")
        If Left$(oi, 1) = "^" Then
            If Not DauCauDV(u) Then Exit Function
            oi = Mid$(oi, 2)
        End If
        If Left$(oi, 1) = "@" Then
            If Not mLop.Exists(oi) Then Exit Function
            If Not TrongDS(mLop(oi), uLw(u)) Then Exit Function
        ElseIf Left$(oi, 1) = "{" Then
            If uTag(u) <> UCase$(Mid$(oi, 2, Len(oi) - 2)) Then Exit Function
        ElseIf InStr(1, "|" & oi & "|", "|" & uLw(u) & "|", vbBinaryCompare) = 0 Or Len(uLw(u)) = 0 Then
            Exit Function
        End If
    Next
    KhopMau = True
End Function

' Cau hoi yes/no (Do you have ...? / Can you help me? / Is the system ready?): dua AUX dau cau
' ra sau chu ngu (dai tu hoac cum danh tu) de chuoi tro dong tu dich nhu cau ke, them "khong"
' truoc dau ?. Cau bat dau bang tu de hoi (What do you need?) khong doi.
Private Sub DoiCauHoi(ByVal duoi As String)
    Dim s As Long, t As Long, e As Long, j As Long, cuoiCN As Long, ketThuc As String
    s = 1
    Do While s <= uN
        t = s + 1
        Do While t <= uN
            If DauCauDV(t) Then Exit Do
            t = t + 1
        Loop
        e = t - 1
        If t > uN Then ketThuc = duoi Else ketThuc = uSep(t)
        If uTag(s) = "AUX" And Left$(LTrim$(ketThuc), 1) = "?" Then
            cuoiCN = 0
            j = s + 1
            If j <= e Then
                If LaKT(uSep(j)) Then
                    If uTag(j) = "PRON" Or uLw(j) = "there" Then
                        cuoiCN = j   ' Is there a problem? -> there is a problem -> co van de
                    Else
                        Do While j <= e
                            If Not LaKT(uSep(j)) Or Not TrongDS(" ART DET A N NUM ", uTag(j)) Then Exit Do
                            If uTag(j) = "N" Then cuoiCN = j
                            j = j + 1
                        Loop
                    End If
                End If
            End If
            If cuoiCN > 0 And cuoiCN < e Then
                ' AUX ra sau chu ngu (phan cach giu nguyen vi tri)
                For j = s To cuoiCN - 1
                    DoiChoDV j, j + 1
                Next
                ChenDonVi e + 1, VN("kh\u00F4ng")
                t = t + 1
            End If
        End If
        s = t
    Loop
End Sub

' Doi cho noi dung 2 don vi (khong doi phan cach dung truoc)
Private Sub DoiChoDV(ByVal a As Long, ByVal b As Long)
    Dim s As String, f As Boolean, n As Long
    s = uSrc(a): uSrc(a) = uSrc(b): uSrc(b) = s
    s = uLw(a): uLw(a) = uLw(b): uLw(b) = s
    s = uGl(a): uGl(a) = uGl(b): uGl(b) = s
    s = uTag(a): uTag(a) = uTag(b): uTag(b) = s
    s = uOut(a): uOut(a) = uOut(b): uOut(b) = s
    f = uKeep(a): uKeep(a) = uKeep(b): uKeep(b) = f
    f = uTc(a): uTc(a) = uTc(b): uTc(b) = f
    n = uLoai(a): uLoai(a) = uLoai(b): uLoai(b) = n
End Sub

' Chen 1 don vi chi co ban dich (tu loai PAT) vao vi tri pos
Private Sub ChenDonVi(ByVal pos As Long, ByVal txt As String)
    Dim q As Long
    ThemDV " ", "", 0   ' them 1 o cuoi (tu mo rong mang)
    For q = uN To pos + 1 Step -1
        DoiChoDV q, q - 1
        uSep(q) = uSep(q - 1)
    Next
    uSep(pos) = " ": uSrc(pos) = "": uLw(pos) = "": uGl(pos) = "": uTag(pos) = "PAT"
    uOut(pos) = txt: uKeep(pos) = False: uTc(pos) = False: uLoai(pos) = 0
End Sub

' Dao cum danh tu theo trat tu tieng Viet va ghep thanh chuoi
'   [its] [mobile] [app]          -> app di dong cua no
'   [registered] [customers]      -> khach hang da dang ky
Private Function GhepKetQua() As String
    Dim oSep() As String, oTxt() As String, soO As Long
    Dim idx As Long, j As Long, k As Long, det As Long, q As Long, s As String
    Dim res As String, sp As String, txt As String, cho As String, coCho As Boolean, batDau As Boolean
    ReDim oSep(1 To uN + 1): ReDim oTxt(1 To uN + 1)
    idx = 1
    Do While idx <= uN
        j = idx: det = 0
        If uTag(idx) = "DET" And TrongDS(DS_DET_SAU, uLw(idx)) Then det = idx: j = idx + 1
        k = j
        Do While k <= uN
            If uTag(k) <> "A" And uTag(k) <> "N" And Not LaNhanManh(k) Then Exit Do
            If k = j Then
                If det > 0 And uSep(k) <> " " Then Exit Do
            Else
                If uSep(k) <> " " Then Exit Do
            End If
            k = k + 1
        Loop
        Do While k > j
            If uTag(k - 1) = "N" Then Exit Do
            k = k - 1
        Loop
        If k - j >= 2 Or (det > 0 And k - j >= 1) Then
            ' Dao thu tu; cap [nhan manh][tinh tu] giu nguyen thu tu (rat tot)
            s = ""
            q = k - 1
            Do While q >= j
                If q > j And LaNhanManh(q - 1) Then
                    s = NoiCum(s, NoiCum(uOut(q - 1), uOut(q)))
                    q = q - 2
                Else
                    s = NoiCum(s, uOut(q))
                    q = q - 1
                End If
            Loop
            If det > 0 Then
                If Len(uOut(det)) > 0 Then s = s & " " & uOut(det)
                soO = soO + 1: oSep(soO) = uSep(det): oTxt(soO) = s
            Else
                soO = soO + 1: oSep(soO) = uSep(j): oTxt(soO) = s
            End If
            idx = k
        Else
            soO = soO + 1: oSep(soO) = uSep(idx): oTxt(soO) = uOut(idx)
            idx = idx + 1
        End If
    Loop
    ' Ghep chuoi, bo don vi rong (mao tu), viet hoa dau cau
    For q = 1 To soO
        sp = oSep(q): txt = oTxt(q)
        If coCho Then
            If sp = " " Then
                sp = cho
            ElseIf Len(cho) > 0 Then
                sp = cho & LTrim$(sp)
            End If
            coCho = False
        End If
        If Len(txt) = 0 Then
            cho = sp: coCho = True
        Else
            s = CatDuoi(sp)
            If Len(s) > 0 Then
                batDau = (InStr(".!?", Right$(s, 1)) > 0)
            Else
                s = CatDuoi(res)
                batDau = (Len(s) = 0)
                If Not batDau Then batDau = (InStr(".!?", Right$(s, 1)) > 0)
            End If
            If batDau Then txt = VietHoa(txt)
            res = res & sp & txt
        End If
    Next
    If coCho And Not LaKT(cho) Then res = res & cho   ' don vi cuoi rong (I do not.): bo khoang trang thua
    GhepKetQua = BoLapTuChucNang(res)
End Function

' Bo tu chuc nang lap lien nhau sinh ra khi ghep nghia (da da mua, duoc duoc): giu tu dau
Private Function BoLapTuChucNang(ByVal s As String) As String
    Dim a() As String, i As Long, r As String, ds As String
    ds = " " & VN("\u0111\u00E3 \u0111\u01B0\u1EE3c s\u1EBD \u0111ang l\u00E0 h\u01A1n") & " "
    a = Split(s, " ")
    r = a(0)
    For i = 1 To UBound(a)
        If Len(a(i)) > 0 And LCase$(a(i)) = LCase$(a(i - 1)) And InStr(1, ds, " " & LCase$(a(i)) & " ", vbBinaryCompare) > 0 Then
            ' bo tu lap
        Else
            r = r & " " & a(i)
        End If
    Next
    BoLapTuChucNang = r
End Function

'=====================================================================
'                       TOM TAT DINH NGHIA (TRA TU)
'=====================================================================

' "* xem go" hoac "* ngoi 3 so it ... cua be" -> "go" / "be"
Private Function ThamChieuTuLoai(ByVal s As String) As String
    Dim p As Long, w As String, truoc As String
    s = Trim$(s)
    p = InStrRev(s, " ")
    If p = 0 Then Exit Function
    w = Mid$(s, p + 1)
    If Not LaTuTiengAnh(w) Then Exit Function
    truoc = RTrim$(Left$(s, p - 1))
    If Right$(truoc, 3) = "xem" Or Right$(truoc, 3) = VN("c\u1EE7a") Then ThamChieuTuLoai = LCase$(w)
End Function

Private Function LaMucChuyenNganh(ByVal s As String) As Boolean
    LaMucChuyenNganh = (InStr(1, s, VN("@Chuy\u00EAn ng\u00E0nh"), vbBinaryCompare) = 1) Or _
                       (InStr(1, s, VN("@L\u0129nh v\u1EF1c"), vbBinaryCompare) = 1)
End Function

' Tom tat cho hop thoai: tu loai + cac nghia (bo vi du, thanh ngu).
Private Function TomTat(ByVal def As String, ByVal gioiHan As Long) As String
    Dim ds() As String, i As Long, s As String, c As String, r As String, trongTN As Boolean
    ds = Split(def, SEP)
    For i = 0 To UBound(ds)
        s = Trim$(ds(i))
        c = Left$(s, 1)
        Select Case c
        Case "@"
            trongTN = False
            If i = 0 Then
                r = Mid$(s, 2)
            ElseIf LaMucChuyenNganh(s) Then
                r = r & vbCrLf & vbCrLf & "[" & Mid$(s, 2) & "]"
            Else
                r = r & vbCrLf & vbCrLf & "----------"
            End If
        Case "*"
            trongTN = False
            r = r & vbCrLf & vbCrLf & "[" & Trim$(Mid$(s, 2)) & "]"
        Case "-"
            If Not trongTN Then r = r & vbCrLf & "   " & ChrW$(8226) & " " & Trim$(Mid$(s, 2))
        Case "!"
            trongTN = True
        Case "=", ""
        Case Else
            r = r & vbCrLf & s
        End Select
        If Len(r) > gioiHan Then
            r = Left$(r, gioiHan) & " ..."
            Exit For
        End If
    Next
    TomTat = r
End Function

' Tom tat ngan: moi tu loai lay nghia dau tien. Dung cho comment / bang tu vung.
Private Function TomTatNgan(ByVal def As String, ByVal noi As String, Optional ByVal sau As Long = 0) As String
    Dim ds() As String, i As Long, s As String, c As String, tl As String, r As String
    Dim x As String, muc As String, daLay As Boolean, trongTN As Boolean, dem As Long
    ds = Split(def, SEP)
    For i = 0 To UBound(ds)
        s = Trim$(ds(i))
        c = Left$(s, 1)
        If c = "*" Then
            tl = Trim$(Mid$(s, 2))
            daLay = False
            trongTN = False
            x = ThamChieuTuLoai(s)
            If Len(x) > 0 And sau < 1 Then
                If CoTu(x) Then
                    muc = tl & ": " & TomTatNgan(LayDinhNghia(x), "; ", sau + 1)
                    If Len(r) > 0 Then r = r & noi
                    r = r & muc
                    daLay = True
                    dem = dem + 1
                End If
            End If
        ElseIf c = "@" Then
            trongTN = False
            daLay = False
            If i = 0 Or Not LaMucChuyenNganh(s) Then tl = "" Else tl = Trim$(Mid$(s, 2))
        ElseIf c = "!" Then
            trongTN = True
        ElseIf c = "-" Then
            If Not daLay And Not trongTN Then
                muc = Trim$(Mid$(s, 2))
                If Len(tl) > 0 Then muc = tl & ": " & muc
                If Len(r) > 0 Then r = r & noi
                r = r & muc
                daLay = True
                dem = dem + 1
            End If
        End If
        If dem >= 6 Then Exit For
    Next
    TomTatNgan = r
End Function

Private Function LayTuGoc(ByVal def As String, ByVal khoa As String) As String
    Dim s As String, p As Long
    p = InStr(1, def, SEP, vbBinaryCompare)
    If p > 0 Then s = Left$(def, p - 1) Else s = def
    s = Trim$(s)
    If Left$(s, 1) = "@" Then
        s = Mid$(s, 2)
        p = InStr(s, " /")
        If p > 0 Then s = Left$(s, p - 1)
        s = Trim$(s)
        If LCase$(s) = Replace(khoa, "^", "") Then LayTuGoc = s: Exit Function
    End If
    LayTuGoc = Replace(khoa, "^", "")
End Function

Private Function LayPhienAm(ByVal def As String) As String
    Dim s As String, p As Long
    p = InStr(1, def, SEP, vbBinaryCompare)
    If p > 0 Then s = Left$(def, p - 1) Else s = def
    p = InStr(s, "/")
    If p > 0 Then LayPhienAm = Left$(Trim$(Mid$(s, p)), 80)
End Function

'=====================================================================
'                       KIEM TRA DICH (HOI QUY)
'  test-cau.tsv (UTF-8): nhom <TAB> cau tieng Anh <TAB> ban dich mong doi
'  (nhieu dap an cach nhau |). Dong bat dau bang # va dong trong bi bo qua.
'  So sanh: bo khoang trang 2 dau + gop khoang trang, con lai phan biet hoa/thuong.
'=====================================================================

' Chay kiem tra trong Word, hien tong ket
Public Sub KiemTraDich()
    Dim kq As String
    If Not NapTuDien() Then Exit Sub
    kq = ChayKiemTra()
    If Left$(kq, 4) = "ERR:" Then
        HopThoai kq, MB_ICONWARN
    Else
        HopThoai VN("Ki\u1EC3m tra d\u1ECBch: ") & kq & VN(" c\u00E2u \u0111\u1EA1t") & vbCrLf & vbCrLf & _
            mTomTatKT & vbCrLf & VN("Chi ti\u1EBFt: ") & ThuMucTuDien() & TEN_FILE_KET_QUA
    End If
End Sub

' Chay kiem tra khong hien hop thoai (dung tu PowerShell / COM).
' Tra ve "dat/tong", hoac "ERR: ..." neu khong nap duoc tu dien / file kiem tra.
' Ghi tepKetQua (mac dinh ket-qua-kiem-tra.txt) canh file tu dien, moi dong:
'   PASS|FAIL <TAB> nhom <TAB> cau goc <TAB> ban dich <TAB> mong doi
' tepKiemTra: file cau (mac dinh test-cau.tsv); bo danh gia danh-gia-cau.tsv dung cot 3
' (ban dich da cham) lam mong doi -> FAIL = ban dich da doi tu lan cham. Cot 4+ bo qua.
Public Function ChayKiemTra(Optional ByVal nhom As String = "", _
        Optional ByVal tepKiemTra As String = TEN_FILE_KIEM_TRA, _
        Optional ByVal tepKetQua As String = TEN_FILE_KET_QUA) As String
    Dim thuMuc As String, s As String, ds() As String, i As Long, cot() As String
    Dim nhomDong As String, en As String, mongDoi As String, dich As String
    Dim dem As Long, dat As Long, ok As Boolean, ra() As String, nRa As Long
    Dim tongN As Object, datN As Object, k As Variant
    mIm = True
    mTomTatKT = ""
    On Error GoTo Loi
    If Not NapTuDien() Then ChayKiemTra = "ERR: khong nap duoc tu dien": GoTo Xong
    If Not mCoFileNghia Then ChayKiemTra = "ERR: thieu file " & TEN_FILE_NGHIA: GoTo Xong
    thuMuc = ThuMucTuDien()
    If Not TonTaiFile(thuMuc & tepKiemTra) Then ChayKiemTra = "ERR: thieu file " & thuMuc & tepKiemTra: GoTo Xong
    s = Replace(DocFileUtf8(thuMuc & tepKiemTra), ChrW$(&HFEFF), "")
    ds = Split(s, vbLf)
    ReDim ra(0 To UBound(ds) + 1)
    Set tongN = CreateObject("Scripting.Dictionary")
    Set datN = CreateObject("Scripting.Dictionary")
    For i = 0 To UBound(ds)
        s = Replace(ds(i), vbCr, "")
        If Len(Trim$(s)) = 0 Or Left$(LTrim$(s), 1) = "#" Then GoTo TiepTuc
        cot = Split(s, vbTab)
        If UBound(cot) < 1 Then GoTo TiepTuc
        nhomDong = Trim$(cot(0)): en = Trim$(cot(1))
        If UBound(cot) >= 2 Then mongDoi = cot(2) Else mongDoi = ""
        If Len(nhom) > 0 And nhomDong <> nhom Then GoTo TiepTuc
        dich = DichAnToan(en)
        ok = KhopMongDoi(dich, mongDoi)
        dem = dem + 1
        If ok Then dat = dat + 1
        tongN(nhomDong) = tongN(nhomDong) + 1
        If ok Then datN(nhomDong) = datN(nhomDong) + 1
        nRa = nRa + 1
        ra(nRa) = IIf(ok, "PASS", "FAIL") & vbTab & nhomDong & vbTab & en & vbTab & dich & vbTab & mongDoi
TiepTuc:
    Next
    For Each k In tongN.Keys
        mTomTatKT = mTomTatKT & k & ": " & CLng(datN(k)) & "/" & tongN(k) & vbCrLf
    Next
    ra(0) = "# " & dat & "/" & dem & IIf(Len(nhom) > 0, " (nhom " & nhom & ")", "")
    ReDim Preserve ra(0 To nRa)
    GhiFileUtf8 thuMuc & tepKetQua, Join(ra, vbCrLf) & vbCrLf
    ChayKiemTra = dat & "/" & dem
Xong:
    mIm = False
    Exit Function
Loi:
    ChayKiemTra = "ERR: " & Err.Description
    mIm = False
End Function

' Dich 1 cau; loi khi chay tra ve chuoi "#LOI: ..." de dong do FAIL thay vi dung ca bo kiem tra
Private Function DichAnToan(ByVal en As String) As String
    On Error GoTo Loi
    DichAnToan = DichCau(en)
    Exit Function
Loi:
    DichAnToan = "#LOI: " & Err.Description
End Function

' Ban dich khop 1 trong cac dap an (cach nhau |)
Private Function KhopMongDoi(ByVal dich As String, ByVal mongDoi As String) As Boolean
    Dim a() As String, i As Long
    If Len(Trim$(mongDoi)) = 0 Then Exit Function
    dich = ChuanKiemTra(dich)
    a = Split(mongDoi, "|")
    For i = 0 To UBound(a)
        If ChuanKiemTra(a(i)) = dich Then KhopMongDoi = True: Exit Function
    Next
End Function

Private Function ChuanKiemTra(ByVal s As String) As String
    s = Replace(Replace(s, vbTab, " "), ChrW$(160), " ")
    ChuanKiemTra = Trim$(GopKhoangTrang(s))
End Function

Private Function ThuMucTuDien() As String
    Dim p As String
    p = mDuongDan
    If Len(p) = 0 Then p = DUONG_DAN_TU_DIEN
    ThuMucTuDien = Left$(p, InStrRev(p, "\"))
End Function

Private Sub GhiFileUtf8(ByVal p As String, ByVal s As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText s
    st.SaveToFile p, 2   ' 2 = ghi de
    st.Close
End Sub

'=====================================================================
'                       TIEN ICH CHUOI
'=====================================================================

Private Function KetThuc(ByVal w As String, ByVal duoi As String) As Boolean
    If Len(w) > Len(duoi) Then KetThuc = (Right$(w, Len(duoi)) = duoi)
End Function

Private Function NhanDoi(ByVal b As String) As Boolean
    If Len(b) > 2 Then NhanDoi = (Right$(b, 1) = Mid$(b, Len(b) - 1, 1))
End Function

Private Function LaChu(ByVal ch As String) As Boolean
    Dim a As Long
    If Len(ch) = 0 Then Exit Function
    a = AscW(ch)
    LaChu = (a >= 65 And a <= 90) Or (a >= 97 And a <= 122)
End Function

Private Function LaHoa(ByVal w As String) As Boolean
    Dim a As Long
    If Len(w) = 0 Then Exit Function
    a = AscW(w)
    LaHoa = (a >= 65 And a <= 90)
End Function

Private Function LaTuTiengAnh(ByVal w As String) As Boolean
    Dim i As Long, ch As String
    If Len(w) = 0 Then Exit Function
    For i = 1 To Len(w)
        ch = Mid$(w, i, 1)
        If Not (LaChu(ch) Or ch = "'" Or ch = "-" Or ch = " ") Then Exit Function
    Next
    LaTuTiengAnh = LaChu(Left$(w, 1))
End Function

Private Function LaMaoTu(ByVal w As String) As Boolean
    Select Case LCase$(w)
    Case "a", "an", "the"
        LaMaoTu = True
    End Select
End Function

Private Function ChuanHoa(ByVal w As String) As String
    ChuanHoa = LCase$(Replace(w, ChrW$(8217), "'"))
End Function

Private Function VietHoa(ByVal s As String) As String
    If Len(s) = 0 Then Exit Function
    VietHoa = UCase$(Left$(s, 1)) & Mid$(s, 2)
End Function

Private Function GopKhoangTrang(ByVal s As String) As String
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    GopKhoangTrang = s
End Function

Private Function BoTab(ByVal s As String) As String
    BoTab = Replace(Replace(s, vbTab, " "), vbCr, " ")
End Function

Private Function LamSachTu(ByVal s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, Chr$(11), " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, ChrW$(160), " ")
    LamSachTu = Trim$(GopKhoangTrang(s))
End Function

Private Function LamSachDoan(ByVal s As String) As String
    s = Replace(s, vbCr, "")
    s = Replace(s, Chr$(7), "")
    s = Replace(s, Chr$(12), "")
    s = Replace(s, Chr$(11), " ")
    LamSachDoan = s
End Function

' Lay vung chua tu: vung dang chon, hoac tu tai con tro; bo dau cau o 2 dau.
Private Function LayVungTu() As Range
    Dim r As Range
    Set r = Selection.Range.Duplicate
    If r.Start = r.End Then r.Expand 2
    Do While r.End > r.Start
        If LaChu(Right$(r.Text, 1)) Then Exit Do
        r.MoveEnd 1, -1
    Loop
    Do While r.End > r.Start
        If LaChu(Left$(r.Text, 1)) Then Exit Do
        r.MoveStart 1, 1
    Loop
    If r.End > r.Start Then Set LayVungTu = r
End Function

'=====================================================================
'                       HIEN THI
'=====================================================================

' Giai ma chuoi co \uXXXX (ma nguon VBA chi dung ky tu ASCII
' de khong bi loi font tieng Viet khi Import).
Private Function VN(ByVal s As String) As String
    Dim i As Long, p As Long, r As String
    i = 1
    Do
        p = InStr(i, s, "\u")
        If p = 0 Then
            r = r & Mid$(s, i)
            Exit Do
        End If
        r = r & Mid$(s, i, p - i) & ChrW$(CLng("&H" & Mid$(s, p + 2, 4)))
        i = p + 6
    Loop
    VN = r
End Function

' Hop thoai ho tro Unicode (MsgBox cua VBA khong hien duoc tieng Viet).
Private Function HopThoai(ByVal noiDung As String, Optional ByVal kieu As Long = MB_ICONINFO) As Long
    Dim tieuDe As String
    If mIm Then
        ' Che do im lang: ghi len thanh trang thai thay vi mo hop thoai
        Application.StatusBar = Left$(Replace(noiDung, vbCrLf, " "), 250)
        Exit Function
    End If
    tieuDe = VN("T\u1EEB \u0111i\u1EC3n Anh - Vi\u1EC7t")
    HopThoai = MessageBoxW(0, StrPtr(noiDung), StrPtr(tieuDe), kieu Or &H2000& Or &H10000)
End Function

Private Sub ThemDong(ByVal doc As Object, ByVal txt As String, ByVal kieu As Long)
    Dim r As Object
    Set r = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
    r.InsertAfter txt
    With r.Font
        .Bold = False
        .Italic = False
        .Size = 11
        .Color = -16777216
    End With
    With r.ParagraphFormat
        .LeftIndent = 0
        .SpaceBefore = 0
        .SpaceAfter = 2
    End With
    Select Case kieu
    Case 1  ' tu chinh
        r.Font.Bold = True: r.Font.Size = 18: r.Font.Color = RGB(31, 56, 100)
        r.ParagraphFormat.SpaceAfter = 6
    Case 2  ' chuyen nganh
        r.Font.Bold = True: r.Font.Size = 12: r.Font.Color = RGB(197, 90, 17)
        r.ParagraphFormat.SpaceBefore = 10
    Case 3  ' tu loai
        r.Font.Bold = True: r.Font.Italic = True: r.Font.Size = 12: r.Font.Color = RGB(46, 116, 181)
        r.ParagraphFormat.SpaceBefore = 8
    Case 4  ' nghia
        r.ParagraphFormat.LeftIndent = 14
    Case 5  ' vi du
        r.Font.Italic = True: r.Font.Size = 10: r.Font.Color = RGB(89, 89, 89)
        r.ParagraphFormat.LeftIndent = 32
    Case 6  ' thanh ngu
        r.Font.Bold = True: r.Font.Color = RGB(112, 48, 160)
        r.ParagraphFormat.LeftIndent = 14: r.ParagraphFormat.SpaceBefore = 4
    Case 7  ' nghia thanh ngu
        r.ParagraphFormat.LeftIndent = 32
    Case 8  ' cau goc
        r.Font.Size = 9: r.Font.Color = RGB(128, 128, 128)
        r.ParagraphFormat.SpaceBefore = 8
    Case 9  ' ban dich
        r.Font.Size = 12
        r.ParagraphFormat.SpaceAfter = 4
    Case 10 ' tieu de
        r.Font.Bold = True: r.Font.Size = 14: r.Font.Color = RGB(31, 56, 100)
        r.ParagraphFormat.SpaceAfter = 10
    End Select
    r.InsertParagraphAfter
End Sub

Private Sub HienDayDu(ByVal def As String)
    Dim doc As Object, ds() As String, i As Long, s As String, c As String
    Dim trongTN As Boolean, p As Long
    Application.ScreenUpdating = False
    Set doc = Documents.Add
    ds = Split(def, SEP)
    For i = 0 To UBound(ds)
        s = Trim$(ds(i))
        If Len(s) > 0 Then
            c = Left$(s, 1)
            Select Case c
            Case "@"
                trongTN = False
                If LaMucChuyenNganh(s) Then
                    ThemDong doc, Mid$(s, 2), 2
                Else
                    ThemDong doc, Mid$(s, 2), 1
                End If
            Case "*"
                trongTN = False
                ThemDong doc, Trim$(Mid$(s, 2)), 3
            Case "-"
                If trongTN Then
                    ThemDong doc, Trim$(Mid$(s, 2)), 7
                Else
                    ThemDong doc, ChrW$(8226) & " " & Trim$(Mid$(s, 2)), 4
                End If
            Case "="
                s = Mid$(s, 2)
                p = InStr(s, "+")
                If p > 0 Then s = Trim$(Left$(s, p - 1)) & ":  " & Trim$(Mid$(s, p + 1))
                ThemDong doc, s, 5
            Case "!"
                trongTN = True
                ThemDong doc, Trim$(Mid$(s, 2)), 6
            Case Else
                ThemDong doc, s, 4
            End Select
        End If
    Next
    doc.Saved = True
    Selection.HomeKey Unit:=6
    Application.ScreenUpdating = True
End Sub
