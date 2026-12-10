# Từ điển Anh – Việt offline cho Microsoft Word

Bộ macro VBA để **tra từ và dịch Anh → Việt ngay trong Word**, chạy hoàn toàn offline với các file từ điển đi kèm.

> [!CAUTION]
> Dịch **100% dựa trên từ điển + Word**: **không model, không Internet, không AI**. Vì không phải mô hình được huấn luyện nên **dịch sẽ hơi ngu và vẫn sai nghĩa** ở nhiều chỗ.

## Demo

Bôi đen đoạn tiếng Anh → `Ctrl+Alt+Shift+D` → bản dịch (chữ xanh, in nghiêng) chèn ngay dưới đoạn gốc:

![Demo dịch Anh – Việt trong Word](demo.png)

## Cài đặt

1. Tải repo (Code → Download ZIP), giải nén, ví dụ vào `D:\TuDien\`.
2. Mở Word → `Alt+F11` → chọn **Normal** → **File → Import File…** → chọn `TuDienAnhViet.bas`.
   (Import file, đừng copy–paste code.)
3. Sửa đường dẫn ở đầu module cho đúng thư mục (sai thì lần chạy đầu macro sẽ hỏi chọn file):
   ```vb
   Private Const DUONG_DAN_TU_DIEN As String = "D:\TuDien\anh-viet.tsv"
   ```
4. Đóng VBA → `Alt+F8` → chạy **`CaiDatPhimTat`** để gán phím tắt.
5. Nếu Word chặn macro: **File → Options → Trust Center → Trust Center Settings → Macro Settings** → cho phép macro.

Lần đầu chạy mất vài giây để nạp từ điển. Không muốn dùng phím tắt thì chọn văn bản rồi `Alt+F8` để chạy macro từ menu.

## Sử dụng

| Phím tắt | Macro | Chức năng |
|---|---|---|
| `Ctrl+Alt+Shift+D` | `DichVanBan` | Dịch đoạn đang chọn (hoặc đoạn có con trỏ), chèn bản dịch dưới từng đoạn |
| `Ctrl+Alt+Shift+X` | `XoaBanDich` | Xóa mọi bản dịch đã chèn |
| `Ctrl+Alt+Shift+A` | `DichCaTaiLieu` | Dịch cả tài liệu ra tài liệu mới (song ngữ) |
| `Ctrl+Alt+Shift+T` | `TraTu` | Tra từ / cụm từ: phiên âm, từ loại, nghĩa, ví dụ |
| `Ctrl+Alt+Shift+C` | `ChuThichTu` | Gắn comment ghi nghĩa vào từ đang chọn |
| `Ctrl+Alt+Shift+B` | `BangTuVung` | Lập bảng từ vựng cho đoạn chọn hoặc cả tài liệu |
| – | `NapLaiTuDien` | Nạp lại từ điển sau khi sửa file `.tsv` |

- `Ctrl+Z` một lần gỡ toàn bộ phần vừa chèn.
- Bản dịch dùng style **"Bản dịch Anh-Việt"**, sửa style này thì mọi bản dịch đổi theo.
- Chỉ chạy trên **Word cho Windows**.

## Các file

| File | Vai trò |
|---|---|
| `TuDienAnhViet.bas` | Mã nguồn macro |
| `anh-viet.tsv` | Từ điển gốc (~387.000 mục), dùng để tra từ — **bắt buộc** |
| `anh-viet-nghia.tsv` | Nghĩa ngắn theo từ loại, dùng để dịch — **bắt buộc** |
| `bo-sung.tsv` | Nghĩa tự thêm, ghi đè hai file trên |
| `mau-cau.tsv` | Mẫu câu (`there are` → có, `said that` → nói rằng…) |
| `test-cau.tsv`, `danh-gia-cau.tsv`, `scripts/` | Bộ kiểm tra cho người sửa macro |
| `anh-viet.jsonl`, `nghia-thong-dung.tsv`, `build_tudien.py` | Nguyên liệu và script build lại `anh-viet-nghia.tsv` |

## Sửa nghĩa bị dịch sai

Thêm dòng `từ<Tab>nghĩa` vào `bo-sung.tsv`, rồi chạy `NapLaiTuDien`:
```
board	n:hội đồng quản trị
fast	a:nhanh|r:nhanh
```
Mã từ loại: `n` danh từ, `v` động từ, `a` tính từ, `r` phó từ, `p` giới từ, `c` liên từ, `d` đại từ/hạn định từ. Muốn bị động dùng "bị" thay "được" thì thêm `b:1` vào nghĩa của động từ gốc, giữ nguyên các mã khác (`cancel	v:hủy|u:1|b:1`).

## Dành cho người sửa macro

Chạy bộ kiểm tra hồi quy (cần bật **Trust access to the VBA project object model** trong Macro Settings):
```powershell
powershell -ExecutionPolicy Bypass -File scripts\run-regression-tests.ps1            # test-cau.tsv
powershell -ExecutionPolicy Bypass -File scripts\run-regression-tests.ps1 -Holdout   # danh-gia-cau.tsv
```

Build lại nghĩa dịch sau khi sửa `nghia-thong-dung.tsv`:
```bash
python build_tudien.py anh-viet.jsonl anh-viet-nghia.tsv nghia-thong-dung.tsv
```

## Nguồn dữ liệu

- `anh-viet.tsv` / `anh-viet.jsonl`: bộ từ điển Anh–Việt (phổ thông, kinh tế, kỹ thuật). Bản quyền dữ liệu thuộc tác giả gốc.
- `nghia-thong-dung.tsv`: lớp nghĩa thông dụng biên soạn với sự hỗ trợ của Claude (Anthropic), danh sách từ dựa trên [`wordfreq`](https://github.com/rspeer/wordfreq), nghĩa chọn từ từ điển gốc.
