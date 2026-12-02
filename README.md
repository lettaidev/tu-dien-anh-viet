# Từ điển Anh – Việt offline cho Microsoft Word

> [!CAUTION]
> ## ⚠️ LƯU Ý: CHỈ ĐỂ THAM KHẢO – DÙNG THÌ TỰ CHỊU TRÁCH NHIỆM
> - Cài thử thôi nhé , gần thi thì cài lại. Đang update thuật toán.
> - **Mới code xong, chưa test hết các trường hợp**, nên dễ lỗi.
> - Dịch **100% dựa trên từ điển + Word**: **không model, không Internet, không AI**. Vì không phải mô hình được huấn luyện nên **dịch sẽ hơi ngu và vẫn sai nghĩa** ở nhiều chỗ. Chỉ hợp với ai cần đọc hiểu đại ý. Hiểu ý thì vẫn ngon nhé , nhớ có chút tiếng anh chuyên nghành ví dụ như mấy từ kiểu "handle requests" , response ...vv thì hiểu thôi. 
> - Lúc dịch thì nhớ nhìn cả tiếng anh nhé , tức là nhìn cả anh cả việt thì cải thiện được tính chính xác khá cao.
> - Éc đã cố tối ưu nhưng nó vẫn dịch nhiều câu khá ngu, nếu dịch theo case study , để hiểu đề thì vẫn khá tốt. Còn dịch như tả cảnh thì **mơ hồ , hơi ngu tí :v** vì bản chất nó là word by word kèm theo thuật toán  . Đã thử tìm cách chạy model dịch ở word nhưng ko đc , kiểu gì cũng cần 1 cái back end python để chạy model , mà cái này thì sợ vi phạm quy chế thi. Hoặc do ngu chưa tìm ra :v. 
> - **Chưa test trên mọi bản Office**: bản bản quyền, bản lậu, bản cũ… có thể chạy lỗi.
> - Làm cho **mục đích cá nhân**. **Không chịu trách nhiệm** nếu có lỗi hay bất kỳ vấn đề gì: bị bắt lỗi khi dùng, Office tự nhiên lỗi lúc đang thi .....
> - **Nếu muốn dùng thì gần tới ngày thi hãy clone và cài lại**, vì lúc đó có thể đã update thêm thuật toán dịch. 
> - **Dùng thì nhớ cài và test trước** trên máy của mình cho chắc chạy được,để tới lúc thi mới cài thì khó :v
> - Ai hiểu rõ mình đang làm gì thì cứ tham khảo và dùng. Còn cái repo này mình làm mục đích mình  dùng.
> - À còn có mấy cái phím tắt đó , không biết nó có ảnh hưởng gì tới PEA client không , vì không debug đc. Vì thế nên nếu muốn an toàn hơn thì có thể chọn đoạn văn bản rồi alt+f8 sẽ hiện menu để dịch. 
> - Từ điển tầm gần 400k từ thế nên không biết máy yếu có sao không :))) 
> - Readme gen bừa nên khá lung tung. 
## Demo dịch

Bôi đen đoạn tiếng Anh → `Ctrl+Alt+Shift+D` → bản dịch (chữ xanh, in nghiêng) chèn ngay dưới đoạn gốc:

![Demo dịch Anh – Việt trong Word](demo.png)

*Dịch theo từ điển nên đọc hiểu được đại ý, nhưng câu văn còn cứng và có chỗ sai nghĩa (ví dụ "The board" → "Bảng" thay vì "Ban giám đốc", "commissioned" → "được ủy quyền" thay vì "đặt làm").*

Bộ macro VBA giúp **tra từ và dịch Anh → Việt ngay trong Microsoft Word**, chạy hoàn toàn **offline**. Macro chỉ tra trong các file từ điển đi kèm, không gọi Internet hay mô hình AI nào khi chạy.

Bôi đen một đoạn tiếng Anh, bấm `Ctrl+Alt+Shift+D`, bản dịch sẽ xuất hiện ngay bên dưới từng đoạn:

> **The CSOS must serve five distinct user groups. Customers need to browse and search an extensive product catalogue…**
>
> *CSOS phải phục vụ năm nhóm người dùng riêng biệt. Khách hàng cần duyệt xem và tìm kiếm mục lục sản phẩm rộng rãi…*

> ⚠️ Đây là **dịch theo từ điển**, không phải dịch máy bằng mô hình ngôn ngữ. Kết quả giúp đọc hiểu nhanh, chưa phải bản dịch hoàn chỉnh.

---

## Tính năng

| Phím tắt | Macro | Chức năng |
|---|---|---|
| `Ctrl+Alt+Shift+D` | `DichVanBan` | Dịch đoạn đang chọn, hoặc đoạn đặt con trỏ, rồi **chèn bản dịch ngay dưới từng đoạn** |
| `Ctrl+Alt+Shift+X` | `XoaBanDich` | Xóa mọi bản dịch đã chèn trong tài liệu |
| `Ctrl+Alt+Shift+A` | `DichCaTaiLieu` | Dịch cả tài liệu ra một tài liệu mới (song ngữ) |
| `Ctrl+Alt+Shift+T` | `TraTu` | Tra từ / cụm từ: phiên âm, từ loại, nghĩa, ví dụ, thành ngữ |
| `Ctrl+Alt+Shift+C` | `ChuThichTu` | Gắn comment ghi nghĩa vào từ đang chọn |
| `Ctrl+Alt+Shift+B` | `BangTuVung` | Lập bảng từ vựng (Từ / Phiên âm / Nghĩa) cho đoạn chọn hoặc cả tài liệu |
| – | `CaiDatPhimTat` | Gán các phím tắt trên |
| – | `NapLaiTuDien` | Nạp lại file từ điển sau khi sửa |
| – | `KiemTraDich` | Chạy bộ câu kiểm tra `test-cau.tsv`, báo số câu đạt (dành cho người sửa macro) |

Một vài chi tiết:
- Bản dịch chèn vào tài liệu dùng kiểu đoạn **"Bản dịch Anh-Việt"** (in nghiêng, màu xanh). Đổi kiểu này trong Styles thì mọi bản dịch đổi theo.
- Nhấn **Ctrl+Z một lần** là gỡ toàn bộ phần vừa chèn.
- Hộp thoại hiển thị đúng tiếng Việt trên mọi bảng mã Windows, vì macro gọi trực tiếp `MessageBoxW`.

## Cách dịch hoạt động

1. **Mở rộng viết tắt**: `can't` → can not, `don’t` → do not, `they're` → they are, `it's` → it is (cả dấu nháy thẳng `'` lẫn nháy cong `’` mà Word tự đổi). `'s` sở hữu (`company's`) giữ nguyên.
2. **Tách từ**: nhận diện từ, số, từ có gạch nối (`third-party`).
3. **Ghép cụm dài nhất** có trong từ điển: `look up` → tra cứu, `board of directors` → ban giám đốc, `out of stock` → hết hàng.
4. **Đưa về dạng gốc**: `running` → run, `studies` → study, `went` → go. Dạng đã chia có sẵn nghĩa riêng vẫn giữ được nghĩa động từ của từ gốc: `arrested` (bị bắt) dùng làm động từ → bắt giữ, `works` (tác phẩm) → làm việc, `exports` → xuất khẩu.
5. **Đoán từ loại** dựa vào từ đứng cạnh. Sau *the / a* là danh từ hoặc tính từ, sau *to / has / will* là động từ. Macro cũng nhận ra chuỗi động từ ("need to browse…, view…, add…, and track…") và các vế song song ("browse **and** search").
6. **Chọn nghĩa thông dụng theo từ loại**: `order` là danh từ → đơn hàng, là động từ → đặt hàng.
7. **So sánh, nhấn mạnh**: `quieter` → yên tĩnh hơn, `the smartest` → thông minh nhất, `more expensive than` → đắt hơn, `the most popular` → phổ biến nhất, `a really fast connection` → kết nối thực sự nhanh.
8. **Mẫu câu** (`mau-cau.tsv`, tự sửa được): `There are three options` → Có ba tùy chọn, `said that` → nói rằng, `the customer who …` → bỏ "ai", `It is important to …` → Điều quan trọng là …, `as fast as` → nhanh như, `not only … but also` → không chỉ … mà còn, `used to work` → từng làm việc. **Câu hỏi có/không**: `Do you have an account?` → Bạn có tài khoản không?, `Can you help me?` → Bạn có thể giúp tôi không?
9. **Xử lý chuỗi trợ động từ** cả cụm: `has outgrown` → đã lớn hơn, `is running` → đang chạy, `has not been shipped` → chưa được vận chuyển, `is being developed` → đang được phát triển, `can't order` → không thể đặt hàng, `will have been fixed` → sẽ được …, `in 2022` → vào năm 2022. Động từ mang nghĩa bất lợi dùng **"bị"**: `were fired` → bị sa thải, `was cancelled` → bị hủy. Không lặp chữ: `had bought` → đã mua (không còn "đã đã"). **Quá khứ đơn chủ động thêm "đã"**: `announced` → đã thông báo, `went` → đã đi, `Police arrested two men` → Cảnh sát đã bắt giữ hai đàn ông. Bị động vẫn giữ "bị/được", kể cả vế sau *and/or*: `were arrested` → bị bắt, `were opened and damaged` → được mở và bị hư hỏng.
10. **Đảo cụm danh từ** theo trật tự tiếng Việt: `registered customers` → khách hàng đã đăng ký, `its mobile app` → ứng dụng di động của nó.
11. **Giữ nguyên tên riêng** (`Ho Chi Minh City`, `StyleHub`, `Tết`). Cụm viết hoa gồm toàn từ thông dụng thì vẫn được dịch: `Customer Support Agents` → nhân viên hỗ trợ khách hàng.

## Các file

| File | Vai trò | Macro có đọc khi chạy? |
|---|---|---|
| `TuDienAnhViet.bas` | Mã nguồn macro VBA, Import vào Word | – |
| `anh-viet.tsv` | Từ điển gốc (~387.000 mục): nghĩa đầy đủ, phiên âm, ví dụ, thành ngữ. Dùng cho TraTu / ChuThichTu / BangTuVung | ✅ bắt buộc |
| `anh-viet-nghia.tsv` | Nghĩa ngắn theo từ loại để dịch, đã gộp lớp nghĩa thông dụng | ✅ bắt buộc cho DichVanBan |
| `bo-sung.tsv` | Nghĩa ưu tiên do bạn tự sửa, ghi đè lên hai file trên | ✅ tùy chọn |
| `mau-cau.tsv` | Mẫu câu (there are → có, said that → nói rằng…), tự thêm được | ✅ tùy chọn |
| `test-cau.tsv` | Bộ câu kiểm tra hồi quy cho `KiemTraDich` | chỉ khi chạy KiemTraDich |
| `danh-gia-cau.tsv` | Bộ đánh giá đã chấm A/B/C để đo tỉ lệ dịch sai nghĩa | ❌ |
| `scripts/run-regression-tests.ps1` | Chạy `test-cau.tsv` (hoặc `danh-gia-cau.tsv` với `-Holdout`) trong Word ẩn (dành cho người sửa macro) | ❌ |
| `nghia-thong-dung.tsv` | Lớp nghĩa thông dụng cho ~17.000 từ / cụm từ (nguyên liệu để build) | ❌ |
| `anh-viet.jsonl` | Từ điển gốc dạng JSON Lines (nguyên liệu để build) | ❌ |
| `build_tudien.py` | Script tạo lại `anh-viet-nghia.tsv` | ❌ |

## Cài đặt

1. Tải repo về (Code → Download ZIP), giải nén vào một thư mục, ví dụ `D:\TuDien\`.
2. Mở Word, nhấn `Alt+F11` để mở trình soạn VBA.
3. Ở khung bên trái chọn **Normal**, rồi vào **File → Import File…** và chọn `TuDienAnhViet.bas`.
4. Mở module `TuDienAnhViet`, sửa đường dẫn ở đầu file cho đúng thư mục của bạn:
   ```vb
   Private Const DUONG_DAN_TU_DIEN As String = "D:\TuDien\anh-viet.tsv"
   ```
   Nếu đường dẫn sai, lần chạy đầu macro sẽ hỏi để bạn chọn file.
5. Đóng VBA, nhấn `Alt+F8` rồi chạy **`CaiDatPhimTat`** để gán phím tắt.
6. Nếu Word chặn macro: **File → Options → Trust Center → Trust Center Settings → Macro Settings** → cho phép macro.

Lần đầu dùng mất vài giây để nạp từ điển vào bộ nhớ. Các lần sau chạy ngay cho đến khi đóng Word.

> **Lưu ý:** hãy Import file `.bas`, đừng copy rồi dán code vào cửa sổ. Dòng `Attribute VB_Name` đầu file chỉ hợp lệ khi Import.

## Tùy chỉnh

### Sửa nghĩa của một từ (nhanh nhất)
Thêm một dòng vào `bo-sung.tsv` theo dạng `từ<Tab>nghĩa`, rồi chạy macro `NapLaiTuDien`:
```
board	n:hội đồng quản trị
fast	a:nhanh|r:nhanh
be able to	v:có thể
```
Mã từ loại: `n` danh từ, `v` / `vt` / `vi` động từ, `a` tính từ, `r` phó từ, `p` giới từ, `c` liên từ, `d` đại từ / hạn định từ. Nếu không ghi mã, macro coi nghĩa đó là không rõ từ loại.

### Động từ mang nghĩa bất lợi ("bị" thay "được")
Thêm mã `b:1` vào nghĩa của **động từ gốc** trong `bo-sung.tsv` (giữ nguyên các nghĩa khác), rồi chạy `NapLaiTuDien`:
```
cancel	v:hủy|u:1|b:1
```
Khi đó `was cancelled` → bị hủy. Động từ mà dạng quá khứ đã có nghĩa bắt đầu bằng "bị" (`fired` → bị sa thải) thì không cần thêm.

### Thêm mẫu câu
Mỗi dòng trong `mau-cau.tsv` là một mẫu, chạy `NapLaiTuDien` sau khi sửa, không cần sửa code:
```
@BE	am is are was were be been being
^there @BE	có|-
as {A} as	-|=|như
```
- Cột 1 là các ô cần khớp, cách nhau dấu cách: một từ (nhiều từ thay thế nhau ghi `who|which`), `@TÊN` (một từ thuộc lớp từ khai báo bằng dòng `@TÊN<Tab>từ từ từ`), hoặc `{N}` `{V}` `{A}` `{AUX}` `{PRON}` (theo từ loại macro đoán). Thêm `^` trước ô đầu (`^there @BE`) nếu ô đó phải đứng đầu câu.
- Cột 2 là đầu ra của từng ô, cách nhau `|`: chữ tiếng Việt thay bản dịch, `-` bỏ từ đó, `=` giữ bản dịch hiện có.
- Macro quét câu từ trái sang phải. Tại mỗi vị trí, mẫu đứng trước trong file được ưu tiên, nên hãy viết mẫu cụ thể trước mẫu chung.

### Kiểm tra sau khi sửa
`test-cau.tsv` chứa các câu mẫu dạng `nhóm<Tab>câu tiếng Anh<Tab>bản dịch mong đợi` (nhiều đáp án cách nhau `|`). Chạy macro **`KiemTraDich`** để xem bao nhiêu câu còn đúng, chi tiết ghi ở `ket-qua-kiem-tra.txt`. Nhóm `da-biet-loi` là các câu còn dịch sai đã biết, không tính.

Người sửa macro có thể chạy tự động bằng PowerShell (cần bật một lần **File → Options → Trust Center → Trust Center Settings → Macro Settings → Trust access to the VBA project object model**):
```powershell
powershell -ExecutionPolicy Bypass -File scripts\run-regression-tests.ps1            # tất cả
powershell -ExecutionPolicy Bypass -File scripts\run-regression-tests.ps1 -Group co-ban
powershell -ExecutionPolicy Bypass -File scripts\run-regression-tests.ps1 -Holdout   # bộ đánh giá
```

`danh-gia-cau.tsv` là **bộ đánh giá** gồm 120 câu chưa từng dùng để sửa luật (văn bản nghiệp vụ + học thuật/IELTS), mỗi câu có bản dịch lúc chấm và mức **A** (đúng nghĩa) / **B** (hiểu đại ý, câu cứng) / **C** (sai nghĩa). `-Holdout` in số câu A/B/C, tỉ lệ C, và liệt kê câu có bản dịch đã đổi (`?`) để chấm lại rồi cập nhật cột 3–4. Không chép câu nào từ bộ này sang `test-cau.tsv`.

### Sửa lớp nghĩa thông dụng
Sửa `nghia-thong-dung.tsv` (dòng `cụm từ<Tab>-` nghĩa là **không** ghép cụm đó khi dịch), rồi build lại:
```bash
python build_tudien.py anh-viet.jsonl anh-viet-nghia.tsv nghia-thong-dung.tsv
```

### Tùy chọn ở đầu macro
| Hằng số | Ý nghĩa |
|---|---|
| `CACH_HIEN_BAN_DICH` | `1` = chèn ngay dưới từng đoạn (mặc định), `2` = xem trước trong hộp thoại rồi hỏi có chèn không |
| `HIEN_BAN_GOC` | `DichCaTaiLieu` có in câu gốc phía trên bản dịch hay không |
| `CUM_TOI_DA` | Số từ tối đa của một cụm khi ghép (mặc định 5) |

## Giới hạn

- Dịch **theo từ điển và quy tắc**, không hiểu ngữ nghĩa. Câu ra đọc hiểu được nhưng chưa tự nhiên như người dịch.
- Mỗi từ loại chỉ có **một nghĩa mặc định**, nên từ đa nghĩa có lúc chọn sai theo ngữ cảnh (`board` → "bảng"). Sửa bằng `bo-sung.tsv`.
- Chỉ dịch **Anh → Việt**.
- Mẫu câu chỉ khớp các từ **liền nhau** trong một câu ngắn: mệnh đề lồng nhau, mệnh đề quan hệ dài, `that` sau động từ chưa có trong lớp `@NOI` vẫn dịch từng từ.
- Từ viết hoa đầu câu vẫn được dịch như từ thường (`Apple released…` → "Táo đã phát hành…").
- Tính từ dạng *-ed* sau *be* có lúc bị hiểu là bị động (`he was tired` → "được mệt"). Phân từ đứng sau danh từ cũng nhận "đã" (`water used in…` → "nước đã sử dụng"). Bị động với *get* chưa gọn (`he got fired` → "đã nhận được bị sa thải").
- `'d` luôn hiểu là *would* (`I'd finished` → sẽ…), `he's` luôn là *he is*; `let's` không đổi. `’s` sở hữu bằng nháy cong (`company’s`) chưa dịch.
- Một số cụm có sẵn trong từ điển nuốt mất động từ (`order received` → "đơn đặt hàng nhận được").
- Chạy trên **Word cho Windows** (dùng `ADODB.Stream`, `Scripting.Dictionary` và Windows API).

## Nguồn dữ liệu

- `anh-viet.tsv` / `anh-viet.jsonl`: bộ từ điển Anh–Việt (từ điển phổ thông kèm các phần chuyên ngành kinh tế, kỹ thuật). Bản quyền dữ liệu thuộc về tác giả gốc của bộ từ điển.
- `nghia-thong-dung.tsv`: lớp nghĩa thông dụng được biên soạn với sự hỗ trợ của Claude (Anthropic). Danh sách từ dựa trên tần suất từ tiếng Anh của thư viện [`wordfreq`](https://github.com/rspeer/wordfreq), và nghĩa được chọn dựa trên các nghĩa có sẵn trong từ điển gốc.
