---
name: doc-ho-so-dia-chat
description: Đọc báo cáo khảo sát địa chất (KSĐC, file PDF – kể cả bản scan) và tổng hợp hố khoan, phân lớp, cao độ đáy lớp, mực nước ngầm, SPT, chỉ tiêu cơ lý (γ, γ', c, φ, E, IL...) vào file Excel theo mẫu tab "Hồ sơ địa chất" của ETABS Tool (D:\Tools\etabs_tool), có sheet KiemTra ghi nguồn / trang / chỗ suy luận / chỗ không đọc được. Dùng khi người dùng nhờ "đọc hồ sơ địa chất", "đọc báo cáo KSĐC", "tổng hợp địa chất ra Excel", "điền số liệu hố khoan vào file Excel", "nhập địa chất cho tool". Không tự bịa số: chỗ mờ / scan không đọc được thì để trống và cảnh báo.
---

# Đọc hồ sơ KSĐC → Excel hồ sơ địa chất (ETABS Tool)

Kết quả là file Excel **đúng mẫu tab Hồ sơ địa chất** (sheet HoKhoan, LopDat, SPT, HuongDan) để người dùng bấm
"Đọc từ Excel" trong tool. Thêm sheet **KiemTra** (đặt đầu tiên) ghi rõ nguồn từng nhóm số liệu và những chỗ cần
người dùng xử lý.

## Nguyên tắc bắt buộc (không có ngoại lệ)
1. **Không tự chế số.** Chỉ ghi giá trị đọc được rõ ràng trên hồ sơ. Chữ số mờ, bị che, nhòe, scan nghiêng, hai cách
   đọc đều hợp lý → để `null` trong JSON (ô trống trong Excel), trạng thái **KHÔNG ĐỌC ĐƯỢC**, và báo người dùng
   kèm số trang để họ đối chiếu bản gốc. Không nội suy từ hố khác, không lấy "giá trị điển hình", không đoán.
2. **Hồ sơ scan / mờ → cảnh báo ngay ở đầu câu trả lời**: nêu rõ trang nào là ảnh scan, trang nào đọc không chắc,
   mục nào bỏ trống. Phần lớn hồ sơ không đọc được thì dừng lại hỏi người dùng (xin bản rõ hơn / bản Excel của đơn vị
   khảo sát) thay vì điền một nửa.
3. **Mọi quy đổi / lựa chọn là suy luận** → ghi vào `checks` với trạng thái SUY LUẬN hoặc GIẢ ĐỊNH và nêu cơ sở
   (xem mục "Quy ước đã chốt").
4. **Ghi nguồn theo file gốc**: tên file PDF + số trang PDF (ghi "PDF n"; nếu đánh số in khác thì ghi cả hai).
5. **Nhắc người dùng kiểm tra lại**: câu trả lời chat luôn kết thúc bằng lời nhắc người ký duyệt đối chiếu số liệu với
   hồ sơ gốc trước khi dùng. Trong file Excel, lời nhắc nằm ở dòng 1 sheet KiemTra (script tự ghi).
6. Không sửa / di chuyển file KSĐC gốc. Tên file ra theo chuẩn công ty (CLAUDE.md toàn cục):
   chủ đề `HoSoDiaChat-KSDC`, sửa cùng ngày thì `_v02`..., bản cũ vào `_backup\`.
   Chưa rõ mã dự án hoặc thư mục lưu thì hỏi.

## Quy trình
### 1. Khảo sát file
```powershell
& "$env:USERPROFILE\Tools\markitdown-env\Scripts\markitdown.exe" "<file KSĐC.pdf>" -o "<scratchpad>\ksdc.md"
& "$env:USERPROFILE\Tools\markitdown-env\Scripts\python.exe" "$env:USERPROFILE\.claude\skills\doc-ho-so-dia-chat\scripts\kiem_tra_pdf.py" "<file KSĐC.pdf>" "<scratchpad>"
```
- `kiem_tra_pdf.py` liệt kê từng trang, số ký tự chữ, dòng đầu; đánh dấu trang **không có lớp chữ** (scan hoặc
  bản vẽ vector). Dựa vào dòng đầu để tìm: thuyết minh (mô tả lớp, mực nước), **hình trụ hố khoan**, **mặt cắt địa
  chất**, **bảng tổng hợp / bảng thống kê chỉ tiêu cơ lý**, phụ lục thí nghiệm.
- Text MarkItDown làm vỡ bảng (số SPT, chỉ tiêu dễ lệch dòng) → **chỉ dùng để định vị**, số liệu phải lấy từ ảnh trang
  hoặc text trang của pdfplumber và đối chiếu chéo.

### 2. Đọc từng nhóm số liệu (render ảnh trang để đọc)
```powershell
& "$env:USERPROFILE\Tools\markitdown-env\Scripts\python.exe" "...\scripts\kiem_tra_pdf.py" "<file.pdf>" "<scratchpad>" --pages 21-22,28 --dpi 150
```
Rồi dùng Read xem `p<n>.png`. Chữ nhỏ thì render lại `--dpi 220–300`. Khổ lớn (A3 ngang) chữ vẫn nhỏ thì đọc
`pdfplumber` `page.extract_text()` của trang đó (bảng thống kê Excel xuất PDF thường có lớp chữ, font VNI hiển thị lỗi
dấu nhưng **số vẫn đúng**) và đối chiếu với ảnh.

| Số liệu | Lấy ở đâu | Lưu ý |
|---|---|---|
| Tên hố, cao độ miệng hố | Hình trụ (đầu trang) | Ghi "giả định / dummy" → trạng thái GIẢ ĐỊNH, nhắc quy về hệ cao độ công trình |
| Mực nước ngầm | Hình trụ + thuyết minh "địa chất thủy văn" | Hồ sơ ghi theo độ sâu thì đổi sang cao độ: cao độ MNN = cao độ miệng − độ sâu |
| Phân lớp, cao độ đáy lớp | Hình trụ cột "Cao độ" / "Độ sâu" | Đổi độ sâu → cao độ: đáy = miệng − độ sâu đáy. Đối chiếu bảng "lớp này phân bố như sau" trong thuyết minh |
| SPT | Hình trụ: cột N và cột độ sâu thí nghiệm | Ghi N theo từng độ sâu; điểm đầu + bước đều thì dùng dạng danh sách N |
| γ, γ', c, φ, E, IL | Bảng thống kê chỉ tiêu cơ lý (ưu tiên), thuyết minh từng lớp | Đối chiếu hai nguồn; lệch nhau thì báo |

Đọc xong mỗi hố: kiểm tra tổng chiều dày = độ sâu hố khoan, cao độ đáy giảm dần, số điểm SPT = số lần TN trong bảng
khối lượng khảo sát.

### 3. Ghi file JSON số liệu (trong scratchpad)
Theo mẫu `mau-vi-du.json` cùng thư mục skill (số liệu minh họa):
- `layers`: khai một lần mỗi số hiệu lớp (chỉ tiêu dùng chung cho mọi hố); `holes[].layers`: `[số hiệu, cao độ đáy]`.
- φ ghi được dạng `"22°41'"`. Giá trị không đọc được: `null`. Không có trong hồ sơ: bỏ khóa (ô trống).
- `checks`: mỗi nhóm số liệu một dòng – `muc`, `gia_tri`, `nguon`, `trang`, `trang_thai` (OK / SUY LUẬN /
  GIẢ ĐỊNH / KHÔNG ĐỌC ĐƯỢC / THIẾU), `ghi_chu`. Script tự thêm dòng cho mọi giá trị `null`, điểm SPT `null`,
  chỉ tiêu móng đơn còn thiếu và lỗi kiểm tra của tool.

### 4. Dựng Excel
```powershell
& "D:\Tools\etabs_tool\.venv\Scripts\python.exe" "$env:USERPROFILE\.claude\skills\doc-ho-so-dia-chat\scripts\tao_excel_dia_chat.py" "<scratchpad>\so_lieu.json" "<thư mục dự án>\<tên file>.xlsx"
```
Script dùng chính `etabs_tool.core.geo` để xuất (đúng mẫu tool hiện hành), thêm sheet KiemTra, rồi **đọc lại bằng
tool** để kiểm tra khứ hồi và in danh sách mục cần người dùng xử lý. Mở file cho người dùng sau khi tạo.

### 5. Trả lời người dùng
1. Cảnh báo (nếu có) lên đầu: trang scan / mờ, mục KHÔNG ĐỌC ĐƯỢC, mục THIẾU.
2. Bảng tóm tắt: hố khoan – miệng – MNN – cao độ đáy từng lớp; bảng chỉ tiêu từng lớp (có đơn vị).
3. Danh sách SUY LUẬN / GIẢ ĐỊNH kèm cơ sở.
4. Đường dẫn file, và nhắc: **người ký duyệt kiểm tra lại số liệu với hồ sơ gốc trước khi sử dụng.**

## Quy ước đã chốt với người dùng (04/12/2026)
- **E** = Eo(100-200) mô đun tổng biến dạng quy đổi hiện trường (không dùng E100-200 trong phòng – chưa nhân β, mk).
  Hồ sơ chỉ có E trong phòng thì ghi E đó, trạng thái SUY LUẬN, nêu rõ chưa quy đổi. Đơn vị kN/m² (= kPa).
- **cII, φII / cI, φI** lấy từ dòng giá trị tính toán của bảng thống kê (TTGH II / TTGH I). Lớp ít mẫu, báo cáo chỉ có
  giá trị tiêu chuẩn: cII, φII = giá trị tiêu chuẩn (suy luận: TTGH II lấy γg = 1); cI, φI **để trống** (tool coi là
  0, thiên an toàn) – trạng thái THIẾU.
- **γ'**: lấy dung trọng đẩy nổi trong bảng; không có thì để trống (tool tự lấy γ − 10 kN/m³).
- **Rời / dính (10304)** theo tên đất: cát, sỏi, cát san lấp = đất rời; sét, á sét, á cát, bùn = đất dính.
- **Loại đất Bảng 2 (9362)**: cát theo cỡ hạt (thô, vừa / mịn / bụi ẩm–bão hòa); đất loại sét theo IL
  (≤ 0,25 / 0,25–0,5 / > 0,5). Khóa: coarse, fine, silt_dry, silt_wet, clay1, clay2, clay3, loose.
- **Loại cát** (tho / min / bui) chỉ ghi cho đất rời; đất dính bỏ khóa `sand`. Đất san lấp: `special: "fill"`.
- **Thấu kính mỏng** không có chỉ tiêu: gộp vào lớp kề bên có chỉ tiêu yếu hơn, ghi vào `note` của hố và `checks`
  (SUY LUẬN).
- **Ký hiệu in lỗi** (vd. "04°60'"): hiểu theo nghĩa hợp lý duy nhất (5°00'), ghi SUY LUẬN; có hơn một cách hiểu thì
  để `null` và hỏi.

## Liên quan
- Tool: `D:\Tools\etabs_tool` – tab Hồ sơ địa chất (`core/geo.py`, `ui/geo_tab.py`); mẫu Excel do
  `geo.export_xlsx` sinh ra – mẫu tool thay đổi thì script tự theo vì dùng chung hàm.
- Tính móng / cọc từ số liệu này: skill `rc-design-tcvn`.
