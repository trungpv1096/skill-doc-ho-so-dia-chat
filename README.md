# skill-doc-ho-so-dia-chat

Skill cho Claude Code: đọc **báo cáo khảo sát địa chất (KSĐC)** dạng PDF, kể cả bản scan, rồi tổng hợp hố khoan,
phân lớp, cao độ đáy lớp, mực nước ngầm, SPT và chỉ tiêu cơ lý (γ, γ', c, φ, E, IL...) vào **file Excel theo mẫu tab
"Hồ sơ địa chất" của ETABS Tool**.

Nguyên tắc chính:
- **Không tự chế số.** Chỗ mờ / scan không đọc được để trống, ghi trạng thái `KHÔNG ĐỌC ĐƯỢC` kèm số trang và cảnh báo
  người dùng.
- File Excel có sheet **KiemTra** ghi nguồn, trang, chỗ suy luận / giả định / thiếu, và lời nhắc người dùng đối chiếu
  lại với hồ sơ gốc trước khi sử dụng.

## Cấu trúc
| File | Nội dung |
|---|---|
| `SKILL.md` | Quy trình đọc hồ sơ, nguyên tắc bắt buộc, quy ước quy đổi chỉ tiêu |
| `scripts/kiem_tra_pdf.py` | Liệt kê trang PDF, đánh dấu trang không có lớp chữ (scan / bản vẽ), render trang ra PNG |
| `scripts/tao_excel_dia_chat.py` | JSON số liệu → Excel mẫu tool + sheet KiemTra, đọc lại bằng tool để kiểm tra |
| `mau-vi-du.json` | Ví dụ JSON số liệu (số liệu minh họa) |

## Cài đặt
Chép thư mục repo vào `%USERPROFILE%\.claude\skills\doc-ho-so-dia-chat\`.

Yêu cầu trên máy:
- [MarkItDown](https://github.com/microsoft/markitdown) trong venv `%USERPROFILE%\Tools\markitdown-env` (có `pdfplumber`,
  `pypdfium2`) – dùng cho `kiem_tra_pdf.py`.
- ETABS Tool tại `D:\Tools\etabs_tool` (venv `.venv`, có `openpyxl`) – `tao_excel_dia_chat.py` dùng
  `etabs_tool.core.geo` để xuất đúng mẫu Excel. Đường dẫn khác thì sửa hằng `TOOL` đầu script và các lệnh trong `SKILL.md`.

## Lưu ý
Kết quả chỉ mang tính tham khảo; người ký duyệt phải kiểm tra lại số liệu với hồ sơ khảo sát gốc trước khi sử dụng.
