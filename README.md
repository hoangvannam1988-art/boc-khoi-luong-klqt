# Skill bóc khối lượng xây dựng theo mẫu KLQT (cho Claude Code)

Skill giúp Claude bóc khối lượng xây dựng từ bản vẽ (PDF, ảnh, DWG/DXF) và xuất ra Excel
theo mẫu «Bảng tính toán, đo bóc khối lượng» (sheet KLQT): TT · Ký hiệu bản vẽ · Nội dung
công việc · Đơn vị · Số bộ phận giống nhau · Dài · Rộng · Cao · KL một bộ phận · KL toàn bộ ·
Ghi chú. Kèm sheet tổng hợp THKL (so với hợp đồng) và sheet KIỂM TRA tự động.

Dùng được cả để **soát** một bảng KLQT có sẵn của nhà thầu, tư vấn trước khi ký.

## Cài đặt

1. Tải kho này về (nút **Code → Download ZIP**), giải nén.
2. Chép thư mục `boc-khoi-luong-klqt` vào thư mục skill của Claude Code:
   - Windows: `C:\Users\<tên máy>\.claude\skills\`
   - macOS / Linux: `~/.claude/skills/`
3. Cài thư viện Python cần dùng: `pip install openpyxl`
4. Mở Claude Code, nói «bóc khối lượng theo mẫu KLQT từ bản vẽ này».

## Cấu trúc

| Thư mục / file | Nội dung |
|---|---|
| `SKILL.md` | Quy trình bóc, quy tắc an toàn, định dạng file JSON đầu vào |
| `references/` | Quy tắc đo từng công tác, ma trận công tác liên quan, phép kiểm, lỗi đã gặp |
| `scripts/xuat_klqt.py` | Từ JSON → Excel KLQT có công thức SUBTOTAL / PRODUCT |
| `scripts/soat_klqt.py` | Soát một file KLQT có sẵn, xuất báo cáo lỗi |
| `scripts/render_pdf.ps1` | Chuyển trang PDF bản vẽ thành ảnh (Windows) |
| `assets/vi-du-cong-trinh-mau.json` | Ví dụ đầu vào |

## Lưu ý

- Khối lượng do AI bóc **phải được người có chuyên môn kiểm tra** trước khi dùng vào hồ sơ.
- Skill không tự đặt đơn giá, hệ số; chỗ thiếu cơ sở sẽ ghi «tạm» và hỏi lại người dùng.
