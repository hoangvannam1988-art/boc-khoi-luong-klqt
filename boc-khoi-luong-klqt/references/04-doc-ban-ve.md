# Đọc bản vẽ để lấy số

## 1. Nhận dạng loại file trước khi đọc

| Loại | Cách nhận | Cách đọc |
|---|---|---|
| PDF có lớp chữ | `pdftotext -layout file.pdf out.txt` ra được chữ, số | Đọc chữ để tìm tờ, tìm mã; vẫn **nhìn ảnh** trước khi lấy số |
| PDF nét vẽ, chữ đã phá thành nét (như bản hoàn công Công trình mẫu) | `pdftotext` ra rỗng hoặc chỉ có trang bìa | Chạy `scripts/render_pdf.ps1` → đọc ảnh PNG. Số nhỏ thì render lại `-Width 2400` cho trang đó |
| PDF scan ảnh | Mỗi trang là một ảnh JPEG lớn | Như trên. Số mờ → ghi mức T và hỏi |
| DWG | — | AutoCAD MCP mở bản vẽ, lưu ra DXF **tên mới**; đọc kích thước (dimension), đo diện tích đường bao kín |
| DXF | — | Đọc bằng ezdxf (thư viện đã có trên máy, qua vncad). Chữ tiếng Việt lỗi font (VNI, TCVN3) → giải mã trước khi tìm |
| Excel bảng thống kê thép | — | Đọc từng dòng; kiểm tổng từng đường kính khớp dòng tổng ghi dưới bảng |

Lệnh render (PowerShell):
```
powershell -ExecutionPolicy Bypass -File "<SKILL>\scripts\render_pdf.ps1" -Pdf "<file.pdf>" -Out "<thư mục tạm>" -Width 1400
```
Ảnh để ở **thư mục tạm** của phiên làm việc, không để trong thư mục hồ sơ dự án.

## 2. Thứ tự đọc một bộ hồ sơ

1. **Lập danh mục tờ:** số trang PDF → ký hiệu tờ (HC-01, KC-03…) → tên tờ. Ở bộ Công trình mẫu, trang PDF = ký hiệu tờ + 2 (2 trang bìa).
2. **Đọc ghi chú chung và thuyết minh:** mác bê tông, chiều dày lót, lớp bảo vệ, loại gạch, chiều dày trát.
3. **Mặt bằng → mặt cắt → chi tiết → bảng thống kê**, theo từng cấu kiện.
4. **Ghi mâu thuẫn ngay khi thấy**, kèm hai tờ và hai số. Ví dụ Công trình mẫu: HC-13 ghi dầm `D2-22X30`, mặt cắt HC-15 vẽ cao 350.
5. **Tìm cấu kiện ngoài tờ mang tên nó:** móng thang máy, bể phốt, hố ga, bể nước thường nằm ở tờ cấp thoát nước. Lanh tô, ô văng nằm ở mặt đứng hoặc chi tiết cửa.

## 3. Lấy số

- **Ưu tiên số ghi** (chuỗi kích thước, lưới trục, bảng thống kê) hơn số đo trên hình.
- **Cao độ, chiều cao:** theo mặt cắt kiến trúc. Ghi dạng `cốt trên − cốt dưới` (vd `"=3.9-0.35"`), cả hai cốt lấy trên cùng một mặt cắt.
- **Ô hai hệ kích thước:** chi tiết móng thường có cả kích thước bê tông và kích thước lót (lớn hơn 50–100 mm mỗi bên). Chỉ lấy đường bao **bê tông**.
- **Đường gióng có thể là của cấu kiện khác** (giằng chạy qua đài). Đo hiệu giữa hai đường bao bê tông.
- **Bảng thống kê thép:** chép từng thanh (số hiệu, Φ, dài 1 thanh, số thanh) bằng kiểu dòng `thep_thanh`, hoặc chép tổng kg từng Φ bằng kiểu `kg`. Khối lượng phải khớp dòng tổng dưới bảng (vd HC-18: Φ8 166,76 · Φ10 564,04 · Φ12 12,32 · Φ20 844,42 kg).
- **Hình bất quy tắc:** chia hình chữ nhật, hình thang, hình tam giác (có sẵn kiểu dòng); hình tròn dùng kiểu `tron` (π, không nhập 3,14).

## 4. Hồ sơ quyết toán, cải tạo

- Khối lượng phá dỡ, đục, gia cố thường **không có trên bản vẽ thiết kế**. Nguồn là bản vẽ hoàn công, biên bản nghiệm thu, nhật ký, ảnh hiện trường. Ghi số biên bản vào `nguon`.
- Hạng mục có trong hợp đồng nhưng không thi công: giữ dòng mục với khối lượng 0 và ghi chú, **không xoá** (để THKL so được với hợp đồng).
- Hạng mục phát sinh: đặt ở phần riêng cuối bảng, mỗi mục ghi căn cứ phát sinh.
