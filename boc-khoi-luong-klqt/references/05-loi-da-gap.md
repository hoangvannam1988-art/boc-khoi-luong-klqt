# Lỗi thật đã gặp — thêm mục mới sau mỗi công trình

Mỗi mục ghi: công trình · ngày · lỗi · hậu quả · cách bắt. Lỗi lặp lại được thì đưa thêm thành phép kiểm vào `scripts/` hoặc thành dòng nhắc vào `SKILL.md` mục 6.

## Công trình mẫu — soát bảng QT mẫu, sheet KLQT (2026-12-09)

Soát bằng `soat_klqt.py` cộng đối chiếu bản vẽ hoàn công. Chưa sửa gì trong file gốc. Các mục dưới đây là **đầu mối** cần người dùng xác nhận.

| # | Lỗi | Vị trí | Hậu quả | Cách bắt |
|---|---|---|---|---|
| 1 | Thép Φ20 (844,42 kg) nằm trong mục «đường kính ≤18mm» | mục 37, dòng 252 | Áp sai đơn giá nhóm đường kính | `soat_klqt.py` — thép sai nhóm |
| 2 | Thép cột, sàn, văng dồn hết vào mục «cốt thép xà dầm giằng»; mục 39 (thép cột), 46 (thép sàn) bằng 0 | mục 37 | Sai đơn giá nếu các mục khác giá | So bảng thống kê HC-18 theo cấu kiện |
| 3 | Bê tông và ván khuôn cột, sàn, văng nằm trong mục «xà dầm, giằng» | mục 36, 38 | Như trên | `soat_klqt.py` — cấu kiện khác loại trong mục dầm |
| 4 | Nhãn mặt bằng ghi dầm 22×30, mặt cắt vẽ cao 350; bảng tính lấy 350 nhưng không ghi đã chọn nguồn nào | HC-13 / HC-15 | Người kiểm hỏi lại | Đối chiếu hai nguồn kích thước |
| 5 | Tên dòng «Thành dầm ngoài cao 2500 mm» nhưng ô số 0,35 | dòng 264 | Nhãn chép sai — khó kiểm | `soat_klqt.py` — mm trong tên ≠ ô số |
| 6 | «Trừ cửa S2 (1000×1200 mm)» nhưng ô số 1 × 1,6 | dòng 324 | Nhãn hoặc số sai — cần xem bản vẽ | Như trên |
| 7 | Khối tầng mái vẫn ghi nhãn «Dầm tầng 2», «Dầm, sàn tầng 2» | dòng 244, 261 | Chép dòng mà quên sửa nhãn | Đọc lại nhãn theo nhóm tầng |
| 8 | Công thức `=G*F^0.5` (3,14 × √2,8 = 5,25 m²) ở mục cán mái | dòng 369 | Không giải thích được | `soat_klqt.py` — công thức I khác mẫu |
| 9 | Ghi chú «Hơn 3 m3 xây không biết ở đâu nữa» | L280 | Khối xây không truy được nguồn | Mỗi dòng phải có ký hiệu bản vẽ + trục |
| 10 | Nhiều mục xây, trát, ván khuôn không có ký hiệu bản vẽ nào | mục 8, 38, 48, 49 | Không dò ngược được | `soat_klqt.py` — dòng không truy được ký hiệu |
| 11 | Chiều cao cửa 2,61 gõ tay ở 42 dòng (xây, trát, gờ chỉ, cắt tường) | toàn sheet | Sửa một cửa phải sửa nhiều chỗ | Dùng một bảng cửa làm gốc |
| 12 | Láng nền quyết toán 181,3 m² so với hợp đồng 83 m² (218%) | THKL dòng 15 | Cần giải trình phát sinh | THKL — cảnh báo lệch >10% |
| 13 | Diện tích tròn dùng 3,14 | dòng 20, 61 | Sai số nhỏ | Dùng PI() hoặc kiểu dòng `tron` |

## Công trình mẫu — bóc độc lập từ HC-01…HC-45 vào file mẫu QT mẫu (2026-12-10)

Bóc lại toàn bộ KLQT từ bản vẽ (không dùng bản QT cũ), nối lại THKL!O. Soát chéo: phép tính, liên kết, thép khớp; còn lỗi chữ.

| # | Lỗi / bài học | Hậu quả | Cách bắt |
|---|---|---|---|
| 1 | Ô văn bản bắt đầu bằng «=» (vd nguồn «= mục 1») bị openpyxl ghi thành công thức | Excel báo file hỏng, phải sửa chữa | Không bắt đầu chuỗi chữ bằng «=» |
| 2 | Số tiền bằng chữ (THGT D182, GTQT B28) là chữ cứng của file mẫu, không tự đổi | Lệch với số | Sau khi tính lại phải viết lại bằng chữ |
| 3 | Ghi chú nội bộ («chờ xác nhận», «tạm áp») ghi ở cột K nằm trong vùng in | In ra hồ sơ gửi đi | Ghi chú nội bộ để cột M (ngoài vùng in) |
| 4 | Khu thang thông tầng tính theo mặt đứng HC-10 trùng với tường WC tính theo phòng HC-08 | Trùng ~10,9 m2 trát | Phòng nằm trong khu thang: chỉ tính mặt vách ngăn |
| 5 | Cổ móng tính tới mặt giằng trong khi giằng tính xuyên qua cổ | Trùng 0,176 m3 BT + VK | Cổ móng tính tới ĐÁY giằng |
| 6 | Hợp đồng có cặp mục cùng tên khác đơn giá — bản vẽ không chia được | Phải hỏi chủ đầu tư/người dùng | Dồn vào mục đầu, mục sau = 0, ghi chú chờ xác nhận |
| 7 | Mục tập kết vật tư dùng công thức `=G*F^0.5` với ô trống → QT = 0 dù giai đoạn trước đã thanh toán | Mất tiền hoặc bị thu hồi | soat_klqt — công thức I khác mẫu |
| 8 | Nhãn đơn vị THKL/THGT («100m2», «tấn») khác KLQT (m2, kg) trong khi đơn giá theo m2/kg | Người đọc nhân lệch 100–1000 lần | Đối chiếu đơn vị 3 sheet |
| 9 | Kiểm chứng: lam đúc HC-41 bóc được 84,98 md so với GĐ 84,99; thép HC-18, HC-43, HC-45 khớp tuyệt đối dòng tổng | — | Dùng làm phép kiểm skill |
