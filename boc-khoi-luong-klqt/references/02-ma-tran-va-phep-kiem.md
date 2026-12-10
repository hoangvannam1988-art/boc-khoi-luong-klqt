# Ma trận sinh công tác và phép kiểm bằng số

## 1. Ma trận sinh công tác — chống sót

Mỗi cấu kiện vật lý đã đếm được PHẢI sinh đủ công tác ở cột «Bắt buộc». Thiếu một công tác là sót việc — loại lỗi khó thấy nhất vì không có số nào sai, chỉ có số thiếu.

| Cấu kiện | Bắt buộc | Có điều kiện | Ghi chú |
|---|---|---|---|
| Móng, đài cọc | Đào · lót · bê tông · ván khuôn · cốt thép · lấp · vận chuyển đất thừa | Đập đầu cọc · chống thấm · xây móng gạch | Không có lót thì không có đào → kiểm cặp |
| Cổ cột | Bê tông · ván khuôn · cốt thép | Trát (nếu lộ trên nền) | Hay sót vì không có tờ riêng |
| Giằng móng, đà kiềng | Đào rãnh · lót · bê tông · ván khuôn · cốt thép · lấp | Ván khuôn đáy (nếu treo) | Chỉ trừ móng HOẶC cổ cột, không trừ cả hai |
| Cột | Bê tông · ván khuôn · cốt thép | Trát cột · bả sơn (nếu lộ) | Chiều cao đi cặp với quy ước dầm |
| Dầm | Bê tông · ván khuôn · cốt thép | Trát dầm lộ · bả sơn | Chiều cao tiết diện đi cặp với quy ước sàn |
| Sàn, mái BTCT | Bê tông · ván khuôn · cốt thép · hoàn thiện mặt trên (láng / lát) | Trát trần + sơn trần HOẶC trần thạch cao · chống thấm (mái, WC, ban công) | Dòng trừ ô trống phải trừ cả thép |
| Cầu thang | Bê tông · ván khuôn · cốt thép · trát đáy · bả sơn · lát / ốp bậc · lan can tay vịn | Đá bậc, mũi bậc | Chiều dài nghiêng, không phải chiều dài mặt bằng |
| Tường xây | Xây · trát mặt 1 · trát mặt 2 · bả sơn hoặc ốp | Lanh tô · giằng tường · giàn giáo (tường ngoài) | Tường giáp nhà bên chỉ trát 1 mặt |
| Ô cửa (mỗi ô) | Trừ xây · trừ trát 2 mặt · trừ sơn / ốp · gờ chỉ hoặc má cửa · cửa (m²) · phụ kiện (bộ) | Lanh tô · bậu cửa · cắt tường (cải tạo) | Một ô mở chỉ trừ tường MỘT lần dù có hai bộ cửa |
| Phòng (mỗi phòng) | Láng hoặc lát nền · trát tường · bả sơn tường · trần (trát + sơn hoặc thạch cao) | Len chân tường · ốp tường · chống thấm (WC, bếp) | Σ diện tích phòng + tường chiếm chỗ ≈ diện tích sàn |
| Mái | Kết cấu mái (BTCT hoặc khung) · lợp hoặc chống thấm · thoát nước mái | Xà gồ, li tô · chống nóng · sê nô · giàn giáo | Diện tích lợp theo mặt nghiêng |
| Phá dỡ (mỗi vị trí cải tạo) | Tháo / phá / đục · vận chuyển phế thải · làm lại phần bị ảnh hưởng (trát, láng, sơn…) | Gia cố chống tạm · cắt tường · khoan cấy thép | Đục bao nhiêu thì trát lại bấy nhiêu, lệch phải giải thích |
| Bể phốt, bể nước, hố ga | Đào · lót · bê tông đáy, thành, nắp · ván khuôn · cốt thép · trát · chống thấm · lấp | Vách ngăn xây · nắp thăm · ống, phụ kiện | Tờ chi tiết thường nằm ở bộ cấp thoát nước |

## 2. Phép kiểm bằng số — chạy trước khi giao

Nằm trong ngưỡng KHÔNG chứng minh là đúng. Ra ngoài ngưỡng thì BẮT BUỘC truy đến cấu kiện cụ thể, không chỉnh tổng cho khớp. `xuat_klqt.py` tự làm các phép 4, 6, 7, 12, 13, 14, 15 (một phần); các phép còn lại tự làm bằng tay hoặc bằng công thức.

| # | Phép kiểm | Cách làm | Ngưỡng | Bắt được lỗi gì |
|---|---|---|---|---|
| 1 | Cân bằng đất | Đào − lấp − Σ thể tích kết cấu dưới mặt đất tự nhiên − đất thừa (đã quy đổi) = 0 | ≠ 0 | Lấp theo kiểu 2/3 khối đào; quên trừ khối bê tông ngầm |
| 2 | Cân bằng diện tích sàn | Σ diện tích phòng thông thủy + diện tích tường chiếm chỗ ≈ diện tích sàn phủ bì | lệch > 1% | Sót phòng, đo trùng hành lang |
| 3 | Lát / láng so với sàn | Σ lát + láng ≤ diện tích sàn thông thủy; tỷ lệ lọt lòng / sàn BTCT 0,85–0,92 | > 1,00 là sai chắc chắn | Lát trùng, cộng nhầm tầng |
| 4 | Ván khuôn / bê tông theo cấu kiện | Cột a×b: 2(a+b)/(a·b) m²/m³ (220×220 → 18,2). Sàn dày t: ≈ 1/t (100 mm → 10). Dầm: (2h + b)/(b·h) | lệch > 10% | Gộp ván khuôn cột, sàn vào mục dầm; tính trùng đáy dầm |
| 5 | Thép khớp bảng thống kê | Σ thép theo từng đường kính trong bảng tính = tổng ghi trên bảng thống kê | lệch > 1 kg | Công trình mẫu khớp đúng HC-18: Φ8 166,76 · Φ10 564,04 · Φ12 12,32 · Φ20 844,42 kg |
| 6 | Thép đúng nhóm định mức | Mỗi đường kính vào đúng nhóm ≤10 / ≤18 / >18 mm, đúng cấu kiện | Bất kỳ sai nhóm | Công trình mẫu: Φ20 đang nằm trong mục «≤18 mm» |
| 7 | Hàm lượng thép theo nhóm cấu kiện | kg thép ÷ m³ bê tông, tính riêng móng / cột / dầm / sàn / thang | Ra ngoài dải kinh nghiệm → truy | Công trình mẫu: 1.587 kg ÷ 7,93 m³ ≈ 200 kg/m³ (cấu kiện nhỏ nên cao — cần xem theo từng nhóm) |
| 8 | Xây ↔ trát | Trát trong + trát ngoài ≈ 2 × (thể tích xây ÷ chiều dày) − 2 × diện tích cửa (trừ tường giáp nhà bên chỉ 1 mặt) | lệch > 5% | Trát thiếu mặt, trừ cửa thiếu |
| 9 | Sơn ↔ trát ↔ ốp | Sơn trong = trát trong + trát trần/cột/dầm − ốp ± trần | ≠ | Sơn lên phần đã ốp |
| 10 | Cửa trừ đồng nhất | Diện tích cửa trừ ở xây (÷ dày) = ở trát (÷ 2 mặt) = tổng bảng cửa | ≠ | Một ô cửa trừ chỗ này, quên chỗ kia |
| 11 | Hợp đồng ↔ quyết toán | Khối lượng quyết toán ÷ khối lượng hợp đồng cho từng mục | < 90% hoặc > 110% | Công trình mẫu: láng nền 181,3 / 83 m² = 218% → cần giải trình phát sinh |
| 12 | Đơn vị định mức | Ván khuôn chia 100 (100 m²); đào máy 100 m³; thép kg → tấn | Sai phép chia | Lệch 100 lần hoặc 1.000 lần |
| 13 | Nhãn ↔ số | Kích thước ghi trong tên dòng phải khớp ô số | Khác nhau | Công trình mẫu dòng 264: tên «cao 2500 mm», ô số 0,35; dòng 244 ghi «Dầm tầng 2» trong khối tầng mái |
| 14 | Truy nguồn đủ | Mọi dòng có ký hiệu bản vẽ + trục / vị trí + mức tin cậy C/S/T/N | Ô trống | Công trình mẫu dòng 280: «Hơn 3 m³ xây không biết ở đâu nữa»; nhiều dòng xây, trát thiếu ký hiệu bản vẽ |
| 15 | Công thức sạch | Ô dẫn xuất là công thức; dùng PI() thay 3,14; không có công thức lạ không giải thích được | Có số cứng / công thức lạ | Công trình mẫu dòng 369: =G*F^0.5 → 3,14 × √2,8 = 5,25 m² — cần xem lại |
| 16 | Hai phương pháp độc lập | Bóc tay ↔ mô hình 3D (Blender MCP, công cụ boc_khoi_luong) cho bê tông và xây | lệch > 3% | Sót cấu kiện, sai chiều cao — hai cách lệch nhau thì truy đến từng cấu kiện |

## 3. Cách làm chính xác hơn

| # | Cách | Làm thế nào | Vì sao |
|---|---|---|---|
| 1 | Ba bảng dữ liệu gốc | Lập trước khi bóc: BẢNG PHÒNG (tên, chu vi, diện tích, cao), BẢNG TƯỜNG (mã, trục, dài, cao, dày), BẢNG CỬA (mã, rộng, cao, số lượng, nằm ở tường nào). Mọi công tác xây, trát, sơn, lát, ốp, gờ chỉ, trừ cửa chỉ THAM CHIẾU tới ba bảng này. | Sửa một kích thước thì mọi công tác đổi theo. Công trình mẫu: chiều cao cửa 2,61 đang được gõ tay ở 42 dòng (xây, trát, gờ chỉ, cắt tường); sửa một cửa phải sửa nhiều chỗ |
| 2 | Ma trận sinh công tác | Mỗi cấu kiện đếm được sinh đủ công tác theo sheet 2. | Chống sót việc — loại lỗi khó thấy nhất vì không có số nào sai, chỉ có số thiếu |
| 3 | Lấy số từ nguồn vector | Có DWG/DXF: mở bằng AutoCAD MCP, đọc kích thước, đo diện tích bằng đường bao kín. Chỉ có PDF không có lớp chữ (như bản hoàn công Công trình mẫu): chuyển trang thành ảnh để nhìn, đối chiếu kích thước ghi; nên xin file DWG gốc. | Không đọc nhầm số nhỏ trên ảnh; diện tích hình phức tạp đo đúng |
| 4 | Kiểm chéo bằng mô hình 3D | Dựng nhanh khối bê tông và tường trong Blender MCP, gọi boc_khoi_luong lấy m³, so với bóc tay. | Hai phương pháp độc lập — lệch là có lỗi |
| 5 | Phân mã định mức tự động | Từ dữ liệu cấu kiện (tiết diện, chiều cao, đường kính, chiều dày tường) chọn đúng mã định mức. | Tránh lỗi như Φ20 vào mục ≤18 mm, ván khuôn cột vào mục dầm |
| 6 | Phép kiểm bằng số | Chạy toàn bộ sheet 3 trước khi giao. | Bắt lỗi hệ thống mà nhìn tổng không thấy |
| 7 | Truy nguồn và mức tin cậy | Mỗi dòng: ký hiệu bản vẽ + trục + C/S/T/N; dòng N không cộng vào tổng. | Người kiểm dò ngược được từng số |
| 8 | Bốn cổng kiểm của gói cũ | Đếm cấu kiện hai lượt độc lập · mỗi kích thước hai nguồn · sắp mã đúng thứ tự · ô gộp là công thức liệt kê. | Chống sót và tính trùng |
| 9 | Gắn chứng từ khi quyết toán | Mỗi dòng quyết toán ghi số biên bản nghiệm thu / nhật ký / ảnh. Khối lượng cải tạo đo hiện trường có chữ ký hai bên. | Phá dỡ, đục, gia cố thường không có trên bản vẽ — chỉ biên bản mới chứng minh được |
| 10 | Bóc độc lập hai lần cho mục giá trị lớn | Bê tông, thép, xây: bóc lại độc lập (người khác hoặc một agent khác), không nhìn bản trước. | Hai bản khớp mà bản sau đã nhìn bản trước thì không phải kiểm chéo |
| 11 | Học từ chỗ người dùng sửa | Sau mỗi lần người dùng duyệt: so bản Claude giao với bản người dùng sửa, ghi lỗi vào skill. | Skill tốt dần theo cách làm của người dùng |

## 4. Ngưỡng kinh nghiệm (đèn đỏ, không phải đáp án)

| Chỉ tiêu | Cách tính nhanh |
|---|---|
| Ván khuôn / bê tông cột a×b | 2(a+b)/(a·b) — 220×220 ≈ 18,2 m²/m³ |
| Ván khuôn / bê tông sàn dày t | ≈ 1/t — 100 mm ≈ 10 m²/m³ |
| Ván khuôn / bê tông dầm b×h (đủ 2 thành + đáy) | (2h + b)/(b·h) |
| Thép sàn theo lưới vẽ | kg/m² = 0,00617·d² × (1000/a) × số lớp × số phương |
| Khối lượng 1 m thép | π/4·d²·7850/10⁶ kg (Φ8 0,395 · Φ10 0,617 · Φ12 0,888 · Φ20 2,466) |
| Lát + láng | ≤ diện tích sàn thông thủy — vượt là sai chắc chắn |
| Σ diện tích phòng / sàn phủ bì | nhà phố thường 0,85–0,92 |

Bản vẽ mâu thuẫn ngưỡng → bản vẽ thắng. Quy ước khách đã chốt → quy ước khách thắng. **Tổng khớp không phải xác nhận** — hai sai số ngược chiều có thể triệt tiêu nhau; soi đến từng cấu kiện.