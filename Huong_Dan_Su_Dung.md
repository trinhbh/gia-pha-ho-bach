# HƯỚNG DẪN QUẢN TRỊ & SỬ DỤNG BỘ DỮ LIỆU GIA PHẢ HỌ BẠCH
### TÔN ĐỒ TỰ PHẢ - TIỂU CHI 1 - TRUNG CHI 2 - BẠCH TỘC ĐẠI TÔN
**Địa danh:** Làng Phú Điền, Xã Hưng Phú, Huyện Hưng Nguyên, Tỉnh Nghệ An  
**Phiên bản số hóa:** Giáp Ngọ (2014) - Hiệu đính chuẩn hóa: 2026

---

## I. CẤU TRÚC BỘ TỆP GIA PHẢ

Bộ dữ liệu gia phả được thiết kế theo mô hình **"Một nguồn dữ liệu trung tâm - Đa định dạng đầu ra"** bao gồm:

| Tên tệp | Định dạng | Mục đích sử dụng |
| :--- | :--- | :--- |
| **`Danh_Sach_Nhan_Dinh_Ho_Bach.xlsx`** | Microsoft Excel | **Nguồn dữ liệu gốc (Master Database)** để quản lý, tìm kiếm, nhập thêm các thế hệ con cháu tiếp nối. Gồm 5 sheet: *Toàn bộ nhân đinh*, *Can 1*, *Can 2*, *Can 3 & Can 4*, và *Bảng Kỵ Giỗ*. |
| **`Gia_Pha_Viewer.html`** | Trang web Offline | **Ứng dụng tra cứu gia phả:** Chỉ cần nhấp đúp để mở trên trình duyệt (Chrome, Edge, Cốc Cốc, Safari...). Có thể chép sang điện thoại để xem offline không cần mạng internet. |
| **`Gia_Pha_Ho_Bach.docx`** | Microsoft Word | **Tài liệu in ấn & lưu trữ:** Định dạng văn bản hành chính sang trọng, bìa chuẩn, lời nói đầu, lịch sử Trạng nguyên Bạch Liêu, tiểu sử chi tiết từng đời. Dùng để in thành sách hoặc xuất PDF. |
| **`Gia_Pha_Ho_Bach.md`** | Markdown text | **Tài liệu số hóa:** Dành cho lưu trữ lâu dài trên Git, GitHub hoặc phần mềm phả hệ, tích hợp sẵn các sơ đồ khối Mermaid chuẩn xác. |
| **`Gia_Pha_Ho_Bach_Ban_Chia_Se.zip`** | Tệp nén ZIP | **Gói chia sẻ hoàn chỉnh:** Chứa toàn bộ các file (Excel, Word, Markdown, Web HTML và công cụ 1-Click) đã được nén sẵn để gửi qua Zalo, Email cho con cháu dòng họ. |
| **`Cap_Nhat_Gia_Pha.bat`** | File thực thi (Batch) | **Công cụ đồng bộ 1-Click:** Nhấp đúp chuột để tự động chuyển toàn bộ dữ liệu mới từ Excel sang Word, Markdown và Web Viewer. |
| **`sync_from_excel.py`** | Script Python | Động cơ xử lý chuyển đổi dữ liệu tự động giữa các định dạng. |

---

## II. HƯỚNG DẪN BỔ SUNG CON CHÁU TIẾP THEO (ĐỜI 8, ĐỜI 9...)

Bạn không cần biết lập trình, chỉ cần thực hiện 2 bước đơn giản sau:

### Bước 1: Nhập thêm người vào Excel
1. Mở file [**`Danh_Sach_Nhan_Dinh_Ho_Bach.xlsx`**](file:///d:/python/gia%20pha%20ho%20Bach/Danh_Sach_Nhan_Dinh_Ho_Bach.xlsx) bằng Excel.
2. Chọn Sheet **`Toàn bộ nhân đinh`** (hoặc Sheet của Can tương ứng).
3. Thêm dòng mới ở cuối bảng và điền các cột:
   - **STT:** Số thứ tự tiếp theo.
   - **Mã ĐD:** Đặt theo cấu trúc `<Can>-<Đời>-<STT>`. Ví dụ: `C2-D8-15`, `C1-D8-09`.
   - **Can:** Chọn đúng Can (`Can 1`, `Can 2`, `Can 3`, `Can 4`).
   - **Đời:** Ghi rõ thế hệ (`Đời 8`, `Đời 9`).
   - **Họ và Tên:** Họ tên đầy đủ.
   - **Tên Húy / Biệt danh:** Tên gọi ở nhà hoặc bí danh (nếu có).
   - **Giới tính:** `Nam` hoặc `Nữ`.
   - **Năm sinh:** Ví dụ: `2015 (Ất Mùi)`.
   - **Năm mất / Thọ:** Nếu còn sống thì để trống; nếu đã mất thì ghi năm mất và thọ.
   - **Ngày giỗ ÂL:** Ghi ngày giỗ âm lịch (nếu có) để hệ thống tự đưa vào Lịch Kỵ Giỗ.
   - **Cha:** Ghi họ tên người cha thuộc dòng họ (ví dụ: `Bạch Hưng Cường`, `Bạch Hưng Thái`, `Bạch Hưng Văn`...).
   - **Mẹ:** Ghi họ tên mẹ (nếu có).
   - **Phối ngẫu:** Ghi tên vợ/chồng, năm sinh, quê quán.
   - **Mộ phần:** Nơi an táng (nếu có).
   - **Công trạng / Ghi chú:** Trình độ học vấn, chức vụ, nghề nghiệp, nơi cư trú, thành tích...
   - **ID_CHA (Cột 16):** **(RẤT QUAN TRỌNG)** Nhập số thứ tự (STT) của người Cha. Đây là mã số liên kết giúp hệ thống gắn kết cây phả hệ chính xác 100%, không bao giờ bị nhầm lẫn giữa các vị trùng tên trong dòng họ.
4. **Lưu (Save) và ĐÓNG HẲN file Excel lại.**

### Bước 2: Chạy đồng bộ tự động 1-Click
- Nhấp đúp chuột vào file [**`Cap_Nhat_Gia_Pha.bat`**](file:///d:/python/gia%20pha%20ho%20Bach/Cap_Nhat_Gia_Pha.bat).
- Hệ thống sẽ tự động đọc từ Excel và tái tạo lại toàn bộ file **Word**, **Markdown** và **Web Viewer** trong khoảng 2–3 giây.
- Khi màn hình hiện `[THÀNH CÔNG]`, toàn bộ các file đã đồng bộ dữ liệu mới nhất.

---

## III. HƯỚNG DẪN TRA CỨU TRÊN WEB VIEWER (`Gia_Pha_Viewer.html`)

- **Cách mở:** Nhấp đúp vào file [**`Gia_Pha_Viewer.html`**](file:///d:/python/gia%20pha%20ho%20Bach/Gia_Pha_Viewer.html), trang web sẽ tự động mở trên trình duyệt (không cần kết nối internet).
- **Tính năng nổi bật:**
  1. **🔍 Tra cứu nhân đinh:** Gõ bất kỳ từ khóa nào (tên, năm sinh, tên húy, quê quán, tên cha mẹ, chức vụ...) vào ô tìm kiếm để tìm tức thì.
  2. **Bộ lọc Can & Đời:** Xem riêng từng nhánh Can (Can 1, 2, 3, 4) hoặc từng thế hệ (từ Khởi phát đến Đời 8).
  3. **Xem tiểu sử chi tiết (Hồ sơ cá nhân):** Nhấp chuột vào bất kỳ dòng nào trong bảng, cửa sổ chi tiết sẽ hiện lên đầy đủ thông tin cha mẹ, phối ngẫu, mộ phần và tiểu sử.
  4. **🌳 Sơ đồ phả hệ trực quan (Cây thế hệ):**
     - **Trên Điện thoại:** Tự động kích hoạt chế độ **📱 Cây Dọc** dạng danh mục phân cấp tối ưu, có nút `+` / `–` đóng mở từng đời gọn gàng, hỗ trợ tìm kiếm và cuộn mượt mà.
     - **Trên Máy tính:** Chế độ **🖥️ Sơ Đồ Đồ Họa** hiển thị dạng cây ngang truyền thống, cho phép cuộn chuột để phóng to/thu nhỏ, giữ chuột kéo thả (pan/zoom) và xem toàn màn hình.
     - Cho phép lọc xem nhanh theo từng Can: Toàn Tộc, Can 1, Can 2, Can 3, Can 4.
  5. **📅 Lịch Kỵ giỗ Âm lịch:** Tự động tổng hợp và sắp xếp tuần tự theo 12 tháng Âm lịch từ tháng Giêng đến tháng Chạp, hỗ trợ bộ lọc nhanh từng tháng cho cả cụ ông và cụ bà.
  6. **📖 Lời tựa & Lịch sử:** Đọc lại các di huấn cổ, lịch sử dòng họ và minh chứng hiệu đính.

---

## IV. LƯU Ý LỊCH SỬ QUAN TRỌNG VỀ ĐỘ CHÍNH XÁC

Trong bản in gia phả gốc năm 2014, một số trang sơ đồ vẽ hình khối giản lược đã xảy ra hiện tượng **lệch cột nối nhầm quan hệ cha con** giữa các nhánh. Toàn bộ cơ sở dữ liệu này đã được **đối chiếu và hiệu đính 100% dựa vào câu chữ văn bản miêu tả đích danh ở từng trang sách**:

1. **Can 1:** Cụ Bạch Hưng Chế (Tam) và Cụ bà Nguyễn Thị Tứ sinh ra **5 anh em ruột**: (1) Bạch Hưng Cháu, (2) Bạch Hưng Nhạ, (3) Bạch Hưng Mận, (4) Bạch Hưng Mai, (5) Bạch Hưng Nhỏ (Bạch Quốc Hưng). Toàn bộ con cháu Đời 7 nối theo đúng 5 cụ.
2. **Can 2:**
   - **Phân biệt 3 vị Cụ cùng tên Bạch Hưng Nậy:**
     + *Cụ Bạch Hưng Nậy (Đời 4, con Cụ Bạch Hưng Khâu):* Sinh cụ Bạch Hưng Quế.
     + *Cụ Bạch Hưng Nậy (Đời 5, con Cụ Bạch Hưng Lưỡng):* Sinh 6 người con trai gồm: Đấu, Thìn, Cẩn, Phố, Cường (Lâm Đồng), Mạc.
     + *Cụ Bạch Hưng Nậy (Đời 5, con Cụ Bạch Hưng Duệ):* Sinh 6 người con trai gồm: Mính, Diến, Lực, Bốn (Uyển), Thi, Đệ.
   - Cụ Bạch Hưng Phù (Tư Lang, 1862–1912) **không lập gia thất, mất năm 51 tuổi**. Cụ Bạch Hưng Câu mới là thân phụ sinh 3 cụ: Phòng, Dĩ, Em (Con).
   - Cụ Bạch Sĩ Xum (Cố Hòe) là con Cụ Bạch Hưng Thưu.
   - Liệt sỹ Bạch Hưng Đình (Chủ tịch xã Hưng Phú) sinh đủ **5 con trai**: Thái, Phú, Dương, Tuyên, Trung.
   - Cụ Bạch Hưng Cường (thọ 97 tuổi tại Lâm Đồng) chỉ sinh duy nhất **1 con trai là Bạch Hưng Huy** và 7 con gái. Các ông Tâm, Long, Phương, Kiều là con Cụ Bạch Hưng Công (con Cụ Hợi).
   - Cụ Bạch Hưng Bốn (Uyển) sinh 6 con trai: Uyển, Triển, Lịch, Thịnh, Vĩnh, Viễn.
   - Cụ Bạch Hưng Lực sinh 4 con trai: Mậu, Phượng, Trường, Lường.
   - Liệt sỹ Bạch Hưng Xuân sinh 2 con trai: Cầm, Quyền.
3. **Can 4:** Cụ Bạch Hưng Kế (húy Cơ, sinh 1854) vô tự, được chi họ phụng tự: trước đây là Liệt sỹ Bạch Hưng Đình, nay là ông Bạch Hưng Phú tiếp nối thờ tự chu toàn tại gia đường.
4. **Chuẩn hóa & kiểm toán đầy đủ 77 trang sách gia phả:** Toàn bộ **476 nhân đinh**, **98 ngày kỵ giỗ** qua **10 thế hệ** (cập nhật 2026) đều giữ nguyên trạng nội dung tiểu sử, bài khấn chữ Hán - Việt cổ, chức sắc và di huấn của tiền nhân từ bản dịch gia phả của ông Bạch Hưng Thủng.
5. **Chuẩn hóa cây phả hệ (Cha $\rightarrow$ Con $\rightarrow$ Cháu):** Bảng nhân đinh được sắp xếp theo đúng thứ tự duyệt cây gia hệ, ID_CHA luôn nhỏ hơn STT của con cháu, đảm bảo liên kết tuyệt đối chính xác và tương thích hoàn toàn khi chạy cập nhật tự động.

---

## V. HƯỚNG DẪN SỬ DỤNG WEB QUẢN TRỊ TRỰC TUYẾN (`https://gia-pha-ho-bach.onrender.com/`)

Hệ thống đã được nâng cấp lên Web Python (FastAPI) chạy trực tuyến, đồng bộ dữ liệu trực tiếp với **Google Sheets** và xác thực bằng **Google Sign-In**:

1. **Truy cập & Tra cứu công khai:**
   - Mở địa chỉ: **https://gia-pha-ho-bach.onrender.com/** (chờ ~20–40 giây nếu server gói miễn phí Render vừa thức dậy).
   - Có 2 chế độ xem ngay trên tab Quản lý Nhân đinh: **📋 Dạng Bảng** và **🌳 Dạng Cây** (lọc theo Can, tìm kiếm không dấu, mở/thu gọn từng nhánh).
   - Bấm **🌳 Xem Cây Phả Hệ** để xem giao diện cây đồ họa, cây dọc điện thoại (hiển thị đủ họ tên), lịch kỵ giỗ 12 tháng Âm lịch (có **nhắc ngày giỗ Âm–Dương sắp tới**), **bản đồ phần mộ**, **tra cứu xưng hô họ hàng** và **xuất file GEDCOM (.ged)**.
2. **Đăng nhập Google & Phân quyền chi tiết (Admin / Theo Can / Theo Node):**
   - Bấm nút **Đăng nhập bằng Google** ở góc trên bên phải.
   - Tài khoản Gmail đăng nhập bắt buộc phải nằm trong sheet **`nguoi_dung`** (trạng thái `Hoạt động`). Nếu chưa có trong danh sách, hệ thống chỉ cho phép xem.
   - **Phân quyền linh hoạt theo cột `Vai trò` trong sheet `nguoi_dung`:**
     + **`Admin`** (hoặc `Toàn quyền`): Toàn quyền thêm, sửa, xóa trên toàn bộ dòng họ và xem Nhật ký thay đổi.
     + **`Editor Can 1`** (hoặc `Can 1, Can 2`): Chỉ được phép thêm, sửa, xóa các nhân đinh thuộc Can được cấp.
     + **`Editor Node 14`** (hoặc `#14`, `STT 14`, `C1-D6-01`, có thể liệt kê nhiều node cách nhau bởi dấu phẩy): Được toàn quyền thêm, sửa, xóa trên **chính Node đó và toàn bộ nhánh con cháu bên dưới**; mọi thao tác trên nhánh khác, đời trên hoặc gốc cây đều bị khóa tự động trên cả giao diện lẫn API máy chủ.
     + **`Viewer`** (hoặc để trống): Chỉ xem dữ liệu, không có quyền chỉnh sửa.
3. **Thao tác nhanh & Các trường thông tin mới:**
   - **➕ Thêm Nhanh Con (trên bảng và trực tiếp trên cây):** Bấm nút **➕ Con** tại node Cha/Mẹ (trong phạm vi quyền của mình) để tự động gắn `ID_CHA`, kế thừa *Can*, tăng *Đời + 1*, điền đúng *Cha/Mẹ* theo giới tính và hỗ trợ **💾 Lưu & Thêm tiếp** liên tục.
   - **Sắp xếp anh chị em (`Thứ tự con`):** Nhập `1, 2, 3...` để sắp xếp đúng thứ tự anh chị em trên cây.
   - **Nhiều Phối ngẫu & Node Nữ:** Ngăn cách nhiều vợ/chồng bằng dấu `;`. Hệ thống hiển thị đủ tên trên cây, tự động hiện nhãn `Chồng:` cho node Nữ, suy luận đúng *Thân phụ (Cha)* của con từ chồng của node Nữ, và cho phép chọn Bà 1 / Bà 2 khi thêm nhanh con.
   - **Tách biệt Ngày mất & Ngày giỗ:** `Năm mất / Thọ`, `Ngày mất cụ thể (DL/ÂL)`, và `Ngày giỗ Âm lịch` được tách riêng biệt rõ ràng.
   - **Thông tin liên hệ & Hình ảnh:** Hỗ trợ `Số điện thoại`, `Link Facebook`, `Nơi ở hiện tại`, `Nghề nghiệp / Học vấn`, `Link ảnh chân dung (Photo URL)` và `Tọa độ mộ phần`.
   - **Chọn Thân phụ theo cây:** Ô chọn Cha/Mẹ sắp xếp theo cây phả hệ và hỗ trợ tìm kiếm tiếng Việt không dấu để tự động gắn đúng `ID_CHA` (được giới hạn đúng phạm vi nhánh khi tài khoản bị phân quyền).
4. **Thống kê, Kiểm tra dữ liệu & Bảo vệ dữ liệu gốc:**
   - **📊 Thống kê Tổng quan & Theo từng Đời:** Hiển thị tổng số con cháu (Nam & Nữ), nhân đinh Nam, con cháu Nữ, số lượng theo từng Can, số ngày kỵ giỗ, và **bảng thống kê chi tiết theo từng Đời** (phân tách Nam / Nữ / từng Can cho từng thế hệ từ Đời 1 đến Đời 10).
   - **🩺 Kiểm tra sức khỏe dữ liệu (Health Check):** Tự động rà soát các lỗi tiềm ẩn như trùng STT, thiếu liên kết Cha, hoặc bất thường năm sinh/mất.
   - **📜 Nhật ký thay đổi (Audit Log):** Ghi nhận lịch sử thêm/sửa/xóa nhân đinh vào sheet `lich_su` để dễ dàng tra soát.
   - **🛡️ Bảo vệ dữ liệu đã kiểm toán:** Chức năng *"Đồng bộ từ Tiểu sử"* đã được **ẩn và vô hiệu hóa** nhằm tránh ghi đè sai lệch dữ liệu gốc đã đối chiếu từ 77 trang sách gia phả.
5. **Xuất bản & Đồng bộ tự động sang GitHub Pages (`https://trinhbh.github.io/gia-pha-ho-bach/`):**
   - GitHub Actions tự động kéo `index.html` mới nhất từ Render sang GitHub Pages lúc **08:00 sáng hàng ngày**, hoặc có thể bấm **Run workflow** trong tab **Actions** trên GitHub để đồng bộ ngay lập tức.
   - Tại tab **🌐 Xuất Bản Lên Internet**, có tùy chọn **Ẩn thông tin riêng tư (SĐT, Link Facebook, Nơi ở)** trước khi tải về file `index.html`, và hỗ trợ xuất file chuẩn **GEDCOM (.ged)**.

---

## VI. HƯỚNG DẪN CHI TIẾT CẤP QUYỀN QUẢN TRỊ & PHÂN QUYỀN THEO NODE

Để giao quyền nhập liệu cho con cháu ở từng chi/nhánh mà không làm ảnh hưởng đến dữ liệu các nhánh khác, quản trị viên thực hiện trực tiếp trên **Google Sheets** ở sheet **`nguoi_dung`**:

### Bước 1: Xác định mã Node (nhánh gốc) muốn cấp quyền
1. Mở trang web quản trị (chế độ **📋 Dạng Bảng** hoặc **🌳 Dạng Cây**).
2. Tìm đến vị trí Cụ/Ông/Bà là **gốc của nhánh** cần giao quyền và ghi nhận một trong hai thông tin:
   - **Số `STT`** (ví dụ: `14`), **HOẶC**
   - **Mã định danh (`Mã ĐD`)** (ví dụ: `C1-D6-01`).

### Bước 2: Thêm hoặc sửa dòng tài khoản trong sheet `nguoi_dung`
Mở file Google Sheets dữ liệu gốc, chuyển sang tab **`nguoi_dung`** và điền đủ 4 cột:

| Email | Họ tên | Vai trò | Trạng thái |
| :--- | :--- | :--- | :--- |
| `nguyenvana@gmail.com` | Bạch Hưng A | `Editor Node 14` | `Hoạt động` |
| `tranvanb@gmail.com` | Bạch Hưng B | `Editor #14, #28` | `Hoạt động` |
| `levanc@gmail.com` | Bạch Hưng C | `Editor C1-D6-01` | `Hoạt động` |
| `phamvand@gmail.com` | Bạch Hưng D | `Editor Can 2` | `Hoạt động` |
| `admin@gmail.com` | Quản trị viên | `Admin` | `Hoạt động` |

### Bước 3: Bảng tra cứu cú pháp cột `Vai trò`

| Giá trị nhập ở cột `Vai trò` | Phạm vi quyền hạn |
| :--- | :--- |
| `Admin` *(hoặc `Toàn quyền`)* | Toàn quyền thêm, sửa, xóa mọi nhân đinh trong toàn dòng họ và xem Nhật ký thay đổi. |
| `Editor Can 1` *(hoặc `Can 1, Can 2`)* | Toàn quyền thêm, sửa, xóa các nhân đinh thuộc **Can** được liệt kê. |
| `Editor Node 14` *(hoặc `Node 14`, `#14`, `STT 14`)* | Toàn quyền thêm, sửa, xóa trên **Node STT 14 và toàn bộ con cháu nhiều đời bên dưới Node 14**. |
| `Editor C1-D6-01` | Toàn quyền trên nhân đinh có `Mã ĐD = C1-D6-01` và **toàn bộ con cháu bên dưới**. |
| `Editor Node 14, #28` *(hoặc `Can 1, Node 55`)* | Kết hợp nhiều Node hoặc Can, ngăn cách nhau bằng **dấu phẩy (`,`)**. |
| `Viewer` *(hoặc để trống)* | Chỉ có quyền xem dữ liệu, không hiển thị nút thêm/sửa/xóa. |

### Nguyên tắc bảo vệ tự động & Thu hồi quyền
- **Tự động khóa ngoài phạm vi:** Người được cấp quyền theo Node sẽ chỉ thấy nút **➕ Con / ✏️ Sửa / 🗑️ Xóa** tại đúng các nhân đinh thuộc nhánh của mình. Mọi thao tác cố tình sửa đời cha ông phía trên, sửa nhánh anh em bên cạnh, hoặc thêm người vào gốc cây (`ID_CHA = 0`) đều bị chặn ở cả giao diện lẫn máy chủ (báo lỗi `403`).
- **Tạo mới hoặc thu hồi quyền:** Khi đổi `Trạng thái` từ `Hoạt động` sang `Tạm khóa` (hoặc sửa lại cột `Vai trò`), quyền mới có hiệu lực ngay lập tức sau khi người dùng tải lại trang web (`F5`).

