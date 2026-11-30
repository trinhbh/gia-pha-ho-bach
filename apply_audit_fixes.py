# -*- coding: utf-8 -*-
"""
Thực thi toàn bộ bản vá kiểm toán từ 77 ảnh sách gốc lên Google Sheets,
đồng bộ xuống Danh_Sach_Nhan_Dinh_Ho_Bach.xlsx, Gia_Pha_Public.html và index.html.
"""

import pathlib
import re
import openpyxl
import genealogy_service as svc
from extract_missing_children import norm_name


DELETE_STTS = {
    137, 139, 140, 141, 150,
    201, 202, 210, 211,
    285, 286, 287, 289,
    300, 303,
    336, 337, 356,
    376, 377,
}

# Bảng cập nhật chính xác theo STT từ đối chiếu 77 ảnh gốc
UPDATES_BY_STT = {
    1: {"phoi_ngau": "Bùi Thị Hàng Nhất (giỗ 07/08 ÂL); Bùi Thị Hàng Hai (giỗ 28/01 ÂL); Nguyễn Thị Hàng Hai (giỗ 11/08 ÂL)"},
    5: {"phoi_ngau": "Nguyễn Thị Máy (giỗ 08/02 ÂL); Ngô Thị Hạng Nhị; Nguyễn Quý Nương (húy Vân, sinh năm Mậu Thân, thọ 85, giỗ 28/03 ÂL)"},
    16: {"phoi_ngau": "Hồ Thị Son (sinh 15/01/1956, quê Phủ Lý, Hà Nam)"},
    17: {"dia_chi": "Phường Hồng Sơn, thành phố Vinh"},
    20: {"dia_chi": ""},
    21: {"dia_chi": "Xã Nghĩa Đức, Nghĩa Đàn"},
    45: {"dia_chi": "Xóm 5, xã Hưng Đạo, Hưng Nguyên"},
    46: {"dia_chi": "Thành phố Hà Tĩnh"},
    47: {"dia_chi": "Thành phố Vinh"},
    53: {"ngay_mat": "07/03/2003"},
    68: {"phoi_ngau": "Vợ đầu không con (cải giá); vợ sau ở Hương Sơn"},
    69: {"phoi_ngau": "Đã lập gia đình (chưa có con)"},
    77: {"mo_phan": "", "dia_chi": "Thị xã Liên Nghĩa, Đức Trọng, Lâm Đồng"},
    86: {"phoi_ngau": "Lê Thị Quỳnh Anh (sinh 1989)"},
    87: {"me": "Lê Thị Quỳnh Anh"},
    88: {"me": "Lê Thị Quỳnh Anh"},
    89: {"nam_sinh": "1958"},
    91: {"nam_sinh": "1990 (Canh Ngọ)"},
    93: {"dia_chi": "Kim Sơn, Sơn Tây, Hà Nội"},
    96: {"nam_sinh": "1966", "nam_mat": "2001 - Hưởng dương 36 (chưa có gia đình)"},
    97: {"nam_sinh": "1968"},
    105: {"dia_chi": "Phường Trường Thi, thành phố Vinh"},
    109: {"dia_chi": "Phường Hà Huy Tập, thành phố Vinh"},
    114: {"huy": "Nhưng (Kiểm Nhưng)"},
    125: {
        "nam_mat": "Thọ 60",
        "ngay_gio": "29/03 ÂL",
        "phoi_ngau": "Ngô Thị Tam (húy Chư, thọ 59, giỗ 17/05 ÂL)",
        "mo_phan": "Thồ Lô xứ (trước ở Nương Bàu xứ)",
    },
    126: {"nam_mat": "Mất lúc còn nhỏ", "mo_phan": "Núi Khe xứ"},
    127: {"dia_chi": "Xã Hưng Phú, Hưng Nguyên"},
    133: {"ghi_chu": "Tổ của Tiểu Chi thứ 2"},
    134: {"ghi_chu": "Tổ của Tiểu Chi thứ 3"},
    135: {"ghi_chu": "Không có người kế thế"},
    136: {"ho_ten": "Bạch Hưng Đại", "huy": "Bạch Tổng Giáo", "ghi_chu": "Tổ của Tiểu Chi thứ 4"},
    138: {"ho_ten": "Bạch Thị Thao"},
    142: {"ho_ten": "Bạch Thị Thuật", "me": "Phạm Thị Biềng"},
    143: {"me": "Phạm Thị Biềng"},
    144: {"me": "Phạm Thị Biềng"},
    145: {"me": "Phạm Thị Biềng"},
    146: {"me": "Ngô Thị Hạng Nhị"},
    147: {"me": "Ngô Thị Hạng Nhị"},
    148: {"me": "Ngô Thị Hạng Nhị"},
    149: {"me": "Ngô Thị Hạng Nhị"},
    151: {"me": "Nguyễn Thị Vân"},
    152: {"ho_ten": "Bạch Thị Tiu", "me": "Nguyễn Thị Vân", "ghi_chu": "Không thấy ghi rõ chồng con."},
    156: {"nam_mat": "20/06/2014 (Giáp Ngọ)"},
    158: {"phoi_ngau": "Phạm Hoài (đã ly hôn); Phạm Văn Dương (đội 2, xã Hưng Phú)"},
    161: {"phoi_ngau": "Trương Ái Quốc (sinh 1975, làm việc tại bang California, Hoa Kỳ)", "dia_chi": "Los Angeles, California, Hoa Kỳ"},
    163: {"dia_chi": "California, Hoa Kỳ"},
    164: {"dia_chi": "California, Hoa Kỳ"},
    165: {"dia_chi": "Hà Nội"},
    169: {"mo_phan": "Rú Khe xứ", "ghi_chu": "Mất lúc còn nhỏ, giỗ ngày 01 tháng 5, mộ ở rú Khe xứ."},
    171: {"dia_chi": "Xuân Bắc, Xuân Lộc, Đồng Nai"},
    173: {"nam_mat": "21/04/2000", "mo_phan": "Huyện Đức Thọ, Hà Tĩnh", "phoi_ngau": "Võ Trọng Tấn"},
    174: {"nam_mat": "29/06/1991 (chưa có gia thất)"},
    175: {"phoi_ngau": "Lê Thị Hà (người Nghĩa Đàn)"},
    176: {
        "ho_ten": "Bạch Thị Hồng Duyên",
        "gioi_tinh": "Nữ",
        "nam_sinh": "20/02/1986",
        "phoi_ngau": "Lê Văn Khải",
        "me": "Phạm Thị Tâm",
        "ghi_chu": "Bạch Thị Hồng Duyên sinh 20 tháng 2 năm 1986, đã lấy chồng là Lê Văn Khải.",
    },
    183: {"dia_chi": "Thành phố Hồ Chí Minh"},
    185: {"dia_chi": "Thành phố Vinh"},
    193: {"dia_chi": "Nghĩa Đức, Nghĩa Đàn"},
    200: {"phoi_ngau": "Chồng người chợ Vực"},
    203: {"me": "Nguyễn Thị Em (húy Tảo)", "phoi_ngau": "Lấy chồng về thôn Hiệu Mỹ"},
    204: {"me": "Nguyễn Thị Em (húy Tảo)", "phoi_ngau": "Chồng người họ Phạm cùng thôn"},
    206: {"phoi_ngau": "Chồng người Miền Nam"},
    212: {"ho_ten": "Bạch Thị Hai", "gioi_tinh": "Nữ", "me": "Phạm Thị Hoạt", "phoi_ngau": "Hồ Sĩ Thảnh", "ghi_chu": "Bạch Thị Hai lấy chồng là ông Hồ Sĩ Thảnh, sinh một người con gái là Hồ Thị Hai."},
    214: {"mo_phan": "Thồ Lô xứ"},
    217: {
        "me": "Nguyễn Thị Em",
        "nam_sinh": "1923 (Quý Hợi)",
        "nam_mat": "1987 - Thọ 64",
        "ngay_gio": "13/06 ÂL",
        "phoi_ngau": "Hồ Sĩ Mợn (1918 - 2000, thọ 83, giỗ 09/05 ÂL)",
        "mo_phan": "Nghĩa trang xã Nghĩa Thịnh, Nghĩa Đàn",
        "dia_chi": "Xã Nghĩa Thịnh, Nghĩa Đàn",
    },
    218: {
        "me": "Nguyễn Thị Em",
        "nam_mat": "04/04/2003 - Thọ 76",
        "ngay_gio": "03/04 ÂL",
        "phoi_ngau": "Nguyễn Đình Uy (1928 - 15/03/1987, thọ 60, giỗ 14/03 ÂL, thôn Văn Viên, xã Hưng Khánh)",
        "mo_phan": "Nghĩa trang Dăm Lành, xã Hưng Khánh",
    },
    219: {
        "me": "Nguyễn Thị Em",
        "phoi_ngau": "Ông Thùy",
        "mo_phan": "Nghĩa trang xã Nghĩa Hưng, Nghĩa Đàn",
        "ghi_chu": "Sinh năm 1930 (Canh Ngọ), định cư ở xã Nghĩa Hưng, Nghĩa Đàn. Lấy chồng là ông Thùy, có một con trai là Lợi. Giỗ ngày 07 tháng Giêng.",
    },
    220: {"me": "Nguyễn Thị Em", "nam_sinh": "1934 (Giáp Tuất)", "phoi_ngau": "Ngô Minh Khang (sinh 1935 Ất Hợi)"},
    221: {"me": "Nguyễn Thị Quế", "nam_sinh": "10/10/1962 (Nhâm Dần)", "phoi_ngau": "Phạm Thế Linh (sinh 01/10/1962, Trạm trưởng thủy lợi Hưng Châu)"},
    222: {"dia_chi": "Xóm 5, xã Hưng Đạo, Hưng Nguyên"},
    224: {"dia_chi": "Xóm 5, xã Hưng Đạo, Hưng Nguyên"},
    229: {"gioi_tinh": "Nữ", "me": "Nguyễn Thị Thủy", "dia_chi": "Hà Nội"},
    230: {"dia_chi": "Hà Nội"},
    233: {"dia_chi": "Hà Nội"},
    235: {"dia_chi": "Hà Nội"},
    238: {"nam_mat": "Mất sớm (chưa có con)"},
    239: {"phoi_ngau": "Ông Lộc (người làng Văn Viên)"},
    241: {"nam_mat": "Mất sớm (chưa sinh con)", "phoi_ngau": "Lấy chồng về Chế"},
    242: {"me": "Nguyễn Thị Mai", "phoi_ngau": "Chồng họ Trần (đã mất)", "dia_chi": "Nghĩa Đức, Nghĩa Đàn"},
    243: {"phoi_ngau": "Trăng Thị Dung (sinh 1980)"},
    244: {"doi": "Đời 9", "gioi_tinh": "Nữ", "id_cha": 243, "cha": "Bạch Hưng Bảo", "me": "Trăng Thị Dung", "nam_sinh": "2008"},
    245: {"phoi_ngau": "Lấy chồng ở Miền Nam (có 2 con)"},
    246: {"phoi_ngau": "Lấy chồng cùng quê"},
    251: {"nam_sinh": "1989"},
    255: {"phoi_ngau": "Phạm Văn Nguyên (sinh 1955)"},
    256: {"ho_ten": "Bạch Thị Nga", "phoi_ngau": "Đã lấy chồng (chồng đã mất)"},
    257: {"nam_sinh": "1988"},
    260: {"nam_sinh": "1993"},
    261: {"nam_sinh": "1995"},
    262: {"me": "Hồ Thị Huê", "phoi_ngau": "Đinh Văn Toàn (sinh 1962)"},
    273: {"phoi_ngau": "Đã lấy chồng (có 2 con)", "dia_chi": "Nông trường 3.2, Quỳ Hợp"},
    284: {"phoi_ngau": "Đã có vợ con", "dia_chi": "Quỳ Hợp"},
    291: {"huy": "Chiên", "nam_sinh": "", "dia_chi": "Xã Hưng Yên, Hưng Nguyên"},
    293: {"phoi_ngau": "Đã lấy chồng", "dia_chi": "Thành phố Hồ Chí Minh"},
    294: {"dia_chi": "Thành phố Vinh"},
    295: {"huy": "Huyền"},
    296: {"huy": "Nhung", "me": "Nguyễn Thị Lam", "nam_mat": "", "ngay_gio": "", "phoi_ngau": "Lấy chồng người Cửa Lò, Nghệ An"},
    297: {"nam_sinh": "31/10/1984 (Giáp Tý)", "me": "Nguyễn Thị Nhung"},
    307: {"phoi_ngau": "Nguyễn Duy Dương (người cùng xóm)"},
    308: {"huy": "Dung / Hồng"},
    309: {"phoi_ngau": "Hồ Bá Hòa (Đại tá, Trưởng Công an TP Vinh)"},
    311: {"mo_phan": "Thồ Lô xứ"},
    312: {"nam_mat": "Mất lúc còn nhỏ (sinh đôi với Trường)"},
    313: {"nam_sinh": "06/1984 (Giáp Tý)", "me": "Trần Thị Ca", "phoi_ngau": "Võ Thị Mai (sinh 1986, người Diễn Châu)"},
    314: {"me": "Trần Thị Ca", "phoi_ngau": "Nông Thị Thúy (sinh 1987, người Thái Nguyên)"},
    315: {"nam_sinh": "08/1988 (Mậu Thìn)"},
    316: {"nam_sinh": "06/1995 (Ất Hợi)"},
    317: {"nam_sinh": "07/1996 (Bính Tý)"},
    318: {"nam_sinh": "11/2007 (Đinh Hợi)"},
    319: {"nam_sinh": "07/1998 (Mậu Dần)"},
    320: {"nam_sinh": "11/2011 (Tân Mão)"},
    321: {"phoi_ngau": "Đinh Hữu Lạc (xã Hưng Hòa, Hưng Nguyên)", "dia_chi": "Thành phố Nha Trang, Khánh Hòa"},
    322: {"gioi_tinh": "Nữ", "cha": "Đinh Hữu Lạc", "dia_chi": "Thành phố Nha Trang, Khánh Hòa"},
    323: {"gioi_tinh": "Nữ", "cha": "Đinh Hữu Lạc", "dia_chi": "Thành phố Nha Trang, Khánh Hòa"},
    324: {"gioi_tinh": "Nữ", "me": "Nguyễn Thị Hà"},
    326: {"gioi_tinh": "Nữ", "me": "Nguyễn Thị Hà"},
    327: {"gioi_tinh": "Nữ", "me": "Nguyễn Thị Hà"},
    332: {"me": "Nguyễn Thị Ngụ", "phoi_ngau": "Ngô Phú Hậu"},
    333: {"phoi_ngau": "Ông Cháu Tợi (người Yên Xuân)"},
    335: {"phoi_ngau": "Ông Phạm Thiêm"},
    338: {"dia_chi": "Yên Hòa, Cầu Giấy (Từ Liêm), Hà Nội"},
    340: {"nam_sinh": "1958 (Mậu Tuất)", "me": "Hồ Thị Tý", "phoi_ngau": "Võ Thị Hợi (sinh 1956, xã Hưng Lam)", "dia_chi": "Xã Hưng Phú, Hưng Nguyên"},
    341: {"doi": "Đời 9", "id_cha": 340, "cha": "Bạch Hưng Chiến", "me": "Võ Thị Hợi", "phoi_ngau": "Hồ Sỹ Quân (người cùng quê)"},
    342: {"gioi_tinh": "Nam", "nam_sinh": "1962 (Nhâm Dần)", "me": "Hồ Thị Tý", "phoi_ngau": "Nguyễn Thị Quế (sinh 1962, Thị trấn Dùng, Thanh Chương)"},
    343: {"nam_sinh": "1967 (Đinh Mùi)", "me": "Hồ Thị Tý"},
    344: {"nam_sinh": "1969 (Kỷ Dậu)", "me": "Hồ Thị Tý"},
    345: {"nam_sinh": "1969 (Kỷ Dậu - sinh đôi với Thủy)", "me": "Hồ Thị Tý"},
    347: {"dia_chi": "Đắk Lắk", "phoi_ngau": "Đã ly hôn"},
    348: {"dia_chi": "Đắk Lắk"},
    351: {"dia_chi": "Hà Nội"},
    354: {"nam_mat": "Mất khi chưa có vợ"},
    355: {"phoi_ngau": "Mạnh Trọng Công (bộ đội QK4, xã Hưng Khánh, Hưng Nguyên)"},
    357: {"phoi_ngau": "Nguyễn Bảy (người Quang Giụ, Đức Quang, Đức Thọ)"},
    359: {"phoi_ngau": "Nguyễn Toại"},
    360: {"dia_chi": "Xã Quỳnh Sơn, Quỳnh Lưu"},
    361: {"dia_chi": "Phường Lê Lợi, thành phố Vinh"},
    363: {"doi": "Đời 9", "id_cha": 362, "cha": "Bạch Hưng Giang", "me": "Ngô Thị Nga", "nam_sinh": "1997 (Đinh Sửu)"},
    364: {"doi": "Đời 9", "id_cha": 362, "cha": "Bạch Hưng Giang", "me": "Ngô Thị Nga", "nam_sinh": "2003 (Quý Mùi)"},
    365: {"doi": "Đời 9", "id_cha": 362, "cha": "Bạch Hưng Giang", "me": "Ngô Thị Nga", "nam_sinh": "2005 (Ất Dậu)"},
    368: {"dia_chi": "Xã Hưng Phú, Hưng Nguyên"},
    369: {"dia_chi": "Xã Hưng Thái, Hưng Nguyên", "phoi_ngau": "Hồ Đình Lợi (sinh 1975, mất năm 39 tuổi)"},
    373: {"nam_mat": "Mất năm 13 tuổi"},
    381: {"me": "Nguyễn Thùy Linh"},
    382: {"me": "Võ Thị Mai"},
    385: {"cha": "Bạch Hưng Sỹ", "me": "Nguyễn Thị Quế", "nam_sinh": "03/1988 (Mậu Thìn)"},
    386: {"nam_sinh": "06/06/1991 (Tân Mùi)", "dia_chi": "CHLB Đức"},
    387: {"nam_sinh": "29/08/2004 (Giáp Thân)"},
    388: {"nam_sinh": "08/08/1996 (Bính Tý)"},
    389: {"nam_sinh": "24/12/2003 (Quý Mùi)"},
    390: {"nam_sinh": "20/08/2009 (Kỷ Sửu)"},
    391: {"nam_sinh": "02/08/1993"},
    392: {"nam_sinh": "03/2010 (Canh Dần)"},
    393: {"gioi_tinh": "Nam"},
    394: {"nam_sinh": "2005 (Ất Dậu)"},
    396: {"doi": "Đời 8", "id_cha": 59, "cha": "Bạch Hưng Thông", "me": "Phạm Thị Lan", "nam_sinh": "2007 (Đinh Hợi)"},
    397: {"cha": "Vũ Việt Dũng", "me": "Bạch Nguyễn Hoài Anh"},
    398: {"cha": "Võ Hoàng Hà", "me": "Bạch Ly Na"},
    399: {"cha": "Võ Hoàng Hà", "me": "Bạch Ly Na"},
    401: {"ho_ten": "Thái Huy Nhật Quảng", "nam_sinh": "01/01/2003 (Nhâm Ngọ)"},
    405: {"cha": "Nguyễn Minh Đức"},
    406: {"gioi_tinh": "Nữ", "cha": "Nguyễn Minh Đức"},
    407: {"ho_ten": "Bạch Thị Hường", "phoi_ngau": "Lấy chồng người tỉnh Tây Ninh"},
    420: {"phoi_ngau": ""},
    421: {"gioi_tinh": "Nam", "nam_sinh": "1992", "phoi_ngau": ""},
    434: {"cha": "Phạm Thiêm"},
}


# 13 nhân đinh họ Bạch còn thiếu + 52 cháu ngoại nêu rõ họ tên trong sách gốc
NEW_PEOPLE = [
    # --- A. 13 nhân đinh họ Bạch còn thiếu ---
    {"key": "bach_thi_do", "id_cha": 1, "can": "Trung Chi 2", "doi": "Đời 1", "ho_ten": "Bạch Thị Đỏ", "gioi_tinh": "Nữ", "cha": "Bạch Hưng Hóa", "ghi_chu": "Con gái thứ hai của Tổ Bạch Hưng Hóa (Trang 9)."},
    {"key": "bach_thi_hien_c1", "id_cha": 19, "can": "Can 1", "doi": "Đời 7", "ho_ten": "Bạch Thị Hiền", "gioi_tinh": "Nữ", "cha": "Bạch Hưng Nhạ", "me": "Nguyễn Thị Chắt", "nam_sinh": "1970", "phoi_ngau": "Nguyễn Văn Hiển", "dia_chi": "Xuân Bắc, Xuân Lộc, Đồng Nai", "ghi_chu": "Con thứ 8 ông Bạch Hưng Nhạ, vợ chồng có 3 con trai và 1 con gái (Trang 26)."},
    {"key": "bach_thi_mai_trang", "id_cha": 175, "can": "Can 1", "doi": "Đời 9", "ho_ten": "Bạch Thị Mai Trang", "gioi_tinh": "Nữ", "cha": "Bạch Tuấn Dũng", "me": "Lê Thị Hà", "ghi_chu": "Con gái thứ 2 của Bạch Tuấn Dũng và Lê Thị Hà (Trang 30)."},
    {"key": "bach_thi_tam_c2", "id_cha": 43, "can": "Can 2", "doi": "Đời 6", "ho_ten": "Bạch Thị Tâm", "gioi_tinh": "Nữ", "cha": "Bạch Hưng Tam", "me": "Nguyễn Thị Em", "nam_sinh": "1916 (Bính Thìn)", "nam_mat": "1974", "phoi_ngau": "Chồng đầu họ Nguyễn (đã mất); Phan Đình Xuân (1919 - 1995, xã Hưng Xuân)", "mo_phan": "Nghĩa trang xã Hưng Xuân, Hưng Nguyên", "ghi_chu": "Được ông bà Bạch Hưng Tam nhận nuôi lúc 3 tuổi, sinh 5 người con (Trang 39-40)."},
    {"key": "bach_thi_y_c2", "id_cha": 58, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Bạch Thị Ý", "gioi_tinh": "Nữ", "cha": "Bạch Hưng Niêm", "me": "Hồ Thị Huê", "nam_sinh": "1970", "phoi_ngau": "Vũ Đình Đa (sinh 1962)", "ghi_chu": "Con gái thứ 2 ông Bạch Hưng Niêm, có 2 con là Vũ Đình Đại và Vũ Thị Thư (Trang 46)."},
    {"key": "bach_hung_tuan_s342", "id_cha": 342, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Bạch Hưng Tuấn", "gioi_tinh": "Nam", "cha": "Bạch Hưng Sỹ", "me": "Nguyễn Thị Quế", "nam_sinh": "1985 (Ất Sửu)", "phoi_ngau": "Trần Thị Lụa (sinh 1990 Canh Ngọ)", "ghi_chu": "Con trai đầu ông Bạch Hưng Sỹ, hai vợ chồng làm công nhân cao su (Trang 71)."},
    {"key": "bach_van_tra", "parent_key": "bach_hung_tuan_s342", "can": "Can 3", "doi": "Đời 10", "ho_ten": "Bạch Văn Trà", "gioi_tinh": "Nam", "cha": "Bạch Hưng Tuấn", "me": "Trần Thị Lụa", "nam_sinh": "25/07/2009 (Kỷ Sửu)", "ghi_chu": "Con trai của Bạch Hưng Tuấn và Trần Thị Lụa (Trang 71)."},
    {"id_cha": 342, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Bạch Hưng Tiến", "gioi_tinh": "Nam", "cha": "Bạch Hưng Sỹ", "me": "Nguyễn Thị Quế", "nam_sinh": "30/07/1986 (Bính Dần)", "ghi_chu": "Con trai thứ 2 ông Bạch Hưng Sỹ (Trang 71)."},
    {"id_cha": 345, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Bạch Hưng Dũng", "gioi_tinh": "Nam", "cha": "Bạch Hưng Triều", "me": "Hồ Thị Oanh", "nam_sinh": "27/08/1995 (Ất Hợi)", "ghi_chu": "Con trai thứ 2 ông Bạch Hưng Triều, học Đại học Y Hà Nội (Trang 71)."},
    {"id_cha": 366, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Bạch Hưng Tuấn", "gioi_tinh": "Nam", "cha": "Bạch Hưng Tình", "me": "Ngô Thị Vân Khánh", "nam_sinh": "2011 (Tân Mão)", "ghi_chu": "Con trai thứ 2 ông Bạch Hưng Tình (Trang 73)."},
    {"id_cha": 370, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Bạch Hưng Hoàng", "gioi_tinh": "Nam", "cha": "Bạch Hưng Sơn", "me": "Phan Thị Việt", "nam_sinh": "1997 (Đinh Sửu)", "ghi_chu": "Con trai đầu ông Bạch Hưng Sơn (Trang 74)."},
    {"id_cha": 370, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Bạch Hưng Trường", "gioi_tinh": "Nam", "cha": "Bạch Hưng Sơn", "me": "Phan Thị Việt", "nam_sinh": "2005 (Ất Dậu)", "ghi_chu": "Con trai thứ 2 ông Bạch Hưng Sơn, sinh đôi với An (Trang 74)."},
    {"id_cha": 370, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Bạch Hưng An", "gioi_tinh": "Nam", "cha": "Bạch Hưng Sơn", "me": "Phan Thị Việt", "nam_sinh": "2005 (Ất Dậu)", "ghi_chu": "Con trai thứ 3 ông Bạch Hưng Sơn, sinh đôi với Trường (Trang 74)."},

    # --- B. Cháu ngoại (con các bà họ Bạch ghi rõ họ tên trong sách gốc) ---
    # Can 1
    {"id_cha": 209, "can": "Can 1", "doi": "Đời 7", "ho_ten": "Nguyễn Lưu Chắt", "gioi_tinh": "Nam", "cha": "Nguyễn Lưu Nguyên", "me": "Bạch Thị Hữu", "ghi_chu": "Con bà Bạch Thị Hữu (Trang 22)."},
    {"id_cha": 209, "can": "Can 1", "doi": "Đời 7", "ho_ten": "Nguyễn Lưu Chung", "gioi_tinh": "Nam", "cha": "Nguyễn Lưu Nguyên", "me": "Bạch Thị Hữu", "ghi_chu": "Con bà Bạch Thị Hữu (Trang 22)."},
    {"id_cha": 157, "can": "Can 1", "doi": "Đời 8", "ho_ten": "Hồ Xuân Tú", "gioi_tinh": "Nam", "cha": "Hồ Văn Chương", "me": "Bạch Thị Phùng", "nghe_nghiep": "Thạc sĩ, giảng viên ĐH Giao thông Hà Nội", "ghi_chu": "Con trai bà Bạch Thị Phùng (Trang 26)."},
    {"id_cha": 157, "can": "Can 1", "doi": "Đời 8", "ho_ten": "Hồ Thị Hạnh", "gioi_tinh": "Nữ", "cha": "Hồ Văn Chương", "me": "Bạch Thị Phùng", "nghe_nghiep": "Tốt nghiệp ĐH Ngoại thương", "ghi_chu": "Con gái bà Bạch Thị Phùng (Trang 26)."},
    {"id_cha": 165, "can": "Can 1", "doi": "Đời 9", "ho_ten": "Bùi Minh Anh", "gioi_tinh": "Nữ", "cha": "Bùi Minh Trung", "me": "Bạch Thị Hương Trà", "nam_sinh": "2013", "ghi_chu": "Con gái bà Bạch Thị Hương Trà (Trang 30)."},
    # Can 2
    {"id_cha": 212, "can": "Can 2", "doi": "Đời 5", "ho_ten": "Hồ Thị Hai", "gioi_tinh": "Nữ", "cha": "Hồ Sĩ Thảnh", "me": "Bạch Thị Hai", "ghi_chu": "Con gái bà Bạch Thị Hai (Trang 35)."},
    {"id_cha": 215, "can": "Can 2", "doi": "Đời 6", "ho_ten": "Hồ Bá Lợi", "gioi_tinh": "Nam", "cha": "Hồ Bá Cát", "me": "Bạch Thị Tứ", "ghi_chu": "Con bà Bạch Thị Tứ, có con là Hồ Bá Lục (Trang 36)."},
    {"parent_key": "bach_thi_tam_c2", "can": "Can 2", "doi": "Đời 7", "ho_ten": "Nguyễn Thị Tâm", "gioi_tinh": "Nữ", "cha": "", "me": "Bạch Thị Tâm", "ghi_chu": "Con bà Bạch Thị Tâm (Trang 40)."},
    {"parent_key": "bach_thi_tam_c2", "can": "Can 2", "doi": "Đời 7", "ho_ten": "Phan Thị Quảng", "gioi_tinh": "Nữ", "cha": "Phan Đình Xuân", "me": "Bạch Thị Tâm", "ghi_chu": "Con bà Bạch Thị Tâm (Trang 40)."},
    {"parent_key": "bach_thi_tam_c2", "can": "Can 2", "doi": "Đời 7", "ho_ten": "Phan Đình Giáo", "gioi_tinh": "Nam", "cha": "Phan Đình Xuân", "me": "Bạch Thị Tâm", "ghi_chu": "Con bà Bạch Thị Tâm (Trang 40)."},
    {"parent_key": "bach_thi_tam_c2", "can": "Can 2", "doi": "Đời 7", "ho_ten": "Phan Thị Lý", "gioi_tinh": "Nữ", "cha": "Phan Đình Xuân", "me": "Bạch Thị Tâm", "ghi_chu": "Con bà Bạch Thị Tâm (Trang 40)."},
    {"parent_key": "bach_thi_tam_c2", "can": "Can 2", "doi": "Đời 7", "ho_ten": "Phan Thị Mỹ", "gioi_tinh": "Nữ", "cha": "Phan Đình Xuân", "me": "Bạch Thị Tâm", "ghi_chu": "Con bà Bạch Thị Tâm (Trang 40)."},
    {"id_cha": 217, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Hồ Thị Minh", "gioi_tinh": "Nữ", "cha": "Hồ Sĩ Mợn", "me": "Bạch Thị Cháu", "ghi_chu": "Con bà Bạch Thị Cháu (Trang 40)."},
    {"id_cha": 217, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Hồ Thị Hồng", "gioi_tinh": "Nữ", "cha": "Hồ Sĩ Mợn", "me": "Bạch Thị Cháu", "ghi_chu": "Con bà Bạch Thị Cháu (Trang 40)."},
    {"id_cha": 217, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Hồ Thị Sửu", "gioi_tinh": "Nữ", "cha": "Hồ Sĩ Mợn", "me": "Bạch Thị Cháu", "ghi_chu": "Con bà Bạch Thị Cháu (Trang 40)."},
    {"id_cha": 217, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Hồ Sĩ Quý", "gioi_tinh": "Nam", "cha": "Hồ Sĩ Mợn", "me": "Bạch Thị Cháu", "ghi_chu": "Con trai bà Bạch Thị Cháu (Trang 40)."},
    {"id_cha": 218, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Nguyễn Đình Phúc", "gioi_tinh": "Nam", "cha": "Nguyễn Đình Uy", "me": "Bạch Thị Nhỏ", "ghi_chu": "Con trai bà Bạch Thị Nhỏ (Trang 40)."},
    {"id_cha": 218, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Nguyễn Đình Năng", "gioi_tinh": "Nam", "cha": "Nguyễn Đình Uy", "me": "Bạch Thị Nhỏ", "ghi_chu": "Con trai bà Bạch Thị Nhỏ (Trang 40)."},
    {"id_cha": 218, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Nguyễn Đình Điền", "gioi_tinh": "Nam", "cha": "Nguyễn Đình Uy", "me": "Bạch Thị Nhỏ", "ghi_chu": "Con trai bà Bạch Thị Nhỏ (Trang 40)."},
    {"id_cha": 220, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Ngô Minh Hiếu", "gioi_tinh": "Nam", "cha": "Ngô Minh Khang", "me": "Bạch Thị Ca", "ghi_chu": "Con bà Bạch Thị Ca (Trang 41)."},
    {"id_cha": 220, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Ngô Minh Trinh", "gioi_tinh": "Nam", "cha": "Ngô Minh Khang", "me": "Bạch Thị Ca", "ghi_chu": "Con bà Bạch Thị Ca (Trang 41)."},
    {"id_cha": 220, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Ngô Minh Dũng", "gioi_tinh": "Nam", "cha": "Ngô Minh Khang", "me": "Bạch Thị Ca", "nam_mat": "Đã mất", "ghi_chu": "Con bà Bạch Thị Ca (Trang 41)."},
    {"id_cha": 220, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Ngô Minh Huy", "gioi_tinh": "Nam", "cha": "Ngô Minh Khang", "me": "Bạch Thị Ca", "ghi_chu": "Con bà Bạch Thị Ca (Trang 41)."},
    {"id_cha": 220, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Ngô Thị Nguyệt", "gioi_tinh": "Nữ", "cha": "Ngô Minh Khang", "me": "Bạch Thị Ca", "ghi_chu": "Con bà Bạch Thị Ca (Trang 41)."},
    {"id_cha": 220, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Ngô Minh Luyện", "gioi_tinh": "Nam", "cha": "Ngô Minh Khang", "me": "Bạch Thị Ca", "ghi_chu": "Con bà Bạch Thị Ca (Trang 41)."},
    {"id_cha": 220, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Ngô Minh Tập", "gioi_tinh": "Nam", "cha": "Ngô Minh Khang", "me": "Bạch Thị Ca", "ghi_chu": "Con bà Bạch Thị Ca (Trang 41)."},
    {"id_cha": 220, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Ngô Thị Thúy", "gioi_tinh": "Nữ", "cha": "Ngô Minh Khang", "me": "Bạch Thị Ca", "ghi_chu": "Con bà Bạch Thị Ca (Trang 41)."},
    {"id_cha": 307, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Nguyễn Duy Cương", "gioi_tinh": "Nam", "cha": "Nguyễn Duy Dương", "me": "Bạch Thị Lân", "ghi_chu": "Con bà Bạch Thị Lân (Trang 42)."},
    {"id_cha": 307, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Nguyễn Duy Chương", "gioi_tinh": "Nam", "cha": "Nguyễn Duy Dương", "me": "Bạch Thị Lân", "ghi_chu": "Con bà Bạch Thị Lân (Trang 42)."},
    {"id_cha": 307, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Nguyễn Thị Hương", "gioi_tinh": "Nữ", "cha": "Nguyễn Duy Dương", "me": "Bạch Thị Lân", "ghi_chu": "Con bà Bạch Thị Lân (Trang 42)."},
    {"id_cha": 307, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Nguyễn Thị Phương", "gioi_tinh": "Nữ", "cha": "Nguyễn Duy Dương", "me": "Bạch Thị Lân", "ghi_chu": "Con bà Bạch Thị Lân (Trang 42)."},
    {"id_cha": 308, "can": "Can 2", "doi": "Đời 7", "ho_ten": "Nguyễn Thị Hiền", "gioi_tinh": "Nữ", "cha": "Nguyễn Thanh Sang", "me": "Bạch Thị La", "ghi_chu": "Con gái bà Bạch Thị La (Trang 42)."},
    {"id_cha": 221, "can": "Can 2", "doi": "Đời 8", "ho_ten": "Phạm Hoài Phương", "gioi_tinh": "Nữ", "cha": "Phạm Thế Linh", "me": "Bạch Thị Dung", "nam_sinh": "01/07/1989", "nghe_nghiep": "Tốt nghiệp ĐH Kinh tế, Công ty thủy nông Nam Nghệ An", "ghi_chu": "Con bà Bạch Thị Dung (Trang 44)."},
    {"id_cha": 221, "can": "Can 2", "doi": "Đời 8", "ho_ten": "Phạm Thế Phi", "gioi_tinh": "Nam", "cha": "Phạm Thế Linh", "me": "Bạch Thị Dung", "nam_sinh": "12/07/1990", "nghe_nghiep": "Tốt nghiệp ĐH Thủy lợi Hà Nội, Công ty thủy nông Nam Nghệ An", "ghi_chu": "Con bà Bạch Thị Dung (Trang 44)."},
    {"id_cha": 242, "can": "Can 2", "doi": "Đời 8", "ho_ten": "Trần Thị Thủy", "gioi_tinh": "Nữ", "cha": "", "me": "Bạch Thị Vân", "nam_sinh": "1986", "ghi_chu": "Con gái đầu bà Bạch Thị Vân (Trang 45)."},
    {"id_cha": 242, "can": "Can 2", "doi": "Đời 8", "ho_ten": "Trần Thị Xuân", "gioi_tinh": "Nữ", "cha": "", "me": "Bạch Thị Vân", "nam_sinh": "1990", "ghi_chu": "Con gái út bà Bạch Thị Vân (Trang 45)."},
    # Can 3
    {"id_cha": 359, "can": "Can 3", "doi": "Đời 7", "ho_ten": "Nguyễn Thị Cháu", "gioi_tinh": "Nữ", "cha": "Nguyễn Toại", "me": "Bạch Thị Bưởi", "ghi_chu": "Con bà Bạch Thị Bưởi (Trang 67)."},
    {"id_cha": 359, "can": "Can 3", "doi": "Đời 7", "ho_ten": "Nguyễn Thị Quí", "gioi_tinh": "Nữ", "cha": "Nguyễn Toại", "me": "Bạch Thị Bưởi", "ghi_chu": "Con bà Bạch Thị Bưởi (Trang 67)."},
    {"id_cha": 360, "can": "Can 3", "doi": "Đời 7", "ho_ten": "Phạm Thị Tuyết", "gioi_tinh": "Nữ", "cha": "Phạm Hạnh", "me": "Bạch Thị Cọt", "ghi_chu": "Con bà Bạch Thị Cọt (Trang 67)."},
    {"id_cha": 360, "can": "Can 3", "doi": "Đời 7", "ho_ten": "Phạm Thị Khánh", "gioi_tinh": "Nữ", "cha": "Phạm Hạnh", "me": "Bạch Thị Cọt", "ghi_chu": "Con bà Bạch Thị Cọt (Trang 67)."},
    {"id_cha": 360, "can": "Can 3", "doi": "Đời 7", "ho_ten": "Phạm Thị Hải", "gioi_tinh": "Nữ", "cha": "Phạm Hạnh", "me": "Bạch Thị Cọt", "ghi_chu": "Con bà Bạch Thị Cọt (Trang 67)."},
    {"id_cha": 350, "can": "Can 3", "doi": "Đời 8", "ho_ten": "Trần Ninh", "gioi_tinh": "Nam", "cha": "Trần Huỳnh", "me": "Bạch Thị Chắt", "ghi_chu": "Con bà Bạch Thị Chắt (Trang 68)."},
    {"id_cha": 350, "can": "Can 3", "doi": "Đời 8", "ho_ten": "Trần Hùng", "gioi_tinh": "Nam", "cha": "Trần Huỳnh", "me": "Bạch Thị Chắt", "ghi_chu": "Con bà Bạch Thị Chắt (Trang 68)."},
    {"id_cha": 341, "can": "Can 3", "doi": "Đời 10", "ho_ten": "Hồ Thị Vân Anh", "gioi_tinh": "Nữ", "cha": "Hồ Sỹ Quân", "me": "Bạch Thị Trang", "nam_sinh": "2011 (Tân Mão)", "ghi_chu": "Con bà Bạch Thị Trang (Trang 70)."},
    {"id_cha": 341, "can": "Can 3", "doi": "Đời 10", "ho_ten": "Hồ Đức Hùng", "gioi_tinh": "Nam", "cha": "Hồ Sỹ Quân", "me": "Bạch Thị Trang", "nam_sinh": "2014 (Giáp Ngọ)", "ghi_chu": "Con bà Bạch Thị Trang (Trang 70)."},
    {"id_cha": 347, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Nguyễn Hoài Nam", "gioi_tinh": "Nam", "cha": "", "me": "Bạch Thị Nữ", "nam_sinh": "1995 (Ất Hợi)", "ghi_chu": "Con trai bà Bạch Thị Nữ (Trang 71)."},
    {"id_cha": 349, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Phạm Thị Như Quỳnh", "gioi_tinh": "Nữ", "cha": "Phạm Văn An", "me": "Bạch Thị Tâm", "nam_sinh": "09/04/2006 (Bính Tuất)", "ghi_chu": "Con bà Bạch Thị Tâm (Trang 72)."},
    {"id_cha": 349, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Phạm Thị Như Phương", "gioi_tinh": "Nữ", "cha": "Phạm Văn An", "me": "Bạch Thị Tâm", "nam_sinh": "11/04/2009 (Kỷ Sửu)", "ghi_chu": "Con bà Bạch Thị Tâm (Trang 72)."},
    {"id_cha": 355, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Mạnh Năng Khôi", "gioi_tinh": "Nam", "cha": "Mạnh Trọng Công", "me": "Bạch Thị Lài", "nam_sinh": "03/2008 (Mậu Tý)", "ghi_chu": "Con bà Bạch Thị Lài (Trang 72)."},
    {"id_cha": 355, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Mạnh Thị Phương Nga", "gioi_tinh": "Nữ", "cha": "Mạnh Trọng Công", "me": "Bạch Thị Lài", "nam_sinh": "03/2013 (Quý Tỵ)", "ghi_chu": "Con bà Bạch Thị Lài (Trang 72)."},
    {"id_cha": 367, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Đinh Văn Trung", "gioi_tinh": "Nam", "cha": "Đinh Văn Cường", "me": "Bạch Thị Yến", "nam_sinh": "1993 (Quý Dậu)", "dia_chi": "Vũng Tàu", "ghi_chu": "Con trai bà Bạch Thị Yến, sinh đôi với Dũng (Trang 73-74)."},
    {"id_cha": 367, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Đinh Văn Dũng", "gioi_tinh": "Nam", "cha": "Đinh Văn Cường", "me": "Bạch Thị Yến", "nam_sinh": "1993 (Quý Dậu)", "ghi_chu": "Con trai bà Bạch Thị Yến, sinh đôi với Trung (Trang 74)."},
    {"id_cha": 368, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Phạm Bạch Linh", "gioi_tinh": "Nữ", "cha": "Phạm Văn Lợi", "me": "Bạch Thị Oanh", "nam_sinh": "1997 (Đinh Sửu)", "ghi_chu": "Con bà Bạch Thị Oanh (Trang 74)."},
    {"id_cha": 368, "can": "Can 3", "doi": "Đời 9", "ho_ten": "Phạm Thế Danh", "gioi_tinh": "Nam", "cha": "Phạm Văn Lợi", "me": "Bạch Thị Oanh", "nam_sinh": "2001 (Tân Tỵ)", "ghi_chu": "Con bà Bạch Thị Oanh (Trang 74)."},
]

# Các dòng ngày giỗ cần đảm bảo có mặt sạch đẹp trong Bảng Kỵ Giỗ
NEW_DEATH_ROWS = [
    ("19 tháng Giêng", "Cụ Bạch Hưng Chế (Tam)", "Can 1 - Đời 5", "Núi Khe xứ", "Thọ 74 tuổi. Con thứ 2 Cụ Bạch Hưng Tơn"),
    ("29 tháng Ba", "Cụ Bạch Hưng Kế (húy Cơ)", "Can 4 - Đời 3", "Thồ Lô xứ", "Khởi tổ Can 4. Thọ 60 tuổi"),
    ("03 tháng Tư", "Bà Bạch Thị Nhỏ", "Can 2 - Đời 6", "Nghĩa trang Dăm Lành, Hưng Khánh", "Thọ 76 tuổi (1927-2003). Con gái Cụ Bạch Hưng Tam"),
    ("17 tháng Năm", "Cụ bà Ngô Thị Tam (húy Chư)", "Can 4 - Đời 3", "Thồ Lô xứ", "Thọ 59 tuổi. Vợ Cụ Bạch Hưng Kế"),
    ("13 tháng Sáu", "Bà Bạch Thị Cháu", "Can 2 - Đời 6", "Nghĩa trang xã Nghĩa Thịnh", "Thọ 64 tuổi (1923-1987). Trưởng nữ Cụ Bạch Hưng Tam"),
]


COL_MAP = {
    "stt": 0,
    "ma": 1,
    "can": 2,
    "doi": 3,
    "ho_ten": 4,
    "huy": 5,
    "gioi_tinh": 6,
    "nam_sinh": 7,
    "nam_mat": 8,
    "ngay_gio": 9,
    "cha": 10,
    "me": 11,
    "phoi_ngau": 12,
    "mo_phan": 13,
    "ghi_chu": 14,
    "id_cha": 15,
    "ngay_mat": 16,
    "sdt": 17,
    "facebook": 18,
    "dia_chi": 19,
    "nghe_nghiep": 20,
    "thu_tu": 21,
    "mo_phan_gps": 22,
}


def extract_single_spouse_name(phoi_ngau: str) -> str:
    if not phoi_ngau or ";" in phoi_ngau:
        return ""
    s = phoi_ngau.split("(")[0].split(",")[0].strip()
    s = re.sub(r"^(?:Vợ|Chồng|Bà|Ông)\s*:\s*", "", s, flags=re.I).strip()
    s = re.sub(r"\s+(?:sinh|mất|thọ|giỗ|quê|người|đã|làm)\b.*$", "", s, flags=re.I).strip()
    if len(s.split()) >= 2 and not re.search(r"^(?:đã|chưa|lấy|không|chồng|vợ)\b", s, re.I):
        return s
    return ""


def main():
    ss = svc._get_gsheet_spreadsheet()
    ws_people = ss.worksheet("Toàn bộ nhân đinh")
    ws_deaths = ss.worksheet("Bảng Kỵ Giỗ")

    raw_people = ws_people.get_all_values()
    header_rows = [svc._pad_row(r, 23) for r in raw_people[:4]]

    # 1. Lọc xóa 20 bản ghi rác & áp dụng UPDATES_BY_STT
    cleaned_rows = []
    deleted_count = 0
    updated_count = 0
    max_stt = 0

    for r in raw_people[4:]:
        vals = svc._pad_row(r, 23)
        if not str(vals[4]).strip():
            continue
        stt = int(vals[0]) if str(vals[0]).strip().isdigit() else 0
        if stt in DELETE_STTS:
            deleted_count += 1
            continue
        max_stt = max(max_stt, stt)

        # Dọn rác số đề mục dính cuối ghi_chu (VD: " 6.", " 4 .")
        vals[14] = re.sub(r"\s+\d+\s*\.\s*$", "", str(vals[14] or "")).strip()

        if stt in UPDATES_BY_STT:
            patch = UPDATES_BY_STT[stt]
            for field, new_val in patch.items():
                vals[COL_MAP[field]] = new_val
            # Nếu đổi can hoặc doi thì chuẩn hóa lại mã định danh nếu là mã tự sinh
            if "doi" in patch or "can" in patch:
                vals[1] = svc._generate_ma_dd(vals[2], vals[3], stt)
            updated_count += 1

        # Chuẩn hóa id_cha là số nguyên
        vals[15] = svc._parse_id_cha(vals[15])
        cleaned_rows.append(vals)

    # 2. Thêm 13 nhân đinh họ Bạch + 53 cháu ngoại còn thiếu (chống trùng theo id_cha + norm_name)
    by_stt = {int(r[0]): r for r in cleaned_rows if str(r[0]).isdigit()}
    existing_children = {}
    for r in cleaned_rows:
        pid = int(r[15]) if isinstance(r[15], int) else 0
        existing_children.setdefault(pid, set()).add(norm_name(r[4]))

    key_to_stt = {}
    added_count = 0

    for item in NEW_PEOPLE:
        id_cha = item.get("id_cha")
        if not id_cha and item.get("parent_key"):
            id_cha = key_to_stt[item["parent_key"]]
        id_cha = int(id_cha or 0)

        n_norm = norm_name(item["ho_ten"])
        if n_norm in existing_children.get(id_cha, set()):
            if item.get("key"):
                # Tìm stt đã có
                for r in cleaned_rows:
                    if r[15] == id_cha and norm_name(r[4]) == n_norm:
                        key_to_stt[item["key"]] = int(r[0])
                        break
            continue

        max_stt += 1
        new_stt = max_stt
        if item.get("key"):
            key_to_stt[item["key"]] = new_stt

        can = item["can"]
        doi = item["doi"]
        ma = svc._generate_ma_dd(can, doi, new_stt)
        row_vals = svc._build_person_row_vals(
            new_stt,
            ma,
            can,
            doi,
            item["ho_ten"],
            item,
            item.get("cha", ""),
            id_cha,
        )
        cleaned_rows.append(row_vals)
        by_stt[new_stt] = row_vals
        existing_children.setdefault(id_cha, set()).add(n_norm)
        added_count += 1

    # Chuyển #422 Vũ Đình Đại & #423 Vũ Thị Thư từ #262 Bạch Thị Hoan sang mẹ thật là Bạch Thị Ý
    if "bach_thi_y_c2" in key_to_stt:
        y_stt = key_to_stt["bach_thi_y_c2"]
        for s_child, ns_val in ((422, "1992"), (423, "")):
            if s_child in by_stt:
                by_stt[s_child][15] = y_stt
                by_stt[s_child][10] = "Vũ Đình Đa"
                by_stt[s_child][11] = "Bạch Thị Ý"
                if ns_val:
                    by_stt[s_child][7] = ns_val

    # 3. Tự động điền cột Mẹ (Me) đang trống nếu Cha là Nam và chỉ có 1 người vợ rõ tên
    auto_mother_filled = 0
    for r in cleaned_rows:
        if not str(r[11]).strip():
            pid = r[15] if isinstance(r[15], int) else 0
            parent = by_stt.get(pid)
            if parent and str(parent[6]).strip().lower() == "nam":
                sp_single = extract_single_spouse_name(str(parent[12]))
                if sp_single:
                    r[11] = sp_single
                    auto_mother_filled += 1

    # 4. Kiểm tra toàn vẹn chặt chẽ trong bộ nhớ trước khi ghi lên Google Sheets
    valid_stts = {int(r[0]) for r in cleaned_rows}
    broken_links = [(r[0], r[4], r[15]) for r in cleaned_rows if r[15] not in (0, *valid_stts)]
    assert not broken_links, f"Broken ID_CHA links detected: {broken_links}"

    # 5. Ghi bảng Toàn bộ nhân đinh lên Google Sheets (xóa sạch vùng dữ liệu cũ rồi ghi 1 batch)
    old_max_row = max(len(raw_people), len(cleaned_rows) + 10)
    ws_people.batch_clear([f"A5:W{old_max_row}"])
    ws_people.update(f"A5:W{4 + len(cleaned_rows)}", cleaned_rows)

    # 6. Cập nhật Bảng Kỵ Giỗ trên Google Sheets (bổ sung các ngày giỗ còn thiếu, chống trùng)
    raw_deaths = ws_deaths.get_all_values()
    d_headers = raw_deaths[:4]
    d_rows = [svc._pad_row(r, 6) for r in raw_deaths[4:] if any(str(c).strip() for c in r)]

    # Sửa mộ phần Bùi Thị Muồng & Phạm Thị Hoạt theo trang 35 (đã quy tập tu bổ tại Núi Khe Xứ)
    for dr in d_rows:
        if "Bùi Thị Muồng" in dr[2] or "Phạm Thị Hoạt" in dr[2]:
            dr[4] = "Núi Khe xứ"

    existing_death_names = {norm_name(dr[2]) for dr in d_rows}
    added_deaths = 0
    for ngay_str, ten, can_doi, mo, ghi in NEW_DEATH_ROWS:
        # Kiểm tra theo tên cốt lõi (bỏ Cụ/Bà/Ông và ngoặc)
        core = norm_name(re.sub(r"^(?:cụ\s+bà|cụ|ông|bà)\s+", "", re.sub(r"\([^)]*\)", "", ten), flags=re.I))
        if not any(core in ex for ex in existing_death_names):
            d_rows.append([str(len(d_rows) + 1), ngay_str, ten, can_doi, mo, ghi])
            existing_death_names.add(norm_name(ten))
            added_deaths += 1

    # Đánh lại STT 1..N cho Bảng Kỵ Giỗ
    for i, dr in enumerate(d_rows, 1):
        dr[0] = str(i)

    ws_deaths.batch_clear([f"A5:F{max(len(raw_deaths), len(d_rows) + 10)}"])
    ws_deaths.update(f"A5:F{4 + len(d_rows)}", d_rows)

    # 7. Đồng bộ y hệt xuống file Excel local Danh_Sach_Nhan_Dinh_Ho_Bach.xlsx
    wb = openpyxl.load_workbook(svc.EXCEL_PATH)
    ws_xl_p = wb["Toàn bộ nhân đinh"]
    for r_idx in range(5, ws_xl_p.max_row + 5):
        for c_idx in range(1, 24):
            ws_xl_p.cell(r_idx, c_idx).value = None
    for idx, r_vals in enumerate(cleaned_rows, start=5):
        svc._write_person_row(ws_xl_p, idx, r_vals)

    if "Bảng Kỵ Giỗ" in wb.sheetnames:
        ws_xl_d = wb["Bảng Kỵ Giỗ"]
        for r_idx in range(5, ws_xl_d.max_row + 5):
            for c_idx in range(1, 7):
                ws_xl_d.cell(r_idx, c_idx).value = None
        for idx, dr in enumerate(d_rows, start=5):
            for c_idx, val in enumerate(dr[:6], start=1):
                ws_xl_d.cell(idx, c_idx).value = val
    wb.save(svc.EXCEL_PATH)

    # 8. Kết xuất lại Gia_Pha_Public.html & index.html trực tiếp từ Google Sheets
    svc.export_public_html(output_path=svc.PUBLIC_HTML_PATH, hide_private=False, write_to_disk=True)
    res_html = svc.export_public_html(output_path="index.html", hide_private=False, write_to_disk=True)

    print("=== HOAN TAT CAP NHAT KIEM TOAN LEN GOOGLE SHEETS ===")
    print(f"  - Xoa ban ghi rac/trung: {deleted_count}")
    print(f"  - Cap nhat/sua ban ghi cu: {updated_count}")
    print(f"  - Tu dong dien Ten Me con thieu: {auto_mother_filled}")
    print(f"  - Bo sung nhan dinh & chau ngoai con thieu: {added_count}")
    print(f"  - Bo sung ngay gio vao Bang Ky Gio: {added_deaths}")
    print(f"  - Tong nhan dinh tren Google Sheets & HTML: {res_html['people_count']} | Tong ngay gio: {res_html['deaths_count']}")


if __name__ == "__main__":
    main()
