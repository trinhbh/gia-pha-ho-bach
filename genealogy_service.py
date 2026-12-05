# -*- coding: utf-8 -*-
"""
Service layer xử lý đọc/ghi dữ liệu kép (Excel local hoặc Google Sheets cloud),
sao lưu tự động, phân quyền người dùng và xuất bản HTML Public cho Gia Phả Họ Bạch.
"""
import os
import re
import copy
import json
import time
import shutil
import functools
import threading
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, Alignment
from dotenv import load_dotenv

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(BASE_DIR, ".env"))

EXCEL_PATH = os.path.join(BASE_DIR, "Danh_Sach_Nhan_Dinh_Ho_Bach.xlsx")
HTML_TEMPLATE_PATH = os.path.join(BASE_DIR, "Gia_Pha_Viewer.html")
PUBLIC_HTML_PATH = os.path.join(BASE_DIR, "Gia_Pha_Public.html")
BACKUP_DIR = os.path.join(BASE_DIR, "backups")

MONTH_VIETNAMESE = {
    1: "tháng Giêng", 2: "tháng Hai", 3: "tháng Ba", 4: "tháng Tư",
    5: "tháng Năm", 6: "tháng Sáu", 7: "tháng Bảy", 8: "tháng Tám",
    9: "tháng Chín", 10: "tháng Mười", 11: "tháng Mười Một", 12: "tháng Chạp"
}

SUB_SHEET_MAP = {
    "Can 1": "Can 1 - Tổ Cư",
    "Can 2": "Can 2 - Tổ Khâu",
    "Can 3": "Can 3 & Can 4",
    "Can 4": "Can 3 & Can 4",
}


def is_gsheets_enabled() -> bool:
    """Kiểm tra xem biến môi trường Google Sheets đã được cấu hình chưa."""
    sheet_id = os.environ.get("GOOGLE_SHEET_ID", "").strip()
    sa_json = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    return bool(sheet_id and sa_json)


def _use_gsheets(excel_path: str) -> bool:
    """Chỉ dùng Google Sheets khi đã cấu hình và đang thao tác trên DB chính (không phải file test)."""
    return is_gsheets_enabled() and os.path.abspath(excel_path) == os.path.abspath(EXCEL_PATH)


def _extract_sheet_id(raw: str) -> str:
    s = str(raw or "").strip()
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", s)
    return m.group(1) if m else s


_GSHEET_CACHE = {"ts": 0.0, "ss": None, "key": None}
_GSHEET_CACHE_TTL = 600.0
_GSHEET_CACHE_LOCK = threading.Lock()


def _invalidate_gsheet_cache():
    with _GSHEET_CACHE_LOCK:
        _GSHEET_CACHE["ts"] = 0.0
        _GSHEET_CACHE["ss"] = None
        _GSHEET_CACHE["key"] = None


def _get_gsheet_spreadsheet():
    """Kết nối tới Google Spreadsheet bằng Service Account credentials (tái sử dụng kết nối trong 10 phút)."""
    import gspread
    from google.oauth2.service_account import Credentials

    sheet_id = _extract_sheet_id(os.environ.get("GOOGLE_SHEET_ID", ""))
    sa_raw = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    cache_key = (sheet_id, sa_raw[:64])
    now = time.monotonic()

    with _GSHEET_CACHE_LOCK:
        if (
            _GSHEET_CACHE["ss"] is not None
            and _GSHEET_CACHE["key"] == cache_key
            and (now - _GSHEET_CACHE["ts"]) < _GSHEET_CACHE_TTL
        ):
            return _GSHEET_CACHE["ss"]

        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        if sa_raw.startswith("{"):
            info = json.loads(sa_raw)
            creds = Credentials.from_service_account_info(info, scopes=scopes)
        else:
            sa_path = sa_raw if os.path.isabs(sa_raw) else os.path.join(BASE_DIR, sa_raw)
            creds = Credentials.from_service_account_file(sa_path, scopes=scopes)

        client = gspread.authorize(creds)
        ss = client.open_by_key(sheet_id)
        _GSHEET_CACHE["ts"] = time.monotonic()
        _GSHEET_CACHE["ss"] = ss
        _GSHEET_CACHE["key"] = cache_key
        return ss


def clean_person_name(name):
    """Chuẩn hóa tên nhân đinh để đối chiếu trùng lặp không phân biệt hoa/thường."""
    if not name:
        return ""
    s = re.sub(r'^(Cụ\s+bà|Cụ|Ông|Bà|Liệt\s+sỹ)\s*', '', str(name), flags=re.IGNORECASE).strip()
    s = re.sub(r'\(.*?\)', '', s).strip()
    return " ".join(s.lower().split())


def parse_lunar_date(date_str):
    """Phân tích ngày tháng Âm lịch (VD: '14/04 ÂL' hoặc '14 tháng Tư') -> ('14', 4)."""
    if not date_str:
        return None, None
    s = str(date_str).strip()
    s_clean = s.replace("ÂL", "").replace("AL", "").replace("âl", "").replace("al", "").strip()
    if "/" in s_clean:
        m_slash = re.search(r"([0-9]{1,2})\s*/\s*([0-9]{1,2})", s_clean)
        if m_slash:
            d = int(m_slash.group(1))
            m = int(m_slash.group(2))
            if 1 <= d <= 31 and 1 <= m <= 12:
                return f"{d:02d}", m
    if "tháng" in s.lower():
        parts = re.split(r"tháng", s, flags=re.IGNORECASE)
        d_part = re.sub(r"ngày", "", parts[0], flags=re.IGNORECASE).strip()
        m_part = parts[1].strip() if len(parts) > 1 else ""
        m_map = {
            "Mười Một": 11, "Mười Hai": 12, "Mười": 10, "Giêng": 1, "Hai": 2, "Ba": 3,
            "Tư": 4, "Năm": 5, "Sáu": 6, "Bảy": 7, "Tám": 8, "Chín": 9, "Chạp": 12
        }
        m = None
        for k, v in m_map.items():
            if k.lower() in m_part.lower():
                m = v
                break
        if m is None:
            digits = "".join(c for c in m_part if c.isdigit())
            if digits:
                m = int(digits)
        try:
            d_digits = "".join(c for c in d_part if c.isdigit())
            d = int(d_digits) if d_digits else 1
            return f"{d:02d}", m or 1
        except (ValueError, IndexError):
            pass
    return None, None


def create_backup(excel_path=EXCEL_PATH):
    """Sao lưu file Excel trước khi ghi dữ liệu mới, giữ tối đa 30 bản gần nhất."""
    if not os.path.exists(excel_path):
        return None
    os.makedirs(BACKUP_DIR, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = os.path.join(BACKUP_DIR, f"Danh_Sach_Nhan_Dinh_Ho_Bach_{ts}.xlsx")
    shutil.copy2(excel_path, backup_path)

    backups = sorted(
        [os.path.join(BACKUP_DIR, f) for f in os.listdir(BACKUP_DIR) if f.endswith(".xlsx")],
        key=os.path.getmtime,
    )
    while len(backups) > 30:
        oldest = backups.pop(0)
        try:
            os.remove(oldest)
        except OSError:
            pass
    return backup_path


def _parse_id_cha(raw_val):
    if raw_val is None or raw_val == "":
        return 0
    s = str(raw_val).strip()
    if s.isdigit():
        return int(s)
    return s if s and s != "0" else 0


def _pad_row(vals, size):
    row = list(vals[:size])
    while len(row) < size:
        row.append("")
    return row


def _build_records_from_rows(indexed_rows):
    records = []
    for row_idx, raw_vals in indexed_rows:
        vals = _pad_row(raw_vals, 24)
        if not vals[4] or str(vals[4]).strip() == "":
            continue

        stt_val = vals[0]
        try:
            stt_int = int(stt_val) if stt_val not in (None, "") else len(records) + 1
        except (ValueError, TypeError):
            stt_int = len(records) + 1

        records.append({
            "row_idx": row_idx,
            "stt": stt_int,
            "ma": str(vals[1] or "").strip(),
            "can": str(vals[2] or "").strip(),
            "doi": str(vals[3] or "").strip(),
            "ho_ten": str(vals[4] or "").strip(),
            "huy": str(vals[5] or "").strip(),
            "gioi_tinh": str(vals[6] or "Nam").strip(),
            "nam_sinh": str(vals[7] or "").strip(),
            "nam_mat": str(vals[8] or "").strip(),
            "ngay_gio": str(vals[9] or "").strip(),
            "cha": str(vals[10] or "").strip(),
            "me": str(vals[11] or "").strip(),
            "phoi_ngau": str(vals[12] or "").strip(),
            "mo_phan": str(vals[13] or "").strip(),
            "ghi_chu": str(vals[14] or "").strip(),
            "id_cha": _parse_id_cha(vals[15]),
            "ngay_mat": str(vals[16] or "").strip(),
            "sdt": str(vals[17] or "").strip(),
            "facebook": str(vals[18] or "").strip(),
            "dia_chi": str(vals[19] or "").strip(),
            "nghe_nghiep": str(vals[20] or "").strip(),
            "thu_tu": str(vals[21] or "").strip(),
            "mo_phan_gps": str(vals[22] or "").strip(),
            "anh_url": str(vals[23] or "").strip(),
        })

    stt_to_rec = {r["stt"]: r for r in records}
    ma_to_rec = {r["ma"]: r for r in records if r["ma"]}
    for r in records:
        if r["id_cha"]:
            parent_rec = stt_to_rec.get(r["id_cha"]) or ma_to_rec.get(r["id_cha"])
            if parent_rec:
                is_female_parent = (parent_rec.get("gioi_tinh") or "").strip().lower() == "nữ"
                if is_female_parent:
                    if not r["me"]:
                        r["me"] = parent_rec["ho_ten"]
                    if not r["cha"] or r["cha"].startswith("=") or r["cha"] == parent_rec["ho_ten"]:
                        r["cha"] = _extract_husband_name(parent_rec.get("phoi_ngau", ""))
                else:
                    if not r["cha"] or r["cha"].startswith("="):
                        r["cha"] = parent_rec["ho_ten"]
    return records


def _extract_husband_name(phoi_ngau: str) -> str:
    if not phoi_ngau:
        return ""
    s = str(phoi_ngau).split(";")[0].split("(")[0]
    s = re.sub(r"^(Chồng|Vợ|Ông|Bà\s*\d*)\s*:\s*", "", s.strip(), flags=re.IGNORECASE).strip()
    if not s or any(k in s.lower() for k in ("chưa", "không")):
        return ""
    return s


def _summarize_death_note(raw_note: str, max_len: int = 100) -> str:
    """Rút gọn ghi chú dài (tiểu sử nhiều đoạn) thành 1 dòng ngắn cho Lịch Kỵ Giỗ."""
    text = str(raw_note or "").strip()
    if not text:
        return ""
    first_line = next((ln.strip() for ln in text.splitlines() if ln.strip()), "")
    first_line = re.sub(r"\s+", " ", first_line).strip()
    if len(first_line) <= max_len:
        return first_line
    cut = first_line[:max_len].rsplit(" ", 1)[0].strip()
    return (cut or first_line[:max_len]).rstrip(" ,.;:-") + "..."


def _build_deaths_from_rows(indexed_gio_rows, records, spouse_branches=None):
    raw_deaths = []
    gio_items = []
    seen_keys = set()

    for row_idx, raw_vals in indexed_gio_rows:
        vals = _pad_row(raw_vals, 6)
        if not vals[2] or str(vals[2]).strip() == "":
            continue
        date_str = str(vals[1] or "").strip()
        name = str(vals[2] or "").strip()
        can = str(vals[3] or "").strip()
        mo = str(vals[4] or "").strip()
        ghi = str(vals[5] or "").strip()

        raw_deaths.append({
            "row_idx": row_idx,
            "stt": vals[0] or (len(raw_deaths) + 1),
            "ngay_str": date_str,
            "ten": name,
            "can": can,
            "mo": mo,
            "ghi": ghi,
        })

        d_str, m_num = parse_lunar_date(date_str)
        if d_str and m_num:
            name_clean = clean_person_name(name)
            name_core = re.sub(r'\(.*?\)', '', name_clean).strip()
            seen_keys.add((d_str, m_num, name_clean))
            seen_keys.add((d_str, m_num, name_core))
            gio_items.append({
                "row_idx": row_idx,
                "thang": m_num,
                "ngay": d_str,
                "ten": name,
                "can": can,
                "mo": mo,
                "ghi": ghi,
                "ngay_str": date_str,
            })

    # Tự động quét thêm từ Toàn bộ nhân đinh
    for r in records:
        if r["ngay_gio"]:
            d_str, m_num = parse_lunar_date(r["ngay_gio"])
            if d_str and m_num:
                name_clean = clean_person_name(r["ho_ten"])
                name_core = re.sub(r'\(.*?\)', '', name_clean).strip()
                if (d_str, m_num, name_clean) not in seen_keys and (d_str, m_num, name_core) not in seen_keys:
                    seen_keys.add((d_str, m_num, name_clean))
                    seen_keys.add((d_str, m_num, name_core))
                    note_parts = []
                    full_parts = []
                    if r["cha"]:
                        note_parts.append(f"Con ông {r['cha']}")
                        full_parts.append(f"Con ông {r['cha']}")
                    if r["me"]:
                        note_parts.append(f"Mẹ: {r['me']}")
                        full_parts.append(f"Mẹ: {r['me']}")
                    if r["ghi_chu"]:
                        full_parts.append(r["ghi_chu"])
                        short_note = _summarize_death_note(r["ghi_chu"], max_len=100)
                        if short_note:
                            note_parts.append(short_note)
                    date_display = f"{d_str} {MONTH_VIETNAMESE.get(m_num, f'tháng {m_num}')}"
                    gio_items.append({
                        "thang": m_num,
                        "ngay": d_str,
                        "ten": r["ho_ten"],
                        "can": f"{r['can']} - {r['doi']}",
                        "mo": r["mo_phan"],
                        "ghi": " • ".join(note_parts),
                        "ghi_full": " • ".join(full_parts),
                        "ngay_str": date_display,
                    })

    # Quét ngày giỗ Vợ/Chồng trực tiếp từ nguồn gốc 'nhanh_phoi_ngau' (fallback sang phoi_ngau nếu chưa có sheet)
    if spouse_branches:
        by_stt = {r["stt"]: r for r in records}
        for sb in spouse_branches:
            links = sb.get("links") or ([{
                "stt_lien_ket": sb.get("stt_lien_ket", 0),
                "quan_he": sb.get("quan_he", ""),
            }] if sb.get("stt_lien_ket") else [])
            direct_links = [lk for lk in links if _is_direct_spouse_relation(lk.get("quan_he", ""))]
            if not direct_links:
                continue
            raw_date = str(sb.get("ngay_gio") or "").strip()
            if not raw_date:
                nm_low = str(sb.get("nam_mat") or "").lower()
                m_alt = re.search(r"([0-9]{1,2}\s*/\s*[0-9]{1,2})", nm_low)
                if m_alt and "mất" in nm_low:
                    raw_date = m_alt.group(1)
            if not raw_date:
                continue
            d_str, m_num = parse_lunar_date(raw_date.replace(" ", ""))
            if not (d_str and m_num):
                continue
            name = str(sb.get("ho_ten") or "").strip()
            name = re.sub(r"^(Ông|Bà\s*\d*|Bà\s+cả|Bà\s+hai|Bà\s+ba|Bà\s+tư|Chồng|Vợ)\s*[:：]\s*", "", name, flags=re.IGNORECASE).strip()
            name_clean = clean_person_name(name)
            name_core = re.sub(r"\(.*?\)", "", name_clean).strip()
            if not name or (d_str, m_num, name_clean) in seen_keys or (d_str, m_num, name_core) in seen_keys:
                continue
            seen_keys.add((d_str, m_num, name_clean))
            seen_keys.add((d_str, m_num, name_core))
            r = by_stt.get(direct_links[0].get("stt_lien_ket"))
            is_female_person = r and (r.get("gioi_tinh") or "").strip().lower() == "nữ"
            is_elder = r and any(f"Đời {i}" in r["doi"] for i in range(1, 7))
            rel_names = [by_stt[lk.get("stt_lien_ket")]["ho_ten"] for lk in direct_links if by_stt.get(lk.get("stt_lien_ket"))]
            if is_female_person:
                title = f"Cụ ông {name}" if is_elder else f"Ông {name}"
                rel_note = f"Chồng bà {', '.join(rel_names)}" if rel_names else "Phối ngẫu"
            else:
                title = f"Cụ bà {name}" if is_elder else f"Bà {name}"
                rel_note = f"Vợ ông {', '.join(rel_names)}" if rel_names else "Phối ngẫu"
            can_doi = f"{r['can']} - {r['doi']}".strip(" -") if r else "Nhánh Phối Ngẫu"
            date_display = f"{d_str} {MONTH_VIETNAMESE.get(m_num, f'tháng {m_num}')}"
            short_sb_note = _summarize_death_note(sb.get("ghi_chu") or "", max_len=100)
            note_parts = [x for x in [
                f"Mất: {sb['nam_mat']}" if sb.get("nam_mat") else "",
                rel_note,
                short_sb_note,
            ] if x]
            full_parts = [x for x in [
                f"Mất: {sb['nam_mat']}" if sb.get("nam_mat") else "",
                sb.get("ghi_chu") or "",
                rel_note,
            ] if x]
            gio_items.append({
                "thang": m_num,
                "ngay": d_str,
                "ten": title,
                "can": can_doi,
                "mo": sb.get("mo_phan") or "",
                "ghi": " • ".join(note_parts),
                "ghi_full": " • ".join(full_parts),
                "ngay_str": date_display,
            })
    else:
        # Fallback cho dữ liệu cũ chưa khởi tạo sheet nhanh_phoi_ngau
        for r in records:
            pn = r.get("phoi_ngau", "")
            if not pn:
                continue
            for part in pn.split(";"):
                part = part.strip()
                if not part:
                    continue
                lower = part.lower()
                if not any(k in lower for k in ["mất", "giỗ"]):
                    continue
                date_match = re.search(r'giỗ\s*([0-9]{1,2}\s*/\s*[0-9]{1,2})\s*(?:âl|al)?', lower)
                if not date_match:
                    date_match = re.search(r'giỗ\s*(?:ngày\s*)?([0-9]{1,2}\s*tháng\s*(?:[0-9]{1,2}|giêng|chạp))', lower)
                if not date_match:
                    date_match = re.search(r'mất\s*([0-9]{1,2}\s*/\s*[0-9]{1,2})\s*(?:âl|al)?', lower)
                if not date_match:
                    date_match = re.search(r'mất\s*(?:ngày\s*)?([0-9]{1,2}\s*tháng\s*(?:[0-9]{1,2}|giêng|chạp))', lower)
                if not date_match:
                    continue
                date_raw = date_match.group(1).replace(" ", "")
                d_str, m_num = parse_lunar_date(date_raw)
                if not (d_str and m_num):
                    continue

                clean_part = re.sub(r'^(Ông|Bà\s+\d*:|Bà\s+cả:|Bà\s+hai:|Bà\s+ba:|Bà\s+tư:)\s*', '', part, flags=re.IGNORECASE).strip()
                name = clean_part.split("(")[0].split(",")[0].strip()
                name = re.sub(r'\s+(?:sinh|mất|thọ|giỗ|quê|người)\b.*$', '', name, flags=re.IGNORECASE).strip()
                name_clean = clean_person_name(name)
                name_core = re.sub(r'\(.*?\)', '', name_clean).strip()

                if name and (d_str, m_num, name_clean) not in seen_keys and (d_str, m_num, name_core) not in seen_keys:
                    seen_keys.add((d_str, m_num, name_clean))
                    seen_keys.add((d_str, m_num, name_core))
                    is_female_person = (r.get("gioi_tinh") or "").strip().lower() == "nữ"
                    is_elder = any(f"Đời {i}" in r["doi"] for i in range(1, 7))
                    if is_female_person:
                        title = f"Cụ ông {name}" if is_elder else f"Ông {name}"
                        rel_note = f"Chồng bà {r['ho_ten']}"
                    else:
                        title = f"Cụ bà {name}" if is_elder else f"Bà {name}"
                        rel_note = f"Vợ ông {r['ho_ten']}"
                    can_doi = f"{r['can']} - {r['doi']}".strip(" -")
                    date_display = f"{d_str} {MONTH_VIETNAMESE.get(m_num, f'tháng {m_num}')}"
                    gio_items.append({
                        "thang": m_num,
                        "ngay": d_str,
                        "ten": title,
                        "can": can_doi,
                        "mo": "",
                        "ghi": f"{part}. {rel_note}",
                        "ngay_str": date_display,
                    })

    gio_items.sort(key=lambda x: (x["thang"], int(x["ngay"])))
    return gio_items, raw_deaths


_DATA_CACHE = {"ts": 0.0, "data": None}
_DATA_CACHE_TTL = 60.0
_DATA_CACHE_LOCK = threading.Lock()


def _invalidate_data_cache():
    with _DATA_CACHE_LOCK:
        _DATA_CACHE["ts"] = 0.0
        _DATA_CACHE["data"] = None


def _invalidates_data_cache(func):
    @functools.wraps(func)
    def wrapper(*args, **kwargs):
        try:
            return func(*args, **kwargs)
        finally:
            _invalidate_data_cache()
    return wrapper


def load_all_data(excel_path=EXCEL_PATH):
    """Đọc toàn bộ nhân đinh (21 cột) và lịch kỵ giỗ từ Google Sheets hoặc Excel."""
    if _use_gsheets(excel_path):
        now = time.monotonic()
        with _DATA_CACHE_LOCK:
            if _DATA_CACHE["data"] is not None and (now - _DATA_CACHE["ts"]) < _DATA_CACHE_TTL:
                return copy.deepcopy(_DATA_CACHE["data"])

        ss = _get_gsheet_spreadsheet()
        all_rows = gio_rows = sb_rows = lk_rows = None
        try:
            batch = ss.values_batch_get([
                "Toàn bộ nhân đinh!A1:Z",
                "Bảng Kỵ Giỗ!A1:H",
                f"{SPOUSE_BRANCH_SHEET_NAME}!A1:R",
                f"{SPOUSE_LINK_SHEET_NAME}!A1:F",
            ])
            vrs = batch.get("valueRanges", [])
            if len(vrs) == 4:
                all_rows = vrs[0].get("values", [])
                gio_rows = vrs[1].get("values", [])
                sb_rows = vrs[2].get("values", [])
                lk_rows = vrs[3].get("values", [])
        except Exception:
            all_rows = None

        if all_rows is None:
            ws_all = ss.worksheet("Toàn bộ nhân đinh")
            all_rows = ws_all.get_all_values()
            try:
                gio_rows = ss.worksheet("Bảng Kỵ Giỗ").get_all_values()
            except Exception:
                gio_rows = []
            try:
                sb_rows = ss.worksheet(SPOUSE_BRANCH_SHEET_NAME).get_all_values()
            except Exception:
                sb_rows = []
            try:
                lk_rows = ss.worksheet(SPOUSE_LINK_SHEET_NAME).get_all_values()
            except Exception:
                lk_rows = []

        indexed_people = [(idx + 1, row) for idx, row in enumerate(all_rows) if idx >= 4]
        records = _build_records_from_rows(indexed_people)
        indexed_gio = [(idx + 1, row) for idx, row in enumerate(gio_rows or []) if idx >= 4]
        sb_items = _parse_spouse_branch_rows(sb_rows or [])
        sb_links = _parse_spouse_link_rows(lk_rows or [])
        sb_items = _merge_members_and_links(sb_items, sb_links)

        gio_items, raw_deaths = _build_deaths_from_rows(indexed_gio, records, spouse_branches=sb_items)
        result = {"people": records, "deaths": gio_items, "raw_deaths": raw_deaths, "spouse_branches": sb_items}
        with _DATA_CACHE_LOCK:
            _DATA_CACHE["ts"] = time.monotonic()
            _DATA_CACHE["data"] = result
        return copy.deepcopy(result)

    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Không tìm thấy file Excel tại {excel_path}")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws_all = wb["Toàn bộ nhân đinh"]
    indexed_people = [
        (r, [ws_all.cell(row=r, column=c).value for c in range(1, 25)])
        for r in range(5, ws_all.max_row + 1)
    ]
    records = _build_records_from_rows(indexed_people)

    indexed_gio = []
    if "Bảng Kỵ Giỗ" in wb.sheetnames:
        ws_gio = wb["Bảng Kỵ Giỗ"]
        indexed_gio = [
            (r, [ws_gio.cell(row=r, column=c).value for c in range(1, 7)])
            for r in range(5, ws_gio.max_row + 1)
        ]

    sb_items = []
    sb_links = []
    if SPOUSE_BRANCH_SHEET_NAME in wb.sheetnames:
        ws_sb = wb[SPOUSE_BRANCH_SHEET_NAME]
        sb_rows = [[ws_sb.cell(r, c).value for c in range(1, len(SPOUSE_BRANCH_HEADERS) + 1)] for r in range(1, ws_sb.max_row + 1)]
        sb_items = _parse_spouse_branch_rows(sb_rows)
    if SPOUSE_LINK_SHEET_NAME in wb.sheetnames:
        ws_lk = wb[SPOUSE_LINK_SHEET_NAME]
        lk_rows = [[ws_lk.cell(r, c).value for c in range(1, len(SPOUSE_LINK_HEADERS) + 1)] for r in range(1, ws_lk.max_row + 1)]
        sb_links = _parse_spouse_link_rows(lk_rows)
    sb_items = _merge_members_and_links(sb_items, sb_links)

    gio_items, raw_deaths = _build_deaths_from_rows(indexed_gio, records, spouse_branches=sb_items)
    wb.close()
    return {"people": records, "deaths": gio_items, "raw_deaths": raw_deaths, "spouse_branches": sb_items}


def parse_allowed_cans(role_str: str):
    """Phân tích danh sách Can được phép sửa từ cột Vai trò (None = toàn quyền)."""
    s = str(role_str or "").strip()
    if not s:
        return None
    low = s.lower()
    cans = []
    for num in ("1", "2", "3", "4"):
        if re.search(rf"\bcan\s*{num}\b", low):
            cans.append(f"Can {num}")
    if "tiểu chi 1" in low or "tieu chi 1" in low:
        cans.append("Tiểu Chi 1")
    if "trung chi 2" in low or "trung chi ii" in low:
        cans.append("Trung Chi 2")
    return cans if cans else None


def parse_allowed_nodes(role_str: str):
    """Phân tích danh sách Node (STT hoặc Mã ĐD) được cấp quyền từ cột Vai trò."""
    s = str(role_str or "").strip()
    if not s:
        return []
    nodes = []
    # Bắt dạng: Node 14, #14, STT 14
    for m in re.finditer(r"(?:node\s*|stt\s*|#)(\d+)\b", s, flags=re.IGNORECASE):
        val = str(int(m.group(1)))
        if val not in nodes:
            nodes.append(val)
    # Bắt dạng Mã định danh: C1-D6-01, TC1-D1-01, KP-01
    for m in re.finditer(r"\b(?:C[1-4]-D\d+-\d+|TC\d+-D\d+-\d+|KP-\d+)\b", s, flags=re.IGNORECASE):
        code = m.group(0).upper()
        if code not in nodes:
            nodes.append(code)
    return nodes


def get_authorized_stt_set(user: dict, people: list):
    """
    Trả về tập hợp STT mà user có toàn quyền (node được cấp + toàn bộ hậu duệ bên dưới).
    Trả về None nếu user có toàn quyền (Admin / Biên tập).
    """
    allowed_cans = user.get("allowed_cans") or []
    allowed_nodes = user.get("allowed_nodes") or []
    if not allowed_cans and not allowed_nodes:
        return None

    by_ma = {str(p.get("ma") or "").strip().upper(): p["stt"] for p in people if p.get("ma")}
    children_map = {}
    allowed_set = set()
    queue = []

    for p in people:
        pid = p.get("id_cha") or 0
        if isinstance(pid, int) and pid > 0:
            children_map.setdefault(pid, []).append(p["stt"])
        if allowed_cans and p.get("can") in allowed_cans:
            if p["stt"] not in allowed_set:
                allowed_set.add(p["stt"])
                queue.append(p["stt"])

    for tok in allowed_nodes:
        t = str(tok).strip()
        stt_val = int(t) if t.isdigit() else by_ma.get(t.upper())
        if stt_val and stt_val not in allowed_set:
            allowed_set.add(stt_val)
            queue.append(stt_val)

    while queue:
        cur = queue.pop(0)
        for child_stt in children_map.get(cur, []):
            if child_stt not in allowed_set:
                allowed_set.add(child_stt)
                queue.append(child_stt)

    return allowed_set


USER_SHEET_NAME = "nguoi_dung"
USER_SHEET_HEADERS = ["Email", "Họ tên", "Vai trò", "Trạng thái", "Ghi chú", "ID_NHAN_DINH"]
_USER_SHEET_CACHE = {"ts": 0.0, "rows": None, "key": None}
_USER_SHEET_CACHE_TTL = 60.0
_USER_SHEET_CACHE_LOCK = threading.Lock()


def _invalidate_user_cache():
    with _USER_SHEET_CACHE_LOCK:
        _USER_SHEET_CACHE["ts"] = 0.0
        _USER_SHEET_CACHE["rows"] = None
        _USER_SHEET_CACHE["key"] = None


def _is_active_user_status(status: str) -> bool:
    s = str(status or "").strip().lower()
    if s in ("khóa", "khoa", "tạm khóa", "tam khoa", "chờ duyệt", "cho duyet", "pending", "inactive", "disabled", "từ chối", "tu choi", "0", "false"):
        return False
    return True


def _read_user_sheet_rows(excel_path=EXCEL_PATH) -> list[list]:
    is_gs = _use_gsheets(excel_path)
    cache_key = "gsheets" if is_gs else os.path.abspath(excel_path)
    now = time.monotonic()
    with _USER_SHEET_CACHE_LOCK:
        if (
            _USER_SHEET_CACHE["rows"] is not None
            and _USER_SHEET_CACHE["key"] == cache_key
            and (now - _USER_SHEET_CACHE["ts"]) < _USER_SHEET_CACHE_TTL
        ):
            return _USER_SHEET_CACHE["rows"]

    if is_gs:
        try:
            ss = _get_gsheet_spreadsheet()
            ws = ss.worksheet(USER_SHEET_NAME)
            rows = ws.get_all_values()
            with _USER_SHEET_CACHE_LOCK:
                _USER_SHEET_CACHE["ts"] = time.monotonic()
                _USER_SHEET_CACHE["rows"] = rows
                _USER_SHEET_CACHE["key"] = cache_key
            return rows
        except Exception as exc:
            if "WorksheetNotFound" in type(exc).__name__:
                return []
            with _USER_SHEET_CACHE_LOCK:
                if _USER_SHEET_CACHE["rows"] is not None and _USER_SHEET_CACHE["key"] == cache_key:
                    return _USER_SHEET_CACHE["rows"]
            raise RuntimeError(f"Lỗi tạm thời đọc sheet {USER_SHEET_NAME}: {exc}") from exc
    if not os.path.exists(excel_path):
        return []
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    if USER_SHEET_NAME not in wb.sheetnames:
        wb.close()
        return []
    ws = wb[USER_SHEET_NAME]
    rows = [[ws.cell(r, c).value for c in range(1, max(ws.max_column, 6) + 1)] for r in range(1, ws.max_row + 1)]
    wb.close()
    return rows


def _detect_user_columns(rows: list[list]) -> tuple[int, int, int, int, int, int, int, int | None, int]:
    header_idx = None
    stt_col, email_col, name_col, role_col, status_col, note_col, person_stt_col = -1, 0, 1, 2, 3, -1, -1
    for idx, row in enumerate(rows[:10]):
        lowered = [str(c or "").strip().lower() for c in row]
        if "email" in lowered:
            header_idx = idx
            email_col = lowered.index("email")
            for col_i, h in enumerate(lowered):
                if h == "stt":
                    stt_col = col_i
                elif h in ("id_nhan_dinh", "person_stt", "id nhân đinh", "id gia phả", "id cây"):
                    person_stt_col = col_i
                elif "tên" in h or "name" in h:
                    name_col = col_i
                elif "vai trò" in h or "role" in h or "quyền" in h:
                    role_col = col_i
                elif "trạng thái" in h or "status" in h:
                    status_col = col_i
                elif "ghi chú" in h or "note" in h or "giới thiệu" in h:
                    note_col = col_i
            break
    start_idx = (header_idx + 1) if header_idx is not None else 1
    return start_idx, stt_col, email_col, name_col, role_col, status_col, note_col, header_idx, person_stt_col


def load_all_user_records(excel_path=EXCEL_PATH) -> list[dict]:
    """Đọc toàn bộ danh sách người dùng (bao gồm Hoạt động, Chờ duyệt, Tạm khóa) từ sheet 'nguoi_dung'."""
    rows = _read_user_sheet_rows(excel_path=excel_path)
    if not rows:
        return []
    start_idx, _, email_col, name_col, role_col, status_col, note_col, _, person_stt_col = _detect_user_columns(rows)
    items = []
    for r_offset, row in enumerate(rows[start_idx:], start=start_idx + 1):
        if len(row) <= email_col:
            continue
        email = str(row[email_col] or "").strip().lower()
        if not email or ("@" not in email and not email.startswith("fb:") and not email.isdigit()):
            continue
        status = str(row[status_col] if len(row) > status_col else "").strip() or "Hoạt động"
        role_val = str(row[role_col] if len(row) > role_col else "").strip() or "Viewer"
        note_val = str(row[note_col] if (note_col >= 0 and len(row) > note_col) else "").strip()
        raw_pstt = str(row[person_stt_col] if (person_stt_col >= 0 and len(row) > person_stt_col) else "").strip()
        try:
            person_stt_val = int(raw_pstt) if raw_pstt else 0
        except ValueError:
            person_stt_val = 0
        items.append({
            "row_idx": r_offset,
            "email": email,
            "name": str(row[name_col] if len(row) > name_col else "").strip() or email,
            "role": role_val,
            "status": status,
            "note": note_val,
            "person_stt": person_stt_val,
        })
    return items


def load_authorized_users(excel_path=EXCEL_PATH) -> dict:
    """Đọc danh sách tài khoản đang hoạt động từ sheet 'nguoi_dung'."""
    users = {}
    for rec in load_all_user_records(excel_path=excel_path):
        if not _is_active_user_status(rec["status"]):
            continue
        role_val = rec["role"]
        users[rec["email"]] = {
            "email": rec["email"],
            "name": rec["name"],
            "role": role_val,
            "allowed_cans": parse_allowed_cans(role_val),
            "allowed_nodes": parse_allowed_nodes(role_val),
            "status": rec["status"],
            "person_stt": rec.get("person_stt", 0),
        }
    return users


def register_pending_user(email: str, name: str, note: str = "", excel_path=EXCEL_PATH) -> dict:
    """Ghi nhận tài khoản mới vào sheet 'nguoi_dung' với trạng thái 'Chờ duyệt' nếu chưa tồn tại."""
    norm_email = str(email or "").strip().lower()
    if not norm_email:
        raise ValueError("Thiếu định danh tài khoản.")
    existing = next((u for u in load_all_user_records(excel_path=excel_path) if u["email"] == norm_email), None)
    if existing:
        if note and not existing.get("note"):
            return update_user_access(norm_email, existing["role"], existing["status"], name=name or existing["name"], note=note, excel_path=excel_path)
        return existing

    rows = _read_user_sheet_rows(excel_path=excel_path)
    if not rows:
        start_idx, stt_col, email_col, name_col, role_col, status_col, note_col, header_idx, _ = (1, -1, 0, 1, 2, 3, 4, 0, 5)
    else:
        start_idx, stt_col, email_col, name_col, role_col, status_col, note_col, header_idx, _ = _detect_user_columns(rows)

    if note_col < 0:
        note_col = max(stt_col, email_col, name_col, role_col, status_col) + 1

    width = max(stt_col, email_col, name_col, role_col, status_col, note_col) + 1
    new_row = [""] * width
    if stt_col >= 0:
        max_stt = 0
        for r in rows[start_idx:]:
            if len(r) > stt_col and str(r[stt_col] or "").strip().isdigit():
                max_stt = max(max_stt, int(str(r[stt_col]).strip()))
        new_row[stt_col] = str(max_stt + 1)
    new_row[email_col] = norm_email
    new_row[name_col] = str(name or norm_email).strip()
    new_row[role_col] = "Viewer"
    new_row[status_col] = "Chờ duyệt"
    new_row[note_col] = str(note or "").strip()

    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        try:
            ws = ss.worksheet(USER_SHEET_NAME)
        except Exception:
            ws = ss.add_worksheet(title=USER_SHEET_NAME, rows=500, cols=max(6, width))
            ws.update("A1:F1", [USER_SHEET_HEADERS])
        if header_idx is not None and len(rows[header_idx]) <= note_col:
            col_ltr = chr(ord("A") + note_col)
            if ws.col_count <= note_col:
                ws.add_cols(note_col + 1 - ws.col_count)
            ws.update(f"{col_ltr}{header_idx + 1}", [["Ghi chú"]], value_input_option="USER_ENTERED")
        anchor_row = (header_idx + 1) if header_idx is not None else 1
        ws.append_row(new_row, value_input_option="USER_ENTERED", table_range=f"A{anchor_row}")
    else:
        wb = openpyxl.load_workbook(excel_path)
        if USER_SHEET_NAME not in wb.sheetnames:
            ws = wb.create_sheet(title=USER_SHEET_NAME)
            ws.append(USER_SHEET_HEADERS)
        else:
            ws = wb[USER_SHEET_NAME]
            if header_idx is not None and not ws.cell(header_idx + 1, note_col + 1).value:
                ws.cell(header_idx + 1, note_col + 1, "Ghi chú")
        ws.append(new_row)
        wb.save(excel_path)
        wb.close()
    _invalidate_user_cache()
    return {"email": norm_email, "name": new_row[name_col], "role": "Viewer", "status": "Chờ duyệt", "note": new_row[note_col]}


def update_user_access(
    email: str,
    role: str,
    status: str,
    name: str | None = None,
    note: str | None = None,
    row_idx: int | None = None,
    person_stt: int | None = None,
    excel_path=EXCEL_PATH,
) -> dict:
    """Cập nhật vai trò / trạng thái / ID nhân đinh trên cây cho tài khoản trong sheet 'nguoi_dung'."""
    norm_email = str(email or "").strip().lower()
    rows = _read_user_sheet_rows(excel_path=excel_path)
    if not rows:
        raise ValueError("Không tìm thấy sheet 'nguoi_dung'.")
    start_idx, stt_col, email_col, name_col, role_col, status_col, note_col, header_idx, person_stt_col = _detect_user_columns(rows)
    target_row_idx = None
    current_row = None
    for r_offset, row in enumerate(rows[start_idx:], start=start_idx + 1):
        if len(row) > email_col and str(row[email_col] or "").strip().lower() == norm_email:
            if row_idx is not None and r_offset != int(row_idx):
                continue
            target_row_idx = r_offset
            current_row = list(row)
            break
    if target_row_idx is None and row_idx is not None:
        for r_offset, row in enumerate(rows[start_idx:], start=start_idx + 1):
            if len(row) > email_col and str(row[email_col] or "").strip().lower() == norm_email:
                target_row_idx = r_offset
                current_row = list(row)
                break
    if not target_row_idx or current_row is None:
        raise ValueError(f"Không tìm thấy tài khoản '{norm_email}' trong sheet 'nguoi_dung'.")

    eff_note_col = note_col if note_col >= 0 else (max(stt_col, email_col, name_col, role_col, status_col) + 1)
    eff_person_stt_col = person_stt_col if person_stt_col >= 0 else (max(stt_col, email_col, name_col, role_col, status_col, eff_note_col) + 1)
    max_col = max(stt_col, email_col, name_col, role_col, status_col, eff_note_col, eff_person_stt_col if person_stt is not None else 0) + 1
    while len(current_row) < max_col:
        current_row.append("")
    if name is not None and str(name).strip():
        current_row[name_col] = str(name).strip()
    current_row[role_col] = str(role or "Viewer").strip() or "Viewer"
    current_row[status_col] = str(status or "Hoạt động").strip() or "Hoạt động"
    if note is not None:
        current_row[eff_note_col] = str(note).strip()
    if person_stt is not None:
        current_row[eff_person_stt_col] = str(int(person_stt)) if int(person_stt) > 0 else ""

    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet(USER_SHEET_NAME)
        if ws.col_count < len(current_row):
            ws.add_cols(len(current_row) - ws.col_count)
        if person_stt is not None and person_stt_col < 0 and header_idx is not None:
            p_col_ltr = chr(ord("A") + eff_person_stt_col)
            ws.update(f"{p_col_ltr}{header_idx + 1}", [["ID_NHAN_DINH"]], value_input_option="USER_ENTERED")
        end_col_letter = chr(ord("A") + len(current_row) - 1)
        ws.update(f"A{target_row_idx}:{end_col_letter}{target_row_idx}", [current_row], value_input_option="USER_ENTERED")
    else:
        wb = openpyxl.load_workbook(excel_path)
        ws = wb[USER_SHEET_NAME]
        if person_stt is not None and person_stt_col < 0 and header_idx is not None:
            ws.cell(header_idx + 1, eff_person_stt_col + 1, "ID_NHAN_DINH")
        for col_idx, val in enumerate(current_row, start=1):
            ws.cell(target_row_idx, col_idx, val)
        wb.save(excel_path)
        wb.close()
    _invalidate_user_cache()
    raw_pstt = str(current_row[eff_person_stt_col] if len(current_row) > eff_person_stt_col else "").strip()
    try:
        saved_person_stt = int(raw_pstt) if raw_pstt else 0
    except ValueError:
        saved_person_stt = 0
    if saved_person_stt > 0 and _is_active_user_status(current_row[status_col]):
        _sync_user_contact_to_person(saved_person_stt, norm_email, excel_path=excel_path)
    return {
        "email": norm_email,
        "name": str(current_row[name_col]).strip(),
        "role": current_row[role_col],
        "status": current_row[status_col],
        "note": str(current_row[eff_note_col]).strip() if note_col >= 0 or note is not None else "",
        "person_stt": saved_person_stt,
    }


def _format_user_contact_value(identity: str) -> str:
    s = str(identity or "").strip()
    if not s:
        return ""
    low = s.lower()
    if low.startswith("fb:"):
        fb_id = s[3:].strip()
        return f"https://www.facebook.com/{fb_id}" if fb_id else ""
    if s.isdigit():
        return f"https://www.facebook.com/{s}"
    return low


@_invalidates_data_cache
def _sync_user_contact_to_person(person_stt: int, identity: str, excel_path=EXCEL_PATH) -> bool:
    """Cập nhật cột Link Facebook (cột S / cột 19) của nhân đinh khi phê duyệt tài khoản."""
    contact_val = _format_user_contact_value(identity)
    if not contact_val or int(person_stt or 0) <= 0:
        return False

    target_stt = int(person_stt)
    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet("Toàn bộ nhân đinh")
        all_rows = ws.get_all_values()
        for idx, row in enumerate(all_rows):
            if idx < 4 or not row:
                continue
            s = str(row[0] or "").strip()
            if s.isdigit() and int(s) == target_stt:
                existing = str(row[18] if len(row) > 18 else "").strip()
                if contact_val.lower() in existing.lower():
                    return False
                new_val = f"{existing}; {contact_val}" if existing else contact_val
                ws.update(f"S{idx + 1}", [[new_val]], value_input_option="USER_ENTERED")
                return True
        return False

    if not os.path.exists(excel_path):
        return False
    wb = openpyxl.load_workbook(excel_path)
    if "Toàn bộ nhân đinh" not in wb.sheetnames:
        wb.close()
        return False
    ws = wb["Toàn bộ nhân đinh"]
    updated = False
    for r in range(5, ws.max_row + 1):
        s = str(ws.cell(r, 1).value or "").strip()
        if s.isdigit() and int(s) == target_stt:
            existing = str(ws.cell(r, 19).value or "").strip()
            if contact_val.lower() not in existing.lower():
                new_val = f"{existing}; {contact_val}" if existing else contact_val
                ws.cell(r, 19, new_val)
                updated = True
            break
    if updated:
        wb.save(excel_path)
    wb.close()
    return updated


def delete_user_record(email: str, row_idx: int | None = None, excel_path=EXCEL_PATH) -> bool:
    """Xóa một tài khoản khỏi sheet 'nguoi_dung'."""
    norm_email = str(email or "").strip().lower()
    rows = _read_user_sheet_rows(excel_path=excel_path)
    if not rows:
        raise ValueError("Không tìm thấy sheet 'nguoi_dung'.")
    start_idx, _, email_col, *_ = _detect_user_columns(rows)
    target_row_idx = None
    for r_offset, row in enumerate(rows[start_idx:], start=start_idx + 1):
        if len(row) > email_col and str(row[email_col] or "").strip().lower() == norm_email:
            if row_idx is not None and r_offset != int(row_idx):
                continue
            target_row_idx = r_offset
            break
    if target_row_idx is None and row_idx is not None:
        for r_offset, row in enumerate(rows[start_idx:], start=start_idx + 1):
            if len(row) > email_col and str(row[email_col] or "").strip().lower() == norm_email:
                target_row_idx = r_offset
                break
    if not target_row_idx:
        raise ValueError(f"Không tìm thấy tài khoản '{norm_email}'.")
    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet(USER_SHEET_NAME)
        ws.delete_rows(target_row_idx)
        _invalidate_user_cache()
        return True
    wb = openpyxl.load_workbook(excel_path)
    ws = wb[USER_SHEET_NAME]
    ws.delete_rows(target_row_idx, 1)
    wb.save(excel_path)
    wb.close()
    _invalidate_user_cache()
    return True


def _generate_ma_dd(can, doi, stt):
    can_code = "KP"
    if can == "Can 1":
        can_code = "C1"
    elif can == "Can 2":
        can_code = "C2"
    elif can == "Can 3":
        can_code = "C3"
    elif can == "Can 4":
        can_code = "C4"
    elif "Tiểu Chi" in can:
        can_code = "TC1"
    doi_digits = "".join(c for c in str(doi) if c.isdigit())
    doi_code = f"D{doi_digits}" if doi_digits else "D0"
    return f"{can_code}-{doi_code}-{stt:02d}"


def _write_person_row(ws, row_idx, vals):
    font_cell = Font(name="Times New Roman", size=11)
    align_left = Alignment(wrap_text=True, vertical="center", horizontal="left")
    align_center = Alignment(vertical="center", horizontal="center")
    for col_idx, val in enumerate(vals, start=1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.value = val
        cell.font = font_cell
        cell.alignment = align_center if col_idx in (1, 2, 4, 7, 16) else align_left


def _find_last_data_row(ws, name_col=5):
    last_row = 4
    for r in range(5, ws.max_row + 1):
        if ws.cell(row=r, column=name_col).value:
            last_row = r
    return last_row


def _normalize_gps(val) -> str:
    """Chuẩn hóa và kiểm tra tọa độ GPS dạng 'lat, lng'."""
    s = str(val or "").strip()
    if not s:
        return ""
    m = re.match(r"^\s*(-?\d+(?:\.\d+)?)\s*[,;\s]\s*(-?\d+(?:\.\d+)?)\s*$", s)
    if not m:
        raise ValueError("Tọa độ GPS không hợp lệ. Vui lòng nhập dạng 'Vĩ độ, Kinh độ' (VD: 18.6795, 105.6813).")
    lat = float(m.group(1))
    lng = float(m.group(2))
    if not (-90.0 <= lat <= 90.0 and -180.0 <= lng <= 180.0):
        raise ValueError("Tọa độ GPS ngoài phạm vi hợp lệ (Lat: -90..90, Long: -180..180).")
    return f"{lat:.6f}, {lng:.6f}"


def _build_person_row_vals(stt, ma, can, doi, ho_ten, payload, cha_name, id_cha):
    return [
        stt,
        ma,
        can,
        doi,
        ho_ten,
        str(payload.get("huy") or "").strip(),
        str(payload.get("gioi_tinh") or "Nam").strip(),
        str(payload.get("nam_sinh") or "").strip(),
        str(payload.get("nam_mat") or "").strip(),
        str(payload.get("ngay_gio") or "").strip(),
        cha_name,
        str(payload.get("me") or "").strip(),
        str(payload.get("phoi_ngau") or "").strip(),
        str(payload.get("mo_phan") or "").strip(),
        str(payload.get("ghi_chu") or "").strip(),
        id_cha if id_cha else 0,
        str(payload.get("ngay_mat") or "").strip(),
        str(payload.get("sdt") or "").strip(),
        str(payload.get("facebook") or "").strip(),
        str(payload.get("dia_chi") or "").strip(),
        str(payload.get("nghe_nghiep") or "").strip(),
        str(payload.get("thu_tu") or "").strip(),
        _normalize_gps(payload.get("mo_phan_gps")),
        str(payload.get("anh_url") or "").strip(),
    ]


@_invalidates_data_cache
def add_person(payload, excel_path=EXCEL_PATH):
    """Thêm mới một nhân đinh vào Google Sheets hoặc Excel."""
    ho_ten = str(payload.get("ho_ten") or "").strip()
    if not ho_ten:
        raise ValueError("Họ và tên không được để trống.")

    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet("Toàn bộ nhân đinh")
        all_rows = ws.get_all_values()
        max_stt = 0
        stt_to_name = {}
        last_row = 4
        for idx, row in enumerate(all_rows):
            if idx < 4:
                continue
            if len(row) > 4 and str(row[4]).strip():
                last_row = idx + 1
                if str(row[0]).strip().isdigit():
                    s_int = int(row[0])
                    max_stt = max(max_stt, s_int)
                    stt_to_name[s_int] = str(row[4]).strip()

        new_stt = max_stt + 1
        can = str(payload.get("can") or "Can 2").strip()
        doi = str(payload.get("doi") or "Đời 8").strip()
        ma = str(payload.get("ma") or "").strip() or _generate_ma_dd(can, doi, new_stt)
        id_cha = _parse_id_cha(payload.get("id_cha"))
        cha_name = str(payload.get("cha") or "").strip()
        if not cha_name and isinstance(id_cha, int) and id_cha in stt_to_name:
            cha_name = stt_to_name[id_cha]

        row_vals = _build_person_row_vals(new_stt, ma, can, doi, ho_ten, payload, cha_name, id_cha)
        target_row = last_row + 1
        ws.update(f"A{target_row}:X{target_row}", [row_vals])

        sub_name = SUB_SHEET_MAP.get(can)
        if sub_name:
            try:
                ws_sub = ss.worksheet(sub_name)
                sub_rows = ws_sub.get_all_values()
                sub_last = 4
                for idx, row in enumerate(sub_rows):
                    if idx >= 4 and len(row) > 4 and str(row[4]).strip():
                        sub_last = idx + 1
                sub_vals = list(row_vals[:16])
                sub_vals[0] = (sub_last - 4) + 1
                ws_sub.update(f"A{sub_last + 1}:P{sub_last + 1}", [sub_vals])
            except Exception:
                pass
        return new_stt

    create_backup(excel_path)
    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Toàn bộ nhân đinh"]

    last_row = _find_last_data_row(ws, name_col=5)
    max_stt = 0
    stt_to_name = {}
    for r in range(5, last_row + 1):
        s = ws.cell(row=r, column=1).value
        n = ws.cell(row=r, column=5).value
        if isinstance(s, int):
            max_stt = max(max_stt, s)
            if n:
                stt_to_name[s] = str(n).strip()

    new_stt = max_stt + 1
    can = str(payload.get("can") or "Can 2").strip()
    doi = str(payload.get("doi") or "Đời 8").strip()
    ma = str(payload.get("ma") or "").strip() or _generate_ma_dd(can, doi, new_stt)
    id_cha = _parse_id_cha(payload.get("id_cha"))
    cha_name = str(payload.get("cha") or "").strip()
    if not cha_name and isinstance(id_cha, int) and id_cha in stt_to_name:
        cha_name = stt_to_name[id_cha]

    row_vals = _build_person_row_vals(new_stt, ma, can, doi, ho_ten, payload, cha_name, id_cha)
    target_row = last_row + 1
    _write_person_row(ws, target_row, row_vals)

    sub_name = SUB_SHEET_MAP.get(can)
    if sub_name and sub_name in wb.sheetnames:
        ws_sub = wb[sub_name]
        sub_last = _find_last_data_row(ws_sub, name_col=5)
        sub_vals = list(row_vals[:16])
        sub_vals[0] = (sub_last - 4) + 1
        _write_person_row(ws_sub, sub_last + 1, sub_vals)

    wb.save(excel_path)
    wb.close()
    return new_stt


@_invalidates_data_cache
def update_person(stt, payload, excel_path=EXCEL_PATH):
    """Cập nhật thông tin nhân đinh theo STT trong Google Sheets hoặc Excel."""
    ho_ten = str(payload.get("ho_ten") or "").strip()
    if not ho_ten:
        raise ValueError("Họ và tên không được để trống.")

    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet("Toàn bộ nhân đinh")
        all_rows = ws.get_all_values()
        target_row = None
        old_ma = ""
        old_can = ""
        old_doi = ""
        stt_to_name = {}
        for idx, row in enumerate(all_rows):
            if idx < 4 or not row:
                continue
            s = str(row[0] or "").strip()
            if s.isdigit():
                n = str(row[4] if len(row) > 4 else "").strip()
                stt_to_name[int(s)] = n
                if int(s) == int(stt):
                    target_row = idx + 1
                    old_ma = str(row[1] if len(row) > 1 else "").strip()
                    old_can = str(row[2] if len(row) > 2 else "").strip()
                    old_doi = str(row[3] if len(row) > 3 else "").strip()

        if target_row is None:
            raise ValueError(f"Không tìm thấy nhân đinh có STT {stt}.")

        can = str(payload.get("can") or old_can).strip()
        doi = str(payload.get("doi") or old_doi).strip()
        ma = str(payload.get("ma") or old_ma or _generate_ma_dd(can, doi, stt)).strip()
        id_cha = _parse_id_cha(payload.get("id_cha"))
        cha_name = str(payload.get("cha") or "").strip()
        if not cha_name and isinstance(id_cha, int) and id_cha in stt_to_name:
            cha_name = stt_to_name[id_cha]

        row_vals = _build_person_row_vals(int(stt), ma, can, doi, ho_ten, payload, cha_name, id_cha)
        ws.update(f"A{target_row}:X{target_row}", [row_vals])

        for idx, row in enumerate(all_rows):
            if idx >= 4 and len(row) > 15 and _parse_id_cha(row[15]) == int(stt):
                ws.update_cell(idx + 1, 11, ho_ten)

        if old_ma:
            for sname in ("Can 1 - Tổ Cư", "Can 2 - Tổ Khâu", "Can 3 & Can 4"):
                try:
                    ws_sub = ss.worksheet(sname)
                    sub_rows = ws_sub.get_all_values()
                    for idx, row in enumerate(sub_rows):
                        if idx >= 4 and len(row) > 1 and str(row[1]).strip() == old_ma:
                            sub_vals = list(row_vals[:16])
                            sub_vals[0] = row[0]
                            ws_sub.update(f"A{idx + 1}:P{idx + 1}", [sub_vals])
                            break
                except Exception:
                    pass
        return int(stt)

    create_backup(excel_path)
    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Toàn bộ nhân đinh"]

    target_row = None
    old_ma = ""
    stt_to_name = {}
    for r in range(5, ws.max_row + 1):
        s = ws.cell(row=r, column=1).value
        n = ws.cell(row=r, column=5).value
        if s is not None and str(s).isdigit():
            stt_to_name[int(s)] = str(n or "").strip()
            if int(s) == int(stt):
                target_row = r
                old_ma = str(ws.cell(row=r, column=2).value or "").strip()

    if target_row is None:
        wb.close()
        raise ValueError(f"Không tìm thấy nhân đinh có STT {stt}.")

    can = str(payload.get("can") or ws.cell(target_row, 3).value or "").strip()
    doi = str(payload.get("doi") or ws.cell(target_row, 4).value or "").strip()
    ma = str(payload.get("ma") or old_ma or _generate_ma_dd(can, doi, stt)).strip()
    id_cha = _parse_id_cha(payload.get("id_cha"))
    cha_name = str(payload.get("cha") or "").strip()
    if not cha_name and isinstance(id_cha, int) and id_cha in stt_to_name:
        cha_name = stt_to_name[id_cha]

    row_vals = _build_person_row_vals(int(stt), ma, can, doi, ho_ten, payload, cha_name, id_cha)
    _write_person_row(ws, target_row, row_vals)

    for r in range(5, ws.max_row + 1):
        child_id_cha = _parse_id_cha(ws.cell(row=r, column=16).value)
        if child_id_cha == int(stt):
            ws.cell(row=r, column=11).value = ho_ten

    if old_ma:
        for sname in ("Can 1 - Tổ Cư", "Can 2 - Tổ Khâu", "Can 3 & Can 4"):
            if sname in wb.sheetnames:
                ws_sub = wb[sname]
                for r in range(5, ws_sub.max_row + 1):
                    if str(ws_sub.cell(row=r, column=2).value or "").strip() == old_ma:
                        sub_vals = list(row_vals[:16])
                        sub_vals[0] = ws_sub.cell(row=r, column=1).value
                        _write_person_row(ws_sub, r, sub_vals)

    wb.save(excel_path)
    wb.close()
    return int(stt)


@_invalidates_data_cache
def delete_person(stt, force=False, excel_path=EXCEL_PATH):
    """Xóa nhân đinh theo STT. Cảnh báo nếu nhân đinh đang có con cháu."""
    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet("Toàn bộ nhân đinh")
        all_rows = ws.get_all_values()
        target_row = None
        target_ma = ""
        children = []
        child_rows = []
        for idx, row in enumerate(all_rows):
            if idx < 4 or not row:
                continue
            s = str(row[0] or "").strip()
            if s.isdigit() and int(s) == int(stt):
                target_row = idx + 1
                target_ma = str(row[1] if len(row) > 1 else "").strip()
            if len(row) > 15 and _parse_id_cha(row[15]) == int(stt):
                children.append(str(row[4] if len(row) > 4 else f"STT {s}"))
                child_rows.append(idx + 1)

        if target_row is None:
            raise ValueError(f"Không tìm thấy nhân đinh có STT {stt}.")
        if children and not force:
            raise ValueError(
                f"Nhân đinh này đang là Cha của {len(children)} người ({', '.join(children[:5])}). "
                "Hãy chuyển liên kết con cái trước hoặc xác nhận xóa bắt buộc."
            )
        if children and force:
            for cr in child_rows:
                ws.update_cell(cr, 16, 0)
        ws.delete_rows(target_row)

        if target_ma:
            for sname in ("Can 1 - Tổ Cư", "Can 2 - Tổ Khâu", "Can 3 & Can 4"):
                try:
                    ws_sub = ss.worksheet(sname)
                    sub_rows = ws_sub.get_all_values()
                    for idx, row in enumerate(sub_rows):
                        if idx >= 4 and len(row) > 1 and str(row[1]).strip() == target_ma:
                            ws_sub.delete_rows(idx + 1)
                            break
                except Exception:
                    pass
        return True

    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Toàn bộ nhân đinh"]

    target_row = None
    target_ma = ""
    children = []
    for r in range(5, ws.max_row + 1):
        s = ws.cell(row=r, column=1).value
        if s is not None and str(s).isdigit() and int(s) == int(stt):
            target_row = r
            target_ma = str(ws.cell(row=r, column=2).value or "").strip()
        if _parse_id_cha(ws.cell(row=r, column=16).value) == int(stt):
            children.append(str(ws.cell(row=r, column=5).value or f"STT {s}"))

    if target_row is None:
        wb.close()
        raise ValueError(f"Không tìm thấy nhân đinh có STT {stt}.")

    if children and not force:
        wb.close()
        raise ValueError(
            f"Nhân đinh này đang là Cha của {len(children)} người ({', '.join(children[:5])}). "
            "Hãy chuyển liên kết con cái trước hoặc xác nhận xóa bắt buộc."
        )

    wb.close()
    create_backup(excel_path)
    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Toàn bộ nhân đinh"]

    if children and force:
        for r in range(5, ws.max_row + 1):
            if _parse_id_cha(ws.cell(row=r, column=16).value) == int(stt):
                ws.cell(row=r, column=16).value = 0

    ws.delete_rows(target_row, 1)

    if target_ma:
        for sname in ("Can 1 - Tổ Cư", "Can 2 - Tổ Khâu", "Can 3 & Can 4"):
            if sname in wb.sheetnames:
                ws_sub = wb[sname]
                for r in range(5, ws_sub.max_row + 1):
                    if str(ws_sub.cell(row=r, column=2).value or "").strip() == target_ma:
                        ws_sub.delete_rows(r, 1)
                        break

    wb.save(excel_path)
    wb.close()
    return True


@_invalidates_data_cache
def add_death(payload, excel_path=EXCEL_PATH):
    """Thêm dòng mới vào Sheet Bảng Kỵ Giỗ."""
    ngay_str = str(payload.get("ngay_str") or "").strip()
    ten = str(payload.get("ten") or "").strip()
    if not ngay_str or not ten:
        raise ValueError("Ngày giỗ Âm lịch và Tên người được giỗ không được trống.")

    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet("Bảng Kỵ Giỗ")
        rows = ws.get_all_values()
        last_row = 4
        for idx, row in enumerate(rows):
            if idx >= 4 and len(row) > 2 and str(row[2]).strip():
                last_row = idx + 1
        new_stt = (last_row - 4) + 1
        vals = [
            new_stt,
            ngay_str,
            ten,
            str(payload.get("can") or "").strip(),
            str(payload.get("mo") or "").strip(),
            str(payload.get("ghi") or "").strip(),
        ]
        ws.update(f"A{last_row + 1}:F{last_row + 1}", [vals])
        return last_row + 1

    create_backup(excel_path)
    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Bảng Kỵ Giỗ"]
    last_row = _find_last_data_row(ws, name_col=3)
    new_stt = (last_row - 4) + 1
    vals = [
        new_stt,
        ngay_str,
        ten,
        str(payload.get("can") or "").strip(),
        str(payload.get("mo") or "").strip(),
        str(payload.get("ghi") or "").strip(),
    ]
    for idx, val in enumerate(vals, start=1):
        cell = ws.cell(row=last_row + 1, column=idx)
        cell.value = val
        cell.font = Font(name="Times New Roman", size=11)
    wb.save(excel_path)
    wb.close()
    return last_row + 1


@_invalidates_data_cache
def update_death(row_idx, payload, excel_path=EXCEL_PATH):
    """Cập nhật dòng kỵ giỗ trong Sheet Bảng Kỵ Giỗ."""
    ngay_str = str(payload.get("ngay_str") or "").strip()
    ten = str(payload.get("ten") or "").strip()
    if not ngay_str or not ten:
        raise ValueError("Ngày giỗ Âm lịch và Tên người được giỗ không được trống.")

    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet("Bảng Kỵ Giỗ")
        rows = ws.get_all_values()
        if row_idx < 5 or row_idx > len(rows) or not str(rows[row_idx - 1][2]).strip():
            raise ValueError(f"Không tìm thấy dòng kỵ giỗ ở vị trí {row_idx}.")
        vals = [
            ngay_str,
            ten,
            str(payload.get("can") or "").strip(),
            str(payload.get("mo") or "").strip(),
            str(payload.get("ghi") or "").strip(),
        ]
        ws.update(f"B{row_idx}:F{row_idx}", [vals])
        return row_idx

    create_backup(excel_path)
    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Bảng Kỵ Giỗ"]
    if row_idx < 5 or row_idx > ws.max_row or not ws.cell(row_idx, 3).value:
        wb.close()
        raise ValueError(f"Không tìm thấy dòng kỵ giỗ ở vị trí {row_idx}.")

    ws.cell(row_idx, 2).value = ngay_str
    ws.cell(row_idx, 3).value = ten
    ws.cell(row_idx, 4).value = str(payload.get("can") or "").strip()
    ws.cell(row_idx, 5).value = str(payload.get("mo") or "").strip()
    ws.cell(row_idx, 6).value = str(payload.get("ghi") or "").strip()
    wb.save(excel_path)
    wb.close()
    return row_idx


@_invalidates_data_cache
def delete_death(row_idx, excel_path=EXCEL_PATH):
    """Xóa dòng kỵ giỗ khỏi Sheet Bảng Kỵ Giỗ."""
    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet("Bảng Kỵ Giỗ")
        rows = ws.get_all_values()
        if row_idx < 5 or row_idx > len(rows) or not str(rows[row_idx - 1][2]).strip():
            raise ValueError(f"Không tìm thấy dòng kỵ giỗ ở vị trí {row_idx}.")
        ws.delete_rows(row_idx)
        return True

    create_backup(excel_path)
    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Bảng Kỵ Giỗ"]
    if row_idx < 5 or row_idx > ws.max_row or not ws.cell(row_idx, 3).value:
        wb.close()
        raise ValueError(f"Không tìm thấy dòng kỵ giỗ ở vị trí {row_idx}.")
    ws.delete_rows(row_idx, 1)
    wb.save(excel_path)
    wb.close()
    return True


def export_public_html(
    excel_path=EXCEL_PATH,
    template_path=HTML_TEMPLATE_PATH,
    output_path=PUBLIC_HTML_PATH,
    hide_private=False,
    write_to_disk=True,
):
    """Xuất file HTML tĩnh độc lập sẵn sàng upload lên Internet."""
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Không tìm thấy file giao diện gốc {template_path}")

    data = load_all_data(excel_path)
    js_records = []
    for r in data["people"]:
        js_records.append({
            "stt": r["stt"],
            "ma": r["ma"],
            "can": r["can"],
            "doi": r["doi"],
            "ten": r["ho_ten"],
            "huy": r["huy"],
            "gioi_tinh": r["gioi_tinh"],
            "nam_sinh": r["nam_sinh"],
            "nam_mat": r["nam_mat"],
            "ngay_mat": r["ngay_mat"],
            "ngay_gio": r["ngay_gio"],
            "cha": r["cha"],
            "me": r["me"],
            "phoi_ngau": r["phoi_ngau"],
            "mo_phan": r["mo_phan"],
            "mo_phan_gps": r.get("mo_phan_gps", ""),
            "anh_url": r.get("anh_url", ""),
            "ghi_chu": r["ghi_chu"],
            "id_cha": r["id_cha"],
            "sdt": "" if hide_private else r["sdt"],
            "facebook": "" if hide_private else r["facebook"],
            "dia_chi": "" if hide_private else r["dia_chi"],
            "nghe_nghiep": r["nghe_nghiep"],
            "thu_tu": r.get("thu_tu", ""),
        })

    death_person_map = {}
    for r in data["people"]:
        if r["ngay_gio"]:
            d_r, m_r = parse_lunar_date(r["ngay_gio"])
            if d_r and m_r:
                death_person_map[(d_r, m_r, clean_person_name(r["ho_ten"]))] = r

    js_deaths = []
    for it in data["deaths"]:
        mo_text = f" • Mộ: {it['mo']}" if (it["mo"] and it["mo"] not in it["ghi"]) else ""
        matched = death_person_map.get((it["ngay"], it["thang"], clean_person_name(it["ten"])))
        js_deaths.append({
            "thang": it["thang"],
            "ngay": it["ngay"],
            "ten": it["ten"],
            "can": it["can"],
            "ngay_gio": (matched.get("ngay_gio") if matched else "") or f"{it['ngay']}/{int(it['thang']):02d} ÂL",
            "ngay_mat": matched.get("ngay_mat", "") if matched else "",
            "nam_mat": matched.get("nam_mat", "") if matched else "",
            "ghi": f"{it['ghi']}{mo_text}".strip(" •"),
        })

    records_json = json.dumps(js_records, ensure_ascii=False, indent=2)
    deaths_json = json.dumps(js_deaths, ensure_ascii=False, indent=2)

    raw_spouse_branches = load_spouse_branches(excel_path=excel_path)
    js_spouse_branches = []
    for sb in raw_spouse_branches:
        js_spouse_branches.append({
            **sb,
            "sdt": "" if hide_private else sb.get("sdt", ""),
            "dia_chi": "" if hide_private else sb.get("dia_chi", ""),
        })
    spouse_branches_json = json.dumps(js_spouse_branches, ensure_ascii=False, indent=2)

    with open(template_path, "r", encoding="utf-8") as f:
        html_content = f.read()

    html_content = re.sub(r"const people = \[[\s\S]*?\];", lambda m: f"const people = {records_json};", html_content)
    html_content = re.sub(r"const deathDays = \[[\s\S]*?\];", lambda m: f"const deathDays = {deaths_json};", html_content)
    html_content = re.sub(r"const spouseBranches = \[[\s\S]*?\];", lambda m: f"const spouseBranches = {spouse_branches_json};", html_content)
    html_content = re.sub(r"Tổng cộng \d+ Ngày Giỗ", f"Tổng cộng {len(js_deaths)} Ngày Giỗ", html_content)
    html_content = re.sub(r"Lịch Kỵ Giỗ Âm Lịch \(\d+\)", f"Lịch Kỵ Giỗ Âm Lịch ({len(js_deaths)})", html_content)
    html_content = re.sub(r"(?:Tra Cứu Nhân Đinh|Danh sách con cháu) \(\d+\)", f"Danh sách con cháu ({len(js_records)})", html_content)
    html_content = re.sub(
        r'(<div class="stat-num">)\d+(</div>\s*<div class="stat-label">Tổng số [^<]*</div>)',
        rf"\g<1>{len(js_records)}\g<2>",
        html_content,
    )

    if write_to_disk and output_path:
        with open(output_path, "w", encoding="utf-8") as f:
            f.write(html_content)

    return {
        "output_path": output_path,
        "people_count": len(js_records),
        "deaths_count": len(js_deaths),
        "hide_private": hide_private,
        "html_content": html_content,
    }


def fill_missing_addresses_from_notes(excel_path=EXCEL_PATH):
    """
    Đồng bộ từ Tiểu sử (Google Sheets hoặc Excel):
    1. Sửa Phối ngẫu bị cắt lỗi/thiếu (len <= 4).
    2. Trích xuất Nơi ở hiện tại cho các ô đang trống.
    3. Bóc tách bổ sung con của các bà họ Bạch (cháu ngoại) nếu chưa có trên cây (batch-write tránh lỗi quota).
    """
    from extract_addresses import extract_residence_from_note
    from extract_missing_children import extract_spouse_from_note, compute_next_doi, norm_name
    from extract_maternal_children import extract_maternal_children_for_mother, clean_father_name

    updated = []
    fixed_spouses = 0
    added_maternal = 0

    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet("Toàn bộ nhân đinh")
        all_rows = ws.get_all_values()
        batch_updates = []

        # Map dữ liệu hiện có để kiểm tra trùng & tính max_stt / last_row
        max_stt = 0
        last_row = 4
        children_by_parent = {}
        female_mothers = []
        row_spouses = {}

        for idx, row in enumerate(all_rows):
            if idx < 4:
                continue
            ho_ten = str(row[4]).strip() if len(row) > 4 else ""
            if not ho_ten:
                continue
            last_row = idx + 1
            stt_str = str(row[0]).strip() if len(row) > 0 else ""
            stt_int = int(stt_str) if stt_str.isdigit() else 0
            max_stt = max(max_stt, stt_int)

            can = str(row[2]).strip() if len(row) > 2 else "Can 2"
            doi = str(row[3]).strip() if len(row) > 3 else ""
            gioi_tinh = str(row[6]).strip() if len(row) > 6 else "Nam"
            nam_mat = str(row[8]).strip() if len(row) > 8 else ""
            ngay_gio = str(row[9]).strip() if len(row) > 9 else ""
            cur_sp = str(row[12]).strip() if len(row) > 12 else ""
            ghi_chu = str(row[14]).strip() if len(row) > 14 else ""
            id_cha = _parse_id_cha(row[15] if len(row) > 15 else 0)
            ngay_mat = str(row[16]).strip() if len(row) > 16 else ""
            existing_addr = str(row[19]).strip() if len(row) > 19 else ""

            children_by_parent.setdefault(id_cha if isinstance(id_cha, int) else 0, set()).add(norm_name(ho_ten))

            eff_sp = cur_sp
            if len(cur_sp) <= 4 and ghi_chu:
                new_sp = extract_spouse_from_note(ghi_chu)
                if new_sp and new_sp != cur_sp:
                    batch_updates.append({"range": f"M{idx + 1}", "values": [[new_sp]]})
                    fixed_spouses += 1
                    eff_sp = new_sp
                elif cur_sp and len(cur_sp) <= 4:
                    batch_updates.append({"range": f"M{idx + 1}", "values": [[""]]})
                    fixed_spouses += 1
                    eff_sp = ""
            row_spouses[stt_int] = eff_sp

            if not existing_addr:
                addr = extract_residence_from_note(ghi_chu, nam_mat, ngay_mat, ngay_gio)
                if addr:
                    batch_updates.append({"range": f"T{idx + 1}", "values": [[addr]]})
                    updated.append({"stt": stt_str, "ho_ten": ho_ten, "dia_chi": addr})

            if gioi_tinh.lower() == "nữ" and ho_ten.lower().startswith("bạch ") and ghi_chu and stt_int > 0:
                female_mothers.append({
                    "stt": stt_int,
                    "ten": ho_ten,
                    "can": can,
                    "doi": doi,
                    "phoi_ngau": eff_sp,
                    "ghi_chu": ghi_chu,
                })

        if batch_updates:
            ws.batch_update(batch_updates)

        # Bóc tách & batch-append con của các bà họ Bạch
        new_main_rows = []
        new_sub_rows = {}  # sub_sheet_name -> list[row_vals[:16]]
        for mo in female_mothers:
            kids = extract_maternal_children_for_mother(mo, children_by_parent.get(mo["stt"], set()))
            for k in kids:
                n_norm = norm_name(k["ho_ten"])
                if n_norm in children_by_parent.get(mo["stt"], set()):
                    continue
                max_stt += 1
                can = mo["can"] or "Can 2"
                doi = compute_next_doi(mo["doi"] or "Đời 7")
                ma = _generate_ma_dd(can, doi, max_stt)
                father_name = clean_father_name(mo["phoi_ngau"])
                row_vals = _build_person_row_vals(
                    max_stt,
                    ma,
                    can,
                    doi,
                    k["ho_ten"],
                    {
                        "gioi_tinh": k["gioi_tinh"],
                        "nam_sinh": k["nam_sinh"],
                        "me": mo["ten"],
                        "phoi_ngau": k["phoi_ngau"],
                        "ghi_chu": k["trich_doan"],
                    },
                    father_name,
                    mo["stt"],
                )
                new_main_rows.append(row_vals)
                sub_name = SUB_SHEET_MAP.get(can)
                if sub_name:
                    new_sub_rows.setdefault(sub_name, []).append(list(row_vals[:16]))
                children_by_parent.setdefault(mo["stt"], set()).add(n_norm)
                added_maternal += 1

        if new_main_rows:
            start_r = last_row + 1
            end_r = last_row + len(new_main_rows)
            ws.update(f"A{start_r}:X{end_r}", new_main_rows)
            for sub_name, sub_list in new_sub_rows.items():
                try:
                    ws_sub = ss.worksheet(sub_name)
                    sub_rows = ws_sub.get_all_values()
                    sub_last = 4
                    for idx, r_val in enumerate(sub_rows):
                        if idx >= 4 and len(r_val) > 4 and str(r_val[4]).strip():
                            sub_last = idx + 1
                    for offset, sv in enumerate(sub_list, start=1):
                        sv[0] = (sub_last - 4) + offset
                    ws_sub.update(f"A{sub_last + 1}:P{sub_last + len(sub_list)}", sub_list)
                except Exception as exc:
                    print(f"[gsheets] Không cập nhật được sub-sheet {sub_name}: {exc}")

        return {
            "updated_count": len(updated),
            "fixed_spouses": fixed_spouses,
            "added_maternal": added_maternal,
            "updated": updated,
        }

    # Chế độ Excel local
    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Toàn bộ nhân đinh"]
    for r in range(5, ws.max_row + 1):
        ho_ten = str(ws.cell(r, 5).value or "").strip()
        if not ho_ten:
            continue
        stt = ws.cell(r, 1).value
        nam_mat = str(ws.cell(r, 9).value or "").strip()
        ngay_gio = str(ws.cell(r, 10).value or "").strip()
        cur_sp = str(ws.cell(r, 13).value or "").strip()
        ghi_chu = str(ws.cell(r, 15).value or "").strip()
        ngay_mat = str(ws.cell(r, 17).value or "").strip()
        existing_addr = str(ws.cell(r, 20).value or "").strip()

        if len(cur_sp) <= 4 and ghi_chu:
            new_sp = extract_spouse_from_note(ghi_chu)
            if new_sp and new_sp != cur_sp:
                ws.cell(r, 13).value = new_sp
                fixed_spouses += 1
            elif cur_sp and len(cur_sp) <= 4:
                ws.cell(r, 13).value = ""
                fixed_spouses += 1

        if not existing_addr:
            addr = extract_residence_from_note(ghi_chu, nam_mat, ngay_mat, ngay_gio)
            if addr:
                ws.cell(r, 20).value = addr
                updated.append({"stt": stt, "ho_ten": ho_ten, "dia_chi": addr})
    if updated or fixed_spouses:
        wb.save(excel_path)

    data = load_all_data(excel_path)
    children_by_parent = {}
    for p in data["people"]:
        children_by_parent.setdefault(p.get("id_cha") or 0, set()).add(norm_name(p["ho_ten"]))
    for p in data["people"]:
        if (p.get("gioi_tinh") or "").strip().lower() == "nữ" and (p.get("ho_ten") or "").strip().lower().startswith("bạch "):
            mo = {**p, "ten": p["ho_ten"]}
            kids = extract_maternal_children_for_mother(mo, children_by_parent.get(p["stt"], set()))
            for k in kids:
                n_norm = norm_name(k["ho_ten"])
                if n_norm in children_by_parent.get(p["stt"], set()):
                    continue
                add_person(
                    {
                        "ho_ten": k["ho_ten"],
                        "gioi_tinh": k["gioi_tinh"],
                        "can": p.get("can") or "Can 2",
                        "doi": compute_next_doi(p.get("doi") or "Đời 7"),
                        "id_cha": p["stt"],
                        "cha": clean_father_name(p.get("phoi_ngau", "")),
                        "me": p["ho_ten"],
                        "phoi_ngau": k["phoi_ngau"],
                        "nam_sinh": k["nam_sinh"],
                        "ghi_chu": k["trich_doan"],
                    },
                    excel_path=excel_path,
                )
                children_by_parent.setdefault(p["stt"], set()).add(n_norm)
                added_maternal += 1

    return {
        "updated_count": len(updated),
        "fixed_spouses": fixed_spouses,
        "added_maternal": added_maternal,
        "updated": updated,
    }


AUDIT_SHEET_NAME = "nhat_ky"
AUDIT_HEADERS = ["Thời gian", "Người thực hiện", "Hành động", "Đối tượng", "Chi tiết"]


def append_audit_log(actor_email: str, action: str, target: str, detail: str = "", excel_path=EXCEL_PATH):
    """Ghi nhật ký thay đổi (Audit Log) vào sheet 'nhat_ky' trên Google Sheets hoặc Excel."""
    ts_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    row_vals = [ts_str, str(actor_email or "").strip(), str(action or "").strip(), str(target or "").strip(), str(detail or "").strip()[:300]]
    try:
        if _use_gsheets(excel_path):
            ss = _get_gsheet_spreadsheet()
            try:
                ws = ss.worksheet(AUDIT_SHEET_NAME)
            except Exception:
                ws = ss.add_worksheet(title=AUDIT_SHEET_NAME, rows=500, cols=5)
                ws.update("A1:E1", [AUDIT_HEADERS])
            ws.append_row(row_vals, value_input_option="USER_ENTERED", table_range="A1")
            return

        if not os.path.exists(excel_path):
            return
        wb = openpyxl.load_workbook(excel_path)
        if AUDIT_SHEET_NAME not in wb.sheetnames:
            ws = wb.create_sheet(title=AUDIT_SHEET_NAME)
            ws.append(AUDIT_HEADERS)
        else:
            ws = wb[AUDIT_SHEET_NAME]
        ws.append(row_vals)
        wb.save(excel_path)
    except Exception as exc:
        print(f"[audit_log] Không ghi được nhật ký: {exc}")


def load_audit_logs(limit: int = 100, excel_path=EXCEL_PATH) -> list:
    """Đọc danh sách nhật ký thay đổi mới nhất từ sheet 'nhat_ky'."""
    rows = []
    if _use_gsheets(excel_path):
        try:
            ss = _get_gsheet_spreadsheet()
            ws = ss.worksheet(AUDIT_SHEET_NAME)
            rows = ws.get_all_values()
        except Exception:
            return []
    else:
        if not os.path.exists(excel_path):
            return []
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        if AUDIT_SHEET_NAME not in wb.sheetnames:
            wb.close()
            return []
        ws = wb[AUDIT_SHEET_NAME]
        rows = [[ws.cell(r, c).value for c in range(1, 6)] for r in range(1, ws.max_row + 1)]
        wb.close()

    items = []
    for row in rows[1:]:
        vals = _pad_row(row, 5)
        if not any(str(v or "").strip() for v in vals):
            continue
        items.append({
            "thoi_gian": str(vals[0] or "").strip(),
            "nguoi_thuc_hien": str(vals[1] or "").strip(),
            "hanh_dong": str(vals[2] or "").strip(),
            "doi_tuong": str(vals[3] or "").strip(),
            "chi_tiet": str(vals[4] or "").strip(),
        })
    items.reverse()
    return items[:max(1, int(limit or 100))]


def _extract_year(val: str) -> int | None:
    m = re.search(r"\b(1[6-9]\d{2}|20\d{2})\b", str(val or ""))
    return int(m.group(1)) if m else None


def check_data_health(excel_path=EXCEL_PATH) -> dict:
    """Kiểm tra sức khỏe dữ liệu phả hệ (ID_CHA lỗi/vòng lặp, năm sinh, ngày giỗ, trùng tên)."""
    data = load_all_data(excel_path)
    people = data["people"]
    by_stt = {p["stt"]: p for p in people}
    issues = []

    seen_under_parent = {}
    for p in people:
        stt = p["stt"]
        name = p["ho_ten"]
        id_cha = p.get("id_cha") or 0

        # 1. ID_CHA trỏ tới người không tồn tại
        if isinstance(id_cha, int) and id_cha > 0 and id_cha not in by_stt:
            issues.append({"muc_do": "error", "stt": stt, "ho_ten": name, "loai": "ID_CHA không tồn tại", "chi_tiet": f"ID_CHA={id_cha} không có trong danh sách."})

        # 2. Vòng lặp ID_CHA
        visited = {stt}
        cur = id_cha
        steps = 0
        while isinstance(cur, int) and cur in by_stt and steps < 30:
            if cur in visited:
                issues.append({"muc_do": "error", "stt": stt, "ho_ten": name, "loai": "Vòng lặp phả hệ", "chi_tiet": f"Chuỗi ID_CHA bị lặp tại STT {cur}."})
                break
            visited.add(cur)
            cur = by_stt[cur].get("id_cha") or 0
            steps += 1

        # 3. Con sinh trước hoặc quá sát cha/mẹ (< 12 tuổi)
        c_year = _extract_year(p.get("nam_sinh", ""))
        parent = by_stt.get(id_cha) if isinstance(id_cha, int) else None
        if c_year and parent:
            p_year = _extract_year(parent.get("nam_sinh", ""))
            if p_year and c_year < p_year + 12:
                issues.append({"muc_do": "warning", "stt": stt, "ho_ten": name, "loai": "Năm sinh bất thường", "chi_tiet": f"Con sinh {c_year}, cha/mẹ ({parent['ho_ten']}) sinh {p_year}."})

        # 4. Có ngày giỗ nhưng trống năm mất
        if (p.get("ngay_gio") or "").strip() and not (p.get("nam_mat") or "").strip():
            issues.append({"muc_do": "info", "stt": stt, "ho_ten": name, "loai": "Thiếu Năm mất/Thọ", "chi_tiet": f"Đã có Ngày giỗ ({p['ngay_gio']}) nhưng ô Năm mất/Thọ đang trống."})

        # 5. Trùng tên chính xác dưới cùng cha/mẹ
        key = (id_cha, re.sub(r"\s+", " ", name.strip().lower()))
        if key in seen_under_parent:
            other = seen_under_parent[key]
            issues.append({"muc_do": "warning", "stt": stt, "ho_ten": name, "loai": "Trùng tên cùng nhánh", "chi_tiet": f"Trùng tên với #{other} dưới cùng ID_CHA={id_cha}."})
        else:
            seen_under_parent[key] = stt

    # 6. Kiểm tra nhánh phối ngẫu & liên kết nhiều-nhiều
    sbs = data.get("spouse_branches") or []
    sb_by_id = {x["id"]: x for x in sbs}
    for sb in sbs:
        pid_ng = sb.get("id_cha_ngoai") or 0
        if pid_ng and pid_ng not in sb_by_id:
            issues.append({"muc_do": "warning", "stt": sb.get("stt_lien_ket", 0), "ho_ten": sb.get("ho_ten", ""), "loai": "Thiếu cha/mẹ bên ngoại", "chi_tiet": f"PN#{sb['id']} có ID_CHA_NGOAI={pid_ng} không tồn tại."})
        vc_ng = sb.get("id_vo_chong_ngoai") or 0
        if vc_ng and (vc_ng == sb["id"] or vc_ng not in sb_by_id):
            issues.append({"muc_do": "warning", "stt": sb.get("stt_lien_ket", 0), "ho_ten": sb.get("ho_ten", ""), "loai": "Vợ/chồng bên ngoại lỗi", "chi_tiet": f"PN#{sb['id']} có ID_VO_CHONG_NGOAI={vc_ng} không hợp lệ."})
        for lk in sb.get("links") or []:
            if lk.get("stt_lien_ket") and lk["stt_lien_ket"] not in by_stt:
                issues.append({"muc_do": "warning", "stt": lk["stt_lien_ket"], "ho_ten": sb.get("ho_ten", ""), "loai": "Liên kết phối ngẫu lỗi", "chi_tiet": f"PN#{sb['id']} trỏ tới STT #{lk['stt_lien_ket']} không tồn tại."})

    return {
        "total_people": len(people),
        "total_deaths": len(data["deaths"]),
        "issue_count": len(issues),
        "issues": issues,
    }


SPOUSE_BRANCH_SHEET_NAME = "nhanh_phoi_ngau"
SPOUSE_BRANCH_HEADERS = [
    "ID", "STT_LIEN_KET", "TEN_PHOI_NGAU", "QUAN_HE", "HO_TEN",
    "GIOI_TINH", "ID_CHA_NGOAI", "NAM_SINH", "NAM_MAT", "NGAY_GIO",
    "MO_PHAN", "SDT", "DIA_CHI", "GHI_CHU", "MO_PHAN_GPS", "ID_VO_CHONG_NGOAI",
    "THU_TU", "ID_ME_NGOAI",
]
SPOUSE_LINK_SHEET_NAME = "lien_ket_phoi_ngau"
SPOUSE_LINK_HEADERS = [
    "LINK_ID", "ID_NGOAI", "STT_LIEN_KET", "TEN_PHOI_NGAU", "QUAN_HE", "GHI_CHU_LIEN_KET",
]


def _parse_spouse_branch_rows(rows) -> list[dict]:
    items = []
    for row in rows[1:]:
        vals = _pad_row(row, len(SPOUSE_BRANCH_HEADERS))
        if not any(str(v or "").strip() for v in vals):
            continue
        try:
            rec_id = int(str(vals[0] or "0").strip())
        except ValueError:
            continue
        try:
            stt_lk = int(str(vals[1] or "0").strip())
        except ValueError:
            stt_lk = 0
        try:
            id_cha_ng = int(str(vals[6] or "0").strip() or "0")
        except ValueError:
            id_cha_ng = 0
        try:
            id_vc_ng = int(str(vals[15] or "0").strip() or "0")
        except ValueError:
            id_vc_ng = 0
        try:
            id_me_ng = int(str(vals[17] or "0").strip() or "0")
        except ValueError:
            id_me_ng = 0
        items.append({
            "id": rec_id,
            "stt_lien_ket": stt_lk,
            "ten_phoi_ngau": str(vals[2] or "").strip(),
            "quan_he": str(vals[3] or "").strip(),
            "ho_ten": str(vals[4] or "").strip(),
            "gioi_tinh": str(vals[5] or "Nam").strip() or "Nam",
            "id_cha_ngoai": id_cha_ng,
            "nam_sinh": str(vals[7] or "").strip(),
            "nam_mat": str(vals[8] or "").strip(),
            "ngay_gio": str(vals[9] or "").strip(),
            "mo_phan": str(vals[10] or "").strip(),
            "sdt": str(vals[11] or "").strip(),
            "dia_chi": str(vals[12] or "").strip(),
            "ghi_chu": str(vals[13] or "").strip(),
            "mo_phan_gps": str(vals[14] or "").strip(),
            "id_vo_chong_ngoai": id_vc_ng,
            "thu_tu": str(vals[16] or "").strip(),
            "id_me_ngoai": id_me_ng,
        })
    return items


def _parse_spouse_link_rows(rows) -> list[dict]:
    """Phân tích các dòng trong sheet 'lien_ket_phoi_ngau'."""
    links = []
    for row in rows[1:]:
        vals = _pad_row(row, len(SPOUSE_LINK_HEADERS))
        if not any(str(v or "").strip() for v in vals):
            continue
        try:
            link_id = int(str(vals[0] or "0").strip())
            id_ngoai = int(str(vals[1] or "0").strip())
            stt_lk = int(str(vals[2] or "0").strip())
        except ValueError:
            continue
        if id_ngoai <= 0 or stt_lk <= 0:
            continue
        links.append({
            "link_id": link_id,
            "id_ngoai": id_ngoai,
            "stt_lien_ket": stt_lk,
            "ten_phoi_ngau": str(vals[3] or "").strip(),
            "quan_he": str(vals[4] or "").strip(),
            "ghi_chu_lien_ket": str(vals[5] or "").strip(),
        })
    return links


def _merge_members_and_links(items: list[dict], links: list[dict]) -> list[dict]:
    """Gộp danh sách hồ sơ bên ngoại với bảng liên kết nhiều-nhiều (fallback về cột cũ nếu chưa có link)."""
    links_by_member: dict[int, list[dict]] = {}
    if links:
        for lk in links:
            links_by_member.setdefault(lk["id_ngoai"], []).append(lk)
    else:
        for it in items:
            if it.get("stt_lien_ket", 0) > 0:
                links_by_member.setdefault(it["id"], []).append({
                    "link_id": 0,
                    "id_ngoai": it["id"],
                    "stt_lien_ket": it["stt_lien_ket"],
                    "ten_phoi_ngau": it.get("ten_phoi_ngau", ""),
                    "quan_he": it.get("quan_he", ""),
                    "ghi_chu_lien_ket": "",
                })

    merged = []
    for it in items:
        item_links = links_by_member.get(it["id"], [])
        if not item_links and it.get("stt_lien_ket", 0) > 0:
            item_links = [{
                "link_id": 0,
                "id_ngoai": it["id"],
                "stt_lien_ket": it["stt_lien_ket"],
                "ten_phoi_ngau": it.get("ten_phoi_ngau", ""),
                "quan_he": it.get("quan_he", ""),
                "ghi_chu_lien_ket": "",
            }]
        primary = item_links[0] if item_links else {}
        merged.append({
            **it,
            "stt_lien_ket": primary.get("stt_lien_ket", it.get("stt_lien_ket", 0)),
            "ten_phoi_ngau": primary.get("ten_phoi_ngau", it.get("ten_phoi_ngau", "")),
            "quan_he": primary.get("quan_he", it.get("quan_he", "")),
            "links": item_links,
        })
    return merged


def _spouse_link_to_row(link: dict) -> list:
    return [
        int(link["link_id"]),
        int(link["id_ngoai"]),
        int(link["stt_lien_ket"]),
        str(link.get("ten_phoi_ngau") or "").strip(),
        str(link.get("quan_he") or "").strip(),
        str(link.get("ghi_chu_lien_ket") or "").strip(),
    ]


def _read_spouse_raw_tables(excel_path=EXCEL_PATH) -> tuple[list[dict], list[dict], bool]:
    """Đọc thô cả 2 bảng nhánh phối ngẫu & liên kết; trả về (items, links, has_link_sheet)."""
    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        try:
            ws_sb = ss.worksheet(SPOUSE_BRANCH_SHEET_NAME)
            items = _parse_spouse_branch_rows(ws_sb.get_all_values())
        except Exception:
            items = []
        has_link_sheet = False
        links = []
        try:
            ws_lk = ss.worksheet(SPOUSE_LINK_SHEET_NAME)
            lk_rows = ws_lk.get_all_values()
            links = _parse_spouse_link_rows(lk_rows)
            has_link_sheet = len(lk_rows) >= 1
        except Exception:
            links = []
        return items, links, has_link_sheet

    if not os.path.exists(excel_path):
        return [], [], False
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    items = []
    if SPOUSE_BRANCH_SHEET_NAME in wb.sheetnames:
        ws_sb = wb[SPOUSE_BRANCH_SHEET_NAME]
        sb_rows = [[ws_sb.cell(r, c).value for c in range(1, len(SPOUSE_BRANCH_HEADERS) + 1)] for r in range(1, ws_sb.max_row + 1)]
        items = _parse_spouse_branch_rows(sb_rows)
    has_link_sheet = SPOUSE_LINK_SHEET_NAME in wb.sheetnames
    links = []
    if has_link_sheet:
        ws_lk = wb[SPOUSE_LINK_SHEET_NAME]
        lk_rows = [[ws_lk.cell(r, c).value for c in range(1, len(SPOUSE_LINK_HEADERS) + 1)] for r in range(1, ws_lk.max_row + 1)]
        links = _parse_spouse_link_rows(lk_rows)
    wb.close()
    return items, links, has_link_sheet


_BOOTSTRAPPED_KEYS = set()


def ensure_spouse_links_bootstrapped(excel_path=EXCEL_PATH) -> int:
    """Khởi tạo sheet 'lien_ket_phoi_ngau' 1-1 từ 'nhanh_phoi_ngau' nếu chưa tồn tại hoặc trống."""
    cache_key = "gsheets" if _use_gsheets(excel_path) else os.path.abspath(excel_path)
    if cache_key in _BOOTSTRAPPED_KEYS:
        return 1

    items, links, has_link_sheet = _read_spouse_raw_tables(excel_path=excel_path)
    if has_link_sheet and links:
        _BOOTSTRAPPED_KEYS.add(cache_key)
        return len(links)

    seed_rows = [SPOUSE_LINK_HEADERS]
    link_id = 1
    for it in items:
        if it.get("stt_lien_ket", 0) > 0:
            seed_rows.append(_spouse_link_to_row({
                "link_id": link_id,
                "id_ngoai": it["id"],
                "stt_lien_ket": it["stt_lien_ket"],
                "ten_phoi_ngau": it.get("ten_phoi_ngau", ""),
                "quan_he": it.get("quan_he", ""),
                "ghi_chu_lien_ket": "",
            }))
            link_id += 1

    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        try:
            ws_lk = ss.worksheet(SPOUSE_LINK_SHEET_NAME)
        except Exception:
            ws_lk = ss.add_worksheet(title=SPOUSE_LINK_SHEET_NAME, rows=1000, cols=len(SPOUSE_LINK_HEADERS))
        ws_lk.clear()
        ws_lk.update(f"A1:F{len(seed_rows)}", seed_rows, value_input_option="USER_ENTERED")
        _BOOTSTRAPPED_KEYS.add(cache_key)
        return len(seed_rows) - 1

    wb = openpyxl.load_workbook(excel_path)
    if SPOUSE_LINK_SHEET_NAME in wb.sheetnames:
        ws_lk = wb[SPOUSE_LINK_SHEET_NAME]
        ws_lk.delete_rows(1, ws_lk.max_row + 1)
    else:
        ws_lk = wb.create_sheet(title=SPOUSE_LINK_SHEET_NAME)
    for row in seed_rows:
        ws_lk.append(row)
    wb.save(excel_path)
    wb.close()
    _BOOTSTRAPPED_KEYS.add(cache_key)
    return len(seed_rows) - 1


def load_spouse_branches(stt_lien_ket: int | None = None, excel_path=EXCEL_PATH) -> list[dict]:
    """Đọc danh sách thành viên nhánh phối ngẫu; nếu truyền stt_lien_ket sẽ trả về đúng ngữ cảnh nhánh đó."""
    merged = load_all_data(excel_path=excel_path).get("spouse_branches", [])
    if stt_lien_ket is None:
        return merged

    target_stt = int(stt_lien_ket)
    scoped = []
    for it in merged:
        matched_link = next((lk for lk in it.get("links", []) if lk["stt_lien_ket"] == target_stt), None)
        if matched_link:
            scoped.append({
                **it,
                "link_id": matched_link.get("link_id", 0),
                "stt_lien_ket": target_stt,
                "ten_phoi_ngau": matched_link.get("ten_phoi_ngau", ""),
                "quan_he": matched_link.get("quan_he", ""),
                "ghi_chu_lien_ket": matched_link.get("ghi_chu_lien_ket", ""),
            })
    return scoped


def _spouse_branch_to_row(item: dict) -> list:
    return [
        int(item["id"]),
        int(item["stt_lien_ket"]),
        str(item.get("ten_phoi_ngau") or "").strip(),
        str(item.get("quan_he") or "").strip(),
        str(item.get("ho_ten") or "").strip(),
        str(item.get("gioi_tinh") or "Nam").strip() or "Nam",
        int(item.get("id_cha_ngoai") or 0),
        str(item.get("nam_sinh") or "").strip(),
        str(item.get("nam_mat") or "").strip(),
        str(item.get("ngay_gio") or "").strip(),
        str(item.get("mo_phan") or "").strip(),
        str(item.get("sdt") or "").strip(),
        str(item.get("dia_chi") or "").strip(),
        str(item.get("ghi_chu") or "").strip(),
        str(item.get("mo_phan_gps") or "").strip(),
        int(item.get("id_vo_chong_ngoai") or 0),
        str(item.get("thu_tu") or "").strip(),
        int(item.get("id_me_ngoai") or 0),
    ]


def _set_member_internal_spouse(member_id: int, spouse_id: int, excel_path=EXCEL_PATH, only_if_empty: bool = False):
    """Cập nhật trực tiếp cột P (ID_VO_CHONG_NGOAI) cho 1 thành viên bên ngoại để đồng bộ hai chiều."""
    member_id = int(member_id)
    spouse_id = int(spouse_id or 0)
    if member_id <= 0 or member_id == spouse_id:
        return
    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet(SPOUSE_BRANCH_SHEET_NAME)
        all_rows = ws.get_all_values()
        for idx, row in enumerate(all_rows[1:], start=2):
            parsed = _parse_spouse_branch_rows([SPOUSE_BRANCH_HEADERS, row])
            if parsed and parsed[0]["id"] == member_id:
                if only_if_empty and int(parsed[0].get("id_vo_chong_ngoai") or 0) > 0:
                    break
                ws.update(f"P{idx}", [[spouse_id]], value_input_option="USER_ENTERED")
                break
        return

    wb = openpyxl.load_workbook(excel_path)
    if SPOUSE_BRANCH_SHEET_NAME not in wb.sheetnames:
        wb.close()
        return
    ws = wb[SPOUSE_BRANCH_SHEET_NAME]
    if str(ws.cell(1, 16).value or "").strip() != "ID_VO_CHONG_NGOAI":
        ws.cell(1, 16, "ID_VO_CHONG_NGOAI")
    for r in range(2, ws.max_row + 1):
        row = [ws.cell(r, c).value for c in range(1, len(SPOUSE_BRANCH_HEADERS) + 1)]
        parsed = _parse_spouse_branch_rows([SPOUSE_BRANCH_HEADERS, row])
        if parsed and parsed[0]["id"] == member_id:
            if only_if_empty and int(parsed[0].get("id_vo_chong_ngoai") or 0) > 0:
                break
            ws.cell(r, 16, spouse_id)
            break
    wb.save(excel_path)
    wb.close()


def _append_spouse_link_row(link_item: dict, excel_path=EXCEL_PATH):
    """Ghi thêm 1 dòng liên kết vào sheet 'lien_ket_phoi_ngau'."""
    row_vals = _spouse_link_to_row(link_item)
    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        try:
            ws_lk = ss.worksheet(SPOUSE_LINK_SHEET_NAME)
        except Exception:
            ws_lk = ss.add_worksheet(title=SPOUSE_LINK_SHEET_NAME, rows=1000, cols=len(SPOUSE_LINK_HEADERS))
            ws_lk.update("A1:F1", [SPOUSE_LINK_HEADERS])
        ws_lk.append_row(row_vals, value_input_option="USER_ENTERED", table_range="A1")
        return

    wb = openpyxl.load_workbook(excel_path)
    if SPOUSE_LINK_SHEET_NAME not in wb.sheetnames:
        ws_lk = wb.create_sheet(title=SPOUSE_LINK_SHEET_NAME)
        ws_lk.append(SPOUSE_LINK_HEADERS)
    else:
        ws_lk = wb[SPOUSE_LINK_SHEET_NAME]
    ws_lk.append(row_vals)
    wb.save(excel_path)
    wb.close()


@_invalidates_data_cache
def link_existing_spouse_member(
    id_ngoai: int,
    stt_lien_ket: int,
    ten_phoi_ngau: str = "",
    quan_he: str = "",
    ghi_chu_lien_ket: str = "",
    excel_path=EXCEL_PATH,
) -> dict:
    """Gắn thêm liên kết cho người bên ngoại đã có với một nhân đinh họ Bạch."""
    id_ngoai = int(id_ngoai)
    stt_lk = int(stt_lien_ket)
    if id_ngoai <= 0 or stt_lk <= 0:
        raise ValueError("Thiếu ID thành viên bên ngoại hoặc STT nhân đinh liên kết.")

    ensure_spouse_links_bootstrapped(excel_path=excel_path)
    items, links, _ = _read_spouse_raw_tables(excel_path=excel_path)
    member = next((x for x in items if x["id"] == id_ngoai), None)
    if not member:
        raise ValueError(f"Không tìm thấy hồ sơ bên ngoại ID={id_ngoai}.")
    if any(lk["id_ngoai"] == id_ngoai and lk["stt_lien_ket"] == stt_lk for lk in links):
        raise ValueError(f"'{member['ho_ten']}' đã được liên kết với nhân đinh #{stt_lk}.")

    next_link_id = max((lk["link_id"] for lk in links), default=0) + 1
    new_link = {
        "link_id": next_link_id,
        "id_ngoai": id_ngoai,
        "stt_lien_ket": stt_lk,
        "ten_phoi_ngau": str(ten_phoi_ngau or "").strip(),
        "quan_he": str(quan_he or "").strip(),
        "ghi_chu_lien_ket": str(ghi_chu_lien_ket or "").strip(),
    }
    _append_spouse_link_row(new_link, excel_path=excel_path)
    if _is_direct_spouse_relation(new_link["quan_he"]):
        sync_person_spouses_from_branch(stt_lk, excel_path=excel_path)
    return {**member, **new_link}


@_invalidates_data_cache
def add_spouse_branch_member(data: dict, excel_path=EXCEL_PATH) -> dict:
    """Thêm thành viên mới vào 'nhanh_phoi_ngau' và tạo liên kết trong 'lien_ket_phoi_ngau'."""
    ho_ten = str(data.get("ho_ten") or "").strip()
    stt_lk = int(data.get("stt_lien_ket") or 0)
    if not ho_ten or stt_lk <= 0:
        raise ValueError("Thiếu Họ tên hoặc STT nhân đinh liên kết hợp lệ.")

    ensure_spouse_links_bootstrapped(excel_path=excel_path)
    existing, links, _ = _read_spouse_raw_tables(excel_path=excel_path)
    next_id = max((x["id"] for x in existing), default=0) + 1
    next_link_id = max((lk["link_id"] for lk in links), default=0) + 1
    item = {
        "id": next_id,
        "stt_lien_ket": stt_lk,
        "ten_phoi_ngau": str(data.get("ten_phoi_ngau") or "").strip(),
        "quan_he": str(data.get("quan_he") or "").strip(),
        "ho_ten": ho_ten,
        "gioi_tinh": str(data.get("gioi_tinh") or "Nam").strip() or "Nam",
        "id_cha_ngoai": int(data.get("id_cha_ngoai") or 0),
        "nam_sinh": str(data.get("nam_sinh") or "").strip(),
        "nam_mat": str(data.get("nam_mat") or "").strip(),
        "ngay_gio": str(data.get("ngay_gio") or "").strip(),
        "mo_phan": str(data.get("mo_phan") or "").strip(),
        "sdt": str(data.get("sdt") or "").strip(),
        "dia_chi": str(data.get("dia_chi") or "").strip(),
        "ghi_chu": str(data.get("ghi_chu") or "").strip(),
        "mo_phan_gps": str(data.get("mo_phan_gps") or "").strip(),
        "id_vo_chong_ngoai": int(data.get("id_vo_chong_ngoai") or 0),
        "thu_tu": str(data.get("thu_tu") or "").strip(),
        "id_me_ngoai": int(data.get("id_me_ngoai") or 0),
    }
    if item["id_vo_chong_ngoai"] == next_id:
        item["id_vo_chong_ngoai"] = 0
    row_vals = _spouse_branch_to_row(item)
    link_item = {
        "link_id": next_link_id,
        "id_ngoai": next_id,
        "stt_lien_ket": stt_lk,
        "ten_phoi_ngau": item["ten_phoi_ngau"],
        "quan_he": item["quan_he"],
        "ghi_chu_lien_ket": str(data.get("ghi_chu_lien_ket") or "").strip(),
    }

    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        try:
            ws = ss.worksheet(SPOUSE_BRANCH_SHEET_NAME)
            if ws.col_count < len(SPOUSE_BRANCH_HEADERS):
                ws.add_cols(len(SPOUSE_BRANCH_HEADERS) - ws.col_count)
                ws.update("Q1:R1", [["THU_TU", "ID_ME_NGOAI"]])
        except Exception:
            ws = ss.add_worksheet(title=SPOUSE_BRANCH_SHEET_NAME, rows=1000, cols=len(SPOUSE_BRANCH_HEADERS))
            ws.update("A1:R1", [SPOUSE_BRANCH_HEADERS])
        ws.append_row(row_vals, value_input_option="USER_ENTERED", table_range="A1")
    else:
        wb = openpyxl.load_workbook(excel_path)
        if SPOUSE_BRANCH_SHEET_NAME not in wb.sheetnames:
            ws = wb.create_sheet(title=SPOUSE_BRANCH_SHEET_NAME)
            ws.append(SPOUSE_BRANCH_HEADERS)
        else:
            ws = wb[SPOUSE_BRANCH_SHEET_NAME]
            if str(ws.cell(1, 17).value or "").strip() != "THU_TU":
                ws.cell(1, 17, "THU_TU")
            if str(ws.cell(1, 18).value or "").strip() != "ID_ME_NGOAI":
                ws.cell(1, 18, "ID_ME_NGOAI")
        ws.append(row_vals)
        wb.save(excel_path)
        wb.close()

    _append_spouse_link_row(link_item, excel_path=excel_path)
    if item["id_vo_chong_ngoai"] > 0:
        _set_member_internal_spouse(item["id_vo_chong_ngoai"], next_id, excel_path=excel_path, only_if_empty=True)
    if _is_direct_spouse_relation(item.get("quan_he", "")):
        sync_person_spouses_from_branch(stt_lk, excel_path=excel_path)
    return {**item, "link_id": next_link_id, "links": [link_item]}


def _update_spouse_link_row(id_ngoai: int, stt_lk: int, ten_pn: str, quan_he: str, ghi_chu_lk: str = "", excel_path=EXCEL_PATH):
    """Cập nhật dòng liên kết (id_ngoai, stt_lien_ket) trong 'lien_ket_phoi_ngau'."""
    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws_lk = ss.worksheet(SPOUSE_LINK_SHEET_NAME)
        lk_rows = ws_lk.get_all_values()
        for idx, row in enumerate(lk_rows[1:], start=2):
            parsed = _parse_spouse_link_rows([SPOUSE_LINK_HEADERS, row])
            if parsed and parsed[0]["id_ngoai"] == id_ngoai and parsed[0]["stt_lien_ket"] == stt_lk:
                upd_lk = {
                    **parsed[0],
                    "ten_phoi_ngau": ten_pn,
                    "quan_he": quan_he,
                    "ghi_chu_lien_ket": ghi_chu_lk if ghi_chu_lk is not None else parsed[0].get("ghi_chu_lien_ket", ""),
                }
                ws_lk.update(f"A{idx}:F{idx}", [_spouse_link_to_row(upd_lk)], value_input_option="USER_ENTERED")
                return parsed[0]
        return None

    wb = openpyxl.load_workbook(excel_path)
    if SPOUSE_LINK_SHEET_NAME not in wb.sheetnames:
        wb.close()
        return None
    ws_lk = wb[SPOUSE_LINK_SHEET_NAME]
    for r in range(2, ws_lk.max_row + 1):
        row = [ws_lk.cell(r, c).value for c in range(1, len(SPOUSE_LINK_HEADERS) + 1)]
        parsed = _parse_spouse_link_rows([SPOUSE_LINK_HEADERS, row])
        if parsed and parsed[0]["id_ngoai"] == id_ngoai and parsed[0]["stt_lien_ket"] == stt_lk:
            upd_lk = {
                **parsed[0],
                "ten_phoi_ngau": ten_pn,
                "quan_he": quan_he,
                "ghi_chu_lien_ket": ghi_chu_lk if ghi_chu_lk is not None else parsed[0].get("ghi_chu_lien_ket", ""),
            }
            for col_idx, val in enumerate(_spouse_link_to_row(upd_lk), start=1):
                ws_lk.cell(r, col_idx, val)
            wb.save(excel_path)
            wb.close()
            return parsed[0]
    wb.close()
    return None


@_invalidates_data_cache
def update_spouse_branch_member(member_id: int, data: dict, update_link_only: bool = False, excel_path=EXCEL_PATH) -> dict:
    """Cập nhật hồ sơ gốc 'nhanh_phoi_ngau' và/hoặc liên kết tại 'stt_lien_ket'."""
    member_id = int(member_id)
    ensure_spouse_links_bootstrapped(excel_path=excel_path)
    items, links, _ = _read_spouse_raw_tables(excel_path=excel_path)
    current_item = next((x for x in items if x["id"] == member_id), None)
    if not current_item:
        raise ValueError(f"Không tìm thấy thành viên nhánh phối ngẫu ID={member_id}.")

    scope_stt = int(data.get("stt_lien_ket") or current_item["stt_lien_ket"] or 0)
    old_link = next((lk for lk in links if lk["id_ngoai"] == member_id and lk["stt_lien_ket"] == scope_stt), None)
    new_ten_pn = str(data.get("ten_phoi_ngau") if data.get("ten_phoi_ngau") is not None else (old_link or current_item).get("ten_phoi_ngau", "")).strip()
    new_quan_he = str(data.get("quan_he") if data.get("quan_he") is not None else (old_link or current_item).get("quan_he", "")).strip()
    new_ghi_chu_lk = data.get("ghi_chu_lien_ket") if data.get("ghi_chu_lien_ket") is not None else (old_link or {}).get("ghi_chu_lien_ket", "")

    if old_link:
        _update_spouse_link_row(member_id, scope_stt, new_ten_pn, new_quan_he, new_ghi_chu_lk, excel_path=excel_path)

    updated = current_item
    if not update_link_only:
        personal_fields = {k: v for k, v in data.items() if k not in ("id", "stt_lien_ket", "ten_phoi_ngau", "quan_he", "ghi_chu_lien_ket") and v is not None}
        updated = {**current_item, **personal_fields}
        if int(updated.get("id_vo_chong_ngoai") or 0) == member_id:
            updated["id_vo_chong_ngoai"] = 0
        # Nếu đang sửa chính liên kết đầu tiên (hoặc chỉ có 1 liên kết), đồng bộ 3 cột B-D ở bảng chính
        member_links = [lk for lk in links if lk["id_ngoai"] == member_id]
        if not member_links or member_links[0]["stt_lien_ket"] == scope_stt:
            updated["stt_lien_ket"] = scope_stt
            updated["ten_phoi_ngau"] = new_ten_pn
            updated["quan_he"] = new_quan_he
        if not str(updated.get("ho_ten") or "").strip():
            raise ValueError("Họ và tên không được để trống.")

        if _use_gsheets(excel_path):
            ss = _get_gsheet_spreadsheet()
            ws = ss.worksheet(SPOUSE_BRANCH_SHEET_NAME)
            if ws.col_count < len(SPOUSE_BRANCH_HEADERS):
                ws.add_cols(len(SPOUSE_BRANCH_HEADERS) - ws.col_count)
                ws.update("Q1:R1", [["THU_TU", "ID_ME_NGOAI"]])
            all_rows = ws.get_all_values()
            for idx, row in enumerate(all_rows[1:], start=2):
                parsed = _parse_spouse_branch_rows([SPOUSE_BRANCH_HEADERS, row])
                if parsed and parsed[0]["id"] == member_id:
                    ws.update(f"A{idx}:R{idx}", [_spouse_branch_to_row(updated)], value_input_option="USER_ENTERED")
                    break
        else:
            wb = openpyxl.load_workbook(excel_path)
            ws = wb[SPOUSE_BRANCH_SHEET_NAME]
            if str(ws.cell(1, 17).value or "").strip() != "THU_TU":
                ws.cell(1, 17, "THU_TU")
            if str(ws.cell(1, 18).value or "").strip() != "ID_ME_NGOAI":
                ws.cell(1, 18, "ID_ME_NGOAI")
            for r in range(2, ws.max_row + 1):
                row = [ws.cell(r, c).value for c in range(1, len(SPOUSE_BRANCH_HEADERS) + 1)]
                parsed = _parse_spouse_branch_rows([SPOUSE_BRANCH_HEADERS, row])
                if parsed and parsed[0]["id"] == member_id:
                    for col_idx, val in enumerate(_spouse_branch_to_row(updated), start=1):
                        ws.cell(r, col_idx, val)
                    break
            wb.save(excel_path)
            wb.close()

        old_vc = int(current_item.get("id_vo_chong_ngoai") or 0)
        new_vc = int(updated.get("id_vo_chong_ngoai") or 0)
        if old_vc != new_vc:
            if old_vc > 0:
                old_partner = next((x for x in items if x["id"] == old_vc), None)
                if old_partner and int(old_partner.get("id_vo_chong_ngoai") or 0) == member_id:
                    _set_member_internal_spouse(old_vc, 0, excel_path=excel_path)
            if new_vc > 0:
                _set_member_internal_spouse(new_vc, member_id, excel_path=excel_path, only_if_empty=True)

    # Đồng bộ sang hồ sơ nhân đinh cho các liên kết vợ/chồng trực tiếp bị ảnh hưởng
    affected_stts = set()
    if _is_direct_spouse_relation(new_quan_he) or _is_direct_spouse_relation((old_link or current_item).get("quan_he", "")):
        affected_stts.add(scope_stt)
    if not update_link_only:
        for lk in links:
            if lk["id_ngoai"] == member_id and _is_direct_spouse_relation(lk.get("quan_he", "")):
                affected_stts.add(lk["stt_lien_ket"])
    for stt_sync in affected_stts:
        sync_person_spouses_from_branch(stt_sync, excel_path=excel_path, allow_clear=True)

    return {**updated, "stt_lien_ket": scope_stt, "ten_phoi_ngau": new_ten_pn, "quan_he": new_quan_he}


def _is_direct_spouse_relation(quan_he: str) -> bool:
    s = re.sub(r"\s+", " ", str(quan_he or "").strip().lower())
    return bool(re.match(r"^(vợ(\s*(cả|hai|ba|tư|\d+))?|chồng|phối ngẫu|chính thất|kế thất|vợ\s*/\s*chồng)$", s))


def _format_spouse_summary(sb: dict) -> str:
    name = str(sb.get("ho_ten") or "").strip()
    parts = []
    ns = str(sb.get("nam_sinh") or "").strip()
    nm = str(sb.get("nam_mat") or "").strip()
    ng = str(sb.get("ngay_gio") or "").strip()
    mp = str(sb.get("mo_phan") or "").strip()
    if ns and nm:
        parts.append(f"{ns} - {nm}")
    elif ns:
        parts.append(f"sinh {ns}")
    elif nm:
        parts.append(f"mất {nm}")
    if ng:
        parts.append(f"giỗ {ng}")
    if mp:
        parts.append(f"mộ: {mp}")
    return f"{name} ({', '.join(parts)})" if parts else name


def sync_person_spouses_from_branch(stt_lien_ket: int, excel_path=EXCEL_PATH, allow_clear: bool = False) -> str | None:
    """Đồng bộ danh sách Vợ/Chồng từ 'nhanh_phoi_ngau' sang ô 'Phối ngẫu' của nhân đinh chính."""
    spouses = [
        x for x in load_spouse_branches(stt_lien_ket=int(stt_lien_ket), excel_path=excel_path)
        if _is_direct_spouse_relation(x.get("quan_he", ""))
    ]
    if not spouses and not allow_clear:
        return None
    summary = "; ".join(_format_spouse_summary(x) for x in spouses if str(x.get("ho_ten") or "").strip())
    person = next((p for p in load_all_data(excel_path)["people"] if p["stt"] == int(stt_lien_ket)), None)
    if person and str(person.get("phoi_ngau") or "").strip() != summary:
        update_person(int(stt_lien_ket), {**person, "phoi_ngau": summary}, excel_path=excel_path)
    return summary


def _delete_spouse_links_matching(member_id: int, stt_lien_ket: int | None = None, excel_path=EXCEL_PATH):
    """Xóa dòng liên kết trong 'lien_ket_phoi_ngau' (theo cặp hoặc tất cả của member_id)."""
    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        try:
            ws_lk = ss.worksheet(SPOUSE_LINK_SHEET_NAME)
        except Exception:
            return
        lk_rows = ws_lk.get_all_values()
        to_del = []
        for idx, row in enumerate(lk_rows[1:], start=2):
            parsed = _parse_spouse_link_rows([SPOUSE_LINK_HEADERS, row])
            if not parsed:
                continue
            if parsed[0]["id_ngoai"] == member_id and (stt_lien_ket is None or parsed[0]["stt_lien_ket"] == stt_lien_ket):
                to_del.append(idx)
        for idx in reversed(to_del):
            ws_lk.delete_rows(idx)
        return

    wb = openpyxl.load_workbook(excel_path)
    if SPOUSE_LINK_SHEET_NAME not in wb.sheetnames:
        wb.close()
        return
    ws_lk = wb[SPOUSE_LINK_SHEET_NAME]
    to_del = []
    for r in range(2, ws_lk.max_row + 1):
        row = [ws_lk.cell(r, c).value for c in range(1, len(SPOUSE_LINK_HEADERS) + 1)]
        parsed = _parse_spouse_link_rows([SPOUSE_LINK_HEADERS, row])
        if not parsed:
            continue
        if parsed[0]["id_ngoai"] == member_id and (stt_lien_ket is None or parsed[0]["stt_lien_ket"] == stt_lien_ket):
            to_del.append(r)
    for r in reversed(to_del):
        ws_lk.delete_rows(r, 1)
    wb.save(excel_path)
    wb.close()


@_invalidates_data_cache
def delete_spouse_branch_member(member_id: int, stt_lien_ket: int | None = None, excel_path=EXCEL_PATH) -> dict:
    """Gỡ liên kết tại 'stt_lien_ket' (nếu đang dùng chung >=2 nhánh) hoặc xóa hẳn hồ sơ nếu là liên kết cuối."""
    member_id = int(member_id)
    ensure_spouse_links_bootstrapped(excel_path=excel_path)
    all_items = load_spouse_branches(excel_path=excel_path)
    target = next((x for x in all_items if x["id"] == member_id), None)
    if not target:
        raise ValueError(f"Không tìm thấy thành viên nhánh phối ngẫu ID={member_id}.")

    links = target.get("links") or []
    target_stt = int(stt_lien_ket) if stt_lien_ket is not None else None

    # Nếu đang gắn >= 2 nhánh và có chỉ định gỡ nhánh cụ thể -> chỉ gỡ liên kết
    if target_stt is not None and len(links) >= 2:
        removed_link = next((lk for lk in links if lk["stt_lien_ket"] == target_stt), None)
        if not removed_link:
            raise ValueError(f"Không tìm thấy liên kết giữa ID={member_id} và STT #{target_stt}.")
        _delete_spouse_links_matching(member_id, target_stt, excel_path=excel_path)
        remaining = [lk for lk in links if lk["stt_lien_ket"] != target_stt]
        if target.get("stt_lien_ket") == target_stt and remaining:
            first = remaining[0]
            update_spouse_branch_member(
                member_id,
                {"stt_lien_ket": first["stt_lien_ket"], "ten_phoi_ngau": first["ten_phoi_ngau"], "quan_he": first["quan_he"]},
                excel_path=excel_path,
            )
        if _is_direct_spouse_relation(removed_link.get("quan_he", "")):
            sync_person_spouses_from_branch(target_stt, excel_path=excel_path, allow_clear=True)
        return {"action": "unlinked", "remaining_links": len(remaining)}

    if any(x["id_cha_ngoai"] == member_id for x in all_items):
        raise ValueError("Không thể xóa vì vẫn còn con/cháu bên nhánh phối ngẫu phụ thuộc người này.")

    affected_direct_stts = [
        lk["stt_lien_ket"] for lk in links if _is_direct_spouse_relation(lk.get("quan_he", ""))
    ]
    if not affected_direct_stts and _is_direct_spouse_relation(target.get("quan_he", "")):
        affected_direct_stts = [target["stt_lien_ket"]]

    _delete_spouse_links_matching(member_id, None, excel_path=excel_path)

    deleted_main = False
    if _use_gsheets(excel_path):
        ss = _get_gsheet_spreadsheet()
        ws = ss.worksheet(SPOUSE_BRANCH_SHEET_NAME)
        all_rows = ws.get_all_values()
        for idx, row in enumerate(all_rows[1:], start=2):
            parsed = _parse_spouse_branch_rows([SPOUSE_BRANCH_HEADERS, row])
            if parsed and parsed[0]["id"] == member_id:
                ws.delete_rows(idx)
                deleted_main = True
                break
    else:
        wb = openpyxl.load_workbook(excel_path)
        if SPOUSE_BRANCH_SHEET_NAME not in wb.sheetnames:
            wb.close()
            raise ValueError(f"Không tìm thấy sheet {SPOUSE_BRANCH_SHEET_NAME}.")
        ws = wb[SPOUSE_BRANCH_SHEET_NAME]
        for r in range(2, ws.max_row + 1):
            row = [ws.cell(r, c).value for c in range(1, len(SPOUSE_BRANCH_HEADERS) + 1)]
            parsed = _parse_spouse_branch_rows([SPOUSE_BRANCH_HEADERS, row])
            if parsed and parsed[0]["id"] == member_id:
                ws.delete_rows(r, 1)
                deleted_main = True
                break
        wb.save(excel_path)
        wb.close()

    if not deleted_main:
        raise ValueError(f"Không tìm thấy thành viên nhánh phối ngẫu ID={member_id}.")
    for it in all_items:
        if it["id"] != member_id and int(it.get("id_vo_chong_ngoai") or 0) == member_id:
            _set_member_internal_spouse(it["id"], 0, excel_path=excel_path)
    for stt_sync in set(affected_direct_stts):
        sync_person_spouses_from_branch(stt_sync, excel_path=excel_path, allow_clear=True)
    return {"action": "deleted", "remaining_links": 0}
