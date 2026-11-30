"""
1. Sửa lại Phối ngẫu bị cắt lỗi / trống từ Tiểu sử (VD: 'n', 'Vực', 'Nam' -> 'Hồ Sun'...).
2. Bóc tách con của các bà họ Bạch (cháu ngoại mang họ khác như Hồ Thị Út, Phạm Văn Anh...)
   từ mục Tiểu sử để kiểm tra trước khi nạp vào cây phả hệ.
"""

import json
import pathlib
import re
import shutil
from datetime import datetime
import openpyxl
import genealogy_service as svc
from extract_missing_children import extract_spouse_from_note, compute_next_doi, norm_name


NON_PERSON_PREFIXES = (
    "Đại học", "Học viện", "Bệnh viện", "Bệnh Viện", "Công ty", "Trường",
    "Thành phố", "Thị xã", "Nghĩa Đàn", "Hưng Nguyên", "Hưng Phú", "Hưng Khánh",
    "Việt Nam", "Hoa Kỳ", "Hà Nội", "Hà nội", "Vũng Tàu", "Đồng Nai", "Hải Dương",
    "Nghệ An", "Hà Tĩnh", "Thái Bình", "Bắc Ninh", "Quỳ Hợp", "Minh Hợp",
)


def clean_father_name(phoi_ngau: str) -> str:
    s = (phoi_ngau or "").split(";")[0].split(",")[0].split("(")[0].strip()
    s = re.sub(r"\s+(?:quê|người|sinh|mất|hiện|làm|công|đã)\b.*$", "", s, flags=re.I).strip()
    return s


def extract_maternal_children_for_mother(mother: dict, existing_child_norms: set) -> list:
    gc = (mother.get("ghi_chu") or "").strip()
    if not gc:
        return []

    lines = [ln.strip() for ln in gc.splitlines() if ln.strip()]
    bio = lines[0] if lines else gc
    # Cắt nếu trong cùng dòng có nhắc sang chị/em gái họ Bạch khác
    m_name_esc = re.escape(mother.get("ten", "").strip())
    other_bach = re.search(rf"(?<!^)\b(?!(?:{m_name_esc})\b)Bạch\s+Thị\s+[A-ZÀ-ỸĐ][a-zà-ỹ]+", bio)
    if other_bach and other_bach.start() > 10:
        bio = bio[:other_bach.start()]

    m_list = re.search(
        r"(?:có\s+(?:\d+\s+)?(?:người\s+)?con(?:\s+gái|\s+trai)?\s+là|sinh\s+(?:được\s+)?(?:\d+|một|hai|ba|bốn|năm|sáu|bảy|tám)\s+(?:người\s+)?con(?:\s+gái|\s+trai)?(?:\s+gồm)?\s*:|có\s+con\s*:)\s*(.+)$",
        bio,
        re.I,
    )
    if not m_list:
        m_list = re.search(
            r"có\s+(?:một|hai|ba|bốn|năm|\d+)\s+(?:người\s+)?con\s+(?:trai|gái)\s+là\s+(.+)$",
            bio,
            re.I,
        )
    if not m_list:
        return []

    tail = m_list.group(1)
    tail = re.split(r"\.\s*(?:Bà\s+Bạch|Phần\s+mộ|Lăng\s+mộ|Gia\s+đình\s+(?:nay|sống)|Vợ\s+chồng)", tail, maxsplit=1)[0]

    name_pat = re.compile(r"\b([A-ZÀ-ỸĐ][a-zà-ỹ]+(?:\s+[A-ZÀ-ỸĐ][a-zà-ỹ]+){1,3})\b")
    results = []
    seen = set()
    for m in name_pat.finditer(tail):
        raw_name = re.sub(r"\s+", " ", m.group(1)).strip()
        raw_name = re.sub(r"^(?:ông|bà|anh|chị|em|cháu)\s+", "", raw_name, flags=re.I).strip()
        if len(raw_name.split()) < 2:
            continue
        if raw_name.startswith("Bạch Thị") and len(raw_name.split()) <= 2:
            continue
        if any(raw_name.startswith(pref) for pref in NON_PERSON_PREFIXES):
            continue
        if re.search(r"\b(?:Trường|Học|Khoa|Xã|Huyện|Tỉnh|Phường|Thôn|Xóm|Đội|Quốc|Chuyên|Ngoại|Kinh|Thủy|Y|Sư|Giao|Công)\b", raw_name):
            continue

        n_norm = norm_name(raw_name)
        if n_norm == norm_name(mother.get("ten", "")) or n_norm in existing_child_norms or n_norm in seen:
            continue
        sp_norm = norm_name(clean_father_name(mother.get("phoi_ngau", "")))
        if sp_norm and n_norm in sp_norm:
            continue

        ctx_before = tail[max(0, m.start() - 35):m.start()].lower()
        if re.search(r"(?:tại|ở|về\s+xã|tốt\s+nghiệp|công\s+tác|chồng\s+là|vợ\s+là|trường)\s*$", ctx_before):
            continue

        seen.add(n_norm)
        seg_after = tail[m.start():min(len(tail), m.start() + 140)]
        is_female = (
            "thị" in raw_name.lower().split()
            or bool(re.search(r"con\s+gái(?:\s+là)?\s+" + re.escape(raw_name.split()[0].lower()), tail[:m.start() + len(raw_name) + 5], re.I))
            or bool(re.search(r"\b(?:lấy\s+chồng|chồng\s+là)\b", seg_after, re.I))
        )
        m_ns = re.search(r"\((\d{4})\)|sinh\s+(?:ngày\s+\d+\s+tháng\s+\d+\s+)?năm\s+(\d{4})", seg_after, re.I)
        nam_sinh = next((g for g in m_ns.groups() if g), "") if m_ns else ""
        phoi_ngau = extract_spouse_from_note(seg_after)
        results.append({
            "mother": mother,
            "ho_ten": raw_name,
            "gioi_tinh": "Nữ" if is_female else "Nam",
            "nam_sinh": nam_sinh,
            "phoi_ngau": phoi_ngau,
            "trich_doan": seg_after.strip().rstrip(",;."),
        })
    return results


def apply_to_excel_and_html():
    bak_dir = pathlib.Path("backups")
    bak_dir.mkdir(exist_ok=True)
    bak = bak_dir / f"Danh_Sach_Nhan_Dinh_Ho_Bach_maternal_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    shutil.copy2(svc.EXCEL_PATH, bak)
    print("Backup created:", bak)

    # 1. Sửa Phối ngẫu bị lỗi/thiếu trong Excel
    wb = openpyxl.load_workbook(svc.EXCEL_PATH)
    ws = wb["Toàn bộ nhân đinh"]
    fixed_spouses = {}
    for r in range(5, ws.max_row + 1):
        ho_ten = str(ws.cell(r, 5).value or "").strip()
        if not ho_ten:
            continue
        stt = ws.cell(r, 1).value
        cur_sp = str(ws.cell(r, 13).value or "").strip()
        gc = str(ws.cell(r, 15).value or "").strip()
        if len(cur_sp) <= 4:
            new_sp = extract_spouse_from_note(gc)
            if new_sp and new_sp != cur_sp:
                ws.cell(r, 13).value = new_sp
                fixed_spouses[stt] = new_sp
            elif cur_sp and len(cur_sp) <= 4:
                ws.cell(r, 13).value = ""
                fixed_spouses[stt] = ""
    wb.save(svc.EXCEL_PATH)
    print(f"Fixed spouses in Excel: {len(fixed_spouses)}")

    # 2. Bóc tách con của các bà họ Bạch từ dữ liệu Excel đã sửa Phối ngẫu
    data = svc.load_all_data(svc.EXCEL_PATH)
    people = data["people"]
    children_by_parent = {}
    for p in people:
        children_by_parent.setdefault(p.get("id_cha") or 0, set()).add(norm_name(p["ho_ten"]))

    maternal_kids = []
    for p in people:
        if (p.get("gioi_tinh") or "").strip().lower() == "nữ":
            m_dict = {**p, "ten": p["ho_ten"]}
            kids = extract_maternal_children_for_mother(m_dict, children_by_parent.get(p["stt"], set()))
            maternal_kids.extend(kids)

    added = 0
    for k in maternal_kids:
        m = k["mother"]
        father_name = clean_father_name(m.get("phoi_ngau", ""))
        payload = {
            "ho_ten": k["ho_ten"],
            "gioi_tinh": k["gioi_tinh"],
            "can": m.get("can") or "Can 2",
            "doi": compute_next_doi(m.get("doi") or "Đời 7"),
            "id_cha": m["stt"],
            "cha": father_name,
            "me": m["ho_ten"],
            "phoi_ngau": k["phoi_ngau"],
            "nam_sinh": k["nam_sinh"],
            "ghi_chu": k["trich_doan"],
        }
        svc.add_person(payload, excel_path=svc.EXCEL_PATH)
        added += 1
    print(f"Added {added} maternal grandchildren into Excel.")

    # 3. Xuất lại Gia_Pha_Public.html & đồng bộ index.html (bảo toàn các bản ghi mới từ Render nếu có)
    idx_path = pathlib.Path("index.html")
    idx_txt = idx_path.read_text(encoding="utf-8")
    m_p = re.search(r"const people = (\[.*?\]);", idx_txt, re.S)
    m_d = re.search(r"const deathDays = (\[.*?\]);", idx_txt, re.S)
    idx_people = json.loads(m_p.group(1)) if m_p else []

    # Cập nhật fixed_spouses + maternal_kids lên idx_people để không mất bản ghi Render
    idx_by_stt = {p["stt"]: p for p in idx_people}
    for stt, new_sp in fixed_spouses.items():
        if stt in idx_by_stt:
            idx_by_stt[stt]["phoi_ngau"] = new_sp

    # Thêm các maternal_kids nếu chưa có trong idx_people
    idx_children = {}
    for p in idx_people:
        idx_children.setdefault(p.get("id_cha") or 0, set()).add(norm_name(p["ten"]))
    max_stt = max((p["stt"] for p in idx_people), default=0)
    idx_added = 0
    for k in maternal_kids:
        m = k["mother"]
        m_id = m["stt"]
        if norm_name(k["ho_ten"]) in idx_children.get(m_id, set()):
            continue
        max_stt += 1
        can = m.get("can") or "Can 2"
        doi = compute_next_doi(m.get("doi") or "Đời 7")
        idx_people.append({
            "stt": max_stt,
            "ma": svc._generate_ma_dd(can, doi, max_stt),
            "can": can,
            "doi": doi,
            "ten": k["ho_ten"],
            "huy": "",
            "gioi_tinh": k["gioi_tinh"],
            "nam_sinh": k["nam_sinh"],
            "nam_mat": "",
            "ngay_mat": "",
            "ngay_gio": "",
            "cha": clean_father_name(m.get("phoi_ngau", "")),
            "me": m["ho_ten"],
            "phoi_ngau": k["phoi_ngau"],
            "mo_phan": "",
            "ghi_chu": k["trich_doan"],
            "id_cha": m_id,
            "sdt": "",
            "facebook": "",
            "dia_chi": "",
            "nghe_nghiep": "",
            "thu_tu": "",
        })
        idx_children.setdefault(m_id, set()).add(norm_name(k["ho_ten"]))
        idx_added += 1

    svc.export_public_html(excel_path=svc.EXCEL_PATH, output_path=svc.PUBLIC_HTML_PATH, hide_private=False)
    tpl = pathlib.Path(svc.PUBLIC_HTML_PATH).read_text(encoding="utf-8")
    new_idx = re.sub(r"const people = \[.*?\];", lambda _: f"const people = {json.dumps(idx_people, ensure_ascii=False, indent=6)};", tpl, count=1, flags=re.S)
    if m_d:
        new_idx = re.sub(r"const deathDays = \[.*?\];", lambda _: m_d.group(0), new_idx, count=1, flags=re.S)
    idx_path.write_text(new_idx, encoding="utf-8")
    print(f"Updated index.html: {len(idx_people)} people (+{idx_added} maternal grandchildren).")


if __name__ == "__main__":
    apply_to_excel_and_html()
