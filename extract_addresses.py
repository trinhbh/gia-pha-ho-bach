"""
Trích xuất 'Nơi ở hiện tại' (cột 20 - dia_chi) từ mục 'Tiểu sử, công trạng & Hậu duệ' (ghi_chu)
cho các nhân đinh còn sống đang để trống trường dia_chi, không ghi đè dữ liệu đã có.
Sau đó xuất lại Gia_Pha_Public.html và index.html.
"""

import json
import pathlib
import re
import shutil
from datetime import datetime
import openpyxl
import genealogy_service as svc


RESIDENCE_PATTERNS = [
    re.compile(r"(?:gia\s+đình\s+(?:hiện\s+)?(?:đang\s+)?|hiện\s+(?:nay\s+)?(?:đang\s+)?|nay\s+(?:đang\s+)?)(?:sinh\s+)?sống\s+(?:làm\s+ăn\s+)?(?:tại|ở)\s+([^\n.;]+)", re.I),
    re.compile(r"(?:sinh\s+)?sống\s+(?:và\s+công\s+tác\s+|và\s+làm\s+việc\s+)?(?:tại|ở)\s+([^\n.;]+)", re.I),
    re.compile(r"(?:hiện\s+|nay\s+)?định\s+cư\s+(?:tại|ở)\s+([^\n.;]+)", re.I),
    re.compile(r"nhà\s+(?:hiện\s+)?ở\s+(?:tại\s+)?([^\n.;]+)", re.I),
    re.compile(r"(?:hiện\s+đang|nay\s+đang|đang)\s+ở\s+([^\n.;]+)", re.I),
    re.compile(r"(?:hiện\s+đang|nay\s+đang|đang)\s+công\s+tác\s+(?:tại|ở)\s+([^\n.;]+)", re.I),
    re.compile(r"làm\s+(?:nghề\s+)?nông(?:\s+nghiệp)?\s+(?:tại|ở)\s+([^\n.;]+)", re.I),
    re.compile(r"kinh\s+doanh\s+(?:tại|ở)\s+([^\n.;]+)", re.I),
]

NOISE_SPLIT = re.compile(
    r",?\s*(?:và\s+đã\s+có|đã\s+có\s+\d*\s*con|và\s+có\s+\d*\s*con|và\s+đều\s+là|vợ\s+chồng|làm\s+nghề|tốt\s+nghiệp|hiện\s+làm|nay\s+đã|với\s+chồng|cùng\s+chồng)\b",
    re.I,
)
TOMB_WORDS = re.compile(r"(?:mộ|lăng|nghĩa\s+trang|táng|phụng\s+tự)", re.I)


def extract_residence_from_note(ghi_chu: str, nam_mat: str, ngay_mat: str, ngay_gio: str) -> str:
    if (nam_mat or "").strip() or (ngay_mat or "").strip():
        return ""
    gc = (ghi_chu or "").strip()
    if not gc:
        return ""

    # Cắt phần tiểu sử của chính nhân đinh (trước đoạn liệt kê con cái)
    bio = re.split(
        r"(?:ông\s*bà\s+(?:đã\s+)?sinh\s+được|vợ\s+chồng\s+(?:ông\s*bà\s+)?(?:sinh\s+được|có\s+\d+\s+con)|con\s+(?:của\s+)?ông[^:\n]{0,40}(?:gồm\s+có|là)\s*:|đã\s+có\s+\d+\s+con\s*:)",
        gc,
        maxsplit=1,
        flags=re.I,
    )[0]

    # Nếu bản thân đã mất trong tiểu sử thì không điền 'Nơi ở hiện tại'
    if re.search(r"(?:mất\s+(?:năm|ngày|lúc|khi|ở\s+tuổi)|chết\s+lúc|hưởng\s+(?:thọ|dương)|hy\s+sinh)", bio, re.I):
        return ""
    if (ngay_gio or "").strip():
        return ""

    for pat in RESIDENCE_PATTERNS:
        m = pat.search(bio)
        if not m:
            continue
        raw = m.group(1).strip()
        raw = NOISE_SPLIT.split(raw)[0].strip()
        raw = re.sub(r"\s+(?:và|với|cùng)\s*$", "", raw, flags=re.I).strip(",.;:- ")
        if not raw or len(raw) < 3:
            continue
        if TOMB_WORDS.search(raw):
            continue
        # Loại bỏ các cụm chung chung không phải địa danh
        if re.match(r"^(?:cùng\s+quê|quê\s+nhà|quê|đây|đó|nhà)\.?$", raw, re.I):
            continue
        return raw[:120]
    return ""


def main():
    bak_dir = pathlib.Path("backups")
    bak_dir.mkdir(exist_ok=True)
    bak = bak_dir / f"Danh_Sach_Nhan_Dinh_Ho_Bach_addr_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    shutil.copy2(svc.EXCEL_PATH, bak)
    print("Backup created:", bak)

    wb = openpyxl.load_workbook(svc.EXCEL_PATH)
    ws = wb["Toàn bộ nhân đinh"]

    updated = []
    for r in range(5, ws.max_row + 1):
        ho_ten = str(ws.cell(r, 5).value or "").strip()
        if not ho_ten:
            continue
        existing_addr = str(ws.cell(r, 20).value or "").strip()
        if existing_addr:
            continue

        stt = ws.cell(r, 1).value
        nam_mat = str(ws.cell(r, 9).value or "").strip()
        ngay_gio = str(ws.cell(r, 10).value or "").strip()
        ghi_chu = str(ws.cell(r, 15).value or "").strip()
        ngay_mat = str(ws.cell(r, 17).value or "").strip()

        addr = extract_residence_from_note(ghi_chu, nam_mat, ngay_mat, ngay_gio)
        if addr:
            ws.cell(r, 20).value = addr
            updated.append((stt, ho_ten, addr))

    wb.save(svc.EXCEL_PATH)
    print(f"Updated dia_chi for {len(updated)} people:")
    for stt, name, addr in updated:
        print(f"  #{stt} {name} => {addr}")

    # Đồng bộ lại Gia_Pha_Public.html và index.html (giữ nguyên deathDays hiện có trên index.html)
    idx_path = pathlib.Path("index.html")
    idx_txt = idx_path.read_text(encoding="utf-8")
    m_d = re.search(r"const deathDays = \[.*?\];", idx_txt, re.S)

    svc.export_public_html(excel_path=svc.EXCEL_PATH, output_path=svc.PUBLIC_HTML_PATH, hide_private=False)
    pub_txt = pathlib.Path(svc.PUBLIC_HTML_PATH).read_text(encoding="utf-8")
    new_idx = re.sub(r"const deathDays = \[.*?\];", lambda _: m_d.group(0), pub_txt, count=1, flags=re.S) if m_d else pub_txt
    idx_path.write_text(new_idx, encoding="utf-8")

    people = json.loads(re.search(r"const people = (\[.*?\]);", new_idx, re.S).group(1))
    has_addr = sum(1 for p in people if (p.get("dia_chi") or "").strip())
    print(f"Total people in index.html: {len(people)} | With dia_chi: {has_addr}")


if __name__ == "__main__":
    main()
