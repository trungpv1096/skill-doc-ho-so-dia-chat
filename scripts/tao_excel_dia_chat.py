"""Dựng file Excel hồ sơ địa chất (mẫu ETABS Tool, tab Hồ sơ địa chất) từ file JSON số liệu đã trích.

Chạy bằng Python của ETABS Tool:
  & "D:\\Tools\\etabs_tool\\.venv\\Scripts\\python.exe" tao_excel_dia_chat.py "<so_lieu.json>" "<file ra.xlsx>"

JSON (xem mau-vi-du.json):
  project, source               : tên dự án, tên file KSĐC gốc
  layers  { số hiệu: {...} }    : name, kind (s/c), soil (khóa Bảng 2 TCVN 9362), g, gs, c2, phi2, c1, phi1,
                                  E, Ee, cu, il, sand (tho/min/bui – chỉ đất rời), special (""/fill/peat), color
                                  φ ghi số độ hoặc chuỗi "22°41'"; giá trị null = KHÔNG ĐỌC ĐƯỢC / không có.
  holes   [ {...} ]             : name, top (cao độ miệng), gw (cao độ MNN hoặc null), note,
                                  layers [[số hiệu, cao độ đáy], ...] từ trên xuống,
                                  spt: [N, ...] (kèm spt_z0, spt_step) hoặc [[độ sâu, N], ...]; N null = không đọc được
  checks  [ {...} ]             : muc, gia_tri, nguon, trang, trang_thai (OK / SUY LUẬN / GIẢ ĐỊNH /
                                  KHÔNG ĐỌC ĐƯỢC / THIẾU), ghi_chu  -> sheet KiemTra

Kết quả: file Excel đọc lại được bằng tool (kiểm tra khứ hồi) + sheet KiemTra đặt đầu tiên.
Giá trị null KHÔNG được thay bằng số nào: ô để trống và tự thêm vào KiemTra với trạng thái KHÔNG ĐỌC ĐƯỢC.
"""
import json
import re
import sys

TOOL = r"D:\Tools\etabs_tool"
sys.path.insert(0, TOOL)
from etabs_tool.core import geo as G  # noqa: E402

NUM_ATTRS = ["g", "gs", "c2", "phi2", "c1", "phi1", "E", "Ee", "cu", "il"]
NEED_FDN = {"g": "γ", "c2": "cII", "phi2": "φII", "E": "E"}
LABEL = {"g": "γ", "gs": "γ'", "c2": "cII", "phi2": "φII", "c1": "cI", "phi1": "φI", "E": "E", "Ee": "Ee",
         "cu": "cu", "il": "IL"}


def deg(v):
    """22.68 / "22°41'" / "22°41" / "5°00'" -> độ thập phân; None giữ None."""
    if v is None or isinstance(v, (int, float)):
        return v
    m = re.match(r"\s*(\d+(?:[.,]\d+)?)\s*°\s*(\d+(?:[.,]\d+)?)?\s*'?\s*$", str(v))
    if not m:
        raise ValueError(f"góc không đọc được: {v!r}")
    d = float(m.group(1).replace(",", "."))
    mi = float((m.group(2) or "0").replace(",", "."))
    return round(d + mi / 60.0, 2)


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    src, out = sys.argv[1], sys.argv[2]
    data = json.load(open(src, encoding="utf-8"))
    checks = list(data.get("checks", []))
    lib = {}
    for code, d in data["layers"].items():
        d = dict(d)
        for a in ("phi1", "phi2"):
            if a in d:
                d[a] = deg(d[a])
        for a in NUM_ATTRS:
            if a in d and d[a] is None:
                checks.append({"muc": f"Lớp {code} – {LABEL[a]}", "gia_tri": "", "nguon": data.get("source", ""),
                               "trang": "", "trang_thai": "KHÔNG ĐỌC ĐƯỢC",
                               "ghi_chu": "Ô để trống – nhập tay sau khi đối chiếu hồ sơ gốc"})
        for a, t in NEED_FDN.items():
            if not d.get(a):
                checks.append({"muc": f"Lớp {code} – {t}", "gia_tri": "", "nguon": "", "trang": "",
                               "trang_thai": "THIẾU", "ghi_chu": "Móng đơn cần chỉ tiêu này"})
        d = {k: v for k, v in d.items() if v is not None}
        d["code"] = code
        lib[code] = d

    holes = []
    for hd in data["holes"]:
        lays = []
        for code, bottom in hd["layers"]:
            if code not in lib:
                raise SystemExit(f"{hd['name']}: số hiệu lớp '{code}' chưa khai ở mục layers")
            x = dict(lib[code])
            x["bottom"] = bottom
            lays.append(G.GeoLayer.from_dict(x))
        spt, raw = [], hd.get("spt", [])
        auto = bool(raw) and not isinstance(raw[0], (list, tuple))
        z0, step = float(hd.get("spt_z0", 2.0)), float(hd.get("spt_step", 2.0))
        for i, v in enumerate(raw):
            z, n = (z0 + i * step, v) if auto else (v[0], v[1])
            if n is None:
                checks.append({"muc": f"{hd['name']} – SPT ở {z:g} m", "gia_tri": "", "nguon": data.get("source", ""),
                               "trang": "", "trang_thai": "KHÔNG ĐỌC ĐƯỢC", "ghi_chu": "Bỏ điểm này – nhập tay nếu đọc được"})
                auto = False                         # thiếu điểm giữa chừng -> không dùng độ sâu tự động
                continue
            spt.append((float(z), float(n)))
        gw = hd.get("gw")
        holes.append(G.GeoHole(hd["name"], float(hd.get("top", 0.0)), gw is not None, float(gw or 0.0), lays, spt,
                               auto, z0, step, hd.get("note", "")))
    prj = G.GeoProject(data.get("project", ""), holes, f"Nguồn: {data.get('source', '')}")

    for h in prj.holes:
        for e in h.check() + h.check_fdn() + h.check_pile():
            checks.append({"muc": h.name, "gia_tri": "", "nguon": "kiểm tra của tool", "trang": "",
                           "trang_thai": "THIẾU", "ghi_chu": e})
    G.export_xlsx(prj, out)

    # sheet KiemTra (tool không đọc sheet này) – đặt đầu tiên
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = load_workbook(out)
    ws = wb.create_sheet("KiemTra", 0)
    ws.append(["LƯU Ý: số liệu trích tự động từ hồ sơ KSĐC – người dùng phải đối chiếu lại với hồ sơ gốc trước khi dùng. "
               "Ô trống = không có / không đọc được, KHÔNG tự điền."])
    ws.append([f"Hồ sơ gốc: {data.get('source', '')}"])
    ws.append([])
    head = ["STT", "Mục", "Giá trị", "Nguồn", "Trang", "Trạng thái", "Ghi chú"]
    ws.append(head)
    fills = {"OK": "E2EFDA", "SUY LUẬN": "FFF2CC", "GIẢ ĐỊNH": "FFF2CC", "KHÔNG ĐỌC ĐƯỢC": "F8CBAD", "THIẾU": "F8CBAD"}
    for i, c in enumerate(checks, 1):
        ws.append([i, c.get("muc", ""), c.get("gia_tri", ""), c.get("nguon", ""), c.get("trang", ""),
                   c.get("trang_thai", ""), c.get("ghi_chu", "")])
        f = fills.get(str(c.get("trang_thai", "")).upper())
        if f:
            ws.cell(ws.max_row, 6).fill = PatternFill("solid", fgColor=f)
    ws["A1"].font = Font(bold=True, color="C00000")
    for c in range(1, len(head) + 1):
        ws.cell(4, c).font = Font(bold=True)
        ws.cell(4, c).fill = PatternFill("solid", fgColor="DDEBF7")
    for col, w in zip("ABCDEFG", (6, 34, 16, 30, 8, 16, 70)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=5):
        row[6].alignment = Alignment(wrap_text=True, vertical="top")
    wb.active = 0
    wb.save(out)

    back, warn = G.import_xlsx(out)
    assert [h.name for h in back.holes] == [h.name for h in prj.holes]
    for a, b in zip(prj.holes, back.holes):
        assert len(a.layers) == len(b.layers) and len(a.spt) == len(b.spt), a.name
        for x, y in zip(a.layers, b.layers):
            assert x.code == y.code and abs(x.bottom - y.bottom) < 1e-9
    print(f"Đã ghi: {out}")
    for h in back.holes:
        print(f"  {h.name}: miệng {h.top:g} m, MNN {h.e_gw:g} m" if h.gw_on else f"  {h.name}: miệng {h.top:g} m, không MNN",
              f"| {len(h.layers)} lớp | {len(h.spt)} điểm SPT")
    print("Tool đọc lại – cảnh báo:", warn or "không")
    bad = [c for c in checks if str(c.get("trang_thai", "")).upper() in ("KHÔNG ĐỌC ĐƯỢC", "THIẾU")]
    print(f"Mục cần người dùng xử lý (KHÔNG ĐỌC ĐƯỢC / THIẾU): {len(bad)}")
    for c in bad:
        print(f"  - {c['muc']}: {c.get('ghi_chu', '')}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
