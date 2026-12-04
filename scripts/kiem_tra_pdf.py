"""Kiểm tra PDF hồ sơ địa chất: trang nào có lớp chữ, trang nào là ảnh scan; render trang ra PNG để đọc.

Chạy bằng Python của MarkItDown (có pdfplumber + pypdfium2):
  & "$env:USERPROFILE\\Tools\\markitdown-env\\Scripts\\python.exe" kiem_tra_pdf.py "<file.pdf>" "<thư mục scratchpad>"
      [--pages 21-22,28] [--dpi 150]

Không có --pages: chỉ liệt kê trang (khổ giấy, số ký tự chữ, dòng đầu) và đánh dấu trang nghi là scan.
Có --pages: render các trang đó ra <thư mục>/p<số trang>.png (đánh số theo trang PDF, bắt đầu từ 1).
"""
import argparse
import os
import sys

import pdfplumber
import pypdfium2 as pdfium

SCAN_CHARS = 40          # ít hơn số ký tự này -> trang nghi là ảnh scan (không có lớp chữ)


def page_list(spec: str, n: int) -> list[int]:
    out = []
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        a, _, b = part.partition("-")
        lo, hi = int(a), int(b or a)
        out += [p for p in range(lo, hi + 1) if 1 <= p <= n]
    return out


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("outdir")
    ap.add_argument("--pages", default="")
    ap.add_argument("--dpi", type=int, default=150)
    a = ap.parse_args()
    os.makedirs(a.outdir, exist_ok=True)

    with pdfplumber.open(a.pdf) as pdf:
        n = len(pdf.pages)
        if not a.pages:
            scan = []
            print(f"Tổng {n} trang. Cột: trang | khổ (pt) | số ký tự chữ | dòng đầu")
            for i, pg in enumerate(pdf.pages, 1):
                t = pg.extract_text() or ""
                k = len(t.strip())
                flag = "  <-- KHÔNG CÓ LỚP CHỮ (scan hoặc bản vẽ) -> đọc bằng ảnh trang" if k < SCAN_CHARS else ""
                if flag:
                    scan.append(i)
                head = t.strip().replace("\n", " | ")[:110]
                print(f"{i:>3} | {round(pg.width)}x{round(pg.height)} | {k:>5} | {head}{flag}")
            print(f"\nTrang không có lớp chữ (phải đọc bằng ảnh): {scan if scan else 'không có'}")
            if n and len(scan) > n / 2:
                print("CẢNH BÁO: phần lớn file là ảnh scan -> phải đọc bằng ảnh trang; chỗ mờ ghi KHÔNG ĐỌC ĐƯỢC.")
            return 0

    doc = pdfium.PdfDocument(a.pdf)
    for p in page_list(a.pages, len(doc)):
        img = doc[p - 1].render(scale=a.dpi / 72).to_pil()
        path = os.path.join(a.outdir, f"p{p}.png")
        img.save(path)
        print(f"trang {p}: {path} ({img.width}x{img.height} px)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
