"""產生「模擬」檢測報告 PDF，用來測試程式是否能正常運作。

注意：這些 PDF 是依照一般 3D 檢測報告的格式自行模擬的，數值都是假的，
版面也不一定與您實際的報告相同。請用您真正的報告 PDF 再測試一次。

產生的檔案（放在 samples 資料夾）：
- sample_text_report.pdf     有文字層（可直接複製文字）
- sample_scanned_report.pdf  掃描圖片版（沒有文字層，需要 OCR）

執行方式：  .venv\\Scripts\\python.exe tools\\make_sample_pdfs.py
"""
from __future__ import annotations

import random
from pathlib import Path

import pymupdf as fitz

OUT = Path(__file__).resolve().parent.parent / "samples"
FONT = "helv"


def text(page, x, y, s, size=9, right=False, bold=False):
    font = "hebo" if bold else FONT
    if right:
        x -= fitz.get_text_length(s, fontname=font, fontsize=size)
    page.insert_text((x, y), s, fontsize=size, fontname=font)


def header(page, title, page_no):
    text(page, 40, 30, "3D Inspection Report  -  Part: DEMO-001", 8)
    text(page, 555, 30, f"Page {page_no}", 8, right=True)
    text(page, 40, 60, title, 13, bold=True)


def gdt_page(page, rnd, fai_rows):
    text(page, 40, 90, "GDT", 11, bold=True)
    cols = [("Name", 40, False), ("Control", 150, False), ("Nominal", 290, True),
            ("Actual", 350, True), ("Tol +", 400, True), ("Tol -", 450, True),
            ("Deviation", 510, True), ("Pass", 555, True)]
    y = 110
    for name, x, right in cols:
        text(page, x, y, name, 9, right=right, bold=True)
    for label, control, nominal in fai_rows:
        y += 16
        actual = nominal + rnd.uniform(-0.05, 0.05)
        dev = actual - nominal
        vals = [label, control, f"{nominal:.3f}", f"{actual:.3f}", "0.050", "-0.050",
                f"{dev:.3f}", "OK"]
        for (name, x, right), v in zip(cols, vals):
            text(page, x, y, v, 9, right=right)


def tags_rows(rnd, n):
    rows = [("Min", rnd.uniform(-0.3, -0.1)), ("Max", rnd.uniform(0.1, 0.3))]
    rows += [(f"T{i:03d}", rnd.uniform(-0.2, 0.2)) for i in range(1, n + 1)]
    return rows


def tags_table(page, rows, y, with_header=True):
    cols = [("Name", 40, False), ("Dev(3D)", 200, True), ("Dev X", 270, True),
            ("Dev Y", 340, True), ("Dev Z", 410, True)]
    if with_header:
        for name, x, right in cols:
            text(page, x, y, name, 9, right=right, bold=True)
    for name, d in rows:
        y += 15
        vals = [name, f"{d:.4f}", f"{d * 0.5:.4f}", f"{d * 0.3:.4f}", f"{d * 0.8:.4f}"]
        for (cn, x, right), v in zip(cols, vals):
            text(page, x, y, v, 9, right=right)


def build_text_pdf(path: Path):
    rnd = random.Random(7)
    doc = fitz.open()
    pno = 0

    def new_page():
        nonlocal pno
        pno += 1
        return doc.new_page(width=595, height=842)

    # 封面（不屬於任何 RAW DATA 區塊）
    p = new_page()
    text(p, 40, 120, "3D Inspection Report", 22, bold=True)
    text(p, 40, 150, "Part: DEMO-001    Date: 2026-12-01", 11)

    titles = ["RAW DATA FAI 3.1,4.1.txt(1)", "RAW DATA FAI 3.1, 4.1 .TXT (2)"]
    for title in titles:
        p = new_page()
        header(p, title, pno)
        gdt_page(p, rnd, [("FAI 3.1", "Position", 12.500), ("FAI 4.1", "Flatness", 0.000),
                          ("Plane 3", "Profile", 0.000)])
        p = new_page()
        header(p, title, pno)
        text(p, 40, 90, "Whole deviation", 12, bold=True)
        text(p, 40, 110, "Tags", 10, bold=True)
        tags_table(p, tags_rows(rnd, 8), 130)

    # 第三個區塊：標題只出現一次，Tags 表格跨頁（第二頁沒有表頭）
    title = "raw data fai 7.2.txt(3)"
    p = new_page()
    header(p, title, pno)
    gdt_page(p, rnd, [("Circle 1", "Diameter", 8.000), ("Circle 2", "Diameter", 8.000)])
    p = new_page()
    text(p, 40, 30, "3D Inspection Report  -  Part: DEMO-001", 8)
    text(p, 40, 60, "Whole deviation", 12, bold=True)
    text(p, 40, 80, "Tags", 10, bold=True)
    rows = tags_rows(rnd, 60)
    tags_table(p, rows[:46], 100)
    p = new_page()
    text(p, 40, 30, "3D Inspection Report  -  Part: DEMO-001", 8)
    tags_table(p, rows[46:], 45, with_header=False)

    # 第四個區塊：標題沒有 PCS 括號 → 應標示「待確認」
    title = "RAW DATA FAI 8.1.txt"
    p = new_page()
    header(p, title, pno)
    gdt_page(p, rnd, [("Line 1", "Straightness", 0.000)])
    text(p, 40, 200, "Whole deviation", 12, bold=True)
    tags_table(p, tags_rows(rnd, 3), 220)

    doc.save(path)
    return doc.page_count


def build_scanned_pdf(src: Path, path: Path, dpi=150):
    """把文字版 PDF 轉成「只有圖片」的 PDF，模擬掃描檔。"""
    src_doc = fitz.open(src)
    out = fitz.open()
    for page in src_doc:
        pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY)
        new = out.new_page(width=page.rect.width, height=page.rect.height)
        new.insert_image(new.rect, stream=pix.tobytes("png"))
    out.save(path)


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    text_pdf = OUT / "sample_text_report.pdf"
    n = build_text_pdf(text_pdf)
    build_scanned_pdf(text_pdf, OUT / "sample_scanned_report.pdf")
    print(f"已產生 {n} 頁的模擬報告：")
    print(" ", text_pdf)
    print(" ", OUT / "sample_scanned_report.pdf")
