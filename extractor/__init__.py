"""FAI / SPC 檢測報告 PDF 資料擷取。"""
from __future__ import annotations

import pandas as pd

from .parser import DEFAULT_CONF_THRESHOLD, parse_document
from .pdf_reader import read_pdf

BLOCK_COLUMNS = ["PDF 檔名", "區塊編號", "RAW DATA 標題（辨識）", "FAI（可修正，逗號分隔）",
                 "PCS（可修正）", "起始頁", "結束頁", "包含頁碼", "辨識來源", "Actual 筆數",
                 "Tags 筆數", "辨識狀態", "說明"]
ACTUAL_COLUMNS = ["PDF 檔名", "區塊編號", "PDF 頁碼", "列序/項目", "表格中的 FAI", "Actual value",
                  "原始辨識文字", "辨識來源", "OCR 信心", "辨識狀態", "說明"]
TAG_COLUMNS = ["PDF 檔名", "區塊編號", "PDF 頁碼", "Tag 名稱", "Dev(3D)", "原始辨識文字",
               "辨識來源", "OCR 信心", "辨識狀態", "說明"]


def extract_pdf(file_name: str, pdf_bytes: bytes, force_ocr: bool = False,
                conf_threshold: float = DEFAULT_CONF_THRESHOLD, progress=None,
                use_cache: bool = True) -> dict:
    """擷取一份 PDF，回傳 blocks / actual / tags 三個 DataFrame 與每頁的辨識來源。"""
    pages = read_pdf(pdf_bytes, force_ocr=force_ocr, progress=progress, use_cache=use_cache)
    res = parse_document(file_name, pages, conf_threshold=conf_threshold)
    blocks = pd.DataFrame(res["blocks"], columns=BLOCK_COLUMNS)
    actual = pd.DataFrame(res["actual"], columns=ACTUAL_COLUMNS)
    tags = pd.DataFrame(res["tags"], columns=TAG_COLUMNS)
    return {"blocks": blocks, "actual": actual, "tags": tags,
            "page_sources": res["page_sources"]}
