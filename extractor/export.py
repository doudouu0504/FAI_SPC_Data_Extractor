"""把（人工修正後的）區塊、Actual value、Tags Dev(3D) 與 SPC 組合成最終輸出表，
並產生 Review 清單、Excel 與 CSV。

Actual value 與 Tags Dev(3D) 分開輸出，不做一對一配對。
"""
from __future__ import annotations

import io
import re
import zipfile

import pandas as pd

from .parser import (NA_DISPLAY, STATUS_OK, STATUS_PENDING, STATUS_UNSURE, UNKNOWN, is_na,
                     parse_number)


def _value(text: str):
    """匯出用的數值：數字、"N/A"（PDF 上就是 N/A），或 None（無法辨識）。"""
    if is_na(text):
        return NA_DISPLAY, None
    value, err = parse_number(text)
    if value == 0:
        value = 0.0          # PDF 上的 -0.0000 顯示為 0
    return value, err


CONFIRMED_COL = "人工確認"


def split_fai(text) -> list[str]:
    if text is None or (isinstance(text, float) and pd.isna(text)):
        return []
    return [x.strip() for x in re.split(r"[,，;；、/\s]+", str(text)) if x.strip()]


def _s(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return str(v).strip()


# 依 FAI 自動帶入的 SPC（使用者仍可在畫面上修改）。
# 有小數的鍵（5.1）要完全相同；沒有小數的鍵（25）只比對整數部分，所以 25、25.2 都會帶入 X。
DEFAULT_SPC = {"24": "W", "25": "X", "35": "AH", "5.1": "D", "5.2": "D", "6.1": "E", "6.2": "E"}


def default_spc(fai: str) -> str:
    fai = str(fai).strip()
    if fai in DEFAULT_SPC:
        return DEFAULT_SPC[fai]
    major = re.match(r"\d+", fai)
    return DEFAULT_SPC.get(major.group(), "") if major and "." not in major.group() else ""


def fai_list_for_file(blocks: pd.DataFrame, actual: pd.DataFrame, file_name: str) -> list[str]:
    """這份 PDF 需要輸入 SPC 的所有 FAI（依辨識順序）。"""
    seen: list[str] = []
    for v in blocks.loc[blocks["PDF 檔名"] == file_name, "FAI（可修正，逗號分隔）"]:
        for f in split_fai(v):
            if f not in seen:
                seen.append(f)
    if not actual.empty:
        for v in actual.loc[actual["PDF 檔名"] == file_name, "表格中的 FAI"]:
            for f in split_fai(v):
                if f not in seen:
                    seen.append(f)
    return seen


def _fai_and_spc(file_name: str, row_fai: str, group: list[str], spc: dict):
    """回傳 (FAI 或群組文字, SPC 文字, 問題清單)。"""
    issues = []
    if row_fai:
        fais = [row_fai]
        fai_text = row_fai
        if group and row_fai not in group:
            issues.append(f"表格中的 FAI {row_fai} 不在 RAW DATA 群組（{','.join(group)}）中")
    elif group:
        fais = group
        fai_text = group[0] if len(group) == 1 else "群組：" + ",".join(group)
    else:
        return UNKNOWN, UNKNOWN, ["FAI 待確認"]

    values = [(_s(spc.get((file_name, f), ""))) for f in fais]
    missing = [f for f, v in zip(fais, values) if not v]
    if missing:
        issues.append("SPC 尚未輸入（FAI " + ",".join(missing) + "）")
    if len(fais) == 1:
        spc_text = values[0] or UNKNOWN
    else:
        spc_text = " / ".join(f"{f}={v or UNKNOWN}" for f, v in zip(fais, values))
    return fai_text, spc_text, issues


def _final_status(base_status: str, base_note: str, confirmed: bool, value_err: str | None,
                  edited: bool, extra: list[str]) -> tuple[str, str]:
    notes = []
    if value_err:
        status = STATUS_PENDING
        notes.append(value_err)
    elif confirmed:
        status = STATUS_OK
        notes.append("已人工確認" + ("（數值已修正）" if edited else ""))
    else:
        status = base_status or STATUS_OK
        if base_note:
            notes.append(base_note)
        if edited:
            notes.append("數值已人工修正，尚未勾選人工確認")
            if status == STATUS_OK:
                status = STATUS_UNSURE
    if extra:
        status = STATUS_PENDING
        notes.extend(extra)
    return status, "；".join(notes)


def build_outputs(blocks: pd.DataFrame, actual: pd.DataFrame, tags: pd.DataFrame,
                  spc: dict) -> dict[str, pd.DataFrame]:
    blk = {}
    for _, b in blocks.iterrows():
        blk[(b["PDF 檔名"], int(b["區塊編號"]))] = b

    def block_info(file_name, block_id):
        b = blk.get((file_name, int(block_id)))
        if b is None:
            return [], "", ""
        return (split_fai(b["FAI（可修正，逗號分隔）"]), _s(b["PCS（可修正）"]),
                _s(b["RAW DATA 標題（辨識）"]))

    # 同一份 PDF 內 PCS 編號重複（例如每份報告標題都是 (1)）→ 待確認
    from collections import Counter
    _pcs_count = Counter((b["PDF 檔名"], _s(b["PCS（可修正）"])) for _, b in blocks.iterrows()
                         if _s(b["PCS（可修正）"]))
    dup_pcs = {k for k, n in _pcs_count.items() if n > 1}

    # ---------------- Actual Values
    act_out, act_review = [], []
    for _, r in actual.iterrows():
        group, pcs, title = block_info(r["PDF 檔名"], r["區塊編號"])
        extra = []
        if not pcs:
            extra.append("PCS 待確認")
        elif (r["PDF 檔名"], pcs) in dup_pcs:
            extra.append(f"PCS {pcs} 重複，待確認")
        fai_text, spc_text, issues = _fai_and_spc(r["PDF 檔名"], _s(r["表格中的 FAI"]), group, spc)
        row_extra = [x for x in issues if x.startswith("表格中的 FAI")]
        extra += [x for x in issues if x not in row_extra]
        value, err = _value(_s(r["Actual value"]))
        edited = _s(r["Actual value"]) != _s(r.get("_原始數值", r["Actual value"]))
        args = (r["辨識狀態"], _s(r["說明"]), bool(r.get(CONFIRMED_COL)), err, edited)
        status, note = _final_status(*args, row_extra + extra)
        act_review.append(_final_status(*args, row_extra)[0] != STATUS_OK)
        act_out.append({
            "PDF 檔名": r["PDF 檔名"],
            "PCS": pcs or UNKNOWN,
            "FAI 或 RAW DATA FAI 群組": fai_text,
            "SPC": spc_text,
            "列序/項目": _s(r["列序/項目"]),
            "Actual value": value,
            "Actual value（原始文字）": _s(r["Actual value"]),
            "PDF 頁碼": int(r["PDF 頁碼"]),
            "RAW DATA 標題": title,
            "辨識來源": r["辨識來源"],
            "辨識狀態": status,
            "說明": note,
        })

    # ---------------- Tags Dev(3D)
    tag_out, tag_review, tag_blocks = [], [], []
    for _, r in tags.iterrows():
        group, pcs, title = block_info(r["PDF 檔名"], r["區塊編號"])
        extra = []
        if not pcs:
            extra.append("PCS 待確認")
        elif (r["PDF 檔名"], pcs) in dup_pcs:
            extra.append(f"PCS {pcs} 重複，待確認")
        fai_text, spc_text, issues = _fai_and_spc(r["PDF 檔名"], "", group, spc)
        extra += issues
        row_extra = [] if _s(r["Tag 名稱"]) else ["Tag 名稱空白"]
        value, err = _value(_s(r["Dev(3D)"]))
        edited = _s(r["Dev(3D)"]) != _s(r.get("_原始數值", r["Dev(3D)"]))
        args = (r["辨識狀態"], _s(r["說明"]), bool(r.get(CONFIRMED_COL)), err, edited)
        status, note = _final_status(*args, row_extra + extra)
        tag_review.append(_final_status(*args, row_extra)[0] != STATUS_OK)
        tag_blocks.append(int(r["區塊編號"]))
        tag_out.append({
            "PDF 檔名": r["PDF 檔名"],
            "PCS": pcs or UNKNOWN,
            "FAI 或 RAW DATA FAI 群組": fai_text,
            "SPC（或 SPC 群組）": spc_text,
            "Tag 名稱": _s(r["Tag 名稱"]) or UNKNOWN,
            "Dev(3D)": value,
            "Dev(3D)（原始文字）": _s(r["Dev(3D)"]),
            "PDF 頁碼": int(r["PDF 頁碼"]),
            "RAW DATA 標題": title,
            "辨識來源": r["辨識來源"],
            "辨識狀態": status,
            "說明": note,
        })

    act_df = pd.DataFrame(act_out, columns=[
        "PDF 檔名", "PCS", "FAI 或 RAW DATA FAI 群組", "SPC", "列序/項目", "Actual value",
        "Actual value（原始文字）", "PDF 頁碼", "RAW DATA 標題", "辨識來源", "辨識狀態", "說明"])
    tag_df = pd.DataFrame(tag_out, columns=[
        "PDF 檔名", "PCS", "FAI 或 RAW DATA FAI 群組", "SPC（或 SPC 群組）", "Tag 名稱", "Dev(3D)",
        "Dev(3D)（原始文字）", "PDF 頁碼", "RAW DATA 標題", "辨識來源", "辨識狀態", "說明"])

    # ---------------- Review
    review = []
    for _, b in blocks.iterrows():
        pcs = _s(b["PCS（可修正）"])
        fai = _s(b["FAI（可修正，逗號分隔）"])
        problems = []
        if int(b["區塊編號"]) == 0:
            problems.append("不屬於任何 RAW DATA 區塊（第一個標題之前）")
        if not pcs:
            problems.append("PCS 待確認")
        elif (b["PDF 檔名"], pcs) in dup_pcs:
            problems.append(f"PCS {pcs} 重複（同一份 PDF 有 {_pcs_count[(b['PDF 檔名'], pcs)]} 個區塊都是 PCS {pcs}）")
        if not fai:
            problems.append("FAI 待確認")
        if not bool(b.get(CONFIRMED_COL)):
            if int(b["Actual 筆數"]) == 0:
                problems.append("此區塊未擷取到 Actual value")
            if int(b["Tags 筆數"]) == 0:
                problems.append("此區塊未擷取到 Tags Dev(3D)")
            if "信心" in _s(b["說明"]):
                problems.append("標題 OCR 信心偏低")
        if problems:
            review.append({
                "PDF 檔名": b["PDF 檔名"], "PCS": pcs or UNKNOWN,
                "PDF 頁碼": _s(b["包含頁碼"]), "項目": "RAW DATA 區塊",
                "欄位名稱": "RAW DATA 標題 / FAI / PCS",
                "辨識到的內容": _s(b["RAW DATA 標題（辨識）"]),
                "狀態": STATUS_PENDING, "說明": "；".join(problems),
            })
    for f in sorted(set(blocks["PDF 檔名"])):
        for fai in fai_list_for_file(blocks, actual, f):
            if not _s(spc.get((f, fai), "")):
                review.append({
                    "PDF 檔名": f, "PCS": "", "PDF 頁碼": "", "項目": "SPC",
                    "欄位名稱": f"SPC（FAI {fai}）", "辨識到的內容": "",
                    "狀態": STATUS_PENDING, "說明": "尚未輸入 SPC",
                })
    # 數值本身需要確認的列（只缺 SPC / PCS / FAI 的列已在上面以區塊或 SPC 為單位列出，不重複列出）
    for df, flags, field, raw_col in (
            (act_df, act_review, "Actual value", "Actual value（原始文字）"),
            (tag_df, tag_review, "Dev(3D)", "Dev(3D)（原始文字）")):
        for (_, r), flag in zip(df.iterrows(), flags):
            if not flag:
                continue
            label = r["列序/項目"] if field == "Actual value" else r["Tag 名稱"]
            review.append({
                "PDF 檔名": r["PDF 檔名"], "PCS": r["PCS"], "PDF 頁碼": str(r["PDF 頁碼"]),
                "項目": field, "欄位名稱": f"{field}（{label}）",
                "辨識到的內容": r[raw_col], "狀態": r["辨識狀態"], "說明": r["說明"],
            })
    rev_df = pd.DataFrame(review, columns=["PDF 檔名", "PCS", "PDF 頁碼", "項目", "欄位名稱",
                                           "辨識到的內容", "狀態", "說明"])

    blocks_out = blocks.drop(columns=[c for c in blocks.columns if c.startswith("_")])
    return {"Actual Values": act_df, "Tags Dev(3D)": tag_df,
            WIDE_SHEET: wide_dev3d(tag_df, tag_blocks), "Review": rev_df,
            "RAW DATA 區塊": blocks_out}


WIDE_SHEET = "Dev(3D) 每個PCS一列"
WIDE_FIXED = ["PDF 檔名", "PCS", "FAI 或 RAW DATA FAI 群組", "SPC（或 SPC 群組）", "PDF 頁碼",
              "Tag 數", "辨識狀態", "說明"]


def wide_dev3d(tag_df: pd.DataFrame, block_ids: list[int]) -> pd.DataFrame:
    """每個 PCS（RAW DATA 區塊）一列，依 PDF 上的順序把每個 Tag 的 Dev(3D) 各放一欄。

    例如：PCS 1 | Min -0.0181 | Max 0.0341 | T001 0.0065 | … | T006 -0.0058
    （與 Tags Dev(3D) 工作表的數值相同，只是排列方式不同。）
    """
    order: list[str] = []
    rows: dict = {}
    for (_, r), bid in zip(tag_df.iterrows(), block_ids):
        key = (r["PDF 檔名"], bid)
        row = rows.get(key)
        if row is None:
            row = rows[key] = {
                "PDF 檔名": r["PDF 檔名"], "PCS": r["PCS"],
                "FAI 或 RAW DATA FAI 群組": r["FAI 或 RAW DATA FAI 群組"],
                "SPC（或 SPC 群組）": r["SPC（或 SPC 群組）"],
                "_pages": [], "_vals": {}, "_pending": [], "_unsure": [], "_other": set()}
        name, col, k = r["Tag 名稱"], r["Tag 名稱"], 2
        while col in row["_vals"]:          # 同一個 PCS 內 Tag 名稱重複時加上 #2、#3
            col, k = f"{name}#{k}", k + 1
        row["_vals"][col] = r["Dev(3D)"]
        if col not in order:
            order.append(col)
        if r["PDF 頁碼"] not in row["_pages"]:
            row["_pages"].append(r["PDF 頁碼"])
        if r["辨識狀態"] != STATUS_OK:
            note = _s(r["說明"])
            # 只缺 SPC / PCS 的情況不列成「某個 Tag 需確認」
            value_issue = [x for x in note.split("；") if x and not x.startswith(("SPC", "PCS"))]
            if value_issue:
                (row["_pending"] if r["辨識狀態"] == STATUS_PENDING else row["_unsure"]).append(col)
            else:
                row["_other"].update(x for x in note.split("；") if x)

    out, formulas, calc_cols = [], [], []
    for row in rows.values():
        calc = _fai_calcs(row["FAI 或 RAW DATA FAI 群組"], row["_vals"])
        for c in calc["cols"]:
            if c["col"] not in calc_cols:
                calc_cols.append(c["col"])
        if row["_pending"] or row["_other"]:
            status = STATUS_PENDING
        elif row["_unsure"]:
            status = STATUS_UNSURE
        else:
            status = STATUS_OK
        notes = []
        if row["_pending"]:
            notes.append("待確認的 Tag：" + "、".join(row["_pending"]))
        if row["_unsure"]:
            notes.append("辨識不確定的 Tag：" + "、".join(row["_unsure"]))
        notes += sorted(row["_other"])
        rec = {"PDF 檔名": row["PDF 檔名"], "PCS": row["PCS"],
               "FAI 或 RAW DATA FAI 群組": row["FAI 或 RAW DATA FAI 群組"],
               "SPC（或 SPC 群組）": row["SPC（或 SPC 群組）"],
               "PDF 頁碼": ",".join(str(p) for p in row["_pages"]),
               "Tag 數": len(row["_vals"]), "辨識狀態": status,
               "說明": "；".join(notes) + ("（詳細請看 Tags Dev(3D) 與 Review 工作表）" if notes else "")}
        rec["計算說明"] = calc["note"]
        for c in calc["cols"]:
            rec[c["col"]] = c["value"]
            if c["tags"]:
                formulas.append((len(out), c["col"], c["tags"], c["offset"], c["style"]))
        rec.update(row["_vals"])
        out.append(rec)
    calc_cols.sort(key=lambda c: float(re.search(r"\d+", c).group()))
    extra = (["計算說明"] + calc_cols) if calc_cols else []
    df = pd.DataFrame(out, columns=WIDE_FIXED + extra + order)
    # 匯出 Excel 時，這些儲存格改寫成公式（CSV / 預覽仍顯示計算結果）
    df.attrs["formulas"] = formulas
    return df


# ---------------- 依 FAI 計算的欄位（Dev(3D) 每個PCS一列）
# Min、Max 一律不計入。FAI 5 / 6 的小數 .1 = L 邊、.2 = R 邊（FAI 24 / 25 / 35 沒有左右邊）。
#   minors：適用的小數（None = 不看小數）；不在清單內的不計算（例如 FAI 5.6）
#   tags  ：使用的 Tag 編號範圍（含頭尾；None = 全部 Tag）
#   expect：預期 Tag 數（只用來在計算說明提醒，不影響計算）
#   style ："range" → =ROUND(2*MAX(ABS(N2:R2-0.015)),4)（陣列公式）
#           "list"  → =ROUND(2*MAX(ABS(S2-0.015),ABS(T2-0.015),…),4)
#           "tol"   → =IF(0.15="","",MAX(ABS(MAX(N2:AC2)-(0-(0.15/2)))*2,ABS(MIN(N2:AC2)-(0-(0.15/2)))*2))
FAI_CALC = {
    "5": {"minors": {"1", "2"}, "tags": (1, 5), "offset": 0.015, "style": "range"},
    "6": {"minors": {"1", "2"}, "tags": (6, 12), "offset": 0.015, "style": "list"},
    "24": {"minors": None, "tags": None, "tol": 0.15, "expect": 10, "style": "tol"},
    "25": {"minors": None, "tags": None, "tol": 0.15, "expect": 16, "style": "tol"},
    "35": {"minors": None, "tags": None, "tol": 0.15, "expect": 10, "style": "tol"},
}
SIDE_NOTE = {"1": "L邊", "2": "R邊"}


def _fai_major(fai: str) -> tuple[str, str]:
    m = re.match(r"\s*(\d+)(?:\.(\d+))?", fai)
    return (m.group(1), m.group(2) or "") if m else ("", "")


def _round_half_up(x: float, nd: int = 4) -> float:
    from decimal import ROUND_HALF_UP, Decimal
    return float(Decimal(repr(x)).quantize(Decimal(1).scaleb(-nd), rounding=ROUND_HALF_UP))


def _fai_calcs(fai_text: str, vals: dict) -> dict:
    """依 FAI 決定要新增哪些計算欄位、各用哪些 Tag。"""
    fais = split_fai(str(fai_text).replace("群組：", ""))
    targets = []
    for f in fais:
        major, minor = _fai_major(f)
        rule = FAI_CALC.get(major)
        if rule and (rule["minors"] is None or minor in rule["minors"]) \
                and major not in (t[0] for t in targets):
            targets.append((major, minor))
    if not targets:
        return {"cols": [], "note": ""}

    def tag_no(col: str):
        m = re.match(r"T0*(\d+)", col)
        return int(m.group(1)) if m else None

    cols, notes = [], []
    for major, minor in targets:
        rule = FAI_CALC[major]
        lo, hi = rule["tags"] or (1, 10 ** 6)
        tags = sorted((c for c in vals if tag_no(c) is not None and lo <= tag_no(c) <= hi),
                      key=lambda c: (tag_no(c), c))
        nums = [c for c in tags if isinstance(vals[c], (int, float)) and not pd.isna(vals[c])]
        label = f"FAI {major}" + (f".{minor}" if minor else "") \
            + (f"（{SIDE_NOTE[minor]}）" if rule["minors"] and minor in SIDE_NOTE else "")
        if not nums:
            note, value = f"{label}：沒有可計算的 Tag", None
        else:
            note = f"{label}：{nums[0]}~{nums[-1]}（{len(nums)} 個）"
            xs = [vals[c] for c in nums]
            if rule["style"] == "tol":
                center = 0 - rule["tol"] / 2
                value = round(max(abs(max(xs) - center) * 2, abs(min(xs) - center) * 2), 10)
            else:
                value = _round_half_up(2 * max(abs(x - rule["offset"]) for x in xs))
        if rule["tags"]:
            missing = [f"T{n:03d}" for n in range(lo, hi + 1)
                       if not any(tag_no(c) == n for c in nums)]
            if missing:
                note += "，缺 " + "、".join(missing)
        if rule.get("expect") and len(nums) != rule["expect"]:
            note += f"，預期 {rule['expect']} 個 Tag，請確認"
        skipped = [c for c in tags if c not in nums]
        if skipped:
            note += "，非數值未計入：" + "、".join(skipped)
        notes.append(note)
        cols.append({"col": f"FAI {major} 計算值", "value": value, "tags": nums,
                     "offset": rule.get("offset", rule.get("tol")), "style": rule["style"]})
    return {"cols": cols, "note": "；".join(notes)}


def to_excel_bytes(sheets: dict[str, pd.DataFrame]) -> bytes:
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.formula import ArrayFormula

    yellow = PatternFill("solid", fgColor="FFF2CC")
    orange = PatternFill("solid", fgColor="FCE4D6")
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.font = Font(bold=True)
            col_idx = {c: i for i, c in enumerate(df.columns, start=1)}
            for row_i, out_col, tag_cols, offset, style in df.attrs.get("formulas", []):
                r = row_i + 2
                idx = [col_idx[c] for c in tag_cols]
                cell = ws.cell(row=r, column=col_idx[out_col])
                contiguous = idx == list(range(idx[0], idx[0] + len(idx)))
                if style == "tol":
                    if contiguous:
                        args = f"{get_column_letter(idx[0])}{r}:{get_column_letter(idx[-1])}{r}"
                    else:
                        args = ",".join(f"{get_column_letter(i)}{r}" for i in idx)
                    t, c = f"{offset:g}", f"(0-({offset:g}/2))"
                    cell.value = (f'=IF({t}="","",MAX(ABS(MAX({args})-{c})*2,'
                                  f'ABS(MIN({args})-{c})*2))')
                elif style == "range" and contiguous:
                    rng = f"{get_column_letter(idx[0])}{r}:{get_column_letter(idx[-1])}{r}"
                    text = f"=ROUND(2*MAX(ABS({rng}-{offset:g})),4)"
                    # 範圍內做 ABS 需要陣列公式（等同 Ctrl+Shift+Enter），否則舊版 Excel 會算錯
                    cell.value = ArrayFormula(cell.coordinate, text)
                else:
                    terms = ",".join(f"ABS({get_column_letter(i)}{r}-{offset:g})" for i in idx)
                    cell.value = f"=ROUND(2*MAX({terms}),4)"
                cell.number_format = "0.0000"
            status_col = None
            for i, col in enumerate(df.columns, start=1):
                width = max([len(str(col))] + [len(str(v)) for v in df[col].head(200)]) + 2
                ws.column_dimensions[get_column_letter(i)].width = min(max(width, 8), 60)
                if col in ("辨識狀態", "狀態"):
                    status_col = i
            if status_col:
                for row in range(2, len(df) + 2):
                    v = ws.cell(row=row, column=status_col).value
                    fill = orange if v == STATUS_PENDING else yellow if v == STATUS_UNSURE else None
                    if fill:
                        for c in range(1, len(df.columns) + 1):
                            ws.cell(row=row, column=c).fill = fill
    return buf.getvalue()


def to_csv_bytes(df: pd.DataFrame) -> bytes:
    # utf-8-sig：用 Excel 直接開啟 CSV 時中文不會亂碼
    return df.to_csv(index=False).encode("utf-8-sig")


def to_csv_zip(sheets: dict[str, pd.DataFrame]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, df in sheets.items():
            safe = re.sub(r"[^\w\-]+", "_", name).strip("_")
            z.writestr(f"{safe}.csv", to_csv_bytes(df))
    return buf.getvalue()
