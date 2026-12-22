"""從頁面文字中找出 RAW DATA 區塊、GDT 表格的 Actual value，以及 Whole deviation
頁面 Tags 表格的 Dev(3D)。

原則：
- 不猜測。無法確定的內容一律標示「待確認」或「辨識不確定」，並保留原始辨識文字與頁碼。
- 只取 GDT 表格的 Actual 欄位；GDT 的 Deviation 欄位不擷取。
- Tags 表格每一列（Min、Max、T001…）都保留。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from .pdf_reader import SOURCE_TEXT, Line, PageContent, Word, normalize

STATUS_OK = "OK"
STATUS_PENDING = "待確認"
STATUS_UNSURE = "辨識不確定"
UNKNOWN = "待確認"

DEFAULT_CONF_THRESHOLD = 0.90

# ---------------------------------------------------------------- patterns
RAW_TITLE_RE = re.compile(r"R\s*A\s*W\s*[_\-]?\s*D\s*A\s*T\s*A(?P<rest>.*)", re.I)
# 沒有 RAW DATA 開頭的標題，例如 'FAI 12 SPC A 32PCS.txt(1)'（必須含 .txt 才算標題）
FAI_TITLE_RE = re.compile(r"^F\s*A\s*I\s*[:：#]?\s*\d", re.I)   # 以「FAI + 數字」開頭的一行
TXT_TITLE_RE = re.compile(r"\.\s*t\s*x\s*t\b", re.I)               # 含 '.txt' 的標題列
COVER_RE = re.compile(r"^inspection\s*report$", re.I)               # 每份報告的封面
NA_TEXTS = {"N/A", "NA", "N.A.", "N.A"}
NA_DISPLAY = "N/A"
SPC_IN_TITLE_RE = re.compile(r"\bS\s*P\s*C\b(?P<spc>.*)$", re.I)
PCS_COUNT_RE = re.compile(r"\b\d+\s*PCS\b", re.I)
TXT_SUFFIX_RE = re.compile(r"\.?\s*t\s*x\s*t\s*$", re.I)
FAI_WORD_RE = re.compile(r"F\s*A\s*I\s*[:：#]?", re.I)
FAI_TOKEN_RE = re.compile(r"^\d+(?:\.\d+)*[A-Za-z]?$")
PAREN_RE = re.compile(r"[\(\[]\s*([^\)\]]*?)\s*[\)\]]")
DEV3D_RE = re.compile(r"dev\.?\s*\(?\s*3\s*d\s*\)?", re.I)
ACTUAL_RE = re.compile(r"^actual", re.I)
FAI_HEADER_RE = re.compile(r"^FAI\b", re.I)
FAI_IN_LABEL_RE = re.compile(r"FAI\s*[:#]?\s*(\d+(?:\.\d+)*[A-Za-z]?)", re.I)
WHOLE_DEV_RE = re.compile(r"whole\s*-?\s*deviation", re.I)
NUMBERISH_RE = re.compile(r"[+\-]?\d")
NUM_RE = re.compile(r"^[+\-]?(?:\d+(?:\.\d*)?|\.\d+)$")
SUMMARY_TITLE_RE = re.compile(r"^all\s*runs$", re.I)   # 報告最後的彙總頁（不屬於任何 PCS）
FOOTER_RE = re.compile(r"^(page|頁|第)\s*\d+|^\d+\s*/\s*\d+$|^\d+\s+of\s+\d+$", re.I)


# ---------------------------------------------------------------- helpers
def parse_number(raw: str) -> tuple[float | None, str | None]:
    """把辨識文字轉成數字；無法明確轉換時回傳 (None, 原因)，不做猜測。"""
    s = normalize(raw or "").replace(" ", "")
    if not s:
        return None, "數值空白"
    s = re.sub(r"(mm|°|deg)$", "", s, flags=re.I)
    if NUM_RE.match(s):
        return float(s), None
    if re.match(r"^[+\-]?\d+,\d+$", s):
        return None, f"數值含逗號「{raw}」，無法確定是否為小數點"
    if len(re.findall(r"[+\-]?\d+(?:\.\d+)?", s)) > 1:
        return None, f"同一欄有多個數字「{raw}」"
    return None, f"數值格式無法辨識「{raw}」"


def is_na(raw) -> bool:
    """PDF 上這一格寫的是 N/A（沒有數值）。"""
    return normalize(str(raw or "")).replace(" ", "").upper() in NA_TEXTS


def _looks_like_table_row(text: str) -> bool:
    """「FAI 3.1  Position  12.500  12.482 …」這類表格資料列（有 2 個以上的小數）不是標題。"""
    return len(re.findall(r"(?<![\w.])[+\-]?\d+\.\d+(?![\w.])", text)) >= 2


_FILE_FAI_RE = re.compile(r"F\s*A\s*I\s*[_\-:：#]?\s*(\d+(?:\.\d+)?(?:\s*[,，、]\s*\d+(?:\.\d+)?)*)",
                          re.I)


def fai_from_filename(file_name: str) -> str:
    """從檔名讀出 FAI，例如 'FAI 5.1,6.1 SPC D,E.pdf' → '5.1,6.1'。
    檔名沒有「FAI + 數字」時回傳空字串（不猜測，例如 '25 R.pdf'）。"""
    stem = re.sub(r"\.pdf$", "", str(file_name), flags=re.I)
    m = _FILE_FAI_RE.search(stem)
    if not m:
        return ""
    return ",".join(x.strip() for x in re.split(r"[,，、]", m.group(1)) if x.strip())


def parse_raw_title(text: str) -> dict | None:
    """解析標題。只要一行以「FAI + 數字」開頭就是標題，例如：
    - 'FAI 12 SPC A 32PCS.txt(1)'  → FAI 12、PCS 1（SPC 之後的文字不使用）
    - 'RAW DATA FAI 3.1,4.1.txt(1)' → FAI 3.1、4.1、PCS 1
    PCS 只取最後括號中的數字。
    """
    t = normalize(text)
    m = RAW_TITLE_RE.search(t)
    if m:
        rest = m.group("rest").strip(" :：-_")
    elif TXT_TITLE_RE.search(t) or (FAI_TITLE_RE.match(t) and not _looks_like_table_row(t)):
        # 含 .txt 的一定是標題（例如 'FAI 5.2,6.2 SPC D,E 1.txt(1)'、'ABC DEF.txt(1)'；
        # FAI 清單本身就有多個小數，不能用小數個數排除）；
        # 沒有 .txt 的 'FAI 12 …' 開頭行，才需要排除有多個小數的表格資料列
        rest = t
    else:
        return None
    has_fai_word = bool(re.search(r"F\s*A\s*I", rest, re.I))
    parens = list(PAREN_RE.finditer(rest))
    pcs_raw = ""
    fai_part = rest
    if parens:
        last = parens[-1]
        pcs_raw = last.group(1).strip()
        fai_part = rest[: last.start()]
    fai_part = TXT_SUFFIX_RE.sub("", fai_part.strip())
    sm = SPC_IN_TITLE_RE.search(fai_part)
    if sm:  # 'FAI 12 SPC A 32PCS' → FAI 只取 SPC 之前的部分（SPC 由使用者自行輸入，不從標題讀取）
        fai_part = fai_part[: sm.start()]
    fai_part = PCS_COUNT_RE.sub(" ", fai_part)
    fai_part = FAI_WORD_RE.sub(" ", fai_part)
    tokens = [x for x in re.split(r"[,，;；、/&_\s]+|\band\b", fai_part) if x]
    tokens = [x.strip(".") for x in tokens if x.strip(".")]
    # 標題中沒有「FAI」字樣時（例如 'ABC DEF.txt(1)'），不從標題推測 FAI → 待確認
    fai_ok = has_fai_word and bool(tokens) and all(FAI_TOKEN_RE.match(x) for x in tokens)

    pcs_ok = bool(re.fullmatch(r"\d+", pcs_raw))
    return {
        "title": t,
        "fai_raw": fai_part.strip(" ,"),
        "fai_list": tokens if fai_ok else [],
        "fai_ok": fai_ok,
        "pcs_raw": pcs_raw,
        "pcs": str(int(pcs_raw)) if pcs_ok else "",
        "pcs_ok": pcs_ok,
    }


@dataclass
class Cell:
    text: str
    x0: float
    x1: float

    @property
    def xc(self) -> float:
        return (self.x0 + self.x1) / 2


def header_cells(line: Line) -> list[Cell]:
    """把表頭中距離很近的字合併為同一個欄位名稱（例如 'Actual value'）。"""
    cells: list[Cell] = []
    gap_limit = 0.6 * line.h
    for w in line.words:
        if cells and w.x0 - cells[-1].x1 < gap_limit:
            cells[-1] = Cell(cells[-1].text + " " + w.text, cells[-1].x0, w.x1)
        else:
            cells.append(Cell(w.text, w.x0, w.x1))
    return cells


def assign_columns(words: list[Word], cols: list[Cell]) -> list[list[Word]]:
    """依水平位置把每個字分配到最接近的欄位。"""
    out: list[list[Word]] = [[] for _ in cols]
    for w in words:
        best, best_score = 0, None
        for i, c in enumerate(cols):
            overlap = min(w.x1, c.x1) - max(w.x0, c.x0)
            if overlap > 0:
                score = (0, -overlap)
            else:
                score = (1, -overlap)  # -overlap = 間距
            if best_score is None or score < best_score:
                best, best_score = i, score
        out[best].append(w)
    return out


def _text(ws: list[Word]) -> str:
    return " ".join(w.text for w in ws).strip()


def _min_conf(ws: list[Word]) -> float:
    return min((w.conf for w in ws), default=1.0)


def _status(issues_pending: list[str], issues_unsure: list[str]) -> tuple[str, str]:
    if issues_pending:
        return STATUS_PENDING, "；".join(issues_pending + issues_unsure)
    if issues_unsure:
        return STATUS_UNSURE, "；".join(issues_unsure)
    return STATUS_OK, ""


# ---------------------------------------------------------------- table state
@dataclass
class TableState:
    kind: str                 # "gdt" / "tags"
    cols: list[Cell]
    target: int
    label: int
    fai_col: int | None
    line_h: float
    whole_dev: bool
    page: int
    last_y1: float | None = None
    rows: int = 0
    rows_on_page: int = 0
    blank_lines: int = 0
    continued: bool = False


@dataclass
class Block:
    block_id: int
    title: str = ""
    fai_raw: str = ""
    fai_list: list[str] = field(default_factory=list)
    fai_ok: bool = False
    pcs: str = ""
    pcs_raw: str = ""
    pcs_ok: bool = False
    title_conf: float = 1.0
    pages: list[int] = field(default_factory=list)
    sources: set = field(default_factory=set)
    summary: bool = False                  # All runs 彙總頁
    stats: dict = field(default_factory=dict)   # Whole view 統計表的 Max / Min


# ---------------------------------------------------------------- main parse
def parse_document(file_name: str, pages: list[PageContent],
                   conf_threshold: float = DEFAULT_CONF_THRESHOLD) -> dict:
    blocks: list[Block] = []
    actual_rows: list[dict] = []
    tag_rows: list[dict] = []

    # 第一個 RAW DATA 標題之前的內容，放在區塊 0（未歸屬）
    current = Block(block_id=0, title="（第一個 RAW DATA 標題之前的頁面）")
    blocks.append(current)
    table: TableState | None = None
    whole_dev_ctx = False
    stats_header: list[Cell] | None = None   # Whole view 統計表（Points number / Max / Min）的表頭
    new_report = False                       # 看到封面後，下一個標題一定是新的區塊

    def touch_page(blk: Block, page: PageContent):
        if page.page_no not in blk.pages:
            blk.pages.append(page.page_no)
        blk.sources.add(page.source)

    for page in pages:
        # 前一頁的表格未結束：允許在下一頁延續（會標示需核對）
        if table is not None:
            if table.rows > 0:
                table.continued = True
                table.last_y1 = None
                table.rows_on_page = 0
                table.blank_lines = 0
                table.page = page.page_no
            else:
                table = None
        new_title_on_page = False
        cover_page = False

        for line in page.lines:
            text = normalize(line.text)
            if not text:
                continue
            title = parse_raw_title(text)
            if title is None and FOOTER_RE.match(text):
                continue

            # 封面「Inspection report」：代表新的一份報告開始，之後即使標題相同也是新的區塊
            if title is None and COVER_RE.match(text):
                table = None
                stats_header = None
                new_report = True
                cover_page = True
                whole_dev_ctx = False
                continue

            # 0) All runs 彙總頁：結束前一個 RAW DATA 區塊
            if title is None and SUMMARY_TITLE_RE.match(text):
                table = None
                stats_header = None
                current = Block(block_id=len(blocks), title="All runs（彙總頁，不屬於任何 PCS）",
                                summary=True)
                blocks.append(current)
                touch_page(current, page)
                new_title_on_page = True
                whole_dev_ctx = False
                continue

            # Whole view 統計表的數值列（緊接在表頭之後）
            if stats_header is not None and title is None:
                hdr, stats_header = stats_header, None
                if NUMBERISH_RE.search(text):
                    cols = assign_columns(line.words, hdr)
                    for i, c in enumerate(hdr):
                        key = c.text.strip().lower()
                        if key in ("max", "min"):
                            v, err = parse_number(_text(cols[i]))
                            if err is None:
                                current.stats[key] = v
                    continue

            # 1) RAW DATA 標題
            if title is not None:
                table = None
                same = (current.block_id > 0 and current.title and not new_report
                        and title["fai_raw"].replace(" ", "").lower()
                        == current.fai_raw.replace(" ", "").lower()
                        and title["pcs_raw"] == current.pcs_raw
                        and not any(r["區塊編號"] == current.block_id for r in tag_rows))
                if same:  # 同一份報告中每頁重複出現的相同標題 → 同一區塊
                    touch_page(current, page)
                    continue

                current = Block(block_id=len(blocks), title=title["title"],
                                fai_raw=title["fai_raw"], fai_list=title["fai_list"],
                                fai_ok=title["fai_ok"], pcs=title["pcs"],
                                pcs_raw=title["pcs_raw"], pcs_ok=title["pcs_ok"],
                                title_conf=line.min_conf)
                blocks.append(current)
                touch_page(current, page)
                new_title_on_page = True
                new_report = False
                whole_dev_ctx = False
                continue

            # 2) 頁面段落標題（Whole deviation / 其他 deviation 頁）
            if WHOLE_DEV_RE.search(text):
                touch_page(current, page)
                whole_dev_ctx = True
                table = None
                continue
            if (re.search(r"deviation", text, re.I) and len(line.words) <= 5
                    and not NUMBERISH_RE.search(text)
                    and not DEV3D_RE.search(text) and not ACTUAL_RE.search(text)):
                whole_dev_ctx = False
                table = None
                continue

            # 3) 表頭
            cells = header_cells(line)
            names = {c.text.strip().lower() for c in cells}
            if {"max", "min"} <= names and any("points" in n for n in names):
                stats_header = cells
                table = None
                continue
            new_table = _detect_header(cells, line, whole_dev_ctx, page.page_no)
            if new_table is not None:
                touch_page(current, page)
                table = new_table
                continue

            # 4) 表格資料列
            if table is None:
                continue
            result = _parse_row(table, line, text)
            if result == "end":
                table = None
                continue
            if result is None:
                continue
            row = result
            touch_page(current, page)
            row.update({
                "PDF 檔名": file_name,
                "區塊編號": current.block_id,
                "PDF 頁碼": page.page_no,
                "辨識來源": page.source,
            })
            issues_p, issues_u = row.pop("_pending"), row.pop("_unsure")
            if page.source != SOURCE_TEXT and row["OCR 信心"] < conf_threshold:
                issues_u.append(f"OCR 信心偏低（{row['OCR 信心']:.2f}），請對照原始頁面")
            if current.summary:
                issues_p.append("此列位於 All runs 彙總頁，不屬於任何 PCS")
            elif current.block_id == 0:
                issues_p.append("此列位於第一個 RAW DATA 標題之前，無法判斷所屬 PCS/FAI")
            info = row.pop("_info", [])
            row["辨識狀態"], row["說明"] = _status(issues_p, issues_u)
            if info:
                row["說明"] = "；".join(info + ([row["說明"]] if row["說明"] else []))
            (actual_rows if table.kind == "gdt" else tag_rows).append(row)

        # 沒有出現新標題的頁面（含空白頁、中間頁）整頁歸入目前區塊；
        # 出現新標題的頁面，只有在標題之前有表格/資料時才同時歸入前一個區塊
        if not new_title_on_page and not cover_page and current.block_id > 0:
            touch_page(current, page)

    _cross_check_tags(blocks, tag_rows)

    # 第一個標題之前（例如封面）及 All runs 彙總頁若沒有擷取到任何資料，就不列出
    blocks = [b for b in blocks
              if not ((b.block_id == 0 or b.summary)
                      and not _block_has_rows(b.block_id, actual_rows, tag_rows))]

    block_rows = []
    for b in blocks:
        block_rows.append(_block_record(file_name, b, actual_rows, tag_rows, conf_threshold))

    # 同一份 PDF 中有多個區塊的 PCS 編號相同 → 待確認（不自動改號）
    from collections import Counter
    counts = Counter(r["PCS（可修正）"] for r in block_rows if r["PCS（可修正）"])
    for r in block_rows:
        n = counts.get(r["PCS（可修正）"], 0)
        if n > 1:
            r["辨識狀態"] = STATUS_PENDING
            r["說明"] = "；".join(x for x in (
                r["說明"], f"PCS 重複：有 {n} 個區塊的標題括號都是 ({r['PCS（可修正）']})") if x)

    return {
        "file": file_name,
        "blocks": block_rows,
        "actual": actual_rows,
        "tags": tag_rows,
        "page_sources": {p.page_no: p.source for p in pages},
    }


def _cross_check_tags(blocks: list[Block], tag_rows: list[dict]):
    """用 Whole view 統計表的 Max / Min 核對 Tags 的 Dev(3D)（可抓出 OCR 的正負號錯誤）。"""
    by_id = {b.block_id: b for b in blocks}
    for r in tag_rows:
        b = by_id.get(r["區塊編號"])
        if not b or "max" not in b.stats or "min" not in b.stats or r["Dev(3D)"] == "":
            continue
        v, err = parse_number(r["Dev(3D)"])
        if err:
            continue
        mx, mn = b.stats["max"], b.stats["min"]
        issue = None
        name = r["Tag 名稱"].strip().lower()
        if name == "max" and abs(v - mx) > 1e-9:
            issue = f"Max 的 Dev(3D) 與 Whole view 統計表的 Max（{mx}）不一致"
        elif name == "min" and abs(v - mn) > 1e-9:
            issue = f"Min 的 Dev(3D) 與 Whole view 統計表的 Min（{mn}）不一致"
        elif v > mx + 1e-9 or v < mn - 1e-9:
            issue = f"超出 Whole view 統計表的範圍（Min {mn} ~ Max {mx}），可能辨識錯誤（例如正負號）"
        if issue:
            r["辨識狀態"] = STATUS_PENDING
            r["說明"] = "；".join(x for x in (r["說明"], issue) if x)


def _block_has_rows(block_id: int, actual_rows, tag_rows) -> bool:
    return any(r["區塊編號"] == block_id for r in actual_rows + tag_rows)


def _detect_header(cells: list[Cell], line: Line, whole_dev: bool, page_no: int):
    if len(cells) < 2:
        return None
    dev_idx = next((i for i, c in enumerate(cells) if DEV3D_RE.search(c.text)), None)
    if dev_idx is not None:
        label = 0 if dev_idx != 0 else 1
        return TableState("tags", cells, dev_idx, label, None, line.h, whole_dev, page_no)
    act_idx = next((i for i, c in enumerate(cells) if ACTUAL_RE.search(c.text)), None)
    if act_idx is not None:
        fai_idx = next((i for i, c in enumerate(cells) if FAI_HEADER_RE.search(c.text)), None)
        label = 0 if act_idx != 0 else 1
        return TableState("gdt", cells, act_idx, label, fai_idx, line.h, whole_dev, page_no)
    return None


# OCR 常把 Tag 名稱拆錯，例如 T004 → '4 T0'、T007 → 'T007T'
_TAG_SWAPPED_RE = re.compile(r"^(\d{1,3})\s*T\s*0*$", re.I)       # '4 T0' → T004
_TAG_TRAILING_RE = re.compile(r"^T\s*(\d{1,3})\s*[A-Za-z]?$", re.I)  # 'T007T' / 'T 007' → T007


def normalize_tag_name(label: str) -> str:
    """把 OCR 拆錯的 Tag 名稱修正成 T001 格式；Min、Max 等其他名稱不變。"""
    s = label.strip()
    m = _TAG_SWAPPED_RE.match(s) or _TAG_TRAILING_RE.match(s)
    return f"T{int(m.group(1)):03d}" if m and int(m.group(1)) > 0 else s


def _parse_row(t: TableState, line: Line, text: str):
    """回傳 dict（資料列）、None（略過此行）或 "end"（表格結束）。"""
    gap = None if t.last_y1 is None else line.y0 - t.last_y1
    limit = (5.0 if t.rows_on_page == 0 else 3.0) * t.line_h
    if gap is not None and gap > limit:
        return "end"

    has_number = bool(NUMBERISH_RE.search(text))
    if not has_number:
        if t.continued and t.rows_on_page == 0:
            return None  # 延續頁：跳過頁首等內容
        t.blank_lines += 1
        return "end" if t.blank_lines >= 2 else None

    cols = assign_columns(line.words, t.cols)
    target_ws = cols[t.target]
    label_ws = cols[t.label]
    target_raw = _text(target_ws)
    label_raw = _text(label_ws)

    if t.continued and t.rows_on_page == 0 and (
            not target_raw or not label_raw or parse_number(target_raw)[0] is None):
        # 延續頁上方（頁首等）不符合表格欄位的行：略過；太多行都不符合就視為表格已結束
        t.blank_lines += 1
        return "end" if t.blank_lines >= 6 else None

    t.blank_lines = 0
    t.last_y1 = line.y1
    t.rows += 1
    t.rows_on_page += 1

    na = is_na(target_raw)
    value, err = (None, None) if na else parse_number(target_raw)
    pending: list[str] = []
    unsure: list[str] = []
    info: list[str] = ["PDF 上為 N/A（沒有數值）"] if na else []
    if err:
        pending.append(err)
    if t.continued:
        unsure.append("跨頁延續的表格（此頁無表頭），請核對欄位")
    conf = min(_min_conf(target_ws), _min_conf(label_ws)) if (target_ws or label_ws) else 1.0

    if t.kind == "tags":
        if not label_raw:
            pending.append("Tag 名稱空白")
        if not t.whole_dev:
            pending.append("未在 Whole deviation 頁面標題之後找到此 Tags 表格")
        label = normalize_tag_name(label_raw)
        if label != label_raw.strip():
            info.append(f"Tag 名稱辨識為「{label_raw.strip()}」，已自動修正為 {label}")
        return {
            "Tag 名稱": label,
            "Dev(3D)": NA_DISPLAY if na else (target_raw if value is None else _fmt(value, target_raw)),
            "原始辨識文字": line.text,
            "OCR 信心": round(conf, 3),
            "_pending": pending,
            "_unsure": unsure,
            "_info": info,
        }

    fai_explicit = ""
    if t.fai_col is not None and t.fai_col not in (t.target,):
        fai_text = _text(cols[t.fai_col])
        m = FAI_IN_LABEL_RE.search("FAI " + fai_text if fai_text and not
                                   fai_text.upper().startswith("FAI") else fai_text)
        if m:
            fai_explicit = m.group(1)
        elif fai_text:
            pending.append(f"FAI 欄位內容無法辨識「{fai_text}」")
    if not fai_explicit:
        m = FAI_IN_LABEL_RE.search(label_raw)
        if m:
            fai_explicit = m.group(1)
    return {
        "列序/項目": label_raw,
        "表格中的 FAI": fai_explicit,
        "Actual value": NA_DISPLAY if na else (target_raw if value is None else _fmt(value, target_raw)),
        "原始辨識文字": line.text,
        "OCR 信心": round(conf, 3),
        "_pending": pending,
        "_unsure": unsure,
        "_info": info,
    }


def _fmt(value: float, raw: str) -> str:
    """保留原始小數位數的文字表示（避免 0.10 變成 0.1）。"""
    s = normalize(raw).replace(" ", "")
    s = re.sub(r"(mm|°|deg)$", "", s, flags=re.I)
    return s if NUM_RE.match(s) else repr(value)


def _block_record(file_name: str, b: Block, actual_rows, tag_rows, conf_threshold) -> dict:
    n_act = sum(1 for r in actual_rows if r["區塊編號"] == b.block_id)
    n_tag = sum(1 for r in tag_rows if r["區塊編號"] == b.block_id)
    notes = []
    status = STATUS_OK
    if b.block_id == 0 or b.summary:
        status = STATUS_PENDING
        notes.append("不屬於任何 RAW DATA 區塊")
    else:
        if not b.fai_ok:
            status = STATUS_PENDING
            notes.append(f"FAI 無法辨識（標題內容「{b.fai_raw}」）")
        if not b.pcs_ok:
            status = STATUS_PENDING
            notes.append("PCS 編號無法辨識" + (f"（括號內為「{b.pcs_raw}」）" if b.pcs_raw
                                                else "（標題沒有括號編號）"))
        if b.title_conf < conf_threshold:
            if status == STATUS_OK:
                status = STATUS_UNSURE
            notes.append(f"標題 OCR 信心偏低（{b.title_conf:.2f}）")
        if n_act == 0:
            notes.append("此區塊未擷取到 Actual value")
        if n_tag == 0:
            notes.append("此區塊未擷取到 Tags Dev(3D)")
        if (n_act == 0 or n_tag == 0) and status == STATUS_OK:
            status = STATUS_PENDING
    pages = sorted(b.pages)
    return {
        "PDF 檔名": file_name,
        "區塊編號": b.block_id,
        "RAW DATA 標題（辨識）": b.title,
        "FAI（可修正，逗號分隔）": ",".join(b.fai_list) if b.fai_ok else "",
        "PCS（可修正）": b.pcs if b.pcs_ok else "",
        "起始頁": pages[0] if pages else None,
        "結束頁": pages[-1] if pages else None,
        "包含頁碼": _page_ranges(pages),
        "辨識來源": "、".join(sorted(b.sources)),
        "Actual 筆數": n_act,
        "Tags 筆數": n_tag,
        "辨識狀態": status,
        "說明": "；".join(notes),
    }


def _page_ranges(pages: list[int]) -> str:
    if not pages:
        return ""
    out, start, prev = [], pages[0], pages[0]
    for p in pages[1:]:
        if p == prev + 1:
            prev = p
            continue
        out.append(f"{start}-{prev}" if start != prev else str(start))
        start = prev = p
    out.append(f"{start}-{prev}" if start != prev else str(start))
    return ",".join(out)
