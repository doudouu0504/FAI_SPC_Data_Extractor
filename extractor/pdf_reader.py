"""讀取 PDF 每一頁的文字與位置。

- 有文字層的頁面：直接讀取 PDF 內的文字（最準確）。
- 沒有文字層的頁面（掃描圖片）：使用 RapidOCR 進行 OCR，並保留每個字的信心分數。

所有座標統一為 PDF 點座標（1/72 英吋），讓後續的表格解析不需要分辨文字來源。
"""
from __future__ import annotations

import hashlib
import os
import pickle
import re
import threading
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import pymupdf as fitz  # PyMuPDF
import numpy as np

SOURCE_TEXT = "文字層"
SOURCE_OCR = "OCR"
SOURCE_EMPTY = "無內容"
SOURCE_MIXED = "OCR+文字層"   # OCR 整頁，數字等有文字層的部分以文字層為準

# 頁面上可辨識字元少於此數量，就視為「沒有文字層」而改用 OCR
MIN_TEXT_CHARS = 20
OCR_DPI = 200


@dataclass
class Word:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    conf: float = 1.0          # 文字層固定為 1.0；OCR 為 0~1 的信心分數
    source: str = SOURCE_TEXT

    @property
    def xc(self) -> float:
        return (self.x0 + self.x1) / 2

    @property
    def yc(self) -> float:
        return (self.y0 + self.y1) / 2

    @property
    def h(self) -> float:
        return max(self.y1 - self.y0, 1.0)


@dataclass
class Line:
    words: list[Word] = field(default_factory=list)

    @property
    def text(self) -> str:
        return " ".join(w.text for w in self.words)

    @property
    def y0(self) -> float:
        return min(w.y0 for w in self.words)

    @property
    def y1(self) -> float:
        return max(w.y1 for w in self.words)

    @property
    def yc(self) -> float:
        return (self.y0 + self.y1) / 2

    @property
    def h(self) -> float:
        return max(self.y1 - self.y0, 1.0)

    @property
    def min_conf(self) -> float:
        return min(w.conf for w in self.words)


@dataclass
class PageContent:
    page_no: int               # 從 1 開始的 PDF 頁碼
    lines: list[Line]
    source: str                # 文字層 / OCR / 無內容
    width: float
    height: float


def normalize(text: str) -> str:
    """全形轉半形、統一各種減號，方便比對。"""
    text = unicodedata.normalize("NFKC", text)
    for ch in ("−", "–", "—", "‐", "‑", "﹣"):
        text = text.replace(ch, "-")
    return text.strip()


# ---------------------------------------------------------------- OCR engine
_OCR_ENGINE = None


def get_ocr_engine():
    """單頁 OCR 用的共用引擎。"""
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        _OCR_ENGINE = _new_engine(-1)
    return _OCR_ENGINE


# ---------------------------------------------------------------- 多頁同時 OCR
# 使用多執行緒：每個執行緒各有一份 OCR 引擎，同時處理不同頁面。
# （OCR 運算期間會釋放 Python 的鎖，所以多執行緒可以真正同時運算；
#   而且全部在同一個程式裡，關閉程式時會一起結束，不會留下背景程序。）
OCR_WORKERS = max(1, min(6, (os.cpu_count() or 2) // 2))
THREADS_PER_WORKER = 2
_ENGINE_POOL: list = []           # 用完的引擎放回這裡，下次直接使用
_OCR_RUN_LOCK = threading.Lock()  # 同一時間只跑一個辨識工作，避免執行緒疊加互搶 CPU


def disable_windows_power_throttling() -> bool:
    """關閉 Windows 對本程式的「效率模式」節能限制。

    Windows 11 會把在背景執行的程式（例如縮小的黑色視窗）放到節能核心、以低時脈執行，
    實測 OCR 會從每頁約 3 秒變成 90 秒以上。這裡讓本程式不受該限制（只影響本程式）。
    """
    if os.name != "nt":
        return False
    try:
        import ctypes
        from ctypes import wintypes

        class _PowerThrottlingState(ctypes.Structure):
            _fields_ = [("Version", wintypes.ULONG), ("ControlMask", wintypes.ULONG),
                        ("StateMask", wintypes.ULONG)]

        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.SetProcessInformation.argtypes = [wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p,
                                              wintypes.DWORD]
        k32.SetProcessInformation.restype = wintypes.BOOL
        k32.GetCurrentProcess.restype = wintypes.HANDLE
        # ProcessPowerThrottling = 4；ControlMask=EXECUTION_SPEED(1)，StateMask=0 表示「不要節能限制」
        state = _PowerThrottlingState(1, 1, 0)
        return bool(k32.SetProcessInformation(k32.GetCurrentProcess(), 4, ctypes.byref(state),
                                              ctypes.sizeof(state)))
    except Exception:
        return False


disable_windows_power_throttling()
_ENGINE_LOCK = threading.Lock()
# PyMuPDF 不支援多執行緒同時操作，所以「開啟 PDF / 把頁面轉成圖片」一次只讓一個執行緒做
# （每頁約 0.05 秒）；耗時的 OCR 運算則同時進行。
_PDF_LOCK = threading.RLock()


def _new_engine(threads: int):
    import logging

    from rapidocr import RapidOCR

    logging.getLogger("RapidOCR").setLevel(logging.WARNING)
    params = {}
    if threads > 0:
        params = {"EngineConfig.onnxruntime.intra_op_num_threads": threads,
                  "EngineConfig.onnxruntime.inter_op_num_threads": 1}
    return RapidOCR(params=params)


def _ocr_pages_parallel(pdf_bytes: bytes, indices: list[int], done_cb) -> dict[int, list[Word]]:
    from concurrent.futures import ThreadPoolExecutor, as_completed

    results: dict[int, list[Word]] = {}
    workers = max(1, min(OCR_WORKERS, len(indices)))
    local = threading.local()

    used: list = []

    def task(i: int):
        if not hasattr(local, "engine"):        # 每個執行緒第一次執行時取得自己的引擎與 PDF
            with _ENGINE_LOCK:
                local.engine = _ENGINE_POOL.pop() if _ENGINE_POOL else None
            if local.engine is None:
                local.engine = _new_engine(THREADS_PER_WORKER)
            with _PDF_LOCK:
                local.doc = fitz.open(stream=pdf_bytes, filetype="pdf")
            with _ENGINE_LOCK:
                used.append(local.engine)
        return i, _ocr_page(local.doc[i], local.engine)

    with _OCR_RUN_LOCK:   # 前一個辨識還沒結束時，等它結束再開始（不會同時跑兩組）
        with ThreadPoolExecutor(workers) as ex:
            futures = [ex.submit(task, i) for i in indices]
            try:
                for fut in as_completed(futures):
                    i, words = fut.result()
                    results[i] = words
                    done_cb(i)
            except BaseException:
                # 使用者中途按了別的按鈕（Streamlit 中斷）或發生錯誤：取消還沒開始的頁面
                for fut in futures:
                    fut.cancel()
                raise
        with _ENGINE_LOCK:
            _ENGINE_POOL.extend(used)
    return results


# ---------------------------------------------------------------- OCR 結果快取
# 同一份 PDF 再次匯入時，直接讀取上次的 OCR 結果（存在專案資料夾的 .ocr_cache）。
CACHE_VERSION = 1
CACHE_DIR = Path(__file__).resolve().parent.parent / ".ocr_cache"


def _cache_path(pdf_bytes: bytes) -> Path:
    h = hashlib.sha256(pdf_bytes).hexdigest()[:32]
    return CACHE_DIR / f"{h}_dpi{OCR_DPI}_v{CACHE_VERSION}.pkl"


def _cache_load(pdf_bytes: bytes) -> dict:
    try:
        with open(_cache_path(pdf_bytes), "rb") as fh:
            return pickle.load(fh)
    except Exception:
        return {}


def _cache_save(pdf_bytes: bytes, data: dict):
    try:
        CACHE_DIR.mkdir(exist_ok=True)
        with open(_cache_path(pdf_bytes), "wb") as fh:
            pickle.dump(data, fh)
    except Exception:
        pass


def remove_color_marks(img: np.ndarray) -> np.ndarray:
    """OCR 前處理：移除彩色的小圖示與彩色儲存格底色。

    例如 Micro-Vu 報告中 Dev(3D) 數字前面的綠色/黃色小橫條，OCR 會誤讀成負號
    （0.0341 → -0.0341），必須先清除。規則：
    - 大面積彩色區塊（儲存格底色、標題列、圖表）→ 保留不動。
    - 小而實心、右側緊鄰處沒有同色筆畫的彩色標記（數值前的色條）→ 變白。
    - 彩色文字（例如紅色超差數字，一串相鄰的彩色筆畫）→ 保留不動。
    """
    import cv2

    hsv = cv2.cvtColor(img, cv2.COLOR_RGB2HSV)
    sat = (hsv[:, :, 1] > 70) & (hsv[:, :, 2] > 40)
    mask = sat.astype(np.uint8)
    n, labels, stats, _ = cv2.connectedComponentsWithStats(mask, connectivity=8)
    text_h = OCR_DPI / 72.0 * 9  # 約 9pt 字高（像素）
    erase = np.zeros(n, dtype=bool)       # 小色條：清除時外擴 1 像素（含反鋸齒邊緣）
    for i in range(1, n):
        x, y, w, h, area = stats[i]
        if w > 4 * text_h or h > 1.5 * text_h:
            continue                             # 儲存格/標題底色、圖表：保留（裡面的文字在底色上較好辨識）
        if area / float(w * h) < 0.7 or h > 0.6 * text_h:
            continue                             # 像文字筆畫，保留
        # 右側一個字寬內若有其他彩色筆畫 → 視為彩色文字的一部分（例如紅色負號），保留
        x0, x1 = x + w, min(x + w + int(text_h), mask.shape[1])
        y0, y1 = max(y - int(text_h * 0.3), 0), min(y + h + int(text_h * 0.3), mask.shape[0])
        if x1 > x0 and mask[y0:y1, x0:x1].any():
            continue
        erase[i] = True
    kill = cv2.dilate(erase[labels].astype(np.uint8), np.ones((3, 3), np.uint8)).astype(bool)
    out = img.copy()
    out[kill] = 255
    return out


def _ocr_page(page: fitz.Page, engine=None) -> list[Word]:
    with _PDF_LOCK:
        pix = page.get_pixmap(dpi=OCR_DPI)
        img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w, pix.n)
        if pix.n == 4:
            img = img[:, :, :3]
        img = np.array(img)          # 複製一份，之後不再碰 PyMuPDF 的記憶體
        del pix
    img = remove_color_marks(img)
    scale = 72.0 / OCR_DPI
    result = (engine or get_ocr_engine())(img, return_word_box=True)
    words: list[Word] = []
    if result is None or result.txts is None:
        return words

    word_results = getattr(result, "word_results", None) or ()
    for i, (txt, score, box) in enumerate(zip(result.txts, result.scores, result.boxes)):
        per_word = word_results[i] if i < len(word_results) else None
        if per_word:
            for wtxt, wscore, wbox in per_word:
                xs = [p[0] for p in wbox]
                ys = [p[1] for p in wbox]
                t = normalize(str(wtxt))
                if t:
                    words.append(Word(t, min(xs) * scale, min(ys) * scale, max(xs) * scale,
                                      max(ys) * scale, float(wscore), SOURCE_OCR))
            continue
        # 沒有逐字框時，依字元數比例切分整行
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
        text = normalize(str(txt))
        if not text:
            continue
        total = len(text)
        pos = 0
        for part in text.split(" "):
            if part:
                a = x0 + (x1 - x0) * pos / total
                b = x0 + (x1 - x0) * (pos + len(part)) / total
                words.append(Word(part, a * scale, y0 * scale, b * scale, y1 * scale,
                                  float(score), SOURCE_OCR))
            pos += len(part) + 1
    return words


# ---------------------------------------------------------------- lines
def group_lines(words: list[Word]) -> list[Line]:
    """把同一水平高度的字組成一行，並依左到右排序。"""
    lines: list[Line] = []
    for w in sorted(words, key=lambda w: (w.yc, w.x0)):
        placed = False
        for line in reversed(lines[-3:]):
            if abs(w.yc - line.yc) <= 0.5 * max(min(w.h, line.h), 1.0):
                line.words.append(w)
                placed = True
                break
        if not placed:
            lines.append(Line([w]))
    for line in lines:
        line.words.sort(key=lambda w: w.x0)
    lines.sort(key=lambda l: l.yc)
    return lines


# 文字層中必須出現這些報告用字，才直接使用文字層。
# 有些 PDF 只有「數字」是文字，標題、表頭（Dev(3D)、Actual value）卻是圖片，
# 這種頁面若只讀文字層會找不到標題與表頭，所以改用 OCR 讀整頁。
TEXT_LAYER_KEYWORDS = re.compile(
    r"FAI|RAW\s*DATA|\.txt|Dev\s*\(\s*3\s*D|Actual\s*value|Nominal\s*value|Whole\s*deviation", re.I)


def page_has_text_layer(page: fitz.Page) -> bool:
    text = page.get_text("text") or ""
    if sum(1 for c in text if not c.isspace()) < MIN_TEXT_CHARS:
        return False
    return bool(TEXT_LAYER_KEYWORDS.search(text))


def merge_text_layer(ocr_words: list[Word], text_words: list[Word]) -> list[Word]:
    """把 OCR 結果與部分文字層合併。

    - OCR 的字若被文字層的字覆蓋（同一位置，覆蓋寬度 ≥ 60%）→ 改用文字層的字。
    - OCR 讀到、但文字層沒有的字（標題、表頭等圖片文字）→ 保留 OCR 結果。
    - 文字層有、OCR 卻沒讀到的字 → 補上文字層的字。
    """
    used: set[int] = set()
    out: list[Word] = []
    pad = 1.5
    for w in ocr_words:
        inside = [i for i, t in enumerate(text_words)
                  if i not in used and w.x0 - pad <= t.xc <= w.x1 + pad
                  and w.y0 - pad <= t.yc <= w.y1 + pad]
        if not inside:
            out.append(w)
            continue
        used.update(inside)
        cover = sum(text_words[i].x1 - text_words[i].x0 for i in inside)
        if cover >= 0.6 * max(w.x1 - w.x0, 1e-6):
            out.extend(text_words[i] for i in inside)
        else:
            out.append(w)  # OCR 字的大部分是圖片文字 → 保留 OCR（避免把標題、表頭截掉）
    out.extend(t for i, t in enumerate(text_words) if i not in used)
    return out


def read_pdf(pdf_bytes: bytes, force_ocr: bool = False, progress=None,
             use_cache: bool = True) -> list[PageContent]:
    """回傳每一頁的文字行。progress(目前頁, 總頁數, 說明) 可用來更新進度條。"""
    with _PDF_LOCK, fitz.open(stream=pdf_bytes, filetype="pdf") as doc:
        n = doc.page_count
        page_words: dict[int, list[Word]] = {}
        sources: dict[int, str] = {}
        sizes = {i: (doc[i].rect.width, doc[i].rect.height) for i in range(n)}
        need_ocr: list[int] = []
        partial_text: dict[int, list[Word]] = {}   # 只有部分文字層的頁面（例如只有數字）
        for idx in range(n):
            page = doc[idx]
            words = []
            for x0, y0, x1, y1, t, *_ in page.get_text("words"):
                t = normalize(t)
                if t:
                    words.append(Word(t, x0, y0, x1, y1, 1.0, SOURCE_TEXT))
            if (not force_ocr) and page_has_text_layer(page):
                page_words[idx], sources[idx] = words, SOURCE_TEXT
            else:
                need_ocr.append(idx)
                if words and not force_ocr:
                    partial_text[idx] = words

    if need_ocr:
        cache = _cache_load(pdf_bytes) if use_cache else {}
        for idx in list(need_ocr):
            if idx in cache:
                page_words[idx], sources[idx] = cache[idx], SOURCE_OCR
                need_ocr.remove(idx)
        if progress:
            if need_ocr:
                progress(n - len(need_ocr), n,
                         f"OCR 辨識中：剩 {len(need_ocr)} 頁（同時處理 {OCR_WORKERS} 頁）")
            else:
                progress(n, n, "使用上次儲存的 OCR 結果")
        if need_ocr:
            done = [n - len(need_ocr)]

            def done_cb(_idx):
                done[0] += 1
                if progress:
                    progress(done[0], n, f"OCR 辨識中：第 {done[0]}/{n} 頁完成")

            for idx, words in _ocr_pages_parallel(pdf_bytes, need_ocr, done_cb).items():
                page_words[idx], sources[idx] = words, SOURCE_OCR
                cache[idx] = words
            if use_cache:
                _cache_save(pdf_bytes, cache)

    # OCR 頁面若有部分文字層：同一位置以文字層的內容為準（文字層是 PDF 內的原始文字，100% 正確）
    for idx, tl in partial_text.items():
        if idx in page_words:
            page_words[idx] = merge_text_layer(page_words[idx], tl)
            sources[idx] = SOURCE_MIXED

    pages: list[PageContent] = []
    for idx in range(n):
        words = page_words.get(idx, [])
        source = sources.get(idx, SOURCE_EMPTY) if words else SOURCE_EMPTY
        pages.append(PageContent(idx + 1, group_lines(words), source, *sizes[idx]))
    if progress:
        progress(n, n, "完成")
    return pages


def render_page_png(pdf_bytes: bytes, page_no: int, dpi: int = 110) -> bytes:
    with _PDF_LOCK, fitz.open(stream=pdf_bytes, filetype="pdf") as doc:
        return doc[page_no - 1].get_pixmap(dpi=dpi).tobytes("png")


def page_count(pdf_bytes: bytes) -> int:
    with _PDF_LOCK, fitz.open(stream=pdf_bytes, filetype="pdf") as doc:
        return doc.page_count
