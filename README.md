# FAI / SPC 檢測報告 PDF 資料擷取

把 **Micro-Vu** 等 3D 量測軟體輸出的檢測報告 PDF，自動整理成 Excel：擷取每個 PCS 的 **FAI 編號**、
**GDT 表格 Actual value**、**Whole deviation 頁面 Tags 表格的所有 Dev(3D)**，再由使用者為每個 FAI 輸入 **SPC**，
確認／修正後匯出 Excel 或 CSV。以瀏覽器操作（Streamlit），在 Windows 上雙擊即可啟動。

## 這個工具解決什麼問題

| 以前（人工抄寫） | 使用這個工具 |
|---|---|
| 一份 32 PCS 的報告約有數百個 Dev(3D) 與 Actual value，要逐頁看、逐格抄，耗時數小時 | 66 頁的報告約 1～2 分鐘辨識完成，直接匯出 Excel |
| 容易看錯行、漏抄中間的測點 | Min、Max、T001… 每個 Tag 都保留，一筆資料一列 |
| 掃描／列印成圖片的 PDF 無法複製文字 | 沒有文字層的頁面自動 OCR；只有部分文字層的頁面，同位置以 PDF 原始文字為準 |
| 抄錯也不容易發現 | 看不清楚的數值標示「待確認」並附頁碼，不會自行猜測；並用報告內的 Whole view 統計表（Max／Min）交叉核對 |
| 資料整理格式不一 | 固定輸出：Actual Values、Tags Dev(3D)、每個 PCS 一列的 Dev(3D)、Review（待確認清單） |

其他特點：
- **離線執行**：OCR 在本機運算（RapidOCR），PDF 不會上傳到任何地方。
- **不從檔名判斷**：FAI、PCS 只從頁面內的標題辨識；SPC 由使用者輸入，不會自動帶入或套用到其他 PDF。
- **已處理的 OCR 陷阱**：數值前的彩色小色條會被誤讀成負號、綠底的 T001 被讀成 101 等，程式會先處理或標示。

## 適用範圍

- **系統**：Windows 10／11（已實測）。macOS／Linux 可用 `streamlit run app.py` 啟動（未實測，`start_app.bat` 僅限 Windows）。
- **電腦**：Python 3.11 以上；不需要 GPU，也不需另外安裝 Tesseract 等 OCR 軟體。
- **報告格式**：Micro-Vu 類型的報告（RAW DATA／FAI 標題、Whole deviation、Tags、GDT 表格）。
  其他量測軟體的報告若表格名稱或版面不同，需要調整 `extractor/parser.py` 的辨識規則。

---

## 1. 專案檔案

| 檔案／資料夾 | 用途 |
|---|---|
| `start_app.bat` | **雙擊即可啟動**。第一次執行會自動建立 `.venv` 並安裝套件 |
| `app.py` | Streamlit 操作介面（瀏覽器畫面） |
| `extractor/pdf_reader.py` | 讀取 PDF：有文字層直接讀文字，沒有文字層（掃描檔）自動用 OCR |
| `extractor/parser.py` | 辨識 RAW DATA 標題（FAI、PCS）、區塊切分、GDT 的 Actual value、Tags 的 Dev(3D) |
| `extractor/export.py` | 組合結果、產生 Review 清單、匯出 Excel 與 CSV |
| `extractor/__init__.py` | 把上面三個模組串起來的入口 |
| `tools/make_sample_pdfs.py` | 產生「模擬」報告 PDF（測試用，數值是假的） |
| `samples/` | 模擬報告：`sample_text_report.pdf`（文字版）。掃描圖片版 `sample_scanned_report.pdf` 請執行 `.venv\Scripts\python.exe tools\make_sample_pdfs.py` 產生 |
| `requirements.txt` | 需要的 Python 套件清單 |
| `.streamlit/config.toml` | Streamlit 設定（上傳大小上限 1000 MB 等） |
| `.venv/` | 本專案專用的 Python 環境（已建立好，不需修改） |

## 2. 需要安裝的工具

- **Python 3.11 以上**（這台電腦已有 Python 3.13）。其他電腦請從 <https://www.python.org/downloads/> 安裝，安裝時勾選 **Add python.exe to PATH**。
- **VS Code**（選用，用來開啟終端機）。
- Python 套件（`start_app.bat` 會自動安裝）：streamlit、pymupdf、pandas、openpyxl、rapidocr、onnxruntime。
- OCR 使用 **RapidOCR**，用 pip 安裝即可，**不需要**另外安裝 Tesseract 或其他程式；辨識模型已內含於套件中，不需要網路。

## 3. 啟動程式

**方法 A：** 在檔案總管雙擊 `start_app.bat`，瀏覽器會自動開啟 <http://localhost:8501>。使用期間不要關閉黑色視窗。

**方法 B：VS Code 終端機**（選單「終端機 → 新增終端機」）：

```powershell
.\.venv\Scripts\streamlit run app.py
```

看到 `Local URL: http://localhost:8501` 後，按住 Ctrl 點網址，或自行在瀏覽器開啟。
要停止程式：在終端機按 **Ctrl + C**。

> 若在新電腦上還沒有 `.venv`，先執行一次：
> ```powershell
> python -m venv .venv
> .\.venv\Scripts\python.exe -m pip install -r requirements.txt
> ```

## 4. 操作步驟

1. **① 匯入 PDF**：點「Browse files」一次選取多份 PDF（Ctrl／Shift 多選），或直接拖曳進去，按 **開始辨識**。
   掃描檔需要 OCR，每頁約 2~3 秒；完成後會顯示每份 PDF 的頁數、文字層／OCR 頁數、區塊數、PCS 與筆數。
2. **② RAW DATA 區塊 / PCS**：每一列是一個 RAW DATA 區塊（從標題到下一個標題之前，可跨頁），會列出頁碼範圍。
   FAI 或 PCS 空白代表「待確認」，在儲存格上點兩下即可修正（多個 FAI 用逗號分隔，例如 `3.1,4.1`）。
3. **③ 輸入 SPC**：每份 PDF 各有一組輸入框，每個 FAI 一格。**不會**自動帶入預設值，也**不會**套用到其他 PDF。
4. **④ 擷取結果與修正**：可修改 Actual value、Dev(3D)、Tag 名稱、列序／項目、表格中的 FAI。
   對照原始頁面確認後，勾選 **人工確認**。可開啟「只顯示需確認的列」。
5. **⑤ 待確認清單與匯出**：查看 Review 清單，按 **下載 Excel**，或下載各別 CSV／全部 CSV（ZIP）。
6. **📄 原始頁面對照**：選擇 PDF 與頁碼，查看原始頁面圖片，用來核對待確認項目。

側邊欄可設定「所有頁面都使用 OCR」與「OCR 信心門檻」（預設 0.90，低於此值會標示「辨識不確定」）。

## 5. 匯出內容

| 工作表 | 內容（一筆資料一列） |
|---|---|
| `Actual Values` | PDF 檔名、PCS、FAI 或 RAW DATA FAI 群組、SPC、列序/項目、Actual value、原始文字、PDF 頁碼、辨識狀態、說明 |
| `Tags Dev(3D)` | PDF 檔名、PCS、FAI 或 RAW DATA FAI 群組、SPC（或 SPC 群組）、Tag 名稱、Dev(3D)、原始文字、PDF 頁碼、辨識狀態、說明 |
| `Dev(3D) 每個PCS一列` | 每個 PCS 一列，依 PDF 上的順序把每個 Tag（Min、Max、T001…）的 Dev(3D) 各放一欄。數值和 `Tags Dev(3D)` 相同，只是改成橫向排列。另有「計算說明」與「FAI 5 計算值 / FAI 6 計算值」公式欄（Min、Max 不計入，只算 .1 = L邊、.2 = R邊；FAI 5.6 等其他小數不輸出）：FAI 5.1 / 5.2 用 T001~T005，`=ROUND(2*MAX(ABS(N2:R2-0.015)),4)`；FAI 6.1 / 6.2 用 T006~T012，`=ROUND(2*MAX(ABS(S2-0.015),…),4)`；FAI 24 / 25 / 35（不看小數，用全部 Tag，預期分別 10 / 16 / 10 個）：`=IF(0.15="","",MAX(ABS(MAX(範圍)-(0-(0.15/2)))*2,ABS(MIN(範圍)-(0-(0.15/2)))*2))`。規則設定在 `extractor/export.py` 的 `FAI_CALC` |
| `Review` | 所有需要人工確認的項目：PDF 檔名、PCS、頁碼、項目、欄位名稱、辨識到的內容、狀態、說明 |
| `RAW DATA 區塊` | 每個區塊的標題、FAI、PCS、頁碼範圍、筆數（參考用） |

Excel 中 **橘色**列 = 待確認，**黃色**列 = 辨識不確定。CSV 使用 UTF-8（含 BOM），用 Excel 開啟中文不會亂碼。

## 6. 辨識規則（重要）

- **標題 / FAI**：頁面上以「FAI + 數字」開頭的一行就是標題（例如 `FAI 12 SPC A 32PCS.txt(1)`、`RAW DATA FAI 3.1,4.1.txt(1)`）。FAI 取「FAI」後面、「SPC」之前的數字，**不使用檔名**。標題中的 SPC 文字不會被使用，SPC 一律由使用者輸入。後面帶有多個量測數值的表格資料列不會被當成標題。
- **PCS**：標題最後括號中的數字。沒有括號或不是數字 →「待確認」。
- **區塊**：從一個 RAW DATA 標題到下一個標題之前（可跨頁）。每頁重複出現的相同標題視為同一區塊。第一個標題之前擷取到的資料歸在「區塊 0」並標示「待確認」。
- **多個 FAI 的群組**：Tags 表格的每個 Tag 不會被拆給單一 FAI，而是保留「群組：3.1,4.1」，SPC 顯示為「3.1=xxx / 4.1=yyy」。
  GDT 表格若某列明確寫出 FAI（例如名稱為 `FAI 3.1`，或有 FAI 欄位），才使用該 FAI。
- **Actual value**：只取 GDT 表頭中「Actual…」那一欄。**GDT 的 Deviation 欄不擷取**。
- **Dev(3D)**：只取表頭含 `Dev(3D)` 的表格，Min、Max、T001… **每一列都保留**。若該表格不在「Whole deviation」標題之後，會標示「待確認」。
- **N/A**：PDF 上寫 N/A 的 Dev(3D) 或 Actual value，結果直接顯示「N/A」，狀態為 OK（不列入待確認）。
- **Actual value 與 Tags Dev(3D) 分開存放**，不做一對一配對。
- **不猜測**：數值格式不明（例如 `0,123`、同一格有兩個數字、OCR 讀錯字元）→「待確認」；OCR 信心偏低 →「辨識不確定」；跨頁延續但新頁沒有表頭的表格 →「辨識不確定」，請核對。

### Micro-Vu 報告的特別處理（依實際報告調整）

- 這類報告由「Microsoft Print to PDF」輸出，**整份沒有文字層**，全部使用 OCR。
- Dev(3D) 數字前面有綠色／黃色的小色條，OCR 會把它誤認成負號（0.0341 → -0.0341）。程式會在 OCR 前先清除這些小色條；彩色文字本身不會被清除。
- **交叉核對**：每個 PCS 的 Whole view 統計表都有 Max／Min。若 Tags 中 Min、Max 兩列和統計表的值不同，或任何 Dev(3D) 超出 Min~Max 範圍，該列會標示「待確認」。
- 最後一頁「All runs」是彙總頁，不屬於任何 PCS，不會被擷取；它的頁碼也不會算進最後一個 PCS。
- GDT 表格每列只有序號（1、2），**沒有寫出 FAI**，所以 Actual value 的 FAI 會記錄為「群組：3.1,4.1」。

### 其他報告格式（依實際報告調整）

- **只有部分文字層的 PDF**（數字是文字，但標題、表頭是圖片）：程式會 OCR 整頁，
  同一位置有文字層的數字與 Tag 名稱則以文字層為準（100% 正確），辨識來源顯示「OCR+文字層」。
- **標題沒有 FAI**（例如 `ABC DEF.txt(1)`）：含 `.txt` 的標題列也會被當成標題，FAI 標示「待確認」，不會猜測。
- **每個 PCS 各有一個封面**（Inspection report）：每遇到封面就是新的區塊，即使標題完全相同也不會合併。
- **PCS 重複**（例如每份報告的括號都是 `(1)`）：標示「待確認」。
- **批次修正**（「② RAW DATA 區塊 / PCS」頁面下方）：只有按下按鈕才會修改。
  - 「套用 PCS 編號」：把該 PDF 的區塊依頁碼順序編為 PCS 1、2、3…
  - 「套用 FAI」：把輸入的 FAI 填入該 PDF 所有 FAI 空白的區塊。

## 7. 辨識速度

- **多頁同時辨識**：程式會同時 OCR 數頁（依電腦 CPU 自動決定，最多 6 頁）。66 頁的實際報告約 1.5~2 分鐘。
- **重複匯入很快**：每份 PDF 的 OCR 結果會存在專案資料夾的 `.ocr_cache`，同一份 PDF 再次匯入只要幾秒。
  若想重新辨識，可在側邊欄勾選「重新 OCR」，或直接刪除 `.ocr_cache` 資料夾（不影響程式）。
- 辨識期間電腦 CPU 使用率會很高，這是正常的；同時開其他很耗 CPU 的程式會讓辨識變慢。
- 請只開一個程式視窗。重複啟動會讓兩個程式搶 CPU。
- 程式啟動時會自動關閉 Windows 對本程式的「效率模式」節能限制。否則程式視窗被縮小或在背景時，Windows 會把它放到節能核心低速執行，OCR 可能慢 20 倍以上。
- 同一時間只會進行一個辨識工作；辨識中途按了其他按鈕，尚未開始的頁面會自動取消。

## 8. 已知限制

- 程式依「表頭文字位置」來判斷欄位。若真實報告的表頭寫法不同（例如 `Meas.` 而不是 `Actual`、表頭分成兩行），可能抓不到該表格，這時該區塊會顯示「未擷取到 Actual value / Tags Dev(3D)」。請把範例 PDF 提供給維護人員調整 `extractor/parser.py` 中的辨識規則。
- 掃描品質很差（歪斜、模糊）時 OCR 會出錯，請以 Review 清單與原始頁面核對。
