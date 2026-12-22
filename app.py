"""FAI / SPC 檢測報告 PDF 資料擷取（Streamlit 介面）

啟動方式（在 VS Code 終端機）：
    .\\.venv\\Scripts\\streamlit run app.py
或直接雙擊 start_app.bat
"""
from __future__ import annotations


import pandas as pd
import streamlit as st

from extractor import extract_pdf
from extractor.export import (CONFIRMED_COL, WIDE_SHEET, build_outputs, default_spc, fai_list_for_file, to_csv_bytes,
                              to_csv_zip, to_excel_bytes)
from extractor.parser import DEFAULT_CONF_THRESHOLD, STATUS_OK, fai_from_filename
from extractor.pdf_reader import page_count, render_page_png


def export_base_name(file_names: list[str]) -> str:
    """Export file name = uploaded PDF name (without .pdf).
    Several PDFs: first name + 等N個檔案."""
    import re
    stems = [n[:-4] if n.lower().endswith(".pdf") else n for n in file_names]
    base = stems[0] if stems else "FAI_SPC_擷取結果"
    if len(stems) > 1:
        base = f"{base} 等{len(stems)}個檔案"
    base = re.sub(r'[\\/:*?"<>|]+', "_", base).strip(" .")
    return base or "FAI_SPC_擷取結果"

st.set_page_config(page_title="FAI / SPC PDF 資料擷取", page_icon="📄", layout="wide")

# ---------------------------------------------------------------- state
S = st.session_state
S.setdefault("files", {})          # 檔名 -> PDF bytes
S.setdefault("blocks", pd.DataFrame())
S.setdefault("actual", pd.DataFrame())
S.setdefault("tags", pd.DataFrame())
S.setdefault("spc", {})            # (檔名, FAI) -> SPC
S.setdefault("page_sources", {})   # 檔名 -> {頁碼: 來源}
S.setdefault("ver", 0)             # 每次重新辨識 +1，讓表格編輯器重新建立
S.setdefault("errors", {})


def has_data() -> bool:
    return not S.blocks.empty or not S.actual.empty or not S.tags.empty


def commit_edits(editor_key: str, store_key: str, index_list: list):
    """把表格編輯器中的修改寫回儲存的資料（切換篩選或分頁時修改不會遺失）。"""
    state = S.get(editor_key)
    if not state:
        return
    df = S[store_key].copy()
    for pos, changes in state.get("edited_rows", {}).items():
        idx = index_list[int(pos)]
        for col, val in changes.items():
            df.at[idx, col] = val
    S[store_key] = df


def set_confirmed(editor_key: str, store_key: str, index_list: list, value: bool):
    """一次勾選 / 取消目前顯示的所有列的「人工確認」。"""
    commit_edits(editor_key, store_key, index_list)   # 先保留表格中尚未寫回的修改
    df = S[store_key].copy()
    df.loc[index_list, CONFIRMED_COL] = value
    S[store_key] = df
    S.ver += 1                                        # 重建表格編輯器，顯示新的勾選狀態


def _clean_fai(text: str) -> str:
    return ",".join(x.strip() for x in str(text).replace("，", ",").split(",") if x.strip())


def _batch_fai_value(f_idx: int, name: str) -> str:
    """「一次填入 FAI」欄位目前的值（尚未顯示過時用檔名讀到的 FAI）。"""
    key = f"batchfai_{S.ver}_{f_idx}"
    return _clean_fai(S[key] if key in S else fai_from_filename(name))


def apply_all_fai(need_fai: list):
    """把每份 PDF 欄位中的 FAI 一次套用到該 PDF 所有 FAI 空白的區塊。"""
    df = S.blocks.copy()
    col = "FAI（可修正，逗號分隔）"
    for f_idx, name, fb in need_fai:
        val = _batch_fai_value(f_idx, name)
        if val:
            empty = fb.index[fb[col].astype(str).str.strip() == ""]
            df.loc[empty, col] = val
    S.blocks = df
    S.ver += 1


def save_spc(widget_key: str, file_name: str, fai: str):
    S.spc[(file_name, fai)] = (S.get(widget_key) or "").strip()


def for_display(df: pd.DataFrame) -> pd.DataFrame:
    """畫面預覽用：同一欄同時有數字與「N/A」時轉成文字顯示（匯出的 Excel 仍是數字）。"""
    out = df.copy()
    for c in out.columns:
        if out[c].dtype == object:
            out[c] = out[c].map(lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v))
                                else str(v))
    return out


@st.cache_data(show_spinner=False, max_entries=64)
def cached_page_png(pdf_bytes: bytes, page_no: int) -> bytes:
    return render_page_png(pdf_bytes, page_no)


# ---------------------------------------------------------------- sidebar
with st.sidebar:
    st.header("辨識設定")
    force_ocr = st.checkbox("所有頁面都使用 OCR", value=False,
                            help="預設：有文字層的頁面直接讀取文字，沒有文字層（掃描圖片）的頁面才使用 OCR。"
                                 "若 PDF 的文字層內容有問題，可勾選此項。")
    conf_threshold = st.slider("OCR 信心門檻", 0.50, 1.00, DEFAULT_CONF_THRESHOLD, 0.01,
                               help="OCR 信心低於此值的數字會標示為「辨識不確定」。")
    no_cache = st.checkbox("重新 OCR（不使用上次儲存的辨識結果）", value=False,
                           help="同一份 PDF 第二次匯入時，會直接使用上次的 OCR 結果（幾秒內完成）。"
                                "若想完全重新辨識，請勾選此項。")
    st.caption("修改設定後，請到「① 匯入 PDF」重新按「開始辨識」。")
    st.divider()
    st.markdown(
        "**操作順序**\n\n"
        "1. 匯入 PDF → 開始辨識\n"
        "2. 檢查 RAW DATA 區塊與 PCS\n"
        "3. 為每份 PDF 的每個 FAI 輸入 SPC\n"
        "4. 檢查、修正擷取結果\n"
        "5. 查看待確認清單 → 匯出 Excel / CSV")

st.title("FAI / SPC 檢測報告 PDF 資料擷取")

tab_import, tab_blocks, tab_spc, tab_results, tab_export, tab_view = st.tabs([
    "① 匯入 PDF", "② RAW DATA 區塊 / PCS", "③ 輸入 SPC", "④ 擷取結果與修正",
    "⑤ 待確認清單與匯出", "📄 原始頁面對照"])

# ---------------------------------------------------------------- ① import
with tab_import:
    st.subheader("匯入 PDF")
    st.write("可一次選取多份 PDF（按住 Ctrl 或 Shift 多選，或直接拖曳到下方區域）。")
    uploads = st.file_uploader("選擇 PDF 檔案", type=["pdf"], accept_multiple_files=True)

    if st.button("開始辨識", type="primary", disabled=not uploads):
        files: dict[str, bytes] = {}
        for up in uploads:
            name = up.name
            n = 2
            while name in files:
                name = f"{up.name[:-4]} ({n}).pdf"
                n += 1
            files[name] = up.getvalue()

        all_blocks, all_actual, all_tags = [], [], []
        page_sources, errors = {}, {}
        bar = st.progress(0.0, text="準備中…")
        for i, (name, data) in enumerate(files.items()):
            def progress(cur, total, msg, _i=i, _name=name):
                frac = (_i + (cur / max(total, 1))) / len(files)
                bar.progress(min(frac, 1.0), text=f"{_name}：{msg}")
            try:
                res = extract_pdf(name, data, force_ocr=force_ocr,
                                  conf_threshold=conf_threshold, progress=progress,
                                  use_cache=not no_cache)
            except Exception as exc:  # 單一檔案失敗不影響其他檔案
                errors[name] = str(exc)
                continue
            all_blocks.append(res["blocks"])
            all_actual.append(res["actual"])
            all_tags.append(res["tags"])
            page_sources[name] = res["page_sources"]
        bar.progress(1.0, text="辨識完成")

        def cat(frames):
            frames = [f for f in frames if not f.empty]
            return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()

        blocks, actual, tags = cat(all_blocks), cat(all_actual), cat(all_tags)
        if not blocks.empty:
            blocks[CONFIRMED_COL] = False
        if not actual.empty:
            actual["Actual value"] = actual["Actual value"].astype(object)
            actual["_原始數值"] = actual["Actual value"]
            actual[CONFIRMED_COL] = False
        if not tags.empty:
            tags["Dev(3D)"] = tags["Dev(3D)"].astype(object)
            tags["_原始數值"] = tags["Dev(3D)"]
            tags[CONFIRMED_COL] = False

        # 只保留這次匯入的檔案已輸入的 SPC（不會套用到其他 PDF）
        S.spc = {k: v for k, v in S.spc.items() if k[0] in files}
        S.files, S.blocks, S.actual, S.tags = files, blocks, actual, tags
        S.page_sources, S.errors = page_sources, errors
        S.ver += 1
        st.rerun()

    for name, err in S.errors.items():
        st.error(f"{name} 無法讀取：{err}")

    if S.files:
        st.subheader("辨識摘要")
        rows = []
        for name in S.files:
            src = S.page_sources.get(name, {})
            b = S.blocks[S.blocks["PDF 檔名"] == name] if not S.blocks.empty else pd.DataFrame()
            a = S.actual[S.actual["PDF 檔名"] == name] if not S.actual.empty else pd.DataFrame()
            t = S.tags[S.tags["PDF 檔名"] == name] if not S.tags.empty else pd.DataFrame()
            rows.append({
                "PDF 檔名": name,
                "總頁數": len(src),
                "文字層頁數": sum(1 for v in src.values() if v == "文字層"),
                "OCR 頁數": sum(1 for v in src.values() if v in ("OCR", "OCR+文字層")),
                "RAW DATA 區塊數": int((b["區塊編號"] > 0).sum()) if not b.empty else 0,
                "PCS": ", ".join(x for x in b["PCS（可修正）"].astype(str) if x) if not b.empty else "",
                "Actual value 筆數": len(a),
                "Tags Dev(3D) 筆數": len(t),
                "需確認筆數": int((a.get("辨識狀態", pd.Series(dtype=str)) != STATUS_OK).sum()
                              + (t.get("辨識狀態", pd.Series(dtype=str)) != STATUS_OK).sum()),
            })
        st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")
        if S.blocks.empty:
            st.warning("沒有找到任何 RAW DATA 標題。請到「📄 原始頁面對照」確認 PDF 內容，"
                       "或在側邊欄勾選「所有頁面都使用 OCR」後重新辨識。")
        else:
            st.success("辨識完成。請依序檢查 ② → ③ → ④ → ⑤ 分頁。")

# ---------------------------------------------------------------- ② blocks
with tab_blocks:
    st.subheader("RAW DATA 區塊與 PCS")
    if S.blocks.empty:
        st.info("尚未辨識任何 PDF，請先到「① 匯入 PDF」。")
    else:
        st.write("每一列是一個 RAW DATA 區塊（從一個 RAW DATA 標題開始，到下一個標題之前，可跨多頁）。"
                 "若 **FAI** 或 **PCS** 辨識錯誤或空白（待確認），可直接點兩下儲存格修正。"
                 "FAI 有多個時用逗號分隔，例如 `3.1,4.1`。")
        st.caption("區塊編號 0 表示「第一個 RAW DATA 標題之前」的內容，無法判斷屬於哪個 PCS。")
        key = f"ed_blocks_{S.ver}"
        view = S.blocks
        st.data_editor(
            view, key=key, hide_index=True, width="stretch",
            on_change=commit_edits, args=(key, "blocks", list(view.index)),
            disabled=[c for c in view.columns
                      if c not in ("FAI（可修正，逗號分隔）", "PCS（可修正）", CONFIRMED_COL)],
            column_config={
                "FAI（可修正，逗號分隔）": st.column_config.TextColumn(width="small"),
                "PCS（可修正）": st.column_config.TextColumn(width="small"),
                CONFIRMED_COL: st.column_config.CheckboxColumn(
                    help="已對照原始頁面確認此區塊沒有問題（例如此區塊本來就沒有 Tags 表格）"),
                "說明": st.column_config.TextColumn(width="large"),
            })

        # ---- 批次修正工具（只有按下按鈕才會修改，不會自動套用）
        st.markdown("#### 批次修正（需要時才使用）")
        st.caption("適用情況：標題沒有寫 FAI（例如「ABC DEF.txt(1)」），或每份報告的標題括號都是 (1) "
                   "造成 PCS 重複。以下工具只會修改您選擇的那一份 PDF，按下按鈕才會套用。")
        fix_list = []
        for f_idx, name in enumerate(S.files):
            fb = S.blocks[(S.blocks["PDF 檔名"] == name) & (S.blocks["區塊編號"] > 0)
                          & ~S.blocks["RAW DATA 標題（辨識）"].astype(str).str.startswith("All runs")]
            if fb.empty:
                continue
            pcs_vals = [str(x) for x in fb["PCS（可修正）"] if str(x).strip()]
            n_dup = len(pcs_vals) - len(set(pcs_vals))
            n_no_fai = int((fb["FAI（可修正，逗號分隔）"].astype(str).str.strip() == "").sum())
            if n_dup or n_no_fai:
                fix_list.append((f_idx, name, fb, n_dup, n_no_fai))

        need_fai = [(f_idx, name, fb) for f_idx, name, fb, _, n in fix_list if n]
        if need_fai:
            ready = [name for f_idx, name, _ in need_fai if _batch_fai_value(f_idx, name)]
            skip = [name for f_idx, name, _ in need_fai if not _batch_fai_value(f_idx, name)]
            st.button(f"⚡ 全部套用 FAI（{len(ready)} 份 PDF）", type="primary",
                      disabled=not ready, on_click=apply_all_fai, args=(need_fai,))
            st.caption("一次把下方每份 PDF「一次填入 FAI」欄位中的值，套用到該 PDF 所有 FAI 空白的區塊。"
                       "請先確認各欄位的 FAI 正確。"
                       + (f"欄位空白、不會套用：{'、'.join(skip)}" if skip else ""))

        for f_idx, name, fb, n_dup, n_no_fai in fix_list:
            with st.expander(f"📄 {name}　（{len(fb)} 個區塊"
                             + (f"，PCS 有重複" if n_dup else "")
                             + (f"，{n_no_fai} 個區塊沒有 FAI" if n_no_fai else "") + "）", expanded=True):
                c1, c2 = st.columns(2)
                with c1:
                    st.write("**PCS 依頁面順序編號**")
                    st.caption(f"把這份 PDF 的 {len(fb)} 個區塊，依頁碼由前到後編為 PCS 1、2、3…"
                               f"{len(fb)}。請先在「📄 原始頁面對照」確認順序正確。")
                    if st.button("套用 PCS 編號", key=f"renum_{S.ver}_{f_idx}"):
                        df = S.blocks.copy()
                        order = fb.sort_values("起始頁").index
                        for k, idx in enumerate(order, start=1):
                            df.at[idx, "PCS（可修正）"] = str(k)
                        S.blocks = df
                        S.ver += 1
                        st.rerun()
                with c2:
                    st.write("**一次填入 FAI**")
                    st.caption("填入後會套用到這份 PDF 所有 FAI 空白的區塊。多個 FAI 用逗號分隔。")
                    file_fai = fai_from_filename(name)
                    fai_val = st.text_input("FAI", value=file_fai, key=f"batchfai_{S.ver}_{f_idx}",
                                            placeholder="例如 5.6", label_visibility="collapsed")
                    if file_fai:
                        st.caption(f"已從檔名讀到 FAI：{file_fai}（可直接修改，確認後按「套用 FAI」）")
                    else:
                        st.caption("檔名中沒有找到「FAI + 數字」，請手動輸入。")
                    if st.button("套用 FAI", key=f"batchfai_btn_{S.ver}_{f_idx}",
                                 disabled=not fai_val.strip()):
                        df = S.blocks.copy()
                        empty = fb.index[fb["FAI（可修正，逗號分隔）"].astype(str).str.strip() == ""]
                        df.loc[empty, "FAI（可修正，逗號分隔）"] = ",".join(
                            x.strip() for x in fai_val.replace("，", ",").split(",") if x.strip())
                        S.blocks = df
                        S.ver += 1
                        st.rerun()

# ---------------------------------------------------------------- ③ SPC
with tab_spc:
    st.subheader("為每份 PDF 的每個 FAI 輸入 SPC")
    if S.blocks.empty:
        st.info("尚未辨識任何 PDF，請先到「① 匯入 PDF」。")
    else:
        st.write("每份 PDF 需要各自輸入 SPC，不會自動套用到其他 PDF。未輸入的 SPC 在結果中會顯示「待確認」。")
        for f_idx, name in enumerate(S.files):
            fais = fai_list_for_file(S.blocks, S.actual, name)
            for x in fais:      # 依 FAI 自動帶入 SPC（只在尚未輸入過時；清空或修改後不會再覆蓋）
                if (name, x) not in S.spc and default_spc(x):
                    S.spc[(name, x)] = default_spc(x)
            done = sum(1 for x in fais if S.spc.get((name, x)))
            with st.expander(f"📄 {name}　（已輸入 {done}/{len(fais)}）", expanded=True):
                if not fais:
                    st.warning("這份 PDF 沒有辨識到 FAI。請到「② RAW DATA 區塊 / PCS」補上 FAI 後再輸入 SPC。")
                    continue
                b = S.blocks[S.blocks["PDF 檔名"] == name]
                groups = sorted({str(g) for g in b["FAI（可修正，逗號分隔）"] if "," in str(g)})
                if groups:
                    st.info("以下 RAW DATA 標題包含多個 FAI：" + "；".join(groups) +
                            "。PDF 沒有標明各 Tag 屬於哪一個 FAI 時，結果會保留群組關係，"
                            "SPC 會以「FAI=SPC」的群組方式列出。")
                cols = st.columns(min(len(fais), 4))
                for i, fai in enumerate(fais):
                    wkey = f"spc_{S.ver}_{f_idx}_{fai}"
                    if wkey not in S:
                        S[wkey] = S.spc.get((name, fai), "")
                    in_fai = [str(fai) in str(g).split(",") for g in b["FAI（可修正，逗號分隔）"]]
                    pcs_list = [str(p) for p, ok in zip(b["PCS（可修正）"], in_fai) if ok and str(p)]
                    with cols[i % len(cols)]:
                        st.text_input(f"FAI {fai} 的 SPC", key=wkey, placeholder="請輸入 SPC",
                                      on_change=save_spc, args=(wkey, name, fai),
                                      help=("出現在 PCS：" + ", ".join(pcs_list)) if pcs_list else None)
                        st.caption(f"共 {len(pcs_list)} 個 PCS")
                        if not S.spc.get((name, fai)):
                            st.caption("⚠️ 待確認（尚未輸入）")
                        elif default_spc(fai) and S.spc.get((name, fai)) == default_spc(fai):
                            st.caption("已依 FAI 自動帶入，可直接修改")

# ---------------------------------------------------------------- ④ results
with tab_results:
    st.subheader("擷取結果與修正")
    if not has_data():
        st.info("尚未辨識任何 PDF，請先到「① 匯入 PDF」。")
    else:
        st.write("可直接修改數值、Tag 名稱、列序/項目或表格中的 FAI。對照原始頁面確認無誤後，請勾選「人工確認」。"
                 "PCS、FAI 群組請在「②」修正，SPC 請在「③」輸入。")
        only_pending = st.toggle("只顯示需確認的列（待確認 / 辨識不確定）", value=False)

        def editor(store_key: str, title: str, editable: list[str], order: list[str]):
            df = S[store_key]
            st.markdown(f"#### {title}（共 {len(df)} 筆）")
            if df.empty:
                st.warning("沒有擷取到任何資料。")
                return
            view = df[df["辨識狀態"] != STATUS_OK] if only_pending else df
            if view.empty:
                st.success("沒有需要確認的列。")
                return
            key = f"ed_{store_key}_{S.ver}_{int(only_pending)}"
            b1, b2, _ = st.columns([1, 1, 4])
            scope = "需確認的列" if only_pending else "全部"
            b1.button(f"☑ {scope}勾選人工確認", key=f"allon_{key}", on_click=set_confirmed,
                      args=(key, store_key, list(view.index), True), width="stretch")
            b2.button(f"☐ {scope}取消人工確認", key=f"alloff_{key}", on_click=set_confirmed,
                      args=(key, store_key, list(view.index), False), width="stretch")
            st.data_editor(
                view, key=key, hide_index=True, width="stretch",
                column_order=order, on_change=commit_edits,
                args=(key, store_key, list(view.index)),
                disabled=[c for c in view.columns if c not in editable],
                column_config={
                    CONFIRMED_COL: st.column_config.CheckboxColumn(),
                    "OCR 信心": st.column_config.NumberColumn(format="%.3f"),
                    "說明": st.column_config.TextColumn(width="large"),
                })

        editor("actual", "GDT 表格 Actual value",
               ["列序/項目", "表格中的 FAI", "Actual value", CONFIRMED_COL],
               ["PDF 檔名", "區塊編號", "PDF 頁碼", "列序/項目", "表格中的 FAI", "Actual value",
                CONFIRMED_COL, "辨識狀態", "說明", "辨識來源", "OCR 信心", "原始辨識文字"])
        editor("tags", "Whole deviation – Tags 表格 Dev(3D)",
               ["Tag 名稱", "Dev(3D)", CONFIRMED_COL],
               ["PDF 檔名", "區塊編號", "PDF 頁碼", "Tag 名稱", "Dev(3D)", CONFIRMED_COL,
                "辨識狀態", "說明", "辨識來源", "OCR 信心", "原始辨識文字"])
        st.caption("「區塊編號」對應「②」中的 RAW DATA 區塊。GDT 表格中的 Deviation 欄位不會被擷取。")

# ---------------------------------------------------------------- ⑤ export
with tab_export:
    st.subheader("待確認清單與匯出")
    if not has_data():
        st.info("尚未辨識任何PDF，請先到「① 匯入 PDF」。")
    else:
        blocks = S.blocks if not S.blocks.empty else pd.DataFrame(columns=["PDF 檔名", "區塊編號"])
        from extractor import ACTUAL_COLUMNS, TAG_COLUMNS
        actual = S.actual if not S.actual.empty else pd.DataFrame(columns=ACTUAL_COLUMNS)
        tags = S.tags if not S.tags.empty else pd.DataFrame(columns=TAG_COLUMNS)
        sheets = build_outputs(blocks, actual, tags, S.spc)
        rev = sheets["Review"]

        c1, c2, c3 = st.columns(3)
        c1.metric("Actual value 筆數", len(sheets["Actual Values"]))
        c2.metric("Tags Dev(3D) 筆數", len(sheets["Tags Dev(3D)"]))
        c3.metric("需人工確認項目", len(rev))

        st.markdown("#### Review：需要人工確認的項目")
        if rev.empty:
            st.success("目前沒有需要確認的項目。")
        else:
            st.write("請對照「📄 原始頁面對照」的頁碼，到 ②、③、④ 分頁修正或確認。修正後此清單會自動更新。")
            st.dataframe(rev, hide_index=True, width="stretch")

        with st.expander("預覽：Actual Values（匯出內容）"):
            st.dataframe(for_display(sheets["Actual Values"]), hide_index=True, width="stretch")
        with st.expander("預覽：Tags Dev(3D)（匯出內容，一個數值一列）"):
            st.dataframe(for_display(sheets["Tags Dev(3D)"]), hide_index=True, width="stretch")
        with st.expander(f"預覽：{WIDE_SHEET}（每個 PCS 一列，所有 Dev(3D) 依序橫向列出）",
                         expanded=True):
            st.dataframe(for_display(sheets[WIDE_SHEET]), hide_index=True, width="stretch")

        st.markdown("#### 匯出")
        if not rev.empty:
            st.warning(f"仍有 {len(rev)} 個項目待確認。可以先匯出，這些項目會列在 Excel 的 Review 工作表，"
                       "並以顏色標示（橘色：待確認、黃色：辨識不確定）。")
        base = export_base_name(list(S.files))
        st.caption(f"匯出檔名：{base}.xlsx")
        st.download_button(f"⬇️ 下載 Excel（Actual Values / Tags Dev(3D) / {WIDE_SHEET} / Review）",
                           data=to_excel_bytes(sheets), type="primary",
                           file_name=f"{base}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        cc = st.columns(5)
        cc[0].download_button("CSV：Actual Values", to_csv_bytes(sheets["Actual Values"]),
                              file_name=f"{base}_Actual_Values.csv", mime="text/csv")
        cc[1].download_button("CSV：Tags Dev(3D)", to_csv_bytes(sheets["Tags Dev(3D)"]),
                              file_name=f"{base}_Tags_Dev3D.csv", mime="text/csv")
        cc[2].download_button("CSV：Dev(3D) 每個PCS一列", to_csv_bytes(sheets[WIDE_SHEET]),
                              file_name=f"{base}_Dev3D_per_PCS.csv", mime="text/csv")
        cc[3].download_button("CSV：Review", to_csv_bytes(rev),
                              file_name=f"{base}_Review.csv", mime="text/csv")
        cc[4].download_button("CSV：全部（ZIP）", to_csv_zip(sheets),
                              file_name=f"{base}_CSV.zip", mime="application/zip")

# ---------------------------------------------------------------- page viewer
with tab_view:
    st.subheader("原始頁面對照")
    if not S.files:
        st.info("尚未匯入 PDF。")
    else:
        c1, c2 = st.columns([3, 1])
        name = c1.selectbox("PDF 檔案", list(S.files))
        n_pages = page_count(S.files[name])
        page_no = c2.number_input("頁碼", min_value=1, max_value=n_pages, value=1, step=1)
        src = S.page_sources.get(name, {}).get(page_no, "")
        st.caption(f"第 {page_no} / {n_pages} 頁　辨識來源：{src}")
        st.image(cached_page_png(S.files[name], int(page_no)), width="stretch")
