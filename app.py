"""
納品書集計アプリ（クラウド版）
- 日次集計: 店舗ごとに納品書PDFをアップロード → 分類別金額集計 → Excel出力
- 月次集計: 日次Excelをまとめてアップロード → 月間合計 → Excel出力
"""

import io
import os
import re
from datetime import datetime

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.styles import Font, PatternFill

# ------------------------------------------------------------
# 設定
# ------------------------------------------------------------
APP_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_MASTER_PATH = os.path.join(APP_DIR, "分類マスター.csv")

CATEGORY_ORDER = ["牛肉", "豚肉", "鶏肉", "加工品", "その他"]

CATEGORY_COLORS = {
    "牛肉": "#FDE2E2",
    "豚肉": "#FDE7F3",
    "鶏肉": "#FFF6D6",
    "加工品": "#DBEEFF",
    "その他": "#EEEEEE",
    "合計": "#FFE0B2",
}
TOTAL_ROW_COLOR = "#FFF3E0"

st.set_page_config(page_title="納品書集計アプリ", layout="wide")


# ------------------------------------------------------------
# PDF解析
# ------------------------------------------------------------
def parse_pdf(file) -> tuple[str, str, list[tuple[str, int]]]:
    items = []
    store_name = ""
    delivery_date = ""

    with pdfplumber.open(file) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            for raw_line in text.split("\n"):
                line = raw_line.strip()
                if not line:
                    continue

                m = re.match(r"^(.*\S)\s*御中$", line)
                if m:
                    store_name = m.group(1)
                    continue

                m = re.search(r"納品日：(\d{4}/\d{2}/\d{2})", line)
                if m:
                    delivery_date = m.group(1)
                    continue

                tokens = line.split()
                if not tokens or not re.fullmatch(r"\d{1,3}", tokens[0]):
                    continue

                weight_idx = None
                for i, t in enumerate(tokens):
                    if re.fullmatch(r"\d+\.\d+", t):
                        weight_idx = i
                        break
                if weight_idx is None:
                    continue

                idx = 1
                if idx < len(tokens) and re.fullmatch(r"\d+", tokens[idx]):
                    idx += 1
                name_tokens = []
                while idx < len(tokens) and not re.fullmatch(r"\d+", tokens[idx]):
                    name_tokens.append(tokens[idx])
                    idx += 1
                name = " ".join(name_tokens)
                if not name:
                    continue

                after = tokens[weight_idx + 1:]
                if not after:
                    continue
                last = after[-1]
                amt_token = after[-2] if ("." in last and len(after) >= 2) else last
                amt_token = amt_token.replace(",", "").rstrip("%")
                try:
                    amount = int(amt_token)
                except ValueError:
                    continue

                items.append((name, amount))

    return store_name, delivery_date, items


# ------------------------------------------------------------
# 分類マスター
# ------------------------------------------------------------
def load_master(file_or_path) -> pd.DataFrame:
    df = pd.read_csv(file_or_path, encoding="utf-8-sig")
    df.columns = [c.strip() for c in df.columns]
    df["キーワード"] = df["キーワード"].astype(str).str.strip()
    df["分類"] = df["分類"].astype(str).str.strip()
    return df


def classify(name: str, master_df: pd.DataFrame) -> str:
    for _, row in master_df.iterrows():
        kw = row["キーワード"]
        if kw and kw in name:
            return row["分類"]
    return "その他"


# ------------------------------------------------------------
# 集計表作成
# ------------------------------------------------------------
def make_summary(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=["店舗"] + CATEGORY_ORDER + ["合計"])

    pivot = df.pivot_table(index="店舗", columns="分類", values="金額", aggfunc="sum", fill_value=0)
    for cat in CATEGORY_ORDER:
        if cat not in pivot.columns:
            pivot[cat] = 0
    other_cats = [c for c in pivot.columns if c not in CATEGORY_ORDER]
    pivot = pivot[CATEGORY_ORDER + other_cats]
    pivot["合計"] = pivot.sum(axis=1)

    total_row = pivot.sum(axis=0)
    total_row.name = "全店合計"
    out = pd.concat([pivot, total_row.to_frame().T])
    return out.reset_index().rename(columns={"index": "店舗"})


# ------------------------------------------------------------
# 表示用スタイル
# ------------------------------------------------------------
def style_summary(df: pd.DataFrame):
    fmt = {c: "{:,.0f}" for c in df.columns if c != "店舗"}
    styler = df.style.format(fmt)

    for cat, color in CATEGORY_COLORS.items():
        if cat in df.columns:
            styler = styler.set_properties(subset=[cat], **{"background-color": color})

    def highlight_total_row(row):
        if row["店舗"] == "全店合計":
            return [f"font-weight: bold; background-color: {TOTAL_ROW_COLOR}"] * len(row)
        return [""] * len(row)

    styler = styler.apply(highlight_total_row, axis=1)
    return styler


def style_unclassified(df: pd.DataFrame):
    if df.empty:
        return df.style
    return df.style.format({"金額合計": "{:,.0f}"}).set_properties(
        subset=["金額合計"], **{"background-color": CATEGORY_COLORS["その他"]}
    )


# ------------------------------------------------------------
# Excel出力（共通）
# ------------------------------------------------------------
def _hex_to_argb(hex_color: str) -> str:
    return "FF" + hex_color.lstrip("#").upper()


def _style_summary_sheet(ws, max_row, max_col, header):
    money_cols = [i for i, name in enumerate(header, start=1) if name != "店舗"]

    for col_idx, col_name in enumerate(header, start=1):
        fill_hex = CATEGORY_COLORS.get(col_name)
        if fill_hex:
            fill = PatternFill(start_color=_hex_to_argb(fill_hex),
                               end_color=_hex_to_argb(fill_hex), fill_type="solid")
            for row in range(1, max_row + 1):
                ws.cell(row=row, column=col_idx).fill = fill

    for row in range(2, max_row + 1):
        for col in money_cols:
            ws.cell(row=row, column=col).number_format = "#,##0"
        if ws.cell(row=row, column=1).value == "全店合計":
            fill = PatternFill(start_color=_hex_to_argb(TOTAL_ROW_COLOR),
                               end_color=_hex_to_argb(TOTAL_ROW_COLOR), fill_type="solid")
            for col in range(1, max_col + 1):
                c = ws.cell(row=row, column=col)
                c.font = Font(bold=True)
                c.fill = fill


def _auto_col_width(ws, df):
    for col_idx, col in enumerate(df.columns, start=1):
        max_len = max(
            [len(str(col))] + [len(str(v)) for v in df[col].astype(str).tolist()]
        ) if len(df) else len(str(col))
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(max_len + 2, 40)


# ------------------------------------------------------------
# 日次Excel出力
# ------------------------------------------------------------
def build_daily_excel(today_detail_df, today_summary_df, unclassified_df, master_df) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        today_summary_df.to_excel(writer, sheet_name="集計", index=False)
        today_detail_df.to_excel(writer, sheet_name="明細", index=False)
        unclassified_df.to_excel(writer, sheet_name="未分類一覧", index=False)
        master_df.to_excel(writer, sheet_name="分類マスター", index=False)

        for sheet_name, df in [("集計", today_summary_df), ("明細", today_detail_df),
                                ("未分類一覧", unclassified_df), ("分類マスター", master_df)]:
            _auto_col_width(writer.sheets[sheet_name], df)

        ws = writer.sheets["集計"]
        header = [c.value for c in ws[1]]
        _style_summary_sheet(ws, ws.max_row, ws.max_column, header)

        if not today_detail_df.empty:
            ws = writer.sheets["明細"]
            amt_col = list(today_detail_df.columns).index("金額") + 1
            for row in range(2, ws.max_row + 1):
                ws.cell(row=row, column=amt_col).number_format = "#,##0"

        if not unclassified_df.empty:
            ws = writer.sheets["未分類一覧"]
            amt_col = list(unclassified_df.columns).index("金額合計") + 1
            fill = PatternFill(start_color=_hex_to_argb(CATEGORY_COLORS["その他"]),
                               end_color=_hex_to_argb(CATEGORY_COLORS["その他"]), fill_type="solid")
            for row in range(1, ws.max_row + 1):
                c = ws.cell(row=row, column=amt_col)
                c.fill = fill
                if row > 1:
                    c.number_format = "#,##0"

    return buf.getvalue()


# ------------------------------------------------------------
# 月次Excel出力
# ------------------------------------------------------------
def build_monthly_excel(monthly_summary_df: pd.DataFrame, daily_list: list[dict],
                        month_label: str) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        monthly_summary_df.to_excel(writer, sheet_name=f"月次集計({month_label})", index=False)

        # 日別内訳シート
        daily_records = []
        for d in daily_list:
            for _, row in d["df"].iterrows():
                if row["店舗"] != "全店合計":
                    rec = {"日付": d["date"], "店舗": row["店舗"]}
                    for cat in CATEGORY_ORDER:
                        rec[cat] = row.get(cat, 0)
                    rec["合計"] = row.get("合計", 0)
                    daily_records.append(rec)
        daily_df = pd.DataFrame(daily_records)
        if not daily_df.empty:
            daily_df.to_excel(writer, sheet_name="日別内訳", index=False)

        ws = writer.sheets[f"月次集計({month_label})"]
        _auto_col_width(ws, monthly_summary_df)
        header = [c.value for c in ws[1]]
        _style_summary_sheet(ws, ws.max_row, ws.max_column, header)

        if not daily_df.empty:
            ws2 = writer.sheets["日別内訳"]
            _auto_col_width(ws2, daily_df)
            amt_cols = [i for i, h in enumerate(daily_df.columns, start=1) if h not in ["日付", "店舗"]]
            for row in range(2, ws2.max_row + 1):
                for col in amt_cols:
                    ws2.cell(row=row, column=col).number_format = "#,##0"

    return buf.getvalue()


# ============================================================
# ページ: 日次集計
# ============================================================
def page_daily():
    st.title("📦 納品書集計アプリ")
    st.caption("店舗ごとに納品書PDFをアップロードし、分類別の金額を集計してExcelでダウンロードできます。")

    if "n_stores" not in st.session_state:
        st.session_state.n_stores = 1

    with st.sidebar:
        st.header("① 店舗ごとにPDFを登録")
        st.caption("店舗名は任意。空欄の場合はPDFから自動取得します。")

        col_add, col_del = st.columns(2)
        with col_add:
            if st.button("＋ 店舗を追加", use_container_width=True):
                st.session_state.n_stores += 1
        with col_del:
            if st.button("− 店舗を削除", use_container_width=True) and st.session_state.n_stores > 1:
                st.session_state.n_stores -= 1

        store_groups = []
        for i in range(st.session_state.n_stores):
            st.markdown(f"**店舗 {i + 1}**")
            name = st.text_input("店舗名（任意）", key=f"store_name_{i}", placeholder="例: 福島駅西口店")
            files = st.file_uploader(
                "PDFファイル（複数選択可）", type="pdf", accept_multiple_files=True, key=f"store_files_{i}"
            )
            store_groups.append({"name": name.strip(), "files": files or []})
            st.divider()

        st.header("② 分類マスターCSV")
        st.caption("差し替える場合のみアップロード（任意）")
        master_file = st.file_uploader("分類マスターCSV", type="csv")

        run = st.button("集計実行", type="primary", use_container_width=True)

    # 分類マスター読み込み
    try:
        if master_file is not None:
            master_df = load_master(master_file)
            master_source = "アップロードされたCSV"
        else:
            master_df = load_master(DEFAULT_MASTER_PATH)
            master_source = "既定の分類マスター.csv"
    except Exception as e:
        st.error(f"分類マスターの読み込みに失敗しました: {e}")
        st.stop()

    with st.expander(f"分類マスターの内容（{master_source}）", expanded=False):
        st.dataframe(master_df, use_container_width=True, hide_index=True)

    if run:
        total_files = sum(len(g["files"]) for g in store_groups)
        if total_files == 0:
            st.warning("PDFファイルを1つ以上アップロードしてください。")
            st.stop()

        today_rows = []
        parse_warnings = []

        for group in store_groups:
            for f in group["files"]:
                try:
                    detected_store, date, items = parse_pdf(io.BytesIO(f.getvalue()))
                except Exception as e:
                    parse_warnings.append(f"{f.name}: 読み込みエラー（{e}）")
                    continue

                if not items:
                    parse_warnings.append(f"{f.name}: 明細が抽出できませんでした")
                    continue

                store = group["name"] or detected_store or "(不明)"
                for name, amount in items:
                    cat = classify(name, master_df)
                    today_rows.append({
                        "店舗": store, "ファイル名": f.name, "納品日": date or "(不明)",
                        "品名": name, "分類": cat, "金額": amount,
                    })

        for w in parse_warnings:
            st.warning(w)

        if not today_rows:
            st.error("有効な明細データがありませんでした。")
            st.stop()

        today_detail_df = pd.DataFrame(today_rows)
        today_summary_df = make_summary(today_detail_df)

        unclass = today_detail_df[today_detail_df["分類"] == "その他"]
        unclassified_df = (
            unclass.groupby(["店舗", "品名"], as_index=False)
            .agg(件数=("金額", "size"), 金額合計=("金額", "sum"))
            .sort_values(["店舗", "金額合計"], ascending=[True, False])
        )

        st.caption("🟥牛肉　🩷豚肉　🟨鶏肉　🟦加工品　⬜その他　🟧合計／全店合計")
        st.subheader("集計表（分類別金額・店舗別）")
        st.dataframe(style_summary(today_summary_df), use_container_width=True, hide_index=True)

        st.subheader(f"未分類（その他）一覧　{len(unclassified_df)}品目 / "
                     f"{unclassified_df['金額合計'].sum():,.0f}円")
        if unclassified_df.empty:
            st.success("未分類の品目はありません。")
        else:
            st.dataframe(style_unclassified(unclassified_df), use_container_width=True, hide_index=True)

        with st.expander("明細データ", expanded=False):
            st.dataframe(today_detail_df.style.format({"金額": "{:,.0f}"}),
                         use_container_width=True, hide_index=True)

        today_str = datetime.now().strftime("%Y%m%d")
        excel_bytes = build_daily_excel(today_detail_df, today_summary_df, unclassified_df, master_df)
        st.download_button(
            "📥 Excelファイルをダウンロード",
            data=excel_bytes,
            file_name=f"納品書集計_{today_str}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    else:
        st.info("左サイドバーでPDFをアップロードし、「集計実行」を押してください。")


# ============================================================
# ページ: 月次集計
# ============================================================
def page_monthly():
    st.title("📊 月次集計")
    st.caption("その月の日次Excelファイル（納品書集計_YYYYMMDD.xlsx）をまとめてアップロードすると月間合計を集計します。")

    with st.sidebar:
        st.header("日次Excelをアップロード")
        st.caption("その月の日次Excelファイルをすべて選択してアップロードしてください。")
        excel_files = st.file_uploader(
            "日次Excelファイル（複数選択可）",
            type=["xlsx"],
            accept_multiple_files=True,
        )
        month_label = st.text_input("集計月（表示用）", value=datetime.now().strftime("%Y年%m月"),
                                    placeholder="例: 2026年6月")
        run = st.button("月次集計を実行", type="primary", use_container_width=True)

    if run:
        if not excel_files:
            st.warning("Excelファイルをアップロードしてください。")
            st.stop()

        all_rows = []
        daily_list = []
        errors = []

        for f in excel_files:
            try:
                df = pd.read_excel(io.BytesIO(f.getvalue()), sheet_name="集計")
                # 全店合計行を除いた店舗別データ
                df = df[df["店舗"] != "全店合計"].copy()
                # 金額列のみ数値に変換
                for col in CATEGORY_ORDER + ["合計"]:
                    if col in df.columns:
                        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

                # ファイル名から日付を取得（納品書集計_YYYYMMDD.xlsx）
                m = re.search(r"(\d{8})", f.name)
                date_str = m.group(1) if m else f.name

                daily_list.append({"date": date_str, "df": df})
                all_rows.append(df)

            except Exception as e:
                errors.append(f"{f.name}: 読み込みエラー（{e}）")

        for e in errors:
            st.warning(e)

        if not all_rows:
            st.error("有効なExcelファイルがありませんでした。日次集計で出力したExcelを使用してください。")
            st.stop()

        # 月次集計: 全ファイルの店舗別・分類別を合算
        combined_df = pd.concat(all_rows, ignore_index=True)
        # 店舗ごとに集計
        agg_cols = {cat: "sum" for cat in CATEGORY_ORDER if cat in combined_df.columns}
        if "合計" in combined_df.columns:
            agg_cols["合計"] = "sum"

        monthly_df = combined_df.groupby("店舗", as_index=False).agg(agg_cols)

        # 全店合計行を追加
        total_row = monthly_df[list(agg_cols.keys())].sum()
        total_row["店舗"] = "全店合計"
        monthly_df = pd.concat([monthly_df, total_row.to_frame().T], ignore_index=True)

        # 表示
        st.success(f"{len(excel_files)}ファイルから集計しました（{month_label}）")
        st.caption("🟥牛肉　🩷豚肉　🟨鶏肉　🟦加工品　⬜その他　🟧合計／全店合計")
        st.subheader(f"月次集計表（{month_label}）")
        st.dataframe(style_summary(monthly_df), use_container_width=True, hide_index=True)

        # 日別内訳
        with st.expander("日別内訳", expanded=False):
            for d in sorted(daily_list, key=lambda x: x["date"]):
                st.markdown(f"**{d['date']}**")
                st.dataframe(d["df"].style.format(
                    {c: "{:,.0f}" for c in d["df"].columns if c != "店舗"}
                ), use_container_width=True, hide_index=True)

        # Excelダウンロード
        month_key = re.sub(r"[年月]", "-", month_label).rstrip("-")
        excel_bytes = build_monthly_excel(monthly_df, daily_list, month_label)
        st.download_button(
            "📥 月次集計Excelをダウンロード",
            data=excel_bytes,
            file_name=f"月次集計_{month_key}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    else:
        st.info("左サイドバーでその月の日次Excelファイルをすべてアップロードし、「月次集計を実行」を押してください。")


# ============================================================
# メイン（ページ切り替え）
# ============================================================
with st.sidebar:
    st.markdown("---")
    page = st.radio(
        "ページ",
        ["📦 日次集計", "📊 月次集計"],
        label_visibility="collapsed",
    )
    st.markdown("---")

if page == "📦 日次集計":
    page_daily()
else:
    page_monthly()
