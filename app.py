import hashlib
import openpyxl
import pandas as pd
import streamlit as st

# 1. 網頁基本設定
st.set_page_config(page_title="帳單明細", page_icon="🧾", layout="wide")

# 自訂 CSS：滿版自適應、手機閱讀優化、清晰表格框線與數字靠右對齊
st.markdown(
    """
    <style>
    .main { font-family: "Microsoft JhengHei", "PingFang TC", sans-serif; }
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; padding-left: 1rem; padding-right: 1rem; max-width: 100%; }
    .stMetric { background-color: #f8f9fa; padding: 12px 15px; border-radius: 8px; border-left: 4px solid #0068c9; }
    
    /* 帳單表格專屬樣式：符合螢幕寬度、手機可順暢滑動且不擠壓文字 */
    .bill-table-wrapper {
        width: 100%;
        overflow-x: auto;
        border: 1px solid #e0e0e0;
        border-radius: 8px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.05);
    }
    .bill-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 15px;
        background-color: #ffffff;
        white-space: nowrap;
    }
    .bill-table th {
        background-color: #f1f5f9;
        color: #1e293b;
        font-weight: 600;
        padding: 10px 14px;
        border-bottom: 2px solid #cbd5e1;
        text-align: center;
    }
    .bill-table td {
        padding: 9px 14px;
        border-bottom: 1px solid #e2e8f0;
        color: #334155;
    }
    .bill-table tr:nth-child(even) {
        background-color: #f8fafc;
    }
    .bill-table tr:hover {
        background-color: #f1f5f9;
    }
    </style>
""",
    unsafe_allow_html=True,
)

# 2. 系統參數設定
excel_path = "bills.xlsx"
BASE_URL = "https://streamlit.app"
ADMIN_CODE = "admin99999"


# ==========================================
# 核心功能：根據客戶名稱產生「永遠固定」的 10 位數代碼
# ==========================================
def get_fixed_code(customer_name):
    raw_str = f"BILL_SYSTEM_2026_{customer_name.strip()}"
    hash_num = int(hashlib.sha256(raw_str.encode("utf-8")).hexdigest(), 16)
    fixed_10_digits = str((hash_num % 9000000000) + 1000000000)
    return fixed_10_digits


# ==========================================
# 智慧清理與格式化 Excel 表格
# ==========================================
def format_bill_html(excel_file, sheet_name):
    # 先不指定表頭完整讀取，避免合併儲存格或上方備註把欄位搞亂
    raw_df = pd.read_excel(excel_file, sheet_name=sheet_name, header=None)
    raw_df = raw_df.replace(r"^\s*$", pd.NA, regex=True)
    # 刪除全空白的列與欄
    raw_df = raw_df.dropna(how="all", axis=0).dropna(how="all", axis=1)

    if raw_df.empty:
        return "<p>目前尚無帳單明細資料。</p>", None, 0

    raw_df = raw_df.reset_index(drop=True)

    # 尋找真正的表頭列（第一列非空儲存格大於等於 2 個的那一列）
    header_idx = 0
    for idx, row in raw_df.iterrows():
        non_empty_count = row.dropna().count()
        if non_empty_count >= 2:
            header_idx = idx
            break

    # 若表頭列上方還有單行抬頭備註（例如日期或公司名），保留下來顯示在上方
    top_notes = []
    for idx in range(header_idx):
        vals = [str(v).strip() for v in raw_df.iloc[idx].dropna().tolist()]
        if vals:
            top_notes.append(" ".join(vals))

    # 設定正式欄位名稱與資料內容
    headers = [
        "" if pd.isna(v) else str(v).strip() for v in raw_df.iloc[header_idx]
    ]
    data_df = raw_df.iloc[header_idx + 1 :].copy()
    data_df.columns = headers
    data_df = data_df.dropna(how="all", axis=0).reset_index(drop=True)

    # 嘗試計算統計參考金額（若有金額、小計、總計欄位）
    summary_amount = None
    amount_cols = [
        c for c in data_df.columns if any(k in str(c) for k in ["金額", "小計", "總計"])
    ]
    if amount_cols:
        target_col = amount_cols[-1]
        # 過濾掉包含「總計」或「合計」文字的列，避免重複加總
        mask = ~data_df.apply(
            lambda r: r.astype(str).str.contains("總計|合計|小計").any(), axis=1
        )
        numeric_vals = pd.to_numeric(
            data_df.loc[mask, target_col], errors="coerce"
        ).dropna()
        if not numeric_vals.empty:
            summary_amount = (target_col, numeric_vals.sum())

    # 組合乾淨對齊的 HTML 表格
    html_parts = []
    if top_notes:
        html_parts.append(
            f"<div style='margin-bottom: 10px; color: #475569; font-size: 14px;'>{' ｜ '.join(top_notes)}</div>"
        )

    html_parts.append("<div class='bill-table-wrapper'><table class='bill-table'>")
    # 表頭
    html_parts.append("<thead><tr>")
    for h in headers:
        html_parts.append(f"<th>{h}</th>")
    html_parts.append("</tr></thead>")

    # 內容列（數字靠右對齊、文字靠左對齊、純整數去掉多餘小數點 .0）
    html_parts.append("<tbody>")
    for _, row in data_df.iterrows():
        is_total_row = row.astype(str).str.contains("總計|合計").any()
        row_style = " style='font-weight: bold; background-color: #fef9c3;'" if is_total_row else ""
        html_parts.append(f"<tr{row_style}>")
        for val in row:
            if pd.isna(val):
                cell_text = ""
                align = "left"
            elif isinstance(val, (int, float)):
                # 如果是整數（例如 150.0），去掉 .0 並加上千分位逗號
                if float(val).is_integer():
                    cell_text = f"{int(val):,}"
                else:
                    cell_text = f"{val:,.2f}"
                align = "right"
            else:
                cell_text = str(val).strip()
                # 嘗試判斷字串是否為純數字
                try:
                    num = float(cell_text.replace(",", ""))
                    if num.is_integer():
                        cell_text = f"{int(num):,}"
                    align = "right"
                except ValueError:
                    align = "left"
            html_parts.append(f"<td style='text-align: {align};'>{cell_text}</td>")
        html_parts.append("</tr>")
    html_parts.append("</tbody></table></div>")

    return "".join(html_parts), summary_amount, len(data_df)


# ==========================================
# 網頁主流程：讀取網址 ?id=xxxxxxxxxx
# ==========================================
try:
    wb = openpyxl.load_workbook(excel_path, read_only=True)
    bill_sheets = [s for s in wb.sheetnames if s != "網址對照表"]
    wb.close()

    user_to_code = {name: get_fixed_code(name) for name in bill_sheets}
    code_to_user = {code: name for name, code in user_to_code.items()}

    query_id = st.query_params.get("id", "").strip()

    # 情況 1：管理員模式 (?id=admin99999)
    if query_id == ADMIN_CODE:
        st.title("🛠️ 管理員後台：客戶帳單網址清單")
        st.info("以下網址已固定綁定客戶名稱，以後更新 Excel 帳單時網址永久不變，可直接複製傳送：")

        link_data = [
            {
                "客戶名稱": name,
                "固定代碼": code,
                "帳單連結（直接複製）": f"{BASE_URL}/?id={code}",
            }
            for name, code in user_to_code.items()
        ]
        st.dataframe(
            pd.DataFrame(link_data), use_container_width=True, hide_index=True
        )

        st.divider()
        st.subheader("📑 所有客戶帳單預覽")
        if bill_sheets:
            tabs = st.tabs(bill_sheets)
            for tab, s_name in zip(tabs, bill_sheets):
                with tab:
                    table_html, _, _ = format_bill_html(excel_path, s_name)
                    st.markdown(table_html, unsafe_allow_html=True)

    # 情況 2：有效客戶代碼 -> 顯示該客戶帳單
    elif query_id in code_to_user:
        customer_name = code_to_user[query_id]
        st.title(f"🧾 {customer_name} 的帳單")
        st.divider()

        table_html, summary_info, row_count = format_bill_html(
            excel_path, customer_name
        )

        if summary_info:
            col_name, total_val = summary_info
            col1, col2 = st.columns(2)
            col1.metric("明細筆數", f"{row_count} 筆")
            col2.metric(f"統計參考 ({col_name})", f"NT$ {total_val:,.0f}")
            st.write("")

        st.markdown(table_html, unsafe_allow_html=True)

    # 情況 3：無代碼或代碼錯誤
    else:
        st.warning("⚠️ 無法顯示帳單內容")
        st.write(
            "請確認您點擊的是完整的帳單連結（網址後方需包含 10 位數代碼）。如有疑問請聯繫服務人員。"
        )

except Exception as e:
    st.error(f"系統發生錯誤：{e}")
