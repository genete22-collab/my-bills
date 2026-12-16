import hashlib
import os
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(page_title="帳單明細", page_icon="🧾", layout="wide")

# 針對 Android 與 iPhone 雙平台優化：強制表格符合螢幕 100% 寬度、自動換行、不需左右滑動
st.markdown(
    """
    <style>
    .main { font-family: "Microsoft JhengHei", "PingFang TC", "Noto Sans TC", sans-serif; }
    .block-container { padding-top: 1.2rem; padding-bottom: 2rem; padding-left: 0.6rem; padding-right: 0.6rem; max-width: 100%; }
    .stMetric { background-color: #f8f9fa; padding: 10px 12px; border-radius: 8px; border-left: 4px solid #0068c9; }
    
    /* 電腦與平板預設表格樣式 */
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
        table-layout: auto;
    }
    .bill-table th {
        background-color: #f1f5f9;
        color: #1e293b;
        font-weight: 600;
        padding: 10px 10px;
        border-bottom: 2px solid #cbd5e1;
        text-align: center;
    }
    .bill-table td {
        padding: 9px 10px;
        border-bottom: 1px solid #e2e8f0;
        color: #334155;
        word-break: break-word;
    }
    .bill-table tr:nth-child(even) { background-color: #f8fafc; }
    .bill-table tr:hover { background-color: #f1f5f9; }

    /* 手機窄螢幕專屬優化（解決 Android 螢幕寬度不足需左右滑動問題） */
    @media (max-width: 640px) {
        .block-container { padding-left: 0.3rem; padding-right: 0.3rem; }
        .bill-table { font-size: 13px; }
        .bill-table th { padding: 7px 4px; font-size: 12px; white-space: normal; }
        .bill-table td { padding: 7px 4px; font-size: 13px; white-space: normal; line-height: 1.3; }
    }
    </style>
    """,
    unsafe_allow_html=True,
)

BASE_URL = "https://" + "my-bills-h2esefbzqsn5tgskzjx4e6.streamlit.app"
ADMIN_CODE = "admin99999"

def get_fixed_code(customer_name):
    raw_str = f"BILL_SYSTEM_2026_{customer_name.strip()}"
    hash_num = int(hashlib.sha256(raw_str.encode("utf-8")).hexdigest(), 16)
    return str((hash_num % 9000000000) + 1000000000)

def scan_all_bill_files():
    all_xlsx = [
        f for f in os.listdir(".")
        if f.lower().endswith(".xlsx") and not f.startswith("~$")
    ]
    brother_files = [f for f in all_xlsx if "弟" in f]
    files = brother_files if brother_files else all_xlsx
    files.sort(key=lambda x: os.path.splitext(x)[0], reverse=True)

    date_to_file = {}
    all_customers = []
    for f in files:
        date_label = os.path.splitext(f)[0]
        date_to_file[date_label] = f
        try:
            wb = openpyxl.load_workbook(f, read_only=True)
            for s in wb.sheetnames:
                s_clean = s.strip()
                if s_clean != "網址對照表" and s_clean not in all_customers:
                    all_customers.append(s_clean)
            wb.close()
        except Exception:
            pass
    return date_to_file, all_customers

def format_bill_html(excel_file, sheet_name):
    wb = openpyxl.load_workbook(excel_file, read_only=True)
    target_sheet = next((s for s in wb.sheetnames if s.strip() == sheet_name), None)
    wb.close()
    if target_sheet is None:
        return None, None, 0

    raw_df = pd.read_excel(excel_file, sheet_name=target_sheet, header=None)
    raw_df = raw_df.replace(r"^\s*$", pd.NA, regex=True).dropna(how="all", axis=0).dropna(how="all", axis=1)
    if raw_df.empty:
        return "<p>該日尚無帳單明細資料。</p>", None, 0

    raw_df = raw_df.reset_index(drop=True)
    header_idx = 0
    for idx, row in raw_df.iterrows():
        if row.dropna().count() >= 2:
            header_idx = idx
            break

    top_notes = []
    for idx in range(header_idx):
        vals = [str(v).strip() for v in raw_df.iloc[idx].dropna().tolist()]
        if vals:
            top_notes.append(" ".join(vals))

    headers = ["" if pd.isna(v) else str(v).strip() for v in raw_df.iloc[header_idx]]
    data_df = raw_df.iloc[header_idx + 1 :].copy()
    data_df.columns = headers
    data_df = data_df.dropna(how="all", axis=0).reset_index(drop=True)

    summary_amount = None
    amount_cols = [c for c in data_df.columns if any(k in str(c) for k in ["金額", "小計", "總計"])]
    if amount_cols:
        target_col = amount_cols[-1]
        mask = ~data_df.apply(lambda r: r.astype(str).str.contains("總計|合計|小計").any(), axis=1)
        numeric_vals = pd.to_numeric(data_df.loc[mask, target_col], errors="coerce").dropna()
        if not numeric_vals.empty:
            summary_amount = (target_col, numeric_vals.sum())

    html_parts = []
    if top_notes:
        html_parts.append(f"<div style='margin-bottom: 10px; color: #475569; font-size: 14px;'>{' ｜ '.join(top_notes)}</div>")

    html_parts.append("<div class='bill-table-wrapper'><table class='bill-table'><thead><tr>")
    for h in headers:
        html_parts.append(f"<th>{h}</th>")
    html_parts.append("</tr></thead><tbody>")

    for _, row in data_df.iterrows():
        is_total_row = row.astype(str).str.contains("總計|合計").any()
        row_style = " style='font-weight: bold; background-color: #fef9c3;'" if is_total_row else ""
        html_parts.append(f"<tr{row_style}>")
        for val in row:
            if pd.isna(val):
                cell_text, align = "", "left"
            elif isinstance(val, (int, float)):
                cell_text = f"{int(val):,}" if float(val).is_integer() else f"{val:,.2f}"
                align = "right"
            else:
                cell_text = str(val).strip()
                try:
                    num = float(cell_text.replace(",", ""))
                    if num.is_integer():
                        cell_text = f"{int(num):,}"
                    align = "right"
                except ValueError:
                    align = "left"
            # 數字欄位保持不折行，避免金額被切斷成兩行；文字欄位自動折行
            nowrap_style = "white-space: nowrap;" if align == "right" else ""
            html_parts.append(f"<td style='text-align: {align}; {nowrap_style}'>{cell_text}</td>")
        html_parts.append("</tr>")
    html_parts.append("</tbody></table></div>")
    return "".join(html_parts), summary_amount, len(data_df)

try:
    date_to_file, all_customers = scan_all_bill_files()
    if not date_to_file:
        st.warning("⚠️ 目前尚未上傳任何帳單檔案。")
        st.stop()

    user_to_code = {name: get_fixed_code(name) for name in all_customers}
    code_to_user = {code: name for name, code in user_to_code.items()}
    query_id = st.query_params.get("id", "").strip()

    if query_id == ADMIN_CODE:
        st.title("🛠️ 管理員後台：客戶帳單網址清單")
        st.success(f"目前系統已自動載入 **{len(date_to_file)}** 天的帳單檔案：{', '.join(date_to_file.keys())}")
        link_data = [
            {"客戶名稱": name, "固定代碼": code, "帳單連結（直接複製）": f"{BASE_URL}/?id={code}"}
            for name, code in user_to_code.items()
        ]
        st.dataframe(pd.DataFrame(link_data), use_container_width=True, hide_index=True)

        st.divider()
        st.subheader("📑 依日期預覽所有客戶帳單")
        selected_admin_date = st.selectbox("選擇要預覽的帳單日期檔案：", list(date_to_file.keys()))
        target_admin_file = date_to_file[selected_admin_date]

        wb_admin = openpyxl.load_workbook(target_admin_file, read_only=True)
        sheets_in_file = [s.strip() for s in wb_admin.sheetnames if s.strip() != "網址對照表"]
        wb_admin.close()

        if sheets_in_file:
            tabs = st.tabs(sheets_in_file)
            for tab, s_name in zip(tabs, sheets_in_file):
                with tab:
                    table_html, _, _ = format_bill_html(target_admin_file, s_name)
                    if table_html:
                        st.markdown(table_html, unsafe_allow_html=True)

    elif query_id in code_to_user:
        customer_name = code_to_user[query_id]
        st.title(f"🧾 {customer_name} 的帳單")

        customer_available_dates = []
        for d_label, f_path in date_to_file.items():
            wb_check = openpyxl.load_workbook(f_path, read_only=True)
            if any(s.strip() == customer_name for s in wb_check.sheetnames):
                customer_available_dates.append(d_label)
            wb_check.close()

        if not customer_available_dates:
            st.info("目前尚無您的帳單資料。")
        else:
            date_tabs = st.tabs([f"📅 {d}" for d in customer_available_dates])
            for tab, d_label in zip(date_tabs, customer_available_dates):
                with tab:
                    target_file = date_to_file[d_label]
                    table_html, summary_info, row_count = format_bill_html(target_file, customer_name)
                    if summary_info:
                        col_name, total_val = summary_info
                        col1, col2 = st.columns(2)
                        col1.metric(f"{d_label} 明細筆數", f"{row_count} 筆")
                        col2.metric(f"{d_label} 統計參考 ({col_name})", f"NT$ {total_val:,.0f}")
                        st.write("")
                    if table_html:
                        st.markdown(table_html, unsafe_allow_html=True)

    else:
        st.warning("⚠️ 無法顯示帳單內容")
        st.write("請確認您點擊的是完整的帳單連結（網址後方需包含 10 位數代碼）。如有疑問請聯繫服務人員。")

except Exception as e:
    st.error(f"系統發生錯誤：{e}")
