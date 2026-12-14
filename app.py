import os
import random
import openpyxl
import pandas as pd
import streamlit as st

# 1. 網頁基本設定
st.set_page_config(page_title="帳單明細", page_icon="🧾", layout="wide")

# 自訂 CSS 美化字體、縮小頂部留白並優化摘要卡片
st.markdown(
    """
    <style>
    .main { font-family: "Microsoft JhengHei", sans-serif; }
    .block-container { padding-top: 2rem; padding-bottom: 2rem; max-width: 100%; }
    .stMetric { background-color: #f8f9fa; padding: 15px; border-radius: 10px; border-left: 5px solid #0068c9; }
    </style>
""",
    unsafe_allow_html=True,
)

# 2. 系統參數設定
excel_path = "bills.xlsx"
mapping_csv_path = "customer_links.csv"  # 獨立保存固定網址的對照檔，避免重做 Excel 時網址跑掉
BASE_URL = "https://streamlit.app"
ADMIN_CODE = "admin99999"


# ==========================================
# 清理 Excel 表格：刪除全空白列、全空白欄與多餘欄位名稱
# ==========================================
def clean_bill_df(df):
    df = df.replace(r"^\s*$", pd.NA, regex=True)
    df = df.dropna(how="all", axis=0).dropna(how="all", axis=1)
    df.columns = [
        "" if str(col).startswith("Unnamed:") else str(col).strip()
        for col in df.columns
    ]
    return df.fillna("")


# ==========================================
# 自動維護固定網址對照表（編一次就永久有效）
# ==========================================
def sync_and_get_mapping(xlsx_path, csv_path):
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    bill_sheets = [s for s in wb.sheetnames if s != "網址對照表"]
    wb.close()

    existing_map = {}

    # 優先讀取獨立的固定網址對照檔
    if os.path.exists(csv_path):
        df_map = pd.read_csv(csv_path, dtype=str).fillna("")
        for _, row in df_map.iterrows():
            if row["客戶名稱"] and row["代碼"]:
                existing_map[row["客戶名稱"].strip()] = row["代碼"].strip()
    else:
        # 若首次執行，嘗試從 Excel 舊有的「網址對照表」繼承既有的 10 碼數字
        wb_full = openpyxl.load_workbook(xlsx_path)
        if "網址對照表" in wb_full.sheetnames:
            ws = wb_full["網址對照表"]
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] and row[1]:
                    existing_map[str(row[0]).strip()] = str(row[1]).strip()
        wb_full.close()

    # 檢查是否有新客戶尚未分配 10 碼數字（舊客戶完全保留原代碼）
    used_codes = set(existing_map.values())
    updated = not os.path.exists(csv_path)

    for name in bill_sheets:
        if name not in existing_map:
            while True:
                new_code = str(random.randint(1000000000, 9999999999))
                if new_code not in used_codes:
                    used_codes.add(new_code)
                    existing_map[name] = new_code
                    updated = True
                    break

    # 將固定對照表存成獨立的 CSV 檔案
    if updated:
        records = [
            {
                "客戶名稱": name,
                "代碼": code,
                "帳單網址": f"{BASE_URL}/?id={code}",
            }
            for name, code in existing_map.items()
        ]
        pd.DataFrame(records).to_csv(csv_path, index=False, encoding="utf-8-sig")

    code_to_user = {code: name for name, code in existing_map.items()}
    return code_to_user, existing_map, bill_sheets


# ==========================================
# 網頁主流程：讀取網址 ?id=xxxxxxxxxx
# ==========================================
try:
    code_to_user, user_to_code, current_bill_sheets = sync_and_get_mapping(
        excel_path, mapping_csv_path
    )
    query_id = st.query_params.get("id", "").strip()

    # 情況 1：管理員模式 (?id=admin99999)
    if query_id == ADMIN_CODE:
        st.title("🛠️ 管理員後台：客戶帳單網址清單")
        st.info("以下網址已固定綁定客戶名稱，以後更新 Excel 帳單時網址永久有效，可直接複製傳送：")

        link_data = [
            {
                "客戶名稱": name,
                "10碼代碼": code,
                "帳單連結（直接複製）": f"{BASE_URL}/?id={code}",
            }
            for name, code in user_to_code.items()
            if name in current_bill_sheets
        ]
        st.dataframe(
            pd.DataFrame(link_data),
            use_container_width=True,
            hide_index=True,
            column_config={
                "帳單連結（直接複製）": st.column_config.LinkColumn(
                    "帳單連結（點擊直接開啟或複製）"
                )
            },
        )

        st.divider()
        st.subheader("📑 所有客戶帳單預覽")
        if current_bill_sheets:
            tabs = st.tabs(current_bill_sheets)
            for tab, s_name in zip(tabs, current_bill_sheets):
                with tab:
                    raw_df = pd.read_excel(excel_path, sheet_name=s_name)
                    df_admin = clean_bill_df(raw_df)
                    st.dataframe(
                        df_admin, use_container_width=True, hide_index=True
                    )

    # 情況 2：有效客戶代碼 -> 顯示客戶帳單
    elif query_id in code_to_user:
        customer_name = code_to_user[query_id]
        if customer_name not in current_bill_sheets:
            st.warning("⚠️ 目前尚無您的本期帳單資料，如有疑問請聯繫服務人員。")
        else:
            st.title(f"🧾 {customer_name} 的帳單")
            st.divider()

            raw_df = pd.read_excel(excel_path, sheet_name=customer_name)
            df = clean_bill_df(raw_df)

            # 自動偵測金額欄位並顯示頂部摘要卡片
            amount_cols = [
                c
                for c in df.columns
                if any(k in str(c) for k in ["金額", "小計", "總計"])
            ]
            if amount_cols:
                target_col = amount_cols[-1]
                numeric_vals = pd.to_numeric(
                    df[target_col], errors="coerce"
                ).dropna()
                if not numeric_vals.empty:
                    col1, col2 = st.columns(2)
                    col1.metric("帳單項目筆數", f"{len(df)} 筆")
                    col2.metric(
                        f"統計參考 ({target_col})", f"NT$ {numeric_vals.sum():,.0f}"
                    )
                    st.write("")

            # 顯示自適應螢幕寬度與實際高度的帳單表格
            st.dataframe(df, use_container_width=True, hide_index=True)

    # 情況 3：無代碼或代碼錯誤
    else:
        st.warning("⚠️ 無法顯示帳單內容")
        st.write(
            "請確認您點擊的是完整的帳單連結（網址後方需包含 10 位數代碼）。如有疑問請聯繫服務人員。"
        )

except PermissionError:
    st.error(
        "⚠️ Excel 檔案目前正被開啟中！請先關閉 Excel 檔案後再重新整理網頁。"
    )
except Exception as e:
    st.error(f"系統發生錯誤：{e}")
