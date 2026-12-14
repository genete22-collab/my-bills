import hashlib
import openpyxl
import pandas as pd
import streamlit as st

# 1. 網頁基本設定
st.set_page_config(page_title="帳單明細", page_icon="🧾", layout="wide")

# 自訂 CSS 美化字體與版面寬度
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

# 2. 系統參數設定（已設定為你的正式網址）
excel_path = "bills.xlsx"
BASE_URL = "https://my-bills-h2esefbzqsn5tgskzjx4e6.streamlit.app"

ADMIN_CODE = "admin99999"


# ==========================================
# 核心功能：根據客戶名稱產生「永遠固定」的 10 位數代碼
# （不需寫入任何檔案，雲端重啟或重做 Excel 網址都不會變）
# ==========================================
def get_fixed_code(customer_name):
    # 使用固定種子計算雜湊值，確保同一個名字永遠得到同一組 10 位數純數字
    raw_str = f"BILL_SYSTEM_2026_{customer_name.strip()}"
    hash_num = int(hashlib.sha256(raw_str.encode("utf-8")).hexdigest(), 16)
    fixed_10_digits = str((hash_num % 9000000000) + 1000000000)
    return fixed_10_digits


# ==========================================
# 清理 Excel 表格：刪除全空白列與全空白欄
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
# 網頁主流程：讀取網址 ?id=xxxxxxxxxx
# ==========================================
try:
    wb = openpyxl.load_workbook(excel_path, read_only=True)
    # 取得所有客戶分頁（排除舊有的網址對照表分頁）
    bill_sheets = [s for s in wb.sheetnames if s != "網址對照表"]
    wb.close()

    # 建立 { '客戶名稱': '固定10碼' } 與 { '固定10碼': '客戶名稱' } 對照
    user_to_code = {name: get_fixed_code(name) for name in bill_sheets}
    code_to_user = {code: name for name, code in user_to_code.items()}

    # 取得網址上的 id 參數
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
                    raw_df = pd.read_excel(excel_path, sheet_name=s_name)
                    df_admin = clean_bill_df(raw_df)
                    st.dataframe(
                        df_admin, use_container_width=True, hide_index=True
                    )

    # 情況 2：有效客戶代碼 -> 顯示該客戶帳單
    elif query_id in code_to_user:
        customer_name = code_to_user[query_id]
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

        # 顯示符合螢幕寬度的帳單明細表格
        st.dataframe(df, use_container_width=True, hide_index=True)

    # 情況 3：無代碼或代碼錯誤
    else:
        st.warning("⚠️ 無法顯示帳單內容")
        st.write(
            "請確認您點擊的是完整的帳單連結（網址後方需包含 10 位數代碼）。如有疑問請聯繫服務人員。"
        )

except Exception as e:
    st.error(f"系統發生錯誤：{e}")
