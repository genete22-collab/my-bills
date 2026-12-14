import random
import openpyxl
import pandas as pd
import streamlit as st

# 1. 網頁基本設定
st.set_page_config(page_title="專屬帳單明細", page_icon="🧾", layout="wide")

# 自訂 CSS 美化字體與摘要卡片
st.markdown(
    """
    <style>
    .main { font-family: "Microsoft JhengHei", sans-serif; }
    .stMetric { background-color: #f8f9fa; padding: 15px; border-radius: 10px; border-left: 5px solid #0068c9; }
    </style>
""",
    unsafe_allow_html=True,
)

excel_path = "bills.xlsx"  # 你的帳單 Excel 檔名
BASE_URL = "https://my-bills-h2esefbzqsn5tgskzjx4e6.streamlit.app"
  # 已更新為你的正式網址
ADMIN_CODE = "admin99999"  # 管理員專屬代碼，輸入 ?id=admin99999 可看全部與複製連結


# ==========================================
# 自動維護「網址對照表」並產生 10 碼隨機數字
# ==========================================
def sync_and_get_mapping(path):
    wb = openpyxl.load_workbook(path)
    # 取得所有客戶分頁（排除對照表本身）
    bill_sheets = [s for s in wb.sheetnames if s != "網址對照表"]

    # 若還沒有「網址對照表」，自動建立
    if "網址對照表" not in wb.sheetnames:
        ws = wb.create_sheet("網址對照表")
        ws.append(["客戶名稱", "專屬代碼", "專屬網址"])
        existing_map = {}
    else:
        ws = wb["網址對照表"]
        existing_map = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] and row[1]:
                existing_map[str(row[0]).strip()] = str(row[1]).strip()

    # 檢查是否有新客戶尚未分配 10 碼數字
    used_codes = set(existing_map.values())
    updated = False

    for name in bill_sheets:
        if name not in existing_map:
            # 產生不重複的 10 位數純數字（第一位不為 0）
            while True:
                new_code = str(random.randint(1000000000, 9999999999))
                if new_code not in used_codes:
                    used_codes.add(new_code)
                    existing_map[name] = new_code
                    ws.append([name, new_code, f"{BASE_URL}/?id={new_code}"])
                    updated = True
                    break

    if updated:
        wb.save(path)

    # 回傳 { '10碼數字': '客戶名稱' } 的反向查詢字典，以及完整清單
    code_to_user = {code: name for name, code in existing_map.items()}
    return code_to_user, existing_map


# ==========================================
# 網頁主流程：讀取網址 ?id=xxxxxxxxxx
# ==========================================
try:
    code_to_user, user_to_code = sync_and_get_mapping(excel_path)

    # 取得網址上的 id 參數
    query_id = st.query_params.get("id", "").strip()

    # 情況 1：管理員模式 (?id=admin99999) -> 方便你複製所有客戶網址與對帳
    if query_id == ADMIN_CODE:
        st.title("🛠️ 管理員後台：客戶專屬網址清單")
        st.info("以下網址已自動同步至 Excel 的「網址對照表」分頁，可直接複製傳送給客戶：")

        link_data = [
            {
                "客戶名稱": name,
                "10碼代碼": code,
                "專屬連結（直接複製）": f"{BASE_URL}/?id={code}",
            }
            for name, code in user_to_code.items()
        ]
        st.dataframe(
            pd.DataFrame(link_data), use_container_width=True, hide_index=True
        )

        st.divider()
        st.subheader("📑 所有客戶帳單預覽")
        all_sheets = list(user_to_code.keys())
        if all_sheets:
            tabs = st.tabs(all_sheets)
            for tab, s_name in zip(tabs, all_sheets):
                with tab:
                    df_admin = pd.read_excel(
                        excel_path, sheet_name=s_name
                    ).fillna("")
                    st.dataframe(
                        df_admin, use_container_width=True, hide_index=True
                    )

    # 情況 2：有效客戶代碼 -> 直接顯示該客戶專屬帳單
    elif query_id in code_to_user:
        customer_name = code_to_user[query_id]
        st.title(f"🧾 {customer_name} 的專屬帳單")
        st.divider()

        df = pd.read_excel(excel_path, sheet_name=customer_name).fillna("")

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

        # 顯示帳單明細表格
        st.dataframe(df, use_container_width=True, hide_index=True, height=500)

    # 情況 3：無代碼或代碼錯誤 -> 阻擋顯示
    else:
        st.warning("⚠️ 無法顯示帳單內容")
        st.write(
            "請確認您點擊的是完整的專屬帳單連結（網址後方需包含 10 位數專屬代碼）。如有疑問請聯繫服務人員。"
        )

except PermissionError:
    st.error(
        "⚠️ Excel 檔案目前正被開啟中！首次自動產生代碼時請先關閉 Excel 檔案，重新整理網頁後即可正常使用。"
    )
except Exception as e:
    st.error(f"系統發生錯誤：{e}")
