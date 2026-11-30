import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import io
import os
import glob
import shutil
import time
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ==========================================
# CẤU HÌNH THƯ MỤC GOOGLE DRIVE CỦA TEAM (HARDCODE)
# ==========================================
TEAM_DRIVE_URL = "https://drive.google.com/drive/folders/1XvPdexOCJ7Pbkyz6J67eyYA7c_O8k0lV?usp=sharing"

st.set_page_config(page_title="Game P&L Forecast Tool - longht (Vplay)", layout="wide", page_icon="🎮")
st.title("🎮 Game P&L Forecast Tool - Tác giả: longht (Vplay)")

# ==========================================
# CUSTOM CSS FOR EXCEL-LIKE TABLE
# ==========================================
st.markdown("""
<style>
    .section-title { font-size: 18px; font-weight: 600; color: #1E293B; margin-top: 10px; margin-bottom: 8px; }
    .dataframe-container { overflow-x: auto; margin-bottom: 20px; }
    table.custom-pnl { width: 100%; border-collapse: collapse; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; font-size: 13px; color: #E2E8F0; background-color: #0F172A; }
    table.custom-pnl th { background-color: #0B3E45; color: white; font-weight: bold; text-align: center; padding: 8px 5px; border: 1px solid #1E293B; min-width: 100px; }
    table.custom-pnl th:first-child { background-color: #002B36; text-align: left; min-width: 200px; position: sticky; left: 0; z-index: 10; }
    table.custom-pnl td { padding: 6px 8px; text-align: right; border: 1px solid #334155; }
    table.custom-pnl td:first-child { text-align: left; font-weight: 500; position: sticky; left: 0; background-color: #0F172A; z-index: 9; border-right: 2px solid #475569; }
    
    table.custom-pnl tr.row-nru td { background-color: #F59E0B; color: black; font-weight: bold; }
    table.custom-pnl tr.row-dau td { background-color: #D97706; color: white; font-weight: bold; }
    table.custom-pnl tr.row-mau td { background-color: #EA580C; color: white; font-weight: bold; }
    table.custom-pnl tr.row-cost td { background-color: #FBBF24; color: black; }
    table.custom-pnl tr.row-rev-total td { background-color: #DC2626; color: white; font-weight: bold; }
    table.custom-pnl tr.row-spent-header td { background-color: #94A3B8; color: black; font-weight: bold; text-align: left;}
    table.custom-pnl tr.row-opex td { background-color: #FCD34D; color: black; }
    table.custom-pnl tr.row-total-cost td { background-color: #DC2626; color: white; font-weight: bold; }
    
    table.custom-pnl tr.row-profit-month td { background-color: white; color: black; }
    table.custom-pnl tr.row-profit-month td.positive { background-color: #22C55E; color: white; }
    table.custom-pnl tr.row-profit-cum td { background-color: white; color: black; font-weight: bold; }
    table.custom-pnl tr.row-profit-cum td.positive { background-color: #22C55E; color: white; }
    table.custom-pnl tr.row-roi td { background-color: white; color: black; }
</style>
""", unsafe_allow_html=True)

# ==========================================
# NỘI DUNG HƯỚNG DẪN & FAQ
# ==========================================
MANUAL_TEXT = """
### 🛠️ PHẦN 1: HƯỚNG DẪN SỬ DỤNG (USER MANUAL)

**Bước 1: Khởi tạo & Quản lý dự án**
*   **Tạo mới:** Ở thanh menu bên trái (Sidebar), chọn `➕ Tạo Dự Án Mới`. Nhập tên dự án và số tháng dự phóng, sau đó bấm **Tạo & Lưu**.
    > 💡 **Mẹo (Số tháng dự phóng):** Tool mặc định gợi ý 25 tháng cho chu kỳ 2 năm. Lý do là để báo cáo P&L tính toán trọn vẹn LTV của những user tham gia ở tháng thứ 24 (tháng cuối cùng). Nếu chỉ toor chức 24 tháng, doanh thu Cohort của tệp user tháng 24 sẽ bị cắt ngang, khiến báo cáo không phản ánh đủ giá trị vòng đời.
*   **Thêm nền tảng (Platform) / Thị trường:** Mặc định hệ thống tạo sẵn Android và iOS. Tính năng `➕ Thêm Nền Tảng Mới` cho phép bạn tạo thêm các Kênh (VD: Web, PC, Mini-app) hoặc **Thị trường (VD: Global, SEA, ThaiLand)**. Mỗi Platform/Thị trường được tạo thêm sẽ có một cụm bảng cấu hình (NRU, RR, LTV) hoàn toàn độc lập, rất tiện để phân tích chéo.
*   **Lưu & Khôi phục dữ liệu:** 
    *   *Lưu trữ (Save):* Bấm nút **📥 Tải File Cấu Hình Input** ở Tab cuối cùng để lưu số liệu xuống máy.
    *   *Khôi phục từ máy tính:* Kéo thả một hoặc NHIỀU file Excel Input vào ô **📤 Tải Lên Dữ Liệu (Excel)** ở thanh menu.
    *   *Khôi phục từ Google Drive:* Bấm nút Đồng bộ ở thanh Menu trái để nạp kho dự án Team.

**Bước 2: Cấu hình Tham số & Chi phí cố định**
*   **Tab ⚙️ Tham Số & Định Phí:** Tại đây bạn hãy khai báo Tỷ giá USD, Rev Share Dev, VAT, Payment Fee và **Tỷ lệ Pre-launch quay lại ngày OB (%)** riêng biệt cho từng dự án. Bên dưới là bảng chi phí cố định (Lương, Server...).
*   **💡 Lưu ý quan trọng về CPN:** Tại bảng Chi phí Cố định, bạn thấy mục **Branding (Marketing)**. Số tiền này sẽ được cộng với chi phí UA (User Acquisition) để tính ra chỉ số **CPN (Cost Per New User)** thực tế trên báo cáo tổng hợp.

**Bước 3: Lên kế hoạch Traffic & Phân bổ 30 ngày OB**
Chuyển sang Tab của từng nền tảng (VD: 📱 Android) để thao tác:
*   **Bảng Kế hoạch Traffic Tháng:** Nhập số lượng User (NRU) và Giá mua 1 User (CPN) cho từng tháng.
    > ⚠️ **Chú ý:** Dòng **`🔒 Month OB (Auto)`** đã được khóa. Bạn KHÔNG nhập số vào dòng này.
*   **Chi tiết Phân bổ 30 Ngày OB:** Mở lịch 📅 bên dưới. Tại đây, bạn có 2 lựa chọn:
    1.  *Cách tự động:* Nhập Tổng NRU và CPN trung bình $\rightarrow$ Bấm nút **⚡ Chia mốc dồn đầu (50-20-30)**.
    2.  *Cách thủ công:* Gõ tay (hoặc copy/paste từ Excel) trực tiếp từng ngày (Day 1 $\rightarrow$ Day 30).
    *Số liệu từ bảng 30 ngày sẽ tự động cuộn lên chốt cho dòng `🔒 Month OB (Auto)` ở bảng trên.*

**Bước 4: Thiết lập Retention Rate (RR) & LTV**
*   **Retention Rate (Tỷ lệ giữ chân):** Khai báo tỷ lệ user mở lại game ở các mốc D1, D3, D7... D360.
*   **LTV (Lifetime Value):** Khai báo doanh thu tích lũy trung bình trên 1 user. Bạn có thể chia nhiều Phase.
    > ⚠️ **QUY TẮC CỐT LÕI:** LTV là giá trị lũy kế, nên mốc ngày hôm sau **BẮT BUỘC phải $\ge$** mốc ngày hôm trước.

**Bước 5: Chạy mô phỏng & Xuất báo cáo**
Tại Tab **📊 Báo Cáo P&L Tổng Hợp**:
1.  Bấm nút đỏ **🚀 Chạy Mô Phỏng Tổng Đa Nền Tảng**.
2.  Bấm nút **📊 Tải Báo Cáo P&L & Cấu Hình (Excel)** để xuất file báo cáo.

**Bước 6: So sánh với Kho Dự án mẫu (Benchmark)**
Chuyển sang Tab **📈 So Sánh & Benchmark**. Tại đây bạn có thể tải Template Mẫu, nạp số thực tế và tích chọn các dự án thực tế để hệ thống tự vẽ biểu đồ đè lên đường Kế hoạch hiện tại.

---

### ❓ PHẦN 2: CÂU HỎI THƯỜNG GẶP (FAQ)

**Q1: Tính năng "Tỷ lệ Pre-launch quay lại ngày OB (%)" hoạt động ra sao?**
👉 Mô phỏng việc User đăng ký trước đổ bộ vào game. Hệ thống lấy: `NRU Pre-launch × Tỷ lệ Comeback` và cộng thẳng số lượng user này vào Ngày 1 (D1) của tháng OB. Lượng user này không làm tăng thêm chi phí Marketing của tháng OB.

**Q2: Làm sao để ghi đè (Hardcode) Doanh thu thực tế của các tháng cũ cho khớp số?**
👉 Để đảm bảo màn hình Tool gọn gàng, tính năng ghi đè doanh thu được chạy ngầm. Bạn hãy tải file **Cấu hình Input** về máy, mở sheet **"Custom Revenue"**, nhập doanh thu thực tế vào tháng bạn muốn ghi đè rồi up lại lên Tool. Tool sẽ tự ưu tiên lấy số đó để tính toán Profit, Rev Share, VAT... thay vì công thức NRU x LTV mặc định.

**Q3: Tại sao bảng P&L Tổng hợp lại bị "âm" Doanh thu một cách vô lý?**
👉 Vì LTV là doanh thu tích lũy, nó không được phép giảm. Nếu bạn nhập LTV D14 thấp hơn LTV D7, hệ thống sẽ hiểu là user bị "âm tiền" (hoàn tiền) $\rightarrow$ kéo sập toàn bộ doanh thu.

**Q4: Peak DAU và MAU mang ý nghĩa gì?**
*   **Peak DAU:** Là số lượng người chơi đăng nhập (DAU) cao nhất đạt được trong tháng đó.
*   **MAU:** Tổng số lượng User duy nhất (Unique) vào game trong tháng.

**Q5: Tại sao tôi gỡ License Fee ra khỏi công thức tính CPN?**
👉 Vì CPN (Cost Per New User) dùng để đánh giá hiệu quả mua user (Marketing Efficiency). License Fee là chi phí cố định (Fixed Cost) thường trả 1 cục lớn ban đầu. Nếu tính LF vào CPN, tháng đầu tiên ra mắt CPN sẽ bị đội lên vô lý, gây hiểu lầm về hiệu quả chiến dịch UA.
"""

@st.dialog("📖 SỔ TAY HƯỚNG DẪN & FAQ", width="large")
def show_manual_dialog():
    st.markdown(MANUAL_TEXT)

# ==========================================
# KHỞI TẠO DỮ LIỆU & MOCK DATA CHO DỰ ÁN MẪU
# ==========================================
ALL_D_COLS = ["D1", "D3", "D7", "D14", "D30", "D60", "D90", "D180", "D210", "D240", "D270", "D300", "D330", "D360"]
ALL_RR_COLS = ["D1", "D3", "D7", "D14", "D30", "D60", "D90", "D180", "D360"]
ALL_D_TARGETS = [3, 7, 14, 30, 60, 90, 180, 210, 240, 270, 300, 330, 360]

def get_chart_month_labels(num_months):
    if num_months == 0: return []
    if num_months == 1: return ["PRE-LAUNCH"]
    labels = ["PRE-LAUNCH", "MONTH OB"]
    for i in range(1, num_months - 1):
        labels.append(f"MONTH OB+{i}")
    return labels

# --- FIX --- Hàm khởi tạo dữ liệu mẫu chuẩn, bao gồm đầy đủ các cột chi phí
def get_dummy_sample_project():
    labels_12 = get_chart_month_labels(12)
    months_label = labels_12
    
    # Khởi tạo Fixed Costs chuẩn
    fc_sample = pd.DataFrame({
        "Tháng": months_label,
        "Nhân sự (VNĐ)": [200000000] * 12,
        "Server (VNĐ)": [150000000] * 12,
        "License Fee (VNĐ)": [0] * 12,
        "Branding (Marketing) (VNĐ)": [100000000] * 12
    })
    
    return {
        "Android": {
            "NRU": pd.DataFrame({"Tháng": labels_12, "NRU": [80000, 40000, 20000, 15000, 10000, 10000, 8000, 8000, 6000, 5000, 5000, 4000]}),
            "Revenue": pd.DataFrame({"Tháng": labels_12, "Doanh Thu (VNĐ)": [8e9, 6e9, 4e9, 3e9, 2.5e9, 2e9, 1.8e9, 1.5e9, 1.2e9, 1e9, 0.8e9, 0.5e9]}),
            "CPN": pd.DataFrame({"Tháng": labels_12, "CPN (VNĐ)": [15000, 25000, 25000, 25000, 25000, 25000, 25000, 25000, 25000, 25000, 25000, 25000]}),
            "LTV": pd.DataFrame({"Ngày": ALL_D_COLS, "LTV (VNĐ)": [10000, 15000, 30000, 45000, 60000, 75000, 90000, 110000, 115000, 120000, 125000, 130000, 135000, 140000]}),
            "RR": pd.DataFrame({"Ngày": ALL_RR_COLS, "RR (%)": [40.0, 20.0, 10.0, 6.0, 3.5, 1.5, 0.8, 0.4, 0.1]})
        },
        "iOS": {
            "NRU": pd.DataFrame({"Tháng": labels_12, "NRU": [40000, 20000, 10000, 8000, 5000, 5000, 4000, 4000, 3000, 2500, 2500, 2000]}),
            "Revenue": pd.DataFrame({"Tháng": labels_12, "Doanh Thu (VNĐ)": [4e9, 3e9, 2e9, 1.5e9, 1.2e9, 1e9, 0.9e9, 0.7e9, 0.6e9, 0.5e9, 0.4e9, 0.3e9]}),
            "CPN": pd.DataFrame({"Tháng": labels_12, "CPN (VNĐ)": [20000, 32000, 32000, 32000, 32000, 32000, 32000, 32000, 32000, 32000, 32000, 32000]}),
            "LTV": pd.DataFrame({"Ngày": ALL_D_COLS, "LTV (VNĐ)": [15000, 25000, 45000, 65000, 85000, 105000, 120000, 150000, 155000, 160000, 165000, 170000, 175000, 180000]}),
            "RR": pd.DataFrame({"Ngày": ALL_RR_COLS, "RR (%)": [45.0, 25.0, 12.0, 8.0, 5.0, 3.0, 1.5, 0.8, 0.2]})
        },
        "Fixed Costs": fc_sample
    }

if "sample_projects" not in st.session_state:
    st.session_state.sample_projects = {
        "🎮 Game RPG Mẫu A (Thành công)": get_dummy_sample_project()
    }

def get_sample_template_excel():
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        dummy = get_dummy_sample_project()
        for p, data in dummy.items():
            if p == "Fixed Costs":
                data.to_excel(writer, sheet_name="Fixed Costs", index=False)
            else:
                data["NRU"].to_excel(writer, sheet_name=f"NRU {p}", index=False)
                data["Revenue"].to_excel(writer, sheet_name=f"Revenue {p}", index=False)
                data["CPN"].to_excel(writer, sheet_name=f"CPN {p}", index=False)
                data["LTV"].to_excel(writer, sheet_name=f"LTV {p}", index=False)
                data["RR"].to_excel(writer, sheet_name=f"RR {p}", index=False)
    buffer.seek(0)
    return buffer

def load_sample_project(excel_data, sample_name):
    plats = set()
    for sheet in excel_data.sheet_names:
        if sheet.startswith("NRU "): plats.add(sheet.replace("NRU ", ""))
    
    project_data = {}
    for p in plats:
        project_data[p] = {
            "NRU": pd.read_excel(excel_data, f"NRU {p}").fillna(0),
            "Revenue": pd.read_excel(excel_data, f"Revenue {p}").fillna(0),
            "LTV": pd.read_excel(excel_data, f"LTV {p}").fillna(0),
            "RR": pd.read_excel(excel_data, f"RR {p}").fillna(0)
        }
        if f"CPN {p}" in excel_data.sheet_names:
            project_data[p]["CPN"] = pd.read_excel(excel_data, f"CPN {p}").fillna(0)
        else:
            project_data[p]["CPN"] = pd.DataFrame()
    
    # --- FIX --- Load thêm sheet Fixed Costs nếu có
    if 'Fixed Costs' in excel_data.sheet_names:
        project_data["Fixed Costs"] = migrate_month_ob(pd.read_excel(excel_data, sheet_name='Fixed Costs').fillna(0))
    else:
        # Fallback nếu file excel cũ không có sheet Fixed Costs
        dummy = get_dummy_sample_project()
        project_data["Fixed Costs"] = dummy["Fixed Costs"]
            
    st.session_state.sample_projects[sample_name] = project_data

def get_default_fixed_costs(total_months=25):
    months_label = ["Pre-launch", "🔒 Month OB (Auto)"] + [f"Month OB+{i}" for i in range(1, total_months - 1)]
    return pd.DataFrame({
        "Tháng": months_label,
        "Nhân sự (VNĐ)": [400000000, 200000000] + [200000000] * (total_months - 2),
        "Server (VNĐ)": [0, 200000000] + [200000000] * (total_months - 2),
        "License Fee (VNĐ)": [675000000, 1000000000] + [0] * (total_months - 2),
        "Branding (Marketing) (VNĐ)": [675000000, 800000000] + [50000000] * (total_months - 2)
    })

def get_default_traffic(total_months=25, is_android=True):
    months_label = ["Pre-launch", "🔒 Month OB (Auto)"] + [f"Month OB+{i}" for i in range(1, total_months - 1)]
    return pd.DataFrame({
        "Tháng": months_label,
        "NRU": [10000 if is_android else 5000, 100000 if is_android else 50000] + [70000 if is_android else 30000] * (total_months - 2),
        "CPN (VNĐ)": [15000 if is_android else 20000, 25000 if is_android else 32000] + [25000 if is_android else 32000] * (total_months - 2)
    })

def get_default_ob_daily(total_ob_nru, default_cpn):
    weights = np.zeros(30)
    weights[0:3] = [0.25, 0.15, 0.10]
    weights[3:7] = 0.05
    weights[7:30] = 0.30 / 23
    nru_days = np.round(weights * total_ob_nru).astype(int)
    nru_days[0] += total_ob_nru - np.sum(nru_days)
    return pd.DataFrame({
        "Ngày": [f"Day {i+1}" for i in range(30)],
        "NRU (Users)": nru_days,
        "CPN (VNĐ)": [default_cpn] * 30
    })

def get_default_ltv(is_android=True):
    if is_android:
        return pd.DataFrame({
            "Phase Name": ["Phase 1 (Tháng OB)", "Phase 2 (Tháng 2&3)", "Phase 3 (Tháng 4+)"],
            "Áp dụng từ Tháng": ["🔒 Month OB (Auto)", "Month OB+1", "Month OB+3"],
            "D1": [9000, 7000, 4500], "D3": [13500, 10500, 7000], "D7": [27000, 22000, 13000],
            "D14": [40000, 33000, 22000], "D30": [54000, 44000, 30000], "D60": [72000, 57000, 35000],
            "D90": [85000, 66000, 40000], "D180": [108000, 80000, 45000], "D210": [112000, 83000, 46000],
            "D240": [116000, 86000, 47000], "D270": [120000, 89000, 48000], "D300": [124000, 92000, 49000],
            "D330": [128000, 95000, 50000], "D360": [132000, 98000, 51000]
        })
    else:
        return pd.DataFrame({
            "Phase Name": ["Phase 1 (Tháng OB)", "Phase 2 (Tháng 2&3)", "Phase 3 (Tháng 4+)"],
            "Áp dụng từ Tháng": ["🔒 Month OB (Auto)", "Month OB+1", "Month OB+3"],
            "D1": [12000, 10000, 6000], "D3": [18000, 15000, 10000], "D7": [36000, 31000, 19000],
            "D14": [55000, 48000, 31000], "D30": [72000, 62000, 45000], "D60": [96000, 81000, 50000],
            "D90": [115000, 93000, 55000], "D180": [144000, 110000, 60000], "D210": [150000, 113000, 61000],
            "D240": [156000, 116000, 62000], "D270": [162000, 119000, 63000], "D300": [168000, 122000, 64000],
            "D330": [174000, 125000, 65000], "D360": [180000, 128000, 66000]
        })

def get_default_rr(is_android=True):
    if is_android:
        return pd.DataFrame({
            "Phase Name": ["Phase 1 (Tháng OB)", "Phase 2 (Tháng 2&3)", "Phase 3 (Tháng 4+)"],
            "Áp dụng từ Tháng": ["🔒 Month OB (Auto)", "Month OB+1", "Month OB+3"],
            "D1": [40.0, 38.0, 35.0], "D3": [20.0, 18.0, 15.0], "D7": [10.0, 9.0, 8.0],
            "D14": [7.0, 6.0, 5.0], "D30": [4.0, 3.5, 3.0], "D60": [2.0, 1.8, 1.5],
            "D90": [1.0, 0.9, 0.8], "D180": [0.5, 0.4, 0.3], "D360": [0.1, 0.1, 0.1]
        })
    else:
        return pd.DataFrame({
            "Phase Name": ["Phase 1 (Tháng OB)", "Phase 2 (Tháng 2&3)", "Phase 3 (Tháng 4+)"],
            "Áp dụng từ Tháng": ["🔒 Month OB (Auto)", "Month OB+1", "Month OB+3"],
            "D1": [45.0, 43.0, 40.0], "D3": [25.0, 23.0, 20.0], "D7": [12.0, 11.0, 10.0],
            "D14": [8.0, 7.5, 7.0], "D30": [5.0, 4.5, 4.0], "D60": [3.0, 2.8, 2.5],
            "D90": [1.5, 1.3, 1.2], "D180": [0.8, 0.7, 0.6], "D360": [0.2, 0.2, 0.2]
        })

def highlight_ob_row(row):
    color = 'background-color: #FFCDD2; color: #B71C1C; font-weight: bold;' if row['Tháng'] == '🔒 Month OB (Auto)' else ''
    return [color] * len(row)

def migrate_month_ob(df):
    if "Tháng" in df.columns:
        df["Tháng"] = df["Tháng"].replace("Month OB", "🔒 Month OB (Auto)")
    if "Áp dụng từ Tháng" in df.columns:
        df["Áp dụng từ Tháng"] = df["Áp dụng từ Tháng"].replace("Month OB", "🔒 Month OB (Auto)")
    return df

def load_project_from_excel(excel_data, imported_proj_name):
    found_plats = []
    for sheet in excel_data.sheet_names:
        if sheet.startswith("Traffic "): found_plats.append(sheet.replace("Traffic ", ""))
    if not found_plats: found_plats = ["Android", "iOS"]
    st.session_state[f"platforms_{imported_proj_name}"] = found_plats
    
    if 'Fixed Costs' in excel_data.sheet_names:
        st.session_state[f"fixed_costs_{imported_proj_name}"] = migrate_month_ob(pd.read_excel(excel_data, sheet_name='Fixed Costs').fillna(0))
    elif 'Traffic Android' in excel_data.sheet_names:
        old_tr = pd.read_excel(excel_data, sheet_name='Traffic Android').fillna(0)
        if "Nhân sự (VNĐ)" in old_tr.columns:
            fc_cols = ["Tháng"] + [c for c in ["Nhân sự (VNĐ)", "Server (VNĐ)", "License Fee (VNĐ)", "Branding (Marketing) (VNĐ)"] if c in old_tr.columns]
            st.session_state[f"fixed_costs_{imported_proj_name}"] = migrate_month_ob(old_tr[fc_cols])
        else:
            st.session_state[f"fixed_costs_{imported_proj_name}"] = get_default_fixed_costs(len(old_tr))
            
    for p in found_plats:
        if f'Traffic {p}' in excel_data.sheet_names:
            tr_df = pd.read_excel(excel_data, sheet_name=f'Traffic {p}').fillna(0)
            ignore_cols = ["Nhân sự (VNĐ)", "Server (VNĐ)", "License Fee (VNĐ)", "Branding (Marketing) (VNĐ)", "Spent", "Marketing (UA+Tax)", "CPN", "LF + Branding"]
            clean_cols = [c for c in tr_df.columns if c not in ignore_cols]
            st.session_state[f"traffic_{p}_{imported_proj_name}"] = migrate_month_ob(tr_df[clean_cols])
        if f'OB Daily {p}' in excel_data.sheet_names:
            st.session_state[f"ob_daily_{p}_{imported_proj_name}"] = pd.read_excel(excel_data, sheet_name=f'OB Daily {p}').fillna(0)
        if f'LTV {p}' in excel_data.sheet_names:
            st.session_state[f"ltv_{p}_{imported_proj_name}"] = migrate_month_ob(pd.read_excel(excel_data, sheet_name=f'LTV {p}').fillna(0))
        
        if f'RR {p}' in excel_data.sheet_names:
            st.session_state[f"rr_{p}_{imported_proj_name}"] = migrate_month_ob(pd.read_excel(excel_data, sheet_name=f'RR {p}').fillna(0))
        else:
            st.session_state[f"rr_{p}_{imported_proj_name}"] = get_default_rr(p=="Android")
            
    if 'Params' in excel_data.sheet_names:
        st.session_state[f"params_{imported_proj_name}"] = pd.read_excel(excel_data, sheet_name='Params').to_dict('records')[0]
        
    if 'Custom Revenue' in excel_data.sheet_names:
        st.session_state[f"custom_revenue_{imported_proj_name}"] = migrate_month_ob(pd.read_excel(excel_data, sheet_name='Custom Revenue').fillna(0))
    else:
        fc = st.session_state[f"fixed_costs_{imported_proj_name}"]
        st.session_state[f"custom_revenue_{imported_proj_name}"] = pd.DataFrame({"Tháng": fc["Tháng"].tolist(), "Doanh Thu Tùy Chỉnh (VNĐ)": [0.0]*len(fc)})

@st.dialog("🔄 Đang đồng bộ từ Google Drive...", width="large")
def sync_from_drive(folder_url):
    try:
        import gdown
    except ImportError:
        st.error("⚠️ Hệ thống chưa được cài đặt thư viện 'gdown'.")
        st.info("Vui lòng thêm thư viện `gdown` vào file `requirements.txt` trên GitHub để sử dụng tính năng này.")
        return

    temp_dir = "temp_drive_sync_data"
    if os.path.exists(temp_dir): shutil.rmtree(temp_dir)
    os.makedirs(temp_dir)

    st.write("⏳ Đang kết nối và tải toàn bộ file trong thư mục...")
    try:
        gdown.download_folder(url=folder_url, output=temp_dir, quiet=False, use_cookies=False)
        excel_files = glob.glob(f"{temp_dir}/*.xlsx")
        
        if not excel_files:
            st.error("❌ Không tìm thấy file .xlsx nào trong thư mục. (Hoặc Thư mục Drive chưa bật Share Public).")
            return

        success_pnl = 0
        success_real = 0
        for filepath in excel_files:
            file_name = os.path.basename(filepath)
            try:
                excel_data = pd.ExcelFile(filepath)
                if file_name.startswith("REAL_"):
                    sample_name = file_name.replace("REAL_", "").replace("_INPUT", "").replace(".xlsx", "")
                    load_sample_project(excel_data, sample_name)
                    success_real += 1
                else: 
                    imported_proj_name = file_name.replace("PNL_", "").replace("_INPUT", "").replace("_Input", "").replace("_Report", "").replace(".xlsx", "")
                    if imported_proj_name not in st.session_state.project_names:
                        st.session_state.project_names.append(imported_proj_name)
                    load_project_from_excel(excel_data, imported_proj_name)
                    success_pnl += 1
            except Exception as e:
                st.warning(f"Lỗi đọc file {file_name}: {e}")

        if success_pnl > 0 or success_real > 0:
            if success_pnl > 0: st.session_state.current_project = st.session_state.project_names[-1]
            st.session_state.drive_synced = True 
            st.success(f"🎉 Đồng bộ thành công: {success_pnl} Dự phóng Kế hoạch | {success_real} Kho mẫu Thực tế!")
            time.sleep(2)
            st.rerun()

    except Exception as e:
        st.error(f"❌ Đồng bộ thất bại. Vui lòng kiểm tra lại Link Drive.")
        st.code(str(e))
    finally:
        if os.path.exists(temp_dir): shutil.rmtree(temp_dir)

def generate_cpn_compare_html(cur_cpn, s_cpn, labels, s_name, cur_name):
    html = '<div class="dataframe-container"><table class="custom-pnl" style="width:100%; margin-bottom: 20px;">'
    html += f'<tr><th style="text-align:center;">Tháng</th><th>CPN Kế Hoạch ({cur_name})</th><th>CPN Thực Tế ({s_name})</th><th style="text-align:center;">Chênh lệch (%)</th></tr>'
    for i in range(len(labels)):
        c_val = cur_cpn[i] if i < len(cur_cpn) else 0
        s_val = s_cpn[i] if i < len(s_cpn) else 0
        
        if s_val > 0:
            diff = (c_val - s_val) / s_val
            diff_str = f"{diff*100:+.2f}%"
            if diff < 0: color = "#22C55E" 
            elif diff > 0: color = "#DC2626" 
            else: color = "white"
        else:
            diff_str = "-"
            color = "white"
            
        html += f'<tr>'
        html += f'<td style="text-align:center;">{labels[i]}</td>'
        html += f'<td>{c_val:,.0f}</td>'
        html += f'<td>{s_val:,.0f}</td>'
        html += f'<td style="color:{color}; font-weight:bold; text-align:center;">{diff_str}</td>'
        html += f'</tr>'
    html += '</table></div>'
    return html

def create_daily_ltv_curve(anchor_points):
    days = sorted(anchor_points.keys())
    max_day = 720
    full_curve = np.zeros(max_day + 1)
    for i in range(len(days) - 1):
        d_start, d_end = days[i], days[i+1]
        v_start, v_end = anchor_points[d_start], anchor_points[d_end]
        full_curve[d_start:d_end+1] = np.linspace(v_start, v_end, d_end - d_start + 1)
    last_day = days[-1]
    last_val = anchor_points[last_day]
    full_curve[last_day:max_day+1] = last_val
    return full_curve

def create_daily_rr_curve(anchor_points):
    days = sorted(anchor_points.keys())
    max_day = 720
    full_curve = np.zeros(max_day + 1)
    for i in range(len(days) - 1):
        d_start, d_end = days[i], days[i+1]
        v_start, v_end = anchor_points[d_start] / 100.0, anchor_points[d_end] / 100.0
        full_curve[d_start:d_end+1] = np.linspace(v_start, v_end, d_end - d_start + 1)
    last_day = days[-1]
    last_val = anchor_points[last_day] / 100.0
    full_curve[last_day:max_day+1] = last_val
    return full_curve

def calculate_platform_dau_phase_mapping(df_traffic, df_ob_daily, df_rr):
    num_months = len(df_traffic)
    rr_mapping = {}
    for _, row in df_rr.iterrows():
        try:
            anchors = {0: 100.0}
            for c in ALL_RR_COLS:
                if c in row and not pd.isna(row[c]):
                    anchors[int(c[1:])] = float(row[c])
            curve = create_daily_rr_curve(anchors)
            if row['Áp dụng từ Tháng'] in df_traffic['Tháng'].values:
                rr_mapping[row['Áp dụng từ Tháng']] = curve
        except: pass
        
    latest_curve = np.zeros(721)
    active_curve = latest_curve
    month_curves = []
    for m in df_traffic['Tháng']:
        if m in rr_mapping: active_curve = rr_mapping[m]
        month_curves.append(active_curve)
        
    daily_nru_list = []
    daily_curve_list = []
    
    for m_idx, row in df_traffic.iterrows():
        if row['Tháng'] == "🔒 Month OB (Auto)":
            ob_nrus = df_ob_daily["NRU (Users)"].astype(float).values
            for d in range(30):
                daily_nru_list.append(ob_nrus[d] if d < len(ob_nrus) else 0.0)
                daily_curve_list.append(month_curves[m_idx])
        else:
            nru_daily = float(row['NRU']) / 30.0
            for d in range(30):
                daily_nru_list.append(nru_daily)
                daily_curve_list.append(month_curves[m_idx])
                
    total_days = len(daily_nru_list)
    daily_dau = np.zeros(total_days)
    
    for c_day in range(total_days):
        c_nru = daily_nru_list[c_day]
        if c_nru <= 0: continue
        c_curve = daily_curve_list[c_day]
        for age in range(min(len(c_curve), total_days - c_day)):
            daily_dau[c_day + age] += c_nru * c_curve[age]
            
    mau_arr = np.zeros(num_months)
    for m in range(num_months):
        nru_m = np.sum(daily_nru_list[m*30:(m+1)*30])
        mau_m = nru_m
        mid_month_day = m*30 + 15
        for past_d in range(m*30):
            c_nru = daily_nru_list[past_d]
            if c_nru <= 0: continue
            c_curve = daily_curve_list[past_d]
            age = mid_month_day - past_d
            if age < len(c_curve):
                mr = min(c_curve[age] * 2.0, 1.0)
                mau_m += c_nru * mr
        mau_arr[m] = mau_m
        
    return daily_dau, mau_arr

def calculate_platform_rev_phase_mapping(df_traffic, df_ob_daily, df_ltv):
    num_months = len(df_traffic)
    ltv_mapping = {}
    for _, row in df_ltv.iterrows():
        try:
            anchors = {int(c[1:]): float(row[c]) for c in ALL_D_COLS if c in row}
            curve = create_daily_ltv_curve(anchors)
            if row['Áp dụng từ Tháng'] in df_traffic['Tháng'].values:
                ltv_mapping[row['Áp dụng từ Tháng']] = curve
        except: pass
        
    latest_curve = np.zeros(721)
    active_curve = latest_curve
    month_curves = []
    for m in df_traffic['Tháng']:
        if m in ltv_mapping: active_curve = ltv_mapping[m]
        month_curves.append(active_curve)
        
    daily_nru_list = []
    daily_curve_list = []
    
    for m_idx, row in df_traffic.iterrows():
        if row['Tháng'] == "🔒 Month OB (Auto)":
            ob_nrus = df_ob_daily["NRU (Users)"].astype(float).values
            for d in range(30):
                daily_nru_list.append(ob_nrus[d] if d < len(ob_nrus) else 0.0)
                daily_curve_list.append(month_curves[m_idx])
        else:
            nru_daily = float(row['NRU']) / 30.0
            for d in range(30):
                daily_nru_list.append(nru_daily)
                daily_curve_list.append(month_curves[m_idx])
                
    total_days = len(daily_nru_list)
    daily_rev = np.zeros(total_days)
    for c_day in range(total_days):
        c_nru = daily_nru_list[c_day]
        if c_nru <= 0: continue
        c_curve = daily_curve_list[c_day]
        inc_ltv = np.diff(np.insert(c_curve, 0, 0))[1:]
        for age in range(min(len(inc_ltv), total_days - c_day)):
            daily_rev[c_day + age] += c_nru * inc_ltv[age]
            
    return np.array([np.sum(daily_rev[i*30:(i+1)*30]) for i in range(num_months)])

def format_cell_value(val, is_pct=False, is_usd=False):
    if pd.isna(val) or val == 0: return "0"
    if isinstance(val, str): return val
    if is_pct: return f"{val*100:.2f}%"
    if is_usd: return f"${val:,.2f}"
    return f"{val:,.0f}"

def format_pnl_for_excel(res):
    metrics = [
        'NRU', 'Peak DAU', 'MAU', 'CPN', 'Revenue', 
        'Nhân sự', 'Server', 'License Fee', 'Branding (Marketing)',
        'Marketing (UA+Tax)', # Khôi phục dòng này
        'Revenue share dev', 'VAT', 'Payment channel fee',
        'Tổng Chi Phí', 'Lợi nhuận tháng', 'Lợi Nhuận', 'Tỷ Trọng MKT/REV'
    ]
    df_export = pd.DataFrame({"Dashboard": metrics})
    
    totals = []
    for m in metrics:
        if m == 'NRU': totals.append(res['NRU'].sum())
        elif m == 'Peak DAU': totals.append(res['Peak DAU'].max())
        elif m == 'MAU': totals.append(res['MAU'].max())
        elif m == 'CPN': 
            t_nru = res['NRU'].sum()
            t_mkt_spent = res['Marketing (UA+Tax)'].sum() + res['Branding (Marketing)'].sum()
            totals.append(t_mkt_spent / t_nru if t_nru > 0 else 0)
        elif m == 'Revenue': totals.append(res['Revenue'].sum())
        elif m in ['Nhân sự', 'Server', 'License Fee', 'Branding (Marketing)', 'Marketing (UA+Tax)', 'Revenue share dev', 'VAT', 'Payment channel fee', 'Tổng Chi Phí']:
            totals.append(res[m].sum())
        elif m == 'Lợi Nhuận': totals.append(res['Lợi Nhuận'].iloc[-1])
        elif m == 'Tỷ Trọng MKT/REV': 
            t_rev = res['Revenue'].sum()
            t_mkt_spent = res['Marketing (UA+Tax)'].sum() + res['Branding (Marketing)'].sum()
            totals.append(t_mkt_spent / t_rev if t_rev > 0 else 0)
        else: totals.append(None)
        
    df_export["Total"] = totals
    for _, row in res.iterrows():
        df_export[row['Tháng']] = [row.get(m, None) for m in metrics]
        
    df_with_kpi = pd.DataFrame([[""] + ["KPI"] * (len(df_export.columns) - 1)], columns=df_export.columns)
    df_export = pd.concat([df_with_kpi, df_export], ignore_index=True)
    df_export['Dashboard'] = df_export['Dashboard'].replace('NRU', 'New Registed User')
    return df_export

def generate_report_excel(res_vnd, res_usd, current_platforms, cur_proj):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df_vnd = format_pnl_for_excel(res_vnd)
        df_usd = format_pnl_for_excel(res_usd)
        
        df_vnd.to_excel(writer, sheet_name='P&L Tổng Hợp (VNĐ)', index=False)
        df_usd.to_excel(writer, sheet_name='P&L (USD)', index=False)
        
        for p in current_platforms:
            tr = st.session_state[f"traffic_{p}_{cur_proj}"].copy()
            tr["Tháng"] = tr["Tháng"].replace("🔒 Month OB (Auto)", "Month OB")
            ltv = st.session_state[f"ltv_{p}_{cur_proj}"].copy()
            rr_exp = st.session_state[f"rr_{p}_{cur_proj}"].copy()
            
            if "Áp dụng từ Tháng" in ltv.columns:
                ltv["Áp dụng từ Tháng"] = ltv["Áp dụng từ Tháng"].replace("🔒 Month OB (Auto)", "Month OB")
            if "Áp dụng từ Tháng" in rr_exp.columns:
                rr_exp["Áp dụng từ Tháng"] = rr_exp["Áp dụng từ Tháng"].replace("🔒 Month OB (Auto)", "Month OB")
            
            tr.to_excel(writer, sheet_name=p, startrow=1, index=False)
            ws = writer.sheets[p]
            ws.cell(row=1, column=1, value=f"KẾ HOẠCH TRAFFIC - {p}").font = Font(bold=True)
            
            r_idx_rr = len(tr) + 4
            ws.cell(row=r_idx_rr, column=1, value=f"CẤU HÌNH RETENTION RATE (RR %) - {p}").font = Font(bold=True)
            rr_exp.to_excel(writer, sheet_name=p, startrow=r_idx_rr, index=False)
            
            r_idx_ltv = r_idx_rr + len(rr_exp) + 3
            ws.cell(row=r_idx_ltv, column=1, value=f"CẤU HÌNH LTV - {p}").font = Font(bold=True)
            ltv.to_excel(writer, sheet_name=p, startrow=r_idx_ltv, index=False)

        fill_header = PatternFill(start_color="0B3E45", end_color="0B3E45", fill_type="solid")
        fill_nru = PatternFill(start_color="F59E0B", end_color="F59E0B", fill_type="solid")
        fill_dau = PatternFill(start_color="D97706", end_color="D97706", fill_type="solid")
        fill_mau = PatternFill(start_color="EA580C", end_color="EA580C", fill_type="solid")
        fill_cpn = PatternFill(start_color="FBBF24", end_color="FBBF24", fill_type="solid")
        fill_rev_cost = PatternFill(start_color="DC2626", end_color="DC2626", fill_type="solid")
        fill_spent = PatternFill(start_color="94A3B8", end_color="94A3B8", fill_type="solid")
        fill_opex = PatternFill(start_color="FCD34D", end_color="FCD34D", fill_type="solid")
        fill_profit_pos = PatternFill(start_color="22C55E", end_color="22C55E", fill_type="solid")
        fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

        font_white_bold = Font(color="FFFFFF", bold=True)
        font_black_bold = Font(color="000000", bold=True)
        font_black = Font(color="000000")
        font_white = Font(color="FFFFFF")
        
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

        for sheet_name in ['P&L Tổng Hợp (VNĐ)', 'P&L (USD)']:
            ws = writer.book[sheet_name]
            for cell in ws[1]:
                cell.fill = fill_header
                cell.font = font_white_bold
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin_border
                
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
                row_label = str(row[0].value)
                current_fill = fill_white
                current_font = font_black
                
                if row_label == 'New Registed User':
                    current_fill = fill_nru
                    current_font = font_black_bold
                elif row_label == 'Peak DAU':
                    current_fill = fill_dau
                    current_font = font_white_bold
                elif row_label == 'MAU':
                    current_fill = fill_mau
                    current_font = font_white_bold
                elif row_label == 'CPN':
                    current_fill = fill_cpn
                elif row_label in ['Revenue', 'Tổng Chi Phí']:
                    current_fill = fill_rev_cost
                    current_font = font_white_bold
                elif row_label == 'Spent':
                    current_fill = fill_spent
                    current_font = font_black_bold
                elif row_label in ['Nhân sự', 'Server', 'License Fee', 'Branding (Marketing)', 'Marketing (UA+Tax)', 'Revenue share dev', 'VAT', 'Payment channel fee']:
                    current_fill = fill_opex
                elif row_label == 'Lợi Nhuận':
                    current_font = font_black_bold
                    
                for idx, cell in enumerate(row):
                    cell_font = current_font
                    cell_fill = current_fill
                    
                    if row_label in ['Lợi nhuận tháng', 'Lợi Nhuận'] and idx > 0:
                        if isinstance(cell.value, (int, float)) and cell.value > 0:
                            cell_fill = fill_profit_pos
                            cell_font = font_white if row_label == 'Lợi nhuận tháng' else font_white_bold
                            
                    cell.fill = cell_fill
                    cell.font = cell_font
                    cell.border = thin_border
                    ws.freeze_panes = 'C3'
                    
                    if idx == 0:
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    
                    if idx > 0 and isinstance(cell.value, (int, float)):
                        if "Tỷ Trọng" in row_label:
                            cell.number_format = '0.00%'
                        elif sheet_name == 'P&L (USD)':
                            cell.number_format = '"$"#,##0.00'
                        else:
                            cell.number_format = '#,##0'

        for sheet_name in writer.book.sheetnames:
            ws = writer.book[sheet_name]
            for col in ws.columns:
                max_length = 0
                col_letter = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length: max_length = len(str(cell.value))
                    except: pass
                ws.column_dimensions[col_letter].width = min(max_length + 3, 25)
                
    buffer.seek(0)
    return buffer

def generate_pnl_html(res, is_usd=False):
    total_nru = res['NRU'].sum()
    total_ua_ads = res['Marketing (UA+Tax)'].sum()
    total_branding = res['Branding (Marketing)'].sum()
    
    cpn_total = (total_ua_ads + total_branding) / total_nru if total_nru > 0 else 0

    html = '<div class="dataframe-container"><table class="custom-pnl">'
    html += '<tr><th>Dashboard</th><th>Total</th>'
    for m in res['Tháng']: html += f'<th>{m}</th>'
    html += '</tr>'
    
    html += '<tr><td></td><td>KPI</td>'
    for _ in res['Tháng']: html += '<td>KPI</td>'
    html += '</tr>'
    
    html += f'<tr class="row-nru"><td>New Registed User</td><td>{format_cell_value(total_nru)}</td>'
    for v in res['NRU']: html += f'<td>{format_cell_value(v)}</td>'
    html += '</tr>'

    html += f'<tr class="row-dau"><td>Peak DAU</td><td>{format_cell_value(res["Peak DAU"].max())}</td>'
    for v in res['Peak DAU']: html += f'<td>{format_cell_value(v)}</td>'
    html += '</tr>'
    
    html += f'<tr class="row-mau"><td>MAU</td><td>{format_cell_value(res["MAU"].max())}</td>
