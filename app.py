"""
HỆ THỐNG TRA CỨU & BÁO CÁO TỔNG HỢP SỐ LIỆU PHỔ CẬP GIÁO DỤC - XÓA MÙ CHỮ NĂM 2026
SỞ GIÁO DỤC VÀ ĐÀO TẠO TỈNH THÁI NGUYÊN
Phiên bản Web App Độc lập (Viewer Mode) - Tối ưu triển khai Cloud (Render, Streamlit Cloud, v.v.)
"""

import os
import json
import pandas as pd
import streamlit as st
import openpyxl

# ---------------------------------------------------------
# CẤU HÌNH TRANG WEB STREAMLIT
# ---------------------------------------------------------
st.set_page_config(
    page_title="Tổng hợp PCGD & XMC 2026 - Sở GDĐT Thái Nguyên",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Đường dẫn thư mục dữ liệu linh hoạt (tự thích ứng dù Người đẹp up cả thư mục outputs/ hay up thẳng các file ra ngoài root)
CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))

def get_data_file_path(filename):
    """Tìm đường dẫn tệp dữ liệu linh hoạt ở cả outputs/ và thư mục hiện tại."""
    candidates = [
        os.path.join(CURRENT_DIR, "outputs", filename),
        os.path.join(CURRENT_DIR, filename),
        os.path.join(CURRENT_DIR, "..", "outputs", filename)
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    return candidates[0]

OUTPUTS_DIR = os.path.join(CURRENT_DIR, "outputs") if os.path.exists(os.path.join(CURRENT_DIR, "outputs")) else CURRENT_DIR

# ---------------------------------------------------------
# TÙY CHỈNH GIAO DIỆN CSS PHONG CÁCH HÀNH CHÍNH TRANG NHÃ
# ---------------------------------------------------------
st.markdown("""
<style>
    /* Font và khoảng cách chung */
    .main .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
        padding-left: 2rem;
        padding-right: 2rem;
    }
    
    /* Header Quốc hiệu & Đơn vị */
    .gov-header {
        text-align: center;
        border-bottom: 2px solid #1e3a8a;
        padding-bottom: 12px;
        margin-bottom: 20px;
    }
    .gov-title-sub {
        font-size: 13px;
        font-weight: 700;
        color: #475569;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        margin-bottom: 2px;
    }
    .gov-title-main {
        font-size: 24px;
        font-weight: 800;
        color: #1e3a8a;
        text-transform: uppercase;
        margin-top: 4px;
        margin-bottom: 4px;
    }
    .gov-title-desc {
        font-size: 14px;
        color: #64748b;
        font-style: italic;
    }
    
    /* KPI Card */
    .metric-card {
        background: linear-gradient(135deg, #ffffff 0%, #f8fafc 100%);
        border: 1px solid #e2e8f0;
        border-left: 4px solid #1e3a8a;
        border-radius: 8px;
        padding: 12px 16px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.05);
        margin-bottom: 10px;
    }
    .metric-label {
        font-size: 12px;
        font-weight: 600;
        color: #64748b;
        text-transform: uppercase;
    }
    .metric-value {
        font-size: 22px;
        font-weight: 700;
        color: #0f172a;
        margin-top: 2px;
    }
    
    /* Alert sync status */
    .sync-badge {
        display: inline-block;
        background-color: #ecfdf5;
        color: #065f46;
        border: 1px solid #a7f3d0;
        border-radius: 20px;
        padding: 4px 12px;
        font-size: 12px;
        font-weight: 600;
    }
    
    /* Footer */
    .footer-container {
        margin-top: 40px;
        border-top: 1px solid #e2e8f0;
        padding-top: 16px;
        text-align: center;
        color: #64748b;
        font-size: 12px;
    }
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------
# HÀM TẢI DỮ LIỆU CÓ CACHE TỐC ĐỘ CAO
# ---------------------------------------------------------
@st.cache_data(ttl=3600, show_spinner=False)
def load_summary_dashboard():
    """Đọc dữ liệu tổng kết từ summary_dashboard.json."""
    path = get_data_file_path("summary_dashboard.json")
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

@st.cache_data(ttl=3600, show_spinner=False)
def load_metadata():
    """Đọc thông tin độ mới từ last_sync_metadata.json."""
    path = get_data_file_path("last_sync_metadata.json")
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

@st.cache_data(ttl=3600, show_spinner=False)
def read_excel_sheet_cached(file_name, sheet_name=None):
    """Đọc một sheet cụ thể trong file Excel với xử lý sạch triệt để None/NaN."""
    full_path = get_data_file_path(file_name)
    if not os.path.exists(full_path):
        return None
    try:
        # 1. Đọc thô toàn bộ sheet không áp đặt header sai
        if sheet_name:
            df = pd.read_excel(full_path, sheet_name=sheet_name, header=None)
        else:
            df = pd.read_excel(full_path, header=None)
            
        # 2. Xóa sạch mọi giá trị NaN / None thành chuỗi rỗng
        df = df.fillna("")
        
        # 3. Tự động nhận diện dòng tiêu đề chuẩn
        header_row_idx = None
        for idx in range(min(12, len(df))):
            row_vals = [str(x).strip() for x in df.iloc[idx].values if str(x).strip()]
            row_str = " ".join([x.upper() for x in row_vals])
            if ("STT" in row_str or "MÃ QUY TẮC" in row_str or "XÃ/PHƯỜNG" in row_str or "TÊN XÃ" in row_str or "ĐƠN VỊ" in row_str) and len(row_vals) >= 3:
                header_row_idx = idx
                break
                
        if header_row_idx is not None:
            raw_headers = df.iloc[header_row_idx].tolist()
            headers = []
            for i, val in enumerate(raw_headers):
                txt = str(val).strip()
                headers.append(txt if txt and txt.lower() not in ['none', 'nan', '<na>'] else f"Cột {i+1}")
            df_data = df.iloc[header_row_idx + 1:].copy()
            df_data.columns = headers
            df = df_data.reset_index(drop=True)
        else:
            # Đối với sheet tổng hợp (như TONG_HOP_THU): gán tên cột A, B, C... chuẩn Excel
            df.columns = [openpyxl.utils.get_column_letter(i+1) for i in range(df.shape[1])]
            
        # 4. Quét sạch toàn bộ các ô để loại bỏ triệt để chuỗi "None", "nan", "<NA>"
        def _clean_cell(val):
            if pd.isna(val):
                return ""
            s = str(val).strip()
            if s.lower() in ['none', 'nan', '<na>']:
                return ""
            if isinstance(val, float) and val.is_integer():
                return int(val)
            return val
            
        for col in df.columns:
            df[col] = df[col].apply(_clean_cell)
            
        return df
    except Exception as e:
        st.error(f"Lỗi khi đọc sheet '{sheet_name}' từ tệp {file_name}: {e}")
        return None

@st.cache_data(ttl=3600, show_spinner=False)
def get_excel_sheet_names_cached(file_name):
    """Lấy danh sách các sheet trong file Excel."""
    full_path = get_data_file_path(file_name)
    if not os.path.exists(full_path):
        return []
    try:
        wb = openpyxl.load_workbook(full_path, read_only=True)
        names = wb.sheetnames
        wb.close()
        return names
    except Exception:
        return []


@st.cache_data(ttl=3600, show_spinner=False)
def read_matrix_sheet_smart(file_name, sheet_name):
    """
    Đọc sheet dạng ma trận 92 xã của các biểu tổng hợp cấp học (MN, TH, THCS, XMC)
    Tự động ghép dòng tiêu đề đa tầng thành tên cột có nghĩa, loại bỏ None và định dạng chuẩn.
    """
    full_path = get_data_file_path(file_name)
    if not os.path.exists(full_path):
        return None
    try:
        wb = openpyxl.load_workbook(full_path, data_only=True)
        if sheet_name not in wb.sheetnames:
            return None
        ws = wb[sheet_name]
        
        # Tìm các mốc dòng: dòng bắt đầu header, dòng dữ liệu đầu tiên, dòng tổng cộng
        header_start_row = None
        first_data_row = None
        last_data_row = None
        
        for r in range(1, min(120, ws.max_row + 1)):
            c1 = str(ws.cell(r, 1).value or '').strip()
            c2 = str(ws.cell(r, 2).value or '').strip()
            c3 = str(ws.cell(r, 3).value or '').strip()
            combined = f"{c1} {c2} {c3}".lower()
            
            # Bỏ qua các dòng tiêu đề cơ quan
            if any(ign in combined for ign in ['thời điểm', 'ủy ban', 'sở giáo dục', 'báo cáo số']):
                continue
                
            if any(k in combined for k in ['stt', 'đơn vị', 'tên xã', 'xã/huyện', 'xã, phường', 'xã/phường', 'trường/nhóm']) or c1.lower() == 'tt':
                if header_start_row is None:
                    header_start_row = r
                    
            if (c1 == '1' or c2 == '1') and any(k in combined for k in ['xã', 'phường', 'đại phúc', 'tân cương']):
                if first_data_row is None:
                    first_data_row = r
                    
            if any(k in combined for k in ['tổng cộng', 'cộng']) and r >= 80:
                last_data_row = r
                
        # Nếu là sheet độ tuổi (như M1, 1. TE_TH, 1. THONG KE TTN) không có danh sách xã:
        if first_data_row is None:
            # Đọc theo dạng bảng tổng quát
            rows = []
            for r in range(1, min(100, ws.max_row + 1)):
                row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
                if any(v is not None and str(v).strip() != "" for v in row_vals):
                    cleaned = []
                    for val in row_vals:
                        if val is None or pd.isna(val) or str(val).lower() in ['none', 'nan', '<na>']:
                            cleaned.append("")
                        elif isinstance(val, float) and val.is_integer():
                            cleaned.append(str(int(val)))
                        elif isinstance(val, (int, float)):
                            cleaned.append(f"{val:,.2f}" if isinstance(val, float) and not val.is_integer() else f"{val:,}")
                        else:
                            cleaned.append(str(val).strip())
                    rows.append(cleaned)
            df = pd.DataFrame(rows)
            df.columns = [openpyxl.utils.get_column_letter(i+1) for i in range(df.shape[1])]
            return df
            
        # Xây dựng tiêu đề cột đa tầng
        headers = []
        for c in range(1, ws.max_column + 1):
            parts = []
            for r in range(header_start_row, first_data_row):
                v = ws.cell(r, c).value
                if v is not None:
                    txt = str(v).strip().replace('\n', ' ')
                    if txt and not txt.isdigit() and txt.lower() not in ['none', 'nan'] and txt not in parts:
                        parts.append(txt)
            if parts:
                headers.append(" - ".join(parts))
            else:
                headers.append(f"Cột {openpyxl.utils.get_column_letter(c)}")
                
        # Đọc dữ liệu các dòng xã đến dòng tổng cộng (hoặc dòng max)
        end_r = last_data_row if last_data_row else ws.max_row
        data_rows = []
        for r in range(first_data_row, end_r + 1):
            row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            # Bỏ qua dòng hoàn toàn rỗng
            if any(v is not None and str(v).strip() != "" for v in row_vals):
                cleaned = []
                for val in row_vals:
                    if val is None or pd.isna(val) or str(val).lower() in ['none', 'nan', '<na>']:
                        cleaned.append("")
                    elif isinstance(val, float) and val.is_integer():
                        cleaned.append(str(int(val)))
                    elif isinstance(val, (int, float)):
                        cleaned.append(f"{val:,.2f}" if isinstance(val, float) and not val.is_integer() else f"{val:,}")
                    else:
                        cleaned.append(str(val).strip())
                data_rows.append(cleaned)
                
        df = pd.DataFrame(data_rows, columns=headers)
        return df
    except Exception as e:
        st.error(f"Lỗi khi đọc bảng ma trận: {e}")
        return None

# ---------------------------------------------------------
# TẢI DỮ LIỆU BAN ĐẦU
# ---------------------------------------------------------
dashboard_data = load_summary_dashboard()
metadata = load_metadata()

sync_time = metadata.get("last_sync_time") or dashboard_data.get("timestamp", "Đã cập nhật")
total_communes = metadata.get("total_valid_files") or dashboard_data.get("total_communes", 92)
sheets_dict = dashboard_data.get("sheets", {})

# ---------------------------------------------------------
# BANNER TIÊU ĐỀ CHÍNH
# ---------------------------------------------------------
st.markdown("""
<div class="gov-header">
    <div class="gov-title-sub">ỦY BAN NHÂN DÂN TỈNH THÁI NGUYÊN — SỞ GIÁO DỤC VÀ ĐÀO TẠO</div>
    <div class="gov-title-main">HỆ THỐNG TRA CỨU & BÁO CÁO SỐ LIỆU PHỔ CẬP GIÁO DỤC - XÓA MÙ CHỮ NĂM 2026</div>
    <div class="gov-title-desc">Dữ liệu tổng hợp toàn diện từ đủ 92 xã/phường/thị trấn toàn tỉnh Thái Nguyên</div>
</div>
""", unsafe_allow_html=True)

# Thanh trạng thái & Tải nhanh toàn tỉnh
col_info, col_d1, col_d2 = st.columns([2, 1.2, 1.2])

with col_info:
    st.markdown(f"""
    <div style="padding-top: 6px;">
        <span class="sync-badge">✓ DỮ LIỆU CHUẨN ĐÃ ĐỒNG BỘ</span>
        <span style="font-size: 13px; color: #475569; margin-left: 10px;">
            Thời gian: <b>{sync_time}</b> | Quy mô: <b>{total_communes}/92 Xã/Phường</b> | Tổng số: <b>33/33 Biểu</b>
        </span>
    </div>
    """, unsafe_allow_html=True)

master_file_path = get_data_file_path("SO_CAI_TONG_HOP_PCGD_2026_THAI_NGUYEN.xlsx")
report_filename = "BAO_CAO_DOI_SOAT_60_QUY_TAC_PCGD_2026.xlsx"
report_file_path = get_data_file_path(report_filename)
if not os.path.exists(report_file_path):
    report_filename = "BAO_CAO_DOI_SOAT_63_QUY_TAC_PCGD_2026.xlsx"
    report_file_path = get_data_file_path(report_filename)

with col_d1:
    if os.path.exists(master_file_path):
        with open(master_file_path, "rb") as f:
            st.download_button(
                label="📥 Tải Sổ cái Master 33 Biểu",
                data=f.read(),
                file_name="SO_CAI_TONG_HOP_PCGD_2026_THAI_NGUYEN.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                help="Sổ cái hợp nhất toàn bộ 33 biểu nghiệp vụ chuẩn cấp tỉnh"
            )

with col_d2:
    zip_4cap_path = get_data_file_path("BO_DATA_TONG_HOP_4_CAP_2026.zip")
    if os.path.exists(zip_4cap_path):
        with open(zip_4cap_path, "rb") as f:
            st.download_button(
                label="📦 Tải Bộ Data 4 Cấp (ZIP)",
                data=f.read(),
                file_name="BO_DATA_TONG_HOP_4_CAP_2026.zip",
                mime="application/zip",
                use_container_width=True,
                help="Tải trọn bộ 4 file tổng hợp ma trận 92 xã: MN.xlsx, TH.xlsx, THCS.xlsx, XMC.xlsx"
            )
    elif os.path.exists(report_file_path):
        with open(report_file_path, "rb") as f:
            st.download_button(
                label="📥 Tải Báo cáo 60 Quy tắc",
                data=f.read(),
                file_name=report_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                help="Báo cáo kiểm tra chất lượng và đối soát 60 quy tắc logic chuẩn 2026"
            )

st.markdown("<hr style='margin-top: 10px; margin-bottom: 20px; border-color: #e2e8f0;'/>", unsafe_allow_html=True)

# ---------------------------------------------------------
# SIDEBAR ĐIỀU HƯỚNG
# ---------------------------------------------------------
with st.sidebar:
    st.markdown("### 🏛️ ĐIỀU HÀNH HỆ THỐNG")
    st.markdown("**Sở Giáo dục và Đào tạo Thái Nguyên**")
    st.caption("Ban Chỉ đạo Phổ cập Giáo dục & Xóa mù chữ")
    
    st.markdown("---")
    main_menu = st.radio(
        "Lựa chọn phân hệ:",
        [
            "📈 Bảng Tổng hợp 4 Cấp học (MN, TH, THCS, XMC)",
            "📊 Tra cứu 33 Biểu Nghiệp vụ",
            "🛡️ Báo cáo Đối soát 60 Quy tắc",
            "📖 Thông tin & Nguyên tắc Nghiệp vụ"
        ],
        index=0
    )
    
    st.markdown("---")
    st.markdown("#### 📌 Thông số dữ liệu")
    st.info(f"""
    - **Số xã tổng hợp:** {total_communes}/92
    - **Đồng bộ lần cuối:** {sync_time}
    - **Chế độ:** Hiển thị tức thì (Viewer)
    """)

# ---------------------------------------------------------
# PHÂN HỆ MỚI: BẢNG TỔNG HỢP 4 CẤP HỌC (MA TRẬN 92 XÃ)
# ---------------------------------------------------------
if main_menu == "📈 Bảng Tổng hợp 4 Cấp học (MN, TH, THCS, XMC)":
    st.markdown("### 📈 BẢNG TỔNG HỢP SỐ LIỆU TOÀN TỈNH THEO 4 CẤP HỌC")
    st.caption("Cấu trúc bảng ma trận 92 xã x các cột chỉ tiêu chuyên môn theo chuẩn Sở GD&ĐT tỉnh Thái Nguyên")
    
    LEVEL_TABS = {
        "🧸 Mầm non (MN.xlsx)": {
            "file": "TONG_HOP_TOAN_TINH_MN_2026.xlsx",
            "alt_file": "MN.xlsx",
            "desc": "Thống kê trẻ em 0-5 tuổi, Đội ngũ GV-NV, Cơ sở vật chất và Thống kê PCGDMN trẻ 5 tuổi."
        },
        "🎒 Tiểu học (TH.xlsx)": {
            "file": "TONG_HOP_TOAN_TINH_TH_2026.xlsx",
            "alt_file": "TH.xlsx",
            "desc": "Thống kê trẻ em 6-14 tuổi, Đội ngũ GV, Cơ sở vật chất và Kết quả PCGD Tiểu học."
        },
        "📐 THCS (THCS.xlsx)": {
            "file": "TONG_HOP_TOAN_TINH_THCS_2026.xlsx",
            "alt_file": "THCS.xlsx",
            "desc": "Thanh thiếu niên 11-18 tuổi, Kết quả huy động (mẫu 2.1), PCGD THCS (mẫu 2.2), CSVC và Đội ngũ GV."
        },
        "📚 Xóa mù chữ (XMC.xlsx)": {
            "file": "TONG_HOP_TOAN_TINH_XMC_2026.xlsx",
            "alt_file": "XMC.xlsx",
            "desc": "Thống kê đạt chuẩn XMC Mức 1 & Mức 2 (15-25t, 15-35t, 15-60t) và Hiện trạng mù chữ các độ tuổi."
        }
    }
    
    tab_labels = list(LEVEL_TABS.keys())
    sel_tab = st.radio("Lựa chọn Cấp học:", tab_labels, horizontal=True)
    tab_info = LEVEL_TABS[sel_tab]
    
    target_file = tab_info["file"]
    if not os.path.exists(get_data_file_path(target_file)):
        target_file = tab_info["alt_file"]
        
    full_target_path = get_data_file_path(target_file)
    
    col_desc, col_btn1, col_btn2 = st.columns([2.5, 1, 1])
    with col_desc:
        st.info(f"💡 **Mô tả:** {tab_info['desc']}")
        
    with col_btn1:
        if os.path.exists(full_target_path):
            with open(full_target_path, "rb") as f:
                st.download_button(
                    label=f"📥 Tải Excel {target_file}",
                    data=f.read(),
                    file_name=target_file,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
                
    with col_btn2:
        zip_path = get_data_file_path("BO_DATA_TONG_HOP_4_CAP_2026.zip")
        if os.path.exists(zip_path):
            with open(zip_path, "rb") as f:
                st.download_button(
                    label="📦 Tải Trọn Bộ 4 File (ZIP)",
                    data=f.read(),
                    file_name="BO_DATA_TONG_HOP_4_CAP_2026.zip",
                    mime="application/zip",
                    use_container_width=True
                )

    if os.path.exists(full_target_path):
        sheets = get_excel_sheet_names_cached(target_file)
        # Lọc bỏ các sheet phụ kỹ thuật nếu có
        valid_sheets = [s for s in sheets if not (s.startswith("NHAP") or s.startswith("DU") or s.startswith("CHUYEN"))]
        
        col_s1, col_s2 = st.columns([1.5, 2])
        with col_s1:
            selected_matrix_sheet = st.selectbox("📄 Chọn Sheet biểu mẫu cần xem:", valid_sheets, index=0)
            
        with col_s2:
            search_commune = st.text_input("🔍 Tìm kiếm theo Tên Xã / Phường / Chỉ tiêu:", placeholder="Nhập tên xã (ví dụ: Tân Cương, Yên Trạch...)")
            
        df_matrix = read_matrix_sheet_smart(target_file, selected_matrix_sheet)
        if df_matrix is not None and not df_matrix.empty:
            if search_commune.strip():
                q = search_commune.strip().lower()
                mask = df_matrix.astype(str).apply(lambda row: row.str.lower().str.contains(q, na=False).any(), axis=1)
                # Luôn giữ lại dòng tổng cộng nếu có
                tot_mask = df_matrix.iloc[:, :3].astype(str).apply(lambda r: r.str.lower().str.contains("tổng|cộng", na=False).any(), axis=1)
                df_show = df_matrix[mask | tot_mask]
                st.caption(f"Tìm thấy **{len(df_show)}** dòng (đã bao gồm dòng Tổng cộng).")
            else:
                df_show = df_matrix
                st.caption(f"Bảng số liệu ma trận: **{len(df_show)}** hàng x **{len(df_show.columns)}** cột.")
                
            st.dataframe(
                df_show,
                use_container_width=True,
                height=min(600, 40 + len(df_show) * 35)
            )
        else:
            st.warning(f"Không thể đọc dữ liệu hoặc sheet '{selected_matrix_sheet}' rỗng.")
    else:
        st.error(f"Không tìm thấy tệp {target_file} trong thư mục dữ liệu.")


# ---------------------------------------------------------
# PHÂN HỆ 1: TRA CỨU 33 BIỂU MẪU NGHIỆP VỤ
# ---------------------------------------------------------
if main_menu == "📊 Tra cứu 33 Biểu Nghiệp vụ":
    # 1. Bộ lọc khối
    col_group, col_sheet = st.columns([1, 2])
    
    GROUPS = [
        "Tất cả các khối",
        "Mầm non (0.M1 - 0.M7)",
        "Tiểu học (1.M1 - 1.M7)",
        "THCS (2.M1 - 2.M10)",
        "Xóa mù chữ (3.M1 - 3.M9)"
    ]
    
    with col_group:
        selected_group = st.selectbox("📂 Lọc theo khối cấp học:", GROUPS, index=0)
    
    # 2. Danh mục biểu
    filtered_sheets = {}
    for code, info in sheets_dict.items():
        grp = info.get("group", "")
        if selected_group == "Tất cả các khối":
            filtered_sheets[code] = info
        elif "Mầm non" in selected_group and grp == "Mầm non":
            filtered_sheets[code] = info
        elif "Tiểu học" in selected_group and grp == "Tiểu học":
            filtered_sheets[code] = info
        elif "THCS" in selected_group and grp == "THCS":
            filtered_sheets[code] = info
        elif "Xóa mù chữ" in selected_group and grp == "Xóa mù chữ":
            filtered_sheets[code] = info
            
    if not filtered_sheets:
        filtered_sheets = sheets_dict

    sheet_options = [f"{code} — {info.get('name')}" for code, info in filtered_sheets.items()]
    
    with col_sheet:
        selected_sheet_label = st.selectbox(
            "📋 Chọn biểu mẫu cần xem chi tiết:",
            sheet_options,
            index=0 if sheet_options else 0
        )
    
    if selected_sheet_label:
        selected_code = selected_sheet_label.split(" — ")[0].strip()
        current_info = sheets_dict.get(selected_code, {})
        excel_name = current_info.get("excel_file", f"TONG_HOP_THU_{selected_code}_PCGD_2026.xlsx")
        sheet_title = current_info.get("name", selected_sheet_label)
        
        # Kiểm tra file lẻ hoặc fallback từ Sổ Cái Master 33 Biểu
        available_sheets = get_excel_sheet_names_cached(excel_name)
        active_excel_file = excel_name
        is_from_master = False
        
        if not available_sheets:
            # Fallback thông minh: Đọc trực tiếp từ Sổ cái Master 33 Biểu nếu chưa up đủ 33 file lẻ
            master_name = "SO_CAI_TONG_HOP_PCGD_2026_THAI_NGUYEN.xlsx"
            master_sheets = get_excel_sheet_names_cached(master_name)
            if selected_code in master_sheets:
                available_sheets = [selected_code]
                active_excel_file = master_name
                is_from_master = True

        # Tiêu đề biểu & Nút tải Excel của biểu
        c_title, c_btn = st.columns([3, 1])
        with c_title:
            st.markdown(f"### 📑 Biểu {selected_code}: {sheet_title}")
            if is_from_master:
                st.caption(f"Khối: **{current_info.get('group', 'Chuyên môn')}** | Nguồn dữ liệu: `Sổ cái Master (Sheet {selected_code})`")
            else:
                st.caption(f"Khối: **{current_info.get('group', 'Chuyên môn')}** | Tệp kết quả: `{excel_name}`")
        with c_btn:
            single_file_path = get_data_file_path(excel_name)
            if os.path.exists(single_file_path):
                with open(single_file_path, "rb") as f:
                    st.download_button(
                        label=f"📥 Tải Excel Biểu {selected_code}",
                        data=f.read(),
                        file_name=excel_name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
            elif os.path.exists(master_file_path):
                with open(master_file_path, "rb") as f:
                    st.download_button(
                        label=f"📥 Tải Sổ cái ({selected_code})",
                        data=f.read(),
                        file_name="SO_CAI_TONG_HOP_PCGD_2026_THAI_NGUYEN.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        help=f"Tải Sổ cái Master hợp nhất chứa đầy đủ số liệu Biểu {selected_code}"
                    )
        
        # KPI Metrics tóm tắt
        metrics = current_info.get("summary_metrics", {})
        if metrics:
            st.markdown("##### 📌 Chỉ tiêu cốt lõi cấp tỉnh:")
            m_cols = st.columns(len(metrics))
            for idx, (m_label, m_val) in enumerate(metrics.items()):
                with m_cols[idx]:
                    st.metric(label=m_label, value=m_val)
        
        if not available_sheets:
            st.warning(f"Chưa tìm thấy tệp kết quả `{excel_name}` hoặc tệp không có dữ liệu.")
        else:
            tabs = st.tabs([f"📄 {sname}" for sname in available_sheets])
            for idx, sname in enumerate(available_sheets):
                with tabs[idx]:
                    df_sheet = read_excel_sheet_cached(active_excel_file, sname)
                    if df_sheet is not None:
                        # Nếu là sheet chi tiết theo xã, hỗ trợ tìm kiếm nhanh theo tên xã
                        is_detail_sheet = "CHI_TIET" in sname or "XA" in sname
                        if is_detail_sheet:
                            search_col1, search_col2 = st.columns([2, 1])
                            with search_col1:
                                search_term = st.text_input(
                                    f"🔍 Tìm kiếm nhanh tên xã/phường trong {sname}:",
                                    key=f"search_{selected_code}_{sname}"
                                )
                            with search_col2:
                                st.write("")
                                st.caption(f"Tổng số bản ghi: **{len(df_sheet)}** hàng")
                            
                            if search_term:
                                # Lọc qua các cột chứa chữ (đặc biệt là cột tên xã / đơn vị)
                                mask = df_sheet.astype(str).apply(
                                    lambda row: row.str.contains(search_term, case=False, na=False).any(),
                                    axis=1
                                )
                                df_display = df_sheet[mask]
                                st.caption(f"Tìm thấy **{len(df_display)}** xã khớp từ khóa '{search_term}'")
                            else:
                                df_display = df_sheet
                        else:
                            df_display = df_sheet
                            st.caption(f"Bảng tổng hợp: **{len(df_display)}** hàng x **{len(df_display.columns)}** cột")
                        
                        # Hiển thị bảng dữ liệu với định dạng gọn gàng
                        st.dataframe(
                            df_display,
                            use_container_width=True,
                            height=min(500, 38 + len(df_display) * 35)
                        )
                    else:
                        st.info("Không có dữ liệu hiển thị.")

# ---------------------------------------------------------
# PHÂN HỆ 2: BÁO CÁO ĐỐI SOÁT 60 QUY TẮC KIỂM TRA
# ---------------------------------------------------------
elif main_menu == "🛡️ Báo cáo Đối soát 60 Quy tắc":
    st.markdown("### 🛡️ BÁO CÁO ĐỐI SOÁT CHẤT LƯỢNG & 60 QUY TẮC LOGIC LIÊN THÔNG (PHIÊN BẢN 2026.3)")
    st.write(
        "Hệ thống tự động rà soát chéo giữa 33 biểu mẫu PCGD - XMC theo 60 quy tắc chuẩn hóa "
        "(Đã loại bỏ MN-01, MN-02; phân biệt rõ 49 quy tắc BẬT và 11 quy tắc CHỜ XÁC NHẬN)."
    )
    
    actual_report_file = "BAO_CAO_DOI_SOAT_60_QUY_TAC_PCGD_2026.xlsx"
    if not os.path.exists(get_data_file_path(actual_report_file)):
        actual_report_file = "BAO_CAO_DOI_SOAT_63_QUY_TAC_PCGD_2026.xlsx"

    report_sheets = get_excel_sheet_names_cached(actual_report_file)
    
    if not report_sheets:
        st.error(f"Không tìm thấy tệp `{actual_report_file}` trong thư mục `outputs/`.")
    else:
        # Tên các tab thân thiện
        tab_names = []
        for s in report_sheets:
            if "TONG_QUAN" in s:
                tab_names.append("🌐 1. Tổng quan Toàn tỉnh")
            elif "DOI_SOAT" in s:
                tab_names.append("⚖️ 2. Đối soát Cấp tỉnh (60 Quy tắc)")
            elif "DASHBOARD" in s:
                tab_names.append("📊 3. Dashboard Đánh giá 92 Xã")
            elif "SAI_LECH" in s:
                tab_names.append("🚨 4. Chi tiết Sai lệch Thanh tra")
            else:
                tab_names.append(f"📄 {s}")
                
        r_tabs = st.tabs(tab_names)
        
        for idx, sname in enumerate(report_sheets):
            with r_tabs[idx]:
                df_rep = read_excel_sheet_cached(actual_report_file, sname)
                if df_rep is not None:
                    # Cho phép tìm kiếm trên dashboard xã hoặc bảng sai lệch
                    if "DASHBOARD" in sname or "SAI_LECH" in sname:
                        c_s1, c_s2 = st.columns([2, 1])
                        with c_s1:
                            search_q = st.text_input(
                                f"🔍 Tìm kiếm xã/chỉ tiêu trong sheet {sname}:",
                                key=f"rep_search_{sname}"
                            )
                        with c_s2:
                            st.write("")
                            st.caption(f"Tổng số dòng: **{len(df_rep)}**")
                        
                        if search_q:
                            mask = df_rep.astype(str).apply(
                                lambda row: row.str.contains(search_q, case=False, na=False).any(),
                                axis=1
                            )
                            df_view = df_rep[mask]
                            st.caption(f"Tìm thấy **{len(df_view)}** kết quả khớp")
                        else:
                            df_view = df_rep
                    else:
                        df_view = df_rep
                        st.caption(f"Bảng: **{len(df_view)}** hàng x **{len(df_view.columns)}** cột")
                    
                    st.dataframe(
                        df_view,
                        use_container_width=True,
                        height=min(550, 38 + len(df_view) * 35)
                    )
                else:
                    st.info("Không có dữ liệu.")

# ---------------------------------------------------------
# PHÂN HỆ 3: THÔNG TIN & NGUYÊN TẮC NGHIỆP VỤ
# ---------------------------------------------------------
elif main_menu == "📖 Thông tin & Nguyên tắc Nghiệp vụ":
    st.markdown("### 📖 THÔNG TIN HỆ THỐNG VÀ NGUYÊN TẮC NGHIỆP VỤ")
    
    st.markdown("""
    #### 1. Đơn vị chủ quản và mục tiêu vận hành
    - **Cơ quan chủ quản:** Sở Giáo dục và Đào tạo tỉnh Thái Nguyên.
    - **Nhiệm vụ:** Phục vụ công tác thống kê, đối soát, kiểm tra và ra quyết định công nhận đạt chuẩn 
      Phổ cập giáo dục - Xóa mù chữ năm 2026 cho 92 xã, phường, thị trấn trên địa bàn tỉnh.
    - **Quy mô:** Bao gồm đầy đủ 33 biểu nghiệp vụ chuyên môn (Mầm non, Tiểu học, THCS, Xóa mù chữ) 
      và 4 biểu tổng hợp đối soát chung.
      
    ---
    
    #### 2. Nguyên tắc tính toán số học & Tỷ lệ chuẩn (Bất di bất dịch)
    1. **Chỉ tiêu số lượng (đếm/người/lớp/phòng):** Được cộng dồn chính xác từ 92 xã nộp hợp lệ.
    2. **Chỉ tiêu tỷ lệ phần trăm (%):** 
       - **Tuyệt đối không cộng trực tiếp** các tỷ lệ của cấp xã hoặc lấy trung bình cộng đơn giản.
       - Tỷ lệ cấp tỉnh phải được tính lại trên cùng tập xã hợp lệ theo nguyên tắc:
       $$\\text{Tỷ lệ Cấp Tỉnh (\\%)} = \\frac{\\sum \\text{Tử số các xã}}{\\sum \\text{Mẫu số các xã}} \\times 100$$
    3. **Quy chuẩn lưu trữ và hiển thị phần trăm:**
       - Giữ tỷ lệ dưới dạng **số thực theo thang 0–100** (ví dụ: `98.63` nghĩa là `98.63%`).
       - Định dạng hiển thị ô Excel: `cell.number_format = '0.00"%"'`.
    4. **Bảo toàn dữ liệu nguồn:** Tuyệt đối không can thiệp, không sửa đổi dữ liệu gốc do cơ sở nộp lên.
    
    ---
    
    #### 3. Cấu trúc bộ mã và biểu mẫu thống kê (33 Biểu)
    - **Khối GD Mầm non (0.M1 — 0.M7):** Thống kê trẻ em theo độ tuổi, quy mô nhóm lớp, đội ngũ CBQL-GV-NV, cơ sở vật chất, tài chính GDMN, trẻ khuyết tật và sổ PCGD.
    - **Khối GD Tiểu học (1.M1 — 1.M7):** Trẻ 6-14t PCGD, đội ngũ GV, cơ sở vật chất, chuẩn PCGD bắt buộc, trẻ khuyết tật, học sinh ngoài địa bàn đến và đi.
    - **Khối GD Trung học cơ sở (2.M1 — 2.M10):** Thanh thiếu niên 11-18t PCGD THCS, hiệu quả đào tạo, cơ sở vật chất, giáo viên, trẻ khuyết tật, chuẩn PCGD THCS Mức 1-4.
    - **Khối Xóa mù chữ (3.M1 — 3.M9):** Chuẩn biết chữ Mức 1 & Mức 2 các nhóm tuổi (15-25t, 15-35t, 15-60t) và hiện trạng mù chữ phân theo giới tính, dân tộc.
    """)

# ---------------------------------------------------------
# FOOTER HÀNH CHÍNH
# ---------------------------------------------------------
st.markdown("""
<div class="footer-container">
    <b>HỆ THỐNG PHỔ CẬP GIÁO DỤC VÀ XÓA MÙ CHỮ TỈNH THÁI NGUYÊN NĂM 2026</b><br/>
    Bản quyền thuộc Sở Giáo dục và Đào tạo tỉnh Thái Nguyên • Triển khai kỹ thuật phục vụ công tác chuyển đổi số giáo dục.
</div>
""", unsafe_allow_html=True)

