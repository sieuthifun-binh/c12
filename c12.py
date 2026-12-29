import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
import io
import inspect
import re
from datetime import datetime
from docx import Document
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

st.set_page_config(page_title="Hệ Thống Quản Lý & Tác Nghiệp Thu Nộp Thông Minh", layout="wide")

# Cấu hình font tiếng Việt cho biểu đồ
plt.rcParams['font.sans-serif'] = 'DejaVu Sans'
plt.rcParams['axes.unicode_minus'] = False

st.title("🚀 HỆ THỐNG QUẢN LÝ THEO DÕI THU NỘP & TÁC NGHIỆP THÔNG MINH")
st.markdown("---")

# =====================================================================
# CẤU HÌNH DỮ LIỆU - CHỈ CẦN SỬA Ở ĐÂY KHI CẤU TRÚC FILE THAY ĐỔI
# =====================================================================
# Tên sheet dữ liệu gốc. Nếu không có sheet này, hệ thống tự tìm sheet chứa đủ cột nhất.
SHEET_UU_TIEN = "03108"

# Các cột cần nhặt cho báo cáo (đúng tên và thứ tự ở Sheet1).
# Muốn thêm chỉ tiêu: thêm một dòng "tên cột trong file gốc": "diễn giải".
COT_BAO_CAO = {
    "madvi": "Mã đơn vị",
    "tendvi": "Tên đơn vị",
    "_tien_dk": "Số tiền nợ đầu kỳ",
    "sld": "Số lao động",
    "sothang": "Số tháng nợ (làm tròn)",
    "tyleno": "Tỷ lệ nợ (số tháng nợ tính theo tiền)",
    "_tien_unc": "Số tiền đã nộp trong kỳ",
    "_ck_bhxh": "Nợ cuối kỳ BHXH",
    "_ck_bhyt": "Nợ cuối kỳ BHYT",
    "_ck_bhtn": "Nợ cuối kỳ BHTN",
    "_ck_lai": "Tiền lãi cuối kỳ",
    "_tien_ck": "Tổng số tiền cuối kỳ (dương = còn nợ, âm = nộp thừa)",
}

# Cột chữ: đọc nguyên văn để không mất số 0 ở đầu (mã đơn vị, điện thoại...)
COT_CHU = ["madvi", "tendvi", "makhoi", "mavung", "diachi", "diaChiLh", "dienthoai",
           "nguoilh", "ma_quan", "dsnv", "thang", "ghichu"]
COT_KHONG_CONG = ["sothang", "tyleno"]  # không có ý nghĩa khi cộng tổng

DS_COT = list(COT_BAO_CAO)
COT_SO = [c for c in DS_COT if c not in COT_CHU]

NHOM_DO = "🔴 Nguy cơ nợ kéo dài (>= 3 tháng hoặc Nợ lớn)"
NHOM_VANG = "🟡 Nợ đọng (Từ 1 đến < 3 tháng)"
NHOM_CAM = "🟠 Chậm đóng (< 1 tháng / Phát sinh nợ)"
NHOM_XANH = "🟢 An toàn / Không nợ"
MAU_NHOM = {NHOM_DO: "#e74c3c", NHOM_VANG: "#f1c40f", NHOM_CAM: "#e67e22", NHOM_XANH: "#2ecc71"}


@st.cache_data(show_spinner="Đang đọc và nhặt số liệu từ file Excel...")
def doc_du_lieu(noi_dung):
    """Tự tìm sheet + dòng tiêu đề, đọc toàn bộ dữ liệu. Trả về (bảng gốc, bảng đã chuẩn hóa, thông tin)."""
    xls = pd.ExcelFile(io.BytesIO(noi_dung))
    tot_nhat = None
    for sheet in xls.sheet_names:
        dau = pd.read_excel(xls, sheet_name=sheet, header=None, nrows=15, dtype=str)
        for i, dong in dau.iterrows():
            ten_cot = [str(v).strip() for v in dong if pd.notna(v)]
            so_khop = sum(c in ten_cot for c in DS_COT)
            diem = (so_khop, sheet == SHEET_UU_TIEN, len(ten_cot))
            if so_khop and (tot_nhat is None or diem > tot_nhat[0]):
                tot_nhat = (diem, sheet, i, list(dong))
    if tot_nhat is None:
        raise ValueError("Không tìm thấy sheet nào có các cột chỉ tiêu: " + ", ".join(DS_COT))

    _, sheet, dong_tieu_de, tieu_de = tot_nhat
    kieu = {c: str for c in tieu_de if isinstance(c, str) and c.strip() in COT_CHU}
    goc = pd.read_excel(xls, sheet_name=sheet, header=dong_tieu_de, dtype=kieu)
    goc.columns = goc.columns.astype(str).str.strip()

    thieu = [c for c in DS_COT if c not in goc.columns]
    if thieu:
        raise ValueError(f"Sheet '{sheet}' thiếu cột: {', '.join(thieu)}. "
                         "Hãy kiểm tra lại file hoặc sửa danh sách COT_BAO_CAO ở đầu file code.")

    # Bỏ dòng trống / dòng cộng không có mã đơn vị
    goc = goc[goc["madvi"].fillna("").str.strip() != ""].reset_index(drop=True)

    df = goc.copy()
    for c in COT_CHU:
        if c in df.columns:
            df[c] = df[c].fillna("").astype(str).str.strip()
    loi_so = {}
    for c in COT_SO:
        so = pd.to_numeric(df[c], errors="coerce")
        hong = so.isna() & (df[c].fillna("").astype(str).str.strip() != "")
        if hong.any():
            loi_so[c] = int(hong.sum())
        df[c] = so.fillna(0)
    return goc, df, {"sheet": sheet, "loi_so": loi_so}


def dinh_dang_so(cot):
    le = 3 if cot == "tyleno" else 0
    return lambda v: "" if pd.isna(v) or v == 0 else f"{v:,.{le}f}"


def hien_bang(df, **kw):
    """Hiển thị bảng: có dấu phân cách hàng nghìn, ô bằng 0 để trống như Sheet1."""
    if inspect.signature(st.dataframe).parameters["width"].default != "stretch":
        kw["use_container_width"] = True  # Streamlit bản cũ
    if df.shape[1] <= 30:
        cot = {c: dinh_dang_so(c) for c in df.columns if pd.api.types.is_numeric_dtype(df[c])}
        # Đặt độ rộng cố định để số tiền dài không bị cắt mất chữ số
        cau_hinh = {}
        for c in df.columns:
            rong = 75 if c in ("sld", "sothang", "tyleno") else 155 if c in cot else None
            cau_hinh[c] = st.column_config.Column(help=COT_BAO_CAO.get(c), width=rong)
        st.dataframe(df.style.format(cot), column_config=cau_hinh, hide_index=True, **kw)
    else:
        st.dataframe(df, hide_index=True, **kw)


def tinh_tong(df):
    ck = df["_tien_ck"]
    return {
        "Số đơn vị": len(df),
        "Số lao động": df["sld"].sum(),
        "Nợ đầu kỳ": df["_tien_dk"].sum(),
        "Đã nộp trong kỳ": df["_tien_unc"].sum(),
        "Còn nợ cuối kỳ": ck[ck > 0].sum(),
        "Nộp thừa cuối kỳ": -ck[ck < 0].sum(),
        "Tổng _tien_ck (nợ - thừa)": ck.sum(),
    }


def bang_tong_hop(df):
    dong = [{"Nhóm": n, **tinh_tong(df[df["Muc_Do_Rui_Ro"] == n])} for n in MAU_NHOM]
    dong.append({"Nhóm": "TỔNG CỘNG", **tinh_tong(df)})
    return pd.DataFrame(dong)


def xuat_excel(cac_bang, dong_tong=True):
    """cac_bang: {tên sheet: DataFrame}. Bảng có cột madvi được thêm dòng TỔNG CỘNG."""
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for ten, df in cac_bang.items():
            co_tong = dong_tong and "madvi" in df.columns
            if co_tong:
                tong = {c: df[c].sum() for c in df.columns if c in COT_SO and c not in COT_KHONG_CONG}
                tong["tendvi"] = "TỔNG CỘNG"
                df = pd.concat([df, pd.DataFrame([tong])], ignore_index=True)
            df.to_excel(writer, sheet_name=ten, index=False)
            ws = writer.sheets[ten]
            for o in ws[1]:
                o.font = Font(bold=True, color="FFFFFF")
                o.fill = PatternFill("solid", fgColor="1F4E78")
                o.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for i, c in enumerate(df.columns, 1):
                la_so = pd.api.types.is_numeric_dtype(df[c])
                rong = 60 if c == "tendvi" else 46 if c == "Nhóm" else 24 if c == "madvi" else 18
                ws.column_dimensions[get_column_letter(i)].width = rong
                if la_so:
                    kieu = "0.000;-0.000;" if c == "tyleno" else "#,##0;-#,##0;"
                    for (o,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                        o.number_format = kieu
            if co_tong or "Nhóm" in df.columns:
                for o in ws[ws.max_row]:
                    o.font = Font(bold=True)
                    o.fill = PatternFill("solid", fgColor="DDEBF7")
            ws.freeze_panes = "C2" if "madvi" in df.columns else "B2"
            if "madvi" in df.columns:
                ws.auto_filter.ref = f"A1:{get_column_letter(df.shape[1])}{ws.max_row - co_tong}"
    return out.getvalue()


def du_lieu_tron(row):
    """Giá trị để thay vào {{ten_cot}} trong công văn / email. Dùng được mọi cột của file gốc."""
    kq = {}
    for c, v in row.items():
        if c in COT_CHU or isinstance(v, str):
            kq[c] = "" if pd.isna(v) else str(v)
        elif c == "tyleno":
            kq[c] = f"{v:.2f}"
        else:
            kq[c] = "0" if pd.isna(v) else f"{v:,.0f}" if float(v).is_integer() else f"{v:,.3f}"
    return kq


def thay_the(text, data):
    for key, val in data.items():
        text = text.replace(f"{{{{{key}}}}}", val)
    return text


# Khởi tạo bộ nhớ tạm cho CRM Activity Log nếu chưa có
if 'crm_logs' not in st.session_state:
    st.session_state['crm_logs'] = pd.DataFrame(columns=['Thoi_Gian', 'Ma_Dvi', 'Ten_Dvi', 'Hanh_Dong', 'Noi_Dung', 'Can_Bo'])

# 1. KHU VỰC NẠP DỮ LIỆU
st.sidebar.header("📁 1. Nạp Dữ Liệu Hệ Thống")
uploaded_file = st.sidebar.file_uploader("Tải lên file Excel tháng hiện tại (.xls, .xlsx)", type=["xls", "xlsx"])
uploaded_file_prev = st.sidebar.file_uploader("Tải lên file Excel tháng trước (Tùy chọn - so sánh đa kỳ)", type=["xls", "xlsx"])

if uploaded_file is not None:
    try:
        # Đọc file hiện tại: tự nhặt đúng các cột chỉ tiêu
        df_goc, df_master, info = doc_du_lieu(uploaded_file.getvalue())
        ky = df_master['thang'].iloc[0] if 'thang' in df_master.columns and len(df_master) else ""
        st.sidebar.success(f"Sheet **{info['sheet']}**: {len(df_master):,} đơn vị, đủ {len(DS_COT)} cột chỉ tiêu"
                           + (f". Kỳ {ky[4:]}/{ky[:4]}" if len(ky) == 6 else ""))
        if info['loi_so']:
            st.warning("⚠️ Có ô không phải là số nên đang tính bằng 0: "
                       + ", ".join(f"{c} ({n} ô)" for c, n in info['loi_so'].items()))

        # Đọc file tháng trước nếu có
        df_prev = None
        if uploaded_file_prev is not None:
            _, df_prev, _ = doc_du_lieu(uploaded_file_prev.getvalue())

        # THUẬT TOÁN CHẤM ĐIỂM RỦI RO DỰA TRÊN `tyleno` (Số tháng nợ) VÀ `_tien_ck` (Số tiền cuối kỳ)
        def ai_risk_scoring(row):
            tyleno = row.get('tyleno', 0)
            debt_ck = row.get('_tien_ck', 0)
            
            if pd.isna(tyleno):
                tyleno = 0
            if pd.isna(debt_ck):
                debt_ck = 0
            
            if tyleno >= 3.0 or debt_ck >= 100000000:
                return NHOM_DO
            elif 1.0 <= tyleno < 3.0:
                return NHOM_VANG
            elif 0.0 < tyleno < 1.0 or (tyleno == 0 and debt_ck > 0):
                return NHOM_CAM
            else:
                return NHOM_XANH
        
        df_master = df_master.assign(Muc_Do_Rui_Ro=df_master.apply(ai_risk_scoring, axis=1))

        # Menu điều hướng các tính năng
        menu = st.sidebar.selectbox(
            "⚙️ Chọn Chức Năng Tác Nghiệp:", 
            [
                "📑 Báo Cáo Chỉ Tiêu (12 cột theo Sheet1)",
                "📊 1. Dashboard & Cảnh Báo Rủi Ro (Theo _tien_ck & tyleno)", 
                "🤖 2. Trợ Lý AI Tra Cứu Ngôn Ngữ Tự Nhiên", 
                "👤 3. Quản Lý Chuyên Quản & CRM Tác Nghiệp", 
                "📧 4. Gửi Email Tự Động Qua Gmail API/SMTP", 
                "📈 5. Phân Tích Biến Động Đa Kỳ (MoM)", 
                "📝 6. Soạn & Tải Công Văn Word Hàng Loạt", 
                "📋 7. Kho Dữ Liệu Gốc & Xuất Báo Cáo"
            ]
        )
        
        # -------------------------------------------------------------
        # BÁO CÁO CHỈ TIÊU: NHẶT ĐÚNG CÁC CỘT Ở SHEET1
        # -------------------------------------------------------------
        if menu == "📑 Báo Cáo Chỉ Tiêu (12 cột theo Sheet1)":
            st.subheader("📑 Báo Cáo Theo Chỉ Tiêu")

            f1, f2, f3 = st.columns([2, 2, 3])
            loc_ck = f1.selectbox("Tình trạng cuối kỳ:", ["Tất cả", "Còn nợ", "Nộp thừa", "Hết nợ (bằng 0)"])
            loc_nhom = f2.selectbox("Nhóm rủi ro:", ["Tất cả"] + list(MAU_NHOM))
            loc_ten = f3.text_input("🔎 Tên hoặc mã đơn vị:")

            df_bc = df_master
            if loc_ck == "Còn nợ":
                df_bc = df_bc[df_bc['_tien_ck'] > 0]
            elif loc_ck == "Nộp thừa":
                df_bc = df_bc[df_bc['_tien_ck'] < 0]
            elif loc_ck == "Hết nợ (bằng 0)":
                df_bc = df_bc[df_bc['_tien_ck'] == 0]
            if loc_nhom != "Tất cả":
                df_bc = df_bc[df_bc['Muc_Do_Rui_Ro'] == loc_nhom]
            if loc_ten:
                df_bc = df_bc[df_bc['tendvi'].str.contains(loc_ten, case=False, regex=False)
                              | df_bc['madvi'].str.contains(loc_ten, case=False, regex=False)]

            tong = tinh_tong(df_bc)
            k1, k2, k3 = st.columns(3)
            k1.metric("Số đơn vị", f"{tong['Số đơn vị']:,}")
            k2.metric("Số lao động (sld)", f"{tong['Số lao động']:,.0f}")
            k3.metric("Đã nộp trong kỳ (_tien_unc)", f"{tong['Đã nộp trong kỳ']:,.0f} đ")
            k4, k5, k6 = st.columns(3)
            k4.metric("Nợ đầu kỳ (_tien_dk)", f"{tong['Nợ đầu kỳ']:,.0f} đ")
            k5.metric("Còn nợ cuối kỳ (_tien_ck > 0)", f"{tong['Còn nợ cuối kỳ']:,.0f} đ")
            k6.metric("Nộp thừa cuối kỳ (_tien_ck < 0)", f"{tong['Nộp thừa cuối kỳ']:,.0f} đ")

            st.markdown("#### Số liệu theo đơn vị")
            hien_bang(df_bc[DS_COT])

            st.markdown("#### Tổng hợp theo nhóm rủi ro")
            df_th = bang_tong_hop(df_bc)
            hien_bang(df_th)

            st.download_button(
                "📥 Tải Báo Cáo Excel (12 cột + bảng tổng hợp)",
                xuat_excel({'Bao_cao': df_bc[DS_COT], 'Tong_hop': df_th}),
                f"Bao_cao_chi_tieu_{ky}.xlsx" if ky else "Bao_cao_chi_tieu.xlsx", key="dl_bc")
            with st.expander("ℹ️ Diễn giải các cột"):
                st.table(pd.DataFrame({"Cột": DS_COT, "Diễn giải": list(COT_BAO_CAO.values())}).set_index("Cột"))

        # -------------------------------------------------------------
        # TÍNH NĂNG 1: DASHBOARD & CẢNH BÁO RỦI RO (BỔ SUNG TAB CHƯA NỘP TIỀN)
        # -------------------------------------------------------------
        elif menu == "📊 1. Dashboard & Cảnh Báo Rủi Ro (Theo _tien_ck & tyleno)":
            st.subheader("📊 Tổng Quan & Phân Tích Dòng Tiền, Số Tháng Nợ (`tyleno`) & Tiền Cuối Kỳ (`_tien_ck`)")
            
            tong = tinh_tong(df_master)
            
            # Hiển thị các chỉ số KPI Tổng quan (nợ và nộp thừa tách riêng, không bù trừ)
            c1, c2, c3 = st.columns(3)
            c1.metric("Tổng Đơn Vị", f"{tong['Số đơn vị']:,}")
            c2.metric("Tổng Lao Động", f"{tong['Số lao động']:,.0f}")
            c3.metric("💰 Đã Thu (_tien_unc)", f"{tong['Đã nộp trong kỳ']:,.0f} đ")
            c4, c5, c6 = st.columns(3)
            c4.metric("Nợ Đầu Kỳ (_tien_dk)", f"{tong['Nợ đầu kỳ']:,.0f} đ")
            c5.metric("⚠️ Còn Nợ Cuối Kỳ (_tien_ck > 0)", f"{tong['Còn nợ cuối kỳ']:,.0f} đ")
            c6.metric("Nộp Thừa Cuối Kỳ (_tien_ck < 0)", f"{tong['Nộp thừa cuối kỳ']:,.0f} đ")
            
            st.markdown("---")
            
            # Phân tách dữ liệu theo các nhóm rủi ro chuẩn
            df_long_debt = df_master[df_master['Muc_Do_Rui_Ro'] == NHOM_DO]
            df_medium_debt = df_master[df_master['Muc_Do_Rui_Ro'] == NHOM_VANG]
            df_short_debt = df_master[df_master['Muc_Do_Rui_Ro'] == NHOM_CAM]
            df_safe = df_master[df_master['Muc_Do_Rui_Ro'] == NHOM_XANH]
            
            # Tách thêm nhóm CHƯA NỘP TIỀN TRONG THÁNG (_tien_unc == 0 hoặc NaN), sắp xếp theo _tien_ck giảm dần
            df_unpaid = df_master[df_master['_tien_unc'] == 0].sort_values(by='_tien_ck', ascending=False)

            # Hiển thị thẻ Card thống kê
            rc1, rc2, rc3, rc4 = st.columns(4)
            rc1.metric("🔴 Nợ kéo dài/Nợ lớn", f"{len(df_long_debt):,} đơn vị", f"Nợ CK: {df_long_debt['_tien_ck'].sum():,.0f} đ", delta_color="off")
            rc2.metric("🟡 Nợ đọng (1-3T)", f"{len(df_medium_debt):,} đơn vị", f"Nợ CK: {df_medium_debt['_tien_ck'].sum():,.0f} đ", delta_color="off")
            rc3.metric("🚨 Chưa nộp tiền (_tien_unc = 0)", f"{len(df_unpaid):,} đơn vị", f"Nợ CK: {df_unpaid['_tien_ck'].clip(lower=0).sum():,.0f} đ", delta_color="off")
            rc4.metric("🟢 An toàn", f"{len(df_safe):,} đơn vị", f"Đã nộp: {df_safe['_tien_unc'].sum():,.0f} đ", delta_color="off")
            
            st.markdown("---")
            st.markdown("### 📂 Bấm chọn các Tab bên dưới để xem chi tiết danh sách đơn vị:")
            
            # Tạo các Tab trực quan (Bổ sung Tab "🚨 Chưa nộp tiền trong tháng" ngay cạnh Tab An toàn)
            tab_long, tab_med, tab_short, tab_safe_t, tab_unpaid = st.tabs([
                f"🔴 Nợ kéo dài / Nợ lớn ({len(df_long_debt)})", 
                f"🟡 Nợ đọng 1-3 tháng ({len(df_medium_debt)})", 
                f"🟠 Chậm đóng <1 tháng ({len(df_short_debt)})",
                f"🟢 An toàn ({len(df_safe)})",
                f"🚨 Chưa nộp tiền trong tháng ({len(df_unpaid)})"
            ])
            
            cols_show = DS_COT  # đúng các cột ở Sheet1

            with tab_long:
                st.markdown("##### 🚨 Danh sách đơn vị **Nợ kéo dài (>=3 tháng) hoặc Nợ lớn** - Cần đôn đốc gấp")
                if len(df_long_debt) > 0:
                    hien_bang(df_long_debt[cols_show])
                    st.download_button("📥 Tải danh sách Nợ kéo dài (Excel)", xuat_excel({'No_keo_dai': df_long_debt[cols_show]}), "Danh_sach_no_keo_dai.xlsx", key="dl_l")
                else:
                    st.info("Không có đơn vị nào trong nhóm này.")

            with tab_med:
                st.markdown("##### ⚠️ Danh sách đơn vị nợ đọng từ **1 đến dưới 3 tháng** (`1.0 <= tyleno < 3.0`)")
                if len(df_medium_debt) > 0:
                    hien_bang(df_medium_debt[cols_show])
                    st.download_button("📥 Tải danh sách Nợ đọng (Excel)", xuat_excel({'No_dong': df_medium_debt[cols_show]}), "Danh_sach_no_dong.xlsx", key="dl_m")
                else:
                    st.info("Không có đơn vị nào trong nhóm này.")

            with tab_short:
                st.markdown("##### 🔸 Danh sách đơn vị chậm đóng dưới **1 tháng** (`tyleno < 1.0`)")
                if len(df_short_debt) > 0:
                    hien_bang(df_short_debt[cols_show])
                    st.download_button("📥 Tải danh sách Chậm đóng (Excel)", xuat_excel({'Cham_dong': df_short_debt[cols_show]}), "Danh_sach_cham_dong.xlsx", key="dl_s")
                else:
                    st.info("Không có đơn vị nào trong nhóm này.")

            with tab_safe_t:
                st.markdown("##### ✅ Danh sách đơn vị không còn nợ (`_tien_ck` bằng 0 hoặc âm = nộp thừa)")
                if len(df_safe) > 0:
                    hien_bang(df_safe[cols_show])
                    st.download_button("📥 Tải danh sách An toàn (Excel)", xuat_excel({'An_toan': df_safe[cols_show]}), "Danh_sach_an_toan.xlsx", key="dl_saf")
                else:
                    st.info("Không có đơn vị nào trong nhóm này.")

            with tab_unpaid:
                st.markdown("##### 🚨 Danh sách các đơn vị **Chưa nộp tiền trong tháng** (`_tien_unc = 0`), được sắp xếp từ số tiền nợ cuối kỳ (`_tien_ck`) **cao nhất đến thấp nhất**:")
                if len(df_unpaid) > 0:
                    hien_bang(df_unpaid[cols_show])
                    st.download_button("📥 Tải danh sách Chưa nộp tiền (Excel)", xuat_excel({'Chua_nop_tien': df_unpaid[cols_show]}), "Danh_sach_chua_nop_tien.xlsx", key="dl_unp")
                else:
                    st.info("Tuyệt vời! Tất cả các đơn vị đều đã có phát sinh nộp tiền trong tháng.")

            st.markdown("---")
            col_a, col_b = st.columns(2)
            
            with col_a:
                st.markdown("#### 🔴 Top 10 Đơn Vị Có Số Tiền Cuối Kỳ (`_tien_ck`) Cao Nhất")
                top10_ck = df_master.sort_values(by='_tien_ck', ascending=False).head(10)
                fig, ax = plt.subplots(figsize=(9, 7))
                ax.barh(range(len(top10_ck)), top10_ck['_tien_ck'] / 1e6, color='#e74c3c')
                ax.set_yticks(range(len(top10_ck)), top10_ck['tendvi'].str[:35])
                ax.set_xlabel('Số tiền cuối kỳ / Nợ (Triệu VNĐ)', fontweight='bold')
                ax.set_title('Top 10 Đơn vị nợ cuối kỳ lớn nhất', fontsize=12, fontweight='bold')
                ax.invert_yaxis()
                plt.subplots_adjust(left=0.35)
                st.pyplot(fig)
                
            with col_b:
                st.markdown("#### 🔵 Tỷ Trọng Phân Bổ Các Nhóm Rủi Ro")
                risk_counts = df_master['Muc_Do_Rui_Ro'].value_counts()
                fig2, ax2 = plt.subplots(figsize=(7, 7))
                ax2.pie(risk_counts.values, labels=[n.split(' ', 1)[1].split(' (')[0] for n in risk_counts.index], autopct='%1.1f%%', colors=[MAU_NHOM[n] for n in risk_counts.index], startangle=140)
                st.pyplot(fig2)

        # -------------------------------------------------------------
        # TÍNH NĂNG 2: TRỢ LÝ AI TRA CỨU NGÔN NGỮ TỰ NHIÊN
        # -------------------------------------------------------------
        elif menu == "🤖 2. Trợ Lý AI Tra Cứu Ngôn Ngữ Tự Nhiên":
            st.subheader("🤖 Trợ Lý Ảo Truy Vấn Dữ Liệu Bằng Ngôn Ngữ Tự Nhiên")
            st.info("💡 **Ví dụ câu lệnh:** Nhập `chưa nộp` hoặc `nợ cuối kỳ > 50000000`.")
            
            query = st.text_input("💬 Nhập yêu cầu tìm kiếm của bạn:")
            if query:
                try:
                    query_lower = query.lower()
                    if "chưa nộp" in query_lower:
                        result_df = df_master[df_master['_tien_unc'].fillna(0) == 0].sort_values(by='_tien_ck', ascending=False)
                    elif "nợ cuối kỳ >" in query_lower:
                        val = float(query_lower.split("nợ cuối kỳ >")[1].strip())
                        result_df = df_master[df_master['_tien_ck'] > val]
                    else:
                        result_df = df_master[df_master['tendvi'].astype(str).str.contains(query, case=False, na=False, regex=False)]
                    
                    st.success(f"Tìm thấy **{len(result_df):,}** đơn vị phù hợp:")
                    hien_bang(result_df[DS_COT])
                except Exception as ex:
                    st.warning(f"Không hiểu câu lệnh. Vui lòng thử lại theo cú pháp mẫu. (Lỗi: {ex})")

        # -------------------------------------------------------------
        # TÍNH NĂNG 3: QUẢN LÝ CHUYÊN QUẢN & CRM TÁC NGHIỆP
        # -------------------------------------------------------------
        elif menu == "👤 3. Quản Lý Chuyên Quản & CRM Tác Nghiệp":
            st.subheader("👤 Nhật Ký CRM & Theo Dõi Tác Nghiệp Chuyên Quản")
            
            quan_col = 'dsnv' if 'dsnv' in df_master.columns else ('ma_quan' if 'ma_quan' in df_master.columns else None)
            
            if quan_col:
                # Một đơn vị có thể có nhiều cán bộ (dsnv ngăn cách bằng dấu phẩy) -> tách từng người
                ds_can_bo = df_master[quan_col].str.split(',').apply(lambda ds: [x.strip() for x in ds if x.strip()])
                selected_quan = st.selectbox("👉 Chọn Cán bộ Chuyên quản:", sorted({x for ds in ds_can_bo for x in ds}))
                df_quan = df_master[ds_can_bo.apply(lambda ds: selected_quan in ds)]
                
                st.markdown(f"#### Danh sách đơn vị do **{selected_quan}** phụ trách ({len(df_quan)} đơn vị)")
                hien_bang(df_quan[DS_COT])
                
                st.markdown("---")
                st.markdown("### 📝 Sổ Tay Ghi Nhận Lịch Sử Tác Nghiệp (CRM Log)")
                with st.form("crm_form"):
                    c_madvi = st.selectbox("Chọn mã đơn vị làm việc:", df_quan['madvi'].astype(str).unique())
                    c_action = st.selectbox("Hình thức tác nghiệp:", ["Gọi điện nhắc nợ", "Gửi công văn", "Gặp trực tiếp doanh nghiệp", "Hứa hẹn lịch nộp"])
                    c_note = st.text_area("Nội dung trao đổi / Ghi chú chi tiết:")
                    c_staff = st.text_input("Tên cán bộ thực hiện:", value=selected_quan)
                    
                    submitted_crm = st.form_submit_button("💾 Lưu Nhật Ký Tác Nghiệp")
                    if submitted_crm:
                        unit_name = df_quan[df_quan['madvi'].astype(str) == c_madvi]['tendvi'].values[0]
                        new_log = pd.DataFrame([{
                            'Thoi_Gian': datetime.now().strftime("%Y-%m-%d %H:%M"),
                            'Ma_Dvi': c_madvi,
                            'Ten_Dvi': unit_name,
                            'Hanh_Dong': c_action,
                            'Noi_Dung': c_note,
                            'Can_Bo': c_staff
                        }])
                        st.session_state['crm_logs'] = pd.concat([st.session_state['crm_logs'], new_log], ignore_index=True)
                        st.success("Đã lưu nhật ký CRM thành công!")
                
                if len(st.session_state['crm_logs']) > 0:
                    st.markdown("#### 📋 Lịch sử tác nghiệp đã lưu trong hệ thống:")
                    hien_bang(st.session_state['crm_logs'])

        # -------------------------------------------------------------
        # TÍNH NĂNG 4: GỬI EMAIL TỰ ĐỘNG QUA GMAIL API/SMTP
        # -------------------------------------------------------------
        elif menu == "📧 4. Gửi Email Tự Động Qua Gmail API/SMTP":
            st.subheader("📧 Hệ Thống Tự Động Gửi Email Nhắc Nợ Hàng Loạt Qua Gmail")
            st.markdown("---")
            
            st.warning("⚠️ **Lưu ý cấu hình Gmail:** Sử dụng **Mật khẩu ứng dụng (App Password)** trong tài khoản Google của bạn.")
            
            st.info("ℹ️ File dữ liệu không có email của đơn vị (cột `dsnv` là email cán bộ BHXH), nên cần nhập email người nhận. "
                    "Danh sách chỉ gồm đơn vị còn nợ. Trong nội dung có thể dùng `{{tên_cột}}`, hệ thống tự điền số liệu.")
            df_no = df_master[df_master['_tien_ck'] > 0].sort_values(by='_tien_ck', ascending=False)
            
            with st.form("gmail_form"):
                col_g1, col_g2 = st.columns(2)
                with col_g1:
                    sender_email = st.text_input("Email người gửi:", placeholder="your_email@gmail.com")
                    sender_password = st.text_input("Mật khẩu ứng dụng Gmail (16 ký tự):", type="password")
                with col_g2:
                    email_subject = st.text_input("Tiêu đề Email:", value="THÔNG BÁO: Đôn đốc nộp tiền BHXH, BHYT, BHTN")
                    target_unit_email = st.selectbox("Chọn đơn vị nhận email:", df_no['madvi'] + " - " + df_no['tendvi'])
                    recipient_email = st.text_input("Email của đơn vị nhận:", placeholder="ketoan@donvi.vn")
                
                email_body = st.text_area("Nội dung Email nhắc nợ:", value="Kính gửi Quý đơn vị,\n\nĐơn vị: {{tendvi}} (mã {{madvi}})\nSố tiền đã nộp trong kỳ: {{_tien_unc}} đồng\nSố tiền còn nợ cuối kỳ: {{_tien_ck}} đồng\n\nĐề nghị đơn vị khẩn trương thanh toán.\n\nTrân trọng!")
                
                send_btn = st.form_submit_button("🚀 Gửi Email Tự Động Ngay")
                
                if send_btn:
                    if not sender_email or not sender_password:
                        st.error("Vui lòng điền đầy đủ thông tin tài khoản gửi!")
                    elif not re.fullmatch(r"[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+", recipient_email.strip()):
                        st.error("Vui lòng nhập đúng một địa chỉ email của đơn vị nhận!")
                    else:
                        try:
                            selected_madvi = target_unit_email.split(" - ")[0]
                            row_u = df_master[df_master['madvi'].astype(str) == selected_madvi].iloc[0]
                            recipient_email = recipient_email.strip()
                            noi_dung = thay_the(email_body, du_lieu_tron(row_u))
                                
                            msg = MIMEMultipart()
                            msg['From'] = sender_email
                            msg['To'] = recipient_email
                            msg['Subject'] = email_subject
                            msg.attach(MIMEText(noi_dung, 'plain', 'utf-8'))
                            
                            server = smtplib.SMTP('smtp.gmail.com', 587)
                            server.starttls()
                            server.login(sender_email, sender_password)
                            server.sendmail(sender_email, recipient_email, msg.as_string())
                            server.quit()
                            
                            st.success(f"✅ Đã gửi email thành công đến {row_u.get('tendvi')} ({recipient_email})!")
                        except Exception as e:
                            st.error(f"❌ Gửi email thất bại: {e}")

        # -------------------------------------------------------------
        # TÍNH NĂNG 5: PHÂN TÍCH BIẾN ĐỘNG ĐA KỲ (MoM)
        # -------------------------------------------------------------
        elif menu == "📈 5. Phân Tích Biến Động Đa Kỳ (MoM)":
            st.subheader("📈 Phân Tích Biến Động Giữa 2 Kỳ")
            
            if df_prev is not None:
                st.success("Đã nhận diện dữ liệu tháng trước!")
                merged = pd.merge(df_master, df_prev, on='madvi', suffixes=('_nay', '_truoc'))
                if '_tien_ck_nay' in merged.columns and '_tien_ck_truoc' in merged.columns:
                    merged['Chenh_Lech_Tien_CK'] = merged['_tien_ck_nay'] - merged['_tien_ck_truoc']
                    st.markdown("#### Top đơn vị có số tiền cuối kỳ tăng mạnh nhất:")
                    top_inc = merged.sort_values(by='Chenh_Lech_Tien_CK', ascending=False).head(10)
                    hien_bang(top_inc[['madvi', 'tendvi_nay', '_tien_ck_truoc', '_tien_ck_nay', 'Chenh_Lech_Tien_CK']])
                else:
                    st.warning("Không tìm thấy cột '_tien_ck' ở cả hai file để so sánh.")
            else:
                st.info("ℹ️ Vui lòng tải file Excel tháng trước ở thanh bên trái để kích hoạt.")

        # -------------------------------------------------------------
        # TÍNH NĂNG 6: SOẠN & TẢI CÔNG VĂN WORD HÀNG LOẠT
        # -------------------------------------------------------------
        elif menu == "📝 6. Soạn & Tải Công Văn Word Hàng Loạt":
            st.subheader("📝 Tự Động Hóa Soạn Thảo Công Văn Nhắc Nợ (.docx)")
            
            template_file = st.file_uploader("📤 Tải lên file Word mẫu gốc (.docx)", type=["docx"])
            
            if template_file is not None:
                target_unit = st.selectbox("Chọn đơn vị cần tạo công văn:", df_master['madvi'].astype(str) + " - " + df_master['tendvi'].astype(str))
                
                if st.button("⚙️ Tạo Công Văn Cho Đơn Vị"):
                    selected_madvi = target_unit.split(" - ")[0]
                    row_data = df_master[df_master['madvi'].astype(str) == selected_madvi].iloc[0]
                    
                    data_dict = du_lieu_tron(row_data)  # mọi cột trong file gốc đều dùng được: {{ten_cot}}
                    
                    doc = Document(template_file)
                    for p in doc.paragraphs:
                        if '{{' in p.text:
                            p.text = thay_the(p.text, data_dict)
                    for table in doc.tables:
                        for row in table.rows:
                            for cell in row.cells:
                                if '{{' in cell.text:
                                    cell.text = thay_the(cell.text, data_dict)
                                        
                    doc_io = io.BytesIO()
                    doc.save(doc_io)
                    doc_io.seek(0)
                    
                    st.success("Đã tạo công văn thành công!")
                    st.download_button("📥 Tải xuống Công Văn (.docx)", doc_io, f"Cong_van_{selected_madvi}.docx")

        # -------------------------------------------------------------
        # TÍNH NĂNG 7: KHO DỮ LIỆU GỐC & XUẤT BÁO CÁO
        # -------------------------------------------------------------
        elif menu == "📋 7. Kho Dữ Liệu Gốc & Xuất Báo Cáo":
            st.subheader("📋 Kho Dữ Liệu Gốc & Xuất Báo Cáo Tổng Hợp")
            
            search_key = st.text_input("🔎 Tìm kiếm nhanh theo Tên hoặc Mã đơn vị:")
            if search_key:
                filtered_df = df_goc[df_master['tendvi'].str.contains(search_key, case=False, regex=False) | 
                                     df_master['madvi'].str.contains(search_key, case=False, regex=False)]
            else:
                filtered_df = df_goc
                
            st.caption(f"Toàn bộ {df_goc.shape[1]} cột của file gốc. Bản 12 cột chỉ tiêu nằm ở mục 📑 Báo Cáo Chỉ Tiêu.")
            hien_bang(filtered_df)
            
            if st.button("⚙️ Tạo file Excel dữ liệu gốc"):
                st.download_button("📥 Tải xuống dữ liệu gốc (Excel)", xuat_excel({'Du_lieu_goc': filtered_df}, dong_tong=False), "Du_lieu_goc.xlsx")

    except Exception as e:
        st.error(f"⚠️ Đã có lỗi xảy ra khi xử lý file: {e}")
else:
    st.info("👆 Vui lòng tải lên file Excel dữ liệu thô ở thanh bên trái để khởi động toàn bộ hệ thống thông minh.")
