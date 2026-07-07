import datetime as dt
import pandas as pd
import streamlit as st

# =========================================================================
# KHỐI CSS TỐI CAO ĐẶT Ở ĐẦU FILE (BẢN CHUẨN HÓA TOÀN DIỆN KHÔNG XUNG ĐỘT)
# =========================================================================
st.html(
    """
    <style>
        /* 1. Đổi màu nền giấy Kindle và phông chữ Cambria mượt mà toàn ứng dụng */
        html, body, [data-testid="stAppViewContainer"], [data-testid="stApp"], .main {
            background-color: #F2ECE4 !important;
            color: #111111 !important;
            font-family: 'Cambria', 'Times New Roman', serif !important;
        }
        
        /* Diện tích hiển thị tối đa tràn rộng ra 95% màn hình */
        div.stMainBlockContainer, [data-testid="stMainBlockContainer"] {
            max-width: 95% !important;
            padding-left: 2rem !important;
            padding-right: 2rem !important;
            padding-top: 1rem !important;
        }

        /* 2. Đổi màu nền cho thanh bên trái (Sidebar) */
        [data-testid="stSidebar"], [data-testid="stSidebarNav"] {
            background-color: #EBE4DA !important;
            border-right: 1px solid #D7CFC7 !important;
        }

        /* 3. Ô NHẬP LIỆU: Nền trắng viền sẫm rõ khung hình */
        input, select, textarea,
        div[data-baseweb="select"] > div,
        div[data-baseweb="input"] > div,
        .stTextInput input {
            background-color: #FFFFFF !important;
            color: #111111 !important;
            font-family: 'Cambria', serif !important;
            border: 1px solid #B5A99B !important;
            border-radius: 6px !important;
        }
        input {
            color: #111111 !important;
            -webkit-text-fill-color: #111111 !important;
        }

                 /* 4. ĐỊNH DẠNG Ô TRẮNG UPLOAD THEO GIẢI PHÁP GẮN TÊN ĐỘC LẬP (ĐÃ FIX CHỮ BAY RA NGOÀI) */
        div[data-testid="stFileUploaderDropzone"], section[data-testid="stFileUploaderDropzone"] {
            background-color: #FFFFFF !important;
            border: 1px solid #B5A99B !important; /* Đổi nét đứt thành nét liền đồng bộ với các ô tìm kiếm */
            border-radius: 6px !important;
            padding: 0px 14px !important; 
            height: 46px !important;      /* Cao khít bằng phẳng tuyệt đối với nút Xuất file Excel */
            min-height: 46px !important;
            display: flex !important;
            align-items: center !important;
            justify-content: flex-start !important; /* Ép nội dung chữ xuất phát từ lề trái */
            position: relative !important;          /* Khóa cứng mốc tọa độ tại khung viền này */
        }

        /* Ẩn hoàn toàn nút xám và các ký tự hệ thống cũ bên trong ô trắng */
        div[data-testid="stFileUploaderDropzone"] button,
        div[data-testid="stFileUploaderDropzone"] span,
        div[data-testid="stFileUploaderDropzone"] div[data-testid="stMarkdownContainer"],
        div[data-testid="stFileUploaderDropzone"] p,
        div[data-testid="stFileUploaderDropzone"] svg {
            display: none !important;
        }

        /* ĐƯA CHỮ MỜ QUAY TRỞ LẠI VÀO CHÍNH GIỮA TRONG KHUNG */
        div[data-testid="stFileUploaderDropzone"]::before {
            content: "📥 Click hoặc kéo thả file vào đây để tải lên..." !important;
            font-family: 'Cambria', serif !important;
            font-size: 14px !important;
            color: #777777 !important; /* Màu xám mờ trang nhã style Kindle */
            display: inline-block !important;
            margin: 0px !important;
            padding: 0px !important;


        /* 5. Khung viền Container (Form, Bộ lọc, 3 nút) */
        div[data-testid="stVerticalBlockBorderContainer"], [data-testid="stVerticalBlockBorderContainer"] {
            background-color: #FAF6F0 !important;
            border: 1px solid #D7CFC7 !important;
            border-radius: 8px !important;
        }

        /* 6. Cập nhật phông chữ Cambria toàn cục chống vỡ dấu */
        h1, h2, h3, h4, h5, h6, p, label, span, button, small, code, strong, div {
            font-family: 'Cambria', 'Times New Roman', serif !important;
        }

        /* 7. ĐỊNH DẠNG LƯỚI BẢNG DANH SÁCH */
        div[data-testid="stHorizontalBlock"] > div, div.stHorizontalBlock > div {
            border-left: 1px solid #D7CFC7 !important;
            padding-left: 8px !important;
            padding-right: 8px !important;
            white-space: normal !important; 
            overflow: visible !important;
            word-break: break-word !important;
        }
        div[data-testid="stHorizontalBlock"] > div:last-child, div.stHorizontalBlock > div:last-child {
            border-right: 1px solid #D7CFC7 !important;
        }
        div[data-testid="stHorizontalBlock"], div.stHorizontalBlock {
            border-bottom: 1px solid #D7CFC7 !important;
            padding-top: 10px !important;
            padding-bottom: 10px !important;
            margin-bottom: 0px !important;
            align-items: center !important;
        }
        div[data-testid="stHorizontalBlock"] span, div[data-testid="stHorizontalBlock"] p,
        div.stHorizontalBlock span, div.stHorizontalBlock p {
            font-size: 15px !important;
            line-height: 1.3 !important;
        }
        div[data-testid="stHorizontalBlock"]:first-of-type, div.stHorizontalBlock:first-of-type {
            background-color: #EBE4DA !important;
            font-weight: bold !important;
        }

        /* 8. TIÊU DIỆT CHỮ RÁC OUBLE_ARROW_RIGHT */
        div.stAppHeader, header, [data-testid="stHeader"] {
            display: none !important;
            visibility: hidden !important;
            height: 0px !important;
        }
        div[data-testid="stSidebarCollapsedControl"] {
            position: absolute !important;
            left: -9999px !important;
        }
               /* 9. ĐỘT PHÁ GỌT PHẲNG KHUNG 3 NÚT: Triệt tiêu hoàn toàn khoảng đệm thừa trên dưới */
        div[data-testid="stVerticalBlockBorderContainer"]:has(button[key*="uploader"]),
        div[data-testid="stVerticalBlockBorderContainer"]:has(div[data-testid="stFileUploader"]) {
            padding-top: 4px !important;    /* Thắt chặt lề trên */
            padding-bottom: 4px !important; /* Thắt chặt lề dưới */
            margin-top: 0px !important;
            margin-bottom: 0px !important;
        }

        /* Loại bỏ khoảng trống trống lãng phí do Streamlit tự động sinh ra trong các cột công cụ */
        div[data-testid="stHorizontalBlock"]:has(button[key*="uploader"]) {
            gap: 12px !important;
        }
        div[data-testid="stHorizontalBlock"]:has(button[key*="uploader"]) div[data-testid="stVerticalBlock"] {
            gap: 0px !important;
            padding: 0px !important;
        }


    </style>
    """
)
# 2. Khai báo bộ điều khiển trên Sidebar (Bắt buộc phải có để định nghĩa biến)
with st.sidebar:
    st.header("⚙️ Cấu hình tiêu đề")
    title_color = st.color_picker("Chọn màu sắc chữ tiêu đề", "#1E3A8A")
    title_size = st.slider("Kích thước chữ (px)", min_value=20, max_value=70, value=36, step=2)
    margin_top = st.slider("Khoảng cách lề trên (px)", min_value=-50, max_value=100, value=0, step=5)
    margin_bottom = st.slider("Khoảng cách lề dưới (px)", min_value=0, max_value=100, value=20, step=5)
   
# 3. Ép Streamlit xóa khoảng trống đỉnh trang nhưng GIỮ LẠI NÚT MŨI TÊN
st.html(
    """
    <style>
        .block-container {
            padding-top: 0px !important;
            padding-bottom: 0px !important;
        }
        /* Giữ nút mũi tên luôn hiển thị rõ ràng ở góc trái */
        .stAppHeader {
            background-color: transparent !important;
        }
    </style>
    """
)

# 4. Hiển thị tiêu đề (Đặt giá trị lề mặc định rộng rãi hơn để không bị sát lề)
st.markdown(
    "<div style='margin-top: " + str(margin_top + 40) + "px; margin-bottom: " + str(margin_bottom) + "px; text-align: center; width: 100%;'>"
        "<h1 style='color: " + str(title_color) + "; font-size: " + str(title_size) + "px; font-family: sans-serif; margin: 0; padding: 0; display: inline-block;'>"
            "HỆ THỐNG QUẢN LÝ NHÂN SỰ"
        "</h1>"
    "</div>", 
    unsafe_allow_html=True
)

# =========================================================================
# --- GIỮ NGUYÊN TOÀN BỘ CODE FORM KHAI BÁO CỦA BẠN PHÍA DƯỚI ---

# st.title("👥 HỆ THỐNG QUẢN LÝ NHÂN SỰ CHUYÊN NGHIỆP")
# Khởi tạo danh mục Khoa/Phòng mẫu
if "khoa_phong_list" not in st.session_state:
    st.session_state.khoa_phong_list = [
        "Khoa Khám bệnh",
        "Khoa Xét nghiệm",
        "Khối Phòng ban chức năng",
        "Khoa Dược",
    ]

# Khởi tạo bảng DataFrame lưu trữ nhân sự mẫu nếu hệ thống vừa chạy lần đầu
if "df_nhansu" not in st.session_state:
    data_mau = [
        {
            "Mã nhân viên": "NV001",
            "Họ và tên": "Nguyễn Văn A",
            "Giới tính": "Nam",
            "Ngày sinh": "1990-01-01",
            "Email": "anv@gmail.com",
            "Số điện thoại": "0901234567",
            "Đơn vị cấp 2": "Khối Lâm sàng",
            "Đơn vị cấp 3": "Khoa Khám bệnh",
            "Trạng thái hiện tại của nhân viên": "Đang làm việc",
        },
        {
            "Mã nhân viên": "NV002",
            "Họ và tên": "Trần Thị B",
            "Giới tính": "Nữ",
            "Ngày sinh": "1995-05-15",
            "Email": "btt@gmail.com",
            "Số điện thoại": "0987654321",
            "Đơn vị cấp 2": "Khối Cận lâm sàng",
            "Đơn vị cấp 3": "Khoa Xét nghiệm",
            "Trạng thái hiện tại của nhân viên": "Nghỉ thai sản",
        },
    ]
    st.session_state.df_nhansu = pd.DataFrame(data_mau)
@st.dialog("➕ THÊM MỚI NHÂN SỰ VÀO HỆ THỐNG", width="large")
def form_them_nhan_su():
    with st.form("nhap_lieu_form", clear_on_submit=True):
      
        f1, f2, f3, f4 = st.columns(4)
        ma_nv = f1.text_input("Mã nhân viên (*)")
        ho_ten = f2.text_input("Họ và tên (*)")
        gioi_tinh = f3.selectbox("Giới tính", ["Nam", "Nữ", "Khác"])
        ngay_sinh = f4.date_input("Ngày sinh", value=dt.date(1990, 1, 1))

        f5, f6, f7, f8 = st.columns(4)
        email = f5.text_input("Email")
        sdt = f6.text_input("Số điện thoại")
        cccd = f7.text_input("Số CCCD/CMT")
        ngay_cap = f8.date_input("Ngày cấp CCCD", value=dt.date.today())

        noi_cap = st.text_input("Nơi cấp CCCD")

       
        f9, f10, f11, f12 = st.columns(4)
        trinh_do = f9.selectbox(
            "Trình độ",
            [
                "Tiến sĩ",
                "Thạc sĩ",
                "Bác sĩ Chuyên khoa II",
                "Bác sĩ Chuyên khoa I",
                "Bác sĩ",
                "Cử nhân",
                "Khác",
            ],
        )
        hoc_ham = f10.selectbox("Học hàm", ["", "Giáo sư", "Phó Giáo sư"])
        chuyen_nganh = f11.text_input("Chuyên ngành đào tạo")
        hang_cdnn = f12.text_input("Hạng CDNN (Ví dụ: Hạng II)")

        f13, f14, f15, f16 = st.columns(4)
        chuc_vu = f13.text_input("Chức vụ")
        chuc_danh = f14.text_input("Chức danh")
        kiem_nhiem = f15.text_input("Kiêm nhiệm")
        doi_tuong = f16.selectbox(
            "Đối tượng", ["Viên chức", "Người lao động", "Hợp đồng ngắn hạn"]
        )

        st.markdown("#### III. Đơn vị công tác & Trạng thái")
        f17, f18, f19 = st.columns(3)
        dv_cap1 = f17.text_input(
            "Đơn vị cấp 1", value="Bệnh viện Da liễu Trung ương"
        )
        dv_cap2 = f18.selectbox(
            "Đơn vị cấp 2 (Khối chức năng)",
            ["Khối Lâm sàng", "Khối Cận lâm sàng", "Khối Phòng ban chức năng"],
        )
        dv_cap3 = f19.selectbox(
            "Đơn vị cấp 3 (Khoa/Phòng)",
            [k for k in st.session_state.khoa_phong_list if k != "Tất cả"],
        )

        f20, f21 = st.columns(2)
        loai_hd = f20.text_input("Loại hợp đồng")
        trang_thai = f21.selectbox(
            "Trạng thái hiện tại của nhân viên",
            ["Đang làm việc", "Nghỉ thai sản", "Đã thôi việc"],
        )

        submit_btn = st.form_submit_button(
            "💾 Xác nhận lưu nhân sự", use_container_width=True
        )

        if submit_btn:
            if not ma_nv.strip() or not ho_ten.strip():
                st.error("Vui lòng nhập đầy đủ Mã nhân viên và Họ tên!")
            elif (
                ma_nv.strip()
                in st.session_state.df_nhansu["Mã nhân viên"].values
            ):
                st.error(
                    f"Mã nhân viên '{ma_nv.strip()}' đã tồn tại trên hệ thống!"
                )
            else:
                new_person = {
                    "Mã nhân viên": ma_nv.strip(),
                    "Họ và tên": ho_ten.strip(),
                    "Email": email.strip(),
                    "Số điện thoại": sdt.strip(),
                    "Ngày sinh": ngay_sinh.strftime("%Y-%m-%d"),
                    "Giới tính": gioi_tinh,
                    "Số CCCD/CMT": cccd.strip(),
                    "Ngày cấp": ngay_cap.strftime("%Y-%m-%d"),
                    "Nơi cấp": noi_cap.strip(),
                    "Đối tượng": doi_tuong,
                    "Loại hợp đồng": loai_hd.strip(),
                    "Hạng CDNN": hang_cdnn.strip(),
                    "Chức vụ": chuc_vu.strip(),
                    "Chức danh": chuc_danh.strip(),
                    "Kiêm nhiệm": kiem_nhiem.strip(),
                    "Đơn vị cấp 1": dv_cap1.strip(),
                    "Đơn vị cấp 2": dv_cap2,
                    "Đơn vị cấp 3": dv_cap3,
                    "Trạng thái hiện tại của nhân viên": trang_thai,
                    "Trình độ": trinh_do,
                    "Chuyên ngành đào tạo": chuyen_nganh.strip(),
                    "Học hàm": hoc_ham,
                }
                st.session_state.df_nhansu = pd.concat(
                    [st.session_state.df_nhansu, pd.DataFrame([new_person])],
                    ignore_index=True,
                )
                st.toast(f"Thêm thành công nhân sự: {ho_ten.strip()}!", icon="✅")
                st.rerun()
# =========================================================================
# ĐỊNH NGHĨA CỬA SỔ POP-UP XÁC NHẬN NẠP (ĐẠ SỬA ĐỒNG BỘ TÊN BIẾN ĐẾM KHỬ LỖI ĐỎ)
# =========================================================================
@st.dialog("🚀 XÁC NHẬN NẠP DỮ LIỆU TỪ FILE EXCEL", width="medium")
def hien_thi_popup_xac_nhan(df_imported_data):
    st.warning("Hệ thống đã đọc thành công file Excel của bạn!")
    st.markdown(f"👉 Tổng số nhân sự phát hiện trong file: **{len(df_imported_data)} người**")
    st.write("Vui lòng nhấn nút dưới đây để chính thức đồng bộ vào danh sách nhân sự gốc:")
    st.markdown("---")
    
    if st.button("🔥 CHÍNH THỨC NẠP VÀO HỆ THỐNG", use_container_width=True, type="primary"):
        df_updated = pd.concat([df_imported_data, st.session_state.df_nhansu]).drop_duplicates(subset=["Mã nhân viên"], keep="first")
        st.session_state.df_nhansu = df_updated.reset_index(drop=True)
        
        # --- ĐÃ SỬA DÒNG 336: Thay thế thành excel_version_counter để khớp 100% với cột 3 ---
        if "excel_version_counter" not in st.session_state:
            st.session_state.excel_version_counter = 0
        st.session_state.excel_version_counter += 1
        
        st.success("🎉 Nạp dữ liệu thành công!")
        st.rerun()

# =========================================================================
# --- THANH CÔNG CỤ 3 NÚT ĐỒNG HÀNG ĐỒNG VIỀN CHUẨN ĐẸP 100% ---
# =========================================================================
with st.container(border=True):
    # Cấu hình vertical_alignment="bottom" để ép cả 3 ô dóng thẳng hàng ngang tắp lự theo lề dưới
    col_action1, col_action2, col_action3 = st.columns([1.6, 1.1, 1.4], vertical_alignment="bottom")

    with col_action1:
        # --- ĐÃ XÓA KHỐI DIV MARGIN-BOTTOM 25PX GÂY PHÌNH ĐỘ CAO KHUNG ---
        if st.button(
            "➕ THÊM MỚI NHÂN SỰ VÀO HỆ THỐNG", use_container_width=True
        ):
            form_them_nhan_su()

    with col_action2:
        # --- ĐÃ XÓA KHỐI DIV MARGIN-BOTTOM 25PX GÂY PHÌNH ĐỘ CAO KHUNG ---
        @st.cache_data
        def convert_df_to_excel(df):
            import io
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="DanhSachNhanSu")
            return output.getvalue()

        excel_data = convert_df_to_excel(st.session_state.df_nhansu)
        st.download_button(
            label="📥 Xuất file Excel",
            data=excel_data,
            file_name=f"Danh_sach_nhan_su_{dt.date.today()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )

    with col_action3:
        # --- ĐÃ XÓA KHỐI ST.HTML CHỨA TIÊU ĐỀ TRỐNG ĐỂ TRÁNH TẠO GAP KỸ THUẬT LÃNG PHÍ ---
        
        # Khởi tạo version uploader trong session_state để kiểm soát làm sạch file
        if "excel_version_counter" not in st.session_state:
            st.session_state.excel_version_counter = 0

        # Tạo key động dựa trên biến đếm để ép Streamlit xóa sạch file kẹt khi tăng số
        current_uploader_key = f"uploader_version_{st.session_state.excel_version_counter}"

        uploaded_file = st.file_uploader(
            "", 
            type=["xlsx"],
            key=current_uploader_key,
            label_visibility="collapsed" # Ẩn hoàn toàn nhãn trống để uploader thu nhỏ diện tích dọc tối đa
        )
        
          
        if uploaded_file is not None:
            try:
                # SỬA LỖI 2: Thêm converters để ép cột Số điện thoại và Số CCCD/CMT luôn giữ định dạng Chữ (Text) nguyên bản, không mất số 0
                df_imported = pd.read_excel(
                    uploaded_file, 
                        converters={
                        "Số điện thoại": str, 
                        "Số CCCD": str, 
                        "Số CCCD/CMT": str,
                        "Email": str
                    
                    }
                )
                
                # Làm sạch khoảng trắng tên cột
                df_imported.columns = df_imported.columns.astype(str).str.strip()
                
                # SỬA LỖI 3: Đồng bộ ánh xạ tên cột CCCD/CMT từ file Excel nếu có
                if "Số CCCD/CMT" in df_imported.columns and "Số CCCD" not in df_imported.columns:
                    df_imported["Số CCCD"] = df_imported["Số CCCD/CMT"]
                elif "Số CCCD" in df_imported.columns and "Số CCCD/CMT" not in df_imported.columns:
                    df_imported["Số CCCD/CMT"] = df_imported["Số CCCD"]

                if "Mã nhân viên" in df_imported.columns and "Họ và tên" in df_imported.columns:
                    hien_thi_popup_xac_nhan(df_imported)
                else:
                    st.error("File sai cấu trúc! Cần cột 'Mã nhân viên' và 'Họ và tên'.")
            except Exception as e:
                st.error(f"Lỗi: {e}")


    
# --- BỘ LỌC TÌM KIẾM ĐÓNG KHUNG TÁCH BIỆT ---

with st.container(border=True):
    c1, c2, c3 = st.columns(3)
    search_name = c1.text_input(
        "🔑 Tìm theo Họ và tên / Mã NV",
        value="",
        placeholder="Nhập tên hoặc mã cần tìm...",
    )

    list_khoa_phong = (
        ["Tất cả"]
        + list(st.session_state.df_nhansu["Đơn vị cấp 3"].dropna().unique())
        if "Đơn vị cấp 3" in st.session_state.df_nhansu.columns
        else ["Tất cả"]
    )
    filter_khoa = c2.selectbox("🏢 Lọc theo Khoa/Phòng", options=list_khoa_phong)

    list_trang_thai = (
        ["Tất cả"]
        + list(
            st.session_state.df_nhansu[
                "Trạng thái hiện tại của nhân viên"
            ].dropna().unique()
        )
        if "Trạng thái hiện tại của nhân viên" in st.session_state.df_nhansu.columns
        else ["Tất cả"]
    )
    filter_status = c3.selectbox(
        "🟢 Lọc theo Trạng thái", options=list_trang_thai
    )

# Thực hiện xử lý logic bộ lọc trích xuất dữ liệu
df_filtered = st.session_state.df_nhansu.copy()

if search_name.strip():
    cond_name = df_filtered["Họ và tên"].str.contains(
        search_name.strip(), case=False, na=False
    )
    cond_ma = df_filtered["Mã nhân viên"].str.contains(
        search_name.strip(), case=False, na=False
    )
    df_filtered = df_filtered[cond_name | cond_ma]

if filter_khoa != "Tất cả":
    df_filtered = df_filtered[df_filtered["Đơn vị cấp 3"] == filter_khoa]

if filter_status != "Tất cả":
    df_filtered = df_filtered[
        df_filtered["Trạng thái hiện tại của nhân viên"] == filter_status
    ]

# Lấy dữ liệu đã qua bộ lọc tìm kiếm
df_hien_tai = df_filtered.copy()
df_hien_tai["Xóa hồ sơ"] = False

# Đưa cột Xóa lên vị trí đầu tiên
cols = ["Xóa hồ sơ"] + [c for c in df_hien_tai.columns if c != "Xóa hồ sơ"]
df_hien_tai = df_hien_tai[cols]
# =========================================================================
# 1. ĐỊNH NGHĨA CỬA SỔ POP-UP FULL THÔNG TIN (ĐỒNG NHẤT 100% VỚI FORM THÊM MỚI)
# =========================================================================
@st.dialog("📝 CẬP NHẬT FULL THÔNG TIN NHÂN VIÊN", width="large") # Đặt độ rộng lớn (large) để vừa khít form của bạn
def hien_thi_cua_so_sua(ma_nv_edit):
    df_all = st.session_state.df_nhansu
    nv_data = df_all[df_all["Mã nhân viên"] == ma_nv_edit]
    
    if not nv_data.empty:
        nv_row = nv_data.iloc[0]
        
        # Hàm xử lý làm sạch dữ liệu số từ Excel (Xóa đuôi .0 và nan trống)
        def clean_val(col_name):
            val = nv_row.get(col_name, "")
            if pd.isna(val): return ""
            return str(val).split('.')[0] if '.' in str(val) else str(val)
            
        # Hàm xử lý lấy giá trị ngày tháng an toàn
        def get_date_val(col_name):
            import datetime
            val = nv_row.get(col_name, None)
            if pd.isna(val) or val is None:
                return datetime.date.today()
            if isinstance(val, datetime.date):
                return val
            try:
                return pd.to_datetime(val).date()
            except:
                return datetime.date.today()

        # -----------------------------------------------------------------
        # I. THÔNG TIN CÁ NHÂN CƠ BẢN
        # -----------------------------------------------------------------
              
        col_i1, col_i2, col_i3, col_i4 = st.columns(4)
        with col_i1:
            st.text_input("Mã nhân viên (*)", value=clean_val("Mã nhân viên"), disabled=True)
            new_email = st.text_input("Email", value=clean_val("Email"))
        with col_i2:
            new_hoten = st.text_input("Họ và tên (*)", value=clean_val("Họ và tên"))
            new_phone = st.text_input("Số điện thoại", value=clean_val("Số điện thoại"))
        with col_i3:
            gt_options = ["Nam", "Nữ", "Khác"]
            old_gt = clean_val("Giới tính")
            gt_idx = gt_options.index(old_gt) if old_gt in gt_options else 0
            new_gioitinh = st.selectbox("Giới tính", options=gt_options, index=gt_idx)
            new_cccd = st.text_input("Số CCCD/CMT", value=clean_val("Số CCCD"))
        with col_i4:
            new_ngaysinh = st.date_input("Ngày sinh", value=get_date_val("Ngày sinh"))
            new_ngaycap = st.date_input("Ngày cấp CCCD", value=get_date_val("Ngày cấp CCCD"))
            
        new_noicap = st.text_input("Nơi cấp CCCD", value=clean_val("Nơi cấp CCCD"))
      
        # -----------------------------------------------------------------
        # II. TRÌNH ĐỘ CHUYÊN MÔN & VỊ TRÍ
        # -----------------------------------------------------------------
              
        col_ii1, col_ii2, col_ii3, col_ii4 = st.columns(4)
        with col_ii1:
            td_options = ["Tiến sĩ", "Thạc sĩ", "Bác sĩ CKI", "Bác sĩ CKII", "Đại học", "Cao đẳng", "Trung cấp"]
            old_td = clean_val("Trình độ")
            td_idx = td_options.index(old_td) if old_td in td_options else 0
            new_trinhdo = st.selectbox("Trình độ", options=td_options, index=td_idx)
            new_chucvu = st.text_input("Chức vụ", value=clean_val("Chức vụ"))
        with col_ii2:
            hh_options = ["Không", "Giáo sư", "Phó Giáo sư"]
            old_hh = clean_val("Học hàm")
            hh_idx = hh_options.index(old_hh) if old_hh in hh_options else 0
            new_hocham = st.selectbox("Học hàm", options=hh_options, index=hh_idx)
            new_chucdanh = st.text_input("Chức danh", value=clean_val("Chức danh"))
        with col_ii3:
            new_nganh = st.text_input("Chuyên ngành đào tạo", value=clean_val("Chuyên ngành đào tạo"))
            new_kiemnhiem = st.text_input("Kiêm nhiệm", value=clean_val("Kiêm nhiệm"))
        with col_ii4:
            new_hangcdnn = st.text_input("Hạng CDNN (Ví dụ: Hạng II)", value=clean_val("Hạng CDNN"))
            dt_options = ["Viên chức", "Hợp đồng lao động", "Khác"]
            old_dt = clean_val("Đối tượng")
            dt_idx = dt_options.index(old_dt) if old_dt in dt_options else 0
            new_doituong = st.selectbox("Đối tượng", options=dt_options, index=dt_idx)
            
       
        # -----------------------------------------------------------------
        # III. ĐƠN VỊ CÔNG TÁC & TRẠNG THÁI
        # -----------------------------------------------------------------
        st.markdown("##### III. Đơn vị công tác & Trạng thái")
        
        col_iii1, col_iii2, col_iii3 = st.columns(3)
        with col_iii1:
            new_dv1 = st.text_input("Đơn vị cấp 1", value=clean_val("Đơn vị cấp 1"))
        with col_iii2:
            new_dv2 = st.text_input("Đơn vị cấp 2 (Khối chức năng)", value=clean_val("Đơn vị cấp 2"))
        with col_iii3:
            kp_list = st.session_state.khoa_phong_list
            old_kp = clean_val("Đơn vị cấp 3")
            kp_idx = kp_list.index(old_kp) if old_kp in kp_list else 0
            new_khoaphong = st.selectbox("Đơn vị cấp 3 (Khoa/Phòng)", options=kp_list, index=kp_idx)
            
        # Thêm ô trạng thái làm việc xuống cuối cùng
        tt_options = ["Đang làm việc", "Nghỉ thai sản", "Đã thôi việc"]
        old_tt = clean_val("Trạng thái hiện tại của nhân viên")
        tt_idx = tt_options.index(old_tt) if old_tt in tt_options else 0
        new_trangthai = st.selectbox("Tình trạng làm việc hiện tại", options=tt_options, index=tt_idx)

                # -----------------------------------------------------------------
                # -----------------------------------------------------------------
        # NÚT XỬ LÝ LƯU HOẶC HỦY BỎ (ĐÃ THAY THẾ .at THÀNH .loc ĐỂ FIX TRIỆT ĐỂ LỖI)
        # -----------------------------------------------------------------
        st.markdown("---")
        col_save1, col_save2 = st.columns(2)
        with col_save1:
            if st.button("💾 XÁC NHẬN CẬP NHẬT", type="primary", use_container_width=True):
                # Tìm danh sách index của nhân viên có mã tương ứng
                idx_master = df_all[df_all["Mã nhân viên"] == ma_nv_edit].index
                
                # SỬA LỖI: Thay thế toàn bộ .at thành .loc để xử lý mảng index an toàn
                st.session_state.df_nhansu.loc[idx_master, "Họ và tên"] = new_hoten
                st.session_state.df_nhansu.loc[idx_master, "Giới tính"] = new_gioitinh
                
                # Ép ngày tháng về kiểu chuỗi chữ (str) trước khi lưu
                st.session_state.df_nhansu.loc[idx_master, "Ngày sinh"] = str(new_ngaysinh)
                st.session_state.df_nhansu.loc[idx_master, "Ngày cấp CCCD"] = str(new_ngaycap)
                
                st.session_state.df_nhansu.loc[idx_master, "Email"] = new_email
                st.session_state.df_nhansu.loc[idx_master, "Số điện thoại"] = new_phone
                st.session_state.df_nhansu.loc[idx_master, "Số CCCD"] = new_cccd
                st.session_state.df_nhansu.loc[idx_master, "Nơi cấp CCCD"] = new_noicap
                
                # Cập nhật trình độ chuyên môn
                st.session_state.df_nhansu.loc[idx_master, "Trình độ"] = new_trinhdo
                st.session_state.df_nhansu.loc[idx_master, "Học hàm"] = new_hocham
                st.session_state.df_nhansu.loc[idx_master, "Chuyên ngành đào tạo"] = new_nganh
                st.session_state.df_nhansu.loc[idx_master, "Hạng CDNN"] = new_hangcdnn
                st.session_state.df_nhansu.loc[idx_master, "Chức vụ"] = new_chucvu
                st.session_state.df_nhansu.loc[idx_master, "Chức danh"] = new_chucdanh
                st.session_state.df_nhansu.loc[idx_master, "Kiêm nhiệm"] = new_kiemnhiem
                st.session_state.df_nhansu.loc[idx_master, "Đối tượng"] = new_doituong
                
                # Cập nhật đơn vị công tác
                st.session_state.df_nhansu.loc[idx_master, "Đơn vị cấp 1"] = new_dv1
                st.session_state.df_nhansu.loc[idx_master, "Đơn vị cấp 2"] = new_dv2
                st.session_state.df_nhansu.loc[idx_master, "Đơn vị cấp 3"] = new_khoaphong
                st.session_state.df_nhansu.loc[idx_master, "Trạng thái hiện tại của nhân viên"] = new_trangthai
                
                st.success("🎉 Đã cập nhật và đồng bộ toàn bộ dữ liệu thành công!")
                st.rerun()
                
        with col_save2:
            if st.button("❌ HỦY BỎ", use_container_width=True):
                st.rerun()

# =========================================================================
# 2. THIẾT KẾ LẠI VÙNG TIÊU ĐỀ BẢNG VÀ BỘ LỌC SỐ TRANG (ĐÃ FIX LỆCH HÀNG)
# =========================================================================
ROWS_PER_PAGE = 15
total_rows = len(df_hien_tai)
total_pages = max(1, (total_rows + ROWS_PER_PAGE - 1) // ROWS_PER_PAGE)

# Đổi sang dùng vertical_alignment="top" để dóng hàng theo lề đỉnh
col_title_left, col_page_right = st.columns([3, 1], vertical_alignment="top")

with col_title_left:
    # MẸO ĐỘT PHÁ: Thêm padding-top: 25px để hạ độ cao dòng chữ xuống bằng phẳng tuyệt đối với ô nhập số
    st.markdown(
        "<h3 style='margin: 0px; padding: 25px 0px 0px 0px; font-family: Cambria, serif; font-weight: bold; color: #111111; letter-spacing: 0.5px;'>"
            "DANH SÁCH NHÂN SỰ"
        "</h3>", 
        unsafe_allow_html=True
    )

with col_page_right:
    current_page = st.number_input(
        f"Trang (Tổng: {total_pages})", 
        min_value=1, 
        max_value=total_pages, 
        value=1, 
        step=1,
        key="hr_page_navigation",
        label_visibility="visible"
    )

# Cắt lớp dữ liệu 15 dòng tương ứng để mang đi hiển thị xuống bảng phía dưới
start_idx = (current_page - 1) * ROWS_PER_PAGE
end_idx = min(start_idx + ROWS_PER_PAGE, total_rows)
df_page_current = df_hien_tai.iloc[start_idx:end_idx].reset_index()

# Dòng thông báo số lượng nhỏ tinh tế nằm ngay dưới tiêu đề bảng
st.write(f"📂 *Hiển thị từ nhân sự thứ {start_idx + 1} đến {end_idx} (Tổng số {total_rows} nhân sự)*")
st.markdown("<div style='margin-bottom: 10px;'></div>", unsafe_allow_html=True)

# =========================================================================
# 3. HIỂN THỊ DANH SÁCH TINH GỌN (Sửa lỗi index gọi nút bấm)
# =========================================================================
# Khởi tạo tiêu đề cột thẳng hàng
# --- ÉP CSS TẠO ĐƯỜNG VIỀN CHIA DÒNG VÀ CHIA CỘT CHO BẢNG ---
st.html(
    """
    <style>
        /* Tạo đường viền chia cột cho từng ô dữ liệu */
        [data-testid="stHorizontalBlock"] > div {
            border-left: 1px solid #E5E7EB !important; /* Đường kẻ dọc chia cột */
            padding-left: 8px !important;
            padding-right: 8px !important;
        }
        /* Bổ sung đường kẻ dọc cho ô cuối cùng bên phải để khép kín bảng */
        [data-testid="stHorizontalBlock"] > div:last-child {
            border-right: 1px solid #E5E7EB !important;
        }
        /* Tạo đường viền chia dòng hàng ngang cho mỗi hàng */
        [data-testid="stHorizontalBlock"] {
            border-bottom: 1px solid #E5E7EB !important; /* Đường kẻ ngang chia dòng */
            padding-top: 6px !important;
            padding-bottom: 6px !important;
            margin-bottom: 0px !important;
            align-items: center !important; /* Căn giữa nội dung theo chiều dọc dòng */
        }
        /* Tạo khung viền nổi bật riêng cho thanh tiêu đề hàng đầu tiên */
        .stMarkdown h2, .stMarkdown h3, .stMarkdown p {
            margin-bottom: 0px !important;
        }
    </style>
    """
)

# === ĐOẠN CODE TIÊU ĐỀ BẢNG CŨ CỦA BẠN (LƯU Ý: XÓA DÒNG st.markdown("---") NGAY PHÍA DƯỚI NÓ ĐI) ===
cols_header = st.columns([0.6, 1.2, 2, 1.8, 1.8, 1.5, 0.8, 0.8])
cols_header[0].markdown("**STT**")
cols_header[1].markdown("**Mã NV**")
cols_header[2].markdown("**Họ và tên**")
cols_header[3].markdown("**Chức danh**")
cols_header[4].markdown("**Khoa/Phòng**")
cols_header[5].markdown("**Tình trạng**")
cols_header[6].markdown("**Sửa**")
cols_header[7].markdown("**Xóa**")

# ... (Giữ nguyên vòng lặp hiển thị từng dòng nhân sự phía dưới của bạn và XÓA dòng st.markdown("---") ở cuối dòng luôn)


# Duyệt qua từng dòng dữ liệu của trang hiện tại để hiển thị thông tin
for i, row in df_page_current.iterrows():
    cols = st.columns([0.6, 1.2, 2, 1.8, 1.8, 1.5, 0.8, 0.8])
    
    stt_thuc_te = start_idx + i + 1
    ma_nv = row.get("Mã nhân viên", "")
    
    # Đổ dữ liệu vào từng vị trí cột tương ứng trong danh sách cols
    cols[0].write(f"{stt_thuc_te}")
    cols[1].write(f"`{ma_nv}`")
    cols[2].write(f"**{row.get('Họ và tên', '---')}**")
    cols[3].write(f"{row.get('Chức danh', row.get('Chức vụ', '---'))}")
    cols[4].write(f"{row.get('Đơn vị cấp 2', row.get('Khoa/Phòng', '---'))}")
    cols[5].write(f"{row.get('Trạng thái hiện tại của nhân viên', row.get('Trạng thái', '---'))}")
    
    # ĐẶT NÚT SỬA VÀO CỘT SỐ 6 (Sửa lỗi gốc .button của bạn)
    if cols[6].button("📝", key=f"btn_edit_{ma_nv}_{stt_thuc_te}", use_container_width=True):
        hien_thi_cua_so_sua(ma_nv)
        
    # ĐẶT NÚT XÓA VÀO CỘT SỐ 7
    if cols[7].button("🗑️", key=f"btn_del_{ma_nv}_{stt_thuc_te}", use_container_width=True):
        st.session_state.df_nhansu = st.session_state.df_nhansu[st.session_state.df_nhansu["Mã nhân viên"] != ma_nv]
        st.success(f"❌ Đã xóa nhân sự có mã {ma_nv} khỏi hệ thống!")
        st.rerun()
