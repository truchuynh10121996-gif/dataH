import streamlit as st
import pandas as pd
from google import genai
from google.genai.errors import APIError

# --- Cấu hình Trang Streamlit ---
st.set_page_config(
    page_title="App Phân Tích Báo Cáo Tài Chính",
    layout="wide"
)

st.title("Ứng dụng Phân Tích Báo Cáo Tài chính 📊")

# Khởi tạo state cho Streamlit:
# 1. Lịch sử tin nhắn
if "messages" not in st.session_state:
    st.session_state.messages = []
# 2. Phiên trò chuyện Gemini
if "chat_session" not in st.session_state:
    st.session_state.chat_session = None

# 3. Dữ liệu ngữ cảnh để AI tham chiếu
if "data_context" not in st.session_state:
    st.session_state.data_context = ""

# --- Hàm tính toán chính (Sử dụng Caching để Tối ưu hiệu suất) ---
@st.cache_data
def process_financial_data(df):
    """Thực hiện các phép tính Tăng trưởng và Tỷ trọng."""
    
    # Đảm bảo các giá trị là số để tính toán
    numeric_cols = ['Năm trước', 'Năm sau']
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    
    # 1. Tính Tốc độ Tăng trưởng
    # Dùng .replace(0, 1e-9) cho Series Pandas để tránh lỗi chia cho 0
    df['Tốc độ tăng trưởng (%)'] = (
        (df['Năm sau'] - df['Năm trước']) / df['Năm trước'].replace(0, 1e-9)
    ) * 100

    # 2. Tính Tỷ trọng theo Tổng Tài sản
    # Lọc chỉ tiêu "TỔNG CỘNG TÀI SẢN"
    tong_tai_san_row = df[df['Chỉ tiêu'].str.contains('TỔNG CỘNG TÀI SẢN', case=False, na=False)]
    
    if tong_tai_san_row.empty:
        # Thay vì raise, ta cảnh báo và trả về df để code vẫn chạy
        st.error("Không tìm thấy chỉ tiêu 'TỔNG CỘNG TÀI SẢN' để tính tỷ trọng. Vui lòng kiểm tra file.")
        df['Tỷ trọng Năm trước (%)'] = 0.0
        df['Tỷ trọng Năm sau (%)'] = 0.0
        return df

    tong_tai_san_N_1 = tong_tai_san_row['Năm trước'].iloc[0]
    tong_tai_san_N = tong_tai_san_row['Năm sau'].iloc[0]

    # Xử lý giá trị 0 thủ công cho mẫu số để tính tỷ trọng
    divisor_N_1 = tong_tai_san_N_1 if tong_tai_san_N_1 != 0 else 1e-9
    divisor_N = tong_tai_san_N if tong_tai_san_N != 0 else 1e-9

    # Tính tỷ trọng với mẫu số đã được xử lý
    df['Tỷ trọng Năm trước (%)'] = (df['Năm trước'] / divisor_N_1) * 100
    df['Tỷ trọng Năm sau (%)'] = (df['Năm sau'] / divisor_N) * 100
    
    return df

# --- Hàm tính Chỉ số Tài chính Cơ bản ---
def calculate_key_ratios(df):
    """Tính các chỉ số tài chính chính và trả về chúng."""
    ratios = {}
    try:
        # Lấy Tài sản ngắn hạn (TSNH)
        tsnh_n = df[df['Chỉ tiêu'].str.contains('TÀI SẢN NGẮN HẠN', case=False, na=False)]['Năm sau'].iloc[0]
        tsnh_n_1 = df[df['Chỉ tiêu'].str.contains('TÀI SẢN NGẮN HẠN', case=False, na=False)]['Năm trước'].iloc[0]

        # Lấy Nợ ngắn hạn (NNH)
        no_ngan_han_N = df[df['Chỉ tiêu'].str.contains('NỢ NGẮN HẠN', case=False, na=False)]['Năm sau'].iloc[0]    
        no_ngan_han_N_1 = df[df['Chỉ tiêu'].str.contains('NỢ NGẮN HẠN', case=False, na=False)]['Năm trước'].iloc[0]

        # Tính toán Chỉ số Thanh toán Hiện hành
        ratios['thanh_toan_hien_hanh_N'] = tsnh_n / no_ngan_han_N if no_ngan_han_N != 0 else float('inf')
        ratios['thanh_toan_hien_hanh_N_1'] = tsnh_n_1 / no_ngan_han_N_1 if no_ngan_han_N_1 != 0 else float('inf')

        ratios['tsnh_growth'] = df[df['Chỉ tiêu'].str.contains('TÀI SẢN NGẮN HẠN', case=False, na=False)]['Tốc độ tăng trưởng (%)'].iloc[0]

    except IndexError:
        st.warning("Thiếu chỉ tiêu 'TÀI SẢN NGẮN HẠN' hoặc 'NỢ NGẮN HẠN' để tính chỉ số Thanh toán Hiện hành.")
        ratios['thanh_toan_hien_hanh_N'] = "N/A"
        ratios['thanh_toan_hien_hanh_N_1'] = "N/A"
        ratios['tsnh_growth'] = "N/A"
    except Exception as e:
        st.error(f"Lỗi khi tính toán chỉ số: {e}")
        ratios['thanh_toan_hien_hanh_N'] = "N/A"
        ratios['thanh_toan_hien_hanh_N_1'] = "N/A"
        ratios['tsnh_growth'] = "N/A"

    return ratios

# --- Chức năng 1: Tải File ---
uploaded_file = st.file_uploader(
    "1. Tải file Excel Báo cáo Tài chính (Chỉ tiêu | Năm trước | Năm sau)",
    type=['xlsx', 'xls']
)

if uploaded_file is not None:
    try:
        # --- Đọc và Tiền xử lý dữ liệu ---
        df_raw = pd.read_excel(uploaded_file)
        df_raw.columns = ['Chỉ tiêu', 'Năm trước', 'Năm sau']
        
        # --- Xử lý dữ liệu và Tính toán tỷ trọng/tăng trưởng ---
        df_processed = process_financial_data(df_raw.copy())

        if df_processed is not None:
            
            # --- Chức năng 2 & 3: Hiển thị Kết quả ---
            st.subheader("2. Tốc độ Tăng trưởng & 3. Tỷ trọng Cơ cấu Tài sản")
            st.dataframe(df_processed.style.format({
                'Năm trước': '{:,.0f}',
                'Năm sau': '{:,.0f}',
                'Tốc độ tăng trưởng (%)': '{:.2f}%',
                'Tỷ trọng Năm trước (%)': '{:.2f}%',
                'Tỷ trọng Năm sau (%)': '{:.2f}%'
            }), use_container_width=True)
            
            # --- Chức năng 4: Tính Chỉ số Tài chính ---
            st.subheader("4. Các Chỉ số Tài chính Cơ bản")
            ratios = calculate_key_ratios(df_processed)
            
            col1, col2 = st.columns(2)
            
            # Hiển thị Chỉ số Thanh toán Hiện hành
            tt_n_1 = ratios['thanh_toan_hien_hanh_N_1']
            tt_n = ratios['thanh_toan_hien_hanh_N']
            
            tt_n_1_display = f"{tt_n_1:.2f} lần" if isinstance(tt_n_1, float) else "N/A"
            tt_n_display = f"{tt_n:.2f} lần" if isinstance(tt_n, float) else "N/A"
            
            delta_value = None
            if isinstance(tt_n, float) and isinstance(tt_n_1, float) and tt_n_1 != 0:
                 delta_value = f"{tt_n - tt_n_1:.2f}"
            
            with col1:
                st.metric(
                    label="Chỉ số Thanh toán Hiện hành (Năm trước)",
                    value=tt_n_1_display
                )
            with col2:
                st.metric(
                    label="Chỉ số Thanh toán Hiện hành (Năm sau)",
                    value=tt_n_display,
                    delta=delta_value
                )
                
            # --- Chuẩn bị Context Dữ liệu cho AI ---
            data_for_ai = pd.DataFrame({
                'Chỉ tiêu': [
                    'Toàn bộ Bảng phân tích (dữ liệu thô)', 
                    'Tăng trưởng Tài sản ngắn hạn (%)', 
                    'Thanh toán hiện hành (Năm trước)', 
                    'Thanh toán hiện hành (Năm sau)'
                ],
                'Giá trị': [
                    df_processed.to_markdown(index=False),
                    f"{ratios['tsnh_growth']:.2f}%" if isinstance(ratios['tsnh_growth'], float) else str(ratios['tsnh_growth']), 
                    tt_n_1_display, 
                    tt_n_display
                ]
            }).to_markdown(index=False)
            
            # Gán Context vào state
            st.session_state.data_context = data_for_ai
            
            # --- Khởi tạo/Cập nhật Chat Session với Context mới ---
            api_key = st.secrets.get("GEMINI_API_KEY") 

            if api_key:
                try:
                    client = genai.Client(api_key=api_key)
                    # Thiết lập System Instruction (Ngữ cảnh) cho AI
                    system_prompt = f"""
                    Bạn là một chuyên gia phân tích tài chính chuyên nghiệp, thân thiện và có kinh nghiệm.
                    Nhiệm vụ của bạn là trả lời các câu hỏi của người dùng về tình hình tài chính của doanh nghiệp dựa trên Bảng phân tích Tăng trưởng và Cơ cấu sau.
                    
                    Dữ liệu phân tích chi tiết:
                    {st.session_state.data_context}
                    
                    Hãy ưu tiên phân tích Tốc độ tăng trưởng, thay đổi Tỷ trọng và các Chỉ số tài chính được tính.
                    """
                    
                    # *********** PHẦN SỬA LỖI: Chuyển system_instruction vào config ***********
                    config = genai.types.GenerateContentConfig(
                        system_instruction=system_prompt
                    )

                    # Khởi tạo hoặc cập nhật Chat Session
                    st.session_state.chat_session = client.chats.create(
                        model='gemini-2.5-flash',
                        config=config # Truyền config vào đây thay vì system_instruction trực tiếp
                    )
                    # *********** PHẦN SỬA LỖI KẾT THÚC ***********

                    # Reset lịch sử tin nhắn
                    st.session_state.messages = [] 
                    st.success("Dữ liệu đã sẵn sàng! **Bạn có thể bắt đầu trò chuyện** với Gemini AI ở khung chat bên dưới.")
                    
                except APIError as e:
                    st.error(f"Lỗi kết nối Gemini API: Vui lòng kiểm tra Khóa API. Chi tiết lỗi: {e}")
                except Exception as e:
                    # Ghi nhận lỗi cụ thể để debug
                    st.error(f"Đã xảy ra lỗi không xác định khi khởi tạo Chat: {type(e).__name__}: {e}")
            else:
                st.error("Lỗi: Không tìm thấy Khóa API. Vui lòng cấu hình Khóa 'GEMINI_API_KEY' trong Streamlit Secrets để sử dụng tính năng Chat.")

    except ValueError as ve:
        st.error(f"Lỗi cấu trúc dữ liệu: {ve}")
    except Exception as e:
        st.error(f"Có lỗi xảy ra khi đọc hoặc xử lý file: {e}. Vui lòng kiểm tra định dạng file.")

else:
    st.info("Vui lòng tải lên file Excel để bắt đầu phân tích và mở khóa khung chat.")


# --- Khung Chat tương tác với Gemini AI ---
st.subheader("6. Khung Chat Phân Tích (Hỏi - Đáp với Gemini)")

# Hiển thị các tin nhắn cũ
for message in st.session_state.messages:
    with st.chat_message(message["role"]):
        st.markdown(message["content"])

# Xử lý input mới từ người dùng
if prompt := st.chat_input("Hỏi Gemini về Báo cáo Tài chính này..."):
    
    if st.session_state.chat_session is None:
        st.warning("Vui lòng tải lên file và đảm bảo Khóa API đã được cấu hình để bắt đầu trò chuyện.")
        # Dừng lại nếu chưa có phiên chat
        st.stop()
        
    # 1. Thêm tin nhắn của người dùng vào lịch sử
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.markdown(prompt)

    # 2. Gọi Gemini API và nhận phản hồi
    with st.chat_message("assistant"):
        with st.spinner("Đang phân tích và trả lời..."):
            try:
                # Gửi prompt tới chat session (sử dụng lịch sử hội thoại)
                response = st.session_state.chat_session.send_message(prompt)
                ai_response = response.text
                
                # Hiển thị phản hồi
                st.markdown(ai_response)
                
            except APIError as e:
                ai_response = f"Lỗi gọi Gemini API trong Chat: Vui lòng kiểm tra Khóa API hoặc giới hạn sử dụng. Chi tiết lỗi: {e}"
                st.error(ai_response)
            except Exception as e:
                ai_response = f"Đã xảy ra lỗi không xác định: {e}"
                st.error(ai_response)

    # 3. Thêm phản hồi của AI vào lịch sử
    st.session_state.messages.append({"role": "assistant", "content": ai_response})
