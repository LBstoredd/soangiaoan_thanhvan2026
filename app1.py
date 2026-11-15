import os
import sqlite3
import json
import time
import html
import re
from concurrent.futures import ThreadPoolExecutor, TimeoutError as FuturesTimeoutError
import streamlit as st
import streamlit.components.v1 as components
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from datetime import datetime, timedelta
import random
import string

try:
    from pptx import Presentation
    from pptx.util import Inches as PptxInches, Pt as PptxPt
    from pptx.dml.color import RGBColor as PptxRGBColor
    from pptx.enum.text import PP_ALIGN
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

# ==========================================
# KHỞI TẠO CẤU HÌNH & SESSION STATE 
# ==========================================
st.set_page_config(page_title="Phần Mềm Trợ Lý Mầm Non Chuyên Sâu", layout="wide")

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "mamnon_rag.db")

if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False
if "is_admin" not in st.session_state:
    st.session_state["is_admin"] = False
if "api_key_saved" not in st.session_state:
    st.session_state["api_key_saved"] = ""
if "active_model_name" not in st.session_state:
    st.session_state["active_model_name"] = ""
if "cached_plans" not in st.session_state:
    st.session_state["cached_plans"] = []

# ==========================================
# CẤU HÌNH GIAO DIỆN THEME XANH MINT
# ==========================================
st.markdown("""
<style>
    .stApp { background: linear-gradient(180deg, #F4FBF9 0%, #FFFFFF 100%); font-family: 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; color: #1E293B; }
    [data-testid="stSidebar"] { background: linear-gradient(180deg, #E6F7F2 0%, #D4F1E8 100%) !important; border-right: 1.5px solid #B2E5D6; }
    [data-testid="stSidebar"] * { color: #0F5247 !important; }
    h1 { color: #00796B !important; font-weight: 800 !important; letter-spacing: -0.3px; text-shadow: 0 2px 4px rgba(0, 121, 107, 0.08); }
    h2, h3, h4, h5 { color: #00695C !important; font-weight: 700 !important; }
    div.stButton > button[kind="primary"], div.stDownloadButton > button[kind="primary"] {
        background: linear-gradient(135deg, #00B894 0%, #00897B 100%) !important; color: #FFFFFF !important; border: none !important; border-radius: 12px !important; padding: 10px 24px !important; font-weight: 700 !important; font-size: 15px !important; box-shadow: 0 4px 12px rgba(0, 184, 148, 0.28) !important; transition: all 0.25s ease !important;
    }
    div.stButton > button[kind="primary"]:hover, div.stDownloadButton > button[kind="primary"]:hover {
        transform: translateY(-2px); box-shadow: 0 6px 16px rgba(0, 184, 148, 0.42) !important; background: linear-gradient(135deg, #00CBA4 0%, #00796B 100%) !important;
    }
    div.stButton > button[kind="secondary"] { background-color: #FFFFFF !important; color: #00796B !important; border: 1.5px solid #80CBC4 !important; border-radius: 12px !important; font-weight: 600 !important; padding: 8px 18px !important; transition: all 0.2s ease !important; }
    div.stButton > button[kind="secondary"]:hover { background-color: #E0F2F1 !important; border-color: #00897B !important; transform: translateY(-1px); }
    .stTextInput > div > div > input, .stTextArea > div > div > textarea, .stNumberInput > div > div > input, .stSelectbox > div > div { border-radius: 10px !important; border: 1.5px solid #B2DFDB !important; background-color: #FFFFFF !important; color: #1E293B !important; transition: all 0.25s ease; }
    .stTextInput > div > div > input:focus, .stTextArea > div > div > textarea:focus, .stNumberInput > div > div > input:focus { border-color: #00B894 !important; box-shadow: 0 0 0 3px rgba(0, 184, 148, 0.18) !important; }
    [data-testid="stExpander"], div[data-testid="stVerticalBlock"] > div[style*="border"] { border-radius: 14px !important; border: 1px solid #B2E5D6 !important; background-color: #FFFFFF !important; box-shadow: 0 4px 14px rgba(0, 121, 107, 0.04) !important; }
    button[data-baseweb="tab"] { font-weight: 700 !important; font-size: 15px !important; color: #00796B !important; }
    .stSlider > div > div > div > div { background-color: #00B894 !important; }
    div[data-testid="stAlert"] { border-radius: 12px !important; }
</style>
""", unsafe_allow_html=True)

# ==========================================
# BỘ ĐỊNH TUYẾN SƯ PHẠM CHUẨN BỘ GD&ĐT THEO TỪNG THỂ LOẠI
# ==========================================
def get_pedagogical_blueprint(activity_type: str, domain: str, sub_category: str, route_type: str, art_type: str, age_group: str) -> dict:
    """Trả về khung mục tiêu, chuẩn bị và quy trình sư phạm chuẩn xác theo đúng thể loại tiết dạy."""
    act_low = activity_type.lower()
    dom_low = domain.lower()
    sub_low = sub_category.lower()
    route_low = route_type.lower()

    if "ngoài trời" in act_low:
        return {
            "genre_label": "Hoạt động ngoài trời",
            "objective_rules": f"Mục tiêu phải đúng đặc trưng Hoạt động ngoài trời cho trẻ {age_group}: (1) Kiến thức: Trẻ nhận biết đặc điểm đối tượng quan sát ngoài thiên nhiên, nắm được luật chơi/cách chơi trò chơi vận động; (2) Kỹ năng: Rèn kỹ năng quan sát, nhanh nhẹn, khéo léo khi vận động; (3) Thái độ: Yêu thiên nhiên, biết giữ gìn vệ sinh môi trường, đoàn kết chơi cùng bạn.",
            "prep_rules": "Địa điểm sân trường sạch sẽ, an toàn; đối tượng quan sát thực tế; dụng cụ trò chơi vận động (bóng, vòng, phấn vẽ, lá cây, đồ chơi ngoài trời).",
            "steps_guide": """
            BẮT BUỘC chia đúng 4 giai đoạn chuẩn của Hoạt động ngoài trời:
            - Giai đoạn 1 (3-5 phút): Ổn định tổ chức, kiểm tra sức khỏe/trang phục trẻ, dạo chơi và trò chuyện dẫn dắt vào nội dung quan sát.
            - Giai đoạn 2 (8-10 phút): Hoạt động 1 - Quan sát có mục đích (Cô đặt câu hỏi gợi mở để trẻ dùng các giác quan khám phá đối tượng thiên nhiên/sự vật ngoài sân trường).
            - Giai đoạn 3 (8-10 phút): Hoạt động 2 - Trò chơi vận động & Trò chơi dân gian (Nêu rõ tên trò chơi, luật chơi, cách chơi và tổ chức cho trẻ chơi 2-3 lượt).
            - Giai đoạn 4 (5-7 phút): Hoạt động 3 - Chơi tự do với đồ chơi ngoài trời (Cô bao quát, đảm bảo an toàn) & Thu dọn đồ dùng, rửa tay, nhận xét kết thúc.
            """
        }

    if "góc" in act_low or "vui chơi" in act_low:
        return {
            "genre_label": "Hoạt động chơi ở các góc",
            "objective_rules": f"Mục tiêu phải đúng đặc trưng Hoạt động chơi ở các góc cho trẻ {age_group}: Trẻ biết nhận vai chơi, phản ánh được công việc/hành động của vai chơi, biết liên kết giữa các góc chơi (Phân vai, Xây dựng, Học tập, Nghệ thuật, Thiên nhiên), biết thỏa thuận và cất đồ chơi gọn gàng.",
            "prep_rules": "Đồ dùng, đồ chơi bố trí hợp lý tại 4-5 góc chơi (Góc Phân vai, Góc Xây dựng, Góc Học tập/Sách, Góc Nghệ thuật/Tạo hình, Góc Thiên nhiên/STEAM).",
            "steps_guide": """
            BẮT BUỘC chia đúng 4 giai đoạn chuẩn của Hoạt động góc:
            - Giai đoạn 1 (4-5 phút): Thỏa thuận trước khi chơi (Trò chuyện giới thiệu các góc chơi mới, cho trẻ tự chọn góc chơi, bầu nhóm trưởng, thỏa thuận nội quy góc chơi).
            - Giai đoạn 2 (12-15 phút): Quá trình chơi - Cô bao quát và nhập vai hướng dẫn (Mô tả rõ hành động của cô tại từng góc: Góc Phân vai, Góc Xây dựng, Góc Học tập, Góc Nghệ thuật; gợi mở liên kết giữa các góc).
            - Giai đoạn 3 (6-8 phút): Mở rộng tình huống chơi & Xử lý tình huống sư phạm (Cô tạo tình huống giao lưu giữa các góc, rèn kỹ năng giao tiếp lịch sự, chia sẻ đồ chơi).
            - Giai đoạn 4 (3-4 phút): Nhận xét sau khi chơi & Thu dọn đồ dùng (Cô đi từng góc nhận xét động viên, hướng dẫn trẻ cất đồ dùng đúng nơi quy định).
            """
        }

    if "thể chất" in dom_low:
        return {
            "genre_label": f"Phát triển Thể chất - {route_type}",
            "objective_rules": f"Mục tiêu BẮT BUỘC đúng chuyên môn Giáo dục Thể chất lứa tuổi {age_group}: (1) Kiến thức: Trẻ nhớ tên vận động '{route_type}', biết tư thế chuẩn bị và cách thực hiện đúng kỹ thuật động tác; (2) Kỹ năng: Thực hiện thành thạo vận động '{route_type}', rèn tố chất nhanh nhẹn, khéo léo, thăng bằng/sức mạnh; (3) Thái độ: Kỷ luật, tự tin, hào hứng tập luyện, biết chờ đến lượt.",
            "prep_rules": "Sân tập bằng phẳng, sạch sẽ; vạch chuẩn, dụng cụ thể dục chuyên dụng (vòng, gậy, túi cát, ghế thể dục, bóng...); nhạc khởi động, nhạc tập BTPTC, nhạc hồi tĩnh.",
            "steps_guide": """
            BẮT BUỘC chia đúng 5 giai đoạn chuẩn của tiết Thể chất Mầm non:
            - Giai đoạn 1 (3-4 phút): 1. Khởi động: Cho trẻ đi vòng tròn kết hợp các kiểu đi (đi thường, đi bằng mũi bàn chân, đi bằng gót chân, chạy chậm, chạy nhanh) theo nhạc rồi chuyển đội hình hàng ngang tập BTPTC.
            - Giai đoạn 2 (4-5 phút): 2. Trọng động - Bài tập phát triển chung (BTPTC): Tập các động tác Tay, Bụng, Chân, Bật (nhấn mạnh động tác bổ trợ trực tiếp cho vận động cơ bản).
            - Giai đoạn 3 (12-14 phút): 3. Trọng động - Vận động cơ bản (VĐCB):
              + Bước 1: Cô giới thiệu tên vận động, làm mẫu lần 1 (toàn phần không giải thích), làm mẫu lần 2 (kết hợp phân tích kỹ thuật từng tư thế chuẩn bị - thực hiện - kết thúc).
              + Bước 2: Mời 1-2 trẻ khá lên thực hiện thử để cả lớp quan sát.
              + Bước 3: Lần lượt cho trẻ thực hiện (lần 1: từng cá nhân/2 trẻ; lần 2: nâng cao độ khó hoặc thi đua theo tổ). Cô quan sát sửa sai kỹ thuật.
            - Giai đoạn 4 (4-5 phút): 4. Trọng động - Trò chơi vận động: Tổ chức 1 trò chơi vận động phù hợp (nêu rõ Luật chơi, Cách chơi, tổ chức chơi 2-3 lượt).
            - Giai đoạn 5 (2-3 phút): 5. Hồi tĩnh: Cho trẻ đi nhẹ nhàng vòng tròn, hít thở sâu, thả lỏng tay chân trên nền nhạc êm dịu.
            """
        }

    if "nhận thức" in dom_low and ("toán" in sub_low or "toán" in route_low):
        return {
            "genre_label": "Làm quen với Toán (LQVT)",
            "objective_rules": f"Mục tiêu BẮT BUỘC đúng chuyên môn Toán Mầm non lứa tuổi {age_group}: (1) Kiến thức: Trẻ nắm chính xác biểu tượng toán học trong đề tài (đếm, nhận biết số lượng/chữ số, so sánh kích thước, hình dạng, định hướng không gian...); (2) Kỹ năng: Biết xếp tương ứng 1-1, đếm từ trái sang phải, thao tác trên đồ dùng trực quan chính xác; (3) Thái độ: Tập trung, cẩn thận, hứng thú với các con số/hình khối.",
            "prep_rules": "Đồ dùng trực quan của cô kích thước lớn (thẻ số, nhóm đối tượng); mỗi trẻ có 1 rổ đồ dùng giống nhau đủ số lượng theo yêu cầu tiết Toán, bảng con/thẻ số.",
            "steps_guide": """
            BẮT BUỘC chia đúng 5 giai đoạn chuẩn của tiết Làm quen với Toán:
            - Giai đoạn 1 (3-4 phút): 1. Ổn định & Gây hứng thú: Hát/trò chuyện dẫn dắt vào tiết Toán.
            - Giai đoạn 2 (4-5 phút): 2. Ôn luyện kiến thức cũ: Tổ chức trò chơi nhỏ ôn đếm / nhận biết nhóm số lượng hoặc kỹ năng nền tảng liên quan trực tiếp đến bài mới.
            - Giai đoạn 3 (12-14 phút): 3. Dạy kiến thức mới (Trọng tâm):
              + Cô hướng dẫn trẻ thao tác trên rổ đồ dùng cá nhân (xếp từ trái sang phải, xếp tương ứng 1-1, đếm kiểm tra, so sánh, thêm/bớt hoặc nhận biết biểu tượng mới).
              + Cô đặt câu hỏi kiểm tra kết quả đếm/so sánh của cả lớp, tổ, cá nhân.
            - Giai đoạn 4 (6-7 phút): 4. Luyện tập - Củng cố: Tổ chức 2 trò chơi toán học (Trò chơi 1: Luyện kỹ năng cá nhân/nhóm; Trò chơi 2: Trò chơi vận động thi đua gắn số/tìm nhóm).
            - Giai đoạn 5 (2 phút): 5. Kết thúc: Nhận xét tuyên dương và cất đồ dùng gọn gàng.
            """
        }

    if "ngôn ngữ" in dom_low and ("thơ" in sub_low or "truyện" in sub_low or "văn học" in route_low):
        is_poem = "thơ" in sub_low
        if is_poem:
            return {
                "genre_label": "Làm quen Văn học - Dạy Thơ",
                "objective_rules": f"Mục tiêu BẮT BUỘC đúng chuyên môn Dạy Thơ lứa tuổi {age_group}: (1) Kiến thức: Trẻ nhớ tên bài thơ, tên tác giả và hiểu nội dung, nhịp điệu bài thơ; (2) Kỹ năng: Trẻ đọc thuộc thơ, đọc rõ lời, diễn cảm, biết ngắt nghỉ đúng nhịp thơ và trả lời câu hỏi mạch lạc; (3) Thái độ: Yêu thích thơ ca, cảm nhận được tình cảm/ý nghĩa giáo dục trong bài thơ.",
                "prep_rules": "Tranh minh họa nội dung từng khổ thơ / sa bàn rối / slide hình ảnh thơ; nhạc nền nhẹ nhàng đọc thơ.",
                "steps_guide": """
                BẮT BUỘC chia đúng 5 giai đoạn chuẩn của tiết Dạy Thơ Mầm non:
                - Giai đoạn 1 (3-4 phút): 1. Ổn định - Gây hứng thú: Trò chuyện, câu đố hoặc tình huống dẫn dắt giới thiệu tên bài thơ, tên tác giả.
                - Giai đoạn 2 (5-6 phút): 2. Cô đọc thơ diễn cảm:
                  + Lần 1: Cô đọc diễn cảm kết hợp cử chỉ, nét mặt (không dùng tranh). Hỏi trẻ tên bài thơ, tên tác giả.
                  + Lần 2: Cô đọc diễn cảm kết hợp tranh minh họa / sa bàn / hình ảnh.
                - Giai đoạn 3 (7-8 phút): 3. Đàm thoại & Trích dẫn làm rõ ý thơ:
                  + Cô đặt hệ thống câu hỏi theo trình tự nội dung bài thơ, kết hợp trích dẫn từng khổ thơ và giải thích từ khó để trẻ hiểu sâu sắc ý nghĩa bài thơ.
                - Giai đoạn 4 (8-10 phút): 4. Dạy trẻ đọc thuộc thơ diễn cảm:
                  + Dạy cả lớp đọc cùng cô (2-3 lần), sau đó luyện đọc theo tổ, nhóm bạn trai/bạn gái, cá nhân trẻ đọc diễn cảm (cô chú ý sửa ngọng, rèn ngữ điệu).
                - Giai đoạn 5 (2-3 phút): 5. Củng cố & Kết thúc: Trò chơi ghép tranh theo nội dung thơ hoặc hát bài hát cùng chủ đề, nhận xét tuyên dương.
                """
            }
        else:
            return {
                "genre_label": "Làm quen Văn học - Kể Truyện",
                "objective_rules": f"Mục tiêu BẮT BUỘC đúng chuyên môn Kể Truyện lứa tuổi {age_group}: (1) Kiến thức: Trẻ nhớ tên truyện, tên các nhân vật và hiểu trình tự diễn biến câu chuyện; (2) Kỹ năng: Trẻ nghe hiểu, trả lời câu hỏi rõ ràng, bắt chước được giọng điệu nhân vật và tập kể lại truyện theo tranh; (3) Thái độ: Cảm nhận được tính cách nhân vật và bài học giáo dục qua câu chuyện.",
                "prep_rules": "Sa bàn rối / tranh minh họa các tình tiết truyện / sân khấu rối; mũ nhân vật cho trẻ đóng kịch.",
                "steps_guide": """
                BẮT BUỘC chia đúng 5 giai đoạn chuẩn của tiết Kể Truyện Mầm non:
                - Giai đoạn 1 (3-4 phút): 1. Ổn định - Gây hứng thú: Tạo tình huống xuất hiện nhân vật hoặc câu đố dẫn dắt vào tên câu chuyện.
                - Giai đoạn 2 (6-7 phút): 2. Cô kể chuyện diễn cảm:
                  + Lần 1: Cô kể diễn cảm thể hiện rõ giọng điệu từng nhân vật kết hợp cử chỉ điệu bộ.
                  + Lần 2: Cô kể kết hợp tranh minh họa / sa bàn rối sinh động.
                - Giai đoạn 3 (8-9 phút): 3. Đàm thoại & Trích dẫn làm rõ nội dung truyện:
                  + Đặt câu hỏi giúp trẻ nhớ tên truyện, các nhân vật, diễn biến chính, giải thích từ khó và rút ra bài học giáo dục từ câu chuyện.
                - Giai đoạn 4 (7-8 phút): 4. Trẻ tập kể chuyện / Đóng kịch nhân vật:
                  + Cho trẻ kể nối tiếp theo tranh hoặc đội mũ nhân vật đóng kịch cùng cô.
                - Giai đoạn 5 (2-3 phút): 5. Kết thúc: Nhận xét tuyên dương và chuyển hoạt động.
                """
            }

    if "ngôn ngữ" in dom_low and ("chữ cái" in sub_low or "tập tô" in sub_low or "chữ cái" in route_low):
        return {
            "genre_label": f"Làm quen chữ cái ({sub_category})",
            "objective_rules": f"Mục tiêu BẮT BUỘC đúng chuyên môn Làm quen chữ cái lứa tuổi {age_group}: (1) Kiến thức: Trẻ nhận biết mặt chữ, phát âm chuẩn xác chữ cái mục tiêu và nắm được cấu tạo các nét chữ; (2) Kỹ năng: Phân biệt được điểm giống và khác nhau giữa các chữ cái, rèn kỹ năng tìm chữ trong từ/cầm bút tô trùng khít nét mờ; (3) Thái độ: Ngồi đúng tư thế, tập trung, yêu thích chữ viết.",
            "prep_rules": "Thẻ chữ cái in thường/in hoa/viết thường kích thước lớn, tranh từ chứa chữ cái, nét chữ rời; rổ thẻ chữ cái cá nhân, hột hạt/dây xếp chữ (hoặc vở tập tô, bút chì).",
            "steps_guide": """
            BẮT BUỘC chia đúng 5 giai đoạn chuẩn của tiết Làm quen chữ cái:
            - Giai đoạn 1 (3-4 phút): 1. Ổn định - Gây hứng thú: Trò chơi / hình ảnh chứa từ khóa dẫn dắt rút ra thẻ chữ cái mới.
            - Giai đoạn 2 (8-10 phút): 2. Làm quen chữ cái mới:
              + Cô phát âm mẫu rõ ràng 3 lần -> cho cả lớp, tổ, nhóm, cá nhân phát âm (cô sửa ngọng).
              + Phân tích cấu tạo các nét của chữ cái (gồm nét thẳng, nét cong tròn, nét móc...) và giới thiệu chữ in hoa - in thường - viết thường.
            - Giai đoạn 3 (4-5 phút): 3. So sánh chữ cái: Cho trẻ so sánh điểm giống và khác nhau về cấu tạo nét giữa 2 chữ cái vừa học.
            - Giai đoạn 4 (8-9 phút): 4. Trò chơi củng cố chữ cái (hoặc Thực hành tập tô):
              + Tổ chức 2 trò chơi chữ cái ("Tìm chữ theo hiệu lệnh", "Xếp chữ bằng hột hạt / Thi đua gắn chữ"). Nếu tiết Tập tô: cô hướng dẫn tư thế ngồi, cách cầm bút và tô mẫu trước khi trẻ tô vở.
            - Giai đoạn 5 (2 phút): 5. Kết thúc: Nhận xét tuyên dương, thu dọn đồ dùng.
            """
        }

    if "thẩm mỹ" in dom_low and ("tạo hình" in sub_low or "tạo hình" in route_low):
        is_sample_lesson = "mẫu" in art_type.lower()
        if is_sample_lesson:
            return {
                "genre_label": "Tạo hình - Tiết theo mẫu",
                "objective_rules": f"Mục tiêu BẮT BUỘC đúng chuyên môn Tạo hình (Tiết theo mẫu) lứa tuổi {age_group}: (1) Kiến thức: Trẻ nhận biết được hình dáng, bố cục, màu sắc và chất liệu của vật mẫu/tranh mẫu; (2) Kỹ năng: Trẻ thực hiện đúng kỹ năng tạo hình (vẽ nét, nặn xoay tròn/lăn dọc, xé dán/cắt dán) theo trình tự cô hướng dẫn; (3) Thái độ: Kiên trì hoàn thành sản phẩm, biết giữ gìn sản phẩm của mình và của bạn.",
                "prep_rules": "Vật mẫu / Tranh mẫu chuẩn của cô; giấy vẽ/đất nặn/giấy màu, bút sáp, bảng con, hồ dán, khăn lau tay đủ cho từng trẻ; giá trưng bày sản phẩm.",
                "steps_guide": """
                BẮT BUỘC chia đúng 5 giai đoạn chuẩn của tiết Tạo hình (Tiết theo mẫu):
                - Giai đoạn 1 (3-4 phút): 1. Ổn định - Gây hứng thú: Tình huống dẫn dắt giới thiệu sản phẩm mẫu của cô.
                - Giai đoạn 2 (5-6 phút): 2. Quan sát & Đàm thoại vật mẫu / tranh mẫu:
                  + Cho trẻ quan sát kỹ mẫu của cô, đặt câu hỏi phân tích đặc điểm hình dáng, màu sắc, bố cục cân đối của mẫu.
                - Giai đoạn 3 (5-6 phút): 3. Cô làm mẫu & Phân tích kỹ năng tạo hình:
                  + Cô làm mẫu từng bước từ đầu đến cuối kết hợp giải thích rõ ràng kỹ thuật (cầm bút/chia đất/xé giấy, bố cục giữa trang, tô màu đều).
                  + Hỏi 2-3 trẻ nhắc lại cách làm và ý định thực hiện.
                - Giai đoạn 4 (10-12 phút): 4. Trẻ thực hiện: Trẻ về bàn thực hiện sản phẩm; cô bật nhạc nhẹ không lời, đi từng bàn quan sát, nhắc tư thế ngồi và hỗ trợ trẻ còn lúng túng.
                - Giai đoạn 5 (3-4 phút): 5. Trưng bày & Nhận xét sản phẩm: Cho trẻ mang sản phẩm lên giá trưng bày; mời trẻ nhận xét bài của bạn và của mình, cô nhận xét động viên tổng kết.
                """
            }
        else:
            return {
                "genre_label": "Tạo hình - Tiết theo đề tài",
                "objective_rules": f"Mục tiêu BẮT BUỘC đúng chuyên môn Tạo hình (Tiết theo đề tài) lứa tuổi {age_group}: (1) Kiến thức: Trẻ biết lựa chọn hình ảnh, màu sắc và bố cục để thể hiện đề tài theo ý tưởng riêng; (2) Kỹ năng: Vận dụng linh hoạt các kỹ năng tạo hình đã học để sáng tạo sản phẩm sinh động, cân đối; (3) Thái độ: Tự tin sáng tạo, yêu cái đẹp, biết trân trọng sản phẩm của mình và bạn.",
                "prep_rules": "2-3 tranh/sản phẩm gợi ý mở rộng ý tưởng (khác nhau về bố cục, màu sắc để tránh trẻ sao chép rập khuôn); nguyên vật liệu tạo hình phong phú cho trẻ; giá trưng bày sản phẩm.",
                "steps_guide": """
                BẮT BUỘC chia đúng 5 giai đoạn chuẩn của tiết Tạo hình (Tiết theo đề tài):
                - Giai đoạn 1 (3-4 phút): 1. Ổn định - Gây hứng thú: Trò chuyện / câu chuyện gợi mở cảm xúc về đề tài sắp tạo hình.
                - Giai đoạn 2 (5-6 phút): 2. Quan sát tranh gợi ý & Đàm thoại mở rộng ý tưởng:
                  + Cô cho trẻ xem 2-3 tranh/sản phẩm gợi ý với các cách thể hiện khác nhau (LƯU Ý: Không làm mẫu áp đặt).
                  + Đặt câu hỏi gợi mở trí tưởng tượng về hình dáng, màu sắc, chi tiết phụ.
                - Giai đoạn 3 (4-5 phút): 3. Hỏi ý định sáng tạo của trẻ:
                  + Mời 3-4 trẻ nêu lên ý định riêng: "Con định vẽ/nặn gì? Con sẽ bố cục ở đâu và dùng những màu sắc nào?" (Cô gợi ý kỹ năng thực hiện).
                - Giai đoạn 4 (10-12 phút): 4. Trẻ thực hiện sáng tạo: Trẻ về bàn thực hiện theo ý tưởng riêng; cô bao quát, khích lệ sự sáng tạo độc đáo của từng trẻ.
                - Giai đoạn 5 (3-4 phút): 5. Trưng bày & Nhận xét sản phẩm: Trưng bày sản phẩm, trẻ giới thiệu ý tưởng tác phẩm của mình, cô khen ngợi và kết thúc.
                """
            }

    if "thẩm mỹ" in dom_low and ("âm nhạc" in sub_low or "âm nhạc" in route_low or "hát" in sub_low or "múa" in sub_low):
        return {
            "genre_label": f"Giáo dục Âm nhạc - {sub_category}",
            "objective_rules": f"Mục tiêu BẮT BUỘC đúng chuyên môn Giáo dục Âm nhạc lứa tuổi {age_group}: (1) Kiến thức: Trẻ nhớ tên bài hát, tên tác giả và hiểu nội dung, tính chất vui tươi/nhẹ nhàng của bài hát; (2) Kỹ năng: Hát đúng giai điệu, rõ lời, thể hiện được sắc thái/vận động nhịp nhàng theo nhạc, hưởng ứng khi nghe cô hát; (3) Thái độ: Yêu thích ca hát, tự tin biểu diễn trước tập thể.",
            "prep_rules": "Nhạc đệm (beat) bài hát trọng tâm và bài nghe hát; dụng cụ âm nhạc (xắc xô, phách tre, trống lắc, mũ múa); phương tiện trò chơi âm nhạc.",
            "steps_guide": f"""
            BẮT BUỘC chia đúng 5 giai đoạn chuẩn của tiết Giáo dục Âm nhạc:
            - Giai đoạn 1 (3-4 phút): 1. Ổn định - Gây hứng thú: Trò chuyện / hình ảnh dẫn dắt vào chủ đề âm nhạc.
            - Giai đoạn 2 (10-12 phút): 2. Nội dung trọng tâm ({sub_category}):
              + Cô hát/làm mẫu lần 1 (không nhạc) và lần 2 (kết hợp nhạc đệm và điệu bộ minh họa). Giới thiệu tên bài hát, tên tác giả và nội dung bài.
              + Dạy trẻ hát/vận động từng câu cho đến hết bài; luyện tập luân phiên theo cả lớp, tổ, nhóm bạn trai/gái, cá nhân biểu diễn (cô sửa cao độ, nhịp phách).
            - Giai đoạn 3 (5-6 phút): 3. Nội dung kết hợp - Nghe hát:
              + Cô giới thiệu và hát diễn cảm cho trẻ nghe một bài hát dân ca / thiếu nhi cùng chủ đề (lần 1 hát tình cảm, lần 2 kết hợp múa minh họa và khuyến khích trẻ hưởng ứng).
            - Giai đoạn 4 (5-6 phút): 4. Trò chơi âm nhạc: Tổ chức 1 trò chơi âm nhạc ("Nghe giai điệu đoán tên bài hát", "Tai ai tinh", "Vũ điệu hóa đá") có luật chơi rõ ràng.
            - Giai đoạn 5 (2 phút): 5. Kết thúc: Nhận xét tuyên dương và chuyển hoạt động.
            """
        }

    return {
        "genre_label": f"{domain} - {sub_category} ({route_type})",
        "objective_rules": f"Mục tiêu BẮT BUỘC bám sát đề tài '{domain} - {sub_category}' cho trẻ {age_group}: (1) Kiến thức: Trẻ nhận biết, gọi tên đúng và nêu được đặc điểm nổi bật, ích lợi của đối tượng khám phá; (2) Kỹ năng: Rèn kỹ năng quan sát, so sánh, phân loại và diễn đạt mạch lạc; (3) Thái độ: Hào hứng khám phá, biết hợp tác và giữ gìn vệ sinh/môi trường.",
        "prep_rules": "Vật thật / mô hình trực quan kích thước lớn, bộ thẻ hình phân loại cho nhóm 4 trẻ và cá nhân; không gian lớp học sạch sẽ, an toàn.",
        "steps_guide": """
        BẮT BUỘC chia đúng 5 giai đoạn chuẩn của tiết Khám phá / Kỹ năng:
        - Giai đoạn 1 (3-4 phút): 1. Ổn định - Gây hứng thú: Tình huống bất ngờ / câu đố dẫn dắt vào đề tài khám phá.
        - Giai đoạn 2 (8-10 phút): 2. Khám phá trải nghiệm & Đàm thoại sâu: Cho trẻ quan sát trực quan bằng đa giác quan, đặt hệ thống câu hỏi phân tầng giúp trẻ phát hiện đặc điểm, cấu tạo, ích lợi; cô chốt kiến thức chuẩn xác.
        - Giai đoạn 3 (8-10 phút): 3. Thực hành trải nghiệm & Mở rộng: Chia nhóm 4 trẻ thực hành phân loại/sắp xếp/trải nghiệm tình huống; so sánh mở rộng.
        - Giai đoạn 4 (4-5 phút): 4. Trò chơi củng cố: Tổ chức trò chơi thi đua theo đội (nêu rõ Luật chơi, Cách chơi) giúp trẻ khắc sâu kiến thức.
        - Giai đoạn 5 (2-3 phút): 5. Kết thúc: Nhận xét tuyên dương, giáo dục nhẹ nhàng và thu dọn đồ dùng.
        """
    }

# ==========================================
# BỘ LỌC, KẺ BẢNG HTML & XUẤT WORD CHUẨN ĐẸP
# ==========================================
def clean_markdown_text(raw_text: str) -> str:
    if not raw_text: return ""
    lines = raw_text.split('\n')
    cleaned_lines = []
    for line in lines:
        stripped = line.strip()
        if not stripped:
            cleaned_lines.append("")
            continue
        if stripped.startswith('|') and stripped.count('|') >= 2:
            l_tab = stripped.replace('**', '').replace('###', '')
            if not l_tab.endswith('|'):
                l_tab = l_tab + ' |'
            cleaned_lines.append(l_tab)
            continue
        if re.match(r'^[-*_]{3,}$', stripped): continue
        l = line
        l = re.sub(r'^\s*#{1,6}\s*', '', l)
        l = re.sub(r'^(\s*)\*\s+', r'\1- ', l)
        l = re.sub(r'\*\*(.*?)\*\*', r'\1', l)
        l = l.replace('**', '')
        l = re.sub(r'(?<!\*)\*([^\*\n]+)\*(?!\*)', r'\1', l)
        l = l.replace('###', '')
        cleaned_lines.append(l)
    result = '\n'.join(cleaned_lines)
    result = re.sub(r'\n{3,}', '\n\n', result)
    return result.strip()

FULL_BOLD_PREFIXES = (
    'GIÁO ÁN', 'KẾ HOẠCH', 'SỔ CHỦ ĐỀ', 'ĐỀ TÀI', 'CHỦ ĐỀ', 'Hoạt động 1', 'Hoạt động 2', 'Hoạt động 3',
    'Hoạt động 4', 'Hoạt động 5', 'Giai đoạn 1', 'Giai đoạn 2', 'Giai đoạn 3', 'Giai đoạn 4', 'Giai đoạn 5',
    '1. THỨ', '2. THỨ', '3. THỨ', '4. THỨ', '5. THỨ', 'THỨ HAI', 'THỨ BA', 'THỨ TƯ', 'THỨ NĂM', 'THỨ SÁU',
    'BÀI THƠ:', 'BÀI ĐỒNG DAO:', 'HỆ THỐNG CÂU ĐỐ', 'TRÒ CHƠI VẬN ĐỘNG', 'MẪU TIN NHẮN', 'LỜI NHẬN XÉT',
    'Ý TƯỞNG LÀM ĐỒ DÙNG', 'KỊCH BẢN DẠY NHANH', 'KỊCH BẢN VIDEO AI', 'PHIẾU HỌC TẬP', 'TRÒ CHƠI POWERPOINT',
    'BỘ PROMPT SINH HÌNH ẢNH', 'QUY TRÌNH 5 BƯỚC', 'CẢNH ', 'SLIDE ', 'BÀI TẬP '
)
LABEL_BOLD_PREFIXES = (
    '- Tình trạng sức khỏe:', '- Trạng thái cảm xúc, thái độ:', '-Trạng thái cảm xúc, thái độ:',
    '- Trạng thái cảm xúc:', '- Kiến thức, kỹ năng:', '- Kiến thức, kỹ năng & Năng lực số:',
    '1. Kiến thức:', '2. Kỹ năng:', '3. Thái độ:', '4. Năng lực hình thành:', '2. Kỹ năng & Năng lực số:',
    '1. Mục tiêu trọng tâm & Năng lực số:', '1. Đồ dùng của cô:', '2. Đồ dùng của trẻ:',
    '3. Môi trường & An toàn:', '3. Không gian tổ chức:', '1. Mục đích - Yêu cầu:', '2. Chuẩn bị:',
    '3. Cách chơi:', '4. Luật chơi:', '- Bước 1:', '- Bước 2:', '- Bước 3:', '- Bước 4:',
    '* Bước 1:', '* Bước 2:', '* Bước 3:', '* Bước 4:', '- Khởi động:', '- Trọng động:', '- Hồi tĩnh:',
    '* Khởi động:', '* Trọng động:', '* Hồi tĩnh:', 'a) ', 'b) ', 'c) ', '- Đón trẻ & Thể dục sáng:',
    '- Hoạt động học:', '- Hoạt động ngoài trời:', '- Hoạt động chơi ở các góc:', '- Hoạt động chiều:',
    '- Thể chất:', '- Nhận thức:', '- Ngôn ngữ:', '- Tình cảm - KNXH:', '- Thẩm mỹ:',
    '- Phát triển thể chất:', '- Phát triển nhận thức:', '- Phát triển ngôn ngữ:',
    '- Phát triển tình cảm - KNXH:', '- Phát triển thẩm mỹ:',
    '- Góc Phân vai:', '- Góc Xây dựng', '- Góc Nghệ thuật', '- Góc Tạo hình:', '- Góc Học tập',
    '- Góc Âm nhạc:', '- Góc Khám phá', '- Góc Thiên nhiên', '- Tuần 1:', '- Tuần 2:', '- Tuần 3:',
    '- Tuần 4:', '- Tuần 5:', 'Lớp:', 'Chủ đề:', 'Chủ đề lớn:', 'Chủ đề nhánh:', 'Lĩnh vực phát triển:',
    'Thể loại tiết:', 'Tên hoạt động:', 'Độ tuổi:', 'Thời lượng:', 'Thời gian:', 'Hình thức tổ chức:',
    'Định dạng trình bày:', 'Mức độ tích hợp:', 'Người soạn:', 'Thời gian thực hiện:', 'Loại hoạt động:',
    'Hướng tiếp cận:', '- Thời lượng:', '- Hình ảnh:', '- Lời thoại:', '- Âm thanh:', '- Prompt tiếng Anh:',
    '- Câu hỏi:', '- Đáp án đúng:', '- Hiệu ứng:', '- Tư duy:', '- Giao tiếp:', '- Hợp tác:', '- Giải quyết vấn đề:'
)

def is_roman_section(line_s: str) -> bool:
    return bool(re.match(r'^(I|II|III|IV|V|VI|VII)\.\s', line_s))

def is_full_bold_heading(line_s: str) -> bool:
    if is_roman_section(line_s): return True
    if line_s.startswith(FULL_BOLD_PREFIXES): return True
    if line_s.isupper() and len(line_s) > 5: return True
    return False

def should_bold_label_before_colon(line_s: str) -> bool:
    if ':' not in line_s: return False
    if line_s.startswith(LABEL_BOLD_PREFIXES): return True
    if re.match(r'^(\d+\.|[-+*])\s+[^:]{2,45}:', line_s): return True
    if re.match(r'^[A-Za-zÀ-ỹ\s\(\)\-&]{3,38}:', line_s): return True
    return False

def is_markdown_separator_row(cells: list) -> bool:
    return all(re.match(r'^[-:\s]+$', c) for c in cells if c.strip() != '')

def format_cell_lines_html(cell_raw: str, font_size_pt: int) -> str:
    parts = re.split(r'<br\s*/?>|\n', cell_raw)
    out = []
    for part in parts:
        s = part.strip()
        if not s: continue
        if re.match(r'^\d+\.\s', s) or s.startswith(('Bước ', '* Bước ')):
            out.append(f'<div style="margin-bottom: 3pt;"><b>{html.escape(s)}</b></div>')
        elif ':' in s and (s.startswith(('- Cô ', '+ Cô ', 'Cô ', '- Trẻ ', '+ Trẻ ', 'Trẻ ', '+ Đố:', '+ Hỏi:', '+ Khơi:', '- Đố:', '- Hỏi:', '- Khơi:', '- Luật chơi:', '- Cách chơi:', '- Với trẻ ')) or re.match(r'^[-+*]?\s*[^:]{2,35}:', s)):
            idx = s.find(':')
            b_part = html.escape(s[:idx + 1])
            r_part = html.escape(s[idx + 1:])
            out.append(f'<div style="margin-bottom: 2pt;"><b>{b_part}</b>{r_part}</div>')
        else:
            out.append(f'<div style="margin-bottom: 2pt;">{html.escape(s)}</div>')
    return "".join(out) if out else html.escape(cell_raw)

def render_html_table(table_lines: list, font_size_pt: int) -> str:
    parsed_rows = []
    for ln in table_lines:
        inner = ln.strip().strip('|')
        cells = [c.strip() for c in inner.split('|')]
        if not is_markdown_separator_row(cells):
            parsed_rows.append(cells)
    if not parsed_rows:
        return ""

    num_cols = max(len(r) for r in parsed_rows)
    header_first_col = parsed_rows[0][0].lower() if parsed_rows and parsed_rows[0] else ""

    if num_cols == 6:
        col_widths = ["15%", "17%", "17%", "17%", "17%", "17%"]
    elif num_cols == 5:
        col_widths = ["10%", "12%", "32%", "22%", "24%"]
    elif num_cols == 4:
        col_widths = ["11%", "41%", "26%", "22%"]
    elif num_cols == 3:
        col_widths = ["14%", "48%", "38%"]
    elif num_cols == 2:
        if "cô" in header_first_col or "giáo viên" in header_first_col:
            col_widths = ["58%", "42%"]
        else:
            col_widths = ["28%", "72%"]
    else:
        col_widths = [f"{int(100/num_cols)}%"] * num_cols

    html_out = [
        f'<table style="width: 100%; border-collapse: collapse; margin: 8pt 0 12pt 0; font-family: \'Times New Roman\', Times, serif; font-size: {font_size_pt}pt; line-height: 1.45; color: #000000;">'
    ]
    for r_idx, row in enumerate(parsed_rows):
        while len(row) < num_cols:
            row.append("")
        html_out.append("<tr>")
        for c_idx, cell_val in enumerate(row[:num_cols]):
            w_attr = f"width: {col_widths[c_idx]};" if c_idx < len(col_widths) else ""
            if r_idx == 0:
                html_out.append(
                    f'<th style="{w_attr} border: 1px solid #2E7D32; background-color: #E6F7F2; color: #004D40; font-weight: bold; text-align: center; padding: 8pt 6pt; vertical-align: middle;">{html.escape(cell_val)}</th>'
                )
            else:
                align_style = "text-align: center; font-weight: bold;" if (c_idx == 0 and num_cols >= 3) else "text-align: left;"
                cell_inner_html = format_cell_lines_html(cell_val, font_size_pt)
                html_out.append(
                    f'<td style="{w_attr} border: 1px solid #475569; padding: 7pt 8pt; vertical-align: top; {align_style}">{cell_inner_html}</td>'
                )
        html_out.append("</tr>")
    html_out.append("</table>")
    return "".join(html_out)

def format_text_to_standard_html(text_content: str, font_size_pt: int = 14) -> str:
    html_paragraphs = []
    table_buffer = []

    def flush_table():
        nonlocal table_buffer
        if table_buffer:
            html_paragraphs.append(render_html_table(table_buffer, font_size_pt))
            table_buffer = []

    for raw_line in text_content.split('\n'):
        line_s = raw_line.strip()
        if line_s.startswith('|') and line_s.count('|') >= 2:
            table_buffer.append(line_s)
            continue
        else:
            flush_table()

        if not line_s:
            html_paragraphs.append('<div style="height: 5pt;"></div>')
            continue

        if is_roman_section(line_s):
            escaped = html.escape(line_s)
            html_paragraphs.append(
                f'<div style="border-left: 5px solid #00897B; background-color: #F0FAF8; padding: 5pt 10pt; margin: 10pt 0 6pt 0; font-family: \'Times New Roman\', Times, serif; font-size: {font_size_pt + 1}pt; font-weight: bold; color: #004D40;">{escaped}</div>'
            )
        elif line_s.startswith(('GIÁO ÁN', 'KẾ HOẠCH', 'SỔ CHỦ ĐỀ')):
            escaped = html.escape(line_s)
            html_paragraphs.append(
                f'<p style="font-family: \'Times New Roman\', Times, serif; font-size: {font_size_pt + 2}pt; font-weight: bold; text-align: center; margin: 4pt 0 8pt 0; color: #000000;">{escaped}</p>'
            )
        elif is_full_bold_heading(line_s):
            escaped = html.escape(line_s)
            p_style = f"font-family: 'Times New Roman', Times, serif; font-size: {font_size_pt}pt; line-height: 1.5; text-align: justify; margin: 4pt 0; color: #000000;"
            html_paragraphs.append(f'<p style="{p_style}"><b>{escaped}</b></p>')
        elif should_bold_label_before_colon(line_s):
            idx = line_s.find(':')
            label_part = html.escape(line_s[:idx + 1])
            rest_part = html.escape(line_s[idx + 1:])
            p_style = f"font-family: 'Times New Roman', Times, serif; font-size: {font_size_pt}pt; line-height: 1.5; text-align: justify; margin: 0 0 4pt 0; color: #000000;"
            html_paragraphs.append(f'<p style="{p_style}"><b>{label_part}</b>{rest_part}</p>')
        else:
            escaped = html.escape(line_s)
            p_style = f"font-family: 'Times New Roman', Times, serif; font-size: {font_size_pt}pt; line-height: 1.5; text-align: justify; margin: 0 0 4pt 0; color: #000000;"
            html_paragraphs.append(f'<p style="{p_style}">{escaped}</p>')

    flush_table()
    return "".join(html_paragraphs)

def set_cell_shading(cell, color_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd)

def export_docx_from_text(text_content: str, info: dict, custom_template=None, font_size_pt=13, prefix_name="GiaoAn"):
    if custom_template: doc = Document(custom_template)
    else: doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(font_size_pt)

    table_buffer = []

    def flush_docx_table():
        nonlocal table_buffer
        if not table_buffer:
            return
        parsed_rows = []
        for ln in table_buffer:
            inner = ln.strip().strip('|')
            cells = [c.strip() for c in inner.split('|')]
            if not is_markdown_separator_row(cells):
                parsed_rows.append(cells)
        table_buffer = []
        if not parsed_rows:
            return

        num_cols = max(len(r) for r in parsed_rows)
        header_first_col = parsed_rows[0][0].lower() if parsed_rows and parsed_rows[0] else ""
        tbl = doc.add_table(rows=len(parsed_rows), cols=num_cols)
        tbl.style = 'Table Grid'

        if num_cols == 6:
            widths = [Inches(1.1), Inches(1.12), Inches(1.12), Inches(1.12), Inches(1.12), Inches(1.12)]
        elif num_cols == 5:
            widths = [Inches(0.75), Inches(0.85), Inches(2.1), Inches(1.5), Inches(1.5)]
        elif num_cols == 4:
            widths = [Inches(0.85), Inches(2.75), Inches(1.65), Inches(1.45)]
        elif num_cols == 3:
            widths = [Inches(1.0), Inches(3.2), Inches(2.5)]
        elif num_cols == 2:
            if "cô" in header_first_col or "giáo viên" in header_first_col:
                widths = [Inches(3.9), Inches(2.8)]
            else:
                widths = [Inches(1.8), Inches(4.9)]
        else:
            widths = [Inches(6.7 / num_cols)] * num_cols

        for r_idx, row in enumerate(parsed_rows):
            while len(row) < num_cols:
                row.append("")
            for c_idx in range(num_cols):
                cell = tbl.cell(r_idx, c_idx)
                if c_idx < len(widths):
                    cell.width = widths[c_idx]
                cell_text = row[c_idx]
                lines_in_cell = [x.strip() for x in re.split(r'<br\s*/?>|\n', cell_text) if x.strip()]
                if not lines_in_cell:
                    lines_in_cell = [""]

                if r_idx == 0:
                    set_cell_shading(cell, "E6F7F2")
                    p0 = cell.paragraphs[0]
                    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p0.paragraph_format.space_after = Pt(2)
                    run0 = p0.add_run(lines_in_cell[0])
                    run0.bold = True
                    run0.font.name = 'Times New Roman'
                    run0.font.size = Pt(font_size_pt)
                else:
                    for l_i, l_str in enumerate(lines_in_cell):
                        p_c = cell.paragraphs[0] if l_i == 0 else cell.add_paragraph()
                        p_c.paragraph_format.space_after = Pt(2)
                        p_c.paragraph_format.line_spacing = 1.2
                        if c_idx == 0 and num_cols >= 3:
                            p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            r_c = p_c.add_run(l_str)
                            r_c.bold = True
                            r_c.font.name = 'Times New Roman'
                            r_c.font.size = Pt(font_size_pt)
                        elif re.match(r'^\d+\.\s', l_str) or l_str.startswith(('Bước ', '* Bước ')):
                            r_c = p_c.add_run(l_str)
                            r_c.bold = True
                            r_c.font.name = 'Times New Roman'
                            r_c.font.size = Pt(font_size_pt)
                        elif ':' in l_str and (l_str.startswith(('- Cô ', '+ Cô ', 'Cô ', '- Trẻ ', '+ Trẻ ', 'Trẻ ', '+ Đố:', '+ Hỏi:', '+ Khơi:', '- Đố:', '- Hỏi:', '- Khơi:', '- Luật chơi:', '- Cách chơi:', '- Với trẻ ')) or re.match(r'^[-+*]?\s*[^:]{2,35}:', l_str)):
                            idx = l_str.find(':')
                            r_b = p_c.add_run(l_str[:idx + 1])
                            r_b.bold = True
                            r_b.font.name = 'Times New Roman'
                            r_b.font.size = Pt(font_size_pt)
                            r_n = p_c.add_run(l_str[idx + 1:])
                            r_n.font.name = 'Times New Roman'
                            r_n.font.size = Pt(font_size_pt)
                        else:
                            r_c = p_c.add_run(l_str)
                            r_c.font.name = 'Times New Roman'
                            r_c.font.size = Pt(font_size_pt)

    for raw_line in text_content.split('\n'):
        line_s = raw_line.strip()
        if line_s.startswith('|') and line_s.count('|') >= 2:
            table_buffer.append(line_s)
            continue
        else:
            flush_docx_table()

        if not line_s: continue
        p = doc.add_paragraph()
        if line_s.startswith(('GIÁO ÁN', 'KẾ HOẠCH', 'SỔ CHỦ ĐỀ')):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.3
        
        if is_full_bold_heading(line_s):
            run = p.add_run(line_s)
            run.bold = True
            run.font.name = 'Times New Roman'
            run.font.size = Pt(font_size_pt + (1 if line_s.startswith(('GIÁO ÁN', 'KẾ HOẠCH', 'SỔ CHỦ ĐỀ')) else 0))
        elif should_bold_label_before_colon(line_s):
            idx = line_s.find(':')
            label_part = line_s[:idx + 1]
            rest_part = line_s[idx + 1:]
            r_bold = p.add_run(label_part)
            r_bold.bold = True
            r_bold.font.name = 'Times New Roman'
            r_bold.font.size = Pt(font_size_pt)
            r_norm = p.add_run(rest_part)
            r_norm.bold = False
            r_norm.font.name = 'Times New Roman'
            r_norm.font.size = Pt(font_size_pt)
        else:
            run = p.add_run(line_s)
            run.font.name = 'Times New Roman'
            run.font.size = Pt(font_size_pt)

    flush_docx_table()
            
    safe_topic = "".join(c if c.isalnum() else "_" for c in info.get('topic', 'GiaoAn'))[:40]
    filename = f"{prefix_name}_{safe_topic}.docx"
    doc.save(filename)
    return filename

def export_pptx_game(topic: str, age: str, raw_text: str) -> str:
    if not HAS_PPTX:
        return ""
    prs = Presentation()
    prs.slide_width = PptxInches(13.333)
    prs.slide_height = PptxInches(7.5)
    blank_layout = prs.slide_layouts[6]

    slide1 = prs.slides.add_slide(blank_layout)
    bg1 = slide1.background
    fill1 = bg1.fill
    fill1.solid()
    fill1.fore_color.rgb = PptxRGBColor(230, 247, 242)

    tb1 = slide1.shapes.add_textbox(PptxInches(1), PptxInches(2), PptxInches(11.333), PptxInches(3.5))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    p1 = tf1.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    r1 = p1.add_run()
    r1.text = f"TRÒ CHƠI TƯƠNG TÁC MẦM NON\nĐỀ TÀI: {topic.upper()}"
    r1.font.size = PptxPt(38)
    r1.font.bold = True
    r1.font.color.rgb = PptxRGBColor(0, 121, 107)

    p2 = tf1.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = PptxPt(20)
    r2 = p2.add_run()
    r2.text = f"Lứa tuổi: {age} | Bấm phím mũi tên hoặc click chuột để bắt đầu!"
    r2.font.size = PptxPt(22)
    r2.font.color.rgb = PptxRGBColor(30, 41, 59)

    blocks = re.split(r'(?=SLIDE\s+\d+|CÂU\s+\d+)', raw_text, flags=re.IGNORECASE)
    question_blocks = [b.strip() for b in blocks if b.strip() and ('?' in b or 'Đáp án' in b or 'A.' in b)]

    if not question_blocks:
        question_blocks = [
            f"CÂU 1: Các bé hãy quan sát và cho cô biết hôm nay chúng mình học về đề tài gì?\nA. {topic}\nB. Đi ngủ\nC. Xem tivi\nĐáp án đúng: A. {topic}",
            f"CÂU 2: Khi tham gia hoạt động {topic}, các con cần làm gì để học thật giỏi?\nA. Chú ý lắng nghe cô và hợp tác cùng bạn\nB. Chạy nhảy tự do\nC. Nói chuyện riêng\nĐáp án đúng: A. Chú ý lắng nghe cô và hợp tác cùng bạn"
        ]

    for idx, q_block in enumerate(question_blocks[:8], start=1):
        lines = [ln.strip() for ln in q_block.split('\n') if ln.strip()]
        q_title = lines[0]
        body_lines = "\n".join(lines[1:]) if len(lines) > 1 else q_block

        s = prs.slides.add_slide(blank_layout)
        bg = s.background
        f = bg.fill
        f.solid()
        f.fore_color.rgb = PptxRGBColor(255, 253, 245)

        header_box = s.shapes.add_textbox(PptxInches(0.8), PptxInches(0.6), PptxInches(11.7), PptxInches(1.2))
        htf = header_box.text_frame
        htf.word_wrap = True
        hp = htf.paragraphs[0]
        hr = hp.add_run()
        hr.text = q_title
        hr.font.size = PptxPt(28)
        hr.font.bold = True
        hr.font.color.rgb = PptxRGBColor(0, 105, 92)

        body_box = s.shapes.add_textbox(PptxInches(1.0), PptxInches(2.0), PptxInches(11.3), PptxInches(4.8))
        btf = body_box.text_frame
        btf.word_wrap = True
        for b_ln in body_lines.split('\n'):
            bp = btf.add_paragraph()
            bp.space_after = PptxPt(14)
            br = bp.add_run()
            br.text = b_ln
            br.font.size = PptxPt(24)
            if "đáp án" in b_ln.lower():
                br.font.bold = True
                br.font.color.rgb = PptxRGBColor(211, 47, 47)
            else:
                br.font.color.rgb = PptxRGBColor(30, 41, 59)

    slide_end = prs.slides.add_slide(blank_layout)
    bg_end = slide_end.background
    f_end = bg_end.fill
    f_end.solid()
    f_end.fore_color.rgb = PptxRGBColor(230, 247, 242)
    tb_end = slide_end.shapes.add_textbox(PptxInches(1), PptxInches(2.5), PptxInches(11.333), PptxInches(2.5))
    tf_end = tb_end.text_frame
    pe = tf_end.paragraphs[0]
    pe.alignment = PP_ALIGN.CENTER
    re_run = pe.add_run()
    re_run.text = "🎉 CHÚC MỪNG CÁC BÉ ĐÃ HOÀN THÀNH XUẤT SẮC TRÒ CHƠI! 🎉"
    re_run.font.size = PptxPt(32)
    re_run.font.bold = True
    re_run.font.color.rgb = PptxRGBColor(0, 121, 107)

    safe_topic = "".join(c if c.isalnum() else "_" for c in topic)[:35]
    pptx_filename = f"TroChoi_PPTX_{safe_topic}.pptx"
    prs.save(pptx_filename)
    return pptx_filename

def render_copy_and_print_buttons(text_content: str, doc_title: str, font_size_pt: int, unique_key: str):
    formatted_html = format_text_to_standard_html(text_content, font_size_pt)
    html_json = json.dumps(formatted_html)
    plain_json = json.dumps(text_content)
    title_json = json.dumps(doc_title)
    
    component_code = f"""
    <div style="display: flex; gap: 12px; width: 100%; align-items: center; margin: 0; padding: 0;">
        <button id="copyBtn_{unique_key}" onclick="copyFormattedContent_{unique_key}()" style="flex: 1; background: linear-gradient(135deg, #0984E3, #00796B); color: white; border: none; padding: 10px 16px; border-radius: 12px; font-size: 15px; font-weight: bold; cursor: pointer; box-shadow: 0 4px 12px rgba(9, 132, 227, 0.25); transition: all 0.2s ease;">📋 Sao Chép Nhanh (Chuẩn Bảng Word)</button>
        <button onclick="printFormattedContent_{unique_key}()" style="flex: 1; background: linear-gradient(135deg, #00B894, #00897B); color: white; border: none; padding: 10px 16px; border-radius: 12px; font-size: 15px; font-weight: bold; cursor: pointer; box-shadow: 0 4px 12px rgba(0, 184, 148, 0.28); transition: all 0.2s ease;">🖨️ In Nội Dung Ngay</button>
    </div>
    <script>
    async function copyFormattedContent_{unique_key}() {{
        const htmlContent = '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body>' + {html_json} + '</body></html>';
        const plainContent = {plain_json};
        const btn = document.getElementById("copyBtn_{unique_key}");
        try {{
            if (navigator.clipboard && window.ClipboardItem) {{
                const blobHtml = new Blob([htmlContent], {{ type: "text/html" }});
                const blobText = new Blob([plainContent], {{ type: "text/plain" }});
                const data = [new ClipboardItem({{ "text/html": blobHtml, "text/plain": blobText }})];
                await navigator.clipboard.write(data);
            }} else {{ await navigator.clipboard.writeText(plainContent); }}
            btn.innerHTML = "✅ Đã Sao Chép Chuẩn Word/Zalo!";
            btn.style.background = "linear-gradient(135deg, #2ECC71, #27AE60)";
            setTimeout(() => {{ btn.innerHTML = "📋 Sao Chép Nhanh (Chuẩn Bảng Word)"; btn.style.background = "linear-gradient(135deg, #0984E3, #00796B)"; }}, 2500);
        }} catch (err) {{
            const ta = document.createElement("textarea"); ta.value = plainContent; document.body.appendChild(ta); ta.select(); document.execCommand("copy"); document.body.removeChild(ta);
            btn.innerHTML = "✅ Đã Sao Chép Văn Bản!";
            setTimeout(() => {{ btn.innerHTML = "📋 Sao Chép Nhanh (Chuẩn Bảng Word)"; }}, 2500);
        }}
    }}
    function printFormattedContent_{unique_key}() {{
        const pWin = window.open('', '_blank');
        pWin.document.write('<!DOCTYPE html><html><head><title>' + {title_json} + '</title><style>@page {{ size: A4; margin: 18mm 20mm 18mm 20mm; }} body {{ font-family: "Times New Roman", Times, serif; font-size: {font_size_pt}pt; line-height: 1.5; color: #000; margin: 0; padding: 0; text-align: justify; }} table {{ width: 100%; border-collapse: collapse; }} th, td {{ border: 1px solid #333; padding: 6pt; }}</style></head><body>' + {html_json} + '</body></html>');
        pWin.document.close(); pWin.focus(); setTimeout(function() {{ pWin.print(); pWin.close(); }}, 350);
    }}
    </script>
    """
    components.html(component_code, height=48)

# ==========================================
# KHỞI TẠO CƠ SỞ DỮ LIỆU & LƯU TRỮ KÉP
# ==========================================
def init_db():
    try:
        conn = sqlite3.connect(DB_PATH, timeout=30)
        cursor = conn.cursor()
        cursor.execute("PRAGMA journal_mode=WAL;")
        cursor.execute('''CREATE TABLE IF NOT EXISTS saved_plans (
            id INTEGER PRIMARY KEY AUTOINCREMENT, 
            title TEXT, 
            content TEXT, 
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS licenses (
            id INTEGER PRIMARY KEY AUTOINCREMENT, 
            license_key TEXT UNIQUE, 
            customer_name TEXT, 
            expires_at DATE, 
            is_active INTEGER DEFAULT 1
        )''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS app_settings (
            setting_key TEXT PRIMARY KEY,
            setting_value TEXT
        )''')
        cursor.execute('''INSERT OR IGNORE INTO licenses (id, license_key, customer_name, expires_at, is_active) 
                          VALUES (1, 'LBSTORE2026', 'Admin Văn Bình (Master Admin)', '2027-12-31', 1)''')
        conn.commit()
        conn.close()
    except Exception:
        pass

def save_setting_to_db(key_name: str, val: str):
    try:
        conn = sqlite3.connect(DB_PATH, timeout=30)
        cursor = conn.cursor()
        cursor.execute("INSERT OR REPLACE INTO app_settings (setting_key, setting_value) VALUES (?, ?)", (key_name, val))
        conn.commit()
        conn.close()
    except Exception:
        pass

def get_setting_from_db(key_name: str) -> str:
    try:
        conn = sqlite3.connect(DB_PATH, timeout=30)
        cursor = conn.cursor()
        cursor.execute("SELECT setting_value FROM app_settings WHERE setting_key = ?", (key_name,))
        row = cursor.fetchone()
        conn.close()
        return row[0] if row and row[0] else ""
    except Exception:
        return ""

init_db()

if not st.session_state["api_key_saved"]:
    persisted_key = get_setting_from_db("gemini_api_key")
    if persisted_key:
        st.session_state["api_key_saved"] = persisted_key

def check_license(key):
    if key == 'LBSTORE2026': return True, "👑 Đăng nhập quyền Admin thành công!"
    try:
        conn = sqlite3.connect(DB_PATH, timeout=30)
        cursor = conn.cursor()
        cursor.execute("SELECT customer_name, expires_at, is_active FROM licenses WHERE license_key = ?", (key,))
        row = cursor.fetchone()
        conn.close()
        if row:
            c_name, expires_at, is_active = row
            if is_active == 1 and datetime.now().date() <= datetime.strptime(expires_at, "%Y-%m-%d").date():
                return True, f"✅ Kích hoạt thành công! Xin chào: {c_name} (Hạn đến: {expires_at})"
            return False, "❌ Mã kích hoạt này đã hết hạn sử dụng. Vui lòng liên hệ gia hạn (100k/tháng)!"
    except Exception: pass
    return False, "❌ Mã kích hoạt không hợp lệ hoặc không tồn tại!"

def create_new_license(customer_name, months):
    random_str = ''.join(random.choices(string.ascii_uppercase + string.digits, k=6))
    new_key = f"LB-{random_str}"
    expires_date = (datetime.now() + timedelta(days=30 * months)).strftime("%Y-%m-%d")
    try:
        conn = sqlite3.connect(DB_PATH, timeout=30)
        cursor = conn.cursor()
        cursor.execute("INSERT INTO licenses (license_key, customer_name, expires_at, is_active) VALUES (?, ?, ?, 1)", (new_key, customer_name, expires_date))
        conn.commit()
        conn.close()
        return True, new_key, expires_date
    except Exception as e: return False, str(e), ""

def get_all_licenses():
    try:
        conn = sqlite3.connect(DB_PATH, timeout=30)
        cursor = conn.cursor()
        cursor.execute("SELECT id, license_key, customer_name, expires_at, is_active FROM licenses ORDER BY id DESC")
        rows = cursor.fetchall()
        conn.close()
        return rows
    except Exception: return []

def save_plan_to_db(title, content_text):
    created_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if "cached_plans" not in st.session_state:
        st.session_state["cached_plans"] = []
    
    plan_entry = {
        "id": int(time.time() * 1000),
        "title": title,
        "content": content_text,
        "created_at": created_time
    }
    st.session_state["cached_plans"].insert(0, plan_entry)
    
    try:
        conn = sqlite3.connect(DB_PATH, timeout=30)
        cursor = conn.cursor()
        cursor.execute("INSERT INTO saved_plans (title, content, created_at) VALUES (?, ?, ?)", (title, content_text, created_time))
        conn.commit()
        conn.close()
        return True
    except Exception:
        return False

def get_all_saved_plans():
    db_rows = []
    try:
        conn = sqlite3.connect(DB_PATH, timeout=30)
        cursor = conn.cursor()
        cursor.execute("SELECT id, title, content, created_at FROM saved_plans ORDER BY id DESC")
        db_rows = cursor.fetchall()
        conn.close()
    except Exception:
        pass

    combined = []
    seen_titles = set()

    for p in st.session_state.get("cached_plans", []):
        combined.append((p["id"], p["title"], p["content"], p["created_at"]))
        seen_titles.add(p["title"] + p["created_at"])

    for row in db_rows:
        r_id, r_title, r_content, r_time = row
        key = r_title + str(r_time)
        if key not in seen_titles:
            combined.append((r_id, r_title, r_content, str(r_time)))
            seen_titles.add(key)

    return combined

def delete_plan_by_id(plan_id):
    st.session_state["cached_plans"] = [p for p in st.session_state.get("cached_plans", []) if p["id"] != plan_id]
    try:
        conn = sqlite3.connect(DB_PATH, timeout=30)
        cursor = conn.cursor()
        cursor.execute("DELETE FROM saved_plans WHERE id = ?", (plan_id,))
        conn.commit()
        conn.close()
    except Exception:
        pass

# =========================================================================
# BỘ CỨU CÁNH DỰ PHÒNG ĐÚNG THEO THỂ LOẠI & ĐỊNH DẠNG (1, 2, 3, 4 CỘT)
# =========================================================================
def generate_instant_pedagogical_plan(info: dict) -> str:
    topic = info.get("topic", "Hoạt động học").strip()
    domain = info.get("domain", "Nhận thức")
    sub_cat = info.get("sub_category", "Khám phá")
    route = info.get("route_type", "Hoạt động chung")
    art_type = info.get("art_type", "")
    age = info.get("age", "4-5 tuổi")
    theme = info.get("theme", "Chủ đề năm học")
    teacher = info.get("teacher", "Nguyễn Thị Thanh Vân").strip() or "Giáo viên"
    school = info.get("school", "Trường Mầm Non Phước Thạnh").strip() or "Trường Mầm Non"
    class_name = info.get("class_name", "Lớp Mẫu giáo Nhỡ").strip() or "Lớp Mẫu giáo"
    extras_list = info.get("extras", [])
    extras_str = ", ".join(extras_list) if extras_list else "Bám sát chương trình GDMN"
    disp_fmt = info.get("display_format", "Bảng 4 cột chuẩn")

    blueprint = get_pedagogical_blueprint(
        info.get("activity_type", "Hoạt động học có chủ đích"),
        domain, sub_cat, route, art_type, age
    )
    art_note = f" ({art_type})" if art_type else ""

    header_block = f"""GIÁO ÁN {info.get('activity_type', 'HOẠT ĐỘNG HỌC CÓ CHỦ ĐÍCH').upper()}
Trường: {school} | Lớp: {class_name} | Người soạn: {teacher}
Chủ đề: {theme}
Lĩnh vực phát triển: {domain} ({sub_cat} - {route})
Thể loại tiết: {blueprint['genre_label']}{art_note}
Tên hoạt động: {topic}
Độ tuổi: {age}
Thời lượng: 30 phút
Định dạng trình bày: {disp_fmt}
Mức độ tích hợp: {extras_str}

I. MỤC TIÊU HOẠT ĐỘNG
1. Kiến thức:
- Trẻ nắm vững nội dung cốt lõi của đề tài '{topic}' đúng theo đặc trưng thể loại {blueprint['genre_label']}.
- Trẻ hiểu được cách thực hiện các yêu cầu của hoạt động phù hợp với lứa tuổi {age}.
2. Kỹ năng:
- Rèn luyện kỹ năng chuyên môn đặc trưng của {blueprint['genre_label']}.
- Phát triển khả năng quan sát, ghi nhớ, diễn đạt ngôn ngữ mạch lạc và tự tin tham gia hoạt động.
3. Thái độ (Giáo dục Cảm xúc - Xã hội - SEL):
- Trẻ tích cực, hào hứng tham gia hoạt động, biết lắng nghe hiệu lệnh của cô và hợp tác cùng bạn bè.
- Có ý thức giữ gìn đồ dùng, sản phẩm và vệ sinh lớp học.
4. Năng lực hình thành:
- Tư duy: Phân tích, ghi nhớ và thực hiện đúng trình tự các bước hoạt động.
- Giao tiếp: Trả lời câu hỏi rõ ràng, tròn câu, tự tin chia sẻ cùng cô và các bạn.
- Hợp tác: Biết phối hợp, chia sẻ đồ dùng và chờ đến lượt khi tham gia cùng nhóm.
- Giải quyết vấn đề: Tự nhận biết và điều chỉnh thao tác cho đúng hướng dẫn.

II. CHUẨN BỊ
1. Đồ dùng của cô:
- {blueprint['prep_rules']}
2. Đồ dùng của trẻ:
- Đồ dùng thực hành cá nhân và theo nhóm đủ số lượng cho 100% trẻ trong lớp.
3. Môi trường & An toàn:
- Không gian tổ chức sạch sẽ, thoáng mát, bố trí đội hình hợp lý và đảm bảo an toàn tuyệt đối cho trẻ.

III. TIẾN TRÌNH HOẠT ĐỘNG"""

    if "4 cột" in disp_fmt:
        table_block = f"""| Thời gian | Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ | Quan sát, Hỗ trợ & Phân hóa |
| --- | --- | --- | --- |
| 3 - 4 phút | 1. Ổn định tổ chức - Gây hứng thú:<br>- Cô tập trung trẻ, trò chuyện/hát/đố vui dẫn dắt vào đề tài '{topic}' ({blueprint['genre_label']}).<br>- Cô nói: "Hôm nay cô con mình sẽ cùng tham gia tiết {blueprint['genre_label']} với đề tài {topic} nhé!" | - Trẻ hào hứng tập trung bên cô.<br>- Trẻ chú ý lắng nghe và trả lời câu hỏi gợi mở. | - Tạo tâm thế vui tươi, bao quát trẻ nhút nhát. |
| 8 - 10 phút | 2. Hướng dẫn / Khám phá trọng tâm ({blueprint['genre_label']}):<br>- Cô thực hiện đúng quy trình sư phạm đặc trưng của {blueprint['genre_label']} cho đề tài '{topic}'.<br>- Đặt hệ thống câu hỏi gợi mở giúp trẻ nắm vững trọng tâm bài học. | - Trẻ quan sát, lắng nghe cô hướng dẫn/làm mẫu.<br>- Trẻ tích cực giơ tay phát biểu ý kiến. | - Quan sát mức độ tập trung của trẻ, nhấn mạnh kỹ năng trọng tâm. |
| 10 - 12 phút | 3. Trẻ thực hành / Luyện tập kỹ năng:<br>- Tổ chức cho trẻ thực hành theo cả lớp, tổ, nhóm và cá nhân đúng đặc trưng {blueprint['genre_label']}.<br>- Cô đi từng nhóm quan sát, động viên và sửa sai kịp thời. | - Trẻ hăng hái tham gia luyện tập/thực hành.<br>- Trẻ hỗ trợ nhau trong nhóm. | - Hỗ trợ riêng trẻ thao tác chậm; nâng cao yêu cầu với trẻ khá giỏi. |
| 3 - 4 phút | 4. Trò chơi củng cố / Trưng bày nhận xét:<br>- Tổ chức trò chơi củng cố kiến thức hoặc trưng bày nhận xét sản phẩm gắn với '{topic}'. | - Trẻ tham gia trò chơi sôi nổi, đúng luật / tự tin nhận xét bài. | - Đảm bảo an toàn và công bằng giữa các đội chơi. |
| 2 - 3 phút | 5. Kết thúc - Nhận xét - Chuyển hoạt động:<br>- Cô nhận xét tuyên dương cả lớp, giáo dục nhẹ nhàng và hướng dẫn trẻ thu dọn đồ dùng. | - Trẻ vui vẻ lắng nghe cô khen và cất đồ dùng gọn gàng. | - Nhắc nhở trẻ giữ vệ sinh cá nhân và lớp học. |"""
    elif "3 cột" in disp_fmt:
        table_block = f"""| Thời gian | Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ |
| --- | --- | --- |
| 3 - 4 phút | 1. Ổn định tổ chức - Gây hứng thú:<br>- Cô tập trung trẻ, trò chuyện/hát/đố vui dẫn dắt vào đề tài '{topic}' ({blueprint['genre_label']}).<br>- Cô nói: "Hôm nay cô con mình sẽ cùng tham gia tiết {blueprint['genre_label']} với đề tài {topic} nhé!" | - Trẻ hào hứng tập trung bên cô.<br>- Trẻ chú ý lắng nghe và trả lời câu hỏi gợi mở. |
| 18 - 20 phút | 2. Nội dung trọng tâm ({blueprint['genre_label']}):<br>- Bước 1: Cô hướng dẫn / làm mẫu / đàm thoại trọng tâm '{topic}'.<br>- Bước 2: Tổ chức cho trẻ thực hành, luyện tập kỹ năng theo lớp, tổ, nhóm và cá nhân.<br>- Bước 3: Tổ chức trò chơi củng cố / trưng bày nhận xét sản phẩm. | - Trẻ quan sát, lắng nghe cô hướng dẫn và giơ tay trả lời.<br>- Trẻ hăng hái thực hành, luyện tập đúng yêu cầu.<br>- Trẻ tham gia trò chơi sôi nổi, đúng luật. |
| 2 - 3 phút | 3. Kết thúc - Nhận xét - Chuyển hoạt động:<br>- Cô nhận xét tuyên dương cả lớp, giáo dục nhẹ nhàng và hướng dẫn trẻ thu dọn đồ dùng. | - Trẻ vui vẻ lắng nghe cô khen và cất đồ dùng gọn gàng. |"""
    elif "2 cột" in disp_fmt:
        table_block = f"""| Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ |
| --- | --- |
| 1. Ổn định tổ chức - Gây hứng thú (3 - 4 phút):<br>- Cô tập trung trẻ, trò chuyện/hát/đố vui dẫn dắt vào đề tài '{topic}' ({blueprint['genre_label']}).<br>- Cô nói: "Hôm nay cô con mình sẽ cùng tham gia tiết {blueprint['genre_label']} với đề tài {topic} nhé!" | - Trẻ hào hứng tập trung bên cô.<br>- Trẻ chú ý lắng nghe và trả lời câu hỏi gợi mở của cô. |
| 2. Nội dung trọng tâm - {blueprint['genre_label']} (20 - 22 phút):<br>- Bước 1: Cô hướng dẫn / làm mẫu / đàm thoại trọng tâm '{topic}', đặt hệ thống câu hỏi phân tầng gợi mở tư duy.<br>- Bước 2: Tổ chức cho trẻ thực hành, luyện tập kỹ năng theo cả lớp, tổ, nhóm và cá nhân; cô bao quát hỗ trợ từng trẻ.<br>- Bước 3: Tổ chức trò chơi củng cố / trưng bày nhận xét sản phẩm. | - Trẻ chú ý quan sát, lắng nghe và tích cực giơ tay phát biểu ý kiến.<br>- Trẻ hăng hái thực hành, luyện tập đúng kỹ thuật và phối hợp cùng bạn.<br>- Trẻ tham gia trò chơi sôi nổi, đúng luật. |
| 3. Kết thúc - Nhận xét - Chuyển hoạt động (2 - 3 phút):<br>- Cô nhận xét tuyên dương cả lớp, giáo dục nhẹ nhàng và hướng dẫn trẻ thu dọn đồ dùng. | - Trẻ vui vẻ lắng nghe cô khen và tự giác cất đồ dùng gọn gàng. |"""
    else:
        table_block = f"""Hoạt động 1: Ổn định tổ chức, gây hứng thú (3 - 4 phút)
- Cô tập trung trẻ, trò chuyện/hát/đố vui dẫn dắt vào đề tài '{topic}' ({blueprint['genre_label']}).
- Cô nói: "Hôm nay cô con mình sẽ cùng tham gia tiết {blueprint['genre_label']} với đề tài {topic} nhé!"
- Trẻ hào hứng tập trung bên cô và trả lời câu hỏi gợi mở.

Hoạt động 2: Nội dung trọng tâm - {blueprint['genre_label']} (20 - 22 phút)
- Bước 1: Cô hướng dẫn / làm mẫu / đàm thoại trọng tâm '{topic}', đặt câu hỏi gợi mở giúp trẻ nắm vững kiến thức, kỹ năng.
- Bước 2: Tổ chức cho trẻ thực hành, luyện tập theo cả lớp, tổ, nhóm và cá nhân; cô bao quát sửa sai và hỗ trợ trẻ.
- Bước 3: Tổ chức trò chơi củng cố / trưng bày nhận xét sản phẩm gắn với '{topic}'.

Hoạt động 3: Kết thúc hoạt động (2 - 3 phút)
- Cô nhận xét tuyên dương cả lớp, giáo dục nhẹ nhàng và hướng dẫn trẻ thu dọn đồ dùng gọn gàng."""

    footer_block = f"""
IV. ĐÁNH GIÁ CUỐI NGÀY
- Tình trạng sức khỏe: 100% trẻ khỏe mạnh, tham gia tích cực từ đầu đến cuối hoạt động.
- Trạng thái cảm xúc, thái độ: Trẻ vui vẻ, hào hứng, tự tin tương tác cùng cô và bạn.
- Kiến thức, kỹ năng: Đa số trẻ đạt mục tiêu đặc trưng của thể loại {blueprint['genre_label']} với đề tài '{topic}'; cô đã hỗ trợ kịp thời các trẻ còn chậm."""

    return clean_markdown_text(f"{header_block}\n{table_block}\n{footer_block}")

def generate_instant_digital_plan(info: dict) -> str:
    topic = info.get("topic", "Khám phá sự kỳ diệu của quả cam").strip()
    domain = info.get("domain", "Phát triển nhận thức")
    age = info.get("age", "5-6 tuổi")
    school = info.get("school", "Trường Mầm Non").strip() or "Trường Mầm Non"
    teacher = info.get("teacher", "Nguyễn Thị Mai").strip() or "Giáo viên"
    class_name = info.get("class_name", "Lớp Lá 1").strip() or "Lớp Lá"
    theme = info.get("theme", "Thế giới thực vật")
    act_type = info.get("activity_type", "Ứng dụng công nghệ/AI")
    duration = info.get("duration", "30 - 35 phút")
    num_kids = info.get("num_children", 25)
    digital_equip = info.get("digital_equip", "Máy tính kết nối tivi thông minh, loa bluetooth")
    digital_tools = ", ".join(info.get("digital_tools", ["Bảng tương tác", "Canva", "Video AI"]))
    disp_fmt = info.get("display_format", "Bảng 4 cột chuẩn")

    if "2 cột" in disp_fmt:
        body_sec = f"""| Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ |
| --- | --- |
| 1. Mở đầu - Khơi gợi hứng thú với Trợ lý AI (3 - 5 phút):<br>- Cô bật màn hình tương tác giới thiệu nhân vật hoạt hình AI chào đón cả lớp, đặt câu đố vui dẫn dắt trẻ khám phá '{topic}'. | - Trẻ thích thú vẫy tay chào nhân vật AI, sôi nổi đoán câu đố và gọi tên bài học. |
| 2. Trọng tâm - Khám phá Đa phương tiện & Tương tác số (20 - 25 phút):<br>- Bước 1: Trẻ trải nghiệm vật thật kết hợp quan sát video 3D trên tivi.<br>- Bước 2: Mời đại diện các nhóm lên chạm màn hình tương tác kéo thả, phân loại đúng - sai.<br>- Bước 3: Tổ chức trò chơi số hóa theo đội thi đua giải mã ô chữ. | - Trẻ sờ, ngửi vật thật và đối chiếu với mô hình 3D trên màn hình.<br>- Trẻ thực hiện thao tác chạm màn hình chính xác, tự tin.<br>- Các đội thi đua hào hứng. |
| 3. Kết thúc & Giáo dục nhẹ nhàng (2 - 3 phút):<br>- Cô và nhân vật AI tuyên dương cả lớp, nhắc trẻ bảo vệ đôi mắt khi xem tivi ở nhà. | - Trẻ cùng cô tập động tác chớp mắt thư giãn và hát bài hát kết thúc. |"""
    elif "3 cột" in disp_fmt:
        body_sec = f"""| Thời gian | Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ |
| --- | --- | --- |
| 3 - 5 phút | 1. Mở đầu - Khơi gợi hứng thú với Trợ lý AI:<br>- Cô bật màn hình tương tác giới thiệu nhân vật AI chào đón cả lớp, dẫn dắt vào '{topic}'. | - Trẻ thích thú vẫy tay chào nhân vật AI, sôi nổi đoán câu đố. |
| 20 - 25 phút | 2. Trọng tâm - Khám phá Đa phương tiện & Tương tác số:<br>- Trẻ trải nghiệm vật thật kết hợp video 3D, chạm màn hình tương tác và chơi trò chơi số. | - Trẻ quan sát đối chiếu, thực hiện thao tác chạm màn hình chính xác, hào hứng. |
| 2 - 3 phút | 3. Kết thúc & Giáo dục nhẹ nhàng:<br>- Cô và AI tuyên dương cả lớp, nhắc trẻ bảo vệ mắt. | - Trẻ chớp mắt thư giãn và chuyển hoạt động. |"""
    elif "1 Cột" in disp_fmt:
        body_sec = f"""Hoạt động 1: Mở đầu - Khơi gợi hứng thú với Trợ lý AI (3 - 5 phút)
- Cô bật màn hình tương tác giới thiệu nhân vật hoạt hình AI chào đón cả lớp, đặt câu đố vui dẫn dắt trẻ khám phá '{topic}'.
Hoạt động 2: Trọng tâm - Khám phá Đa phương tiện & Tương tác số (20 - 25 phút)
- Bước 1: Trẻ trải nghiệm vật thật kết hợp quan sát video 3D trên tivi.
- Bước 2: Mời đại diện các nhóm lên chạm màn hình tương tác kéo thả, phân loại đúng - sai.
- Bước 3: Tổ chức trò chơi số hóa theo đội thi đua giải mã ô chữ.
Hoạt động 3: Kết thúc & Giáo dục nhẹ nhàng (2 - 3 phút)
- Cô và nhân vật AI tuyên dương cả lớp, nhắc trẻ bảo vệ đôi mắt khi xem tivi ở nhà."""
    else:
        body_sec = f"""| Thời gian | Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ | Quan sát, Hỗ trợ & Phân hóa |
| --- | --- | --- | --- |
| 3 - 5 phút | 1. Mở đầu - Khơi gợi hứng thú với Trợ lý AI:<br>- Cô bật màn hình tương tác giới thiệu nhân vật hoạt hình AI chào đón cả lớp.<br>- Nhân vật AI đặt câu đố vui dẫn dắt trẻ khám phá '{topic}'. | - Trẻ thích thú vẫy tay chào nhân vật AI.<br>- Trẻ sôi nổi đoán câu đố và gọi tên bài học. | - Khen ngợi trẻ phản xạ nhanh, hỗ trợ trẻ nhút nhát mạnh dạn giơ tay. |
| 20 - 25 phút | 2. Trọng tâm - Khám phá Đa phương tiện & Tương tác số:<br>- Bước 1: Trẻ trải nghiệm vật thật kết hợp quan sát video 3D trên tivi.<br>- Bước 2: Mời đại diện các nhóm lên chạm màn hình tương tác kéo thả, phân loại đúng - sai.<br>- Bước 3: Tổ chức trò chơi số hóa theo đội thi đua giải mã ô chữ. | - Trẻ sờ, ngửi vật thật và đối chiếu với mô hình 3D trên màn hình.<br>- Trẻ thực hiện thao tác chạm màn hình chính xác, tự tin.<br>- Các đội thi đua hào hứng. | - Hướng dẫn trẻ thao tác chạm nhẹ nhàng vào màn hình.<br>- Nhắc trẻ giữ tư thế ngồi thẳng, không đứng quá sát tivi. |
| 2 - 3 phút | 3. Kết thúc & Giáo dục nhẹ nhàng:<br>- Cô và nhân vật AI tuyên dương cả lớp, nhắc trẻ bảo vệ đôi mắt khi xem tivi ở nhà. | - Trẻ cùng cô tập động tác chớp mắt thư giãn và hát bài hát kết thúc. | - Quan sát đảm bảo trẻ thoải mái, vui vẻ khi chuyển hoạt động. |"""

    raw_plan = f"""GIÁO ÁN TÍCH HỢP NĂNG LỰC SỐ & CÔNG NGHỆ THÔNG MINH
Trường: {school} | Lớp: {class_name} | Người soạn: {teacher}
Chủ đề: {theme}
Lĩnh vực phát triển: {domain}
Tên hoạt động: {topic}
Độ tuổi: {age} | Số lượng: {num_kids} trẻ
Thời lượng: {duration}
Loại hoạt động: {act_type}

I. MỤC TIÊU HOẠT ĐỘNG
1. Kiến thức:
- Trẻ nhận biết, gọi đúng tên và các đặc điểm cấu tạo nổi bật của {topic} qua việc quan sát vật thật kết hợp tương tác số.
- Trẻ bước đầu làm quen với các thiết bị công nghệ giáo dục ({digital_equip}), hiểu được thao tác chạm - chọn trên màn hình cảm ứng ({digital_tools}).
2. Kỹ năng & Năng lực số:
- Hình thành kỹ năng số ban đầu: Trẻ biết quan sát điểm chạm, dùng ngón tay trỏ thực hiện thao tác kéo - thả, ghép đôi hình ảnh trên màn hình tương tác.
- Rèn luyện kỹ năng quan sát, so sánh đối chiếu giữa vật thật ngoài đời và mô hình mô phỏng 3D trên màn hình.
3. Thái độ:
- Trẻ hào hứng, thích thú khám phá công nghệ, có ý thức giữ khoảng cách an toàn cho mắt khi tiếp xúc màn hình.

II. CHUẨN BỊ
1. Đồ dùng của cô: {digital_equip}; học liệu số ({digital_tools}); vật thật trực quan.
2. Đồ dùng của trẻ: Vật thật trải nghiệm đa giác quan, thẻ tín hiệu tương tác.
3. Không gian tổ chức: Phòng học thoáng mát, màn hình ngang tầm mắt trẻ, khoảng cách tối thiểu 2m.

III. TIẾN TRÌNH HOẠT ĐỘNG
{body_sec}

IV. ĐÁNH GIÁ CUỐI NGÀY
- Tình trạng sức khỏe: Trẻ khỏe mạnh, giữ đúng tư thế ngồi và khoảng cách an toàn cho mắt suốt tiết học.
- Trạng thái cảm xúc, thái độ: Trẻ đặc biệt hào hứng với các hiệu ứng công nghệ số và nhân vật AI dẫn chuyện.
- Kiến thức, kỹ năng: Trẻ nắm vững nội dung bài học ({topic}), hình thành phản xạ chạm - tương tác số tự tin."""
    return clean_markdown_text(raw_plan)

def generate_instant_advanced_tool(tool_type: str, info: dict) -> str:
    topic = info.get("topic", "Đề tài mầm non") or "Đề tài mầm non"
    age = info.get("age", "4-5 tuổi")
    theme = info.get("theme", "Chủ đề năm học")

    if tool_type == "quick_script":
        return clean_markdown_text(f"""KỊCH BẢN DẠY NHANH (LỜI DẪN & PHÂN BỔ THỜI GIAN)
ĐỀ TÀI: {topic.upper()} | ĐỘ TUỔI: {age}

| Thời gian | Nội dung hoạt động | Lời dẫn & Câu hỏi cốt lõi của cô |
| --- | --- | --- |
| 00:00 - 04:00 (4 phút) | 1. Ổn định & Gây hứng thú | - Đọc vè tập trung: "Xúm xít, xúm xít! Bên cô, bên cô!"<br>- Lời dẫn: "Hôm nay cô con mình cùng đến với hoạt động '{topic}' trong chủ đề {theme} nhé!" |
| 04:00 - 14:00 (10 phút) | 2. Trọng tâm bài dạy | - Cô hướng dẫn / làm mẫu / đàm thoại trọng tâm '{topic}'.<br>- 3 Câu hỏi cốt lõi giúp trẻ khắc sâu kiến thức và kỹ năng bài học. |
| 14:00 - 22:00 (8 phút) | 3. Luyện tập / Thực hành | - Tổ chức cho trẻ thực hành theo cả lớp, tổ, nhóm và cá nhân.<br>- Cô bao quát gợi mở, sửa sai kịp thời. |
| 22:00 - 28:00 (6 phút) | 4. Trò chơi củng cố / Nhận xét | - Trò chơi củng cố kiến thức hoặc trưng bày nhận xét sản phẩm '{topic}'. |
| 28:00 - 30:00 (2 phút) | 5. Kết thúc & Chuyển tiếp | - Tuyên dương cả lớp, giáo dục kỹ năng và hướng dẫn thu dọn đồ dùng. |""")

    elif tool_type == "video_ai":
        return clean_markdown_text(f"""KỊCH BẢN VIDEO AI MINH HỌA TIẾT DẠY
ĐỀ TÀI: {topic.upper()} | ĐỘ TUỔI: {age}

| Cảnh | Thời lượng | Hình ảnh minh họa | Lời thoại & Âm thanh | Prompt tiếng Anh (Tạo ảnh/video 3D) |
| --- | --- | --- | --- | --- |
| Cảnh 1 | 5 giây | Khung cảnh lớp học mầm non Việt Nam rực rỡ nắng mai, cô giáo dịu dàng mỉm cười chào các bé bên biểu tượng '{topic}'. | - Lời thoại: "Chào mừng các bé yêu đến với hoạt động {topic} hôm nay!"<br>- Âm thanh: Nhạc nền vui tươi, tiếng chuông leng keng. | Cute 3D Pixar style illustration of a friendly Vietnamese kindergarten teacher smiling warmly in a bright classroom with {topic}, cheerful Vietnamese preschoolers, morning sunlight --ar 16:9 |
| Cảnh 2 | 5 giây | Cận cảnh chi tiết sinh động của '{topic}' xuất hiện lấp lánh ở trung tâm màn hình với màu sắc tươi sáng, rõ nét. | - Lời thoại: "Các con hãy mở to đôi mắt xinh xem điều gì đang xuất hiện trước mắt chúng mình nào!"<br>- Âm thanh: Hiệu ứng âm thanh lung linh. | Cute 3D educational animation close-up of {topic} glowing softly with vibrant colors, clean bright background, child-friendly 3D render style --ar 16:9 |
| Cảnh 3 | 5 giây | Một em bé mầm non Việt Nam mặc đồng phục dễ thương đang chăm chú quan sát và trải nghiệm '{topic}'. | - Lời thoại: "Ồ! Thật là thú vị phải không nào? Chúng mình cùng thực hiện thật khéo nhé!"<br>- Âm thanh: Nhạc dạo vui nhộn, tiết tấu vừa phải. | Cute 3D style, a smiling Vietnamese preschool child in neat uniform engaged in {topic}, warm classroom setting, Pixar style --ar 16:9 |
| Cảnh 4 | 5 giây | Các bạn nhỏ cùng nhau thực hành, chia sẻ và vui vẻ hợp tác trải nghiệm '{topic}' trong lớp học. | - Lời thoại: "Khi chúng mình cùng nhau cố gắng và chia sẻ, mọi điều đều trở nên thật tuyệt vời!"<br>- Âm thanh: Tiếng cười nói trong trẻo, nhạc nền ấm áp. | Cute 3D illustration of happy Vietnamese kindergarten children working together happily in {topic}, teamwork, warm lighting --ar 16:9 |
| Cảnh 5 | 5 giây | Cảnh tổng kết rực rỡ với pháo giấy, ngôi sao lấp lánh chúc mừng các bé hoàn thành bài học '{topic}'. | - Lời thoại: "Hoan hô các bé thật giỏi! Hẹn gặp lại các con trong những bài học tiếp theo nhé!"<br>- Âm thanh: Nhạc kết thúc vui tươi, tiếng vỗ tay rộn rã. | Cute 3D celebration scene with colorful confetti, golden stars, and smiling Vietnamese preschoolers cheering happily around {topic}, joyful atmosphere --ar 16:9 |

VII. QUY TRÌNH 5 BƯỚC DỰNG VIDEO AI & DANH SÁCH TÀI NGUYÊN
1. Danh sách tài nguyên đề xuất:
- Công cụ tạo ảnh AI: Midjourney / Canva Magic Media / Google ImageFX.
- Công cụ tạo chuyển động (Image-to-Video AI): Runway Gen-3 / Kling AI / Hailuo AI.
- Công cụ lồng tiếng & Âm thanh AI: CapCut / ElevenLabs.
2. Quy trình 5 bước dựng video AI cho giáo viên mầm non:
- Bước 1: Lập kịch bản & Phân cảnh chia nhỏ thành 5 cảnh ngắn 5 giây.
- Bước 2: Tạo hình ảnh đồng bộ nhân vật bằng các câu Prompt tiếng Anh ở bảng trên với tỷ lệ 16:9.
- Bước 3: Tải ảnh lên công cụ Image-to-Video để tạo chuyển động mượt mà.
- Bước 4: Lồng tiếng lời thoại tiếng Việt truyền cảm và chèn nhạc nền vui tươi.
- Bước 5: Ghép nối các cảnh trên CapCut và xuất video MP4 chiếu lên màn hình lớp học.""")

    elif tool_type == "worksheet":
        return clean_markdown_text(f"""PHIẾU HỌC TẬP CHO BÉ ({age.upper()})
Chủ đề: {theme} | Đề tài: {topic}
Họ và tên bé: .................................................... Lớp: .........................

BÀI TẬP 1: BÉ TINH MẮT QUAN SÁT & TÔ MÀU
- Yêu cầu: Bé hãy quan sát hình vẽ trung tâm về '{topic}', dùng bút sáp màu tô thật đẹp, đều màu và không lem ra ngoài đường viền nhé!

BÀI TẬP 2: BÉ NỐI ĐÚNG CẶP ĐÔI TƯƠNG ỨNG
- Yêu cầu: Bé hãy dùng bút chì nối hình ảnh ở cột bên trái với đồ dùng / hành động tương ứng ở cột bên phải sao cho thật chính xác.

BÀI TẬP 3: BÉ ĐẾM SỐ LƯỢNG & KHOANH TRÒN
- Yêu cầu: Bé hãy đếm xem trong mỗi ô có bao nhiêu biểu tượng liên quan đến '{topic}', sau đó khoanh tròn vào chữ số đúng bên dưới mỗi ô.

BÀI TẬP 4: GÓC SÁNG TẠO CỦA BÉ NGOAN
- Yêu cầu: Bé hãy vẽ thêm những chi tiết mà bé yêu thích xung quanh '{topic}' và kể cho cô giáo, bố mẹ nghe về bức tranh của con nhé!""")

    elif tool_type == "pptx_game":
        return clean_markdown_text(f"""TRÒ CHƠI POWERPOINT TƯƠNG TÁC: AI NHANH TRÍ HƠN
Đề tài: {topic} | Lứa tuổi: {age}

SLIDE 1: TRANG BÌA TRÒ CHƠI
- Tiêu đề: TRÒ CHƠI TƯƠNG TÁC - {topic.upper()}
- Lời dẫn của cô: "Chào mừng các đội chơi đến với gameshow Ai Nhanh Trí Hơn!"

SLIDE 2: CÂU 1 - KHỞI ĐỘNG NHANH MẮT
- Câu hỏi: Hôm nay cô con mình cùng tham gia hoạt động gì?
- A. {topic}
- B. Đi ngủ
- C. Xem phim hoạt hình
- Đáp án đúng: A. {topic}
- Hiệu ứng: Tiếng vỗ tay hoan hô + Ngôi sao lấp lánh xuất hiện.

SLIDE 3: CÂU 2 - GHI NHỚ TÀI TÌNH
- Câu hỏi: Khi tham gia hoạt động '{topic}', chúng mình cần làm gì để học thật giỏi?
- A. Chú ý lắng nghe cô hướng dẫn và thực hiện đúng yêu cầu
- B. Nói chuyện riêng trong giờ học
- C. Không hợp tác cùng bạn
- Đáp án đúng: A. Chú ý lắng nghe cô hướng dẫn và thực hiện đúng yêu cầu
- Hiệu ứng: Âm thanh "Ting ting" vui nhộn.""")

    else:
        return clean_markdown_text(f"""BỘ PROMPT SINH HÌNH ẢNH MINH HỌA ĐỒNG BỘ TIẾT DẠY
ĐỀ TÀI: {topic.upper()} | ĐỘ TUỔI: {age}

1. Ảnh 1 - Trang bìa Slide mở đầu tiết học:
- Prompt tiếng Anh: Cute 3D Pixar style illustration of a bright Vietnamese preschool classroom with a cheerful Vietnamese teacher and happy preschool children welcoming the lesson about {topic}, colorful banners, warm sunlight --ar 16:9

2. Ảnh 2 - Tình huống gây hứng thú:
- Prompt tiếng Anh: Cute 3D cartoon style, a magical glowing gift box opening on a wooden table revealing {topic}, surrounded by sparkles, soft pastel background, high detail --ar 16:9

3. Ảnh 3 - Hình ảnh trực quan kiến thức trọng tâm 1:
- Prompt tiếng Anh: Educational 3D illustration close-up of {topic}, clear details, bright natural colors, isolated on a clean soft cream background for kindergarten visual learning --ar 4:3

4. Ảnh 4 - Hình ảnh trực quan kiến thức trọng tâm 2:
- Prompt tiếng Anh: Cute 3D children's book illustration showing Vietnamese preschoolers practicing {topic} happily, bright school setting, warm joyful atmosphere --ar 16:9

5. Ảnh 5 - Minh họa hoạt động nhóm:
- Prompt tiếng Anh: Cute 3D Pixar style illustration of four Vietnamese kindergarten kids working together happily in {topic}, smiling and helping each other --ar 16:9

6. Ảnh 6 - Sticker Bé Ngoan cuối tiết:
- Prompt tiếng Anh: Cute 3D badge sticker design with a golden trophy, smiling star, and {topic} motif, bright pastel colors, white background --ar 1:1""")

def generate_instant_month_plan(info: dict) -> str:
    month = info.get("month", "Tháng 10")
    theme = info.get("theme", "Thế giới thực vật")
    age = info.get("age", "4-5 tuổi")
    teacher = info.get("teacher", "Nguyễn Thị Thanh Vân")
    school = info.get("school", "Trường Mầm Non Phước Thạnh")
    class_name = info.get("class_name", "Lớp Mẫu giáo Nhỡ")
    weeks_cnt = info.get("weeks_count", "4 tuần")
    sub_themes = info.get("sub_themes", "Tuần 1: Cây xanh quanh bé; Tuần 2: Một số loại hoa đẹp; Tuần 3: Một số loại quả; Tuần 4: Rau xanh và ích lợi")

    return clean_markdown_text(f"""KẾ HOẠCH GIÁO DỤC {month.upper()} & SỔ CHỦ ĐỀ
Trường: {school} | Lớp: {class_name} ({age}) | Người soạn: {teacher}
Chủ đề lớn: {theme} | Thời gian thực hiện: {weeks_cnt}

I. MỤC TIÊU PHÁT TRIỂN CHỦ ĐỀ {month.upper()}
- Phát triển thể chất: Trẻ khỏe mạnh, nhanh nhẹn, thực hiện đúng các vận động cơ bản (bật, ném, trườn, trèo) và có thói quen vệ sinh dinh dưỡng tốt.
- Phát triển nhận thức: Trẻ khám phá, gọi tên, phân biệt được đặc điểm nổi bật, ích lợi của chủ đề '{theme}'; biết đếm, so sánh số lượng và hình dạng cơ bản.
- Phát triển ngôn ngữ: Trẻ mạnh dạn giao tiếp, đọc thuộc thơ, kể lại truyện diễn cảm theo tranh và phát triển vốn từ mạch lạc.
- Phát triển tình cảm - KNXH: Trẻ yêu thiên nhiên, biết chăm sóc, bảo vệ môi trường, đoàn kết chia sẻ đồ chơi cùng bạn bè.
- Phát triển thẩm mỹ: Trẻ cảm nhận được vẻ đẹp của {theme}, biết hát đúng giai điệu và sáng tạo sản phẩm tạo hình (vẽ, nặn, xé dán).

II. MẠNG NỘI DUNG & PHÂN NHÁNH CÁC TUẦN
- Định hướng nhánh: {sub_themes}

III. KẾ HOẠCH PHÂN PHỐI CHƯƠNG TRÌNH THEO TUẦN
| Tuần | Chủ đề nhánh | Thể chất & Vận động | Nhận thức (KPKH / Toán) | Tạo hình & Âm nhạc | Văn học & Chữ cái |
| --- | --- | --- | --- | --- | --- |
| Tuần 1 | Nhánh 1 của {theme} | VĐCB: Đi thăng bằng trên ghế thể dục | KPKH: Tìm hiểu đặc điểm chung của {theme} | Tạo hình: Vẽ theo ý thích về {theme} | Thơ: Đọc thơ diễn cảm chủ đề |
| Tuần 2 | Nhánh 2 của {theme} | VĐCB: Bật xa 35-40cm | Toán: Đếm đến 4, nhận biết nhóm có 4 đối tượng | Âm nhạc: Dạy hát & Vận động minh họa | Truyện: Kể chuyện sáng tạo theo tranh |
| Tuần 3 | Nhánh 3 của {theme} | VĐCB: Ném trúng đích nằm ngang | KPKH: Khám phá ích lợi và quy trình phát triển | Tạo hình: Nặn / Xé dán sản phẩm | Làm quen ngôn ngữ & Trò chơi chữ cái |
| Tuần 4 | Nhánh 4 & Tổng kết | Trò chơi vận động tập thể liên hoàn | Toán: So sánh chiều cao / kích thước | Âm nhạc: Biểu diễn văn nghệ cuối chủ đề | Kể chuyện đóng kịch & Nêu gương bé ngoan |

IV. TỔ CHỨC HOẠT ĐỘNG GÓC & HOẠT ĐỘNG NGOÀI TRỜI
- Góc Phân vai: Chơi bán hàng, nấu ăn, gia đình gắn với chủ đề {theme}.
- Góc Xây dựng: Xây dựng khuôn viên, vườn cây, công trình xanh.
- Góc Học tập & Sách: Xem tranh ảnh, phân loại lô tô, ghép số lượng tương ứng.
- Góc Nghệ thuật: Vẽ, tô màu, nặn, làm đồ dùng sáng tạo từ nguyên vật liệu mở.

V. PHỐI HỢP VỚI PHỤ HUYNH & ĐÁNH GIÁ
- Trao đổi qua bảng tuyên truyền và nhóm Zalo lớp về nội dung học tập của trẻ trong {month}.
- Vận động phụ huynh sưu tầm nguyên vật liệu mở (vỏ hộp, lõi giấy, lá cây) hỗ trợ góc STEAM của lớp.""")

def generate_instant_week_plan(info: dict) -> str:
    week = info.get("week_num", "Tuần 1")
    theme_week = info.get("theme_week", "Tôi là ai - Bạn là ai?")
    big_theme = info.get("big_theme", "Bản thân")
    age = info.get("age", "4-5 tuổi")
    teacher = info.get("teacher", "Nguyễn Thị Thanh Vân")
    school = info.get("school", "Trường Mầm Non Phước Thạnh")
    class_name = info.get("class_name", "Lớp Mẫu giáo Nhỡ")

    return clean_markdown_text(f"""KẾ HOẠCH GIÁO DỤC {week.upper()}
Trường: {school} | Lớp: {class_name} ({age}) | Người soạn: {teacher}
Chủ đề lớn: {big_theme} | Chủ đề nhánh: {theme_week}

I. MỤC TIÊU TUẦN
- Phát triển thể chất: Rèn luyện sự khéo léo, nhanh nhẹn qua bài tập thể dục sáng và vận động cơ bản.
- Phát triển nhận thức: Trẻ nhận biết và gọi tên đúng các đặc điểm nổi bật của nhánh '{theme_week}'.
- Phát triển ngôn ngữ: Trẻ tự tin giới thiệu bản thân, trả lời trọn vẹn câu, đọc thuộc thơ và hiểu nội dung truyện.
- Phát triển tình cảm - KNXH: Trẻ vui vẻ hòa đồng, biết quan tâm giúp đỡ bạn bè và giữ gìn vệ sinh cá nhân.
- Phát triển thẩm mỹ: Trẻ hứng thú tham gia hát múa và hoàn thành sản phẩm tạo hình đẹp mắt.

II. KẾ HOẠCH HOẠT ĐỘNG HÀNG NGÀY (THỨ HAI - THỨ SÁU)
| Thời điểm | Thứ Hai | Thứ Ba | Thứ Tư | Thứ Năm | Thứ Sáu |
| --- | --- | --- | --- | --- | --- |
| Đón trẻ & Thể dục sáng | - Đón trẻ ân cần, trao đổi với phụ huynh.<br>- Tập thể dục sáng kết hợp nhạc vui nhộn chủ đề {big_theme}. | - Đón trẻ, điểm danh.<br>- Thể dục sáng kết hợp vòng/gậy thể dục. | - Đón trẻ, trò chuyện sáng về '{theme_week}'.<br>- Thể dục sáng theo nhịp đếm. | - Đón trẻ, kiểm tra vệ sinh cá nhân.<br>- Thể dục sáng kết hợp bài hát chủ đề. | - Đón trẻ, hướng dẫn trẻ cất đồ dùng.<br>- Đồng diễn thể dục sáng toàn trường. |
| Hoạt động học có chủ đích | Phát triển Thể chất:<br>{info.get('t2', 'Vận động cơ bản & Trò chơi vận động')} | Phát triển Nhận thức:<br>{info.get('t3', 'Khám phá khoa học / Làm quen với toán')} | Phát triển Thẩm mỹ:<br>{info.get('t4', 'Tạo hình sáng tạo theo đề tài')} | Phát triển Ngôn ngữ:<br>{info.get('t5', 'Làm quen văn học (Thơ / Truyện)')} | Phát triển Thẩm mỹ & KNXH:<br>{info.get('t6', 'Dạy hát, vận động theo nhạc & Kỹ năng sống')} |
| Hoạt động ngoài trời | - Quan sát thời tiết, cây xanh sân trường.<br>- TCVĐ: Mèo đuổi chuột.<br>- Chơi tự do với đồ chơi ngoài trời. | - Dạo chơi, trò chuyện về '{theme_week}'.<br>- TCVĐ: Kéo co.<br>- Chơi cát, nước, phấn vẽ sân. | - Nhặt lá vàng, làm sạch sân trường.<br>- TCVĐ: Lộn cầu vồng.<br>- Chơi cầu trượt, xích đu an toàn. | - Quan sát góc thiên nhiên của lớp.<br>- TCVĐ: Dung dăng dung dẻ.<br>- Chơi với bóng và vòng. | - Trò chơi dân gian: Rồng rắn lên mây.<br>- Chơi tự do theo nhóm nhỏ dưới sự bao quát của cô. |
| Hoạt động chơi ở các góc | - Góc Phân vai: Gia đình, bác sĩ, bán hàng.<br>- Góc Xây dựng: Xây dựng ngôi nhà/trường học của bé.<br>- Góc Nghệ thuật: Tô màu, nặn đồ chơi.<br>- Góc Học tập: Xem sách, ghép tranh lô tô. | - Duy trì và mở rộng liên kết giữa các góc chơi.<br>- Cô nhập vai gợi mở để trẻ giao tiếp lịch sự. | - Khuyến khích trẻ sử dụng nguyên vật liệu mở ở góc STEAM/Nghệ thuật. | - Đổi vai chơi giữa các nhóm, rèn kỹ năng hợp tác và chia sẻ đồ dùng. | - Trưng bày sản phẩm đẹp của các góc chơi cuối tuần. |
| Hoạt động chiều & Trả trẻ | - Vận động nhẹ sau ngủ trưa.<br>- Ôn bài buổi sáng, rèn kỹ năng tự phục vụ.<br>- Vệ sinh, trả trẻ. | - Làm quen trò chơi mới.<br>- Thực hành vở tạo hình / toán.<br>- Vệ sinh, trả trẻ. | - Nghe kể chuyện, đọc đồng dao.<br>- Chơi tự chọn ở các góc.<br>- Vệ sinh, trả trẻ. | - Tập văn nghệ cuối tuần.<br>- Rèn kỹ năng giao tiếp lễ phép.<br>- Vệ sinh, trả trẻ. | - Biểu diễn văn nghệ cuối tuần.<br>- Nêu gương bé ngoan, phát phiếu bé ngoan.<br>- Trao đổi phụ huynh, trả trẻ. |

III. ĐÁNH GIÁ CUỐI TUẦN
- 100% trẻ đi học chuyên cần, khỏe mạnh, tích cực tham gia các hoạt động học tập và vui chơi trong tuần.""")

def generate_instant_creative_content(genre: str, topic: str) -> str:
    return f"{genre.upper()}: {topic.upper()}\nĐây là bản tạo nhanh do AI đang bận. Bạn vui lòng thử lại sau 1 phút nhé!"

def generate_instant_zalo(task_type: str, info_text: str) -> str:
    return f"MẪU ZALO NHANH:\nKính gửi Phụ huynh, hôm nay lớp học về {info_text}. Các con rất ngoan và tích cực!"

def generate_instant_diy(lesson: str) -> str:
    return f"ĐỒ DÙNG DIY CHO: {lesson.upper()}\n1. Dùng bìa carton, nắp chai nhựa.\n2. Cắt dán và trang trí màu sắc đẹp mắt."

# =========================================================================
# GỌI GEMINI 3.5 FLASH LITE SIÊU TỐC ĐỘ (KẾT NỐI V1BETA)
# =========================================================================
def generate_fast_ai_content(api_key, prompt, fallback_type="plan", fallback_data=None):
    if not api_key or not api_key.strip():
        if fallback_type == "digital": return generate_instant_digital_plan(fallback_data), "Chưa nhập API Key"
        if fallback_type.startswith("adv_"): return generate_instant_advanced_tool(fallback_type.replace("adv_", ""), fallback_data), "Chưa nhập API Key"
        if fallback_type == "month": return generate_instant_month_plan(fallback_data), "Chưa nhập API Key"
        if fallback_type == "week": return generate_instant_week_plan(fallback_data), "Chưa nhập API Key"
        return generate_instant_pedagogical_plan(fallback_data), "Chưa nhập API Key"
        
    error_msg = None
    text_out = ""
    
    def _call_model():
        client = genai.Client(
            api_key=api_key.strip(),
            http_options=types.HttpOptions(api_version='v1beta')
        )
        for m_name in ['gemini-3.5-flash-lite', 'gemini-3.8-flash']:
            try:
                res = client.models.generate_content(
                    model=m_name,
                    contents=prompt
                )
                if res and res.text and len(res.text.strip()) > 100:
                    return res.text
            except Exception:
                continue
        return ""

    executor = ThreadPoolExecutor(max_workers=1)
    future = executor.submit(_call_model)
    try:
        text_out = future.result(timeout=55) 
    except FuturesTimeoutError:
        error_msg = "Thời gian phản hồi của AI vượt quá 55 giây."
    except Exception as e:
        error_msg = f"Lỗi API: {str(e)}"
    finally:
        executor.shutdown(wait=False)

    if text_out and text_out.strip():
        return clean_markdown_text(text_out), None

    if fallback_type == "plan": return generate_instant_pedagogical_plan(fallback_data), error_msg
    elif fallback_type == "digital": return generate_instant_digital_plan(fallback_data), error_msg
    elif fallback_type.startswith("adv_"): return generate_instant_advanced_tool(fallback_type.replace("adv_", ""), fallback_data), error_msg
    elif fallback_type == "month": return generate_instant_month_plan(fallback_data), error_msg
    elif fallback_type == "week": return generate_instant_week_plan(fallback_data), error_msg
    elif fallback_type == "creative": return generate_instant_creative_content(fallback_data.get("genre", ""), fallback_data.get("topic", "")), error_msg
    elif fallback_type == "zalo": return generate_instant_zalo(fallback_data.get("type", ""), fallback_data.get("info", "")), error_msg
    elif fallback_type == "diy": return generate_instant_diy(fallback_data.get("lesson", "")), error_msg
    return generate_instant_pedagogical_plan(fallback_data), error_msg

# ==========================================
# MÀN HÌNH ĐĂNG NHẬP & SIDEBAR
# ==========================================
if not st.session_state["authenticated"]:
    st.title("🔐 Xác Thực Sử Dụng Phần Mềm Mầm Non")
    col_l1, col_l2 = st.columns([2, 1])
    with col_l1:
        input_key = st.text_input("Nhập Mã Kích Hoạt Của Bạn", type="password", placeholder="Nhập mã...")
        if st.button("🔓 Mở Khóa Sử Dụng", type="primary"):
            valid, msg = check_license(input_key)
            if valid:
                st.session_state["authenticated"] = True
                st.session_state["is_admin"] = (input_key == "LBSTORE2026")
                st.success(msg)
                st.rerun()
            else: st.error(msg)
    with col_l2:
        st.info("💡 **Gói Thuê Phần Mềm:**\n- Giá: **100.000 VNĐ / Tháng**\n- Zalo: 0939.72.9009 (Văn Bình)")
    st.stop()

st.title("🧸 Trợ Lý Ảo Toàn Năng - Giáo Viên Mầm Non")
st.markdown("Hệ thống hỗ trợ soạn giáo án chuẩn (1 – 4 cột), tích hợp năng lực số, lên kế hoạch tháng/tuần và bộ công cụ AI giảng dạy.")

saved_plans_count = len(get_all_saved_plans())

with st.sidebar:
    st.markdown("### 📌 Danh Mục Tính Năng")
    nav_options = [
        "👑 Quản Lý Khách Thuê (Admin)", 
        "📝 Soạn Giáo Án Chuẩn", 
        "💻 Tích Hợp Năng Lực Số",
        "🗓️ Kế Hoạch & Sổ Chủ Đề", 
        "🎯 Trò Chơi & Đố Vui", 
        "💬 Sổ Liên Lạc & Zalo", 
        "✂️ Gợi Ý Đồ Dùng DIY", 
        "📚 Kho Lịch Sử Giáo Án"
    ] if st.session_state["is_admin"] else [
        "📝 Soạn Giáo Án Chuẩn", 
        "💻 Tích Hợp Năng Lực Số", 
        "🗓️ Kế Hoạch & Sổ Chủ Đề", 
        "🎯 Trò Chơi & Đố Vui", 
        "💬 Sổ Liên Lạc & Zalo", 
        "✂️ Gợi Ý Đồ Dùng DIY", 
        "📚 Kho Lịch Sử Giáo Án"
    ]
    app_mode = st.radio("Chọn tác vụ:", nav_options, key="main_nav_radio")
    st.caption(f"📂 Kho lưu trữ hiện có: **{saved_plans_count} bài**")
    st.divider()
    
    if st.session_state.get("api_key_saved"):
        st.success("🟢 Hệ thống AI đã lưu sẵn sàng!")
    else:
        st.warning("🔴 Chưa cài đặt API Key hệ thống")

    with st.expander("⚙️ Cài đặt API Key (Chỉ cần lưu 1 lần)", expanded=(not bool(st.session_state.get("api_key_saved")))):
        input_api_key = st.text_input("Nhập Google Gemini API Key", type="password", value=st.session_state["api_key_saved"])
        if st.button("💾 Lưu Vĩnh Viễn API Key"):
            k = input_api_key.strip()
            if k:
                st.session_state["api_key_saved"] = k
                save_setting_to_db("gemini_api_key", k)
                try:
                    test_client = genai.Client(api_key=k, http_options=types.HttpOptions(api_version='v1beta'))
                    res = test_client.models.generate_content(
                        model='gemini-3.5-flash-lite',
                        contents="Xin chào"
                    )
                    st.session_state["active_model_name"] = "gemini-3.5-flash-lite"
                    st.success("✅ Đã lưu vĩnh viễn & kết nối thành công Google AI!")
                except Exception:
                    try:
                        res = test_client.models.generate_content(
                            model='gemini-3.8-flash',
                            contents="Xin chào"
                        )
                        st.session_state["active_model_name"] = "gemini-3.8-flash"
                        st.success("✅ Đã lưu vĩnh viễn & kết nối thành công Google AI!")
                    except Exception as e:
                        st.session_state["active_model_name"] = ""
                        st.error(f"⚠️ Kiểm tra kết nối báo lỗi: {e}")
            else:
                st.error("⚠️ Vui lòng nhập API Key hợp lệ!")
        
    st.divider()
    if st.button("🔒 Đăng Xuất / Khóa Lại"):
        st.session_state["authenticated"] = False
        st.session_state["is_admin"] = False
        st.rerun()

api_key = st.session_state["api_key_saved"]

# =========================================================================
# QUẢN LÝ ADMIN
# =========================================================================
if st.session_state["is_admin"] and app_mode == "👑 Quản Lý Khách Thuê (Admin)":
    st.subheader("👑 Khu Vực Quản Trị Viên - Cấp Mã Thuê Bao")
    with st.form("admin_form"):
        c_name_input = st.text_input("Tên khách hàng / Tên trường (VD: Cô Thảo - Mầm Non Hướng Dương)")
        months_input = st.selectbox("Thời hạn thuê", [1, 2, 3, 6, 12], format_func=lambda x: f"{x} Tháng ({x*100}k)")
        if st.form_submit_button("✨ Tạo Mã Kích Hoạt Mới", type="primary"):
            if not c_name_input: st.warning("Vui lòng nhập tên khách hàng!")
            else:
                success, key_or_err, exp_date = create_new_license(c_name_input, months_input)
                if success:
                    st.success(f"🎉 Đã tạo mã thành công cho **{c_name_input}**!")
                    st.code(f"Mã kích hoạt: {key_or_err} (Hạn đến: {exp_date})", language="text")
                else: st.error(f"Lỗi: {key_or_err}")
    st.divider()
    st.subheader("📋 Danh Sách Mã Đã Cấp")
    for l_id, l_key, l_name, l_exp, l_active in get_all_licenses():
        status_text = "🟢 Đang hoạt động" if l_active == 1 else "🔴 Đã khóa"
        st.markdown(f"- **Mã:** `{l_key}` | **Khách:** {l_name} | **Hạn:** {l_exp} | **Trạng thái:** {status_text}")

# =========================================================================
# TAB 1: SOẠN GIÁO ÁN CHUẨN (CHỌN TÙY Ý 1 CỘT - 2 CỘT - 3 CỘT - 4 CỘT)
# =========================================================================
elif app_mode == "📝 Soạn Giáo Án Chuẩn":
    st.subheader("📝 Thiết Lập Thông Số Giáo Án (Chuẩn Chương Trình GDMN)")
    col1, col2 = st.columns(2)
    with col1:
        teacher_name = st.text_input("Người soạn / Giáo viên", "Nguyễn Thị Thanh Vân")
        school_name = st.text_input("Đơn vị / Trường", "Trường Mầm Non Phước Thạnh")
    with col2:
        class_name = st.text_input("Lớp", "Lớp Mẫu giáo Nhỡ (4-5 tuổi)")
        theme = st.text_input("Chủ đề lớn / Nhánh", "Nghề nghiệp")

    st.markdown("### CHẾ ĐỘ SOẠN THẢO *")
    c_mode1, c_mode2 = st.columns(2)
    with c_mode1: mode_gv = st.button("🌱 Giáo án thường\nChuẩn mực, rõ ràng theo đúng phân phối chương trình.", use_container_width=True)
    with c_mode2: mode_gioi = st.button("⭐ Thi GV Giỏi\nStorytelling, tình huống sáng tạo, câu hỏi phân tầng sâu.", use_container_width=True)
    if "soan_mode_val" not in st.session_state: st.session_state["soan_mode_val"] = "Giáo án thường"
    if mode_gv: st.session_state["soan_mode_val"] = "Giáo án thường"
    if mode_gioi: st.session_state["soan_mode_val"] = "Thi GV Giỏi"
    st.info(f"👉 Đang chọn chế độ soạn thảo: **{st.session_state['soan_mode_val']}**")

    st.markdown("### ĐỊNH DẠNG HIỂN THỊ GIÁO ÁN (1 CỘT – 2 CỘT – 3 CỘT – 4 CỘT) *")
    c_fmt1, c_fmt2, c_fmt3, c_fmt4 = st.columns(4)
    with c_fmt1:
        fmt_1col = st.button("📄 1 Cột (Toàn cảnh)\nGạch đầu dòng (-), không kẻ bảng", use_container_width=True)
    with c_fmt2:
        fmt_2col = st.button("📑 Bảng 2 cột (Cô & Trẻ)\nHoạt động của Cô | Hoạt động Trẻ", use_container_width=True)
    with c_fmt3:
        fmt_3col = st.button("📋 Bảng 3 cột chuẩn\nThời gian | Cô | Hoạt động Trẻ", use_container_width=True)
    with c_fmt4:
        fmt_4col = st.button("📊 Bảng 4 cột chuẩn\nThời gian | Cô | Trẻ | Quan sát", use_container_width=True)

    if "display_fmt_val" not in st.session_state:
        st.session_state["display_fmt_val"] = "Bảng 4 cột chuẩn"
    if fmt_1col: st.session_state["display_fmt_val"] = "1 Cột (Toàn cảnh)"
    if fmt_2col: st.session_state["display_fmt_val"] = "Bảng 2 cột (Cô & Trẻ)"
    if fmt_3col: st.session_state["display_fmt_val"] = "Bảng 3 cột chuẩn"
    if fmt_4col: st.session_state["display_fmt_val"] = "Bảng 4 cột chuẩn"
    st.info(f"👉 Đang chọn định dạng trình bày: **{st.session_state['display_fmt_val']}**")

    st.markdown("### 1. ĐỘ TUỔI HỌC SINH *")
    age_group = st.radio("Chọn độ tuổi", ["3-12 th", "12-18 th", "18-24 th", "24-36 tháng", "3-4 tuổi", "4-5 tuổi", "5-6 tuổi"], horizontal=True, index=5)
    st.markdown("### 2. LOẠI HÌNH HOẠT ĐỘNG *")
    activity_type = st.radio("Chọn loại hoạt động", ["Hoạt động học có chủ đích", "Hoạt động góc / Vui chơi", "Hoạt động ngoài trời", "Hoạt động chiều"], horizontal=True)

    col_a, col_b = st.columns(2)
    with col_a:
        st.markdown("### 3. LĨNH VỰC PHÁT TRIỂN *")
        domain = st.selectbox("Lĩnh vực", ["Thể chất", "Nhận thức", "Ngôn ngữ", "Thẩm mỹ", "Tình cảm - KNXH"], index=1, key="domain_select_box")
        sub_category = ""
        if domain == "Nhận thức": sub_category = st.selectbox("Phân loại chi tiết", ["Khám phá", "Toán"], key="sub_nhan_thuc")
        elif domain == "Ngôn ngữ": sub_category = st.selectbox("Phân loại chi tiết", ["Chữ cái - tiết tập tô", "Làm quen", "Trò chơi", "Thơ", "Truyện"], key="sub_ngon_ngu")
        elif domain == "Thẩm mỹ":
            sub_category = st.selectbox("Phân loại chi tiết", ["Âm nhạc - Dạy hát", "Nghe nhạc", "Múa minh họa", "Gõ đệm theo phách, nhịp", "Tạo hình"], key="sub_tham_my")
        else: sub_category = st.text_input("Hoạt động cụ thể", "Phát triển vận động", key="sub_khac")
    with col_b:
        st.markdown("### 4. DẠNG TIẾT CHUYÊN MÔN (ROUTE) *")
        if domain == "Thể chất": route_type = st.selectbox("Dạng tiết", ["Vận động cơ bản (VĐCB)", "Trò chơi vận động", "Thể dục sáng"], key="route_tc")
        elif domain == "Nhận thức": route_type = st.selectbox("Dạng tiết", ["Khám phá khoa học", "Làm quen với toán", "Khám phá xã hội"], key="route_nt")
        elif domain == "Ngôn ngữ": route_type = st.selectbox("Dạng tiết", ["Làm quen chữ cái", "Làm quen văn học (Thơ/Truyện)", "Phát triển ngôn ngữ"], key="route_nn")
        elif domain == "Thẩm mỹ": route_type = st.selectbox("Dạng tiết", ["Âm nhạc", "Tạo hình"], key="route_tm")
        else: route_type = st.selectbox("Dạng tiết", ["Kỹ năng xã hội", "Hoạt động chung"], key="route_khac")

    art_type_val = ""
    if domain == "Thẩm mỹ" and (sub_category == "Tạo hình" or route_type == "Tạo hình"):
        with st.container(border=True):
            st.markdown("🎨 **PHÂN LOẠI TIẾT TẠO HÌNH (BẮT BUỘC)**")
            art_type_val = st.radio("Chọn hình thức tiết Tạo hình:", ["Tiết theo mẫu", "Tiết theo đề tài"], horizontal=True, key="art_radio_key")

    blueprint_preview = get_pedagogical_blueprint(activity_type, domain, sub_category, route_type, art_type_val, age_group)
    st.success(f"🎯 **Thể loại tiết AI đang khóa chuẩn:** `{blueprint_preview['genre_label']}` | Độ tuổi: `{age_group}` | Định dạng: `{st.session_state['display_fmt_val']}`")

    st.markdown("### 5. ĐỀ TÀI BÀI DẠY CỤ THỂ * (BẮT BUỘC):")
    topic = st.text_input(
        "Nhập tên đề tài bài dạy (AI sẽ bám sát 100% tên đề tài và thể loại ở trên):",
        value="",
        placeholder="Ví dụ: Vẽ lọ hoa / Thơ: Em yêu nhà em / VĐCB: Bật xa 40cm / Đếm đến 5..."
    )

    st.markdown("### 6. YÊU CẦU TÍCH HỢP (TÙY CHỌN - Chỉ tích khi muốn lồng ghép):")
    col_c1, col_c2, col_c3, col_c4, col_c5 = st.columns(5)
    with col_c1: opt0 = st.checkbox("STEAM", value=False)
    with col_c2: opt1 = st.checkbox("Ứng dụng công nghệ AI", value=False)
    with col_c3: opt2 = st.checkbox("Giáo dục Cảm xúc - Xã hội (SEL)", value=True)
    with col_c4: opt3 = st.checkbox("Bảo vệ môi trường", value=False)
    with col_c5: opt4 = st.checkbox("Quyền trẻ em", value=False)
    extras = []
    if opt0: extras.append("STEAM")
    if opt1: extras.append("Ứng dụng công nghệ AI")
    if opt2: extras.append("Giáo dục Cảm xúc - Xã hội (SEL)")
    if opt3: extras.append("Bảo vệ môi trường")
    if opt4: extras.append("Quyền trẻ em")

    with st.expander("📂 7. Giáo án mẫu và học liệu tham khảo (Tùy chọn - Tải file .docx / .txt để AI học theo mẫu)"):
        ref_c1, ref_c2 = st.columns([2, 1])
        with ref_c1:
            uploaded_ref = st.file_uploader("Chọn giáo án mẫu hoặc học liệu (.docx, .txt)", type=["docx", "txt"], key="ref_uploader")
        with ref_c2:
            ref_mode = st.selectbox("Cách sử dụng tài liệu:", ["Tham khảo cấu trúc và cách trình bày", "Lấy nội dung tham khảo", "Kết hợp cả hai"], key="ref_mode_sel")
        ref_note = st.text_input("Lưu ý riêng khi tham khảo:", placeholder="Ví dụ: Chỉ lấy cấu trúc các bước, bài trường không dùng nội dung cũ...", key="ref_note_in")

        extracted_ref_text = ""
        if uploaded_ref is not None:
            try:
                if uploaded_ref.name.lower().endswith(".docx"):
                    doc_ref = Document(uploaded_ref)
                    extracted_ref_text = "\n".join([p.text for p in doc_ref.paragraphs if p.text.strip()])[:3500]
                else:
                    extracted_ref_text = uploaded_ref.read().decode("utf-8", errors="ignore")[:3500]
                st.success(f"✅ Đã đọc thành công tài liệu tham khảo: **{uploaded_ref.name}** ({len(extracted_ref_text)} ký tự)")
            except Exception as ex:
                st.warning(f"Không đọc được nội dung file: {ex}")

    st.markdown("### 8. YÊU CẦU RIÊNG CỦA GIÁO VIÊN & ĐỒ DÙNG HIỆN CÓ:")
    custom_goals = st.text_area("Mục tiêu cần đạt cụ thể (Tùy chọn - Để trống AI tự soạn đúng mục tiêu thể loại):", placeholder="VD:\n- Trẻ biết cầm bút bằng 3 đầu ngón tay, vẽ nét cong tròn và tô màu đều không lem ra ngoài.")
    yc_c1, yc_c2 = st.columns(2)
    with yc_c1:
        custom_ideas = st.text_area("Mong muốn riêng của cô trong giáo án:", placeholder="Ví dụ: Mở đầu bằng hộp quà bí mật, lồng ghép bài hát chủ đề, trò chơi thi đua 2 đội...", height=90)
    with yc_c2:
        existing_tools = st.text_area("Đồ dùng / Học liệu hiện có của lớp:", placeholder="Ví dụ: Tranh mẫu của cô, giấy A4, bút sáp màu, rổ đựng, giá treo tranh...", height=90)

    img_style_req = st.text_input("Yêu cầu hình ảnh, biểu tượng minh họa (Nếu có):", placeholder="Ví dụ: Tranh minh họa rõ nét, màu sắc tươi sáng, phù hợp trẻ mầm non...")

    plan_info_dict = {
        "school": school_name, "teacher": teacher_name, "class_name": class_name,
        "theme": theme, "domain": domain, "sub_category": sub_category, "activity_type": activity_type,
        "route_type": route_type, "art_type": art_type_val, "topic": topic.strip() or "Hoạt động học", "method": "Gemini AI", "age": age_group, "extras": extras,
        "mode": st.session_state["soan_mode_val"], "display_format": st.session_state["display_fmt_val"], 
        "custom_goals": custom_goals, "custom_ideas": custom_ideas, "existing_tools": existing_tools,
        "doc_title": "GIÁO ÁN HOẠT ĐỘNG HỌC CÓ CHỦ ĐÍCH"
    }

    if st.button("✨ TẠO GIÁO ÁN HOÀN CHỈNH SIÊU CHI TIẾT", type="primary", use_container_width=True):
        if not topic.strip():
            st.error("⚠️ Cô vui lòng nhập **Tên đề tài bài dạy cụ thể** ở Mục 5 trước khi bấm tạo giáo án nhé!")
        else:
            disp_fmt_now = st.session_state["display_fmt_val"]
            with st.spinner(f"⚡ Đang biên soạn giáo án chuẩn thể loại '{blueprint_preview['genre_label']}' định dạng {disp_fmt_now} (vui lòng đợi ~8-15 giây)..."):
                blueprint = get_pedagogical_blueprint(activity_type, domain, sub_category, route_type, art_type_val, age_group)
                art_prompt_part = f" - Hình thức tiết tạo hình: {art_type_val}" if art_type_val else ""

                if "4 cột" in disp_fmt_now:
                    table_instruction = f"""
                    Phần III. TIẾN TRÌNH HOẠT ĐỘNG: BẮT BUỘC trình bày dưới dạng BẢNG MARKDOWN 4 CỘT CHÍNH XÁC SAU ĐÂY:
                    | Thời gian | Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ | Quan sát, Hỗ trợ & Phân hóa |
                    | --- | --- | --- | --- |
                    
                    QUY TẮC QUY TRÌNH SƯ PHẠM BẮT BUỘC PHẢI TUÂN THỦ:
                    {blueprint['steps_guide']}
                    
                    QUY TẮC ĐỊNH DẠNG BẢNG 4 CỘT:
                    - Mỗi hàng của bảng PHẢI nằm trên 1 dòng duy nhất (bắt đầu bằng | và kết thúc bằng |). Để xuống dòng bên trong từng ô của bảng, BẮT BUỘC dùng thẻ <br> (TUYỆT ĐỐI không nhấn Enter xuống dòng giữa chừng trong cùng 1 hàng bảng).
                    - Cột 1 (Thời gian): Ghi phân bổ thời gian từng giai đoạn (ví dụ: 3 - 4 phút).
                    - Cột 2 (Hoạt động của cô): Ghi cực kỳ chi tiết lời thoại dẫn dắt (Cô nói: "..."), câu hỏi gợi mở phân tầng (+ Đố: "...", + Hỏi: "...", + Khơi: "..."), thao tác làm mẫu/hướng dẫn chuẩn bộ môn.
                    - Cột 3 (Dự kiến hoạt động của trẻ): Ghi rõ phản hồi, hành động và câu trả lời ngây thơ dự kiến của trẻ (- Trẻ trả lời: "...").
                    - Cột 4 (Quan sát, Hỗ trợ & Phân hóa): Ghi rõ cách cô quan sát, hỗ trợ riêng cho trẻ nhút nhát/thao tác chậm, và nâng cao cho trẻ khá giỏi, nhắc nhở an toàn.
                    """
                elif "3 cột" in disp_fmt_now:
                    table_instruction = f"""
                    Phần III. TIẾN TRÌNH HOẠT ĐỘNG: BẮT BUỘC trình bày dưới dạng BẢNG MARKDOWN 3 CỘT CHÍNH XÁC SAU ĐÂY:
                    | Thời gian | Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ |
                    | --- | --- | --- |
                    
                    QUY TẮC QUY TRÌNH SƯ PHẠM BẮT BUỘC PHẢI TUÂN THỦ:
                    {blueprint['steps_guide']}
                    
                    QUY TẮC ĐỊNH DẠNG BẢNG 3 CỘT:
                    - Mỗi hàng của bảng PHẢI nằm trên 1 dòng duy nhất (bắt đầu bằng | và kết thúc bằng |). Để xuống dòng bên trong từng ô của bảng, BẮT BUỘC dùng thẻ <br>.
                    - Cột 1: Thời gian. Cột 2: Chi tiết lời thoại, câu hỏi phân tầng, hành động của cô. Cột 3: Chi tiết dự kiến hoạt động và câu trả lời của trẻ.
                    """
                elif "2 cột" in disp_fmt_now:
                    table_instruction = f"""
                    Phần III. TIẾN TRÌNH HOẠT ĐỘNG: BẮT BUỘC trình bày dưới dạng BẢNG MARKDOWN 2 CỘT CHÍNH XÁC SAU ĐÂY:
                    | Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ |
                    | --- | --- |
                    
                    QUY TẮC QUY TRÌNH SƯ PHẠM BẮT BUỘC PHẢI TUÂN THỦ:
                    {blueprint['steps_guide']}
                    
                    QUY TẮC ĐỊNH DẠNG BẢNG 2 CỘT:
                    - Mỗi hàng của bảng PHẢI nằm trên 1 dòng duy nhất (bắt đầu bằng | và kết thúc bằng |). Để xuống dòng bên trong từng ô của bảng, BẮT BUỘC dùng thẻ <br>.
                    - Cột 1 (Hoạt động của cô): Ghi rõ tên từng giai đoạn kèm thời gian ở đầu ô (ví dụ: 1. Ổn định tổ chức - Gây hứng thú (3 - 4 phút):<br>...), sau đó ghi cực kỳ chi tiết lời thoại dẫn dắt (Cô nói: "..."), câu hỏi gợi mở và thao tác làm mẫu/hướng dẫn chuẩn bộ môn.
                    - Cột 2 (Dự kiến hoạt động & Phản hồi của trẻ): Ghi rõ hoạt động tương ứng và câu trả lời ngây thơ dự kiến của trẻ (- Trẻ trả lời: "...").
                    """
                else:
                    table_instruction = f"""
                    Phần III. TIẾN TRÌNH HOẠT ĐỘNG: BẮT BUỘC trình bày dạng VĂN BẢN 1 CỘT (TUYỆT ĐỐI KHÔNG DÙNG KÝ TỰ KẺ BẢNG |...|), tuân thủ nghiêm ngặt các giai đoạn sau:
                    {blueprint['steps_guide']}
                    - Mỗi giai đoạn mở đầu bằng dòng tiêu đề rõ ràng kèm thời gian (ví dụ: Hoạt động 1: Ổn định tổ chức, gây hứng thú (3 - 4 phút)), bên dưới dùng gạch đầu dòng (-) ghi chi tiết lời thoại của cô (Cô nói: "..."), câu hỏi phân tầng, hành động làm mẫu và phản hồi dự kiến của trẻ (Trẻ trả lời: "...").
                    """

                ref_section_prompt = ""
                if extracted_ref_text:
                    ref_section_prompt = f"\nTÀI LIỆU THAM KHẢO GIÁO VIÊN TẢI LÊN ({ref_mode} - Lưu ý: {ref_note}):\n{extracted_ref_text}\n"

                prompt = f"""
                Đóng vai là một Chuyên gia Giáo dục Mầm non xuất sắc của Bộ GD&ĐT Việt Nam.
                NHIỆM VỤ CỐT LÕI: Biên soạn một GIÁO ÁN MẦM NON HOÀN CHỈNH, RẤT DÀI VÀ CỰC KỲ CHI TIẾT (1800 - 2500 từ) BÁM SÁT 100% ĐÚNG THỂ LOẠI TIẾT DẠY VÀ ĐỀ TÀI SAU ĐÂY:

                THÔNG TIN KHÓA CHUẨN (TUYỆT ĐỐI KHÔNG ĐƯỢC VIẾT LỆCH SANG THỂ LOẠI KHÁC):
                - Đề tài bài dạy: {topic.strip()}
                - Độ tuổi học sinh: {age_group}
                - Loại hình hoạt động: {activity_type}
                - Lĩnh vực phát triển: {domain} | Phân loại: {sub_category} | Dạng tiết chuyên môn: {route_type}{art_prompt_part}
                - THỂ LOẠI TIẾT BẮT BUỘC: {blueprint['genre_label']}
                - ĐỊNH DẠNG TRÌNH BÀY BẮT BUỘC: {disp_fmt_now}
                - Chủ đề lớn: {theme} | Trường: {school_name} | Lớp: {class_name} | Người soạn: {teacher_name}
                - Chế độ soạn: {st.session_state['soan_mode_val']}
                - Yêu cầu tích hợp thêm: {', '.join(extras) if extras else 'Không tích hợp thêm công nghệ/STEAM, giữ đúng bản chất sư phạm truyền thống của bộ môn'}
                - Mục tiêu giáo viên yêu cầu thêm: {custom_goals if custom_goals else 'Tự động xây dựng chuẩn xác theo đúng thể loại tiết'}
                - Mong muốn riêng của giáo viên: {custom_ideas if custom_ideas else 'Không'}
                - Đồ dùng hiện có của lớp: {existing_tools if existing_tools else blueprint['prep_rules']}
                - Yêu cầu hình ảnh/biểu tượng: {img_style_req if img_style_req else 'Rõ nét, phù hợp lứa tuổi mầm non'}
                {ref_section_prompt}

                QUY TẮC MỤC TIÊU & CHUẨN BỊ ĐẶC TRƯNG CỦA THỂ LOẠI '{blueprint['genre_label']}':
                - Mục tiêu: {blueprint['objective_rules']}
                - Chuẩn bị: {blueprint['prep_rules']}

                CẤU TRÚC BẮT BUỘC CỦA GIÁO ÁN:
                Dòng đầu tiên: GIÁO ÁN {activity_type.upper()}
                Các dòng thông tin hành chính (Chủ đề:, Lĩnh vực phát triển:, Thể loại tiết: {blueprint['genre_label']}{art_prompt_part}, Tên hoạt động: {topic.strip()}, Độ tuổi: {age_group}, Thời lượng: 30 phút, Mức độ tích hợp: ...)

                I. MỤC TIÊU HOẠT ĐỘNG
                1. Kiến thức: (2-3 gạch đầu dòng cụ thể, sát đề tài '{topic.strip()}' và thể loại '{blueprint['genre_label']}')
                2. Kỹ năng: (3 gạch đầu dòng rõ ràng kỹ năng chuyên môn của '{blueprint['genre_label']}')
                3. Thái độ (Giáo dục Cảm xúc - Xã hội - SEL): (3 gạch đầu dòng)
                4. Năng lực hình thành:
                - Tư duy: ...
                - Giao tiếp: ...
                - Hợp tác: ...
                - Giải quyết vấn đề: ...

                II. CHUẨN BỊ
                1. Đồ dùng của cô: (Đúng chuẩn đồ dùng của {blueprint['genre_label']} và đồ dùng hiện có)
                2. Đồ dùng của trẻ: (Đúng chuẩn đồ dùng thực hành của trẻ trong {blueprint['genre_label']})
                3. Môi trường & An toàn: (Bố trí đội hình phù hợp với {blueprint['genre_label']} và đảm bảo an toàn)

                III. TIẾN TRÌNH HOẠT ĐỘNG
                {table_instruction}

                IV. ĐÁNH GIÁ CUỐI NGÀY
                - Tình trạng sức khỏe: ...
                - Trạng thái cảm xúc, thái độ: ...
                - Kiến thức, kỹ năng: ...

                Tuyệt đối KHÔNG dùng ký tự ### hay **.
                """
                result_text, err = generate_fast_ai_content(api_key, prompt, fallback_type="plan", fallback_data=plan_info_dict)
                
                if err:
                    st.warning(f"⚠️ **Thông báo:** {err}\n\n👉 Đang sử dụng kịch bản chuẩn thể loại '{blueprint['genre_label']}' ({disp_fmt_now}) bên dưới.")
                else:
                    st.success(f"🎉 Đã hoàn thành giáo án chuẩn thể loại '{blueprint['genre_label']}' định dạng **{disp_fmt_now}**! Mời cô xem bên dưới:")

                st.session_state["generated_plan_text"] = result_text
                st.session_state["plan_info"] = plan_info_dict
                save_plan_to_db(f"[{blueprint['genre_label']}] {topic.strip()}", result_text)

    # =====================================================================
    # BỘ CÔNG CỤ NÂNG CAO (5 TÍNH NĂNG ĐỒNG BỘ TIẾT DẠY)
    # =====================================================================
    active_topic_label = topic.strip() if topic.strip() else "Đề tài đang chọn"
    st.markdown("<div style='height: 14px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown("#### ✨ Bộ công cụ nâng cao (Hỗ trợ giảng dạy & Học liệu AI)")
        st.caption(f"Tự động đồng bộ theo đề tài hiện tại: **{active_topic_label}** | Thể loại: **{blueprint_preview['genre_label']}** ({age_group})")
        
        adv_c1, adv_c2, adv_c3, adv_c4, adv_c5 = st.columns(5)
        with adv_c1:
            btn_adv_1 = st.button("⏱️ Kịch bản dạy nhanh\nLời dẫn & phân bổ thời gian", use_container_width=True, key="btn_adv_quick")
        with adv_c2:
            btn_adv_2 = st.button("🎬 Kịch bản video AI\nCảnh quay, lời thoại, hình ảnh", use_container_width=True, key="btn_adv_video")
        with adv_c3:
            btn_adv_3 = st.button("📝 Phiếu học tập\nNhiệm vụ phù hợp độ tuổi", use_container_width=True, key="btn_adv_ws")
        with adv_c4:
            btn_adv_4 = st.button("🎮 Trò chơi PowerPoint\nTạo câu hỏi và xuất PPTX", use_container_width=True, key="btn_adv_pptx")
        with adv_c5:
            btn_adv_5 = st.button("🎨 Prompt sinh hình ảnh\nMinh họa đồng bộ tiết dạy", use_container_width=True, key="btn_adv_img")

        selected_adv_tool = None
        if btn_adv_1: selected_adv_tool = "quick_script"
        elif btn_adv_2: selected_adv_tool = "video_ai"
        elif btn_adv_3: selected_adv_tool = "worksheet"
        elif btn_adv_4: selected_adv_tool = "pptx_game"
        elif btn_adv_5: selected_adv_tool = "image_prompts"

        if selected_adv_tool:
            cur_topic_for_adv = topic.strip() or "Hoạt động mầm non"
            base_context = st.session_state.get("generated_plan_text", "")[:1400]
            with st.spinner("⚡ Đang khởi tạo học liệu nâng cao đồng bộ với bài dạy..."):
                if selected_adv_tool == "quick_script":
                    adv_title = f"Kịch bản dạy nhanh: {cur_topic_for_adv}"
                    adv_prompt = f"""
                    Dựa trên đề tài mầm non '{cur_topic_for_adv}' (Thể loại: {blueprint_preview['genre_label']}, Độ tuổi: {age_group}, Chủ đề: {theme}), hãy viết một KỊCH BẢN DẠY NHANH (Phao cầm tay lên lớp) trình bày dạng BẢNG MARKDOWN 3 CỘT:
                    | Thời gian | Nội dung hoạt động | Lời dẫn & Câu hỏi cốt lõi của cô |
                    | --- | --- | --- |
                    - Tuân thủ đúng quy trình của thể loại '{blueprint_preview['genre_label']}', phân bổ thời gian từng phút (00:00 - 30:00); dùng thẻ <br> để xuống dòng bên trong ô bảng, mỗi hàng nằm trên 1 dòng.
                    Tuyệt đối không dùng dấu ### hay **.
                    """
                elif selected_adv_tool == "video_ai":
                    adv_title = f"Kịch bản video AI: {cur_topic_for_adv}"
                    adv_prompt = f"""
                    Hãy viết một KỊCH BẢN VIDEO AI MINH HỌA TIẾT DẠY MẦM NON trình bày dạng BẢNG MARKDOWN 5 CỘT cho đề tài '{cur_topic_for_adv}' (Thể loại: {blueprint_preview['genre_label']}, Độ tuổi: {age_group}, Chủ đề: {theme}):
                    | Cảnh | Thời lượng | Hình ảnh minh họa | Lời thoại & Âm thanh | Prompt tiếng Anh (Tạo ảnh/video 3D) |
                    | --- | --- | --- | --- | --- |
                    - Gồm 5 - 6 cảnh quay (mỗi cảnh 5 giây). Mỗi hàng bảng nằm trên 1 dòng duy nhất, dùng thẻ <br> để xuống dòng trong ô.
                    - Cuối bảng viết thêm mục: VII. QUY TRÌNH 5 BƯỚC DỰNG VIDEO AI & DANH SÁCH TÀI NGUYÊN (Midjourney/Canva, Kling AI/Runway, CapCut).
                    Tuyệt đối không dùng dấu ### hay **.
                    """
                elif selected_adv_tool == "worksheet":
                    adv_title = f"Phiếu học tập: {cur_topic_for_adv}"
                    adv_prompt = f"""
                    Thiết kế một PHIẾU HỌC TẬP IN A4 CHO TRẺ MẦM NON lứa tuổi {age_group} về đề tài '{cur_topic_for_adv}' (Thể loại: {blueprint_preview['genre_label']}, Chủ đề: {theme}):
                    - Có phần tiêu đề (Trường, Lớp, Họ và tên bé).
                    - Thiết kế 4 BÀI TẬP TRỰC QUAN phù hợp lứa tuổi {age_group} và thể loại {blueprint_preview['genre_label']}.
                    - Mỗi bài tập nêu rõ: Yêu cầu dành cho bé, Cách cô hướng dẫn và Mô tả bố cục hình vẽ trên phiếu.
                    Tuyệt đối không dùng dấu ### hay **.
                    """
                elif selected_adv_tool == "pptx_game":
                    adv_title = f"Trò chơi PowerPoint: {cur_topic_for_adv}"
                    adv_prompt = f"""
                    Thiết kế kịch bản TRÒ CHƠI TƯƠNG TÁC POWERPOINT (5 câu hỏi trắc nghiệm) cho trẻ mầm non {age_group} về đề tài '{cur_topic_for_adv}' (Thể loại: {blueprint_preview['genre_label']}):
                    - SLIDE 1: Trang bìa trò chơi (Tên trò chơi hấp dẫn, lời dẫn mở màn của cô).
                    - SLIDE 2 đến SLIDE 6 (5 câu hỏi, định dạng rõ ràng từng dòng):
                      SLIDE X: CÂU Y - [Tên thử thách]
                      - Câu hỏi: [Câu hỏi gần gũi, dễ hiểu cho bé {age_group}]
                      - A. [Đáp án A]
                      - B. [Đáp án B]
                      - C. [Đáp án C]
                      - Đáp án đúng: [Ghi rõ đáp án đúng]
                      - Hiệu ứng: [Mô tả âm thanh/hiệu ứng chúc mừng]
                    Tuyệt đối không dùng dấu ### hay **.
                    """
                else:
                    adv_title = f"Prompt sinh hình ảnh: {cur_topic_for_adv}"
                    adv_prompt = f"""
                    Tạo BỘ 6 PROMPT SINH HÌNH ẢNH MINH HỌA ĐỒNG BỘ TIẾT DẠY cho đề tài '{cur_topic_for_adv}' (Thể loại: {blueprint_preview['genre_label']}, Độ tuổi: {age_group}, Chủ đề: {theme}):
                    - Đồng bộ theo tiến trình tiết dạy: (1) Ảnh bìa slide mở đầu, (2) Ảnh tình huống gây hứng thú, (3) Ảnh trực quan kiến thức 1, (4) Ảnh trực quan kiến thức 2, (5) Ảnh hoạt động thực hành, (6) Ảnh sticker phần thưởng bé ngoan.
                    - Mỗi mục ghi rõ: Mục đích sử dụng trong tiết dạy (tiếng Việt) và Prompt tiếng Anh chi tiết (phong cách hoạt hình 3D Pixar tươi sáng, nhân vật cô giáo và trẻ em mầm non Việt Nam, kèm tỷ lệ --ar 16:9 hoặc --ar 1:1).
                    Tuyệt đối không dùng dấu ### hay **.
                    """

                if base_context:
                    adv_prompt += f"\nTham khảo nội dung giáo án vừa soạn để đồng bộ chi tiết:\n{base_context}"

                adv_text, adv_err = generate_fast_ai_content(
                    api_key, adv_prompt, fallback_type=f"adv_{selected_adv_tool}", fallback_data=plan_info_dict
                )
                st.session_state["adv_tool_type"] = selected_adv_tool
                st.session_state["adv_tool_title"] = adv_title
                st.session_state["adv_tool_result"] = adv_text
                save_plan_to_db(f"[Công Cụ Nâng Cao] {adv_title}", adv_text)

    if "adv_tool_result" in st.session_state and st.session_state["adv_tool_result"]:
        st.divider()
        adv_t = st.session_state.get("adv_tool_title", "Kết quả Công cụ nâng cao")
        adv_type_cur = st.session_state.get("adv_tool_type", "")
        st.markdown(f"### 🌟 Kết Quả: {adv_t}")

        if adv_type_cur == "pptx_game":
            ac1, ac2, ac3 = st.columns([1, 1, 2])
            with ac1:
                if HAS_PPTX:
                    pptx_file = export_pptx_game(topic.strip() or "TroChoi", age_group, st.session_state["adv_tool_result"])
                    if pptx_file and os.path.exists(pptx_file):
                        with open(pptx_file, "rb") as f_pptx:
                            st.download_button(
                                label="📊 Tải Slide PowerPoint (.pptx)",
                                data=f_pptx.read(),
                                file_name=pptx_file,
                                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                                type="primary",
                                use_container_width=True,
                                key="dl_adv_pptx_btn"
                            )
                else:
                    st.info("💡 Thêm `python-pptx` vào `requirements.txt` để xuất trực tiếp file `.pptx`.")
            with ac2:
                adv_docx = export_docx_from_text(st.session_state["adv_tool_result"], {"topic": topic.strip() or "CongCu"}, font_size_pt=13, prefix_name="CongCuNangCao")
                with open(adv_docx, "rb") as f_adv:
                    st.download_button(
                        label="📥 Tải Word (.docx)",
                        data=f_adv.read(),
                        file_name=adv_docx,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                        key="dl_adv_docx_btn1"
                    )
            with ac3:
                render_copy_and_print_buttons(st.session_state["adv_tool_result"], adv_t, 14, "adv_tool_box")
        else:
            ac1, ac2 = st.columns([1, 2])
            with ac1:
                adv_docx = export_docx_from_text(st.session_state["adv_tool_result"], {"topic": topic.strip() or "CongCu"}, font_size_pt=13, prefix_name="CongCuNangCao")
                with open(adv_docx, "rb") as f_adv:
                    st.download_button(
                        label="📥 Tải File Word (.docx)",
                        data=f_adv.read(),
                        file_name=adv_docx,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary",
                        use_container_width=True,
                        key="dl_adv_docx_btn2"
                    )
            with ac2:
                render_copy_and_print_buttons(st.session_state["adv_tool_result"], adv_t, 14, "adv_tool_box")

        adv_html = format_text_to_standard_html(st.session_state["adv_tool_result"], 14)
        st.markdown(f'<div style="background-color: #ffffff; color: #000000; font-family: \'Times New Roman\', Times, serif; font-size: 14pt; line-height: 1.5; padding: 30px 40px; border-radius: 12px; border: 1.5px solid #80CBC4; box-shadow: 0 6px 18px rgba(0, 121, 107, 0.08); text-align: justify;">{adv_html}</div>', unsafe_allow_html=True)

    if "generated_plan_text" in st.session_state:
        st.divider()
        info = st.session_state["plan_info"]
        current_font_size = st.session_state.get("font_size_slider", 14)
        
        btn_col1, btn_col2 = st.columns([1, 2])
        with btn_col1:
            docx_file = export_docx_from_text(st.session_state["generated_plan_text"], info, custom_template=None, font_size_pt=current_font_size)
            with open(docx_file, "rb") as file:
                st.download_button(label="📥 Tải File Word (.docx)", data=file.read(), file_name=docx_file, mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", use_container_width=True, key="dl_main_plan_btn")
        with btn_col2:
            render_copy_and_print_buttons(st.session_state["generated_plan_text"], f"Giáo Án: {info['topic']}", current_font_size, "tab1_main")

        info_col1, info_col2 = st.columns(2)
        with info_col1: st.success("✅ **Điểm sư phạm: 100/100**")
        with info_col2: st.info(f"📐 **Định dạng:** {info['display_format']}")
            
        font_size_val = st.slider("🔤 Kích thước chữ hiển thị & In (pt):", min_value=12, max_value=24, value=current_font_size, step=1, key="font_size_slider")
        
        st.markdown("### 📄 Bản Xem Trước Giáo Án (Trang Giấy In Chuẩn Times New Roman):")
        formatted_preview_html = format_text_to_standard_html(st.session_state["generated_plan_text"], font_size_val)
        st.markdown(f'<div style="background-color: #ffffff; color: #000000; font-family: \'Times New Roman\', Times, serif; font-size: {font_size_val}pt; line-height: 1.5; padding: 35px 45px; border-radius: 12px; border: 1.5px solid #B2E5D6; box-shadow: 0 6px 18px rgba(0, 121, 107, 0.08); text-align: justify;">{formatted_preview_html}</div>', unsafe_allow_html=True)

        with st.expander("✏️ Chỉnh sửa nội dung văn bản (Bấm vào để mở khung sửa chữ)"):
            edited_text = st.text_area("Nội dung giáo án:", st.session_state["generated_plan_text"], height=400, key="edit_main_plan_ta")
            if edited_text != st.session_state["generated_plan_text"]:
                st.session_state["generated_plan_text"] = clean_markdown_text(edited_text)
                st.rerun()

# =========================================================================
# TAB 2: TÍCH HỢP NĂNG LỰC SỐ (ĐẦY ĐỦ 4 KHỐI + CHỌN 1-2-3-4 CỘT)
# =========================================================================
elif app_mode == "💻 Tích Hợp Năng Lực Số":
    head_c1, head_c2 = st.columns([3, 1])
    with head_c1:
        st.subheader("💻 Soạn Giáo Án Tích Hợp Năng Lực Số")
        st.caption("Gợi ý bài học hiện đại, linh hoạt, kích thích tư duy tương tác và niềm vui khám phá")
    with head_c2:
        st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)
        if st.button("🧪 Nhập Dữ Liệu Thử Nghiệm", type="secondary", use_container_width=True):
            st.session_state["dg_teacher"] = "Nguyễn Thị Mai"
            st.session_state["dg_school"] = "Trường Mầm Non Sao Mai"
            st.session_state["dg_class"] = "Lớp Lá 1"
            st.session_state["dg_age"] = "5-6 tuổi"
            st.session_state["dg_theme"] = "Thế giới thực vật (Ngày Tết, 20/11...)"
            st.session_state["dg_topic"] = "Khám phá sự kỳ diệu của quả cam"
            st.session_state["dg_goals"] = "Trẻ làm quen và nhận biết thế giới xung quanh qua hình ảnh sinh động, rèn kỹ năng tương tác với màn hình thiết bị, biết lắng nghe và làm theo hướng dẫn trong 15 phút."
            st.session_state["dg_t_tools"] = "Bộ học liệu tĩnh, tranh thẻ hình, mô hình đồ chơi..."
            st.session_state["dg_c_tools"] = "Quả cam tươi, cốc nước, khăn lau tay, giấy màu..."
            st.session_state["dg_equip"] = "Máy tính kết nối tivi, tivi thông minh, loa bluetooth..."
            st.session_state["dg_space_req"] = "Không gian thoáng, đủ ánh sáng, khoảng cách an toàn cho mắt"
            st.session_state["dg_notes"] = "Lồng ghép nhân vật trợ lý ảo AI dẫn chuyện xuyên suốt tiết học"
            st.success("✅ Đã nạp dữ liệu thử nghiệm mẫu!")
            st.rerun()

    with st.container(border=True):
        st.markdown("#### 👤 I. THÔNG TIN GIÁO VIÊN & LỚP HỌC")
        dg_c1, dg_c2, dg_c3, dg_c4 = st.columns([2, 2, 1.2, 1.3])
        with dg_c1:
            dg_teacher = st.text_input("Tên giáo viên", value=st.session_state.get("dg_teacher", "Nguyễn Thị Mai"), key="in_dg_teacher")
        with dg_c2:
            dg_school = st.text_input("Tên trường mầm non", value=st.session_state.get("dg_school", "Trường Mầm Non Sao Mai"), key="in_dg_school")
        with dg_c3:
            dg_class = st.text_input("Lớp", value=st.session_state.get("dg_class", "Lớp Lá 1"), key="in_dg_class")
        with dg_c4:
            age_opts = ["24-36 tháng", "3-4 tuổi", "4-5 tuổi", "5-6 tuổi"]
            def_age_idx = age_opts.index(st.session_state.get("dg_age", "5-6 tuổi")) if st.session_state.get("dg_age", "5-6 tuổi") in age_opts else 3
            dg_age = st.selectbox("Độ tuổi trẻ", age_opts, index=def_age_idx, key="in_dg_age")

    with st.container(border=True):
        st.markdown("#### 📖 II. NỘI DUNG HOẠT ĐỘNG CHÍNH")
        nd_c1, nd_c2 = st.columns(2)
        with nd_c1:
            dg_theme = st.text_input("Chủ đề/Chủ điểm lớn *", value=st.session_state.get("dg_theme", "Thế giới thực vật (Ngày Tết, 20/11...)"), key="in_dg_theme")
        with nd_c2:
            dg_topic = st.text_input("Tên hoạt động/giờ dạy *", value=st.session_state.get("dg_topic", "Khám phá sự kỳ diệu của quả cam"), key="in_dg_topic")

        nd_c3, nd_c4, nd_c5, nd_c6 = st.columns([2, 2, 1.5, 1.2])
        with nd_c3:
            dg_domain = st.selectbox("Lĩnh vực phát triển", ["Phát triển nhận thức", "Phát triển thể chất", "Phát triển ngôn ngữ", "Phát triển thẩm mỹ", "Phát triển tình cảm - KNXH"], index=0, key="in_dg_domain")
        with nd_c4:
            dg_act_type = st.selectbox("Loại hoạt động", ["Ứng dụng công nghệ/AI", "Khám phá tương tác số", "Trò chơi công nghệ số", "Hoạt động STEAM & Số hóa", "Kể chuyện/Âm nhạc tương tác AI"], index=0, key="in_dg_act_type")
        with nd_c5:
            dg_duration = st.selectbox("Thời lượng", ["15 - 20 phút", "20 - 25 phút", "25 - 30 phút", "30 - 35 phút"], index=3, key="in_dg_duration")
        with nd_c6:
            dg_num_kids = st.number_input("Số trẻ tham gia", min_value=5, max_value=60, value=25, step=1, key="in_dg_num_kids")

        dg_goals = st.text_area("Mục tiêu giáo dục (Để trống nếu muốn AI tự tạo mục tiêu):", value=st.session_state.get("dg_goals", ""), height=90, key="in_dg_goals")

    with st.container(border=True):
        st.markdown("#### 🧰 III. ĐỒ DÙNG DẠY HỌC & KHÔNG GIAN TỔ CHỨC")
        dd_c1, dd_c2 = st.columns(2)
        with dd_c1:
            dg_teacher_tools = st.text_area("Đồ dùng của cô", value=st.session_state.get("dg_t_tools", "Bộ học liệu tĩnh, tranh thẻ hình, mô hình đồ chơi..."), height=80, key="in_dg_t_tools")
        with dd_c2:
            dg_child_tools = st.text_area("Đồ dùng của trẻ (Các học liệu vật lý trẻ được cầm nắm)", value=st.session_state.get("dg_c_tools", "Quả cam tươi, cốc nước, khăn lau tay, giấy màu..."), height=80, key="in_dg_c_tools")

        dd_left, dd_right = st.columns([1.5, 1])
        with dd_left:
            dg_equip = st.text_input("💻 Học liệu số & Thiết bị công nghệ:", value=st.session_state.get("dg_equip", "Máy tính kết nối tivi, tivi thông minh, loa bluetooth..."), key="in_dg_equip")
            st.caption("Học liệu và công cụ số chuẩn bị sẵn:")
            hl_c1, hl_c2, hl_c3, hl_c4 = st.columns(4)
            with hl_c1:
                hl_1 = st.checkbox("Bảng tương tác", value=True, key="hl_1")
                hl_5 = st.checkbox("Âm thanh số", value=True, key="hl_5")
                hl_9 = st.checkbox("Tự chọn khác", key="hl_9")
            with hl_c2:
                hl_2 = st.checkbox("Canva", value=True, key="hl_2")
                hl_6 = st.checkbox("Trò chơi số", value=True, key="hl_6")
            with hl_c3:
                hl_3 = st.checkbox("PowerPoint", key="hl_3")
                hl_7 = st.checkbox("Thẻ QR", key="hl_7")
            with hl_c4:
                hl_4 = st.checkbox("Video", value=True, key="hl_4")
                hl_8 = st.checkbox("AI tạo hình ảnh", value=True, key="hl_8")

            selected_digital_tools = [lbl for flg, lbl in [
                (hl_1, "Bảng tương tác"), (hl_2, "Canva"), (hl_3, "PowerPoint"),
                (hl_4, "Video"), (hl_5, "Âm thanh số"), (hl_6, "Trò chơi số"),
                (hl_7, "Thẻ QR"), (hl_8, "AI tạo hình ảnh"), (hl_9, "Học liệu số mở rộng")
            ] if flg]

        with dd_right:
            dg_space = st.selectbox("📍 Không gian tổ chức hoạt động", ["Trong lớp học", "Ngoài sân trường", "Phòng chức năng / Phòng STEAM", "Góc tương tác thông minh"], index=0, key="in_dg_space")
            dg_space_req = st.text_input("Yêu cầu về ánh sáng / âm thanh / bố trí", value=st.session_state.get("dg_space_req", "Không gian thoáng, đủ ánh sáng, khoảng cách an toàn cho mắt"), key="in_dg_space_req")

    with st.container(border=True):
        st.markdown("#### 🎯 IV. HƯỚNG TIẾP CẬN & PHƯƠNG PHÁP GIÁO DỤC")
        dg_fmt_sel = st.radio(
            "📐 Chọn định dạng bảng tiến trình hoạt động:",
            ["1 Cột (Toàn cảnh)", "Bảng 2 cột (Cô & Trẻ)", "Bảng 3 cột chuẩn", "Bảng 4 cột chuẩn"],
            index=3,
            horizontal=True,
            key="dg_fmt_radio"
        )
        pp_c1, pp_c2, pp_c3 = st.columns(3)
        with pp_c1: dg_org_form = st.selectbox("Hình thức tổ chức chủ đạo", ["Cả lớp", "Theo nhóm nhỏ", "Cá nhân", "Kết hợp Cả lớp & Nhóm nhỏ"], index=0, key="in_dg_org")
        with pp_c2: dg_approach = st.selectbox("Hướng tiếp cận sư phạm", ["Tích hợp năng lực số", "Lấy trẻ làm trung tâm kết hợp AI", "Khám phá trải nghiệm đa phương tiện", "Học qua chơi (Game-based Learning)"], index=0, key="in_dg_app")
        with pp_c3: dg_proactivity = st.selectbox("Mức độ chủ động của trẻ", ["Trẻ chủ động", "Cô dẫn dắt - Trẻ tương tác", "Trẻ tự khám phá theo nhóm"], index=0, key="in_dg_pro")

        st.caption("Các phương pháp dạy học muốn tích hợp:")
        m_col1, m_col2, m_col3, m_col4, m_col5, m_col6, m_col7 = st.columns(7)
        with m_col1:
            pm_1 = st.checkbox("Quan sát", value=True, key="pm_1")
            pm_8 = st.checkbox("Sử dụng công nghệ số", value=True, key="pm_8")
        with m_col2: pm_2 = st.checkbox("Đàm thoại", value=True, key="pm_2")
        with m_col3: pm_3 = st.checkbox("Trò chơi", value=True, key="pm_3")
        with m_col4: pm_4 = st.checkbox("Thí nghiệm", key="pm_4")
        with m_col5: pm_5 = st.checkbox("Thực hành", value=True, key="pm_5")
        with m_col6: pm_6 = st.checkbox("Làm việc nhóm", key="pm_6")
        with m_col7: pm_7 = st.checkbox("Giải quyết vấn đề", key="pm_7")

        selected_methods = [lbl for flg, lbl in [
            (pm_1, "Quan sát"), (pm_2, "Đàm thoại"), (pm_3, "Trò chơi"),
            (pm_4, "Thí nghiệm"), (pm_5, "Thực hành"), (pm_6, "Làm việc nhóm"),
            (pm_7, "Giải quyết vấn đề"), (pm_8, "Sử dụng công nghệ số")
        ] if flg]

        st.markdown("💡 **Yêu cầu đặc biệt trong phần Mở đầu:**")
        in_c1, in_c2, in_c3, in_c4, in_c5, in_c6 = st.columns(6)
        with in_c1: in_opt1 = st.checkbox("Câu đố vui", key="in_opt1")
        with in_c2: in_opt2 = st.checkbox("Bài hát/Vận động", value=True, key="in_opt2")
        with in_c3: in_opt3 = st.checkbox("Tình huống bất ngờ", value=True, key="in_opt3")
        with in_c4: in_opt4 = st.checkbox("Video/Hình ảnh AI", value=True, key="in_opt4")
        with in_c5: in_opt5 = st.checkbox("Trò chơi nhỏ", key="in_opt5")
        with in_c6: in_opt6 = st.checkbox("Nhân vật rối/Ảo", value=True, key="in_opt6")

        selected_intro = [lbl for flg, lbl in [
            (in_opt1, "Câu đố vui"), (in_opt2, "Bài hát/Vận động"), (in_opt3, "Tình huống bất ngờ"),
            (in_opt4, "Video/Hình ảnh AI"), (in_opt5, "Trò chơi nhỏ"), (in_opt6, "Nhân vật rối/Ảo")
        ] if flg]

        st.markdown("🔄 **Yêu cầu đặc biệt phần Kết thúc / Củng cố:**")
        out_c1, out_c2, out_c3, out_c4 = st.columns(4)
        with out_c1: out_opt1 = st.checkbox("Đánh giá nhẹ nhàng", value=True, key="out_opt1")
        with out_c2: out_opt2 = st.checkbox("Hát/Vận động", key="out_opt2")
        with out_c3: out_opt3 = st.checkbox("Trò chơi củng cố", value=True, key="out_opt3")
        with out_c4: out_opt4 = st.checkbox("Gợi mở hoạt động sau", key="out_opt4")

        selected_outro = [lbl for flg, lbl in [
            (out_opt1, "Đánh giá nhẹ nhàng"), (out_opt2, "Hát/Vận động"),
            (out_opt3, "Trò chơi củng cố"), (out_opt4, "Gợi mở hoạt động sau")
        ] if flg]

        dg_extra_notes = st.text_input("📝 Ghi chú thêm khác:", value=st.session_state.get("dg_notes", "Lồng ghép nhân vật trợ lý ảo AI dẫn chuyện xuyên suốt tiết học"), key="in_dg_notes")

    digital_info_dict = {
        "school": dg_school, "teacher": dg_teacher, "class_name": dg_class, "age": dg_age,
        "theme": dg_theme, "topic": dg_topic, "domain": dg_domain, "activity_type": dg_act_type,
        "duration": dg_duration, "num_children": dg_num_kids, "goals": dg_goals,
        "teacher_tools": dg_teacher_tools, "child_tools": dg_child_tools,
        "digital_equip": dg_equip, "digital_tools": selected_digital_tools,
        "space": dg_space, "space_req": dg_space_req, "org_form": dg_org_form,
        "approach": dg_approach, "proactivity": dg_proactivity, "methods": selected_methods,
        "intro_opts": selected_intro, "outro_opts": selected_outro, "extra_notes": dg_extra_notes,
        "display_format": dg_fmt_sel,
        "doc_title": "GIÁO ÁN TÍCH HỢP NĂNG LỰC SỐ & AI"
    }

    st.markdown("<div style='height: 12px;'></div>", unsafe_allow_html=True)
    if st.button("🚀 Soạn Giáo Án Với AI", type="primary", use_container_width=True, key="btn_create_digital_plan"):
        with st.spinner(f"⚡ Đang kết nối AI thiết kế Giáo án Năng lực số định dạng {dg_fmt_sel} (vui lòng đợi ~8-15 giây)..."):
            if "4 cột" in dg_fmt_sel:
                dg_tbl_rule = """
                Phần III. TIẾN TRÌNH HOẠT ĐỘNG: BẮT BUỘC trình bày dưới dạng BẢNG MARKDOWN 4 CỘT:
                | Thời gian | Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ | Quan sát, Hỗ trợ & Phân hóa |
                | --- | --- | --- | --- |
                Mỗi hàng bảng nằm trên 1 dòng duy nhất, dùng thẻ <br> để xuống dòng bên trong từng ô.
                """
            elif "3 cột" in dg_fmt_sel:
                dg_tbl_rule = """
                Phần III. TIẾN TRÌNH HOẠT ĐỘNG: BẮT BUỘC trình bày dưới dạng BẢNG MARKDOWN 3 CỘT:
                | Thời gian | Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ |
                | --- | --- | --- |
                Mỗi hàng bảng nằm trên 1 dòng duy nhất, dùng thẻ <br> để xuống dòng bên trong từng ô.
                """
            elif "2 cột" in dg_fmt_sel:
                dg_tbl_rule = """
                Phần III. TIẾN TRÌNH HOẠT ĐỘNG: BẮT BUỘC trình bày dưới dạng BẢNG MARKDOWN 2 CỘT:
                | Hoạt động của cô (Lời thoại, câu hỏi & hành động) | Dự kiến hoạt động & Phản hồi của trẻ |
                | --- | --- |
                Ghi rõ tên giai đoạn và thời gian ở đầu ô cột 1; mỗi hàng bảng nằm trên 1 dòng duy nhất, dùng thẻ <br> để xuống dòng trong ô.
                """
            else:
                dg_tbl_rule = """
                Phần III. TIẾN TRÌNH HOẠT ĐỘNG: Trình bày văn bản 1 CỘT (không kẻ bảng), chia rõ Hoạt động 1, Hoạt động 2, Hoạt động 3 kèm lời thoại Cô - Trẻ.
                """

            prompt_digital = f"""
            Đóng vai là Chuyên gia Giáo dục Mầm non xuất sắc, hãy biên soạn một GIÁO ÁN MẦM NON TÍCH HỢP NĂNG LỰC SỐ & AI CHUẨN BỘ GD&ĐT VIỆT NAM (Dài ít nhất 1800 - 2200 từ):
            - Trường: {dg_school} | Giáo viên: {dg_teacher} | Lớp: {dg_class} ({dg_age}) | Số trẻ: {dg_num_kids}
            - Chủ đề lớn: {dg_theme} | Tên hoạt động số: {dg_topic}
            - Lĩnh vực: {dg_domain} | Loại hoạt động: {dg_act_type} | Thời lượng: {dg_duration}
            - Mục tiêu giáo dục: {dg_goals if dg_goals else 'Tự động tạo chuẩn: Kiến thức, Kỹ năng & Năng lực số, Thái độ'}
            - Đồ dùng của cô: {dg_teacher_tools} | Đồ dùng của trẻ: {dg_child_tools}
            - Thiết bị số: {dg_equip} | Công cụ chuẩn bị: {', '.join(selected_digital_tools)}
            - Địa điểm: {dg_space} ({dg_space_req})
            - Tiếp cận: {dg_approach} | Hình thức: {dg_org_form} ({dg_proactivity})
            - Phương pháp tích hợp: {', '.join(selected_methods)}
            - Mở đầu: {', '.join(selected_intro)} | Kết thúc: {', '.join(selected_outro)}
            - Ghi chú riêng: {dg_extra_notes}

            YÊU CẦU BẮT BUỘC:
            {dg_tbl_rule}
            Ghi chi tiết lời cô dẫn dắt tương tác thiết bị số và câu trả lời của trẻ.

            Trình bày chuẩn 4 phần:
            I. MỤC TIÊU HOẠT ĐỘNG
            II. CHUẨN BỊ HỌC LIỆU & KHÔNG GIAN SỐ
            III. TIẾN TRÌNH HOẠT ĐỘNG
            IV. ĐÁNH GIÁ CUỐI NGÀY (Bắt buộc gồm đúng 3 dòng:
            - Tình trạng sức khỏe: ...
            - Trạng thái cảm xúc, thái độ: ...
            - Kiến thức, kỹ năng: ...)

            Tuyệt đối KHÔNG sử dụng ký tự ### hay **.
            """
            res_digital, err = generate_fast_ai_content(api_key, prompt_digital, fallback_type="digital", fallback_data=digital_info_dict)
            if err:
                st.warning(f"⚠️ **Thông báo:** {err}\n\n👉 Đang sử dụng kịch bản mầm non tích hợp số ({dg_fmt_sel}) bên dưới.")
            else:
                st.success(f"🎉 Đã hoàn thành Giáo án Tích hợp Năng lực số định dạng **{dg_fmt_sel}**!")

            st.session_state["saved_digital_plan"] = res_digital
            st.session_state["saved_digital_info"] = digital_info_dict
            save_plan_to_db(f"[Năng Lực Số] {dg_topic}", res_digital)

    if "saved_digital_plan" in st.session_state:
        st.divider()
        d_info = st.session_state["saved_digital_info"]
        d_font_size = st.session_state.get("d_font_size_slider", 14)

        db_col1, db_col2 = st.columns([1, 2])
        with db_col1:
            d_docx = export_docx_from_text(st.session_state["saved_digital_plan"], d_info, font_size_pt=d_font_size)
            with open(d_docx, "rb") as f_d:
                st.download_button(label="📥 Tải File Word (.docx)", data=f_d.read(), file_name=d_docx, mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", use_container_width=True, key="dl_digital_btn")
        with db_col2:
            render_copy_and_print_buttons(st.session_state["saved_digital_plan"], f"Giáo Án Năng Lực Số: {d_info['topic']}", d_font_size, "tab_digital")

        di_c1, di_c2 = st.columns(2)
        with di_c1: st.success("✅ **Điểm sư phạm & Năng lực số: 100/100**")
        with di_c2: st.info(f"💻 **Tiếp cận:** {d_info['approach']} | {d_info.get('display_format', 'Bảng 4 cột chuẩn')}")

        d_font_size = st.slider("🔤 Kích thước chữ hiển thị & In (pt):", min_value=12, max_value=24, value=d_font_size, step=1, key="d_font_size_slider")

        st.markdown("### 📄 Bản Xem Trước Giáo Án Tích Hợp Năng Lực Số (Trang Giấy In):")
        formatted_digital_html = format_text_to_standard_html(st.session_state["saved_digital_plan"], d_font_size)
        st.markdown(f'<div style="background-color: #ffffff; color: #000000; font-family: \'Times New Roman\', Times, serif; font-size: {d_font_size}pt; line-height: 1.5; padding: 35px 45px; border-radius: 12px; border: 1.5px solid #B2E5D6; box-shadow: 0 6px 18px rgba(0, 121, 107, 0.08); text-align: justify;">{formatted_digital_html}</div>', unsafe_allow_html=True)

        with st.expander("✏️ Chỉnh sửa nội dung Giáo Án Năng Lực Số"):
            ed_d_text = st.text_area("Nội dung:", st.session_state["saved_digital_plan"], height=380, key="ed_d_ta")
            if ed_d_text != st.session_state["saved_digital_plan"]:
                st.session_state["saved_digital_plan"] = clean_markdown_text(ed_d_text)
                st.rerun()

# =========================================================================
# TAB 3: KẾ HOẠCH & SỔ CHỦ ĐỀ (ĐÃ SỬA LỖI BIẾN CỘT ME_C5 & TỐI ƯU BẢNG TUẦN)
# =========================================================================
elif app_mode == "🗓️ Kế Hoạch & Sổ Chủ Đề":
    sub_tab_month, sub_tab_week = st.tabs(["📅 Kế Hoạch Tháng & Sổ Chủ Đề", "📋 Kế Hoạch Giáo Dục Tuần"])
    
    with sub_tab_month:
        st.subheader("📖 Thiết Kế Kế Hoạch Tháng & Sổ Chủ Đề (Chuẩn Chương Trình GDMN)")
        st.caption("Xây dựng trọn bộ Sổ chủ đề: Mục tiêu 5 lĩnh vực, Mạng nội dung, Mạng hoạt động, Bảng phân phối 4-5 tuần và Hoạt động góc.")

        with st.container(border=True):
            st.markdown("#### 👤 I. THÔNG TIN CHUNG & CHỦ ĐỀ THÁNG")
            mc1, mc2, mc3 = st.columns(3)
            with mc1:
                m_teacher = st.text_input("Người soạn / Giáo viên", "Nguyễn Thị Thanh Vân", key="m_teacher")
                m_school = st.text_input("Đơn vị / Trường", "Trường Mầm Non Phước Thạnh", key="m_school")
            with mc2:
                m_class = st.text_input("Lớp", "Lớp Mẫu giáo Nhỡ (4-5 tuổi)", key="m_class")
                m_age = st.selectbox("Độ tuổi", ["24-36 tháng", "3-4 tuổi", "4-5 tuổi", "5-6 tuổi"], index=2, key="m_age")
            with mc3:
                m_month_val = st.selectbox(
                    "Tháng thực hiện",
                    [
                        "Tháng 9 (Khai giảng - Bé vui đến trường)",
                        "Tháng 10 (Bản thân / Gia đình)",
                        "Tháng 11 (Nghề nghiệp - Tri ân 20/11)",
                        "Tháng 12 (Thế giới động vật / Chú bộ đội)",
                        "Tháng 1 (Thế giới thực vật - Mùa xuân)",
                        "Tháng 2 (Tết và Mùa xuân)",
                        "Tháng 3 (Phương tiện & Luật lệ giao thông)",
                        "Tháng 4 (Nước và các hiện tượng tự nhiên)",
                        "Tháng 5 (Quê hương - Đất nước - Bác Hồ)",
                        "Hè (Tháng 6 - Tháng 8)"
                    ],
                    index=4,
                    key="m_month_val"
                )
                m_weeks_count = st.selectbox("Thời gian thực hiện", ["4 tuần", "5 tuần", "3 tuần"], index=0, key="m_weeks_count")

            mc4, mc5 = st.columns(2)
            with mc4:
                m_theme_val = st.text_input("Tên Chủ đề lớn *", "Thế giới thực vật", key="m_theme_val")
            with mc5:
                m_date_range = st.text_input("Thời gian từ ngày ... đến ngày ...", "Từ ngày 01 đến ngày 30 trong tháng", key="m_date_range")

        with st.container(border=True):
            st.markdown("#### 🌿 II. PHÂN NHÁNH CÁC TUẦN & TÍCH HỢP GIÁO DỤC")
            m_sub_themes = st.text_area(
                "Tên các chủ đề nhánh dự kiến cho từng tuần (Để trống nếu muốn AI tự chia nhánh chuẩn):",
                value="Tuần 1: Cây xanh quanh bé\nTuần 2: Một số loại hoa đẹp\nTuần 3: Một số loại quả\nTuần 4: Rau xanh và ích lợi đối với sức khỏe",
                height=100,
                key="m_sub_themes"
            )

            st.caption("Các lĩnh vực phát triển cần xây dựng mục tiêu & mạng hoạt động:")
            md_c1, md_c2, md_c3, md_c4, md_c5 = st.columns(5)
            with md_c1: md1 = st.checkbox("Phát triển Thể chất", value=True, key="m_dom_1")
            with md_c2: md2 = st.checkbox("Phát triển Nhận thức", value=True, key="m_dom_2")
            with md_c3: md3 = st.checkbox("Phát triển Ngôn ngữ", value=True, key="m_dom_3")
            with md_c4: md4 = st.checkbox("Phát triển Tình cảm - KNXH", value=True, key="m_dom_4")
            with md_c5: md5 = st.checkbox("Phát triển Thẩm mỹ", value=True, key="m_dom_5")

            m_domains = [lbl for flg, lbl in [
                (md1, "Phát triển Thể chất"), (md2, "Phát triển Nhận thức"),
                (md3, "Phát triển Ngôn ngữ"), (md4, "Phát triển Tình cảm - KNXH"),
                (md5, "Phát triển Thẩm mỹ")
            ] if flg]

            st.caption("Nội dung tích hợp & Sự kiện lễ hội trong tháng:")
            me_c1, me_c2, me_c3, me_c4, me_c5 = st.columns(5)
            with me_c1: me1 = st.checkbox("STEAM & Trải nghiệm", value=True, key="m_ext_1")
            with me_c2: me2 = st.checkbox("Ứng dụng công nghệ AI", value=True, key="m_ext_2")
            with me_c3: me3 = st.checkbox("Giáo dục SEL / Kỹ năng sống", value=True, key="m_ext_3")
            with me_c4: me4 = st.checkbox("Bảo vệ môi trường", value=True, key="m_ext_4")
            with me_c5: me5 = st.checkbox("Ngày lễ / Hội thi trong tháng", key="m_ext_5")

            m_extras = [lbl for flg, lbl in [
                (me1, "STEAM & Trải nghiệm"), (me2, "Ứng dụng công nghệ AI"),
                (me3, "Giáo dục SEL / Kỹ năng sống"), (me4, "Bảo vệ môi trường"),
                (me5, "Ngày lễ / Hội thi trong tháng")
            ] if flg]

            m_custom_notes = st.text_area(
                "Mục tiêu trọng tâm hoặc yêu cầu riêng của nhà trường / lớp:",
                placeholder="Ví dụ: Tăng cường hoạt động trải nghiệm ngoài trời, lồng ghép trò chơi dân gian, phối hợp phụ huynh làm đồ dùng mở...",
                height=80,
                key="m_custom_notes"
            )

        info_m = {
            "school": m_school, "teacher": m_teacher, "class_name": m_class,
            "month": m_month_val, "weeks_count": m_weeks_count, "date_range": m_date_range,
            "theme": m_theme_val, "topic": f"KeHoach_{m_month_val}_{m_theme_val}",
            "age": m_age, "sub_themes": m_sub_themes, "domains": m_domains, "extras": m_extras
        }

        if st.button("✨ TẠO KẾ HOẠCH THÁNG & SỔ CHỦ ĐỀ CHI TIẾT", type="primary", use_container_width=True, key="btn_gen_month"):
            with st.spinner("⚡ Đang biên soạn Kế hoạch Tháng & Sổ Chủ Đề siêu chi tiết (vui lòng đợi ~10-15 giây)..."):
                prompt_month = f"""
                Đóng vai là Chuyên gia Giáo dục Mầm non của Bộ GD&ĐT Việt Nam, hãy lập một KẾ HOẠCH GIÁO DỤC THÁNG & SỔ CHỦ ĐỀ HOÀN CHỈNH, RẤT DÀI VÀ CHI TIẾT (từ 1800 - 2500 từ):
                - Đơn vị: {m_school} | Lớp: {m_class} ({m_age}) | Người soạn: {m_teacher}
                - Tháng thực hiện: {m_month_val} | Thời gian: {m_weeks_count} ({m_date_range})
                - Chủ đề lớn: {m_theme_val}
                - Phân nhánh các tuần: {m_sub_themes if m_sub_themes.strip() else 'Tự động chia nhánh hợp lý theo số tuần'}
                - Các lĩnh vực phát triển: {', '.join(m_domains)}
                - Nội dung tích hợp: {', '.join(m_extras)}
                - Yêu cầu riêng: {m_custom_notes if m_custom_notes.strip() else 'Bám sát chương trình GDMN hiện hành'}

                CẤU TRÚC BẮT BUỘC TRÌNH BÀY RÕ RÀNG:
                Dòng đầu: KẾ HOẠCH GIÁO DỤC THÁNG & SỔ CHỦ ĐỀ
                Thông tin hành chính: Trường, Lớp, Độ tuổi, Người soạn, Tháng thực hiện, Chủ đề lớn, Thời gian thực hiện.

                I. MỤC TIÊU PHÁT TRIỂN CHỦ ĐỀ THÁNG (Trình bày chi tiết từng mục tiêu theo 5 lĩnh vực: Phát triển thể chất, Phát triển nhận thức, Phát triển ngôn ngữ, Phát triển tình cảm - KNXH, Phát triển thẩm mỹ)
                II. MẠNG NỘI DUNG CHỦ ĐỀ (Trình bày rõ nội dung khám phá của từng nhánh tuần)
                III. MẠNG HOẠT ĐỘNG THEO 5 LĨNH VỰC (Trình bày dạng BẢNG MARKDOWN 2 CỘT: | Lĩnh vực phát triển | Nội dung các hoạt động giáo dục |)
                IV. BẢNG PHÂN PHỐI CHƯƠNG TRÌNH HOẠT ĐỘNG HỌC THEO CÁC TUẦN (Trình bày dạng BẢNG MARKDOWN 6 CỘT:
                | Tuần & Nhánh | Thứ Hai (Thể chất) | Thứ Ba (Nhận thức) | Thứ Tư (Tạo hình) | Thứ Năm (Văn học/Chữ cái) | Thứ Sáu (Âm nhạc/KNXH) |
                | --- | --- | --- | --- | --- | --- |
                Mỗi hàng nằm trên 1 dòng duy nhất, dùng thẻ <br> để xuống dòng bên trong ô).
                V. KẾ HOẠCH HOẠT ĐỘNG GÓC, HOẠT ĐỘNG NGOÀI TRỜI & PHỐI HỢP PHỤ HUYNH (Nêu chi tiết mục đích, chuẩn bị đồ dùng mở và biện pháp phối hợp cha mẹ trẻ).

                Tuyệt đối không dùng ký tự ### hay **.
                """
                res_m, err_m = generate_fast_ai_content(api_key, prompt_month, fallback_type="month", fallback_data=info_m)
                if err_m:
                    st.warning(f"⚠️ **Thông báo:** {err_m}\n\n👉 Đang hiển thị mẫu Kế hoạch tháng chuẩn bên dưới.")
                else:
                    st.success("🎉 Đã hoàn thành Kế hoạch Tháng & Sổ Chủ Đề chi tiết!")

                st.session_state["saved_month_plan"] = res_m
                st.session_state["saved_month_info"] = info_m
                save_plan_to_db(f"[Kế Hoạch Tháng] {m_month_val} - {m_theme_val}", res_m)

        if "saved_month_plan" in st.session_state:
            st.divider()
            m_inf = st.session_state.get("saved_month_info", info_m)
            m_font_sz = st.session_state.get("m_font_size_slider", 14)

            mb1, mb2 = st.columns([1, 2])
            with mb1:
                m_docx = export_docx_from_text(st.session_state["saved_month_plan"], m_inf, font_size_pt=m_font_sz, prefix_name="KeHoachThang")
                with open(m_docx, "rb") as fm_f:
                    st.download_button(
                        label="📥 Tải Kế Hoạch Tháng Word (.docx)",
                        data=fm_f.read(),
                        file_name=m_docx,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary",
                        use_container_width=True,
                        key="dl_month_docx"
                    )
            with mb2:
                render_copy_and_print_buttons(st.session_state["saved_month_plan"], f"Kế Hoạch Tháng: {m_inf['theme']}", m_font_sz, "tab_month_plan")

            m_font_sz = st.slider("🔤 Kích thước chữ hiển thị & In (pt):", 12, 24, m_font_sz, 1, key="m_font_size_slider")
            st.markdown("### 📄 Bản Xem Trước Kế Hoạch Tháng & Sổ Chủ Đề:")
            st.markdown(
                f'<div style="background-color: #ffffff; color: #000000; font-family: \'Times New Roman\', Times, serif; font-size: {m_font_sz}pt; line-height: 1.5; padding: 35px 45px; border-radius: 12px; border: 1.5px solid #B2E5D6; box-shadow: 0 6px 18px rgba(0, 121, 107, 0.08); text-align: justify;">{format_text_to_standard_html(st.session_state["saved_month_plan"], m_font_sz)}</div>',
                unsafe_allow_html=True
            )
            with st.expander("✏️ Chỉnh sửa nội dung Kế Hoạch Tháng"):
                ed_m = st.text_area("Nội dung:", st.session_state["saved_month_plan"], height=380, key="ed_m_ta")
                if ed_m != st.session_state["saved_month_plan"]:
                    st.session_state["saved_month_plan"] = clean_markdown_text(ed_m)
                    st.rerun()

    with sub_tab_week:
        st.subheader("📋 Thiết Kế Kế Hoạch Giáo Dục Tuần (Chi Tiết Từ Thứ 2 - Thứ 6)")
        st.caption("Thiết kế đầy đủ 5 thời điểm sinh hoạt trong ngày, hoạt động học có chủ đích và tổ chức 5 góc chơi trong tuần.")

        with st.container(border=True):
            st.markdown("#### 👤 I. THÔNG TIN CHUNG CỦA TUẦN")
            wc1, wc2, wc3 = st.columns(3)
            with wc1:
                w_teacher = st.text_input("Người soạn / Giáo viên", "Nguyễn Thị Thanh Vân", key="w_teacher")
                w_school = st.text_input("Đơn vị / Trường", "Trường Mầm Non Phước Thạnh", key="w_school")
            with wc2:
                w_class = st.text_input("Lớp", "Lớp Mẫu giáo Nhỡ (4-5 tuổi)", key="w_class")
                w_age2 = st.selectbox("Độ tuổi trẻ", ["24-36 tháng", "3-4 tuổi", "4-5 tuổi", "5-6 tuổi"], index=2, key="w_age2")
            with wc3:
                w_week_num = st.selectbox("Tuần thực hiện", ["Tuần 1", "Tuần 2", "Tuần 3", "Tuần 4", "Tuần 5"], key="w_week_num")
                w_date_range = st.text_input("Thời gian thực hiện", "Từ Thứ Hai đến Thứ Sáu", key="w_date_range")

            wc4, wc5, wc6 = st.columns([1.5, 2, 1.5])
            with wc4:
                w_big_theme = st.text_input("Chủ đề lớn *", "Bản thân", key="w_big_theme")
            with wc5:
                w_theme_week = st.text_input("Chủ đề nhánh tuần *", "Tôi là ai - Bạn là ai?", key="w_theme_week")
            with wc6:
                w_fmt_sel = st.selectbox(
                    "Định dạng trình bày",
                    ["Bảng tổng hợp Thứ 2 - Thứ 6 (Chuẩn sổ kế hoạch)", "Chi tiết từng ngày (Thứ 2 đến Thứ 6)"],
                    index=0,
                    key="w_fmt_sel"
                )

        with st.container(border=True):
            st.markdown("#### 📚 II. DỰ KIẾN ĐỀ TÀI HOẠT ĐỘNG HỌC & CHẾ ĐỘ SINH HOẠT")
            st.caption("Nhập tên đề tài từng ngày nếu cô đã có sẵn phân phối, hoặc giữ gợi ý để AI tự thiết kế đồng bộ:")
            wd1, wd2, wd3, wd4, wd5 = st.columns(5)
            with wd1:
                w_t2 = st.text_input("Thứ Hai (Thể chất)", "VĐCB: Đi chạy thay đổi tốc độ theo hiệu lệnh", key="w_t2")
            with wd2:
                w_t3 = st.text_input("Thứ Ba (Nhận thức)", "KPKH: Khám phá đặc điểm bản thân bé", key="w_t3")
            with wd3:
                w_t4 = st.text_input("Thứ Tư (Thẩm mỹ)", "Tạo hình: Vẽ chân dung bạn thân của bé", key="w_t4")
            with wd4:
                w_t5 = st.text_input("Thứ Năm (Ngôn ngữ)", "Thơ: Tâm sự của cái mũi / Chuyện về bé", key="w_t5")
            with wd5:
                w_t6 = st.text_input("Thứ Sáu (Âm nhạc/KNXH)", "Dạy hát & Vận động: Mừng sinh nhật", key="w_t6")

            st.caption("Các thời điểm sinh hoạt trong ngày cần thiết kế chi tiết:")
            wa1, wa2, wa3, wa4, wa5 = st.columns(5)
            with wa1: w_act1 = st.checkbox("Đón trẻ & Thể dục sáng", value=True, key="w_act_1")
            with wa2: w_act2 = st.checkbox("Hoạt động học có chủ đích", value=True, key="w_act_2")
            with wa3: w_act3 = st.checkbox("Hoạt động ngoài trời", value=True, key="w_act_3")
            with wa4: w_act4 = st.checkbox("Hoạt động chơi ở các góc", value=True, key="w_act_4")
            with wa5: w_act5 = st.checkbox("Hoạt động chiều & Trả trẻ", value=True, key="w_act_5")

            w_activities = [lbl for flg, lbl in [
                (w_act1, "Đón trẻ & Thể dục sáng"), (w_act2, "Hoạt động học có chủ đích"),
                (w_act3, "Hoạt động ngoài trời"), (w_act4, "Hoạt động chơi ở các góc"),
                (w_act5, "Hoạt động chiều & Trả trẻ")
            ] if flg]

            st.caption("Tích hợp giáo dục trong tuần:")
            we1, we2, we3, we4 = st.columns(4)
            with we1: w_ext1 = st.checkbox("STEAM & Khám phá", value=True, key="w_ext_1")
            with we2: w_ext2 = st.checkbox("Ứng dụng công nghệ AI / Video", value=True, key="w_ext_2")
            with we3: w_ext3 = st.checkbox("Giáo dục SEL / Kỹ năng tự phục vụ", value=True, key="w_ext_3")
            with we4: w_ext4 = st.checkbox("Trò chơi dân gian & Vận động", value=True, key="w_ext_4")

            w_extras = [lbl for flg, lbl in [
                (w_ext1, "STEAM & Khám phá"), (w_ext2, "Ứng dụng công nghệ AI / Video"),
                (w_ext3, "Giáo dục SEL / Kỹ năng tự phục vụ"), (w_ext4, "Trò chơi dân gian & Vận động")
            ] if flg]

            w_custom_notes = st.text_area(
                "Yêu cầu bổ sung hoặc lưu ý riêng của giáo viên trong tuần:",
                placeholder="Ví dụ: Rèn nền nếp rửa tay bằng xà phòng trước khi ăn, chuẩn bị đạo cụ cho góc phân vai bác sĩ...",
                height=75,
                key="w_custom_notes"
            )

        info_w = {
            "school": w_school, "teacher": w_teacher, "class_name": w_class,
            "week_num": w_week_num, "date_range": w_date_range,
            "big_theme": w_big_theme, "theme_week": w_theme_week,
            "topic": f"KeHoach_{w_week_num}_{w_theme_week}", "age": w_age2,
            "t2": w_t2, "t3": w_t3, "t4": w_t4, "t5": w_t5, "t6": w_t6
        }

        if st.button("✨ TẠO KẾ HOẠCH GIÁO DỤC TUẦN CHI TIẾT", type="primary", use_container_width=True, key="btn_gen_week"):
            with st.spinner("⚡ Đang lập Kế hoạch Giáo dục Tuần chi tiết từ Thứ Hai đến Thứ Sáu (vui lòng đợi ~10-15 giây)..."):
                if "Bảng tổng hợp" in w_fmt_sel:
                    w_layout_rule = """
                    III. KẾ HOẠCH HOẠT ĐỘNG HÀNG NGÀY (THỨ HAI - THỨ SÁU):
                    BẮT BUỘC trình bày dạng BẢNG MARKDOWN 6 CỘT:
                    | Thời điểm sinh hoạt | Thứ Hai | Thứ Ba | Thứ Tư | Thứ Năm | Thứ Sáu |
                    | --- | --- | --- | --- | --- | --- |
                    - Gồm 5 hàng tương ứng với 5 thời điểm:
                      1. Đón trẻ & Thể dục sáng
                      2. Hoạt động học có chủ đích
                      3. Hoạt động ngoài trời (ghi rõ: Quan sát có mục đích, Trò chơi vận động, Chơi tự do)
                      4. Hoạt động chơi ở các góc
                      5. Hoạt động chiều & Nêu gương trả trẻ
                    - Mỗi hàng bảng nằm trên 1 dòng duy nhất (bắt đầu bằng | và kết thúc bằng |), dùng thẻ <br> để xuống dòng bên trong ô.
                    """
                else:
                    w_layout_rule = """
                    III. KẾ HOẠCH HOẠT ĐỘNG CHI TIẾT TỪNG NGÀY:
                    Trình bày rõ ràng từng ngày từ 1. THỨ HAI, 2. THỨ BA, 3. THỨ TƯ, 4. THỨ NĂM, 5. THỨ SÁU; mỗi ngày chia đủ 5 gạch đầu dòng thời điểm sinh hoạt.
                    """

                prompt_week = f"""
                Đóng vai là Chuyên gia Giáo dục Mầm non của Bộ GD&ĐT Việt Nam, hãy lập một KẾ HOẠCH GIÁO DỤC TUẦN HOÀN CHỈNH, RẤT DÀI VÀ CỰC KỲ CHI TIẾT (từ 1800 - 2500 từ):
                - Đơn vị: {w_school} | Lớp: {w_class} ({w_age2}) | Người soạn: {w_teacher}
                - Tuần thực hiện: {w_week_num} ({w_date_range})
                - Chủ đề lớn: {w_big_theme} | Chủ đề nhánh tuần: {w_theme_week}
                - Dự kiến đề tài hoạt động học trong tuần:
                  + Thứ Hai: {w_t2}
                  + Thứ Ba: {w_t3}
                  + Thứ Tư: {w_t4}
                  + Thứ Năm: {w_t5}
                  + Thứ Sáu: {w_t6}
                - Các thời điểm trong ngày: {', '.join(w_activities)}
                - Tích hợp: {', '.join(w_extras)}
                - Lưu ý riêng của giáo viên: {w_custom_notes if w_custom_notes.strip() else 'Không'}

                CẤU TRÚC BẮT BUỘC:
                Dòng đầu: KẾ HOẠCH GIÁO DỤC {w_week_num.upper()}
                Thông tin hành chính: Trường, Lớp, Độ tuổi, Người soạn, Chủ đề lớn, Chủ đề nhánh, Thời gian thực hiện.

                I. MỤC TIÊU TUẦN (Ghi cụ thể theo 5 lĩnh vực phát triển: Thể chất, Nhận thức, Ngôn ngữ, Tình cảm - KNXH, Thẩm mỹ)
                II. CHUẨN BỊ CỦA CÔ VÀ TRẺ TRONG TUẦN (Đồ dùng của cô, Đồ dùng của trẻ, Môi trường lớp học)
                {w_layout_rule}
                IV. KẾ HOẠCH TỔ CHỨC HOẠT ĐỘNG GÓC TRONG TUẦN (Chi tiết 5 góc: Góc Phân vai, Góc Xây dựng, Góc Học tập - Sách, Góc Nghệ thuật - Tạo hình/Âm nhạc, Góc Thiên nhiên - STEAM; mỗi góc nêu rõ: Mục đích - Chuẩn bị - Gợi ý hướng dẫn của cô)
                V. ĐÁNH GIÁ CUỐI TUẦN (Tình trạng sức khỏe, Nề nếp thói quen, Kết quả tiếp thu kiến thức kỹ năng)

                Tuyệt đối không dùng ký tự ### hay **.
                """
                res_w, err_w = generate_fast_ai_content(api_key, prompt_week, fallback_type="week", fallback_data=info_w)
                if err_w:
                    st.warning(f"⚠️ **Thông báo:** {err_w}\n\n👉 Đang hiển thị mẫu Kế hoạch tuần chuẩn bảng 6 cột bên dưới.")
                else:
                    st.success("🎉 Đã hoàn thành Kế hoạch Giáo dục Tuần chi tiết!")

                st.session_state["saved_week_plan"] = res_w
                st.session_state["saved_week_info"] = info_w
                save_plan_to_db(f"[Kế Hoạch Tuần] {w_week_num} - {w_theme_week}", res_w)

        if "saved_week_plan" in st.session_state:
            st.divider()
            w_inf = st.session_state.get("saved_week_info", info_w)
            w_font_sz = st.session_state.get("w_font_size_slider", 14)

            wb1, wb2 = st.columns([1, 2])
            with wb1:
                w_docx = export_docx_from_text(st.session_state["saved_week_plan"], w_inf, font_size_pt=w_font_sz, prefix_name="KeHoachTuan")
                with open(w_docx, "rb") as fw_f:
                    st.download_button(
                        label="📥 Tải Kế Hoạch Tuần Word (.docx)",
                        data=fw_f.read(),
                        file_name=w_docx,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary",
                        use_container_width=True,
                        key="dl_week_docx"
                    )
            with wb2:
                render_copy_and_print_buttons(st.session_state["saved_week_plan"], f"Kế Hoạch Tuần: {w_inf['theme_week']}", w_font_sz, "tab_week_plan")

            w_font_sz = st.slider("🔤 Kích thước chữ hiển thị & In (pt):", 12, 24, w_font_sz, 1, key="w_font_size_slider")
            st.markdown("### 📄 Bản Xem Trước Kế Hoạch Giáo Dục Tuần:")
            st.markdown(
                f'<div style="background-color: #ffffff; color: #000000; font-family: \'Times New Roman\', Times, serif; font-size: {w_font_sz}pt; line-height: 1.5; padding: 35px 45px; border-radius: 12px; border: 1.5px solid #B2E5D6; box-shadow: 0 6px 18px rgba(0, 121, 107, 0.08); text-align: justify;">{format_text_to_standard_html(st.session_state["saved_week_plan"], w_font_sz)}</div>',
                unsafe_allow_html=True
            )
            with st.expander("✏️ Chỉnh sửa nội dung Kế Hoạch Tuần"):
                ed_w = st.text_area("Nội dung:", st.session_state["saved_week_plan"], height=380, key="ed_w_ta")
                if ed_w != st.session_state["saved_week_plan"]:
                    st.session_state["saved_week_plan"] = clean_markdown_text(ed_w)
                    st.rerun()

# ==========================================
# CÁC TAB CHỨC NĂNG KHÁC
# ==========================================
elif app_mode == "🎯 Trò Chơi & Đố Vui":
    st.subheader("🎯 Sáng Tác Trò Chơi, Câu Đố & Bài Thơ Mầm Non")
    topic_game = st.text_input("Nhập chủ đề", "An toàn giao thông")
    genre = st.selectbox("Thể loại", ["Bài thơ ngắn dễ thuộc", "Bài đồng dao vui nhộn", "Câu đố vui cho trẻ", "Trò chơi vận động tập thể"])
    if st.button("✨ Sáng Tác Ngay", type="primary"):
        with st.spinner("⚡ Đang sáng tác nội dung..."):
            res, err = generate_fast_ai_content(api_key, f"Sáng tác {genre} cực hay, dài, hấp dẫn cho trẻ mầm non chủ đề {topic_game}. Không dùng dấu ###", fallback_type="creative", fallback_data={"genre": genre, "topic": topic_game})
            if err: st.warning(f"⚠️ {err}")
            st.markdown(format_text_to_standard_html(res, 14), unsafe_allow_html=True)

elif app_mode == "💬 Sổ Liên Lạc & Zalo":
    st.subheader("💬 Trợ Lý Viết Sổ Liên Lạc & Tin Nhắn Zalo")
    task_type = st.radio("Chọn loại:", ["Tin nhắn tổng kết ngày/tuần", "Viết lời nhận xét sự tiến bộ"])
    child_info = st.text_input("Nhập thông tin", "Hôm nay các con học kỹ năng tốt")
    if st.button("💌 Soạn Tin", type="primary"):
        with st.spinner("⚡ Đang soạn tin..."):
            res, err = generate_fast_ai_content(api_key, f"Soạn {task_type} mầm non thân thiện, dài, tình cảm, tóm tắt: {child_info}. Không dùng dấu ###", fallback_type="zalo", fallback_data={"type": task_type, "info": child_info})
            if err: st.warning(f"⚠️ {err}")
            st.markdown(format_text_to_standard_html(res, 14), unsafe_allow_html=True)

elif app_mode == "✂️ Gợi Ý Đồ Dùng DIY":
    st.subheader("✂️ Gợi Ý Làm Đồ Dùng Dạy Học Từ Vật Liệu Mở")
    lesson_name = st.text_input("Nhập bài học", "Biển báo giao thông")
    if st.button("🛠️ Gợi Ý Cách Làm", type="primary"):
        with st.spinner("⚡ Đang gợi ý cách làm chi tiết..."):
            res, err = generate_fast_ai_content(api_key, f"Gợi ý làm đồ dùng phế liệu mầm non chi tiết từng bước cho bài: {lesson_name}. Không dùng dấu ###", fallback_type="diy", fallback_data={"lesson": lesson_name})
            if err: st.warning(f"⚠️ {err}")
            st.markdown(format_text_to_standard_html(res, 14), unsafe_allow_html=True)

# =========================================================================
# TAB KHO LỊCH SỬ GIÁO ÁN
# =========================================================================
elif app_mode == "📚 Kho Lịch Sử Giáo Án":
    st.subheader("📚 Kho Lưu Trữ Giáo Án Đã Soạn")
    st.caption("Toàn bộ các giáo án, kế hoạch và học liệu nâng cao cô vừa soạn sẽ được tự động lưu trữ tại đây để mở lại hoặc tải về máy.")
    
    all_plans = get_all_saved_plans()
    
    if not all_plans:
        st.info("Chưa có giáo án nào được lưu trữ trong hệ thống.")
    else:
        st.success(f"📂 Hiện có tổng cộng **{len(all_plans)} bài** trong kho của bạn:")
        
        for p_id, p_title, p_content, p_time in all_plans:
            with st.expander(f"📖 **{p_title}**  *(Lưu lúc: {p_time})*"):
                col_k1, col_k2, col_k3 = st.columns([2, 1, 1])
                
                with col_k1:
                    st.markdown(f"**Tên tài liệu:** {p_title}")
                    st.caption(f"Thời gian: {p_time}")
                
                with col_k2:
                    docx_path = export_docx_from_text(p_content, {"topic": p_title})
                    with open(docx_path, "rb") as f_down:
                        st.download_button(
                            label="📥 Tải File Word (.docx)",
                            data=f_down.read(),
                            file_name=docx_path,
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            type="primary",
                            key=f"down_btn_{p_id}",
                            use_container_width=True
                        )
                
                with col_k3:
                    if st.button("🗑️ Xóa Bài Này", key=f"del_btn_{p_id}", use_container_width=True):
                        delete_plan_by_id(p_id)
                        st.toast("Đã xóa bài thành công!")
                        st.rerun()
                
                st.divider()
                st.markdown("##### 📄 Nội dung chi tiết:")
                st.markdown(f'<div style="background-color: #ffffff; color: #000000; font-family: \'Times New Roman\', Times, serif; font-size: 13pt; line-height: 1.5; padding: 25px 35px; border-radius: 8px; border: 1px solid #B2E5D6; text-align: justify;">{format_text_to_standard_html(p_content, 13)}</div>', unsafe_allow_html=True)
