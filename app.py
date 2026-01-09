import streamlit as st
import io
import json
import fitz
from google import genai
from pptx import Presentation
from pptx.util import Emu, Pt
from PIL import Image

# 樣式與顏色導入
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# 1. 狀態初始化
if 'authenticated' not in st.session_state:
    st.session_state.authenticated = False
if 'active_key' not in st.session_state:
    st.session_state.active_key = ""

# --- 採用您之前驗證成功的「穩定版」連線語法 ---
def get_gemini_client(api_key):
    """
    回歸使用字典格式設定 http_options，這是您環境中驗證最穩定的方式
    """
    return genai.Client(api_key=api_key, http_options={'api_version': 'v1'})

# --- Token 估算器 ---
def estimate_cost(num_pages):
    """估算 2026 年 Gemini 2.0 Flash 費用"""
    input_tokens = num_pages * 2500
    output_tokens = num_pages * 1000
    usd_to_twd = 31
    # 費率：Input $0.1/1M, Output $0.3/1M
    cost_usd = (input_tokens / 1000000 * 0.1) + (output_tokens / 1000000 * 0.3)
    return {
        "total_tokens": input_tokens + output_tokens,
        "cost_twd": round(cost_usd * usd_to_twd, 3)
    }

def get_gemini_response(image_bytes, api_key):
    """AI 視覺解析 (移除 config 以避開 400 錯誤)"""
    client = get_gemini_client(api_key)
    model_id = "gemini-2.0-flash" 
    
    prompt = """
    分析這張簡報圖片，提取所有文字內容與佈局。
    直接回傳一個 JSON 物件，包含：
    - "background_color": [R, G, B]
    - "elements": [
        {"text": "內容", "rect": [top, left, bottom, right], "font_size": 18, "color": [R,G,B], "is_bold": bool, "alignment": "left/center/right"}
    ]
    不要包含任何解釋文字或 Markdown 標籤。
    """
    response = client.models.generate_content(
        model=model_id,
        contents=[prompt, Image.open(io.BytesIO(image_bytes))]
    )
    raw_text = response.text.strip().replace('```json', '').replace('```', '')
    return json.loads(raw_text)

def pdf_to_dual_pptx(pdf_file, api_key):
    """雙頁模式：原圖頁 + AI 還原頁"""
    pdf_stream = io.BytesIO(pdf_file.read())
    doc = fitz.open(stream=pdf_stream, filetype="pdf")
    prs = Presentation()
    
    progress_bar = st.progress(0)
    for page_num, page in enumerate(doc):
        pdf_w, pdf_h = page.rect.width, page.rect.height
        sw, sh = Emu(int(pdf_w * 12700)), Emu(int(pdf_h * 12700))
        if page_num == 0:
            prs.slide_width, prs.slide_height = sw, sh

        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
        img_bytes = pix.tobytes("png")

        # 頁面 1: 原圖
        slide_orig = prs.slides.add_slide(prs.slide_layouts[6])
        slide_orig.shapes.add_picture(io.BytesIO(img_bytes), 0, 0, width=sw, height=sh)

        # 頁面 2: AI 還原 (若失敗則直接拋出異常)
        slide_ai = prs.slides.add_slide(prs.slide_layouts[6])
        ai_data = get_gemini_response(img_bytes, api_key)
        
        # 背景色
        bg_rgb = ai_data.get("background_color", [255, 255, 255])
        fill = slide_ai.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(bg_rgb[0], bg_rgb[1], bg_rgb[2])
        
        for el in ai_data.get("elements", []):
            t = Emu(int(el["rect"][0] * sh / 1000))
            l = Emu(int(el["rect"][1] * sw / 1000))
            h = Emu(int((el["rect"][2] - el["rect"][0]) * sh / 1000))
            w = Emu(int((el["rect"][3] - el["rect"][1]) * sw / 1000))
            
            txBox = slide_ai.shapes.add_textbox(l, t, w, h)
            p = txBox.text_frame.paragraphs[0]
            p.text = el.get("text", "")
            p.font.size = Pt(el.get("font_size", 14))
            p.font.bold = el.get("is_bold", False)
            rgb = el.get("color", [0, 0, 0])
            p.font.color.rgb = RGBColor(rgb[0], rgb[1], rgb[2])
            
            align_map = {"center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
            p.alignment = align_map.get(el.get("alignment", "left").lower(), PP_ALIGN.LEFT)

        progress_bar.progress((page_num + 1) / len(doc))

    doc.close()
    pptx_io = io.BytesIO()
    prs.save(pptx_io)
    return pptx_io.getvalue()

# --- UI 介面 ---
st.set_page_config(page_title="AI 雙頁還原工具", layout="wide")
st.title("📄 AI 簡報還原：雙頁對照與 Token 監控")

with st.sidebar:
    st.header("🔑 授權")
    api_key_input = st.text_input("輸入 Gemini API Key", type="password")
    if st.button("驗證金鑰"):
        if api_key_input:
            try:
                # 採用您確認可行的驗證語法
                client = get_gemini_client(api_key_input)
                client.models.list()
                st.session_state.authenticated = True
                st.session_state.active_key = api_key_input
                st.success("金鑰驗證成功！")
            except Exception as e:
                st.error(f"驗證失敗: {e}")

if st.session_state.authenticated:
    uploaded_file = st.file_uploader("選擇 PDF 檔案", type="pdf")
    if uploaded_file:
        pdf_temp = fitz.open(stream=uploaded_file.read(), filetype="pdf")
        page_count = len(pdf_temp)
        uploaded_file.seek(0)
        
        # Token 估算器區塊
        st.subheader("💰 消耗預估")
        est = estimate_cost(page_count)
        c1, c2 = st.columns(2)
        c1.metric("預計消耗 Tokens", f"{est['total_tokens']:,}")
        c2.metric("預計費用 (TWD)", f"NT$ {est['cost_twd']}")

        if st.button("✨ 開始雙頁轉換", use_container_width=True):
            with st.spinner("AI 解析中..."):
                try:
                    output_data = pdf_to_dual_pptx(uploaded_file, st.session_state.active_key)
                    st.success("成功！")
                    st.download_button("📥 下載雙頁 PPTX", output_data, file_name="AI_Result.pptx")
                except Exception as e:
                    st.error(f"轉換失敗: {e}")
else:
    st.info("請先在側邊欄驗證 API Key。")