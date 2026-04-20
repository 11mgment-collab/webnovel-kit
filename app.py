import streamlit as st
from anthropic import Anthropic
from dotenv import load_dotenv
from docx import Document
import os
import subprocess
import tempfile
import qrcode
from io import BytesIO
import json
from datetime import datetime
from PIL import Image, ImageDraw, ImageFont
import psd_tools
import streamlit.components.v1 as components
from openai import OpenAI
import requests
from bs4 import BeautifulSoup

load_dotenv()
anthropic_client = Anthropic()
openai_client = OpenAI()

# 페이지 설정
st.set_page_config(
    page_title="웹소설 소개자료 생성기",
    page_icon="📖",
    layout="wide",
    initial_sidebar_state="expanded"
)

# CSS 스타일
st.markdown("""
    <style>
    .main { padding: 20px; }
    .stTabs [data-baseweb="tab-list"] { gap: 2px; }
    .stTabs [data-baseweb="tab"] { padding: 10px 20px; }
    .copy-btn { 
        background-color: #4CAF50; 
        color: white; 
        padding: 8px 12px; 
        border-radius: 4px;
        cursor: pointer;
        border: none;
        margin-left: 10px;
    }
    .section-box {
        background-color: #f0f2f6;
        padding: 15px;
        border-radius: 8px;
        margin: 10px 0;
    }
    .character-card {
        background-color: white;
        border: 1px solid #ddd;
        border-radius: 8px;
        padding: 10px;
        margin: 5px;
        display: inline-block;
        text-align: center;
    }
    .mermaid-container {
        background-color: white;
        border: 1px solid #ddd;
        border-radius: 8px;
        padding: 15px;
        margin: 10px 0;
    }
    </style>
""", unsafe_allow_html=True)

st.title("📖 웹소설 자동 소개자료 생성기")
st.markdown("원고와 캐릭터 이미지를 업로드하면 AI가 한국어 + 영어 + 태국어로 자동 분석하고 번역합니다.")

# 사이드바 설정
st.sidebar.header("⚙️ 설정")
model_name = "claude-sonnet-4-5"
st.sidebar.info(f"사용 모델: {model_name}")

# API 키 입력
st.sidebar.subheader("🔑 API 키 설정")
anthropic_key = st.sidebar.text_input("Anthropic API 키", value=os.getenv("ANTHROPIC_API_KEY", ""), type="password")
openai_key = st.sidebar.text_input("OpenAI API 키 (DALL-E용)", value=os.getenv("OPENAI_API_KEY", ""), type="password")

if anthropic_key:
    os.environ["ANTHROPIC_API_KEY"] = anthropic_key
if openai_key:
    os.environ["OPENAI_API_KEY"] = openai_key

# 파일 읽기 함수들
def read_txt_file(uploaded_file):
    """TXT 파일 읽기"""
    try:
        return uploaded_file.read().decode("utf-8")
    except Exception as e:
        st.error(f"TXT 파일 읽기 오류: {e}")
        return None

def read_docx_file(uploaded_file):
    """DOCX 파일 읽기"""
    try:
        doc = Document(uploaded_file)
        text = "\n".join([para.text for para in doc.paragraphs])
        return text
    except Exception as e:
        st.error(f"DOCX 파일 읽기 오류: {e}")
        return None

def read_hwp_file(uploaded_file):
    """HWP 파일 읽기 (LibreOffice로 TXT 변환)"""
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".hwp") as tmp_hwp:
            tmp_hwp.write(uploaded_file.read())
            tmp_hwp_path = tmp_hwp.name
        
        tmp_txt_path = tmp_hwp_path.replace(".hwp", ".txt")
        subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "txt", "--outdir", os.path.dirname(tmp_txt_path), tmp_hwp_path],
            check=True,
            capture_output=True,
            timeout=30
        )
        
        with open(tmp_txt_path, "r", encoding="utf-8") as f:
            text = f.read()
        
        os.remove(tmp_hwp_path)
        if os.path.exists(tmp_txt_path):
            os.remove(tmp_txt_path)
        
        return text
    except Exception as e:
        st.warning(f"HWP 변환 실패: {e}\nTXT나 DOCX 형식으로 변환 후 업로드해주세요.")
        return None

def read_psd_file(uploaded_file):
    """PSD 파일 읽기"""
    try:
        psd = psd_tools.PSDImage.open(uploaded_file)
        # PSD의 첫 번째 레이어를 PIL 이미지로 변환
        layer = psd[0]  # 첫 번째 레이어
        img = layer.as_PIL()
        return img
    except Exception as e:
        st.error(f"PSD 파일 읽기 오류: {e}")
        return None

# 이미지 처리 함수들
def process_image_file(uploaded_file):
    """이미지 파일 처리"""
    try:
        if uploaded_file.name.lower().endswith('.psd'):
            return read_psd_file(uploaded_file)
        else:
            return Image.open(uploaded_file)
    except Exception as e:
        st.error(f"이미지 파일 처리 오류: {e}")
        return None

# 화수 추출 함수들
import re

def extract_chapters_from_filename(filename):
    """파일명에서 화수 추출"""
    # 확장자 제거
    name = os.path.splitext(filename)[0]
    
    # 패턴들 시도
    patterns = [
        r'\d+~\d+화',  # 1~68화
        r'\d+-\d+화',  # 1-100화
        r'complete\s*\d+',  # complete 120
        r'\d+화',  # 120화
        r'\d+',  # 마지막 숫자
    ]
    
    for pattern in patterns:
        matches = re.findall(pattern, name, re.IGNORECASE)
        if matches:
            last_match = matches[-1]
            if '~' in last_match:
                num = last_match.split('~')[-1].replace('화', '')
            elif '-' in last_match:
                num = last_match.split('-')[-1].replace('화', '')
            elif 'complete' in last_match.lower():
                num = re.search(r'\d+', last_match).group()
            else:
                num = re.search(r'\d+', last_match).group()
            
            try:
                return int(num)
            except:
                continue
    return None

def extract_chapters_from_content(content):
    """원고 내용에서 화수 추출"""
    # 첫 1000자에서 검색
    text = content[:1000]
    
    # 패턴: "제 123 화", "123화", "Episode 123" 등
    patterns = [
        r'제\s*\d+\s*화',
        r'\d+\s*화',
        r'Episode\s*\d+',
        r'Chapter\s*\d+',
    ]
    
    for pattern in patterns:
        matches = re.findall(pattern, text, re.IGNORECASE)
        if matches:
            last_match = matches[-1]
            num = re.search(r'\d+', last_match).group()
            try:
                return int(num)
            except:
                continue
    return None

# 웹 검색 함수들
def search_kakaopage(title):
    """카카오페이지 검색"""
    try:
        url = f"https://page.kakao.com/search/result?keyword={title}&category=ALL"
        headers = {'User-Agent': 'Mozilla/5.0'}
        response = requests.get(url, headers=headers)
        soup = BeautifulSoup(response.text, 'html.parser')
        # 검색 결과 파싱 (실제 구조에 맞게 조정 필요)
        results = soup.find_all('div', class_='result-item')
        if results:
            first = results[0]
            title_elem = first.find('h3')
            author_elem = first.find('span', class_='author')
            chapters_elem = first.find('span', class_='chapters')
            return {
                'title': title_elem.text.strip() if title_elem else title,
                'author': author_elem.text.strip() if author_elem else '',
                'total_chapters': chapters_elem.text.strip() if chapters_elem else ''
            }
    except Exception as e:
        st.warning(f"카카오페이지 검색 실패: {e}")
    return None

def search_naver_series(title):
    """네이버시리즈 검색"""
    try:
        url = f"https://series.naver.com/search/search.series?t=ALL&q={title}"
        headers = {'User-Agent': 'Mozilla/5.0'}
        response = requests.get(url, headers=headers)
        soup = BeautifulSoup(response.text, 'html.parser')
        # 검색 결과 파싱
        results = soup.find_all('li', class_='lst')
        if results:
            first = results[0]
            title_elem = first.find('strong', class_='tit')
            author_elem = first.find('span', class_='author')
            chapters_elem = first.find('span', class_='num')
            return {
                'title': title_elem.text.strip() if title_elem else title,
                'author': author_elem.text.strip() if author_elem else '',
                'total_chapters': chapters_elem.text.strip() if chapters_elem else ''
            }
    except Exception as e:
        st.warning(f"네이버시리즈 검색 실패: {e}")
    return None

def search_ridibooks(title):
    """리디북스 검색"""
    try:
        url = f"https://ridibooks.com/search?q={title}"
        headers = {'User-Agent': 'Mozilla/5.0'}
        response = requests.get(url, headers=headers)
        soup = BeautifulSoup(response.text, 'html.parser')
        # 검색 결과 파싱
        results = soup.find_all('div', class_='book')
        if results:
            first = results[0]
            title_elem = first.find('h3')
            author_elem = first.find('span', class_='author')
            chapters_elem = first.find('span', class_='chapters')
            return {
                'title': title_elem.text.strip() if title_elem else title,
                'author': author_elem.text.strip() if author_elem else '',
                'total_chapters': chapters_elem.text.strip() if chapters_elem else ''
            }
    except Exception as e:
        st.warning(f"리디북스 검색 실패: {e}")
    return None

def search_webnovel_info(title):
    """웹소설 정보 검색"""
    platforms = [
        ('카카오페이지', search_kakaopage),
        ('네이버시리즈', search_naver_series),
        ('리디북스', search_ridibooks)
    ]
    
    for platform_name, search_func in platforms:
        result = search_func(title)
        if result:
            result['platform'] = platform_name
            return result
    return None

# Claude API 호출 함수

def extract_response_text(response):
    if isinstance(response, dict):
        if "completion" in response:
            return response["completion"]
        if "content" in response:
            return response["content"]
    if hasattr(response, "content"):
        content = response.content
        if isinstance(content, list) and content:
            first = content[0]
            if hasattr(first, "text"):
                return first.text
            if isinstance(first, dict) and "text" in first:
                return first["text"]
        if isinstance(content, str):
            return content
    if hasattr(response, "completion"):
        return response.completion
    return str(response)


def analyze_korean(manuscript, cover_info=None):
    """한국어 분석"""
    cover_text = ""
    if cover_info:
        cover_text = f"""
표지에서 추출된 정보 (참고용):
제목: {cover_info.get('title', '')}
작가: {cover_info.get('author', '')}
총 화수: {cover_info.get('total_chapters', '')}
"""
    
    prompt = f"""아래 웹소설 원고를 분석해서 다음 형식으로 작성해줘:

## 1. 제목
[책 제목]

## 2. 작가
[추측되는 작가 이름]

## 3. 총화수
[추측되는 총 화수]

## 4. 등장인물 설명
[등장인물1: 외모와 성격 설명, 역할]
[등장인물2: 외모와 성격 설명, 역할]

## 5. 인물관계도
[인물관계도 설명 또는 mermaid 문법 사용]

## 6. 로그라인
[한 줄 요약]

## 7. 줄거리 요약
[스포일러 없는 줄거리 요약 (150-200자)]

## 8. 해시태그
[해시태그1, 해시태그2, 해시태그3, 해시태그4, 해시태그5, 해시태그6, 해시태그7, 해시태그8, 해시태그9, 해시태그10]

## 9. 셀링포인트
[셀링포인트1]
[셀링포인트2]
[셀링포인트3]

{cover_text}
원고 (최대 3000자):
{manuscript[:3000]}
"""
    
    response = anthropic_client.messages.create(
        model=model_name,
        max_tokens=2000,
        messages=[{"role": "user", "content": prompt}]
    )
    response_text = extract_response_text(response)
    return response_text

def translate_to_english(korean_data):
    """영어 번역 (국제 플랫폼 스타일)"""
    prompt = f"""다음 한국 웹소설 분석 데이터를 영어로 번역해주세요. 
국제 플랫폼(Wattpad, NovelUpdates 등)에 맞는 자연스러운 영어로 작성해줘.
다음 형식으로 작성해줘:

## 1. Title
[영어 제목]

## 2. Author
[영어 작가 이름]

## 3. Total Chapters
[영어 총 화수]

## 4. Character Descriptions
[영어 등장인물 설명]

## 5. Character Relationship Diagram
[영어 인물관계도]

## 6. Logline
[영어 로그라인]

## 7. Synopsis
[영어 줄거리 요약]

## 8. Hashtags
[영어 해시태그]

## 9. Selling Points
[영어 셀링포인트]

원본 데이터:
{korean_data}
"""
    
    response = anthropic_client.messages.create(
        model=model_name,
        max_tokens=2000,
        messages=[{"role": "user", "content": prompt}]
    )
    response_text = extract_response_text(response)
    return response_text

def translate_to_thai(korean_data):
    """태국어 번역 (ReadAWrite, Dek-D 스타일)"""
    prompt = f"""다음 한국 웹소설 분석 데이터를 태국어로 번역해주세요.
태국 독서 커뮤니티(ReadAWrite, Dek-D 등)에서 인기있는 자연스러운 태국어로 작성해줘.
다음 형식으로 작성해줘:

## 1. ชื่อเรื่อง
[태국어 제목]

## 2. ผู้เขียน
[태국어 작가 이름]

## 3. จำนวนตอนทั้งหมด
[태국어 총 화수]

## 4. คำอธิบายตัวละคร
[태국어 등장인물 설명]

## 5. แผนผังความสัมพันธ์ตัวละคร
[태국어 인물관계도]

## 6. บทนำ
[태국어 로그라인]

## 7. สรุปเนื้อเรื่อง
[태국어 줄거리 요약]

## 8. แฮชแท็ก
[태국어 해시태그]

## 9. จุดขาย
[태국어 셀링포인트]

원본 데이터:
{korean_data}
"""
    
    response = anthropic_client.messages.create(
        model=model_name,
        max_tokens=2000,
        messages=[{"role": "user", "content": prompt}]
    )
    response_text = extract_response_text(response)
    return response_text

# DALL-E 이미지 생성 함수
def generate_character_image(character_name, character_description, manuscript_context):
    """DALL-E 3로 캐릭터 이미지 생성"""
    try:
        prompt = f"""Create a detailed character portrait for a web novel character.

Character Name: {character_name}
Description: {character_description}

Context from the story: {manuscript_context[:500]}

Create a high-quality, detailed portrait that captures the character's appearance and personality. Make it suitable for a web novel cover or character illustration. Focus on facial features, expression, and overall aesthetic that matches Korean web novel style."""

        response = openai_client.images.generate(
            model="dall-e-3",
            prompt=prompt,
            size="1024x1024",
            quality="standard",
            n=1,
        )

        image_url = response.data[0].url
        return image_url
    except Exception as e:
        st.error(f"이미지 생성 실패: {e}")
        return None

# 캐릭터 구조화 추출
def extract_characters_structured(manuscript):
    prompt = f"""아래 웹소설 원고를 분석해서 등장인물 정보를 JSON 형식으로만 반환해줘.
코드블록(```)이나 다른 설명 없이 순수 JSON만 반환:

{{
  "characters": [
    {{
      "name": "캐릭터 이름",
      "role": "주인공/히로인/빌런/조연",
      "gender": "남/여",
      "appearance": "외모 묘사 (머리색, 눈색, 체형, 특징 등 상세히)",
      "personality": "성격 묘사",
      "background": "배경/직업/신분",
      "dalle_prompt": "Portrait of [detailed English description], Korean webtoon illustration style, high quality, detailed face, soft lighting"
    }}
  ],
  "relationships": [
    {{
      "from": "캐릭터A 이름",
      "to": "캐릭터B 이름",
      "label": "관계 (예: 연인, 라이벌, 친구, 적)"
    }}
  ]
}}

원고 (최대 4000자):
{manuscript[:4000]}
"""
    response = anthropic_client.messages.create(
        model=model_name,
        max_tokens=2000,
        messages=[{"role": "user", "content": prompt}]
    )
    text = extract_response_text(response)
    try:
        json_match = re.search(r'\{[\s\S]*\}', text)
        if json_match:
            return json.loads(json_match.group())
    except Exception as e:
        st.error(f"캐릭터 파싱 오류: {e}\n원본: {text[:300]}")
    return None


def generate_mermaid_from_data(characters_data):
    chars = characters_data.get('characters', [])
    rels = characters_data.get('relationships', [])

    lines = ["graph LR"]
    role_styles = {
        '주인공': 'fill:#4a90d9,color:white',
        '히로인': 'fill:#e87ba0,color:white',
        '빌런': 'fill:#c0392b,color:white',
        '조연': 'fill:#7f8c8d,color:white',
    }

    for char in chars:
        safe = re.sub(r'[^\w가-힣]', '_', char['name'])
        lines.append(f'  {safe}["{char["name"]}\n{char["role"]}"]')

    for rel in rels:
        f = re.sub(r'[^\w가-힣]', '_', rel['from'])
        t = re.sub(r'[^\w가-힣]', '_', rel['to'])
        lines.append(f'  {f} -->|"{rel["label"]}"| {t}')

    for char in chars:
        safe = re.sub(r'[^\w가-힣]', '_', char['name'])
        style = role_styles.get(char.get('role', ''), 'fill:#95a5a6,color:white')
        lines.append(f'  style {safe} {style}')

    return '\n'.join(lines)


def render_mermaid(diagram_code):
    html = f"""<!DOCTYPE html>
<html>
<body style="margin:0;background:#fafafa;">
<div class="mermaid" style="font-size:15px;padding:10px;">
{diagram_code}
</div>
<script src="https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.min.js"></script>
<script>mermaid.initialize({{startOnLoad:true,theme:'default',flowchart:{{curve:'basis'}}}});</script>
</body>
</html>"""
    components.html(html, height=450, scrolling=True)


def create_visual_relationship_image(characters_data, char_images_dict):
    import math

    chars = characters_data.get('characters', [])
    rels = characters_data.get('relationships', [])

    W, H = 1200, 900
    canvas = Image.new('RGB', (W, H), '#f8f9fa')
    draw = ImageDraw.Draw(canvas)

    try:
        font_name = ImageFont.truetype("/System/Library/Fonts/AppleSDGothicNeo.ttc", 15)
        font_role = ImageFont.truetype("/System/Library/Fonts/AppleSDGothicNeo.ttc", 12)
        font_rel = ImageFont.truetype("/System/Library/Fonts/AppleSDGothicNeo.ttc", 11)
    except Exception:
        font_name = ImageFont.load_default()
        font_role = font_name
        font_rel = font_name

    n = len(chars)
    cx, cy = W // 2, H // 2
    radius = min(W, H) // 3

    pos = {}
    for i, char in enumerate(chars):
        angle = (2 * math.pi * i / n) - math.pi / 2
        x = cx + int(radius * math.cos(angle))
        y = cy + int(radius * math.sin(angle))
        pos[char['name']] = (x, y)

    for rel in rels:
        fn, tn = rel.get('from', ''), rel.get('to', '')
        if fn in pos and tn in pos:
            x1, y1 = pos[fn]
            x2, y2 = pos[tn]
            draw.line([(x1, y1), (x2, y2)], fill='#bbbbbb', width=2)
            mx, my = (x1 + x2) // 2, (y1 + y2) // 2
            label = rel.get('label', '')
            bbox = draw.textbbox((0, 0), label, font=font_rel)
            lw = bbox[2] - bbox[0] + 12
            lh = bbox[3] - bbox[1] + 6
            draw.rectangle([mx - lw//2, my - lh//2, mx + lw//2, my + lh//2], fill='white', outline='#cccccc')
            draw.text((mx - lw//2 + 6, my - lh//2 + 3), label, fill='#555555', font=font_rel)

    THUMB = 110
    role_colors = {
        '주인공': '#4a90d9', '히로인': '#e87ba0',
        '빌런': '#c0392b', '조연': '#7f8c8d',
    }

    for char in chars:
        name = char['name']
        x, y = pos[name]
        color = role_colors.get(char.get('role', ''), '#95a5a6')

        if name in char_images_dict:
            ci = char_images_dict[name].copy().convert('RGBA')
            ci = ci.resize((THUMB, THUMB), Image.LANCZOS)
            mask = Image.new('L', (THUMB, THUMB), 0)
            ImageDraw.Draw(mask).ellipse([0, 0, THUMB - 1, THUMB - 1], fill=255)
            canvas.paste(ci, (x - THUMB // 2, y - THUMB // 2), mask)
            draw.ellipse([x - THUMB//2 - 3, y - THUMB//2 - 3, x + THUMB//2 + 3, y + THUMB//2 + 3],
                         outline=color, width=4)
        else:
            draw.ellipse([x - 55, y - 55, x + 55, y + 55], fill=color, outline='white', width=3)
            init = name[0] if name else '?'
            draw.text((x - 10, y - 14), init, fill='white', font=font_name)

        nb = draw.textbbox((0, 0), name, font=font_name)
        nw = nb[2] - nb[0] + 14
        draw.rectangle([x - nw//2, y + THUMB//2 + 5, x + nw//2, y + THUMB//2 + 24],
                       fill=color, outline=color)
        draw.text((x - nw//2 + 7, y + THUMB//2 + 6), name, fill='white', font=font_name)

        role_text = char.get('role', '')
        rb = draw.textbbox((0, 0), role_text, font=font_role)
        rw = rb[2] - rb[0] + 10
        draw.rectangle([x - rw//2, y + THUMB//2 + 27, x + rw//2, y + THUMB//2 + 44],
                       fill='white', outline='#dddddd')
        draw.text((x - rw//2 + 5, y + THUMB//2 + 28), role_text, fill='#666666', font=font_role)

    return canvas


# 결과 표시 함수
def display_results(korean_data, english_data, thai_data, character_images, cover_image):
    """탭으로 구분된 결과 표시"""
    tab1, tab2, tab3 = st.tabs(["🇰🇷 한국어", "🇺🇸 English", "🇹🇭 ไทย"])
    
    with tab1:
        display_language_content(korean_data, "korean", character_images, cover_image)
    
    with tab2:
        if english_data:
            display_language_content(english_data, "english", character_images, cover_image)
        else:
            st.warning("영어 번역 실패")
    
    with tab3:
        if thai_data:
            display_language_content(thai_data, "thai", character_images, cover_image)
        else:
            st.warning("태국어 번역 실패")

def display_language_content(data, lang, character_images, cover_image):
    """언어별 콘텐츠 표시"""
    # 표지 이미지
    if cover_image:
        st.subheader("📖 표지 이미지")
        st.image(cover_image, caption="업로드된 표지 이미지", width=300)
    
    # 응답 텍스트 그대로 표시
    st.markdown(data)
    
    # 캐릭터 이미지들 (응답 텍스트와 별도로 표시)
    if character_images:
        st.subheader("👥 캐릭터 이미지들")
        cols = st.columns(min(len(character_images), 4))
        for i, (name, img) in enumerate(character_images.items()):
            with cols[i % len(cols)]:
                st.image(img, caption=name, width=120)

# 메인 UI
col1, col2 = st.columns([0.6, 0.4])

with col1:
    st.subheader("📁 파일 업로드")
    uploaded_files = st.file_uploader(
        "원고 파일을 업로드하세요 (TXT, DOCX, HWP, 여러 개 가능)",
        type=["txt", "docx", "hwp"],
        accept_multiple_files=True
    )
    
    st.subheader("🖼️ 표지 이미지 업로드")
    cover_image_file = st.file_uploader("표지 이미지를 업로드하세요", type=["jpg", "jpeg", "png", "webp", "bmp", "gif", "psd"], key="cover")

with col2:
    st.subheader("👤 캐릭터 이미지 업로드")
    character_image_files = st.file_uploader(
        "캐릭터 이미지를 업로드하세요 (여러 개 가능)",
        type=["jpg", "jpeg", "png", "webp", "bmp", "gif", "psd"],
        accept_multiple_files=True,
        key="characters"
    )
    
    st.subheader("🔗 QR 코드 생성")
    qr_url = st.text_input("URL을 입력하면 QR 코드를 생성합니다")

# 파일 읽기
manuscript = ""
cover_image = None
character_images = {}
auto_detected_chapters = None
detection_source = ""

if uploaded_files:
    st.subheader("📋 업로드된 원고 파일 목록")
    file_contents = []
    max_chapters = 0
    for i, uploaded_file in enumerate(uploaded_files, 1):
        st.write(f"{i}. {uploaded_file.name} ({uploaded_file.size} bytes)")
        
        content = ""
        if uploaded_file.type == "text/plain" or uploaded_file.name.endswith(".txt"):
            content = read_txt_file(uploaded_file)
        elif uploaded_file.name.endswith(".docx"):
            content = read_docx_file(uploaded_file)
        elif uploaded_file.name.endswith(".hwp"):
            content = read_hwp_file(uploaded_file)
        
        if content:
            file_contents.append(content)
            st.success(f"✅ {uploaded_file.name} 읽음 ({len(content)} 자)")
            
            # 파일명에서 화수 추출
            chapters_from_filename = extract_chapters_from_filename(uploaded_file.name)
            if chapters_from_filename and chapters_from_filename > max_chapters:
                max_chapters = chapters_from_filename
                detection_source = f"파일명에서 자동 감지: {uploaded_file.name} → {max_chapters}화"
            
            # 내용에서 화수 추출 (파일명에서 못 찾았을 때)
            if not max_chapters:
                chapters_from_content = extract_chapters_from_content(content)
                if chapters_from_content and chapters_from_content > max_chapters:
                    max_chapters = chapters_from_content
                    detection_source = f"원고 내용에서 자동 감지: {max_chapters}화"
        else:
            st.error(f"❌ {uploaded_file.name} 읽기 실패")
    
    # 내용 합치기
    manuscript = "\n\n".join(file_contents)
    if manuscript:
        st.success(f"📖 총 원고 길이: {len(manuscript)} 자")
        if max_chapters:
            auto_detected_chapters = max_chapters
            st.info(detection_source)
    else:
        st.error("원고 파일을 읽을 수 없습니다.")

# 표지 이미지 처리
cover_info = None
if cover_image_file is not None:
    cover_image = process_image_file(cover_image_file)
    if cover_image:
        st.success(f"✅ 표지 이미지 읽음: {cover_image_file.name}")
        st.image(cover_image, caption="표지 이미지 미리보기", width=200)

# 웹소설 정보 입력
st.subheader("📚 웹소설 정보 입력")
col1, col2 = st.columns([0.7, 0.3])

with col1:
    title_input = st.text_input("제목", key="title_input")
    author_input = st.text_input("작가", key="author_input")
    total_chapters_input = st.number_input("총 화수", min_value=0, value=auto_detected_chapters or 0, key="chapters_input")

with col2:
    platform = st.selectbox(
        "플랫폼 선택",
        ["카카오페이지", "네이버시리즈", "리디북스", "기타"],
        key="platform_select"
    )
    
    if st.button("🔍 검색", key="search_btn"):
        if title_input:
            with st.spinner("🔍 플랫폼에서 정보 검색 중..."):
                if platform == "카카오페이지":
                    result = search_kakaopage(title_input)
                elif platform == "네이버시리즈":
                    result = search_naver_series(title_input)
                elif platform == "리디북스":
                    result = search_ridibooks(title_input)
                else:
                    st.info("기타 플랫폼은 수동 입력해주세요.")
                    result = None
                
                if result:
                    st.success(f"✅ {platform}에서 정보 찾음!")
                    # 입력 칸에 자동 채우기
                    st.session_state.title_input = result.get('title', title_input)
                    st.session_state.author_input = result.get('author', '')
                    st.session_state.chapters_input = int(result.get('total_chapters', '0')) if result.get('total_chapters', '').isdigit() else 0
                    st.rerun()
                else:
                    st.warning("❌ 검색 결과 없음. 직접 입력해주세요.")
        else:
            st.warning("제목을 입력해주세요.")

cover_info = {
    'title': title_input,
    'author': author_input,
    'total_chapters': str(total_chapters_input),
    'platform': platform
}

# 캐릭터 이미지 처리
if character_image_files:
    for img_file in character_image_files:
        img = process_image_file(img_file)
        if img:
            # 파일명에서 캐릭터 이름 추출 (확장자 제거)
            char_name = os.path.splitext(img_file.name)[0]
            character_images[char_name] = img
            st.success(f"✅ 캐릭터 이미지 읽음: {img_file.name} → {char_name}")

# 캐릭터 분석 & 인물관계도 섹션
st.divider()
st.subheader("🧑‍🤝‍🧑 캐릭터 분석 & 인물관계도")

if manuscript:
    if st.button("🔍 캐릭터 분석 시작", use_container_width=False):
        with st.spinner("원고에서 캐릭터 분석 중..."):
            cd = extract_characters_structured(manuscript)
            if cd:
                st.session_state['characters_data'] = cd
                st.session_state['char_gen_images'] = {}
                st.success(f"✅ {len(cd.get('characters', []))}명 캐릭터 발견!")
            else:
                st.error("캐릭터 분석 실패. 다시 시도해주세요.")

    if 'characters_data' in st.session_state:
        cd = st.session_state['characters_data']
        chars = cd.get('characters', [])

        # 캐릭터 카드
        st.markdown("#### 등장인물")
        card_cols = st.columns(min(len(chars), 4))
        for i, char in enumerate(chars):
            with card_cols[i % min(len(chars), 4)]:
                role_emoji = {'주인공': '⭐', '히로인': '💕', '빌런': '😈', '조연': '👤'}.get(char.get('role', ''), '👤')
                st.markdown(f"**{role_emoji} {char['name']}**")
                st.caption(f"역할: {char.get('role', '')}")
                st.caption(f"성별: {char.get('gender', '')}")
                appearance = char.get('appearance', '')
                st.caption(f"외모: {appearance[:70]}{'...' if len(appearance) > 70 else ''}")
                personality = char.get('personality', '')
                st.caption(f"성격: {personality[:60]}{'...' if len(personality) > 60 else ''}")

        # DALL-E 이미지 생성
        st.markdown("#### 캐릭터 이미지 생성")
        if not openai_key:
            st.warning("OpenAI API 키를 입력하면 DALL-E로 캐릭터 이미지를 자동 생성합니다.")
        else:
            if st.button("🎨 DALL-E로 캐릭터 이미지 생성", use_container_width=False):
                gen_images = {}
                prog = st.progress(0)
                status = st.empty()
                for idx, char in enumerate(chars):
                    status.info(f"🎨 {char['name']} 이미지 생성 중... ({idx+1}/{len(chars)})")
                    dalle_desc = char.get('dalle_prompt', char.get('appearance', ''))
                    img_url = generate_character_image(char['name'], dalle_desc, manuscript[:500])
                    if img_url:
                        resp = requests.get(img_url)
                        img = Image.open(BytesIO(resp.content))
                        gen_images[char['name']] = img
                    prog.progress((idx + 1) / len(chars))
                st.session_state['char_gen_images'] = gen_images
                status.success(f"✅ {len(gen_images)}개 이미지 생성 완료!")

        gen_imgs = st.session_state.get('char_gen_images', {})
        all_char_images = {**gen_imgs, **character_images}

        if all_char_images:
            img_cols = st.columns(min(len(all_char_images), 4))
            for i, (name, img) in enumerate(all_char_images.items()):
                with img_cols[i % min(len(all_char_images), 4)]:
                    st.image(img, caption=name, use_container_width=True)

        # 인물관계도 (Mermaid)
        st.markdown("#### 인물관계도")
        mermaid_code = generate_mermaid_from_data(cd)
        render_mermaid(mermaid_code)

        # PIL 시각화 이미지
        if st.button("🖼️ 관계도 이미지 생성 (다운로드용)"):
            with st.spinner("관계도 이미지 생성 중..."):
                rel_img = create_visual_relationship_image(cd, all_char_images)
                st.image(rel_img, caption="인물관계도", use_container_width=True)
                buf = BytesIO()
                rel_img.save(buf, format="PNG")
                buf.seek(0)
                st.download_button(
                    label="📥 관계도 이미지 다운로드",
                    data=buf,
                    file_name="character_relationship.png",
                    mime="image/png",
                    key="rel_img_download"
                )
else:
    st.info("원고를 업로드하면 캐릭터 분석을 시작할 수 있습니다.")

st.divider()

# 소개자료 생성 버튼
if st.button("🚀 소개자료 생성", type="primary", use_container_width=True):
    if not manuscript:
        st.error("❌ 원고 파일을 업로드해주세요!")
    elif not anthropic_key:
        st.error("❌ Anthropic API 키를 입력해주세요!")
    else:
        # 진행상황 표시
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        # 1단계: 한국어 분석
        status_text.info("📊 1단계: 한국어 분석 중...")
        progress_bar.progress(20)
        korean_data = analyze_korean(manuscript, cover_info)
        
        if korean_data:
            # 2단계: 영어 번역
            status_text.info("🌍 2단계: 영어 번역 중...")
            progress_bar.progress(60)
            english_data = translate_to_english(korean_data)
            
            # 3단계: 태국어 번역
            status_text.info("🌏 3단계: 태국어 번역 중...")
            progress_bar.progress(80)
            thai_data = translate_to_thai(korean_data)
            
            # 완료
            progress_bar.progress(100)
            status_text.success("✅ 완료!")
            
            # 결과 표시
            st.divider()
            display_results(korean_data, english_data, thai_data, character_images, cover_image)
            
            # QR 코드
            if qr_url:
                st.subheader("📲 QR 코드")
                qr = qrcode.QRCode(version=1, box_size=10, border=5)
                qr.add_data(qr_url)
                qr.make(fit=True)
                qr_img = qr.make_image(fill_color="black", back_color="white")
                
                col1, col2 = st.columns(2)
                with col1:
                    st.image(qr_img, caption="생성된 QR 코드")
                with col2:
                    buf = BytesIO()
                    qr_img.save(buf, format="PNG")
                    buf.seek(0)
                    st.download_button(
                        label="📥 QR 코드 다운로드",
                        data=buf,
                        file_name="qrcode.png",
                        mime="image/png"
                    )
            
            st.divider()
            
            # 전체 결과 다운로드
            all_results = f"""웹소설 소개자료 생성 결과
생성 시간: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

===== 한국어 =====
{korean_data}

===== English =====
{english_data if english_data else 'N/A'}

===== ไทย =====
{thai_data if thai_data else 'N/A'}
"""
            
            st.download_button(
                label="📥 전체 결과 다운로드 (TXT)",
                data=all_results,
                file_name=f"webnovel_profile_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt",
                mime="text/plain"
            )
        else:
            st.error("❌ 분석 실패. 다시 시도해주세요.")