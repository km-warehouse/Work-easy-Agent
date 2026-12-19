import io
import re
from datetime import datetime
import pandas as pd
import streamlit as st
from docx import Document
from PIL import Image, ImageDraw, ImageFont, ImageOps
import pytesseract
from pptx import Presentation
from pypdf import PdfReader

COMPANY_NAME = "한국무역사랑단"
AGENT_NAME = "업무편해"
WORKFLOWS = ["보고서 자동 작성", "데이터 표 생성", "서류 접수"]
FORMATS = ["Excel 형식", "Word 형식", "PPT 형식"]

st.set_page_config(
    page_title=f"{COMPANY_NAME} | {AGENT_NAME}",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .stApp {
        background-color: #ECEEEF;
        color: #1F2328;
    }
    section[data-testid="stSidebar"] {
        background-color: #34363B;
        border-right: 1px solid #4B4E56;
    }
    section[data-testid="stSidebar"] * {
        color: #F3F4F6 !important;
    }
    .logo-box {
        text-align: center;
        padding: 16px 12px;
        margin: 4px 0 12px 0;
        border-radius: 12px;
        background-color: #9E1B32;
        border: 1px solid #7D1326;
    }
    .logo-main {
        font-size: 24px;
        font-weight: 800;
        color: #FFFFFF !important;
        line-height: 1.2;
    }
    .logo-sub {
        font-size: 11px;
        color: #FDE8EC !important;
        margin-top: 3px;
    }
    /* Gemini 사이드바 느낌의 펼쳐진 목록형 워크플로우 */
    section[data-testid="stSidebar"] div[data-testid="stRadio"] > div[role="radiogroup"] {
        display: flex;
        flex-direction: column;
        gap: 4px;
    }
    section[data-testid="stSidebar"] div[data-testid="stRadio"] > div[role="radiogroup"] > label {
        position: relative;
        border-radius: 999px;
        padding: 9px 14px;
        background: transparent;
        border: none;
        transition: background-color 0.18s ease;
    }
    section[data-testid="stSidebar"] div[data-testid="stRadio"] > div[role="radiogroup"] > label:hover {
        background: rgba(255, 255, 255, 0.09);
    }
    section[data-testid="stSidebar"] div[data-testid="stRadio"] > div[role="radiogroup"] > label:has(input:checked) {
        background: rgba(255, 255, 255, 0.16);
        font-weight: 700;
    }
    section[data-testid="stSidebar"] div[data-testid="stRadio"] > div[role="radiogroup"] > label:has(input:checked)::before {
        content: "";
        position: absolute;
        left: 4px;
        top: 22%;
        bottom: 22%;
        width: 3px;
        border-radius: 2px;
        background: #E11D48;
    }
    /* 파일 업로더: 회색 바탕 유지 + 진한 차콜 글자 */
    section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {
        background-color: #E5E7EB !important;
        border: 1px dashed #6B7280 !important;
    }
    section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] *,
    section[data-testid="stSidebar"] [data-testid="stFileUploaderFile"] * {
        color: #1F2328 !important;
    }
    /* 챗봇 입력창 글자 크기 10pt */
    div[data-testid="stTextArea"] textarea,
    div[data-testid="stTextInput"] input {
        font-size: 10pt !important;
        line-height: 1.45 !important;
    }
    /* 미리보기 가로 탭 전환 효과 */
    .main div[data-testid="stRadio"] > div[role="radiogroup"] {
        display: flex;
        flex-direction: row;
        gap: 8px;
    }
    .main div[data-testid="stRadio"] > div[role="radiogroup"] > label {
        flex: 1;
        justify-content: center;
        border-radius: 8px;
        border: 1px solid #9CA3AF;
        background-color: #F3F4F6;
        padding: 8px 10px;
        font-weight: 700;
        transition: all 0.25s ease;
    }
    .footer-note {
        margin-top: 8px;
        font-size: 12.5px;
        color: #4B5563;
    }
    .submit-btn button[kind="primary"] {
        background-color: #8C1D2F !important;
        border-color: #6E1423 !important;
        color: #FFFFFF !important;
        font-weight: 800 !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def run_ocr_on_image(raw_bytes: bytes, lang: str = "kor+eng") -> str:
    img = Image.open(io.BytesIO(raw_bytes))
    img = ImageOps.exif_transpose(img).convert("L")

    w, h = img.size
    if max(w, h) < 1600:
        img = img.resize((int(w * 1.5), int(h * 1.5)), Image.Resampling.LANCZOS)

    config = "--oem 3 --psm 6"
    return pytesseract.image_to_string(img, lang=lang, config=config).strip()


@st.cache_data(show_spinner=False)
def cached_ocr_on_image(file_name: str, raw_bytes: bytes, lang: str = "kor+eng") -> str:
    return run_ocr_on_image(raw_bytes, lang=lang)


def extract_files(files) -> tuple[str, list[dict]]:
    summaries, chunks = [], []
    for f in files or []:
        name = f.name.lower()
        raw = f.getvalue()
        text = ""
        try:
            if name.endswith(".pdf"):
                reader = PdfReader(io.BytesIO(raw))
                text = "\n".join((p.extract_text() or "") for p in reader.pages)
            elif name.endswith(".docx"):
                doc = Document(io.BytesIO(raw))
                text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
            elif name.endswith(".xlsx"):
                xl = pd.ExcelFile(io.BytesIO(raw))
                text = "\n".join(
                    f"[{s}]\n" + xl.parse(s).head(20).to_csv(index=False) for s in xl.sheet_names[:3]
                )
            elif name.endswith(".csv"):
                text = pd.read_csv(io.BytesIO(raw)).head(25).to_csv(index=False)
            elif name.endswith(".pptx"):
                prs = Presentation(io.BytesIO(raw))
                parts = []
                for i, slide in enumerate(prs.slides, start=1):
                    vals = [s.text.strip() for s in slide.shapes if getattr(s, "text", "").strip()]
                    if vals:
                        parts.append(f"슬라이드 {i}: " + " / ".join(vals))
                text = "\n".join(parts)
            elif name.endswith((".png", ".jpg", ".jpeg")):
                ocr_lang = st.session_state.get("ocr_lang", "kor+eng")
                try:
                    ocr_text = cached_ocr_on_image(f.name, raw, lang=ocr_lang)
                    text = ocr_text if ocr_text else f"[OCR 결과 없음: {f.name}]"
                except pytesseract.TesseractNotFoundError:
                    text = f"[Tesseract 미설치: packages.txt 확인 필요 ({f.name})]"
        except Exception as exc:
            text = f"[읽기 참고: {exc}]"
        clean = text.strip()
        summaries.append({"파일명": f.name, "추출 글자수": len(clean)})
        chunks.append(f"[{f.name}]\n{clean[:1500]}")
    return "\n\n".join(chunks), summaries


def extract_ocr_highlights(extracted_text: str) -> dict:
    if not extracted_text:
        return {"dates": [], "amounts": [], "snippet": ""}
    dates = re.findall(r"\b20\d{2}[-./년]\s?\d{1,2}[-./월]\s?\d{1,2}일?\b", extracted_text)[:3]
    amounts = re.findall(
        r"(?:USD|KRW|₩|\$)?\s?\d[\d,]{2,}(?:\.\d+)?(?:\s?(?:원|달러|만\s?원))?",
        extracted_text,
    )[:4]
    compact = re.sub(r"\s+", " ", extracted_text).strip()
    return {"dates": dates, "amounts": amounts, "snippet": compact[:260]}


def build_trade_table(workflow: str, prompt_text: str, extracted_text: str) -> pd.DataFrame:
    highlights = extract_ocr_highlights(extracted_text)
    raw_nums = [
        int(re.sub(r"[^\d]", "", n))
        for n in re.findall(r"\d[\d,]{2,}", f"{prompt_text}\n{extracted_text}")
        if re.sub(r"[^\d]", "", n).isdigit()
    ]
    defaults = [150_000_000, 90_000_000, 60_000_000]
    while len(raw_nums) < 3:
        raw_nums.append(defaults[len(raw_nums)])

    ocr_tag = "OCR 반영" if extracted_text else "기본 틀"
    if workflow == "데이터 표 생성":
        rows = [
            {
                "구분": "단기수출보험(일반)",
                "대상국가/바이어": "미국 / 바이어 A",
                "수출금액(원)": raw_nums[0],
                "부보율(%)": 95.0,
                "예상보험료(원)": int(raw_nums[0] * 0.0085),
                "비고": ocr_tag,
            },
            {
                "구분": "수출신용보증(선적전)",
                "대상국가/바이어": "베트남 / 바이어 B",
                "수출금액(원)": raw_nums[1],
                "부보율(%)": 90.0,
                "예상보험료(원)": int(raw_nums[1] * 0.0110),
                "비고": ocr_tag,
            },
            {
                "구분": "중장기수출보험",
                "대상국가/바이어": "독일 / 바이어 C",
                "수출금액(원)": raw_nums[2],
                "부보율(%)": 85.0,
                "예상보험료(원)": int(raw_nums[2] * 0.0135),
                "비고": ocr_tag,
            },
        ]
    elif workflow == "서류 접수":
        date_val = highlights["dates"][0] if highlights["dates"] else datetime.now().strftime("%Y-%m-%d")
        rows = [
            {
                "접수번호": "KS-2026-001",
                "서류구분": "상업송장(CI) / 포장명세서(PL)",
                "기준금액(원)": raw_nums[0],
                "검증상태": "OCR 대조완료" if extracted_text else "대기",
                "접수일": date_val,
                "비고": "필수기재 확인",
            },
            {
                "접수번호": "KS-2026-002",
                "서류구분": "선하증권(B/L) / 항공화물운송장",
                "기준금액(원)": raw_nums[1],
                "검증상태": "OCR 확인필요" if extracted_text else "대기",
                "접수일": date_val,
                "비고": "선적일 일치 점검",
            },
            {
                "접수번호": "KS-2026-003",
                "서류구분": "사업자등록증 / 신용조사서",
                "기준금액(원)": raw_nums[2],
                "검증상태": "검토중",
                "접수일": date_val,
                "비고": "내부 포털 연계용",
            },
        ]
    else:
        rows = [
            {
                "항목": "인수심사 대상 금액",
                "기준금액(원)": raw_nums[0],
                "비율(%)": 95.0,
                "산출액(원)": int(raw_nums[0] * 0.95),
                "비고": ocr_tag,
            },
            {
                "항목": "한도 산정 기준액",
                "기준금액(원)": raw_nums[1],
                "비율(%)": 80.0,
                "산출액(원)": int(raw_nums[1] * 0.80),
                "비고": "프롬프트 반영",
            },
            {
                "항목": "예상 자기부담/유보액",
                "기준금액(원)": raw_nums[2],
                "비율(%)": 5.0,
                "산출액(원)": int(raw_nums[2] * 0.05),
                "비고": "리스크 점검",
            },
        ]
    return pd.DataFrame(rows)


def build_template_sections(workflow: str, prompt_text: str, extracted_text: str) -> list[tuple[str, str]]:
    h = extract_ocr_highlights(extracted_text)
    ocr_summary = (
        h["snippet"]
        if h["snippet"]
        else "업로드된 OCR/문서 원문이 없습니다. 샘플 무역보험 양식 기준으로 작성됩니다."
    )
    amt_summary = ", ".join(h["amounts"]) if h["amounts"] else "미검출(기본 산정치 적용)"
    date_summary = ", ".join(h["dates"]) if h["dates"] else datetime.now().strftime("%Y-%m-%d")

    if workflow == "보고서 자동 작성":
        return [
            ("1. 안건 개요", f"{COMPANY_NAME} 수출보험·보증 검토 보고서 | 요청: {prompt_text}"),
            (
                "2. OCR/서류 추출 요약",
                f"감지 일자: {date_summary} / 감지 금액: {amt_summary} / 원문 발췌: {ocr_summary}",
            ),
            ("3. 리스크 및 인수 의견", "바이어 결제이력, 국가 신용등급, 선적서류 정합성 확인 후 한도 승인 권고."),
        ]
    if workflow == "데이터 표 생성":
        return [
            ("1. 산출 기준", f"무역보험 한도·보험료 비교표 | 요청: {prompt_text}"),
            ("2. OCR 데이터 연계", f"추출 금액: {amt_summary} / 발췌: {ocr_summary}"),
            ("3. 활용 메모", "Excel 시트(무역보험_표·표준양식_요약·OCR_원문)에서 부보율 및 환율 시나리오 조정 가능."),
        ]
    return [
        ("1. 서류 접수 요약", f"무역보험 청구·심사 서류 체크리스트 | 요청: {prompt_text}"),
        ("2. OCR 인식 대조", f"일자: {date_summary} / 금액: {amt_summary} / 내용: {ocr_summary}"),
        ("3. 접수 처리 방침", "누락 서류 보완 여부를 확인한 뒤 우측 '접수하기' 버튼으로 접수 이력을 기록합니다."),
    ]


def _load_font(size: int):
    candidates = [
        "/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf",
        "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        "malgun.ttf",
    ]
    for path in candidates:
        try:
            return ImageFont.truetype(path, size=size)
        except OSError:
            continue
    return ImageFont.load_default()


@st.cache_data(show_spinner=False)
def render_preview_image(
    fmt: str,
    workflow: str,
    prompt_text: str,
    table_records: list[dict],
    table_columns: list[str],
    sections: list[tuple[str, str]],
    extracted_text: str,
) -> bytes:
    df = pd.DataFrame(table_records, columns=table_columns)
    font_title = _load_font(22)
    font_body = _load_font(15)
    font_small = _load_font(13)

    if fmt == "Excel 형식":
        w, h = 920, 520
        img = Image.new("RGB", (w, h), "#F8FAFC")
        draw = ImageDraw.Draw(img)
        draw.rectangle([0, 0, w, 54], fill="#1D6F42")
        draw.text((24, 15), f"EXCEL 미리보기 · {workflow}", fill="#FFFFFF", font=font_title)

        for idx, sheet in enumerate(["무역보험_표", "표준양식_요약", "OCR_원문"]):
            x0 = 24 + idx * 155
            bg = "#FFFFFF" if idx == 0 else "#E2E8F0"
            draw.rectangle([x0, h - 42, x0 + 148, h - 8], fill=bg, outline="#CBD5E1")
            draw.text((x0 + 14, h - 33), sheet, fill="#0F172A", font=font_small)

        cols = list(df.columns[:5])
        col_w = (w - 48) // max(len(cols), 1)
        y = 76
        draw.rectangle([24, y, w - 24, y + 38], fill="#E6F4EA", outline="#94A3B8")
        for i, c in enumerate(cols):
            draw.text((32 + i * col_w, y + 10), str(c)[:14], fill="#14532D", font=font_small)
        y += 38
        for _, row in df.head(5).iterrows():
            draw.rectangle([24, y, w - 24, y + 42], fill="#FFFFFF", outline="#CBD5E1")
            for i, c in enumerate(cols):
                draw.text((32 + i * col_w, y + 12), str(row[c])[:16], fill="#1F2937", font=font_small)
            y += 42

        ocr_note = f"OCR 반영: {len(extracted_text)}자" if extracted_text else "OCR 대기(기본 틀)"
        draw.text(
            (24, y + 14),
            f"요청: {prompt_text[:65]}  |  {ocr_note}",
            fill="#475569",
            font=font_small,
        )

    elif fmt == "Word 형식":
        w, h = 760, 560
        img = Image.new("RGB", (w, h), "#E5E7EB")
        draw = ImageDraw.Draw(img)
        draw.rectangle([48, 24, w - 48, h - 24], fill="#FFFFFF", outline="#CBD5E1", width=2)
        draw.rectangle([48, 24, w - 48, 34], fill="#2B579A")
        draw.text((76, 54), f"{COMPANY_NAME} · {AGENT_NAME}", fill="#2B579A", font=font_small)
        draw.text((76, 80), f"{workflow} 표준 보고서", fill="#111827", font=font_title)
        draw.line([76, 118, w - 76, 118], fill="#CBD5E1", width=2)

        y = 136
        for title, body in sections[:3]:
            draw.text((76, y), title, fill="#1E3A8A", font=font_body)
            y += 26
            wrapped = [body[i : i + 58] for i in range(0, min(len(body), 174), 58)]
            for line in wrapped:
                draw.text((88, y), line, fill="#374151", font=font_small)
                y += 22
            y += 12

        if extracted_text:
            draw.text(
                (76, h - 68),
                f"OCR 원문 발췌: {extracted_text[:72]}...",
                fill="#6B7280",
                font=font_small,
            )

    else:
        w, h = 920, 520
        img = Image.new("RGB", (w, h), "#1F2328")
        draw = ImageDraw.Draw(img)
        draw.rectangle([36, 32, w - 36, h - 64], fill="#FFFFFF")
        draw.rectangle([36, 32, 260, h - 64], fill="#9E1B32")
        draw.text((58, 72), AGENT_NAME, fill="#FFFFFF", font=font_title)
        draw.text((58, 108), workflow, fill="#FDE8EC", font=font_body)
        draw.text((58, h - 108), datetime.now().strftime("%Y-%m-%d"), fill="#FCE7F3", font=font_small)

        y = 66
        for idx, (title, body) in enumerate(sections[:3], start=1):
            draw.rectangle([288, y, w - 64, y + 104], fill="#F8FAFC", outline="#E2E8F0")
            draw.text((306, y + 12), f"SLIDE {idx} · {title}", fill="#9E1B32", font=font_body)
            draw.text((306, y + 42), body[:64], fill="#1F2937", font=font_small)
            draw.text((306, y + 66), body[64:128], fill="#4B5563", font=font_small)
            y += 118

        ocr_state = "OCR 반영 완료" if extracted_text else "OCR 대기 중"
        draw.text((36, h - 46), f"PPT 미리보기 · {ocr_state}", fill="#E5E7EB", font=font_small)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def make_excel(df: pd.DataFrame, workflow: str, prompt_text: str, extracted_text: str) -> bytes:
    buf = io.BytesIO()
    sections = build_template_sections(workflow, prompt_text, extracted_text)
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="무역보험_표")
        pd.DataFrame([{"섹션": k, "내용": v} for k, v in sections]).to_excel(
            writer, index=False, sheet_name="표준양식_요약"
        )
        pd.DataFrame(
            [
                {
                    "회사명": COMPANY_NAME,
                    "에이전트": AGENT_NAME,
                    "워크플로우": workflow,
                    "프롬프트": prompt_text,
                    "OCR_원문": extracted_text if extracted_text else "(추출된 텍스트 없음)",
                }
            ]
        ).to_excel(writer, index=False, sheet_name="OCR_원문")
    return buf.getvalue()


def make_docx(workflow: str, prompt_text: str, extracted_text: str, df: pd.DataFrame) -> bytes:
    doc = Document()
    doc.add_heading(f"{COMPANY_NAME} · {AGENT_NAME} — {workflow} 표준양식", level=1)
    doc.add_paragraph(f"작성일: {datetime.now().strftime('%Y-%m-%d %H:%M')} | 요청: {prompt_text}")

    for title, body in build_template_sections(workflow, prompt_text, extracted_text):
        doc.add_heading(title, level=2)
        doc.add_paragraph(body)

    doc.add_heading("관련 데이터 표", level=2)
    tbl = doc.add_table(rows=1, cols=len(df.columns))
    for i, c in enumerate(df.columns):
        tbl.rows[0].cells[i].text = str(c)
    for _, r in df.iterrows():
        cells = tbl.add_row().cells
        for i, c in enumerate(df.columns):
            cells[i].text = str(r[c])

    doc.add_heading("OCR 추출 원문", level=2)
    doc.add_paragraph(extracted_text[:2500] if extracted_text else "업로드된 파일이 없습니다.")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def make_pptx(workflow: str, prompt_text: str, df: pd.DataFrame, extracted_text: str = "") -> bytes:
    prs = Presentation()
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = f"{AGENT_NAME} · {workflow}"
    s1.placeholders[1].text = f"{COMPANY_NAME} 무역보험 표준 템플릿 | {datetime.now().strftime('%Y-%m-%d')}"

    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "핵심 검토 및 OCR 요약"
    tf = s2.placeholders[1].text_frame
    sections = build_template_sections(workflow, prompt_text, extracted_text)
    tf.text = f"{sections[0][0]}: {sections[0][1]}"
    for title, body in sections[1:]:
        p = tf.add_paragraph()
        p.text = f"{title}: {body[:220]}"

    s3 = prs.slides.add_slide(prs.slide_layouts[1])
    s3.shapes.title.text = "산출 데이터 및 OCR 원문 발췌"
    tf3 = s3.placeholders[1].text_frame
    tf3.text = f"총 {len(df)}개 항목 반영 (요청: {prompt_text[:120]})"
    p_ocr = tf3.add_paragraph()
    p_ocr.text = f"OCR 원문: {extracted_text[:600]}" if extracted_text else "OCR 원문: 업로드된 파일 없음"

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def generate_keyword_reply(user_msg: str, workflow: str, chosen_fmt: str, extracted_text: str) -> str:
    msg = user_msg.strip()
    lower = msg.lower()
    ocr_status = (
        "OCR 텍스트가 반영되어 있습니다."
        if extracted_text
        else "아직 업로드된 OCR 텍스트가 없어 기본 무역보험 틀로 구성했습니다."
    )

    if any(k in lower for k in ["도움", "사용법", "뭐 할 수", "가이드"]):
        return (
            f"**{AGENT_NAME} 안내:** `한도`, `보험료`, `서류`, `보고서`, `표`, `OCR`, `수정` 키워드를 넣어 요청해 보세요. "
            f"현재 **{workflow}** / **{chosen_fmt}** 기준으로 산출물이 갱신됩니다."
        )
    if any(k in msg for k in ["한도", "보험료", "부보율", "산출"]):
        return (
            f"**[{workflow}]** 무역보험 한도·보험료 관점으로 **{chosen_fmt}** 틀을 갱신했습니다. "
            f"부보율·결제조건을 함께 적으시면 표 비고와 요약에 반영됩니다. ({ocr_status})"
        )
    if any(k in msg for k in ["서류", "접수", "선적", "송장", "b/l", "bl", "신용장"]):
        return (
            f"**[{workflow}]** 선적·심사 서류 기준으로 체크리스트를 맞췄습니다. "
            f"OCR 인식 결과를 확인하신 뒤 **접수하기** 버튼으로 접수 이력을 남길 수 있습니다. ({ocr_status})"
        )
    if any(k in msg for k in ["보고서", "검토서", "초안"]):
        return (
            f"**[{workflow}]** 무역보험 검토 보고서 구조(개요·OCR 요약·리스크 의견)로 **{chosen_fmt}** 미리보기를 업데이트했습니다. ({ocr_status})"
        )
    if any(k in lower for k in ["표", "엑셀", "excel", "ppt", "워드", "word", "ocr"]):
        return (
            f"**[{workflow}]** 요청하신 키워드(`{msg[:30]}`)를 반영해 **{chosen_fmt}** 미리보기와 다운로드 파일(OCR 포함)을 갱신했습니다."
        )
    if any(k in msg for k in ["수정", "바꿔", "고쳐", "추가", "요약"]):
        return (
            f"**[{workflow}]** 수정 지시를 반영해 **{chosen_fmt}** 미리보기 문구와 산출물을 다시 구성했습니다. ({ocr_status})"
        )
    return (
        f"**[{workflow}]** “{msg[:60]}” 내용을 확인해 **{chosen_fmt}** 표준 틀에 반영했습니다. "
        f"구체적인 부보율·국가·서류명을 추가하면 더 정교하게 맞출 수 있습니다. ({ocr_status})"
    )


if "messages" not in st.session_state:
    st.session_state.messages = [
        {
            "role": "assistant",
            "content": (
                f"안녕하세요. **{COMPANY_NAME}** **{AGENT_NAME}**입니다. "
                "워크플로우를 선택하고 파일을 올리신 뒤 **한도, 보험료, 서류, 보고서, 표, OCR** 등 키워드로 대화해 보세요."
            ),
        }
    ]
if "last_prompt" not in st.session_state:
    st.session_state.last_prompt = "무역보험 표준 양식에 맞춰 업로드 자료를 정리해 주세요."
if "selected_format" not in st.session_state:
    st.session_state.selected_format = "Excel 형식"
if "submissions" not in st.session_state:
    st.session_state.submissions = []

with st.sidebar:
    st.markdown(
        f"""
        <div class="logo-box">
            <div class="logo-main">{AGENT_NAME}</div>
            <div class="logo-sub">Work Easy Agent</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    selected_workflow = st.radio("업무 워크플로우", WORKFLOWS, label_visibility="collapsed")
    st.markdown("---")
    uploaded_files = st.file_uploader(
        "문서 및 데이터 업로드",
        type=["pdf", "docx", "xlsx", "csv", "pptx", "png", "jpg", "jpeg"],
        accept_multiple_files=True,
    )
    st.caption("PDF, PNG, JPEG, Excel, Word, PowerPoint 업로드 가능")
    st.selectbox(
        "OCR 인식 언어",
        options=["kor+eng", "kor", "eng"],
        key="ocr_lang",
        help="한글+영문 혼합 서류는 kor+eng 권장",
    )

extracted_text, summaries = extract_files(uploaded_files)
df = build_trade_table(selected_workflow, st.session_state.last_prompt, extracted_text)
sections = build_template_sections(selected_workflow, st.session_state.last_prompt, extracted_text)

col_chat, col_preview = st.columns([1.15, 1.0], gap="large")

with col_chat:
    st.subheader("챗봇 프롬프트 및 수정 요청")
    if summaries:
        st.dataframe(pd.DataFrame(summaries), use_container_width=True, hide_index=True)
    if extracted_text:
        with st.expander("추출된 OCR·문서 텍스트 확인"):
            st.text_area("추출 결과", extracted_text, height=140, label_visibility="collapsed")

    chat_area = st.container(height=340, border=True)
    with chat_area:
        for m in st.session_state.messages:
            with st.chat_message(m["role"]):
                st.markdown(m["content"])

    with st.form("prompt_form", clear_on_submit=True):
        prompt_val = st.text_area(
            "프롬프트 입력",
            placeholder="예: 단기수출보험 한도 표 만들어줘 / 선적서류 OCR 검토해줘",
            height=80,
            label_visibility="collapsed",
        )
        submitted = st.form_submit_button("보내기", use_container_width=True)

    if submitted and prompt_val.strip():
        clean_prompt = prompt_val.strip()
        st.session_state.last_prompt = clean_prompt
        st.session_state.messages.append({"role": "user", "content": clean_prompt})
        reply = generate_keyword_reply(
            clean_prompt,
            selected_workflow,
            st.session_state.selected_format,
            extracted_text,
        )
        st.session_state.messages.append({"role": "assistant", "content": reply})
        st.rerun()

with col_preview:
    st.subheader("문서 미리보기")
    chosen_fmt = st.radio(
        "산출물 형식",
        FORMATS,
        index=FORMATS.index(st.session_state.selected_format),
        horizontal=True,
        label_visibility="collapsed",
    )
    st.session_state.selected_format = chosen_fmt

    preview_png = render_preview_image(
        chosen_fmt,
        selected_workflow,
        st.session_state.last_prompt,
        df.to_dict(orient="records"),
        list(df.columns),
        sections,
        extracted_text,
    )
    st.image(
        preview_png,
        use_container_width=True,
        caption=f"{selected_workflow} · {chosen_fmt} 산출물 미리보기",
    )

    if chosen_fmt == "Excel 형식":
        dl_bytes = make_excel(df, selected_workflow, st.session_state.last_prompt, extracted_text)
        dl_name = f"{COMPANY_NAME}_{AGENT_NAME}_{selected_workflow}.xlsx"
        dl_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        footer_text = "해당 파일은 Excel에서 열 수 있습니다. 데이터 표 생성 업무에 추천드립니다."
    elif chosen_fmt == "Word 형식":
        dl_bytes = make_docx(selected_workflow, st.session_state.last_prompt, extracted_text, df)
        dl_name = f"{COMPANY_NAME}_{AGENT_NAME}_{selected_workflow}.docx"
        dl_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        footer_text = "해당 파일은 Word에서 열 수 있습니다. 보고서 자동 작성, 서류 접수 업무에 추천드립니다."
    else:
        dl_bytes = make_pptx(selected_workflow, st.session_state.last_prompt, df, extracted_text)
        dl_name = f"{COMPANY_NAME}_{AGENT_NAME}_{selected_workflow}.pptx"
        dl_mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        footer_text = "해당 파일은 PPT에서 열 수 있습니다. 보고서 자동 작성 업무에 추천드립니다."

    st.markdown(f'<div class="footer-note">{footer_text}</div>', unsafe_allow_html=True)
    st.write("")

    c1, c2 = st.columns([1.2, 1.0])
    with c1:
        st.download_button(
            "다운로드",
            data=dl_bytes,
            file_name=dl_name,
            mime=dl_mime,
            use_container_width=True,
        )
    with c2:
        if selected_workflow == "서류 접수":
            st.markdown('<div class="submit-btn">', unsafe_allow_html=True)
            if st.button("접수하기", type="primary", use_container_width=True):
                st.session_state.submissions.append(
                    {
                        "시각": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "형식": chosen_fmt,
                        "OCR포함": bool(extracted_text),
                    }
                )
                st.success("접수가 완료되었습니다.")
            st.markdown("</div>", unsafe_allow_html=True)

    if st.session_state.submissions:
        with st.expander(f"접수 이력 ({len(st.session_state.submissions)}건)"):
            st.dataframe(pd.DataFrame(st.session_state.submissions), use_container_width=True, hide_index=True)
