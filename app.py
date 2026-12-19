import io
import re
from datetime import datetime
import pandas as pd
import streamlit as st
from docx import Document
from PIL import Image, ImageOps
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
    @keyframes slideFlow {
        0% { opacity: 0; transform: translateX(18px); }
        100% { opacity: 1; transform: translateX(0); }
    }
    .preview-card {
        animation: slideFlow 0.35s cubic-bezier(0.22, 1, 0.36, 1);
        background-color: #FFFFFF;
        border: 1px solid #D1D5DB;
        border-radius: 10px;
        padding: 16px;
        min-height: 290px;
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
        chunks.append(f"[{f.name}]\n{clean[:1200]}")
    return "\n\n".join(chunks), summaries


def build_table(prompt_text: str, extracted_text: str) -> pd.DataFrame:
    nums = [int(n.replace(",", "")) for n in re.findall(r"\d[\d,]{2,}", f"{prompt_text}\n{extracted_text}")[:3]]
    defaults = [120_000_000, 85_000_000, 45_000_000]
    while len(nums) < 3:
        nums.append(defaults[len(nums)])
    df = pd.DataFrame(
        [
            {"항목": "항목 1", "기준금액(원)": nums[0], "비율(%)": 8.5, "비고": "업로드 데이터 반영"},
            {"항목": "항목 2", "기준금액(원)": nums[1], "비율(%)": 5.0, "비고": "프롬프트 기준 반영"},
            {"항목": "항목 3", "기준금액(원)": nums[2], "비율(%)": 3.2, "비고": "검토 대상"},
        ]
    )
    df["산출액(원)"] = (df["기준금액(원)"] * df["비율(%)"] / 100.0).round(0).astype(int)
    return df


def make_excel(df: pd.DataFrame, workflow: str, prompt_text: str) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="데이터표")
        pd.DataFrame(
            [
                {"구분": "회사명", "내용": COMPANY_NAME},
                {"구분": "에이전트", "내용": AGENT_NAME},
                {"구분": "워크플로우", "내용": workflow},
                {"구분": "프롬프트", "내용": prompt_text},
            ]
        ).to_excel(writer, index=False, sheet_name="정보")
    return buf.getvalue()


def make_docx(workflow: str, prompt_text: str, extracted_text: str, df: pd.DataFrame) -> bytes:
    doc = Document()
    doc.add_heading(f"{COMPANY_NAME} - {AGENT_NAME} ({workflow})", level=1)
    doc.add_paragraph(f"요청 내용: {prompt_text}")
    doc.add_paragraph(extracted_text[:1200] if extracted_text else "업로드된 파일이 없습니다.")
    tbl = doc.add_table(rows=1, cols=len(df.columns))
    for i, c in enumerate(df.columns):
        tbl.rows[0].cells[i].text = str(c)
    for _, r in df.iterrows():
        cells = tbl.add_row().cells
        for i, c in enumerate(df.columns):
            cells[i].text = str(r[c])
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def make_pptx(workflow: str, prompt_text: str, df: pd.DataFrame, extracted_text: str = "") -> bytes:
    prs = Presentation()
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = f"{AGENT_NAME} - {workflow}"
    s1.placeholders[1].text = f"{COMPANY_NAME} | {datetime.now().strftime('%Y-%m-%d')}"
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "요약"
    tf = s2.placeholders[1].text_frame
    tf.text = f"요청: {prompt_text}"
    p = tf.add_paragraph()
    p.text = f"합계: {int(df['산출액(원)'].sum()):,}원"
    if extracted_text:
        p2 = tf.add_paragraph()
        p2.text = f"추출 텍스트 요약: {extracted_text[:300]}"
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


if "messages" not in st.session_state:
    st.session_state.messages = [
        {
            "role": "assistant",
            "content": (
                f"안녕하세요. **{COMPANY_NAME}** **{AGENT_NAME}**입니다. "
                "원하시는 업무 워크플로우와 파일을 선택한 뒤 작성·표 생성·수정 내용을 입력해 주세요."
            ),
        }
    ]
if "last_prompt" not in st.session_state:
    st.session_state.last_prompt = "업로드한 자료를 바탕으로 기존 양식에 맞춰 정리해 주세요."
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
df = build_table(st.session_state.last_prompt, extracted_text)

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
            placeholder="작성·표 생성·수정 요청을 입력하세요.",
            height=80,
            label_visibility="collapsed",
        )
        submitted = st.form_submit_button("보내기", use_container_width=True)

    if submitted and prompt_val.strip():
        st.session_state.last_prompt = prompt_val.strip()
        st.session_state.messages.append({"role": "user", "content": prompt_val.strip()})
        reply = f"**[{selected_workflow}]** 요청을 반영해 미리보기와 산출물을 갱신했습니다."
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

    st.markdown('<div class="preview-card">', unsafe_allow_html=True)
    if chosen_fmt == "Excel 형식":
        st.dataframe(df, use_container_width=True, hide_index=True)
        dl_bytes = make_excel(df, selected_workflow, st.session_state.last_prompt)
        dl_name = f"{COMPANY_NAME}_{AGENT_NAME}.xlsx"
        dl_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        footer_text = "해당 파일은 Excel에서 열 수 있습니다. 데이터 표 생성 업무에 추천드립니다."
    elif chosen_fmt == "Word 형식":
        st.markdown(
            f"<div><b>워크플로우:</b> {selected_workflow}</div>"
            f"<div style='margin-top:6px;'><b>요청 내용:</b> {st.session_state.last_prompt}</div>"
            f"<div style='margin-top:8px;'>{(extracted_text[:450] + '...') if extracted_text else '업로드된 파일 내용이 없습니다.'}</div>",
            unsafe_allow_html=True,
        )
        dl_bytes = make_docx(selected_workflow, st.session_state.last_prompt, extracted_text, df)
        dl_name = f"{COMPANY_NAME}_{AGENT_NAME}.docx"
        dl_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        footer_text = "해당 파일은 Word에서 열 수 있습니다. 보고서 자동 작성, 서류 접수 업무에 추천드립니다."
    else:
        st.markdown(
            f"<div><b>슬라이드 제목:</b> {AGENT_NAME} - {selected_workflow}</div>"
            f"<div style='margin-top:6px;'><b>요청 내용:</b> {st.session_state.last_prompt}</div>"
            f"<div style='margin-top:8px;'><b>산출액 합계:</b> {int(df['산출액(원)'].sum()):,}원</div>",
            unsafe_allow_html=True,
        )
        dl_bytes = make_pptx(selected_workflow, st.session_state.last_prompt, df, extracted_text)
        dl_name = f"{COMPANY_NAME}_{AGENT_NAME}.pptx"
        dl_mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        footer_text = "해당 파일은 PPT에서 열 수 있습니다. 보고서 자동 작성 업무에 추천드립니다."
    st.markdown("</div>", unsafe_allow_html=True)

    st.markdown(f'<div class="footer-note">{footer_text}</div>', unsafe_allow_html=True)
    st.write("")

    c1, c2 = st.columns([1.2, 1.0])
    with c1:
        st.download_button("다운로드", data=dl_bytes, file_name=dl_name, mime=dl_mime, use_container_width=True)
    with c2:
        if selected_workflow == "서류 접수":
            st.markdown('<div class="submit-btn">', unsafe_allow_html=True)
            if st.button("접수하기", type="primary", use_container_width=True):
                st.session_state.submissions.append(
                    {"시각": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "형식": chosen_fmt}
                )
                st.success("접수가 완료되었습니다.")
            st.markdown("</div>", unsafe_allow_html=True)
