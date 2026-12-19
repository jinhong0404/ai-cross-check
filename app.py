import asyncio
import io
import json
import re
from datetime import datetime

import streamlit as st
from openai import AsyncOpenAI
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# ==========================================
# 1. 페이지 기본 설정
# ==========================================
st.set_page_config(
    page_title="4대 AI 법률·실무 교차검증 위원회",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==========================================
# 2. Word (.docx) 가로형 비교표 생성 유틸리티
# ==========================================
def set_cell_background(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def ensure_str(val, indent: int = 0) -> str:
    """임의의 값(str, dict, list 등)을 재귀적으로 '항목: 내용' 형태의 줄바꿈 문자열로 정규화합니다."""
    if val is None:
        return ""
    if isinstance(val, str):
        return val.strip()
    prefix = "  " * indent
    if isinstance(val, dict):
        lines = []
        for k, v in val.items():
            key_str = str(k).strip()
            if isinstance(v, (dict, list, tuple, set)):
                nested = ensure_str(v, indent + 1)
                lines.append(f"{prefix}{key_str}:\n{nested}" if nested else f"{prefix}{key_str}: -")
            else:
                val_str = ensure_str(v, indent)
                lines.append(f"{prefix}{key_str}: {val_str}" if val_str else f"{prefix}{key_str}: -")
        return "\n".join(lines)
    if isinstance(val, (list, tuple, set)):
        lines = []
        for item in val:
            if isinstance(item, dict):
                nested = ensure_str(item, indent)
                if nested:
                    lines.append(nested)
            elif isinstance(item, (list, tuple, set)):
                nested = ensure_str(item, indent + 1)
                if nested:
                    lines.append(nested)
            else:
                item_str = ensure_str(item, indent)
                if item_str:
                    lines.append(f"{prefix}- {item_str}")
        return "\n".join(lines)
    return str(val).strip()


def add_colored_paragraph(container, label: str, text, color_rgb: RGBColor, font_size=9.5):
    p = container.add_paragraph()
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15

    if label:
        run_lbl = p.add_run(label + "\n")
        run_lbl.bold = True
        run_lbl.font.name = "맑은 고딕"
        run_lbl.font.size = Pt(font_size)
        run_lbl.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

    safe_text = ensure_str(text)
    run_txt = p.add_run(safe_text if safe_text else "-")
    run_txt.bold = True
    run_txt.font.name = "맑은 고딕"
    run_txt.font.size = Pt(font_size)
    run_txt.font.color.rgb = color_rgb
    return p


def generate_landscape_docx(title: str, query_text: str, panel_results: dict, peer_reviews: dict, final_synthesis: dict) -> bytes:
    doc = Document()

    # 용지 방향 가로(Landscape) A4 설정
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Inches(11.69)   # A4 가로
    section.page_height = Inches(8.27)   # A4 세로
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)

    # 기본 스타일 폰트 지정
    style = doc.styles['Normal']
    style.font.name = '맑은 고딕'
    style.font.size = Pt(9.5)

    # 문서 제목
    h1 = doc.add_heading(title, level=1)
    for run in h1.runs:
        run.font.name = "맑은 고딕"
        run.font.size = Pt(16)
        run.font.color.rgb = RGBColor(0x1A, 0x23, 0x7E)

    meta = doc.add_paragraph(f"생성 일시: {datetime.now().strftime('%Y-%m-%d %H:%M')} | 범례: [결론] 빨간색 굵게 / [법적 근거·핵심 논리] 주황색 굵게")
    meta.runs[0].font.size = Pt(8.5)
    meta.runs[0].font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    # 1. 질의 원문 요약
    h2_q = doc.add_heading("1. 검토 질의 원문", level=2)
    h2_q.runs[0].font.name = "맑은 고딕"
    p_q = doc.add_paragraph(query_text)
    p_q.runs[0].font.size = Pt(9)

    # 2. 4대 AI 교차 비교 매트릭스 (가로 5열 표)
    h2_t = doc.add_heading("2. 4대 AI 교차 비교 매트릭스 (1차 답변 + 2차 상호 반박 검증 반영)", level=2)
    h2_t.runs[0].font.name = "맑은 고딕"

    model_names = list(panel_results.keys())
    cols_count = 1 + len(model_names)
    table = doc.add_table(rows=2, cols=cols_count)
    table.style = 'Table Grid'
    table.autofit = False

    # 열 너비 배분 (총 10.69인치)
    col_widths = [Inches(2.29)] + [Inches(8.4 / len(model_names))] * len(model_names)
    headers = ["구분 (의장 최종 추천 결론)"] + model_names

    # 헤더 행 서식
    hdr_row = table.rows[0]
    for idx, text in enumerate(headers):
        cell = hdr_row.cells[idx]
        cell.width = col_widths[idx]
        set_cell_background(cell, "1E293B")
        set_cell_margins(cell, top=120, bottom=120, left=120, right=120)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        r.bold = True
        r.font.name = "맑은 고딕"
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # 데이터 행
    data_row = table.rows[1]
    RED = RGBColor(0xCC, 0x00, 0x00)
    ORANGE = RGBColor(0xE6, 0x51, 0x00)
    DARK = RGBColor(0x11, 0x18, 0x27)

    # 첫 번째 열: 의장 최종 추천 결론
    c0 = data_row.cells[0]
    c0.width = col_widths[0]
    set_cell_background(c0, "FFF8F6")
    set_cell_margins(c0)
    c0.paragraphs[0].text = ""
    add_colored_paragraph(c0, "[의장 AI 최종 추천 결론]", final_synthesis.get("final_conclusion", ""), RED, font_size=9.5)
    add_colored_paragraph(c0, "[최종 실무 추진 가이드]", final_synthesis.get("action_guide", ""), ORANGE, font_size=9)

    # 1~4번 AI 열
    for idx, m_name in enumerate(model_names, start=1):
        cell = data_row.cells[idx]
        cell.width = col_widths[idx]
        set_cell_margins(cell)
        cell.paragraphs[0].text = ""
        res = panel_results[m_name]
        add_colored_paragraph(cell, "[결론]", res.get("conclusion", ""), RED, font_size=9)
        add_colored_paragraph(cell, "[주요 근거 및 법령]", res.get("basis", ""), ORANGE, font_size=8.8)

        # 2단계 상호 검증 요약이 있으면 추가
        review_txt = ensure_str(peer_reviews.get(m_name, ""))
        if review_txt:
            p_rev = cell.add_paragraph()
            p_rev.paragraph_format.space_before = Pt(4)
            r_lbl = p_rev.add_run("[2차 상호 검증·보완 의견]\n")
            r_lbl.bold = True
            r_lbl.font.name = "맑은 고딕"
            r_lbl.font.size = Pt(8.5)
            r_lbl.font.color.rgb = DARK

            r_body = p_rev.add_run(review_txt)
            r_body.font.name = "맑은 고딕"
            r_body.font.size = Pt(8.5)
            r_body.font.color.rgb = RGBColor(0x37, 0x41, 0x51)

    # 3. 종합 분석 섹션
    h2_s = doc.add_heading("3. 쟁점별 교차 검증 종합 분석", level=2)
    h2_s.runs[0].font.name = "맑은 고딕"

    add_colored_paragraph(doc, "① 공통된 법적·실무적 결론", final_synthesis.get("common_consensus", ""), RED, font_size=10)
    add_colored_paragraph(doc, "② AI 간 이견 및 오류 교정 내역 (현행 법령 기준 정확한 해석)", final_synthesis.get("discrepancy_analysis", ""), ORANGE, font_size=9.5)
    add_colored_paragraph(doc, "③ 감사·인허가 대비 최종 실무 체크리스트", final_synthesis.get("audit_checklist", ""), DARK, font_size=9.5)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==========================================
# 3. 비동기 LLM 호출 엔진 (OpenRouter)
# ==========================================
def parse_json_safely(raw_text: str) -> dict:
    """LLM 응답에서 JSON을 안전하게 추출·파싱하고 모든 필드를 문자열(str)로 정규화합니다."""
    cleaned = ensure_str(raw_text)
    candidates = [cleaned]

    fence_match = re.search(r"```(?:json)?\s*(\{.*\})\s*```", cleaned, re.DOTALL)
    if fence_match:
        candidates.append(fence_match.group(1).strip())

    first_brace = cleaned.find("{")
    last_brace = cleaned.rfind("}")
    if first_brace != -1 and last_brace > first_brace:
        candidates.append(cleaned[first_brace : last_brace + 1].strip())

    for candidate in candidates:
        try:
            parsed = json.loads(candidate)
            if isinstance(parsed, dict):
                return {str(k): ensure_str(v) for k, v in parsed.items()}
        except Exception:
            continue

    return {"_parse_failed": "true"}


def extract_stage3_from_markdown(raw_text: str) -> dict:
    """의장 AI가 JSON 형식을 지키지 못한 경우 마크다운 섹션 분리 또는 원문 폴백을 수행합니다."""
    raw = ensure_str(raw_text)
    sections = {
        "final_conclusion": "",
        "action_guide": "",
        "common_consensus": "",
        "discrepancy_analysis": "",
        "audit_checklist": "",
    }
    if not raw:
        return {k: "-" for k in sections}

    heading_pattern = re.compile(
        r"^(?:#{1,4}\s+|(?:\*\*|__)?(?:[0-9]+\.|[①②③④⑤])\s+)(.+?)(?:\*\*|__)?\s*$"
    )
    current_key = None
    buffers = {k: [] for k in sections}

    def match_section_key(header_text: str):
        h = header_text.lower()
        if any(tok in h for tok in ("final_conclusion", "최종 추천", "최종 결론")):
            return "final_conclusion"
        if any(tok in h for tok in ("action_guide", "추진 방향", "추진 가이드", "실무 추진")):
            return "action_guide"
        if any(tok in h for tok in ("common_consensus", "공통", "합의")):
            return "common_consensus"
        if any(tok in h for tok in ("discrepancy_analysis", "이견", "오류 교정", "오류 정정")):
            return "discrepancy_analysis"
        if any(tok in h for tok in ("audit_checklist", "체크리스트", "감사", "인허가")):
            return "audit_checklist"
        return None

    for line in raw.splitlines():
        m = heading_pattern.match(line.strip())
        if m:
            matched_key = match_section_key(m.group(1))
            if matched_key:
                current_key = matched_key
                continue
        if current_key:
            buffers[current_key].append(line)

    for k in sections:
        sections[k] = "\n".join(buffers[k]).strip()

    if not sections["audit_checklist"]:
        sections["audit_checklist"] = raw
    if not sections["final_conclusion"]:
        paragraphs = [p.strip() for p in re.split(r"\n\s*\n", raw) if p.strip()]
        sections["final_conclusion"] = paragraphs[0][:500] if paragraphs else raw[:500]
    if not sections["action_guide"]:
        sections["action_guide"] = sections["audit_checklist"][:500]
    if not sections["common_consensus"]:
        sections["common_consensus"] = sections["final_conclusion"]
    if not sections["discrepancy_analysis"]:
        sections["discrepancy_analysis"] = (
            "의장 AI가 JSON 형식이 아닌 자유 서술 형식으로 응답하여, 원문 전체를 하단 체크리스트 영역에 함께 반영했습니다."
        )

    return sections


async def call_openrouter(client: AsyncOpenAI, model_id: str, system_prompt: str, user_prompt: str, temperature: float = 0.2) -> str:
    try:
        resp = await client.chat.completions.create(
            model=model_id,
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
            temperature=temperature,
        )
        return ensure_str(resp.choices[0].message.content)
    except Exception as e:
        return f"[호출 오류 - {model_id}]: {str(e)}"


async def run_stage1_parallel(client: AsyncOpenAI, models: dict, query: str) -> dict:
    sys_prompt = (
        "당신은 대한민국 건설·건축법, 소방시설법, 국가계약법 및 공공조달 행정 전문 법률가입니다. "
        "질문자의 전제 조건에 조문 번호 오류나 법리적 착오가 있다면 반드시 먼저 정정하고, "
        "반드시 아래 JSON 형식으로만 응답하세요.\n"
        '{"conclusion": "핵심 결론 2~4문장 요약", "basis": "구체적인 법령 조항, 시행령, 고시, 유권해석 및 실무 근거 상세 설명"}'
    )
    tasks = [
        call_openrouter(client, m_id, sys_prompt, query)
        for m_id in models.values()
    ]
    raw_results = await asyncio.gather(*tasks)
    parsed = {}
    for (name, _), raw in zip(models.items(), raw_results):
        data = parse_json_safely(raw)
        if data.get("_parse_failed") or (not data.get("conclusion") and not data.get("basis")):
            data = {
                "conclusion": raw[:400],
                "basis": raw[400:] if len(raw) > 400 else raw,
            }
        else:
            data["conclusion"] = ensure_str(data.get("conclusion")) or raw[:400]
            data["basis"] = ensure_str(data.get("basis")) or raw
        data["raw"] = raw
        parsed[name] = data
    return parsed


async def run_stage2_peer_review(client: AsyncOpenAI, models: dict, query: str, stage1_results: dict) -> dict:
    labels = ["모델 A", "모델 B", "모델 C", "모델 D"]
    names = list(models.keys())
    anon_summary = []
    for lbl, name in zip(labels, names):
        res = stage1_results[name]
        anon_summary.append(
            f"[{lbl}]\n- 결론: {ensure_str(res.get('conclusion'))}\n- 근거: {ensure_str(res.get('basis'))}"
        )
    combined_answers = "\n\n".join(anon_summary)

    sys_prompt = (
        "당신은 교차검증 위원회의 비판적 감사관입니다. "
        "아래 4개 익명 모델의 답변을 현행 대한민국 법령과 대조하여, "
        "① 가장 정확한 모델과 그 이유, ② 다른 모델들이 범한 법조문 번호 오류·시설군 방향 오인·금액 한도 착오·환각을 5줄 이내로 날카롭게 지적하세요."
    )
    user_prompt = f"[원래 질문]\n{query}\n\n[4개 모델의 1차 답변]\n{combined_answers}"

    tasks = [
        call_openrouter(client, m_id, sys_prompt, user_prompt, temperature=0.1)
        for m_id in models.values()
    ]
    reviews = await asyncio.gather(*tasks)
    return {name: ensure_str(rev) for name, rev in zip(names, reviews)}


async def run_stage3_chairman(client: AsyncOpenAI, chairman_model: str, query: str, stage1: dict, stage2: dict) -> dict:
    context_blocks = []
    for name in stage1.keys():
        context_blocks.append(
            f"=== {name} ===\n"
            f"[1차 결론]: {ensure_str(stage1[name].get('conclusion'))}\n"
            f"[1차 근거]: {ensure_str(stage1[name].get('basis'))}\n"
            f"[2차 상호 검증 의견]: {ensure_str(stage2.get(name, ''))}"
        )
    full_context = "\n\n".join(context_blocks)

    sys_prompt = (
        "당신은 4대 AI 교차검증 위원회의 최종 의장(Chairman)입니다. "
        "각 AI의 1차 답변과 2차 상호 반박·오류 지적 내용을 모두 종합하여, "
        "질문 전제에 있던 오류까지 바로잡은 가장 정확하고 감사 방어가 완벽한 최종 결론을 도출하세요. "
        "반드시 아래 JSON 형식으로만 응답하세요.\n"
        "{\n"
        '  "final_conclusion": "표 첫 번째 열에 들어갈 핵심 최종 추천 결론 요약 (3~4문장)",\n'
        '  "action_guide": "표 첫 번째 열에 들어갈 핵심 실무 추진 요약",\n'
        '  "common_consensus": "4대 AI가 공통으로 합의한 법적 결론",\n'
        '  "discrepancy_analysis": "AI 간 의견이 갈린 지점, 각 AI가 범한 오류 정정 내역, 현행 법령 기준 정확한 해석",\n'
        '  "audit_checklist": "발주처·인허가청·감사 대응용 단계별 최종 실무 추진 가이드 및 체크리스트"\n'
        "}"
    )
    user_prompt = f"[원래 질문]\n{query}\n\n[위원회 전체 토론 기록]\n{full_context}"
    raw = await call_openrouter(client, chairman_model, sys_prompt, user_prompt, temperature=0.1)
    data = parse_json_safely(raw)
    fallback = extract_stage3_from_markdown(raw)

    required_keys = [
        "final_conclusion",
        "action_guide",
        "common_consensus",
        "discrepancy_analysis",
        "audit_checklist",
    ]
    if data.get("_parse_failed"):
        result = fallback
    else:
        result = {}
        for k in required_keys:
            val = ensure_str(data.get(k))
            result[k] = val if val else fallback[k]

    result["raw"] = raw
    return result


async def run_full_council(
    api_key: str,
    models: dict,
    chairman_model: str,
    query: str,
    enable_peer_review: bool,
    progress_callback=None,
) -> tuple[dict, dict, dict]:
    """단일 AsyncOpenAI 클라이언트와 이벤트 루프 안에서 1·2·3단계를 순차 실행합니다."""
    async with AsyncOpenAI(
        base_url="https://openrouter.ai/api/v1",
        api_key=api_key.strip(),
    ) as client:
        if progress_callback:
            progress_callback("⏳ **[1단계]** 4대 AI 모델에 동시에 병렬 질의 중...")
        stage1_res = await run_stage1_parallel(client, models, query)
        if progress_callback:
            progress_callback("✅ **[1단계 완료]** 4개 모델 초기 답변 수집 완료")

        stage2_res = {}
        if enable_peer_review:
            if progress_callback:
                progress_callback("⏳ **[2단계]** AI 간 익명 상호 반박 및 법령 오류 색출 중...")
            stage2_res = await run_stage2_peer_review(client, models, query, stage1_res)
            if progress_callback:
                progress_callback("✅ **[2단계 완료]** 상호 오류 검증 완료")

        if progress_callback:
            progress_callback("⏳ **[3단계]** 의장 AI가 공통 결론·이견·최종 실무 가이드를 종합 중...")
        stage3_res = await run_stage3_chairman(client, chairman_model, query, stage1_res, stage2_res)
        if progress_callback:
            progress_callback("✅ **[3단계 완료]** 최종 교차 검증 보고서 생성 완료!")

    return stage1_res, stage2_res, stage3_res


# ==========================================
# 4. 사이드바 UI (API 키 및 모델 설정)
# ==========================================
with st.sidebar:
    st.header("🔑 API 및 위원회 모델 설정")
    api_key = st.text_input(
        "OpenRouter API Key",
        type="password",
        placeholder="sk-or-v1-...",
        help="openrouter.ai에서 발급받은 API 키를 입력하세요.",
    )

    st.divider()
    st.subheader("🤖 4대 AI 패널 구성 (수정 가능)")

    m_perplexity = st.text_input(
        "1. 검색·법령 앵커 (Perplexity)",
        value="perplexity/sonar-reasoning-pro",
    )
    m_claude = st.text_input(
        "2. 정밀 법리·반박 (Claude)",
        value="anthropic/claude-sonnet-4.5",
    )
    m_gemini = st.text_input(
        "3. 실무 구조화 (Gemini)",
        value="google/gemini-4-hydrogen",
    )
    m_gpt = st.text_input(
        "4. 제3자 체크리스트 (ChatGPT)",
        value="openai/gpt-5.1",
    )

    st.divider()
    chairman_model = st.selectbox(
        "👑 최종 의장(Chairman) 모델",
        options=[
            "google/gemini-4-hydrogen",
            "google/gemini-3.1-pro-preview",
            "anthropic/claude-sonnet-4.5",
            "openai/gpt-5.1",
            "perplexity/sonar-reasoning-pro",
        ],
        index=0,
    )

    enable_peer_review = st.checkbox(
        "2단계 상호 반박·오류 검증(Peer Review) 실행",
        value=True,
        help="4개 AI가 서로의 1차 답변을 익명으로 교차 채점하고 오류를 색출합니다.",
    )

# ==========================================
# 5. 메인 화면 UI
# ==========================================
st.title("⚖️ 4대 AI 법률·실무 교차검증 위원회 (LLM Council)")
st.caption("Perplexity · Claude · Gemini · ChatGPT 동시 질의 → 상호 오류 검증 → 의장 AI 최종 결론 → 가로형 Word(.docx) 자동 출력")

doc_title = st.text_input(
    "📄 보고서 제목",
    value="법적·실무 쟁점 4대 AI 교차 검증 종합 보고서",
)

default_prompt = """대한민국 국가기관 임시청사 리모델링 사업에 대해 건축법, 소방시설법, 국가계약법, 전력기술관리법, 정보통신공사업법, 소방시설공사업법을 기준으로 검토해 주세요.
1. 근린생활시설(제7호)을 공공업무시설(제8호, 5,606.55㎡)로 변경 시 용도변경 허가 vs 신고 여부
2. 수용인원(3㎡당 1인) 산정 결과의 소방설비 연동 범위 및 6층 건물의 공공청사 방염 의무 여부
3. 1차 용도변경 신고와 2차 칸막이 공사의 시차 발생 시 소방 행정 절차 및 분할계약 리스크
4. 설계비 약 1.2억 원 규모에서 여성기업 수의계약 한도(1억 원 이하 2인 견적) 및 공종별 분리발주 적법성"""

user_query = st.text_area(
    "📝 교차 검증할 질의 내용을 입력하세요",
    value=default_prompt,
    height=200,
)

run_btn = st.button("🚀 4대 AI 교차검증 실행", type="primary", use_container_width=True)

if run_btn:
    if not api_key:
        st.error("왼쪽 사이드바에 OpenRouter API Key를 먼저 입력해 주세요.")
        st.stop()
    if not user_query.strip():
        st.warning("질의 내용을 입력해 주세요.")
        st.stop()

    models = {
        "1. Perplexity": m_perplexity.strip(),
        "2. Claude": m_claude.strip(),
        "3. Gemini": m_gemini.strip(),
        "4. ChatGPT": m_gpt.strip(),
    }

    with st.status("4대 AI 교차검증 위원회를 가동 중입니다...", expanded=True) as status:
        stage1_res, stage2_res, stage3_res = asyncio.run(
            run_full_council(
                api_key=api_key,
                models=models,
                chairman_model=chairman_model,
                query=user_query,
                enable_peer_review=enable_peer_review,
                progress_callback=st.write,
            )
        )
        status.update(label="🎉 4대 AI 교차검증이 모두 완료되었습니다!", state="complete", expanded=False)

    st.session_state["last_run"] = {
        "title": doc_title,
        "query": user_query,
        "stage1": stage1_res,
        "stage2": stage2_res,
        "stage3": stage3_res,
    }

# ==========================================
# 6. 결과 출력 및 다운로드 영역
# ==========================================
if "last_run" in st.session_state:
    data = st.session_state["last_run"]
    s1 = data["stage1"]
    s2 = data["stage2"]
    s3 = data["stage3"]

    st.divider()
    st.subheader("👑 의장 AI 최종 교차 검증 결론")

    col_c1, col_c2 = st.columns(2)
    with col_c1:
        st.markdown("##### 🔴 최종 추천 결론")
        st.markdown(f"<div style='color:#CC0000; font-weight:bold; background:#FFF5F5; padding:14px; border-radius:8px; border-left:5px solid #CC0000;'>{s3.get('final_conclusion', '')}</div>", unsafe_allow_html=True)
    with col_c2:
        st.markdown("##### 🟠 핵심 실무 추진 방향")
        st.markdown(f"<div style='color:#E65100; font-weight:bold; background:#FFF8F1; padding:14px; border-radius:8px; border-left:5px solid #E65100;'>{s3.get('action_guide', '')}</div>", unsafe_allow_html=True)

    st.divider()
    st.subheader("📊 4대 AI 답변 및 상호 검증 비교 매트릭스")

    cols = st.columns(4)
    for idx, (m_name, res) in enumerate(s1.items()):
        with cols[idx]:
            st.markdown(f"#### {m_name}")
            st.markdown("**[결론]**")
            st.markdown(f"<span style='color:#CC0000; font-weight:bold;'>{res.get('conclusion', '')}</span>", unsafe_allow_html=True)
            st.markdown("**[주요 근거 및 법령]**")
            st.markdown(f"<span style='color:#E65100; font-weight:bold;'>{res.get('basis', '')}</span>", unsafe_allow_html=True)
            if m_name in s2 and s2[m_name]:
                with st.expander("🔍 2차 상호 검증 의견 보기"):
                    st.write(s2[m_name])

    st.divider()
    st.subheader("📑 쟁점별 상세 종합 분석")
    st.markdown("#### ① 공통된 법적·실무적 결론")
    st.markdown(f"<span style='color:#CC0000; font-weight:bold;'>{s3.get('common_consensus', '')}</span>", unsafe_allow_html=True)

    st.markdown("#### ② AI 간 이견 및 오류 교정 내역 (현행 법령 기준 정확한 해석)")
    st.markdown(f"<span style='color:#E65100; font-weight:bold;'>{s3.get('discrepancy_analysis', '')}</span>", unsafe_allow_html=True)

    st.markdown("#### ③ 감사·인허가 대비 최종 실무 체크리스트")
    st.write(s3.get("audit_checklist", ""))

    # 파일 다운로드 버튼 (가로형 Word + Markdown)
    st.divider()
    st.subheader("💾 비교 보고서 파일 다운로드")
    dl_col1, dl_col2 = st.columns(2)

    docx_bytes = generate_landscape_docx(data["title"], data["query"], s1, s2, s3)
    with dl_col1:
        st.download_button(
            label="📥 가로형 Word 보고서 다운로드 (.docx)",
            data=docx_bytes,
            file_name=f"AI_교차검증_보고서_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )

    md_text = f"# {data['title']}\n\n## 1. 최종 추천 결론\n{s3.get('final_conclusion', '')}\n\n## 2. AI 간 이견 및 오류 교정\n{s3.get('discrepancy_analysis', '')}\n\n## 3. 실무 체크리스트\n{s3.get('audit_checklist', '')}\n"
    with dl_col2:
        st.download_button(
            label="📥 마크다운 요약본 다운로드 (.md)",
            data=md_text.encode("utf-8"),
            file_name=f"AI_교차검증_보고서_{datetime.now().strftime('%Y%m%d_%H%M')}.md",
            mime="text/markdown",
            use_container_width=True,
        )
