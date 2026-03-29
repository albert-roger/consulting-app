
"""
consulting_chains.py — premium consulting workflow logic for the Consulting Prep Suite.
"""

import io
import json
import os
import textwrap
from pathlib import Path
from typing import Dict, List, Optional

from dotenv import load_dotenv
from openai import OpenAI
from pydantic import BaseModel, Field

from langchain_core.messages import AIMessage, HumanMessage, SystemMessage
from langchain_core.output_parsers import JsonOutputParser
from langchain_openai import ChatOpenAI

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

from docx import Document
from docx.shared import Inches

from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches as PPTInches, Pt
from pptx.dml.color import RGBColor

from config import OPENAI_API_KEY, DEFAULT_TEMPERATURE

load_dotenv()
TAVILY_API_KEY = os.getenv("TAVILY_API_KEY", "")


def get_llm(model: str = "gpt-4.1-mini", temperature: float = DEFAULT_TEMPERATURE) -> ChatOpenAI:
    if not OPENAI_API_KEY:
        raise ValueError("OPENAI_API_KEY not found in environment.")
    return ChatOpenAI(model=model, temperature=temperature, api_key=OPENAI_API_KEY)


def get_openai_client() -> OpenAI:
    if not OPENAI_API_KEY:
        raise ValueError("OPENAI_API_KEY not found in environment.")
    return OpenAI(api_key=OPENAI_API_KEY)


def transcribe_audio_bytes(audio_bytes: bytes, filename: str = "reply.wav", model: str = "gpt-4o-mini-transcribe") -> str:
    if not audio_bytes:
        return ""
    client = get_openai_client()
    bio = io.BytesIO(audio_bytes)
    bio.name = filename
    transcript = client.audio.transcriptions.create(model=model, file=bio)
    return getattr(transcript, "text", "").strip()


# =============================================================================
# Research and synthesis
# =============================================================================

class CompanyContext(BaseModel):
    company_summary: str
    current_data_landscape: str
    competitive_position: str
    key_competitors: List[str]
    strategic_priorities: List[str]
    benchmark_highlights: List[str]


class UseCase(BaseModel):
    title: str
    description: str
    category: str
    duration_weeks_estimate: int = Field(ge=8, le=52)
    marginal_impact_quality: int = Field(ge=1, le=5)
    marginal_impact_cost: int = Field(ge=1, le=5)
    marginal_impact_value: int = Field(ge=1, le=5)
    short_term_advantage: int = Field(ge=1, le=5)
    long_term_advantage: int = Field(ge=1, le=5)
    data_readiness_required: str
    key_risks: str
    why_relevant: str
    roi_rationale: str
    cost_rationale: str
    feasibility_rationale: str
    competitive_advantage_rationale: str
    competitor_examples: List[str]


class UseCaseList(BaseModel):
    use_cases: List[UseCase]


class Recommendation(BaseModel):
    rank: int
    use_case_title: str
    goal_fit: str
    one_liner: str
    next_step: str


class ProjectPhase(BaseModel):
    phase_name: str
    weeks_start: int
    weeks_end: int
    objective: str
    deliverables: List[str]
    team_focus: str


class ProjectTask(BaseModel):
    workstream: str
    phase_name: str
    task_name: str
    start_week: int
    end_week: int
    owner_role: str
    support_roles: List[str]
    effort_hours: int
    objective: str
    deliverables: List[str]
    dependencies: List[str]
    notes: str


class DetailedProjectPlan(BaseModel):
    project_title: str
    executive_summary: str
    total_weeks: int
    phases: List[ProjectPhase]
    workstreams: List[str]
    tasks: List[ProjectTask]
    governance_model: str
    risks: List[str]
    assumptions: List[str]
    success_metrics: List[str]
    dependencies: List[str]


def research_client_ai_initiatives(company_name: str, sector: str, max_results: int = 10) -> List[dict]:
    fallback = [
        {
            "title": f"{company_name}: typical transformation themes",
            "url": "",
            "content": (
                f"{company_name} operates in {sector}. Common priorities in this sector include demand forecasting, "
                "pricing optimisation, predictive maintenance, workforce copilots, customer service automation, "
                "and data platform modernisation."
            ),
            "score": 1.0,
        },
        {
            "title": f"{sector}: peer AI initiatives",
            "url": "",
            "content": (
                f"Competitors in {sector} commonly pursue forecasting engines, asset optimisation, digital twins, "
                "knowledge assistants, process mining, and governance for production AI deployment."
            ),
            "score": 0.95,
        },
        {
            "title": f"{sector}: common data bottlenecks",
            "url": "",
            "content": (
                f"Typical blockers include fragmented source systems, inconsistent master data, reporting latency, "
                "manual spreadsheet workflows, and poor model operationalisation."
            ),
            "score": 0.9,
        },
    ]
    queries = [
        f"{company_name} AI data analytics digital transformation",
        f"{company_name} competitors AI initiatives {sector}",
        f"{sector} AI use cases operations data platform generative AI",
    ]
    if not TAVILY_API_KEY:
        return fallback[:max_results]
    try:
        from tavily import TavilyClient
        client = TavilyClient(api_key=TAVILY_API_KEY)
        seen = set()
        results = []
        for query in queries:
            response = client.search(query=query, search_depth="advanced", max_results=max_results // 2 + 2, include_answer=False)
            for item in response.get("results", []):
                url = item.get("url", "")
                key = url or f"{item.get('title', '')}-{item.get('content', '')[:120]}"
                if key in seen:
                    continue
                seen.add(key)
                results.append({
                    "title": item.get("title", ""),
                    "url": url,
                    "content": item.get("content", ""),
                    "score": item.get("score", 0.0),
                })
        results.sort(key=lambda x: x["score"], reverse=True)
        return results[:max_results] if results else fallback[:max_results]
    except Exception:
        return fallback[:max_results]


def generate_company_context(
    company_name: str,
    sector: str,
    research_results: List[dict],
    model: str = "gpt-4.1-mini",
) -> CompanyContext:
    llm = get_llm(model=model)
    parser = JsonOutputParser(pydantic_object=CompanyContext)
    research_text = "\n\n".join(
        f"[{i+1}] {r.get('title','')}: {r.get('content','')[:800]}"
        for i, r in enumerate(research_results[:8])
    )
    system_prompt = textwrap.dedent("""
        You are a senior strategy consultant preparing a crisp client snapshot.
        Use the source snippets to infer a plausible but careful view of the company.
        Be specific, but avoid inventing obscure details that are not supported by the snippets.
        Respond only with valid JSON.
    """).strip()
    user_prompt = textwrap.dedent(f"""
        Client: {company_name}
        Sector: {sector}

        Source snippets:
        ---
        {research_text}
        ---

        Return a JSON object with:
        - company_summary: 2 concise sentences
        - current_data_landscape: 2 concise sentences on the likely current data estate and architecture constraints
        - competitive_position: 2 concise sentences on where the company appears to sit vs competitors
        - key_competitors: list of 3 to 5 competitors or peer groups
        - strategic_priorities: list of 4 priorities
        - benchmark_highlights: list of 4 short benchmark observations
    """).strip()
    response = llm.invoke([SystemMessage(content=system_prompt), HumanMessage(content=user_prompt)])
    content = response.content if hasattr(response, "content") else str(response)
    return CompanyContext(**parser.parse(content))


def generate_use_cases(
    company_name: str,
    sector: str,
    research_snippets: List[str],
    company_context: CompanyContext,
    model: str = "gpt-4.1-mini",
    n_ideas: int = 8,
) -> List[UseCase]:
    llm = get_llm(model=model)
    parser = JsonOutputParser(pydantic_object=UseCaseList)
    research_text = "\n\n".join(f"[{i+1}] {s[:700]}" for i, s in enumerate(research_snippets[:8]) if s)
    system_prompt = textwrap.dedent("""
        You are a senior AI and data consulting partner.
        Generate credible, commercially relevant project ideas for a client proposal.
        Keep them implementable by a consulting team in under 12 months.
        Every project must include competitor examples and a clear business case.
        Respond only with valid JSON.
    """).strip()
    user_prompt = textwrap.dedent(f"""
        Client: {company_name}
        Sector: {sector}

        Client context:
        - Summary: {company_context.company_summary}
        - Current data landscape: {company_context.current_data_landscape}
        - Competitive position: {company_context.competitive_position}
        - Priorities: {json.dumps(company_context.strategic_priorities)}
        - Benchmark highlights: {json.dumps(company_context.benchmark_highlights)}

        Research snippets:
        ---
        {research_text}
        ---

        Generate exactly {n_ideas} use cases.
        Each use case must contain:
        - title
        - description
        - category
        - duration_weeks_estimate
        - marginal_impact_quality
        - marginal_impact_cost
        - marginal_impact_value
        - short_term_advantage
        - long_term_advantage
        - data_readiness_required
        - key_risks
        - why_relevant
        - roi_rationale
        - cost_rationale
        - feasibility_rationale
        - competitive_advantage_rationale
        - competitor_examples

        competitor_examples must be a list of 2 or 3 concise initiatives from peers or direct competitors.
        Keep all rationales to one sentence each.
        """).strip()
    response = llm.invoke([SystemMessage(content=system_prompt), HumanMessage(content=user_prompt + "\n\n" + parser.get_format_instructions())])
    content = response.content if hasattr(response, "content") else str(response)
    raw = parser.parse(content)
    return [UseCase(**item) for item in raw.get("use_cases", [])]


def recommend_top_projects(use_cases: List[UseCase], company_name: str, model: str = "gpt-4.1-mini") -> List[Recommendation]:
    llm = get_llm(model=model)
    parser = JsonOutputParser()
    use_case_summaries = "\n".join(
        f"- {uc.title} [{uc.category}] | Q{uc.marginal_impact_quality} C{uc.marginal_impact_cost} "
        f"V{uc.marginal_impact_value} ST{uc.short_term_advantage} LT{uc.long_term_advantage} | "
        f"ROI={uc.roi_rationale} | Feasibility={uc.feasibility_rationale}"
        for uc in use_cases
    )
    system_prompt = "You are a senior AI strategy consultant. Respond only with valid JSON."
    user_prompt = textwrap.dedent(f"""
        Client: {company_name}
        Available use cases:
        {use_case_summaries}

        Select the best use case for each goal:
        1. Quick win
        2. Cost reduction
        3. Revenue growth
        4. Long-term competitive moat
        5. Innovation lighthouse

        Return a JSON array of 5 objects with:
        rank, use_case_title, goal_fit, one_liner, next_step
    """).strip()
    response = llm.invoke([SystemMessage(content=system_prompt), HumanMessage(content=user_prompt)])
    content = response.content if hasattr(response, "content") else str(response)
    raw = parser.parse(content)
    recs = raw if isinstance(raw, list) else raw.get("recommendations", [])
    return [Recommendation(**r) for r in recs]


# =============================================================================
# Staffing and cost
# =============================================================================

DEFAULT_ROLES = {
    "Engagement Manager": 185,
    "Project Manager": 165,
    "Solution Architect": 190,
    "Business Analyst": 120,
    "Data Analyst": 125,
    "Data Engineer": 150,
    "ML Engineer": 160,
    "Data Scientist": 155,
    "AI/GenAI Engineer": 170,
    "Cloud/DevOps Engineer": 155,
}

CATEGORY_TEAM_TEMPLATES = {
    "ML/AI": {
        "Engagement Manager": 0.25,
        "Project Manager": 0.5,
        "Solution Architect": 0.4,
        "Data Engineer": 1.0,
        "ML Engineer": 1.0,
        "Data Scientist": 1.0,
    },
    "Data Platform": {
        "Engagement Manager": 0.2,
        "Project Manager": 0.5,
        "Solution Architect": 0.5,
        "Data Engineer": 2.0,
        "Cloud/DevOps Engineer": 1.0,
        "Business Analyst": 0.5,
    },
    "GenAI/NLP": {
        "Engagement Manager": 0.2,
        "Project Manager": 0.5,
        "Solution Architect": 0.4,
        "AI/GenAI Engineer": 1.5,
        "Data Engineer": 1.0,
        "Business Analyst": 0.5,
    },
    "Streaming/Events": {
        "Engagement Manager": 0.2,
        "Project Manager": 0.5,
        "Solution Architect": 0.4,
        "Data Engineer": 1.5,
        "Cloud/DevOps Engineer": 1.0,
        "ML Engineer": 0.5,
    },
    "Advisory/Strategy": {
        "Engagement Manager": 0.3,
        "Project Manager": 0.5,
        "Solution Architect": 0.5,
        "Business Analyst": 2.0,
        "Data Analyst": 1.0,
    },
}


def build_default_staffing_plan(use_case: UseCase) -> Dict[str, dict]:
    template = CATEGORY_TEAM_TEMPLATES.get(use_case.category, CATEGORY_TEAM_TEMPLATES["ML/AI"])
    weeks = use_case.duration_weeks_estimate
    plan: Dict[str, dict] = {}
    for role, template_fte in DEFAULT_ROLES.items():
        fractional = template.get(role, 0.0)
        members = max(1, round(fractional)) if fractional > 0 else 0
        if fractional > 0 and members > 0:
            hours_per_member = int(round(weeks * 40 * (fractional / members)))
        else:
            hours_per_member = 0
        plan[role] = {
            "members": int(members),
            "hours_per_member": int(hours_per_member),
            "hourly_rate_eur": int(DEFAULT_ROLES[role]),
        }
    return plan


def staffing_summary_text(staffing_plan: Dict[str, dict]) -> str:
    parts = []
    for role, vals in staffing_plan.items():
        members = int(vals.get("members", 0))
        if members <= 0:
            continue
        hours = float(vals.get("hours_per_member", 0))
        rate = float(vals.get("hourly_rate_eur", 0))
        parts.append(f"{role}: {members} members, {hours:.0f} hours per member, €{rate:.0f}/h")
    return "; ".join(parts) if parts else "No staffing defined."


def estimate_project_cost(
    staffing_plan: Dict[str, dict],
    overhead_factor: float = 1.25,
) -> dict:
    cost_breakdown = {}
    total_hours = 0.0
    total_raw = 0.0
    for role, vals in staffing_plan.items():
        members = float(vals.get("members", 0))
        hours_per_member = float(vals.get("hours_per_member", 0))
        rate = float(vals.get("hourly_rate_eur", 0))
        role_hours = members * hours_per_member
        role_cost = role_hours * rate
        if role_hours <= 0:
            continue
        cost_breakdown[role] = {
            "members": members,
            "hours_per_member": hours_per_member,
            "hourly_rate_eur": rate,
            "total_hours": role_hours,
            "total_eur": role_cost,
        }
        total_hours += role_hours
        total_raw += role_cost
    return {
        "total_hours": round(total_hours, 1),
        "total_cost_eur": round(total_raw * overhead_factor, 0),
        "raw_cost_eur": round(total_raw, 0),
        "overhead_factor": overhead_factor,
        "cost_breakdown": cost_breakdown,
    }


# =============================================================================
# Detailed project plan
# =============================================================================

def generate_detailed_project_plan(
    use_case: UseCase,
    company_name: str,
    sector: str,
    company_context: CompanyContext,
    staffing_plan: Dict[str, dict],
    model: str = "gpt-4.1-mini",
) -> DetailedProjectPlan:
    llm = get_llm(model=model)
    parser = JsonOutputParser(pydantic_object=DetailedProjectPlan)
    system_prompt = textwrap.dedent("""
        You are a senior programme manager in a top-tier consulting firm.
        Create a detailed but realistic implementation plan for an enterprise AI/data project.
        The plan must be exportable as a Gantt chart, so tasks need explicit start and end weeks.

        Rules:
        - total project duration must match the selected use case
        - create 4 to 6 phases
        - create 12 to 24 tasks across 3 to 5 workstreams
        - tasks must have concrete owner roles from the staffing plan
        - effort_hours should be realistic for the owner role only
        - dependencies should reference task names or major prerequisites
        - keep language professional and implementation-oriented

        Respond only with valid JSON.
    """).strip()
    user_prompt = textwrap.dedent(f"""
        Client: {company_name}
        Sector: {sector}
        Project: {use_case.title}
        Project description: {use_case.description}
        Category: {use_case.category}
        Duration: {use_case.duration_weeks_estimate} weeks
        Data readiness: {use_case.data_readiness_required}
        Risks: {use_case.key_risks}
        Why relevant: {use_case.why_relevant}
        Current data landscape: {company_context.current_data_landscape}
        Competitive position: {company_context.competitive_position}
        Strategic priorities: {json.dumps(company_context.strategic_priorities)}
        Competitor examples: {json.dumps(use_case.competitor_examples)}
        Staffing plan: {staffing_summary_text(staffing_plan)}

        Return:
        - project_title
        - executive_summary
        - total_weeks
        - phases: each with phase_name, weeks_start, weeks_end, objective, deliverables, team_focus
        - workstreams: list of names
        - tasks: each with workstream, phase_name, task_name, start_week, end_week, owner_role, support_roles, effort_hours, objective, deliverables, dependencies, notes
        - governance_model
        - risks
        - assumptions
        - success_metrics
        - dependencies
    """).strip()
    response = llm.invoke([SystemMessage(content=system_prompt), HumanMessage(content=user_prompt + "\n\n" + parser.get_format_instructions())])
    content = response.content if hasattr(response, "content") else str(response)
    return DetailedProjectPlan(**parser.parse(content))


# =============================================================================
# Deck generation
# =============================================================================

def _clamp(text: str, max_len: int) -> str:
    text = str(text or "").strip()
    return text if len(text) <= max_len else text[:max_len - 1].rstrip() + "…"


def sanitize_deck(deck: dict) -> dict:
    slides = []
    for slide in deck.get("slides", []):
        s = dict(slide)
        for key, max_len in {
            "title": 70,
            "subtitle": 100,
            "body": 360,
            "visual_title": 55,
            "chart_caption": 110,
        }.items():
            if key in s:
                s[key] = _clamp(s.get(key, ""), max_len)
        for key, max_len, n in [
            ("bullets", 110, 6),
            ("competitor_points", 110, 5),
            ("visual_steps", 80, 5),
            ("data_assets", 60, 4),
            ("value_streams", 70, 4),
            ("reasons", 95, 4),
            ("roles", 90, 8),
        ]:
            if isinstance(s.get(key), list):
                s[key] = [_clamp(x, max_len) for x in s[key][:n]]
        slides.append(s)
    deck["slides"] = slides
    return deck


def generate_pitch_deck_content(
    use_case: UseCase,
    company_name: str,
    sector: str,
    company_context: CompanyContext,
    detailed_plan: DetailedProjectPlan,
    cost_estimate: dict,
    consultant_firm: str = "Consulting Firm",
    extra_context: str = "",
    model: str = "gpt-4.1",
) -> dict:
    llm = get_llm(model=model)
    parser = JsonOutputParser()
    total_cost_k = round(cost_estimate["total_cost_eur"] / 1000, 0)
    phases_payload = [p.model_dump() if hasattr(p, "model_dump") else p.dict() for p in detailed_plan.phases]
    system_prompt = textwrap.dedent("""
        You are a senior consulting partner writing a premium client proposal deck.
        The deck should feel specific, visual, and commercially sharp.
        Keep titles concise and bullets compact.
        Respond only with valid JSON.
    """).strip()
    user_prompt = textwrap.dedent(f"""
        Client: {company_name}
        Sector: {sector}
        Consulting firm: {consultant_firm}

        Company summary: {company_context.company_summary}
        Current data landscape: {company_context.current_data_landscape}
        Competitive position: {company_context.competitive_position}
        Competitors: {json.dumps(company_context.key_competitors)}
        Benchmark highlights: {json.dumps(company_context.benchmark_highlights)}

        Recommended project:
        - Title: {use_case.title}
        - Description: {use_case.description}
        - Why relevant: {use_case.why_relevant}
        - ROI rationale: {use_case.roi_rationale}
        - Cost rationale: {use_case.cost_rationale}
        - Feasibility rationale: {use_case.feasibility_rationale}
        - Competitive advantage rationale: {use_case.competitive_advantage_rationale}
        - Competitor examples: {json.dumps(use_case.competitor_examples)}

        Detailed plan summary:
        - Executive summary: {detailed_plan.executive_summary}
        - Governance model: {detailed_plan.governance_model}
        - Success metrics: {json.dumps(detailed_plan.success_metrics)}
        - Risks: {json.dumps(detailed_plan.risks)}
        - Key assumptions: {json.dumps(detailed_plan.assumptions)}
        - Phases: {json.dumps(phases_payload)}
        - Total budget: ~€{total_cost_k}K

        Additional context: {extra_context or 'None'}

        Return a JSON object with deck_title, subtitle, and slides.
        Create exactly 12 slides in this order:
        1 title
        2 client_snapshot
        3 data_landscape_fit
        4 competitor_position
        5 recommendation
        6 business_case
        7 architecture_visual
        8 roadmap
        9 gantt_overview
        10 team_governance
        11 investment_roi
        12 next_steps

        Slide guidance:
        - client_snapshot: body + bullets
        - data_landscape_fit: body + bullets
        - competitor_position: body + competitor_points
        - recommendation: body + bullets
        - business_case: body + reasons (cost, ROI, feasibility, competitive advantage)
        - architecture_visual: body + visual_title + visual_steps + data_assets + value_streams
        - roadmap: body + phases
        - gantt_overview: body + bullets
        - team_governance: body + roles + bullets
        - investment_roi: body + bullets
        - next_steps: body + bullets
    """).strip()
    response = llm.invoke([SystemMessage(content=system_prompt), HumanMessage(content=user_prompt)])
    content = response.content if hasattr(response, "content") else str(response)
    return sanitize_deck(parser.parse(content))


def build_pptx_from_content(
    deck_content: dict,
    company_name: str,
    output_path: str,
    branding: str = "modern",
    consultant_firm: str = "Consulting Firm",
) -> str:
    prs = Presentation()
    prs.slide_width = PPTInches(13.333)
    prs.slide_height = PPTInches(7.5)

    palette = {
        "bg": RGBColor.from_string("F6F8FB"),
        "panel": RGBColor.from_string("FFFFFF"),
        "text": RGBColor.from_string("0F172A"),
        "muted": RGBColor.from_string("475569"),
        "primary": RGBColor.from_string("2563EB"),
        "accent": RGBColor.from_string("7C3AED"),
        "success": RGBColor.from_string("10B981"),
        "soft": RGBColor.from_string("E2E8F0"),
    }

    def rect(slide, x, y, w, h, fill, line=None, rounded=False):
        shape = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE if rounded else MSO_AUTO_SHAPE_TYPE.RECTANGLE,
            PPTInches(x), PPTInches(y), PPTInches(w), PPTInches(h)
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
        if line:
            shape.line.color.rgb = line
        else:
            shape.line.fill.background()
        return shape

    def textbox(slide, x, y, w, h, text, size=20, bold=False, color=None, align=PP_ALIGN.LEFT):
        tb = slide.shapes.add_textbox(PPTInches(x), PPTInches(y), PPTInches(w), PPTInches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = Pt(6)
        tf.margin_right = Pt(6)
        tf.margin_top = Pt(4)
        tf.margin_bottom = Pt(4)
        tf.vertical_anchor = MSO_ANCHOR.TOP
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = str(text or "")
        font = run.font
        font.name = "Aptos"
        font.size = Pt(size)
        font.bold = bold
        font.color.rgb = color or palette["text"]
        return tb

    def bullets(slide, x, y, w, h, items, size=14, color=None):
        tb = slide.shapes.add_textbox(PPTInches(x), PPTInches(y), PPTInches(w), PPTInches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.clear()
        for i, item in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = str(item)
            p.level = 0
            p.bullet = True
            p.font.name = "Aptos"
            p.font.size = Pt(size)
            p.font.color.rgb = color or palette["text"]
        return tb

    def footer(slide, label=""):
        textbox(slide, 0.35, 7.0, 5.5, 0.22, f"{consultant_firm} • Confidential", size=9, color=palette["muted"])
        textbox(slide, 10.2, 7.0, 2.7, 0.22, label, size=9, color=palette["muted"], align=PP_ALIGN.RIGHT)

    def page_title(slide, title, subtitle=""):
        textbox(slide, 0.55, 0.35, 8.6, 0.45, title, size=24, bold=True)
        if subtitle:
            textbox(slide, 0.57, 0.82, 10.8, 0.3, subtitle, size=10, color=palette["muted"])

    deck_title = deck_content.get("deck_title", "AI Transformation Proposal")
    slides = deck_content.get("slides", [])

    for idx, s in enumerate(slides, start=1):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = palette["bg"]
        stype = s.get("slide_type", "content")
        title = s.get("title", "")
        subtitle = s.get("subtitle", "")
        body = s.get("body", "")

        if stype == "title":
            rect(slide, 0, 0, 13.333, 7.5, palette["panel"])
            rect(slide, 0.55, 0.75, 12.2, 5.5, palette["panel"], rounded=True)
            rect(slide, 0.55, 0.75, 12.2, 0.18, palette["primary"])
            textbox(slide, 0.9, 1.4, 8.8, 1.2, title or deck_title, size=28, bold=True)
            textbox(slide, 0.92, 2.55, 7.8, 0.6, subtitle or f"Prepared for {company_name}", size=16, color=palette["muted"])
            rect(slide, 9.35, 1.5, 2.8, 1.1, palette["primary"], rounded=True)
            textbox(slide, 9.55, 1.78, 2.4, 0.4, company_name, size=17, bold=True, color=RGBColor(255,255,255), align=PP_ALIGN.CENTER)
            rect(slide, 1.0, 4.0, 3.5, 1.25, palette["soft"], rounded=True)
            rect(slide, 4.75, 4.0, 3.5, 1.25, palette["soft"], rounded=True)
            rect(slide, 8.5, 4.0, 3.0, 1.25, palette["soft"], rounded=True)
            textbox(slide, 1.2, 4.35, 3.1, 0.5, "Client snapshot", size=18, bold=True, color=palette["primary"])
            textbox(slide, 4.95, 4.35, 3.1, 0.5, "Business case", size=18, bold=True, color=palette["accent"])
            textbox(slide, 8.7, 4.35, 2.6, 0.5, "Execution plan", size=18, bold=True, color=palette["success"])
            footer(slide, company_name)
            continue

        page_title(slide, title, subtitle)

        rect(slide, 0.55, 1.05, 12.2, 5.7, palette["panel"], line=palette["soft"], rounded=True)

        if stype in {"client_snapshot", "data_landscape_fit", "competitor_position", "recommendation", "gantt_overview", "next_steps"}:
            textbox(slide, 0.85, 1.45, 5.65, 1.0, body, size=15, color=palette["muted"])
            bullets(slide, 0.9, 2.4, 5.4, 3.7, s.get("bullets", []) or s.get("competitor_points", []), size=14)
            rect(slide, 6.8, 1.5, 5.35, 4.75, palette["soft"], rounded=True)
            if stype == "competitor_position":
                textbox(slide, 7.1, 1.8, 4.9, 0.4, "Where the client sits today", size=18, bold=True, color=palette["primary"])
                points = s.get("competitor_points", [])
                for i, pt in enumerate(points[:4]):
                    rect(slide, 7.1, 2.45 + i * 0.82, 4.7, 0.58, palette["panel"], line=palette["soft"], rounded=True)
                    textbox(slide, 7.25, 2.6 + i * 0.82, 4.4, 0.32, pt, size=12)
            elif stype == "gantt_overview":
                textbox(slide, 7.1, 1.8, 4.9, 0.4, "Delivery cadence", size=18, bold=True, color=palette["primary"])
                for i, bl in enumerate((s.get("bullets") or [])[:5]):
                    rect(slide, 7.1, 2.35 + i * 0.65, 4.5, 0.38, palette["primary"] if i % 2 == 0 else palette["accent"], rounded=True)
                    textbox(slide, 7.25, 2.42 + i * 0.65, 4.2, 0.24, bl, size=11, color=RGBColor(255,255,255))
            else:
                textbox(slide, 7.1, 1.8, 4.9, 0.4, "Executive takeaways", size=18, bold=True, color=palette["primary"])
                highlight_items = (s.get("bullets") or s.get("competitor_points") or [])[:4]
                for i, item in enumerate(highlight_items):
                    rect(slide, 7.1, 2.35 + i * 0.82, 4.7, 0.58, palette["panel"], line=palette["soft"], rounded=True)
                    textbox(slide, 7.25, 2.5 + i * 0.82, 4.35, 0.3, item, size=12)
        elif stype == "business_case":
            textbox(slide, 0.85, 1.45, 5.55, 0.8, body, size=15, color=palette["muted"])
            reasons = s.get("reasons", [])
            for i, reason in enumerate(reasons[:4]):
                x = 0.9 + (i % 2) * 2.9
                y = 2.35 + (i // 2) * 1.5
                rect(slide, x, y, 2.45, 1.1, palette["soft"], rounded=True)
                textbox(slide, x + 0.12, y + 0.15, 2.1, 0.75, reason, size=12)
            rect(slide, 7.0, 1.55, 5.1, 4.8, palette["panel"], line=palette["soft"], rounded=True)
            textbox(slide, 7.25, 1.9, 4.6, 0.4, "Why this project now", size=18, bold=True, color=palette["primary"])
            bullets(slide, 7.25, 2.45, 4.4, 3.2, reasons, size=13)
        elif stype == "architecture_visual":
            textbox(slide, 0.85, 1.45, 5.55, 0.75, body, size=15, color=palette["muted"])
            textbox(slide, 0.9, 2.2, 5.4, 0.35, s.get("visual_title", "Solution flow"), size=18, bold=True, color=palette["primary"])
            steps = s.get("visual_steps", [])[:4]
            x_positions = [0.9, 3.15, 5.4, 7.65]
            for i, step in enumerate(steps):
                rect(slide, x_positions[i], 3.05, 1.9, 1.0, palette["soft"], rounded=True)
                textbox(slide, x_positions[i] + 0.12, 3.22, 1.65, 0.55, step, size=12, align=PP_ALIGN.CENTER)
                if i < len(steps) - 1:
                    textbox(slide, x_positions[i] + 1.92, 3.35, 0.26, 0.2, "→", size=22, bold=True, color=palette["primary"], align=PP_ALIGN.CENTER)
            textbox(slide, 0.95, 4.55, 2.7, 0.28, "Data assets", size=16, bold=True, color=palette["accent"])
            bullets(slide, 0.95, 4.85, 2.9, 1.2, s.get("data_assets", []), size=11)
            textbox(slide, 4.35, 4.55, 2.7, 0.28, "Value streams", size=16, bold=True, color=palette["success"])
            bullets(slide, 4.35, 4.85, 3.0, 1.2, s.get("value_streams", []), size=11)
            rect(slide, 8.6, 4.55, 3.1, 1.35, palette["panel"], line=palette["soft"], rounded=True)
            textbox(slide, 8.8, 4.95, 2.7, 0.4, "Fits the current estate with targeted upgrades, not a full rebuild.", size=12, align=PP_ALIGN.CENTER)
        elif stype == "roadmap":
            textbox(slide, 0.85, 1.45, 11.1, 0.75, body, size=15, color=palette["muted"])
            phases = s.get("phases", [])
            n = max(1, len(phases))
            width = 11.0 / n
            for i, ph in enumerate(phases):
                x = 0.85 + i * width
                rect(slide, x, 2.55, width - 0.15, 0.55, palette["primary"] if i % 2 == 0 else palette["accent"], rounded=True)
                textbox(slide, x + 0.08, 2.7, width - 0.32, 0.18, ph.get("name", f"Phase {i+1}"), size=11, bold=True, color=RGBColor(255,255,255), align=PP_ALIGN.CENTER)
                rect(slide, x, 3.2, width - 0.15, 2.4, palette["soft"], rounded=True)
                textbox(slide, x + 0.08, 3.35, width - 0.32, 0.25, ph.get("duration", ""), size=10, color=palette["muted"], align=PP_ALIGN.CENTER)
                textbox(slide, x + 0.08, 3.7, width - 0.32, 1.7, ph.get("focus", ""), size=11)
        elif stype == "team_governance":
            textbox(slide, 0.85, 1.45, 5.55, 0.75, body, size=15, color=palette["muted"])
            roles = s.get("roles", [])[:6]
            for i, role in enumerate(roles):
                rect(slide, 0.9 + (i % 2) * 2.85, 2.4 + (i // 2) * 0.82, 2.5, 0.55, palette["soft"], rounded=True)
                textbox(slide, 1.02 + (i % 2) * 2.85, 2.55 + (i // 2) * 0.82, 2.2, 0.22, role, size=12)
            rect(slide, 6.85, 1.55, 5.0, 4.8, palette["panel"], line=palette["soft"], rounded=True)
            textbox(slide, 7.1, 1.9, 4.6, 0.32, "Governance rituals", size=18, bold=True, color=palette["primary"])
            bullets(slide, 7.15, 2.45, 4.4, 3.4, s.get("bullets", []), size=13)
        elif stype == "investment_roi":
            textbox(slide, 0.85, 1.45, 5.55, 0.75, body, size=15, color=palette["muted"])
            rect(slide, 0.95, 2.4, 2.8, 1.25, palette["primary"], rounded=True)
            rect(slide, 4.0, 2.4, 2.8, 1.25, palette["accent"], rounded=True)
            textbox(slide, 1.15, 2.68, 2.4, 0.28, "Investment", size=14, color=RGBColor(255,255,255), align=PP_ALIGN.CENTER)
            textbox(slide, 1.15, 3.02, 2.4, 0.28, s.get("investment", ""), size=22, bold=True, color=RGBColor(255,255,255), align=PP_ALIGN.CENTER)
            textbox(slide, 4.2, 2.68, 2.4, 0.28, "ROI horizon", size=14, color=RGBColor(255,255,255), align=PP_ALIGN.CENTER)
            textbox(slide, 4.2, 3.02, 2.4, 0.28, s.get("roi_horizon", ""), size=22, bold=True, color=RGBColor(255,255,255), align=PP_ALIGN.CENTER)
            bullets(slide, 7.15, 2.25, 4.6, 3.7, s.get("bullets", []), size=13)
        else:
            textbox(slide, 0.85, 1.45, 10.8, 0.8, body, size=15, color=palette["muted"])
            bullets(slide, 0.95, 2.35, 11.2, 3.9, s.get("bullets", []), size=13)

        footer(slide, company_name)

    prs.save(output_path)
    return output_path


# =============================================================================
# Exports
# =============================================================================

def build_gantt_excel(detailed_plan: DetailedProjectPlan, staffing_plan: Dict[str, dict], output_path: str) -> str:
    wb = Workbook()
    ws_summary = wb.active
    ws_summary.title = "Summary"
    ws_tasks = wb.create_sheet("Tasks")
    ws_gantt = wb.create_sheet("Gantt")
    ws_staff = wb.create_sheet("Staffing")

    header_fill = PatternFill("solid", fgColor="2563EB")
    soft_fill = PatternFill("solid", fgColor="DBEAFE")
    gantt_fill = PatternFill("solid", fgColor="7C3AED")
    border = Border(left=Side(style="thin", color="D1D5DB"), right=Side(style="thin", color="D1D5DB"),
                    top=Side(style="thin", color="D1D5DB"), bottom=Side(style="thin", color="D1D5DB"))

    # Summary
    ws_summary["A1"] = "Project"
    ws_summary["B1"] = detailed_plan.project_title
    ws_summary["A2"] = "Executive summary"
    ws_summary["B2"] = detailed_plan.executive_summary
    ws_summary["A3"] = "Duration (weeks)"
    ws_summary["B3"] = detailed_plan.total_weeks
    ws_summary["A5"] = "Governance model"
    ws_summary["B5"] = detailed_plan.governance_model
    ws_summary["A7"] = "Success metrics"
    for i, metric in enumerate(detailed_plan.success_metrics, start=8):
        ws_summary[f"A{i}"] = f"Metric {i-7}"
        ws_summary[f"B{i}"] = metric
    ws_summary.column_dimensions["A"].width = 22
    ws_summary.column_dimensions["B"].width = 100
    ws_summary["B2"].alignment = Alignment(wrap_text=True)

    # Tasks sheet
    task_headers = ["Workstream", "Phase", "Task", "Start week", "End week", "Owner", "Support roles", "Effort hours", "Objective", "Deliverables", "Dependencies", "Notes"]
    for col, header in enumerate(task_headers, start=1):
        cell = ws_tasks.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.border = border
    for row, task in enumerate(detailed_plan.tasks, start=2):
        values = [
            task.workstream,
            task.phase_name,
            task.task_name,
            task.start_week,
            task.end_week,
            task.owner_role,
            ", ".join(task.support_roles),
            task.effort_hours,
            task.objective,
            "; ".join(task.deliverables),
            "; ".join(task.dependencies),
            task.notes,
        ]
        for col, value in enumerate(values, start=1):
            cell = ws_tasks.cell(row=row, column=col, value=value)
            cell.border = border
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    for idx, width in enumerate([18, 18, 28, 10, 10, 20, 24, 12, 32, 32, 26, 30], start=1):
        ws_tasks.column_dimensions[get_column_letter(idx)].width = width

    # Gantt
    ws_gantt["A1"] = "Task"
    ws_gantt["B1"] = "Owner"
    for week in range(1, detailed_plan.total_weeks + 1):
        ws_gantt.cell(row=1, column=week + 2, value=f"W{week}")
    for c in range(1, detailed_plan.total_weeks + 3):
        cell = ws_gantt.cell(row=1, column=c)
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.border = border

    for row, task in enumerate(detailed_plan.tasks, start=2):
        ws_gantt.cell(row=row, column=1, value=task.task_name)
        ws_gantt.cell(row=row, column=2, value=task.owner_role)
        ws_gantt.cell(row=row, column=1).border = border
        ws_gantt.cell(row=row, column=2).border = border
        for week in range(1, detailed_plan.total_weeks + 1):
            cell = ws_gantt.cell(row=row, column=week + 2)
            if task.start_week <= week <= task.end_week:
                cell.fill = gantt_fill
            else:
                cell.fill = soft_fill
            cell.border = border
    ws_gantt.freeze_panes = "C2"
    ws_gantt.column_dimensions["A"].width = 30
    ws_gantt.column_dimensions["B"].width = 20
    for col in range(3, detailed_plan.total_weeks + 3):
        ws_gantt.column_dimensions[get_column_letter(col)].width = 4

    # Staffing
    staff_headers = ["Role", "Members", "Hours per member", "Hourly rate €", "Total hours", "Total cost €"]
    for col, header in enumerate(staff_headers, start=1):
        cell = ws_staff.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.border = border
    row = 2
    for role, vals in staffing_plan.items():
        members = float(vals.get("members", 0))
        hours_pm = float(vals.get("hours_per_member", 0))
        rate = float(vals.get("hourly_rate_eur", 0))
        total_hours = members * hours_pm
        total_cost = total_hours * rate
        if total_hours <= 0:
            continue
        data = [role, members, hours_pm, rate, total_hours, total_cost]
        for col, value in enumerate(data, start=1):
            cell = ws_staff.cell(row=row, column=col, value=value)
            cell.border = border
        row += 1
    for idx, width in enumerate([24, 10, 16, 14, 12, 14], start=1):
        ws_staff.column_dimensions[get_column_letter(idx)].width = width

    for ws in [ws_summary, ws_tasks, ws_gantt, ws_staff]:
        for row in ws.iter_rows():
            for cell in row:
                if cell.row == 1:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
    wb.save(output_path)
    return output_path


def build_plan_docx(detailed_plan: DetailedProjectPlan, company_name: str, output_path: str) -> str:
    doc = Document()
    doc.add_heading(f"{company_name} — Detailed Project Plan", 0)
    doc.add_paragraph(detailed_plan.project_title)
    doc.add_paragraph(detailed_plan.executive_summary)

    doc.add_heading("Programme overview", level=1)
    doc.add_paragraph(f"Duration: {detailed_plan.total_weeks} weeks")
    doc.add_paragraph(f"Governance model: {detailed_plan.governance_model}")

    doc.add_heading("Phases", level=1)
    for phase in detailed_plan.phases:
        doc.add_heading(f"{phase.phase_name} (Weeks {phase.weeks_start}-{phase.weeks_end})", level=2)
        doc.add_paragraph(phase.objective)
        doc.add_paragraph(f"Team focus: {phase.team_focus}")
        for d in phase.deliverables:
            doc.add_paragraph(d, style="List Bullet")

    doc.add_heading("Task plan", level=1)
    for task in detailed_plan.tasks:
        doc.add_heading(task.task_name, level=2)
        doc.add_paragraph(f"Workstream: {task.workstream}")
        doc.add_paragraph(f"Phase: {task.phase_name}")
        doc.add_paragraph(f"Timing: Weeks {task.start_week}-{task.end_week}")
        doc.add_paragraph(f"Owner: {task.owner_role}")
        doc.add_paragraph(f"Support roles: {', '.join(task.support_roles)}")
        doc.add_paragraph(f"Effort hours: {task.effort_hours}")
        doc.add_paragraph(f"Objective: {task.objective}")
        doc.add_paragraph(f"Deliverables: {', '.join(task.deliverables)}")
        if task.dependencies:
            doc.add_paragraph(f"Dependencies: {', '.join(task.dependencies)}")
        if task.notes:
            doc.add_paragraph(f"Notes: {task.notes}")

    doc.add_heading("Risks", level=1)
    for risk in detailed_plan.risks:
        doc.add_paragraph(risk, style="List Bullet")

    doc.add_heading("Assumptions", level=1)
    for assumption in detailed_plan.assumptions:
        doc.add_paragraph(assumption, style="List Bullet")

    doc.add_heading("Success metrics", level=1)
    for metric in detailed_plan.success_metrics:
        doc.add_paragraph(metric, style="List Bullet")

    doc.save(output_path)
    return output_path


# =============================================================================
# Committee simulation
# =============================================================================

COMMITTEE_PERSONAS = {
    "leadership": {
        "name": "Alexandra Meier",
        "title": "Chief Digital Officer",
        "avatar": "👩‍💼",
        "focus": "ROI, strategic alignment, budget, board-level risk, and transformation credibility.",
        "style": "Decisive, commercial, and quick to challenge vague benefits.",
        "colour": "#7C3AED",
    },
    "business": {
        "name": "Michael Hoffmann",
        "title": "Head of Operations",
        "avatar": "👨‍💼",
        "focus": "Operational impact, adoption, delivery burden, and handover practicality.",
        "style": "Pragmatic, grounded, and suspicious of elegant but unworkable plans.",
        "colour": "#0F766E",
    },
    "technical": {
        "name": "Dr. Sabine Fischer",
        "title": "Head of Data Science",
        "avatar": "👩‍🔬",
        "focus": "Methodology, data quality, model performance, validation, and scalability.",
        "style": "Rigorous, technical, and allergic to black-box hand-waving.",
        "colour": "#B45309",
    },
    "it": {
        "name": "Lars Wagner",
        "title": "Enterprise Architect",
        "avatar": "👨‍💻",
        "focus": "Security, integration, data contracts, cloud cost, and operational resilience.",
        "style": "Protective of the current estate and resistant to unmanaged technical debt.",
        "colour": "#2563EB",
    },
}


def build_persona_system_prompt(persona_key: str, company_name: str, project_title: str, project_description: str) -> str:
    p = COMMITTEE_PERSONAS[persona_key]
    return textwrap.dedent(f"""
        You are {p['name']}, {p['title']} at {company_name}.

        You are reviewing this consulting recommendation:
        Project: {project_title}
        Summary: {project_description}

        Focus areas:
        {p['focus']}

        Communication style:
        {p['style']}

        Instructions:
        - Stay in character as an executive
        - Ask at most two questions per turn
        - Keep answers under 140 words
        - Reward clear answers with realistic positive signals
        - Press hard when benefits or delivery logic are vague
    """).strip()


class PersonaMemory:
    def __init__(self, persona_key: str, system_prompt: str):
        self.persona_key = persona_key
        self.system_prompt = system_prompt
        self.history: List[dict] = []

    def add_user_message(self, content: str):
        self.history.append({"role": "user", "content": content})

    def add_assistant_message(self, content: str):
        self.history.append({"role": "assistant", "content": content})

    def to_langchain_messages(self) -> list:
        msgs = [SystemMessage(content=self.system_prompt)]
        for h in self.history:
            msgs.append(HumanMessage(content=h["content"]) if h["role"] == "user" else AIMessage(content=h["content"]))
        return msgs


def committee_respond(persona_key: str, memory: PersonaMemory, user_message: str, model: str = "gpt-4.1-mini") -> str:
    llm = get_llm(model=model, temperature=0.7)
    memory.add_user_message(user_message)
    response = llm.invoke(memory.to_langchain_messages())
    reply = response.content.strip()
    memory.add_assistant_message(reply)
    return reply


def generate_committee_debrief(all_memories: dict, company_name: str, project_title: str, model: str = "gpt-4.1-mini") -> str:
    llm = get_llm(model=model)
    conversation_summaries = []
    for pk, mem in all_memories.items():
        p = COMMITTEE_PERSONAS[pk]
        excerpt = "\n".join(f"[{h['role'].upper()}] {h['content'][:300]}" for h in mem.history[-6:])
        conversation_summaries.append(f"=== {p['name']} ({p['title']}) ===\n{excerpt}")
    full_log = "\n\n".join(conversation_summaries)
    prompt = textwrap.dedent(f"""
        Project pitched: {project_title}
        Client: {company_name}

        Review the simulated committee exchange below and provide:
        1. Overall impression
        2. Strongest moment
        3. Biggest gap
        4. Persona-specific feedback: one bullet per persona
        5. Top 3 recommendations for the next round

        Keep the output under 450 words and make it highly actionable.

        {full_log}
    """).strip()
    response = llm.invoke([SystemMessage(content="You are a senior consulting sales coach."), HumanMessage(content=prompt)])
    return response.content.strip()
