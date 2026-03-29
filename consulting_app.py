"""
consulting_app.py — premium consulting proposal builder with planning exports and voice-enabled committee simulation.
"""

import os
import tempfile
import wave
from datetime import datetime
from queue import Empty
from typing import Dict

import av
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st
from streamlit_webrtc import WebRtcMode, webrtc_streamer

from config import MODEL_LABEL_TO_ID, TURN_USERNAME, TURN_CREDENTIAL
from security import validate_all_inputs
from consulting_chains import (
    COMMITTEE_PERSONAS,
    CompanyContext,
    DEFAULT_ROLES,
    DetailedProjectPlan,
    PersonaMemory,
    build_default_staffing_plan,
    build_gantt_excel,
    build_persona_system_prompt,
    build_plan_docx,
    build_pptx_from_content,
    committee_respond,
    estimate_project_cost,
    generate_committee_debrief,
    generate_company_context,
    generate_detailed_project_plan,
    generate_pitch_deck_content,
    generate_use_cases,
    recommend_top_projects,
    research_client_ai_initiatives,
    staffing_summary_text,
    transcribe_audio_bytes,
)

st.set_page_config(
    page_title="Consulting Studio",
    page_icon="🧠",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
:root {
  --bg0: #f8fafc;
  --bg1: #eef2ff;
  --panel: rgba(255,255,255,0.82);
  --panel-strong: rgba(255,255,255,0.94);
  --text: #0f172a;
  --muted: #475569;
  --line: rgba(15,23,42,0.08);
  --primary: #2563eb;
  --secondary: #7c3aed;
  --success: #10b981;
  --shadow: 0 18px 38px rgba(15,23,42,0.08);
}
.stApp {
  background:
    radial-gradient(circle at 5% 5%, rgba(37,99,235,0.10), transparent 18%),
    radial-gradient(circle at 95% 8%, rgba(124,58,237,0.10), transparent 16%),
    linear-gradient(180deg, var(--bg0) 0%, #f1f5f9 100%);
}
.block-container {
  padding-top: 1.1rem;
  padding-bottom: 1.0rem;
  max-width: 1450px;
}
.hero, .glass, .metric {
  background: var(--panel);
  backdrop-filter: blur(14px);
  border: 1px solid var(--line);
  border-radius: 24px;
  box-shadow: var(--shadow);
}
.hero {
  padding: 1.4rem 1.5rem 1.4rem 1.5rem;
  margin-bottom: 1rem;
}
.glass {
  padding: 1rem 1rem 0.95rem 1rem;
  margin-bottom: 1rem;
}
.metric {
  padding: 0.95rem 1rem 0.9rem 1rem;
  min-height: 102px;
}
.eyebrow {
  color: var(--secondary);
  font-weight: 700;
  letter-spacing: .08em;
  text-transform: uppercase;
  font-size: .73rem;
}
.hero-title {
  color: var(--text);
  font-size: 2.15rem;
  line-height: 1.02;
  font-weight: 800;
  margin: .1rem 0 .55rem 0;
}
.hero-sub {
  color: var(--muted);
  font-size: 1rem;
  max-width: 980px;
}
.chip {
  display:inline-block;
  padding: .32rem .65rem;
  border-radius: 999px;
  background: #eff6ff;
  color: #1d4ed8;
  font-size: .82rem;
  margin-right: .38rem;
  margin-top: .4rem;
}
.metric-label {
  color: var(--muted);
  text-transform: uppercase;
  letter-spacing: .05em;
  font-size: .77rem;
}
.metric-value {
  color: var(--text);
  font-size: 1.7rem;
  font-weight: 800;
  line-height: 1.1;
  margin-top: .28rem;
}
.metric-sub {
  color: var(--muted);
  font-size: .85rem;
  margin-top: .2rem;
}
.section-title {
  color: var(--text);
  font-size: 1.08rem;
  font-weight: 800;
  margin-bottom: .18rem;
}
.section-sub {
  color: var(--muted);
  font-size: .92rem;
  margin-bottom: .7rem;
}
.persona-card {
  background: var(--panel-strong);
  border: 1px solid var(--line);
  border-radius: 18px;
  padding: .95rem .85rem;
  text-align: center;
  box-shadow: var(--shadow);
}
.small-note { color: var(--muted); font-size: .87rem; }
div[data-testid="stDataFrame"], .stPlotlyChart {
  border-radius: 18px;
  overflow: hidden;
}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


def glass_start(title: str, subtitle: str = ""):
    st.markdown(f'<div class="glass"><div class="section-title">{title}</div><div class="section-sub">{subtitle}</div>', unsafe_allow_html=True)

def glass_end():
    st.markdown('</div>', unsafe_allow_html=True)

def metric(label: str, value: str, sub: str = ""):
    st.markdown(
        f'<div class="metric"><div class="metric-label">{label}</div><div class="metric-value">{value}</div><div class="metric-sub">{sub}</div></div>',
        unsafe_allow_html=True,
    )

def hero():
    st.markdown(
        """
        <div class="hero">
          <div class="eyebrow">Proposal design studio</div>
          <div class="hero-title">Consulting Studio</div>
          <div class="hero-sub">
            Research the client, benchmark competitors, shape a recommendation, build a detailed implementation plan,
            export a Gantt chart in Excel, generate a visual deck, and rehearse the committee meeting with voice input.
          </div>
          <div style="margin-top:.4rem;">
            <span class="chip">Modern dashboard UI</span>
            <span class="chip">Competitor benchmarking</span>
            <span class="chip">Detailed project planning</span>
            <span class="chip">Excel Gantt export</span>
            <span class="chip">Visual deck generation</span>
            <span class="chip">WebRTC microphone mode</span>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def init_state():
    defaults = {
        "research_results": [],
        "company_context": None,
        "use_cases": [],
        "recommendations": [],
        "selected_use_case": None,
        "selected_project_title": None,
        "staffing_plans": {},
        "selected_plan": None,
        "selected_cost": None,
        "deck_content": None,
        "pptx_bytes": None,
        "committee_memories": {},
        "committee_active": False,
        "committee_turn": 0,
        "committee_history": [],
        "debrief": None,
        "committee_response_draft": "",
        "committee_response_pending": None,
        "voice_transcript": "",
        "company_name": "",
        "sector": "",
        "last_audio_note": "",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def set_committee_response_pending(value: str):
    st.session_state.committee_response_pending = value


def sync_committee_response_draft():
    pending = st.session_state.get("committee_response_pending")
    if pending is not None:
        st.session_state.committee_response_draft = pending
        st.session_state.committee_response_pending = None


def get_rtc_configuration():
    ice_servers = [{"urls": ["stun:stun.l.google.com:19302"]}]
    if TURN_USERNAME and TURN_CREDENTIAL:
        ice_servers.append({
            "urls": ["turn:openrelay.metered.ca:80", "turn:openrelay.metered.ca:443", "turn:openrelay.metered.ca:443?transport=tcp"],
            "username": TURN_USERNAME,
            "credential": TURN_CREDENTIAL,
        })
    return {"iceServers": ice_servers}


def audio_frames_to_wav_bytes(frames) -> bytes:
    if not frames:
        return b""
    sample_rate = frames[0].sample_rate or 48000
    chunks = []
    channels = 1
    for frame in frames:
        arr = frame.to_ndarray()
        if arr.ndim == 1:
            channels = 1
            chunks.append(arr.astype(np.int16))
        else:
            channels = arr.shape[0]
            chunks.append(arr.astype(np.int16))
    if not chunks:
        return b""
    if channels == 1:
        pcm = np.concatenate(chunks, axis=-1).astype(np.int16).tobytes()
    else:
        merged = np.concatenate(chunks, axis=1).T.astype(np.int16)
        pcm = merged.tobytes()
    import io as _io
    buffer = _io.BytesIO()
    with wave.open(buffer, "wb") as wav_file:
        wav_file.setnchannels(channels)
        wav_file.setsampwidth(2)
        wav_file.setframerate(sample_rate)
        wav_file.writeframes(pcm)
    return buffer.getvalue()


def get_audio_from_ctx(ctx):
    if ctx is None or ctx.audio_receiver is None:
        return b""
    frames = []
    try:
        while True:
            more = ctx.audio_receiver.get_frames(timeout=0.2)
            if not more:
                break
            frames.extend(more)
    except Empty:
        pass
    except Exception:
        pass
    return audio_frames_to_wav_bytes(frames)


def staffing_dataframe(staffing_plan: Dict[str, dict]) -> pd.DataFrame:
    rows = []
    for role, vals in staffing_plan.items():
        members = float(vals.get("members", 0))
        hours = float(vals.get("hours_per_member", 0))
        rate = float(vals.get("hourly_rate_eur", 0))
        total_hours = members * hours
        total_cost = total_hours * rate
        if total_hours <= 0:
            continue
        rows.append({
            "Role": role,
            "Members": members,
            "Hours / member": hours,
            "Rate €/h": rate,
            "Total hours": total_hours,
            "Total cost €": total_cost,
        })
    return pd.DataFrame(rows)


def tasks_dataframe(plan: DetailedProjectPlan) -> pd.DataFrame:
    rows = []
    for t in plan.tasks:
        rows.append({
            "Workstream": t.workstream,
            "Phase": t.phase_name,
            "Task": t.task_name,
            "Start week": t.start_week,
            "End week": t.end_week,
            "Owner": t.owner_role,
            "Support roles": ", ".join(t.support_roles),
            "Effort hours": t.effort_hours,
            "Objective": t.objective,
            "Deliverables": "; ".join(t.deliverables),
            "Dependencies": "; ".join(t.dependencies),
        })
    return pd.DataFrame(rows)


def gantt_figure(plan: DetailedProjectPlan):
    df = pd.DataFrame([{
        "Task": t.task_name,
        "Workstream": t.workstream,
        "Owner": t.owner_role,
        "Start": t.start_week,
        "Finish": t.end_week + 1,
    } for t in plan.tasks])
    if df.empty:
        return None
    fig = px.timeline(
        df,
        x_start="Start",
        x_end="Finish",
        y="Task",
        color="Workstream",
        hover_data=["Owner"],
    )
    fig.update_yaxes(autorange="reversed")
    fig.update_layout(
        height=max(420, 24 * len(df)),
        margin=dict(l=20, r=20, t=40, b=20),
        legend_title_text="Workstream",
        xaxis_title="Week",
        yaxis_title="",
    )
    return fig


init_state()
hero()

with st.sidebar:
    st.title("Control room")
    st.caption("Commercial, model, and delivery settings")

    consultant_firm = st.text_input("Consulting firm name", value="Your Consulting Firm")
    model_label = st.selectbox("LLM model", list(MODEL_LABEL_TO_ID.keys()), index=1)
    selected_model = MODEL_LABEL_TO_ID[model_label]

    st.divider()
    overhead_pct = st.slider("Overhead / margin %", min_value=10, max_value=50, value=25, step=5)
    overhead_factor = 1 + overhead_pct / 100

    st.caption("Staffing rates are edited after a project is selected, because each project has a different team template.")

tab1, tab2, tab3, tab4 = st.tabs([
    "🔎 Client & Benchmark",
    "📅 Plan & Staffing",
    "📊 Visual Deck",
    "🎤 Committee Simulation",
])

with tab1:
    glass_start("Client research and opportunity design", "Create a consultant-style problem framing and shortlist the best projects.")
    c1, c2, c3 = st.columns([1.3, 1.1, 0.8])
    with c1:
        company_name = st.text_input("Client company name", value=st.session_state.company_name, placeholder="e.g. Siemens, E.ON, BMW")
    with c2:
        sector = st.selectbox("Sector", [
            "Automotive",
            "Energy & Utilities",
            "Financial Services / Banking",
            "Manufacturing & Industrial",
            "Retail & E-Commerce",
            "Healthcare & Life Sciences",
            "Telecommunications",
            "Logistics & Transport",
            "Public Sector",
            "Other",
        ], index=0 if not st.session_state.sector else [
            "Automotive","Energy & Utilities","Financial Services / Banking","Manufacturing & Industrial","Retail & E-Commerce","Healthcare & Life Sciences","Telecommunications","Logistics & Transport","Public Sector","Other"
        ].index(st.session_state.sector))
    with c3:
        n_ideas = st.slider("Use cases", min_value=5, max_value=12, value=8)

    if st.button("Research company and generate recommendations", type="primary", use_container_width=True):
        sec = validate_all_inputs(user_input=company_name)
        if not company_name.strip():
            st.warning("Enter a company name first.")
        elif not sec.is_safe:
            st.error(sec.message)
        else:
            st.session_state.company_name = company_name.strip()
            st.session_state.sector = sector
            with st.status("Building client story...", expanded=True) as status:
                st.write("1. Researching the company and peer landscape...")
                research_results = research_client_ai_initiatives(company_name.strip(), sector)
                st.session_state.research_results = research_results

                st.write("2. Synthesising a company snapshot...")
                company_context = generate_company_context(company_name.strip(), sector, research_results, model=selected_model)
                st.session_state.company_context = company_context

                st.write("3. Generating opportunity ideas with competitor examples...")
                use_cases = generate_use_cases(
                    company_name=company_name.strip(),
                    sector=sector,
                    research_snippets=[r.get("content", "") for r in research_results],
                    company_context=company_context,
                    model=selected_model,
                    n_ideas=n_ideas,
                )
                st.session_state.use_cases = use_cases

                st.write("4. Ranking the strongest projects...")
                st.session_state.recommendations = recommend_top_projects(use_cases, company_name.strip(), model=selected_model)
                st.session_state.staffing_plans = {uc.title: build_default_staffing_plan(uc) for uc in use_cases}
                status.update(label="Client story ready", state="complete")
    glass_end()

    ctx: CompanyContext | None = st.session_state.company_context
    if ctx:
        m1, m2, m3 = st.columns(3)
        with m1:
            metric("Competitors tracked", str(len(ctx.key_competitors)), ", ".join(ctx.key_competitors[:3]))
        with m2:
            metric("Strategic priorities", str(len(ctx.strategic_priorities)), "Benchmark-driven shortlist")
        with m3:
            metric("Benchmark highlights", str(len(ctx.benchmark_highlights)), "Peer position synthesized")

        left, right = st.columns([1.1, 0.9])
        with left:
            glass_start("Client snapshot", "A concise summary to anchor the proposal.")
            st.markdown(f"**Company summary**  \n{ctx.company_summary}")
            st.markdown(f"**Likely current data landscape**  \n{ctx.current_data_landscape}")
            st.markdown(f"**Competitive position**  \n{ctx.competitive_position}")
            glass_end()
        with right:
            glass_start("Priorities and benchmark observations", "This helps justify why the recommended project matters now.")
            st.markdown("**Strategic priorities**")
            for item in ctx.strategic_priorities:
                st.markdown(f"- {item}")
            st.markdown("**Benchmark highlights**")
            for item in ctx.benchmark_highlights:
                st.markdown(f"- {item}")
            glass_end()

    if st.session_state.use_cases:
        rows = []
        for uc in st.session_state.use_cases:
            staffing = st.session_state.staffing_plans.get(uc.title, build_default_staffing_plan(uc))
            cost = estimate_project_cost(staffing, overhead_factor=overhead_factor)
            rows.append({
                "Title": uc.title,
                "Category": uc.category,
                "Weeks": uc.duration_weeks_estimate,
                "Quality": uc.marginal_impact_quality,
                "Cost": uc.marginal_impact_cost,
                "Value": uc.marginal_impact_value,
                "ST edge": uc.short_term_advantage,
                "LT edge": uc.long_term_advantage,
                "Readiness": uc.data_readiness_required,
                "Est. cost €K": round(cost["total_cost_eur"] / 1000, 0),
            })
        glass_start("Opportunity matrix", "Compare the generated ideas and select the one to take into planning.")
        st.dataframe(pd.DataFrame(rows), use_container_width=True, height=320)
        glass_end()

        glass_start("Top recommendations", "Each recommendation is positioned against a different client objective.")
        for rec in st.session_state.recommendations:
            with st.container(border=True):
                st.markdown(f"**#{rec.rank} — {rec.goal_fit}: {rec.use_case_title}**")
                st.caption(rec.one_liner)
                st.info(f"Next step: {rec.next_step}")
        glass_end()

        selected_title = st.selectbox("Select a project to develop further", [u.title for u in st.session_state.use_cases], key="selected_title_box")
        selected_uc = next(u for u in st.session_state.use_cases if u.title == selected_title)

        with st.expander("View project details and competitor examples", expanded=True):
            st.markdown(f"**Description**  \n{selected_uc.description}")
            st.markdown(f"**Why relevant**  \n{selected_uc.why_relevant}")
            st.markdown(f"**ROI rationale**  \n{selected_uc.roi_rationale}")
            st.markdown(f"**Cost rationale**  \n{selected_uc.cost_rationale}")
            st.markdown(f"**Feasibility rationale**  \n{selected_uc.feasibility_rationale}")
            st.markdown(f"**Competitive advantage rationale**  \n{selected_uc.competitive_advantage_rationale}")
            st.markdown("**Competitor / peer project examples**")
            for item in selected_uc.competitor_examples:
                st.markdown(f"- {item}")

        if st.button("Confirm project selection", type="primary"):
            st.session_state.selected_use_case = selected_uc
            st.session_state.selected_project_title = selected_uc.title
            st.session_state.selected_cost = estimate_project_cost(
                st.session_state.staffing_plans.get(selected_uc.title, build_default_staffing_plan(selected_uc)),
                overhead_factor=overhead_factor,
            )
            st.success(f"{selected_uc.title} selected. Move to Plan & Staffing.")

with tab2:
    if not st.session_state.selected_use_case:
        st.info("Select a project in Tab 1 first.")
    else:
        uc = st.session_state.selected_use_case
        if uc.title not in st.session_state.staffing_plans:
            st.session_state.staffing_plans[uc.title] = build_default_staffing_plan(uc)
        staffing_plan = st.session_state.staffing_plans[uc.title]

        glass_start("Custom team design", "Choose how many team members you want per role, how many hours each person contributes, and the pay rate.")
        cols = st.columns(3)
        role_names = list(DEFAULT_ROLES.keys())
        for idx, role in enumerate(role_names):
            with cols[idx % 3]:
                vals = staffing_plan.get(role, {"members": 0, "hours_per_member": 0, "hourly_rate_eur": DEFAULT_ROLES[role]})
                members = st.number_input(f"{role} — members", min_value=0, max_value=12, value=int(vals.get("members", 0)), step=1, key=f"{uc.title}_{role}_members")
                hours_pm = st.number_input(f"{role} — hours / member", min_value=0, max_value=4000, value=int(vals.get("hours_per_member", 0)), step=20, key=f"{uc.title}_{role}_hours")
                rate = st.number_input(f"{role} — rate €/h", min_value=50, max_value=500, value=int(vals.get("hourly_rate_eur", DEFAULT_ROLES[role])), step=5, key=f"{uc.title}_{role}_rate")
                staffing_plan[role] = {"members": int(members), "hours_per_member": int(hours_pm), "hourly_rate_eur": int(rate)}
        st.session_state.staffing_plans[uc.title] = staffing_plan
        glass_end()

        cost = estimate_project_cost(staffing_plan, overhead_factor=overhead_factor)
        st.session_state.selected_cost = cost

        m1, m2, m3 = st.columns(3)
        with m1:
            metric("Total hours", f"{cost['total_hours']:,.0f}", "Across the consulting team")
        with m2:
            metric("Raw staffing cost", f"€{cost['raw_cost_eur']:,.0f}", "Before overhead and margin")
        with m3:
            metric("Total project fee", f"€{cost['total_cost_eur']:,.0f}", f"Including {int((overhead_factor-1)*100)}% overhead")

        s_df = staffing_dataframe(staffing_plan)
        if not s_df.empty:
            glass_start("Staffing model", "This is the delivery footprint that feeds the cost model and the detailed plan.")
            st.dataframe(s_df, use_container_width=True, height=330)
            glass_end()

        if st.button("Generate very detailed project plan", type="primary", use_container_width=True):
            with st.status("Building the implementation plan...", expanded=True) as status:
                status.write("Creating phase structure, workstreams, and task-level Gantt logic...")
                plan = generate_detailed_project_plan(
                    use_case=uc,
                    company_name=st.session_state.company_name,
                    sector=st.session_state.sector,
                    company_context=st.session_state.company_context,
                    staffing_plan=staffing_plan,
                    model=selected_model,
                )
                st.session_state.selected_plan = plan
                status.update(label="Detailed project plan ready", state="complete")

        plan: DetailedProjectPlan | None = st.session_state.selected_plan
        if plan:
            glass_start("Detailed project plan", "A task-level implementation plan that can be exported as both Excel and Word.")
            st.markdown(f"**Executive summary**  \n{plan.executive_summary}")
            st.markdown(f"**Governance model**  \n{plan.governance_model}")
            st.markdown("**Workstreams**")
            for w in plan.workstreams:
                st.markdown(f"- {w}")
            st.markdown("**Major risks**")
            for r in plan.risks:
                st.markdown(f"- {r}")
            glass_end()

            tdf = tasks_dataframe(plan)
            st.dataframe(tdf, use_container_width=True, height=360)

            fig = gantt_figure(plan)
            if fig is not None:
                glass_start("Gantt preview", "This is the project schedule that will be exported to Excel.")
                st.plotly_chart(fig, use_container_width=True)
                glass_end()

            export_col1, export_col2 = st.columns(2)
            with export_col1:
                if st.button("Prepare Excel Gantt export", use_container_width=True):
                    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
                        xlsx_path = tmp.name
                    build_gantt_excel(plan, staffing_plan, xlsx_path)
                    with open(xlsx_path, "rb") as f:
                        st.download_button(
                            "Download Gantt workbook (.xlsx)",
                            data=f.read(),
                            file_name=f"{st.session_state.company_name.replace(' ', '_')}_{uc.title[:30].replace(' ', '_')}_gantt.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )
            with export_col2:
                if st.button("Prepare detailed plan export", use_container_width=True):
                    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
                        docx_path = tmp.name
                    build_plan_docx(plan, st.session_state.company_name, docx_path)
                    with open(docx_path, "rb") as f:
                        st.download_button(
                            "Download detailed plan (.docx)",
                            data=f.read(),
                            file_name=f"{st.session_state.company_name.replace(' ', '_')}_{uc.title[:30].replace(' ', '_')}_plan.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True,
                        )

with tab3:
    if not st.session_state.selected_use_case or not st.session_state.selected_plan:
        st.info("Select a project in Tab 1 and generate the detailed plan in Tab 2 first.")
    else:
        uc = st.session_state.selected_use_case
        plan = st.session_state.selected_plan

        glass_start("Visual proposal deck", "Generate a more detailed and more visual proposal deck tailored to the client context and the selected project.")
        extra_context = st.text_area(
            "Optional additional deck context",
            height=110,
            placeholder="Add any constraints, sponsor preferences, budget context, or client-specific language you want reflected in the deck.",
        )
        if st.button("Generate visual deck", type="primary", use_container_width=True):
            with st.status("Generating deck content...", expanded=True) as status:
                status.write("1. Writing slide content...")
                deck_content = generate_pitch_deck_content(
                    use_case=uc,
                    company_name=st.session_state.company_name,
                    sector=st.session_state.sector,
                    company_context=st.session_state.company_context,
                    detailed_plan=plan,
                    cost_estimate=st.session_state.selected_cost,
                    consultant_firm=consultant_firm,
                    extra_context=extra_context,
                    model=selected_model,
                )
                st.session_state.deck_content = deck_content

                status.write("2. Rendering PowerPoint...")
                with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as tmp:
                    pptx_path = tmp.name
                build_pptx_from_content(
                    deck_content=deck_content,
                    company_name=st.session_state.company_name,
                    output_path=pptx_path,
                    consultant_firm=consultant_firm,
                )
                with open(pptx_path, "rb") as f:
                    st.session_state.pptx_bytes = f.read()
                status.update(label="Deck ready", state="complete")
        glass_end()

        if st.session_state.pptx_bytes:
            st.download_button(
                "Download PowerPoint deck (.pptx)",
                data=st.session_state.pptx_bytes,
                file_name=f"{st.session_state.company_name.replace(' ', '_')}_{uc.title[:30].replace(' ', '_')}_deck.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                use_container_width=True,
            )

        if st.session_state.deck_content:
            glass_start("Slide preview", "The deck now explicitly includes a client summary, data landscape fit, competitor position, and a stronger business case.")
            for slide in st.session_state.deck_content.get("slides", []):
                with st.container(border=True):
                    st.markdown(f"**Slide {slide.get('slide_number', '?')} — {slide.get('title', '')}**  \n*{slide.get('slide_type', '')}*")
                    if slide.get("body"):
                        st.caption(slide["body"])
                    if slide.get("bullets"):
                        for item in slide["bullets"]:
                            st.markdown(f"- {item}")
                    if slide.get("competitor_points"):
                        st.markdown("Competitor position points:")
                        for item in slide["competitor_points"]:
                            st.markdown(f"- {item}")
                    if slide.get("reasons"):
                        st.markdown("Business-case reasons:")
                        for item in slide["reasons"]:
                            st.markdown(f"- {item}")
                    if slide.get("visual_steps"):
                        st.markdown("Visual steps:")
                        for item in slide["visual_steps"]:
                            st.markdown(f"- {item}")
            glass_end()

with tab4:
    if not st.session_state.selected_use_case:
        st.info("Select a project in Tab 1 first.")
    else:
        uc = st.session_state.selected_use_case
        company = st.session_state.company_name

        pcols = st.columns(4)
        for i, (pk, p) in enumerate(COMMITTEE_PERSONAS.items()):
            with pcols[i]:
                st.markdown(
                    f"""
                    <div class="persona-card">
                      <div style="font-size:1.9rem;">{p['avatar']}</div>
                      <div style="font-weight:800;color:{p['colour']};margin-top:.18rem;">{p['name']}</div>
                      <div class="small-note">{p['title']}</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        glass_start("Committee simulation", "Use the same WebRTC-style recording approach as the interview app: start the microphone, speak, transcribe the buffered recording, then send the draft to the committee.")
        start_col, info_col = st.columns([0.3, 0.7])
        with info_col:
            st.caption("Recommended flow: start microphone, speak, click transcribe buffered recording, review the draft, then send it to the committee.")
        with start_col:
            if not st.session_state.committee_active:
                if st.button("Start simulation", type="primary", use_container_width=True):
                    memories = {}
                    for pk in COMMITTEE_PERSONAS:
                        prompt = build_persona_system_prompt(pk, company, uc.title, uc.description)
                        memories[pk] = PersonaMemory(pk, prompt)
                    st.session_state.committee_memories = memories
                    st.session_state.committee_active = True
                    st.session_state.committee_turn = 0
                    st.session_state.committee_history = []
                    st.session_state.debrief = None
                    set_committee_response_pending("")
                    st.rerun()
            else:
                if st.button("End simulation", use_container_width=True):
                    st.session_state.committee_active = False
        glass_end()

        if st.session_state.committee_active:
            for msg in st.session_state.committee_history:
                if msg["role"] == "consultant":
                    with st.chat_message("user"):
                        st.markdown(msg["content"])
                else:
                    p = COMMITTEE_PERSONAS[msg["persona"]]
                    with st.chat_message("assistant", avatar=p["avatar"]):
                        st.markdown(f"**{p['name']}** · {p['title']}")
                        st.markdown(msg["content"])

            rtc_ctx = webrtc_streamer(
                key="committee-voice",
                mode=WebRtcMode.SENDONLY,
                rtc_configuration=get_rtc_configuration(),
                media_stream_constraints={"video": False, "audio": True},
                async_processing=True,
            )

            sync_committee_response_draft()
            st.text_area(
                "Your response draft",
                key="committee_response_draft",
                height=180,
                placeholder="Introduce the recommendation or respond to the committee's questions.",
            )

            v1, v2, v3 = st.columns([0.34, 0.22, 0.44])
            with v1:
                if st.button("Transcribe buffered recording", use_container_width=True):
                    audio_bytes = get_audio_from_ctx(rtc_ctx)
                    if not audio_bytes:
                        st.warning("No buffered audio found. Start the microphone and speak first.")
                    else:
                        with st.spinner("Transcribing audio..."):
                            transcript = transcribe_audio_bytes(audio_bytes)
                        existing = st.session_state.get("committee_response_draft", "").strip()
                        new_text = (existing + "\n" + transcript).strip() if existing else transcript
                        set_committee_response_pending(new_text)
                        st.session_state.voice_transcript = transcript
                        st.rerun()
            with v2:
                if st.button("Clear draft", use_container_width=True):
                    set_committee_response_pending("")
                    st.session_state.voice_transcript = ""
                    st.rerun()
            with v3:
                if st.button("Send response to committee", type="primary", use_container_width=True):
                    consultant_input = st.session_state.get("committee_response_draft", "").strip()
                    sec = validate_all_inputs(user_input=consultant_input)
                    if not consultant_input:
                        st.warning("Write or transcribe a response first.")
                    elif not sec.is_safe:
                        st.error(sec.message)
                    else:
                        st.session_state.committee_history.append({"role": "consultant", "content": consultant_input, "persona": None})
                        memories = st.session_state.committee_memories
                        with st.spinner("Committee members are responding..."):
                            for pk in COMMITTEE_PERSONAS.keys():
                                reply = committee_respond(pk, memories[pk], consultant_input, model=selected_model)
                                st.session_state.committee_history.append({"role": "committee", "content": reply, "persona": pk})
                        st.session_state.committee_turn += 1
                        set_committee_response_pending("")
                        st.rerun()

        if not st.session_state.committee_active and st.session_state.committee_memories:
            if not st.session_state.debrief:
                if st.button("Generate coaching debrief", type="primary", use_container_width=True):
                    st.session_state.debrief = generate_committee_debrief(
                        st.session_state.committee_memories,
                        company,
                        uc.title,
                        model=selected_model,
                    )
                    st.rerun()
            if st.session_state.debrief:
                glass_start("Coaching debrief", "Actionable feedback from the committee simulation.")
                st.markdown(st.session_state.debrief)
                glass_end()
                if st.button("Reset committee session", use_container_width=True):
                    st.session_state.committee_memories = {}
                    st.session_state.committee_active = False
                    st.session_state.committee_turn = 0
                    st.session_state.committee_history = []
                    st.session_state.debrief = None
                    set_committee_response_pending("")
                    st.rerun()
