import streamlit as st
import io
from builder import build_workbook

# ── PAGE CONFIG ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Equip Auditor",
    page_icon="🔧",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ── CUSTOM CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
  @import url('https://fonts.googleapis.com/css2?family=DM+Mono:wght@400;500&family=DM+Sans:wght@400;600;700;800&display=swap');

  html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
    background-color: #0d0d0d;
    color: #e8e8e8;
  }
  .stApp { background-color: #0d0d0d; }

  /* Header */
  .app-header {
    border-bottom: 1px solid #1e1e1e;
    padding: 24px 0 18px;
    margin-bottom: 32px;
  }
  .app-header .company {
    font-family: 'DM Mono', monospace;
    font-size: 10px;
    letter-spacing: 3px;
    color: #444;
    text-transform: uppercase;
    margin-bottom: 4px;
  }
  .app-header .title {
    font-size: 26px;
    font-weight: 800;
    color: #ffffff;
    letter-spacing: -0.5px;
    margin-bottom: 2px;
  }
  .app-header .subtitle {
    font-family: 'DM Mono', monospace;
    font-size: 11px;
    color: #444;
  }

  /* Job card */
  .job-card {
    background: #111;
    border: 1px solid #252525;
    border-radius: 14px;
    padding: 22px 20px;
    margin-bottom: 16px;
    transition: border-color 0.2s;
  }
  .job-card.ready { border-color: rgba(76,175,80,0.35); }
  .job-badge {
    font-family: 'DM Mono', monospace;
    font-size: 10px;
    font-weight: 700;
    padding: 3px 10px;
    border-radius: 4px;
    color: #fff;
    letter-spacing: 1px;
    display: inline-block;
    margin-bottom: 14px;
  }

  /* Legend */
  .legend {
    display: flex;
    gap: 16px;
    flex-wrap: wrap;
    background: #0f0f0f;
    border: 1px solid #1a1a1a;
    border-radius: 10px;
    padding: 12px 16px;
    margin: 20px 0;
  }
  .legend-item {
    display: flex;
    align-items: center;
    gap: 6px;
    font-family: 'DM Mono', monospace;
    font-size: 11px;
    color: #666;
  }
  .swatch {
    width: 13px;
    height: 13px;
    border-radius: 3px;
    border: 1px solid rgba(255,255,255,0.08);
    display: inline-block;
  }

  /* Result box */
  .result-box {
    background: rgba(76,175,80,0.06);
    border: 1px solid rgba(76,175,80,0.2);
    border-radius: 11px;
    padding: 20px 24px;
    margin-top: 20px;
  }
  .result-title { font-size: 15px; font-weight: 700; color: #81C784; margin-bottom: 6px; }
  .result-stat {
    font-family: 'DM Mono', monospace;
    font-size: 11px;
    color: #555;
    margin: 2px 0;
  }
  .result-stat span { color: #aaa; }

  /* Input label override */
  label[data-testid="stWidgetLabel"] {
    font-family: 'DM Mono', monospace !important;
    font-size: 10px !important;
    letter-spacing: 2px !important;
    text-transform: uppercase !important;
    color: #555 !important;
  }

  /* Input field */
  input[type="text"] {
    background: #0d0d0d !important;
    border: 2px solid #2a2a2a !important;
    border-radius: 9px !important;
    color: #fff !important;
    font-family: 'DM Mono', monospace !important;
    font-size: 22px !important;
    font-weight: 700 !important;
    letter-spacing: 2px !important;
  }

  /* File uploader */
  [data-testid="stFileUploader"] {
    background: rgba(255,255,255,0.02) !important;
    border: 2px dashed #3a3a3a !important;
    border-radius: 10px !important;
  }

  /* Button */
  .stButton > button {
    background: linear-gradient(135deg, #1F4E79, #2E5FA3) !important;
    color: #fff !important;
    border: none !important;
    border-radius: 11px !important;
    font-family: 'DM Sans', sans-serif !important;
    font-size: 15px !important;
    font-weight: 700 !important;
    padding: 14px 32px !important;
    width: 100% !important;
    letter-spacing: 0.5px !important;
    transition: opacity 0.2s !important;
  }
  .stButton > button:hover { opacity: 0.9 !important; }
  .stButton > button:disabled {
    background: #141414 !important;
    color: #333 !important;
    border: 1px solid #222 !important;
  }

  /* Download button */
  .stDownloadButton > button {
    background: #1F4E79 !important;
    color: #fff !important;
    border: none !important;
    border-radius: 8px !important;
    font-weight: 700 !important;
    width: 100% !important;
    margin-top: 12px !important;
  }

  /* Footer */
  .footer {
    border-top: 1px solid #151515;
    margin-top: 40px;
    padding-top: 16px;
    font-family: 'DM Mono', monospace;
    font-size: 10px;
    color: #2a2a2a;
    line-height: 1.9;
  }

  /* Hide Streamlit chrome */
  #MainMenu, footer, header { visibility: hidden; }
  .block-container { padding-top: 2rem; padding-bottom: 2rem; }
</style>
""", unsafe_allow_html=True)

# ── HEADER ────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="app-header">
  <div class="company">Underground Construction</div>
  <div class="title">Equip Auditor</div>
  <div class="subtitle">Ecosys vs HCSS · Version 6 Workbook</div>
</div>
""", unsafe_allow_html=True)

# ── SESSION STATE ─────────────────────────────────────────────────────────────
if "jobs" not in st.session_state:
    st.session_state.jobs = [{"id": 0}]
if "next_id" not in st.session_state:
    st.session_state.next_id = 1

BADGE_COLORS = ["#2E5FA3","#538135","#A34A2E","#7B3FA0","#B8520A","#1A6B5A"]

# ── JOB CARDS ─────────────────────────────────────────────────────────────────
job_inputs = []

for i, job_meta in enumerate(st.session_state.jobs):
    jid   = job_meta["id"]
    color = BADGE_COLORS[i % len(BADGE_COLORS)]

    st.markdown(f"""
    <div class="job-badge" style="background:{color};">JOB {i+1}</div>
    """, unsafe_allow_html=True)

    col_num, col_remove = st.columns([4, 1])

    with col_num:
        job_num = st.text_input(
            "Input Job Number",
            key=f"jobnum_{jid}",
            placeholder="e.g. 40076",
        )

    with col_remove:
        if len(st.session_state.jobs) > 1:
            st.markdown("<div style='padding-top:28px'></div>", unsafe_allow_html=True)
            if st.button("✕ Remove", key=f"remove_{jid}", use_container_width=True):
                st.session_state.jobs = [j for j in st.session_state.jobs if j["id"] != jid]
                st.rerun()

    col_eco, col_hcss = st.columns(2)
    with col_eco:
        eco_file = st.file_uploader(
            "Ecosys Export",
            type=["xlsx","xls","csv"],
            key=f"eco_{jid}",
            label_visibility="visible",
        )
    with col_hcss:
        hcss_file = st.file_uploader(
            "HCSS Export",
            type=["xlsx","xls","csv"],
            key=f"hcss_{jid}",
            label_visibility="visible",
        )

    job_inputs.append({
        "id": jid,
        "job_number": job_num.strip(),
        "ecosys_file": eco_file,
        "hcss_file": hcss_file,
    })

    st.markdown("<hr style='border:none;border-top:1px solid #1a1a1a;margin:20px 0'>", unsafe_allow_html=True)

# ── ADD JOB BUTTON ────────────────────────────────────────────────────────────
if st.button("＋  Add Another Job", use_container_width=False):
    st.session_state.jobs.append({"id": st.session_state.next_id})
    st.session_state.next_id += 1
    st.rerun()

# ── LEGEND ────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="legend">
  <div class="legend-item"><span class="swatch" style="background:#E2EFDA"></span> Match</div>
  <div class="legend-item"><span class="swatch" style="background:#FFCCCC"></span> Ecosys Higher</div>
  <div class="legend-item"><span class="swatch" style="background:#BDD7EE"></span> HCSS Higher</div>
  <div class="legend-item"><span class="swatch" style="background:#F2F2F2"></span> Ecosys Only</div>
  <div class="legend-item"><span class="swatch" style="background:#FFD966"></span> &gt;40 hrs combined</div>
</div>
""", unsafe_allow_html=True)

# ── VALIDATE ──────────────────────────────────────────────────────────────────
all_ready = all(
    j["job_number"] and j["ecosys_file"] and j["hcss_file"]
    for j in job_inputs
)

incomplete = [j for j in job_inputs if not j["job_number"] or not j["ecosys_file"] or not j["hcss_file"]]
if incomplete and any(j["job_number"] or j["ecosys_file"] or j["hcss_file"] for j in job_inputs):
    missing_parts = []
    for j in incomplete:
        parts = []
        if not j["job_number"]:   parts.append("job number")
        if not j["ecosys_file"]:  parts.append("Ecosys file")
        if not j["hcss_file"]:    parts.append("HCSS file")
        idx = job_inputs.index(j) + 1
        missing_parts.append(f"Job {idx} needs: {', '.join(parts)}")
    st.warning("  ·  ".join(missing_parts))

# ── GENERATE ──────────────────────────────────────────────────────────────────
n_jobs = len(job_inputs)
btn_label = (
    "Complete all jobs above to generate" if not all_ready
    else f"🔨  Generate Workbook — {n_jobs} Job{'s' if n_jobs > 1 else ''}"
)

if st.button(btn_label, disabled=not all_ready, use_container_width=True):
    with st.spinner("Parsing files and building workbook..."):
        try:
            jobs_payload = [
                {
                    "job_number":  j["job_number"],
                    "ecosys_file": j["ecosys_file"],
                    "hcss_file":   j["hcss_file"],
                }
                for j in job_inputs
            ]
            buf, stats = build_workbook(jobs_payload)

            fname = f"Cost_Comparison_{'_'.join(stats['jobs'])}.xlsx"

            st.markdown(f"""
            <div class="result-box">
              <div class="result-title">✅ Workbook Ready</div>
              <div class="result-stat">Jobs: <span>{' + '.join(stats['jobs'])}</span></div>
              <div class="result-stat">Date range: <span>{stats['date_range']}</span></div>
              <div class="result-stat">Weekly tabs: <span>{stats['weeks']}</span></div>
              <div class="result-stat">Discrepancy rows: <span>{stats['discrepancies']}</span></div>
              <div class="result-stat">Equipment codes (combined): <span>{stats['combined_rows']}</span></div>
            </div>
            """, unsafe_allow_html=True)

            st.download_button(
                label="⬇  Download Excel",
                data=buf,
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        except Exception as e:
            st.error(f"Error generating workbook: {e}")
            st.exception(e)

# ── FOOTER ────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="footer">
  <div>Equipment codes auto-matched · Last 6 digits of Ecosys 9-digit codes align to HCSS 6-digit codes</div>
  <div>Combined &gt;40 hr flag evaluated across ALL jobs per equipment per week</div>
</div>
""", unsafe_allow_html=True)
