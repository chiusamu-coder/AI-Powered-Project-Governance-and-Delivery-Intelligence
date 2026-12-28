import os
import json
import csv
import html
import re
import uuid
from datetime import datetime, date, timedelta

import pandas as pd
import plotly.express as px
import streamlit as st

try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    pass

try:
    from openai import OpenAI
except Exception:
    OpenAI = None

# ============================================================
# AI PROJECT CONTROL TOWER | Human-in-the-loop PMO workspace
# ============================================================

st.set_page_config(
    page_title="AI Project Control Tower",
    page_icon="🚀",
    layout="wide",
    initial_sidebar_state="expanded",
)

PROJECT_FILE = "project_data.csv"
AUDIT_FILE = "audit_log.csv"
APPROVAL_FILE = "approval_queue.csv"
MITIGATION_FILE = "mitigation_actions.csv"
TESTING_FILE = "testing_quality.csv"
# Evidence is stored beside app.py so uploads remain available after a restart,
# even if Streamlit is launched from a different working directory.
APP_DIR = os.path.dirname(os.path.abspath(__file__))
TESTING_EVIDENCE_INDEX_FILE = os.path.join(APP_DIR, "testing_evidence_index.csv")
TESTING_EVIDENCE_DIR = os.path.join(APP_DIR, "testing_evidence")
TESTING_EVIDENCE_COLUMNS = ["Evidence_ID", "Checklist_ID", "File_Name", "Stored_Path", "Uploaded_At"]

TASK_COLUMNS = ["Task", "Owner", "Priority", "Progress", "Days_Left", "Risk_Override"]
AUDIT_COLUMNS = ["Timestamp", "Event", "Entity", "Before", "After", "Details", "Actor", "Outcome"]
APPROVAL_COLUMNS = ["Action_ID", "Created_At", "Action_Type", "Task", "Owner", "Details", "Before_JSON", "After_JSON", "Status", "Reviewed_At", "Reviewer"]
MITIGATION_COLUMNS = ["Mitigation_ID", "Risk_ID", "Task", "Owner", "Recommendation", "Mitigation_Action", "Evidence_Files", "Approval_Status", "Execution_Status", "Verification_Status", "Created_At", "Approved_At", "Execution_Started_At", "Execution_Completed_At", "Verified_At", "Reviewer_Notes"]
RISK_STATUS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "risk_status.csv")
RISK_STATUS_COLUMNS = ["Risk_ID", "Status", "Last_Updated"]
RISK_EVIDENCE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "risk_evidence")
TESTING_COLUMNS = ["Checklist_ID", "Checklist_Item", "Status", "Owner", "Target_Date", "Comments_or_Blocker", "Evidence", "Last_Updated"]
TESTING_ITEMS = [
    ["TQ-01", "Are all test cases defined and ready?", "Pending", "Neha", "", "", "", ""],
    ["TQ-02", "Is the test environment stable?", "Pending", "Neha", "", "", "", ""],
    ["TQ-03", "Are defect triage and fixes on track?", "Pending", "Neha", "", "", "", ""],
    ["TQ-04", "Do we have the necessary test data?", "Pending", "Neha", "", "", "", ""],
    ["TQ-05", "Is the test team fully staffed?", "Pending", "Neha", "", "", "", ""],
]

SAMPLE_TASKS = [
    ["Requirement Gathering", "Sneha", "High", 100, -2, ""],
    ["Project Planning", "Rahul", "High", 100, 0, ""],
    ["UI Design", "Priya", "Medium", 80, 2, ""],
    ["Development", "Amit", "High", 55, 5, ""],
    ["Testing", "Neha", "High", 20, 1, ""],
    ["Client Approval", "Sneha", "Medium", 0, 4, ""],
    ["Deployment", "Rahul", "High", 0, 8, ""],
    ["Documentation", "Priya", "Low", 10, 10, ""],
]

def now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def ensure_csv(path, columns, rows=None):
    if not os.path.exists(path):
        lineterminator="\r\n",

def ensure_storage():
    ensure_csv(PROJECT_FILE, TASK_COLUMNS, SAMPLE_TASKS)
    ensure_csv(AUDIT_FILE, AUDIT_COLUMNS)
    ensure_csv(APPROVAL_FILE, APPROVAL_COLUMNS)
    ensure_csv(MITIGATION_FILE, MITIGATION_COLUMNS)
    ensure_csv(RISK_STATUS_FILE, RISK_STATUS_COLUMNS)
    os.makedirs(RISK_EVIDENCE_DIR, exist_ok=True)
    ensure_csv(TESTING_FILE, TESTING_COLUMNS, TESTING_ITEMS)
    ensure_csv(TESTING_EVIDENCE_INDEX_FILE, TESTING_EVIDENCE_COLUMNS)
    os.makedirs(TESTING_EVIDENCE_DIR, exist_ok=True)

def read_csv(path, columns):
    ensure_storage()
    try:
        frame = pd.read_csv(path).fillna("")
    except Exception:
        frame = pd.DataFrame(columns=columns)
    for col in columns:
        if col not in frame.columns:
            frame[col] = ""
    return frame[columns].copy()

def write_csv(frame, path, columns):
    out = frame.copy()
    for col in columns:
        if col not in out.columns:
            out[col] = ""
    out = out[columns]
    out.to_csv(path, index=False, quoting=csv.QUOTE_ALL, encoding="utf-8-sig", lineterminator="\r\n")


def _readable_export_value(value):
    """Convert JSON-like values into compact, human-readable CSV cell text."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    # CSV is a plain-text format and cannot carry Excel column widths or wrapping.
    # Keep each cell on one line and label every nested field so it is readable
    # when opened in Excel, LibreOffice, or a text editor.
    if isinstance(value, str):
        raw = value.strip()
        if not raw:
            return ""
        if raw.startswith(("{", "[")):
            try:
                value = json.loads(raw)
            except (TypeError, ValueError):
                return raw
        else:
            return raw

    if isinstance(value, dict):
        parts = []
        for key, item in value.items():
            label = str(key).replace("_", " ").strip()
            rendered = _readable_export_value(item)
            parts.append(f"{label}: {rendered}" if rendered != "" else f"{label}: —")
        return " | ".join(parts)

    if isinstance(value, (list, tuple)):
        parts = []
        for index, item in enumerate(value, 1):
            rendered = _readable_export_value(item)
            if isinstance(item, dict):
                parts.append(f"Record {index} - {rendered}")
            else:
                parts.append(f"{index}. {rendered}")
        return " ; ".join(parts)

    return str(value)


def readable_export_frame(frame):
    """Prepare a readable export copy without changing persisted project data."""
    safe_frame = frame.copy() if isinstance(frame, pd.DataFrame) else pd.DataFrame(frame)
    # Parse JSON-looking values in every field, not just Before/After. This also
    # covers Details, evidence lists, approval snapshots and future CSV columns.
    for column in safe_frame.columns:
        safe_frame[column] = safe_frame[column].apply(_readable_export_value)
    return safe_frame.fillna("")


def csv_download_bytes(frame):
    """Return a standards-compliant, Excel-friendly UTF-8 CSV download."""
    safe_frame = readable_export_frame(frame)
    csv_text = safe_frame.to_csv(
        index=False,
        sep=",",
        quoting=csv.QUOTE_ALL,
        quotechar='"',
        doublequote=True,
        encoding="utf-8-sig",
        lineterminator="\r\n",
    )
    return csv_text.encode("utf-8-sig")


def _format_excel_sheet(worksheet):
    from openpyxl.styles import Alignment, Font, PatternFill

    worksheet.freeze_panes = "A2"
    if worksheet.max_row >= 1 and worksheet.max_column >= 1:
        worksheet.auto_filter.ref = worksheet.dimensions
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="243653")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    worksheet.row_dimensions[1].height = 30
    for column_cells in worksheet.columns:
        letter = column_cells[0].column_letter
        header = str(column_cells[0].value or "")
        max_length = max((len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells[1:]), default=0)
        preferred = max(len(header) + 2, min(max_length + 2, 38))
        worksheet.column_dimensions[letter].width = min(max(preferred, 13), 42)
        for cell in column_cells[1:]:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for row in worksheet.iter_rows(min_row=2):
        estimated_lines = []
        for cell in row:
            value = str(cell.value or "")
            width = max(10, worksheet.column_dimensions[cell.column_letter].width or 13)
            estimated_lines.append(max(1, (len(value) // max(8, int(width) - 2)) + 1))
        max_lines = max(estimated_lines, default=1)
        worksheet.row_dimensions[row[0].row].height = min(max(22, max_lines * 15), 180)


def excel_download_bytes(frame, sheet_name="Data"):
    """Create a readable .xlsx sheet with wrapped text, filters and frozen headers."""
    from io import BytesIO

    safe_frame = readable_export_frame(frame)
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        safe_frame.to_excel(writer, sheet_name=str(sheet_name)[:31] or "Data", index=False)
        worksheet = writer.sheets[str(sheet_name)[:31] or "Data"]
        _format_excel_sheet(worksheet)
    return buffer.getvalue()


def audit(event, entity="", before="", after="", details="", outcome="Recorded", actor="Project Control Tower"):
    log = read_csv(AUDIT_FILE, AUDIT_COLUMNS)
    row = {
        "Timestamp": now_text(), "Event": event, "Entity": str(entity),
        "Before": str(before), "After": str(after), "Details": str(details),
        "Actor": actor, "Outcome": outcome,
    }
    log = pd.concat([log, pd.DataFrame([row])], ignore_index=True)
    write_csv(log, AUDIT_FILE, AUDIT_COLUMNS)
    st.session_state.audit_log = log

def normalize_tasks(frame):
    data = frame.copy()
    for col in TASK_COLUMNS:
        if col not in data.columns:
            data[col] = ""
    data["Task"] = data["Task"].fillna("").astype(str).str.strip()
    data["Owner"] = data["Owner"].fillna("").astype(str).str.strip()
    data["Priority"] = data["Priority"].fillna("Medium").astype(str).replace("", "Medium")
    # Keep Automatic as an explicit value; empty strings create a blank option in Streamlit's selectbox.
    data["Risk_Override"] = (
        data["Risk_Override"].fillna("").astype(str).str.strip()
        .replace({"": "Automatic", "None": "Automatic", "nan": "Automatic"})
    )
    data["Progress"] = pd.to_numeric(data["Progress"], errors="coerce").fillna(0).clip(0, 100)
    data["Days_Left"] = pd.to_numeric(data["Days_Left"], errors="coerce").fillna(0)
    return data[TASK_COLUMNS].copy()

def load_tasks():
    return normalize_tasks(read_csv(PROJECT_FILE, TASK_COLUMNS))

def risk_for(row):
    override = str(row.get("Risk_Override", "")).strip().title()
    if override in ("High", "Medium", "Low"):
        return override
    if row["Progress"] >= 100:
        return "Low"
    if row["Days_Left"] < 0:
        return "High"
    if row["Days_Left"] <= 2 and row["Progress"] < 70:
        return "High"
    if row["Days_Left"] <= 5 and row["Progress"] < 80:
        return "Medium"
    if row["Priority"] == "High" and row["Progress"] < 50:
        return "Medium"
    return "Low"

def schedule_for(row):
    if row["Progress"] >= 100:
        return "Completed"
    if row["Days_Left"] < 0:
        return "Overdue"
    if row["Days_Left"] <= 2 and row["Progress"] < 70:
        return "At Risk"
    if row["Days_Left"] <= 5 and row["Progress"] < 50:
        return "Watch"
    return "On Track"

def enrich(frame):
    data = normalize_tasks(frame)
    if data.empty:
        data["Risk"] = []
        data["Schedule"] = []
        data["Due_Date"] = []
        return data
    data["Risk"] = data.apply(risk_for, axis=1)
    data["Schedule"] = data.apply(schedule_for, axis=1)
    data["Status"] = data["Progress"].apply(lambda x: "Completed" if x >= 100 else "In Progress")
    data["Due_Date"] = data["Days_Left"].apply(lambda n: (date.today() + timedelta(days=int(float(n)))).isoformat())
    return data

def project_health(data):
    if data.empty:
        return "NO DATA"
    open_items = data[data["Progress"] < 100]
    if open_items.empty:
        return "COMPLETED"
    if (open_items["Risk"] == "High").any() or (open_items["Schedule"] == "Overdue").any():
        return "AT RISK"
    if (open_items["Risk"] == "Medium").any():
        return "NEEDS ATTENTION"
    return "HEALTHY"

def make_risks(data):
    risks = []
    for i, row in data.iterrows():
        if row["Progress"] >= 100:
            continue
        signal = row["Schedule"]
        probability = "High" if signal == "Overdue" or (signal == "At Risk" and row["Priority"] == "High") else ("Medium" if signal in ("At Risk", "Watch") else "Low")
        impact = row["Priority"] if row["Priority"] in ("High", "Medium", "Low") else "Medium"
        scale = {"Low": 1, "Medium": 2, "High": 3}
        score = scale[probability] * scale[impact]
        severity = "Critical" if score >= 9 else "High" if score >= 6 else "Medium" if score >= 3 else "Low"
        name = row["Task"].lower()
        if "test" in name:
            rec = "Prioritise critical test cases, assign defect owners and review blockers daily."
        elif "approval" in name or "client" in name:
            rec = "Confirm decision-makers, publish pending items and set a firm response date."
        elif "develop" in name:
            rec = "Split remaining development into smaller deliverables and confirm capacity."
        elif "design" in name:
            rec = "Freeze agreed scope, close design decisions and obtain stakeholder sign-off."
        elif "deploy" in name:
            rec = "Complete readiness checks, validate rollback steps and confirm approvals."
        else:
            rec = "Confirm remaining deliverables, agree a recovery date and review progress frequently."
        risks.append({
            "Risk_ID": f"R-{i+1:03d}", "Task": row["Task"], "Owner": row["Owner"],
            "Probability": probability, "Impact": impact, "Score": score,
            "Severity": severity, "Schedule": signal, "Recommendation": rec,
        })
    return pd.DataFrame(risks)

def ai_client():
    key = os.getenv("GROQ_API_KEY", "").strip()
    if not key or OpenAI is None:
        return None
    return OpenAI(api_key=key, base_url="https://api.groq.com/openai/v1")

def ask_ai(prompt, system="You are a senior PMO leader and practical project management analyst. Be concise, specific and evidence-based."):
    client = ai_client()
    if client is None:
        return None
    try:
        response = client.chat.completions.create(
            model=os.getenv("GROQ_MODEL", "openai/gpt-oss-20b"),
            messages=[{"role": "system", "content": system}, {"role": "user", "content": prompt}],
            temperature=0.2,
        )
        return response.choices[0].message.content or "No AI response was returned."
    except Exception as exc:
        return f"AI connection issue: {exc}"

def clean_ai_text(value):
    """Convert common HTML line-break variants in AI text into real new lines."""
    text = html.unescape(str(value or ""))
    # Handle both normal HTML (<br>) and escaped Markdown forms (\<br>, &lt;br&gt;).
    text = re.sub(r"\\?\s*<\s*br\s*/?\s*>", "\n", text, flags=re.IGNORECASE)
    return text


def render_dark_json(title, payload):
    """Render structured data in a high-contrast dark panel."""
    formatted = html.escape(json.dumps(payload, indent=2, ensure_ascii=False, default=str))
    st.markdown(
        f"""
        <div style="background:linear-gradient(145deg,#101a2e,#0b1323);
                    border:1px solid #344766;border-radius:14px;padding:18px 20px;
                    margin:10px 0 16px 0;box-shadow:0 10px 28px rgba(0,0,0,.18);">
          <div style="font-weight:700;color:#a5b4fc;letter-spacing:.04em;
                      margin-bottom:12px;">{html.escape(str(title))}</div>
          <pre style="background:#080f1d;color:#e6efff;border:1px solid #263956;
                      border-radius:10px;padding:16px;white-space:pre-wrap;
                      overflow-x:auto;font-size:.86rem;line-height:1.55;
                      margin:0;">{formatted}</pre>
        </div>
        """,
        unsafe_allow_html=True,
    )

def local_agent_report(agent, data, risks):
    open_tasks = data[data["Progress"] < 100] if not data.empty else data
    if agent == "Risk":
        if risks.empty:
            return "No open task risks are currently visible. Continue routine monitoring."
        top = risks.sort_values("Score", ascending=False).head(4)
        return "RISK AGENT — RULE-BASED SCREENING\n\n" + "\n".join(
            f"• {r.Task} ({r.Severity}, score {r.Score}/9): {r.Recommendation}" for r in top.itertuples()
        )
    if agent == "Schedule":
        delayed = open_tasks[open_tasks["Schedule"].isin(["Overdue", "At Risk", "Watch"])]
        if delayed.empty:
            return "SCHEDULE AGENT\n\nNo overdue or near-term schedule warning is currently identified."
        return "SCHEDULE AGENT — RECOVERY FOCUS\n\n" + "\n".join(
            f"• {r.Task}: {r.Schedule}; {r.Progress:.0f}% complete; {r.Days_Left:.0f} days left. Owner: {r.Owner or 'Unassigned'}." for r in delayed.itertuples()
        )
    if agent == "Resources":
        if open_tasks.empty:
            return "RESOURCE AGENT\n\nNo open work requiring resource allocation."
        workload = open_tasks.groupby("Owner", dropna=False).agg(Tasks=("Task", "count"), Average_Progress=("Progress", "mean")).reset_index()
        workload["Owner"] = workload["Owner"].replace("", "Unassigned")
        return "RESOURCE AGENT — CAPACITY VIEW\n\n" + "\n".join(
            f"• {r.Owner}: {r.Tasks} open task(s), average progress {r.Average_Progress:.0f}%. Review workload balance and specialist availability." for r in workload.itertuples()
        )
    return "REPORTING AGENT\n\n" + f"Project health: {project_health(data)}. " + f"{len(data)} total tasks; {int((data.Progress >= 100).sum())} completed; {len(open_tasks)} open. " + f"Average progress: {data.Progress.mean():.0f}%." if not data.empty else "No project data is available."

# ----------------------- visual design -----------------------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Space+Grotesk:wght@500;600;700&display=swap');
:root { --bg:#080d1b; --panel:#111a2e; --panel2:#17243d; --muted:#9eacc7; --text:#eef3ff; --violet:#8b5cf6; --cyan:#22d3ee; }
.stApp { background: radial-gradient(ellipse at 12% 0%, #20204b 0%, #0b1224 38%, #070b16 100%); color:var(--text); font-family:'DM Sans',sans-serif; }
[data-testid="stHeader"] { background:transparent; }
[data-testid="stSidebar"] { background:linear-gradient(180deg,#10172a,#080d19); border-right:1px solid #263451; }
h1,h2,h3 { font-family:'Space Grotesk',sans-serif !important; letter-spacing:-.4px; color:#f5f7ff; }
h1 { font-size:2.35rem !important; }
p, label, .stMarkdown { color:#d8e1f4; }
.hero { padding:26px 30px; border:1px solid #3b4b78; border-radius:22px; background:linear-gradient(115deg,rgba(92,65,190,.42),rgba(16,35,65,.88) 55%,rgba(12,95,117,.30)); box-shadow:0 18px 60px rgba(0,0,0,.24); margin:8px 0 24px 0; }
.hero-kicker { color:#a5f3fc; font-size:.78rem; font-weight:700; letter-spacing:2px; text-transform:uppercase; }
.hero-title { font-family:'Space Grotesk'; font-size:2.15rem; font-weight:700; margin:7px 0; color:white; }
.hero-sub { color:#c3cee6; font-size:1rem; }
.metric-card { background:linear-gradient(145deg,rgba(28,42,70,.96),rgba(14,23,41,.96)); border:1px solid #304363; padding:17px 18px; border-radius:17px; min-height:112px; box-shadow:0 8px 26px rgba(0,0,0,.18); }
.metric-label { color:#a8b8d5; font-size:.78rem; text-transform:uppercase; letter-spacing:1px; }
.metric-value { color:#f5f7ff; font-family:'Space Grotesk'; font-size:1.85rem; font-weight:700; margin-top:5px; }
.metric-note { color:#8ca2c5; font-size:.78rem; margin-top:2px; }
.section-note { color:#9fb0ce; font-size:.9rem; margin-top:-8px; }
div[data-testid="stExpander"], div[data-testid="stForm"] { background:rgba(17,26,46,.72); border:1px solid #2b3c5b; border-radius:14px; }
.stButton>button { border-radius:10px; border:1px solid #566a99; background:linear-gradient(100deg,#6d4bd6,#356f9f); color:white; font-weight:600; }
.stButton>button:hover { border-color:#9f8cff; color:white; box-shadow:0 0 18px rgba(139,92,246,.28); }
.stDownloadButton>button { border-radius:10px; }
div[data-testid="stDataFrame"] { border:1px solid #2c3b59; border-radius:12px; overflow:hidden; }


/* Dark surfaces for sidebar storage and approval proposal expander */
.storage-panel {
  background:linear-gradient(145deg,#111c31,#0b1425) !important;
  color:#e8efff !important; border:1px solid #344766; border-radius:12px;
  padding:13px 14px; font-family:ui-monospace,Consolas,monospace;
  font-size:.78rem; line-height:1.9; overflow-wrap:anywhere;
}
[data-testid="stExpander"] details,
[data-testid="stExpander"] summary,
[data-testid="stExpander"] summary:hover {
  background:linear-gradient(145deg,#15213a,#10192c) !important;
  color:#f4f7ff !important; border-radius:12px !important;
}
[data-testid="stExpander"] summary p,
[data-testid="stExpander"] summary span,
[data-testid="stExpander"] summary svg {
  color:#f4f7ff !important; fill:#f4f7ff !important;
}
[data-testid="stExpander"] [data-testid="stExpanderDetails"] {
  background:#101a2d !important; color:#e8efff !important;
}
/* Dropdown contrast is handled by the consolidated dark-theme rules below. */
/* Plotly schedule chart axes and tick labels */
.js-plotly-plot .xtick text, .js-plotly-plot .ytick text,
.js-plotly-plot .g-xtitle text, .js-plotly-plot .g-ytitle text,
.js-plotly-plot .gtitle { fill:#e8efff !important; }


/* Keep Plotly charts dark in Streamlit's expanded/fullscreen view */
[data-testid="stFullScreenFrame"],
[data-testid="stFullScreenFrame"] > div,
[data-testid="stFullScreenFrame"] [data-testid="stPlotlyChart"],
[data-testid="stPlotlyChart"],
[data-testid="stPlotlyChart"] > div,
[data-testid="stPlotlyChart"] .js-plotly-plot,
[data-testid="stPlotlyChart"] .plot-container,
[data-testid="stPlotlyChart"] .svg-container {
    background-color: #0b1323 !important;
}
[data-testid="stFullScreenFrame"] {
    color: #e8efff !important;
}
[data-testid="stFullScreenFrame"] svg text,
[data-testid="stPlotlyChart"] svg text {
    fill: #e8efff !important;
}

/* Download buttons: dark surface with bright, readable text */
[data-testid="stDownloadButton"] button,
[data-testid="stDownloadButton"] button:focus,
[data-testid="stDownloadButton"] button:hover {
    background: linear-gradient(100deg,#6246c7,#256b91) !important;
    color: #ffffff !important;
    border: 1px solid #8296c8 !important;
    border-radius: 11px !important;
    font-weight: 700 !important;
    box-shadow: 0 5px 18px rgba(20,35,75,.28) !important;
}
[data-testid="stDownloadButton"] button *,
[data-testid="stDownloadButton"] button p,
[data-testid="stDownloadButton"] button span {
    color: #ffffff !important;
    opacity: 1 !important;
}
[data-testid="stDownloadButton"] button:active {
    background: #49349b !important;
    color: #ffffff !important;
}


/* High-contrast typography for Streamlit's native widgets */
.stApp, .stApp p, .stApp label, .stApp span, .stApp li,
[data-testid="stMarkdownContainer"], [data-testid="stMarkdownContainer"] p,
[data-testid="stCaptionContainer"], [data-testid="stWidgetLabel"] p,
[data-testid="stSidebar"] p, [data-testid="stSidebar"] label,
[data-testid="stSidebar"] span {
    color: #e8eefc !important;
}
[data-testid="stCaptionContainer"], .small-muted, .section-note {
    color: #aebcD5 !important;
}
h1, h2, h3, h4, h5, h6 {
    color: #f7f9ff !important;
}
button, [role="tab"], [data-testid="stTab"] {
    color: #f3f6ff !important;
}
[role="tab"][aria-selected="true"] {
    color: #ffffff !important;
    border-bottom-color: #9b8cff !important;
}
[data-testid="stSidebar"] [data-baseweb="select"] *,
[data-testid="stSidebar"] [data-baseweb="tag"] {
    color: #182033 !important;
}
[data-testid="stSidebar"] [data-baseweb="select"] input {
    color: #182033 !important;
}
[data-testid="stTextInput"] input, [data-testid="stNumberInput"] input,
[data-testid="stTextArea"] textarea, [data-testid="stDateInput"] input {
    color: #172033 !important;
    background: #f7f9ff !important;
}
[data-testid="stDataFrame"] { color: #e8eefc !important; }
/* Alerts: readable text on dark alert surfaces */
[data-testid="stAlert"],
[data-testid="stAlert"] > div {
    background: #17243d !important;
    border: 1px solid #52688f !important;
    color: #eef3ff !important;
}
[data-testid="stAlert"] p,
[data-testid="stAlert"] span,
[data-testid="stAlert"] div,
[data-testid="stAlert"] svg {
    color: #eef3ff !important;
    fill: #eef3ff !important;
    opacity: 1 !important;
}

/* Data tables and task register: maintain contrast on dark dashboard */
[data-testid="stDataFrame"],
[data-testid="stDataEditor"] {
    background: #111a2e !important;
    color: #eef3ff !important;
    border: 1px solid #52688f !important;
    border-radius: 12px !important;
}

/* All select controls use a consistent dark surface and bright text */
[data-testid="stSelectbox"] [data-baseweb="select"] > div,
[data-testid="stMultiSelect"] [data-baseweb="select"] > div,
[data-baseweb="select"] > div {
    background: #1b2942 !important;
    border: 1px solid #64799e !important;
}
[data-testid="stSelectbox"] [data-baseweb="select"] *,
[data-testid="stMultiSelect"] [data-baseweb="select"] *,
[data-baseweb="select"] input,
[data-baseweb="select"] span,
[data-baseweb="select"] div {
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
}
[data-baseweb="popover"],
[data-baseweb="popover"] *,
[data-baseweb="menu"],
[role="listbox"],
[role="option"] {
    background-color: #17243d !important;
    color: #ffffff !important;
}
[role="option"]:hover {
    background-color: #354b70 !important;
    color: #ffffff !important;
}

/* Keep labels and helper text readable */
[data-testid="stWidgetLabel"] *,
[data-testid="stCaptionContainer"] *,
.stMarkdown, .stMarkdown p {
    color: #e8eefc !important;
}

/* Pending decisions empty-state and other info messages */
div[data-testid="stAlert"][kind="info"],
div[data-testid="stAlert"][data-baseweb="notification"] {
    background-color: #17243d !important;
    color: #eef3ff !important;
}

hr { border-color:#2a3854; }
.small-muted { color:#93a4c2; font-size:.82rem; }
.status-pill { display:inline-block; padding:5px 11px; border-radius:30px; background:#26385d; color:#dbeafe; font-size:.78rem; font-weight:700; }
/* Approval Centre - improve text and input visibility */
[data-testid="stExpander"] {
    background: #111a2e !important;
    color: #eef3ff !important;
    border: 1px solid #52658a !important;
}

[data-testid="stExpander"] p,
[data-testid="stExpander"] span,
[data-testid="stExpander"] label,
[data-testid="stExpander"] div {
    color: #eef3ff;
}

[data-testid="stSelectbox"] [data-baseweb="select"] > div,
[data-testid="stMultiSelect"] [data-baseweb="select"] > div {
    background-color: #1b2942 !important;
    border-color: #64799e !important;
}

[data-testid="stSelectbox"] [data-baseweb="select"] *,
[data-testid="stMultiSelect"] [data-baseweb="select"] * {
    color: #ffffff !important;
}

[data-testid="stTextInput"] input,
[data-testid="stTextArea"] textarea,
[data-testid="stNumberInput"] input {
    background-color: #1b2942 !important;
    color: #ffffff !important;
    border: 1px solid #64799e !important;
}

[data-testid="stWidgetLabel"] p {
    color: #dce6ff !important;
}

[data-testid="stExpander"] button {
    color: #ffffff !important;
}
/* Risk & Mitigation - dropdown visibility */
[data-testid="stSelectbox"] [data-baseweb="select"] > div {
    background-color: #1b2942 !important;
    border: 1px solid #64799e !important;
}

[data-testid="stSelectbox"] [data-baseweb="select"] *,
[data-testid="stSelectbox"] input {
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
}

/* Dropdown options menu */
[data-baseweb="popover"] [role="listbox"],
[data-baseweb="menu"],
[data-baseweb="popover"] li {
    background-color: #17243d !important;
    color: #ffffff !important;
}

[data-baseweb="popover"] [role="option"] {
    background-color: #17243d !important;
    color: #ffffff !important;
}

[data-baseweb="popover"] [role="option"]:hover {
    background-color: #354b70 !important;
    color: #ffffff !important;
}
/* Fix the top-right three-dot menu */
[data-testid="stMainMenu"],
[data-testid="stMainMenu"] *,
[data-baseweb="popover"],
[data-baseweb="popover"] *,
[role="menu"],
[role="menu"] * {
    background-color: #101a2d !important;
    color: #eef3ff !important;
    border-color: #344766 !important;
}

[role="menuitem"]:hover {
    background-color: #26385d !important;
    color: #ffffff !important;
}


/* Task Management data-editor dropdown: remove blank-looking dark entries
   and keep menu, option text, selected value and hover state high contrast. */
[data-testid="stDataEditor"] [role="listbox"],
[data-testid="stDataEditor"] [role="option"],
[data-testid="stDataEditor"] [data-baseweb="popover"],
[data-testid="stDataEditor"] [data-baseweb="menu"],
[data-testid="stDataEditor"] [data-baseweb="popover"] > div {
    background-color: #17243d !important;
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
}
[data-testid="stDataEditor"] [role="option"] *,
[data-testid="stDataEditor"] [role="option"] span,
[data-testid="stDataEditor"] [role="option"] div {
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
    opacity: 1 !important;
}
[data-testid="stDataEditor"] [role="option"]:hover,
[data-testid="stDataEditor"] [role="option"][aria-selected="true"] {
    background-color: #354b70 !important;
    color: #ffffff !important;
}
[data-testid="stDataEditor"] [role="option"]:hover *,
[data-testid="stDataEditor"] [role="option"][aria-selected="true"] * {
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
}



/* -------------------------------------------------------------
   LIGHT THEME OVERRIDES
   Streamlit's native System / Light / Dark selector sets data-theme.
   The original styling above remains the dark-theme styling.
   ------------------------------------------------------------- */
html[data-theme="light"] .stApp,
html[data-theme="light"] [data-testid="stAppViewContainer"] {
    background: #f4f7fc !important;
    color: #17243b !important;
}
html[data-theme="light"] [data-testid="stHeader"] {
    background: rgba(244,247,252,.94) !important;
}
html[data-theme="light"] [data-testid="stSidebar"] {
    background: linear-gradient(180deg,#ffffff,#edf2fa) !important;
    border-right: 1px solid #d5deeb !important;
}
html[data-theme="light"] h1,
html[data-theme="light"] h2,
html[data-theme="light"] h3,
html[data-theme="light"] h4,
html[data-theme="light"] h5,
html[data-theme="light"] h6,
html[data-theme="light"] .stApp,
html[data-theme="light"] .stApp p,
html[data-theme="light"] .stApp label,
html[data-theme="light"] .stApp li,
html[data-theme="light"] [data-testid="stMarkdownContainer"],
html[data-theme="light"] [data-testid="stMarkdownContainer"] p,
html[data-theme="light"] [data-testid="stCaptionContainer"],
html[data-theme="light"] [data-testid="stWidgetLabel"],
html[data-theme="light"] [data-testid="stWidgetLabel"] p,
html[data-theme="light"] [data-testid="stSidebar"] p,
html[data-theme="light"] [data-testid="stSidebar"] label {
    color: #24324a !important;
    -webkit-text-fill-color: #24324a !important;
}
html[data-theme="light"] h1,
html[data-theme="light"] h2,
html[data-theme="light"] h3,
html[data-theme="light"] h4,
html[data-theme="light"] h5,
html[data-theme="light"] h6 {
    color: #17243b !important;
}
html[data-theme="light"] .hero {
    background: linear-gradient(115deg,#e9e7ff,#eaf3ff 58%,#e2f7f8) !important;
    border-color: #c9d5eb !important;
    box-shadow: 0 12px 32px rgba(35,55,90,.10) !important;
}
html[data-theme="light"] .hero-title,
html[data-theme="light"] .hero-sub,
html[data-theme="light"] .hero .small-muted,
html[data-theme="light"] .hero .status-pill {
    color: #1d2c47 !important;
}
html[data-theme="light"] .hero-kicker { color: #315d8b !important; }
html[data-theme="light"] .metric-card,
html[data-theme="light"] div[data-testid="stExpander"],
html[data-theme="light"] div[data-testid="stForm"],
html[data-theme="light"] [data-testid="stExpander"],
html[data-theme="light"] [data-testid="stExpander"] details,
html[data-theme="light"] [data-testid="stExpander"] summary,
html[data-theme="light"] [data-testid="stExpander"] [data-testid="stExpanderDetails"] {
    background: #ffffff !important;
    color: #24324a !important;
    border-color: #d5deeb !important;
    box-shadow: 0 5px 18px rgba(35,55,90,.06) !important;
}
html[data-theme="light"] .metric-label,
html[data-theme="light"] .metric-note,
html[data-theme="light"] .section-note,
html[data-theme="light"] .small-muted,
html[data-theme="light"] [data-testid="stCaptionContainer"] {
    color: #64748b !important;
}
html[data-theme="light"] .metric-value { color: #17243b !important; }
html[data-theme="light"] .storage-panel {
    background: #f0f4fa !important;
    color: #263650 !important;
    border-color: #d5deeb !important;
}
html[data-theme="light"] [data-testid="stTextInput"] input,
html[data-theme="light"] [data-testid="stNumberInput"] input,
html[data-theme="light"] [data-testid="stTextArea"] textarea,
html[data-theme="light"] [data-testid="stDateInput"] input,
html[data-theme="light"] [data-baseweb="select"] > div {
    background: #ffffff !important;
    color: #17243b !important;
    -webkit-text-fill-color: #17243b !important;
    border-color: #bdcadd !important;
}
html[data-theme="light"] [data-baseweb="select"] *,
html[data-theme="light"] [data-baseweb="select"] input,
html[data-theme="light"] [data-baseweb="select"] span {
    color: #17243b !important;
    -webkit-text-fill-color: #17243b !important;
}
html[data-theme="light"] [data-baseweb="popover"],
html[data-theme="light"] [data-baseweb="popover"] *,
html[data-theme="light"] [data-baseweb="menu"],
html[data-theme="light"] [role="listbox"],
html[data-theme="light"] [role="option"] {
    background-color: #ffffff !important;
    color: #17243b !important;
    -webkit-text-fill-color: #17243b !important;
}
html[data-theme="light"] [role="option"]:hover {
    background-color: #e8eef8 !important;
}
html[data-theme="light"] [data-testid="stDataFrame"],
html[data-theme="light"] [data-testid="stDataEditor"] {
    background: #ffffff !important;
    color: #17243b !important;
    border-color: #d5deeb !important;
}
html[data-theme="light"] [data-testid="stAlert"],
html[data-theme="light"] [data-testid="stAlert"] > div {
    background: #eef4fc !important;
    color: #24324a !important;
    border-color: #cbd8ea !important;
}
html[data-theme="light"] [data-testid="stAlert"] *,
html[data-theme="light"] [data-testid="stExpander"] p,
html[data-theme="light"] [data-testid="stExpander"] span,
html[data-theme="light"] [data-testid="stExpander"] label {
    color: #24324a !important;
    -webkit-text-fill-color: #24324a !important;
}
html[data-theme="light"] hr { border-color: #d5deeb !important; }
html[data-theme="light"] button,
html[data-theme="light"] [role="tab"],
html[data-theme="light"] [data-testid="stTab"] {
    color: #24324a !important;
}
html[data-theme="light"] [role="tab"][aria-selected="true"] {
    color: #17243b !important;
    border-bottom-color: #6d4bd6 !important;
}
html[data-theme="light"] [data-testid="stMainMenu"],
html[data-theme="light"] [data-testid="stMainMenu"] *,
html[data-theme="light"] [role="menu"],
html[data-theme="light"] [role="menu"] * {
    background-color: #ffffff !important;
    color: #24324a !important;
    border-color: #d5deeb !important;
}
html[data-theme="light"] .js-plotly-plot .xtick text,
html[data-theme="light"] .js-plotly-plot .ytick text,
html[data-theme="light"] .js-plotly-plot .g-xtitle text,
html[data-theme="light"] .js-plotly-plot .g-ytitle text,
html[data-theme="light"] .js-plotly-plot .gtitle {
    fill: #24324a !important;
}
html[data-theme="light"] [data-testid="stPlotlyChart"],
html[data-theme="light"] [data-testid="stPlotlyChart"] > div,
html[data-theme="light"] [data-testid="stPlotlyChart"] .js-plotly-plot,
html[data-theme="light"] [data-testid="stPlotlyChart"] .plot-container,
html[data-theme="light"] [data-testid="stPlotlyChart"] .svg-container {
    background-color: #ffffff !important;
}

</style>
""", unsafe_allow_html=True)

ensure_storage()
if "tasks" not in st.session_state:
    st.session_state.tasks = load_tasks()
if "last_agent_output" not in st.session_state:
    st.session_state.last_agent_output = {}
if "last_monitor_time" not in st.session_state:
    st.session_state.last_monitor_time = ""
if "monitor_output" not in st.session_state:
    st.session_state.monitor_output = ""
if "testing_quality_review" not in st.session_state:
    st.session_state.testing_quality_review = ""

tasks = normalize_tasks(st.session_state.tasks)
view = enrich(tasks)
risks = make_risks(view)

# --------------------------- sidebar --------------------------
with st.sidebar:
    st.markdown("## 🚀 CONTROL TOWER")
    st.caption("PROJECT GOVERNANCE • AI • DELIVERY")
    st.divider()
    project_name = st.text_input("Project name", "Customer Portal Redesign")
    project_lead = st.text_input("Project lead", "Project Management Office")
    st.markdown("### Control settings")
    show_all_risks = st.multiselect("Risk levels", ["High", "Medium", "Low"], default=["High", "Medium", "Low"])
    st.markdown("### Data workspace")
    st.caption("Local CSV storage")
    st.markdown("""
    <div class="storage-panel">
      <div>▤ project_data.csv</div>
      <div>▤ audit_log.csv</div>
      <div>▤ approval_queue.csv</div>
      <div>▤ mitigation_actions.csv</div>
      <div>▤ testing_quality.csv</div>
    </div>
    """, unsafe_allow_html=True)
    if st.button("↻ Reload saved data", use_container_width=True):
        st.session_state.tasks = load_tasks()
        st.rerun()
    st.divider()
    st.caption("AI connection")
    if ai_client() is not None:
        st.success("Groq AI connected")
    else:
        st.info("Rule-based mode active")
    st.caption("AI is optional. All core project controls work without an API key.")

# ---------------------------- hero ----------------------------
health = project_health(view)
total = len(view)
done = int((view["Progress"] >= 100).sum()) if total else 0
open_count = total - done
avg = float(view["Progress"].mean()) if total else 0
high_count = int((view["Risk"] == "High").sum()) if total else 0
overdue_count = int((view["Schedule"] == "Overdue").sum()) if total else 0

st.markdown(f"""
<div class="hero">
  <div class="hero-kicker">AI-powered delivery intelligence</div>
  <div class="hero-title">{project_name} <span style="color:#67e8f9">/ Control Tower</span></div>
  <div class="hero-sub">A single command centre for project health, schedule, risk, resource signals and human-approved actions.</div>
  <div style="margin-top:17px"><span class="status-pill">{health}</span> &nbsp; <span class="small-muted">Project lead: {project_lead} &nbsp; • &nbsp; Updated {datetime.now().strftime('%d %b %Y, %I:%M %p')}</span></div>
</div>
""", unsafe_allow_html=True)

# Metrics in custom tiles
metrics = [
    ("TOTAL TASKS", total, "Across the project"),
    ("COMPLETED", done, f"{(done/total*100 if total else 0):.0f}% of all tasks"),
    ("AVG. PROGRESS", f"{avg:.0f}%", "Weighted equally by task"),
    ("HIGH RISKS", high_count, "Require PM attention"),
    ("OVERDUE", overdue_count, "Past due date"),
]
cols = st.columns(5)
for col, (label, value, note) in zip(cols, metrics):
    with col:
        st.markdown(f'<div class="metric-card"><div class="metric-label">{label}</div><div class="metric-value">{value}</div><div class="metric-note">{note}</div></div>', unsafe_allow_html=True)

st.write("")
tab_overview, tab_tasks, tab_testing, tab_agents, tab_approvals, tab_mitigations, tab_audit, tab_reports = st.tabs([
    "◈ Overview", "▦ Task Management", "✓ Testing & Quality", "✦ AI Agents", "✓ Approval Centre",
    "⚑ Risk & Mitigation", "◷ Audit Trail", "▤ Reports"
])

# ============================== OVERVIEW ==============================
with tab_overview:
    st.subheader("Delivery pulse")
    st.markdown('<div class="section-note">A live view of execution progress and the signals that need management attention.</div>', unsafe_allow_html=True)
    left, right = st.columns([1.35, 1])
    with left:
        if not view.empty:
            bar = px.bar(view, x="Task", y="Progress", color="Risk", range_y=[0,100],
                         color_discrete_map={"High":"#fb7185","Medium":"#fbbf24","Low":"#34d399"},
                         title="Task completion by workstream")
            bar.update_layout(paper_bgcolor="#0b1323", plot_bgcolor="#101a2e", font_color="#dce7ff",
                              margin=dict(l=10,r=10,t=50,b=90), xaxis_tickangle=-30, yaxis_title="Progress (%)",
                              xaxis=dict(color="#dce7ff", tickfont=dict(color="#dce7ff"), title_font=dict(color="#dce7ff"), gridcolor="#263653"),
                              yaxis=dict(color="#dce7ff", tickfont=dict(color="#dce7ff"), title_font=dict(color="#dce7ff"), gridcolor="#263653"),
                              legend=dict(font=dict(color="#e8eefc")), title_font=dict(color="#f5f7ff"), legend_title="")
            st.plotly_chart(bar, use_container_width=True)
        else:
            st.info("Add tasks to begin.")
    with right:
        counts = view["Risk"].value_counts().reindex(["High","Medium","Low"], fill_value=0) if not view.empty else pd.Series([0,0,0], index=["High","Medium","Low"])
        donut = px.pie(values=counts.values, names=counts.index, hole=.68,
                       color=counts.index, color_discrete_map={"High":"#fb7185","Medium":"#fbbf24","Low":"#34d399"},
                       title="Risk distribution")
        donut.update_layout(paper_bgcolor="#0b1323", plot_bgcolor="#101a2e", font_color="#dce7ff", margin=dict(l=5,r=5,t=50,b=10), legend=dict(font=dict(color="#e8eefc")), title_font=dict(color="#f5f7ff"), legend_title="")
        st.plotly_chart(donut, use_container_width=True)
    st.subheader("Priority attention queue")
    attention = view[(view["Progress"] < 100) & ((view["Risk"].isin(["High","Medium"])) | (view["Schedule"].isin(["Overdue","At Risk","Watch"])))] if not view.empty else view
    if attention.empty:
        st.success("No urgent schedule or risk signal detected.")
    else:
        st.dataframe(attention[["Task","Owner","Priority","Progress","Days_Left","Risk","Schedule","Due_Date"]], use_container_width=True, hide_index=True)
    st.subheader("Schedule outlook")
    if not view.empty:
        sched = view["Schedule"].value_counts().reset_index()
        sched.columns = ["Schedule Signal","Tasks"]
        chart = px.bar(sched, x="Schedule Signal", y="Tasks", color="Schedule Signal",
                       color_discrete_map={"Overdue":"#fb7185","At Risk":"#f97316","Watch":"#fbbf24","On Track":"#34d399","Completed":"#60a5fa"})
        chart.update_layout(
            paper_bgcolor="#0b1323", plot_bgcolor="#101a2e",
            font=dict(color="#e8efff",size=13), margin=dict(l=18,r=18,t=28,b=70),
            xaxis=dict(title=dict(text="Schedule signal",font=dict(color="#e8efff",size=13)),
                       tickfont=dict(color="#e8efff",size=12), tickangle=-15,
                       showgrid=False, zeroline=False, linecolor="#7183a5"),
            yaxis=dict(title=dict(text="Number of tasks",font=dict(color="#e8efff",size=13)),
                       tickfont=dict(color="#e8efff",size=12), dtick=1,
                       gridcolor="#2a3b59", zeroline=False, linecolor="#7183a5"),
            title_font=dict(color="#f5f7ff"), showlegend=False
        )
        st.plotly_chart(chart, use_container_width=True)


# =========================== TASK MANAGEMENT ===========================
with tab_tasks:
    st.subheader("Project task register")
    st.caption("Calculated Risk is system-generated. Risk Override is optional and should only be used for a human-confirmed exception.")

    # Prepare task register with automatically calculated risk
    register_view = enrich(tasks)
    # Risk_Override is normalized to an explicit Automatic value before display.

    
    edited = st.data_editor(
        register_view,
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "Priority": st.column_config.SelectboxColumn(
                options=["High", "Medium", "Low"],
                required=True
            ),
            "Progress": st.column_config.NumberColumn(
                min_value=0, max_value=100, step=5, format="%d%%"
            ),
            "Days_Left": st.column_config.NumberColumn(
                help="Negative values mean overdue."
            ),
            "Risk": st.column_config.TextColumn(
                "Calculated Risk",
                disabled=True,
                help="Automatically calculated from task progress, days remaining and priority."
            ),
            "Risk_Override": st.column_config.SelectboxColumn(
                "Risk Override",
                options=["Automatic", "High", "Medium", "Low"],
                required=True,
                help="Automatic uses the system-calculated risk. Choose High, Medium or Low only for a confirmed exception."
            ),
        },
        disabled=["Risk"],
        key="task_editor_v3"
    )

    if st.button("Save task register", type="primary", key="save_tasks"):
        updated = normalize_tasks(edited)
        old = tasks.copy()

        old_records = old.to_dict("records")
        new_records = updated.to_dict("records")
        changes = []

        max_len = max(len(old_records), len(new_records))
        for i in range(max_len):
            before = old_records[i] if i < len(old_records) else None
            after = new_records[i] if i < len(new_records) else None
            if before != after:
                changes.append({"row": i + 1, "before": before, "after": after})

        write_csv(updated, PROJECT_FILE, TASK_COLUMNS)
        st.session_state.tasks = updated

        if changes:
            audit(
                "Task Register Updated",
                project_name,
                json.dumps(old_records, ensure_ascii=False, default=str),
                json.dumps(new_records, ensure_ascii=False, default=str),
                f"{len(changes)} row(s) changed.",
                "Saved"
            )
        else:
            audit("Task Register Saved", project_name,
                  details="Save requested; no data changes detected.")

        st.success("Task register saved.")
        st.rerun()

    st.divider()
    st.subheader("Quick task update")

    if not tasks.empty:
        chosen = st.selectbox(
            "Choose a task",
            tasks["Task"].tolist(),
            key="quick_task"
        )
        ix = tasks.index[tasks["Task"] == chosen][0]
        current = tasks.loc[ix]

        q1, q2, q3 = st.columns(3)

        with q1:
            q_progress = st.number_input(
                "Progress (%)", 0, 100, int(current["Progress"]),
                5, key=f"qprog_{ix}"
            )

        with q2:
            q_days = st.number_input(
                "Days remaining", -365, 365,
                int(current["Days_Left"]), key=f"qdays_{ix}"
            )

        with q3:
            q_owner = st.text_input(
                "Owner", str(current["Owner"]), key=f"qowner_{ix}"
            )

        if st.button("Apply quick update", key="apply_quick"):
            before = current.to_dict()
            updated = tasks.copy()
            updated.loc[ix, ["Progress", "Days_Left", "Owner"]] = [
                q_progress, q_days, q_owner
            ]
            updated = normalize_tasks(updated)
            write_csv(updated, PROJECT_FILE, TASK_COLUMNS)
            st.session_state.tasks = updated

            audit(
                "Task Updated",
                chosen,
                json.dumps(before, default=str),
                json.dumps(updated.loc[ix].to_dict(), default=str),
                "Quick task update applied."
            )

            st.success("Task updated and change history recorded.")
            st.rerun()

    st.download_button(
        "Download task register",
        csv_download_bytes(tasks),
        "project_data.csv",
        "text/csv",
        key="download_tasks_management"
    )
    st.download_button(
        "Download task register (Excel)",
        excel_download_bytes(tasks, "Task Register"),
        "project_data.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_tasks_management_excel"
    )


# =========================== TESTING & QUALITY ===========================
with tab_testing:
    st.subheader("Testing & Quality Readiness")
    st.caption("Update each checklist item below. Changes are saved to testing_quality.csv and remain available after refresh or app restart, provided this local data folder is retained.")

    testing = read_csv(TESTING_FILE, TESTING_COLUMNS)
    if testing.empty:
        testing = pd.DataFrame(TESTING_ITEMS, columns=TESTING_COLUMNS)

    completed_count = int((testing["Status"] == "Completed").sum())
    pending_count = int((testing["Status"] == "Pending").sum())
    blocked_count = int((testing["Status"] == "Blocked").sum())
    readiness = (completed_count / len(testing) * 100) if len(testing) else 0
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Verified complete", f"{completed_count}/{len(testing)}")
    m2.metric("Readiness", f"{readiness:.0f}%")
    m3.metric("Pending", pending_count)
    m4.metric("Blocked", blocked_count)

    st.markdown("#### Checklist register")
    editable_testing = st.data_editor(
        testing,
        use_container_width=True,
        hide_index=True,
        disabled=["Checklist_ID", "Checklist_Item", "Last_Updated"],
        column_config={
            "Checklist_ID": st.column_config.TextColumn("ID", width="small"),
            "Checklist_Item": st.column_config.TextColumn("Readiness check", width="large"),
            "Status": st.column_config.SelectboxColumn("Status", options=["Pending", "Blocked", "Completed"], required=True),
            "Owner": st.column_config.TextColumn("Owner"),
            "Target_Date": st.column_config.TextColumn("Target date (YYYY-MM-DD)", help="Enter the target date in YYYY-MM-DD format."),
            "Comments_or_Blocker": st.column_config.TextColumn("Comments / blocker", width="large"),
            "Evidence": st.column_config.TextColumn("Evidence / reference", width="large"),
            "Last_Updated": st.column_config.TextColumn("Last updated", disabled=True),
        },
        key="testing_quality_editor"
    )

    if st.button("Save Testing & Quality checklist", type="primary", key="save_testing_quality"):
        updated_testing = editable_testing.copy()
        for col in TESTING_COLUMNS:
            if col not in updated_testing.columns:
                updated_testing[col] = ""
        updated_testing["Last_Updated"] = now_text()
        updated_testing = updated_testing[TESTING_COLUMNS]
        write_csv(updated_testing, TESTING_FILE, TESTING_COLUMNS)
        changed = int((testing.fillna("").astype(str) != updated_testing.fillna("").astype(str)).any(axis=1).sum()) if len(testing) == len(updated_testing) else len(updated_testing)
        audit("Testing & Quality Checklist Saved", project_name, details=f"{len(updated_testing)} checklist item(s) saved; {changed} row(s) changed.", outcome="Saved")
        st.success("Testing & Quality checklist saved successfully.")
        st.rerun()

    st.divider()
    st.subheader("Upload supporting evidence")
    st.caption("Save the checklist first. Then select a checklist item and upload one or more supporting files. Any file type is accepted; files are stored in the testing_evidence folder next to app.py.")

    evidence_register = read_csv(TESTING_FILE, TESTING_COLUMNS)
    if not evidence_register.empty:
        evidence_item_labels = {
            f"{row['Checklist_ID']} — {row['Checklist_Item']}": row['Checklist_ID']
            for _, row in evidence_register.iterrows()
        }
        selected_evidence_label = st.selectbox(
            "Checklist item for these files",
            list(evidence_item_labels.keys()),
            key="testing_evidence_item"
        )
        selected_evidence_id = evidence_item_labels[selected_evidence_label]
        uploaded_evidence = st.file_uploader(
            "Choose evidence files",
            accept_multiple_files=True,
            key="testing_evidence_uploader",
            help="You can upload PDF, Word, Excel, CSV, text files, images, or other file formats."
        )
        if st.button("Save uploaded evidence", key="save_testing_evidence", type="primary"):
            if not uploaded_evidence:
                st.warning("Please choose at least one file before saving.")
            else:
                evidence_index = read_csv(TESTING_EVIDENCE_INDEX_FILE, TESTING_EVIDENCE_COLUMNS)
                saved_names = []
                os.makedirs(TESTING_EVIDENCE_DIR, exist_ok=True)
                for uploaded_file in uploaded_evidence:
                    original_name = os.path.basename(uploaded_file.name).replace("\\", "_").replace("/", "_")
                    evidence_id = "EV-" + uuid.uuid4().hex[:12].upper()
                    stored_name = evidence_id + "_" + original_name
                    stored_path = os.path.join(TESTING_EVIDENCE_DIR, stored_name)
                    with open(stored_path, "wb") as file_handle:
                        file_handle.write(uploaded_file.getbuffer())
                    evidence_index = pd.concat([evidence_index, pd.DataFrame([{
                        "Evidence_ID": evidence_id,
                        "Checklist_ID": selected_evidence_id,
                        "File_Name": original_name,
                        "Stored_Path": stored_path,
                        "Uploaded_At": now_text(),
                    }])], ignore_index=True)
                    saved_names.append(original_name)

                write_csv(evidence_index, TESTING_EVIDENCE_INDEX_FILE, TESTING_EVIDENCE_COLUMNS)
                matching_rows = evidence_register.index[evidence_register["Checklist_ID"] == selected_evidence_id]
                if len(matching_rows):
                    row_index = matching_rows[0]
                    existing_evidence = str(evidence_register.loc[row_index, "Evidence"] or "").strip()
                    file_note = "Attached file(s): " + ", ".join(saved_names)
                    evidence_register.loc[row_index, "Evidence"] = (existing_evidence + " | " + file_note).strip(" |")
                    evidence_register.loc[row_index, "Last_Updated"] = now_text()
                    write_csv(evidence_register, TESTING_FILE, TESTING_COLUMNS)
                audit(
                    "Testing Evidence Uploaded",
                    selected_evidence_id,
                    details=f"{len(saved_names)} file(s): {', '.join(saved_names)}",
                    outcome="Saved"
                )
                st.success(f"Saved {len(saved_names)} evidence file(s) for {selected_evidence_id}.")
                st.rerun()

        st.markdown("#### Previously uploaded evidence")
        evidence_index = read_csv(TESTING_EVIDENCE_INDEX_FILE, TESTING_EVIDENCE_COLUMNS)
        item_files = evidence_index[evidence_index["Checklist_ID"] == selected_evidence_id] if not evidence_index.empty else evidence_index
        if item_files.empty:
            st.info("No files have been uploaded for this checklist item yet. You can still enter a text reference in the Evidence / reference column above.")
        else:
            for _, evidence_file in item_files.iterrows():
                stored_path = str(evidence_file["Stored_Path"])
                # Older index entries may contain relative paths. Resolve them
                # beside app.py for backward compatibility.
                if stored_path and not os.path.isabs(stored_path):
                    stored_path = os.path.join(APP_DIR, stored_path)
                if os.path.isfile(stored_path):
                    with open(stored_path, "rb") as file_handle:
                        file_bytes = file_handle.read()
                    st.download_button(
                        f"Download: {evidence_file['File_Name']}",
                        data=file_bytes,
                        file_name=evidence_file["File_Name"],
                        key=f"download_evidence_{evidence_file['Evidence_ID']}"
                    )
                else:
                    st.warning(f"File not found in the evidence folder: {evidence_file['File_Name']}")
    else:
        st.info("Add checklist items before uploading evidence.")

    st.divider()
    st.subheader("Readiness monitoring")
    # Re-read the persisted register so monitoring always uses saved values, not unsaved edits.
    saved_testing = read_csv(TESTING_FILE, TESTING_COLUMNS)
    saved_completed = saved_testing[saved_testing["Status"] == "Completed"]
    saved_pending = saved_testing[saved_testing["Status"] == "Pending"]
    saved_blocked = saved_testing[saved_testing["Status"] == "Blocked"]
    if saved_completed.empty:
        st.info("No checklist items have been marked Completed yet. Mark an item Completed only after checking the supporting evidence.")
    else:
        st.success(f"{len(saved_completed)} of {len(saved_testing)} readiness checks marked Completed.")
    if not saved_blocked.empty:
        st.error("Blocked items need intervention before the related testing activity can proceed.")
        st.dataframe(saved_blocked[["Checklist_Item", "Owner", "Target_Date", "Comments_or_Blocker", "Evidence"]], use_container_width=True, hide_index=True)
    if not saved_pending.empty:
        st.warning("Pending items are not yet confirmed complete. Assign an owner and target date, then update their status after verification.")
        st.dataframe(saved_pending[["Checklist_Item", "Owner", "Target_Date", "Comments_or_Blocker"]], use_container_width=True, hide_index=True)
    if saved_pending.empty and saved_blocked.empty and len(saved_testing):
        st.success("All five readiness checks are marked Completed. Confirm evidence before treating testing as fully ready.")

    if st.button("Run Testing & Quality AI review", key="run_testing_quality_review"):
        findings = []
        for item in saved_testing.to_dict("records"):
            status = str(item.get("Status", "Pending"))
            if status == "Blocked":
                findings.append(f"BLOCKED — {item['Checklist_Item']} | Owner: {item['Owner'] or 'Unassigned'} | Reason: {item['Comments_or_Blocker'] or 'No blocker reason recorded'} | Action: resolve the blocker and record evidence before proceeding.")
            elif status == "Pending":
                findings.append(f"PENDING — {item['Checklist_Item']} | Owner: {item['Owner'] or 'Unassigned'} | Target: {item['Target_Date'] or 'Not set'} | Action: confirm completion, assign/confirm an owner and target date, and attach evidence.")
        evidence_summary = "\n".join(findings) if findings else "All five checks are marked Completed. Validate evidence and obtain the test lead's confirmation."
        prompt = f"Review this Testing & Quality readiness snapshot for project {project_name}. Use only the supplied facts. Identify pending and blocked checks, explain impact, recommend practical next steps, and identify missing owners/dates/evidence. Do not mark anything complete or claim work has been performed.\n\n{evidence_summary}\n\nREGISTER:\n{saved_testing.to_string(index=False)}"
        review = ask_ai(prompt, "You are a senior software testing and PMO readiness reviewer. Be concise, evidence-based, and distinguish Pending from Blocked. Never invent project facts.")
        st.session_state.testing_quality_review = review or ("TESTING & QUALITY REVIEW — RULE-BASED\n\n" + evidence_summary)
        audit("Testing & Quality Review Run", project_name, details=f"{len(saved_pending)} pending; {len(saved_blocked)} blocked; {len(saved_completed)} completed.", outcome="Review generated")

    if st.session_state.get("testing_quality_review"):
        st.markdown("#### Latest review")
        st.markdown(clean_ai_text(st.session_state.testing_quality_review))

    st.download_button("Download Testing & Quality checklist", csv_download_bytes(saved_testing), "testing_quality.csv", "text/csv", key="download_testing_quality")
    st.download_button(
        "Download Testing & Quality checklist (Excel)",
        excel_download_bytes(saved_testing, "Testing Quality"),
        "testing_quality.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_testing_quality_excel"
    )


# ================================ AI AGENTS ================================
with tab_agents:
    st.subheader("Multi-agent project intelligence")
    st.markdown('<div class="section-note">Four focused agents analyse the same project snapshot from different PMO perspectives. AI is used when connected; otherwise transparent rule-based analysis is available.</div>', unsafe_allow_html=True)
    agent_names = ["Risk","Schedule","Resources","Reporting"]
    agent_cols = st.columns(4)
    for col, name in zip(agent_cols, agent_names):
        with col:
            st.markdown(f'<div class="metric-card"><div class="metric-label">{name.upper()} AGENT</div><div class="metric-note">{"Risk register & mitigations" if name=="Risk" else "Slippage & recovery" if name=="Schedule" else "Owner workload & capacity" if name=="Resources" else "Executive status & decisions"}</div></div>', unsafe_allow_html=True)
    selected_agents = st.multiselect("Agents to run", agent_names, default=agent_names)
    additional_context = st.text_area("Optional management question", placeholder="Example: What should the project lead prioritise this week?", height=80)
    if st.button("Run multi-agent analysis", type="primary", key="run_multi"):
        outputs = {}

        if not selected_agents and not additional_context.strip():
            st.warning("Select at least one agent or enter a management question.")
        else:
            agents_to_run = selected_agents if selected_agents else agent_names

            with st.spinner("Agents are analysing the latest project snapshot..."):
                for name in agents_to_run:
                    fallback = local_agent_report(name, view, risks)

                    if ai_client() is not None:
                        prompt = f"""
PROJECT: {project_name}
AGENT ROLE: {name}

TASK DATA:
{view.to_string(index=False)}

RISK REGISTER:
{risks.to_string(index=False) if not risks.empty else 'No open risks'}

MANAGEMENT QUESTION:
{additional_context or 'Provide your focused analysis.'}

Use only supplied project facts.
Return findings, evidence, recommended actions,
owners, urgency and assumptions.
Do not invent facts or claim to execute work.
"""
                        ai_result = ask_ai(
                            prompt,
                            f"""You are the {name} specialist agent.
Use only supplied project facts.
Clearly label assumptions."""
                        )
                        outputs[name] = ai_result if ai_result else fallback
                    else:
                        outputs[name] = fallback

            if outputs:
                st.session_state.last_agent_output = outputs
                audit(
                    "Multi-Agent Analysis Run",
                    project_name,
                    details=", ".join(outputs.keys()),
                    outcome="Analysis generated"
                )

    if st.session_state.last_agent_output:
        for name, output in st.session_state.last_agent_output.items():
            with st.expander(f"{name} Agent Findings", expanded=True):
                st.markdown(clean_ai_text(output))
    st.divider()
    st.subheader("Automated monitoring")
    st.caption("Monitoring evaluates the current saved task snapshot when the app is opened/refreshed. Enable the monitor and refresh the app to run another cycle; this local demo does not run as a background service when closed.")
    auto_monitor = st.toggle("Run monitoring automatically on app refresh", value=True)
    monitor_due = (not st.session_state.last_monitor_time or
                   (datetime.now() - datetime.strptime(st.session_state.last_monitor_time,"%Y-%m-%d %H:%M:%S")).total_seconds() >= 300)
    if auto_monitor and monitor_due:
        flagged = view[(view["Progress"] < 100) & ((view["Risk"] == "High") | (view["Schedule"].isin(["Overdue","At Risk"])))] if not view.empty else view
        summary = f"Monitoring cycle: {now_text()}\nFlagged tasks: {len(flagged)}\n" + (flagged[["Task","Owner","Risk","Schedule","Days_Left"]].to_string(index=False) if not flagged.empty else "No urgent exceptions.")
        ai_summary = ask_ai(f"Review this monitoring output and recommend next steps:\n{summary}")
        st.session_state.monitor_output = ai_summary or summary
        st.session_state.last_monitor_time = now_text()
        audit("Automated Monitoring Cycle", project_name, details=f"{len(flagged)} flagged task(s)", outcome="Completed")
    if st.button("Run monitoring now", key="monitor_now"):
        flagged = view[(view["Progress"] < 100) & ((view["Risk"] == "High") | (view["Schedule"].isin(["Overdue","At Risk"])))] if not view.empty else view
        summary = f"Monitoring cycle: {now_text()}\nFlagged tasks: {len(flagged)}\n" + (flagged[["Task","Owner","Risk","Schedule","Days_Left"]].to_string(index=False) if not flagged.empty else "No urgent exceptions.")
        st.session_state.monitor_output = ask_ai(f"Review this monitoring output and recommend next steps:\n{summary}") or summary
        st.session_state.last_monitor_time = now_text()
        audit("Manual Monitoring Cycle", project_name, details=f"{len(flagged)} flagged task(s)", outcome="Completed")
    if st.session_state.monitor_output:
        st.markdown(st.session_state.monitor_output)
        st.caption(f"Last monitoring cycle: {st.session_state.last_monitor_time}")

# ============================== APPROVAL CENTRE ==============================
with tab_approvals:
    st.subheader("Human approval centre")
    st.caption("AI recommendations never modify project data until a reviewer approves the proposed change.")
    queue = read_csv(APPROVAL_FILE, APPROVAL_COLUMNS)
    with st.expander("Create an action proposal", expanded=True):
        if not tasks.empty:
            task_choice = st.selectbox("Task", tasks["Task"].tolist(), key="proposal_task")
            row = tasks[tasks["Task"] == task_choice].iloc[0]
            action_kind = st.selectbox("Proposal type", ["Update progress","Change priority","Change owner","Set risk override","Record escalation"])
            p1,p2 = st.columns(2)
            with p1:
                proposed_progress = st.number_input("Proposed progress (%)",0,100,int(row["Progress"]),5)
                proposed_priority = st.selectbox("Proposed priority",["High","Medium","Low"],index=["High","Medium","Low"].index(row["Priority"]) if row["Priority"] in ["High","Medium","Low"] else 1)
            with p2:
                proposed_owner = st.text_input("Proposed owner",str(row["Owner"]))
                proposed_risk = st.selectbox("Risk override",["","High","Medium","Low"])
            details = st.text_area("Reason / evidence", placeholder="Explain why this action is recommended.")
            if st.button("Submit for human approval", key="submit_proposal"):
                if not details.strip():
                    st.warning("Add a reason or evidence before submitting.")
                else:
                    before = row.to_dict()
                    after = before.copy()
                    if action_kind == "Update progress": after["Progress"] = proposed_progress
                    elif action_kind == "Change priority": after["Priority"] = proposed_priority
                    elif action_kind == "Change owner": after["Owner"] = proposed_owner
                    elif action_kind == "Set risk override": after["Risk_Override"] = proposed_risk
                    else: after["Escalation"] = details
                    item = {"Action_ID":"ACT-"+uuid.uuid4().hex[:8].upper(),"Created_At":now_text(),"Action_Type":action_kind,"Task":task_choice,"Owner":row["Owner"],"Details":details,"Before_JSON":json.dumps(before,default=str),"After_JSON":json.dumps(after,default=str),"Status":"Pending Approval","Reviewed_At":"","Reviewer":""}
                    queue = pd.concat([queue,pd.DataFrame([item])],ignore_index=True)
                    write_csv(queue,APPROVAL_FILE,APPROVAL_COLUMNS)
                    audit("Action Submitted for Approval",task_choice,json.dumps(before,default=str),json.dumps(after,default=str),details,"Pending Approval")
                    st.success("Proposal submitted. No project data has been changed yet.")
                    st.rerun()
    queue = read_csv(APPROVAL_FILE, APPROVAL_COLUMNS)
    pending = queue[queue["Status"] == "Pending Approval"]
    st.markdown(f"**Pending decisions: {len(pending)}**")
    if pending.empty:
        st.info("There are no pending actions.")
    else:
        for idx, item in pending.iterrows():
            with st.expander(f"{item['Action_ID']}  •  {item['Task']}  •  {item['Action_Type']}", expanded=True):
                st.write(item["Details"])
                before_data = json.loads(item["Before_JSON"])
                after_data = json.loads(item["After_JSON"])
                comparison = pd.DataFrame({
                    "Field": list(before_data.keys()),
                    "Current Value": list(before_data.values()),
                    "Proposed Value": [after_data.get(key, "") for key in before_data.keys()]
                })
                st.markdown("**Before / Proposed Change**")
                st.dataframe(comparison, use_container_width=True, hide_index=True)
                reviewer = st.text_input("Reviewer", "Project Lead", key=f"review_{item['Action_ID']}")
                c1,c2 = st.columns(2)
                with c1:
                    if st.button("Approve & apply", key=f"approve_{item['Action_ID']}"):
                        before = json.loads(item["Before_JSON"])
                        after = json.loads(item["After_JSON"])
                        current = load_tasks()
                        matches = current.index[current["Task"] == item["Task"]]
                        if len(matches):
                            ix = matches[0]
                            for field in ("Progress","Priority","Owner","Risk_Override"):
                                if field in after:
                                    current.loc[ix,field] = after[field]
                            current = normalize_tasks(current)
                            write_csv(current,PROJECT_FILE,TASK_COLUMNS)
                            st.session_state.tasks = current
                        queue.loc[idx,["Status","Reviewed_At","Reviewer"]] = ["Approved & Applied",now_text(),reviewer]
                        write_csv(queue,APPROVAL_FILE,APPROVAL_COLUMNS)
                        audit("Action Approved and Applied",item["Task"],item["Before_JSON"],item["After_JSON"],item["Details"],"Applied",reviewer)
                        st.success("Approved and applied to the task register.")
                        st.rerun()
                with c2:
                    if st.button("Reject proposal", key=f"reject_{item['Action_ID']}"):
                        queue.loc[idx,["Status","Reviewed_At","Reviewer"]] = ["Rejected",now_text(),reviewer]
                        write_csv(queue,APPROVAL_FILE,APPROVAL_COLUMNS)
                        audit("Action Rejected",item["Task"],item["Before_JSON"],item["After_JSON"],item["Details"],"Rejected",reviewer)
                        st.warning("Proposal rejected. Project data remains unchanged.")
                        st.rerun()
    if not queue.empty:
        st.subheader("Decision history")
        st.caption("Before and after values are displayed as readable field-by-field changes.")

        def decision_payload(value):
            """Safely convert stored JSON into a readable field/value mapping."""
            try:
                parsed = json.loads(str(value)) if str(value).strip() else {}
                if isinstance(parsed, dict):
                    return parsed
                if isinstance(parsed, list):
                    return {"Recorded items": json.dumps(parsed, ensure_ascii=False, indent=2, default=str)}
                return {"Recorded value": str(parsed)}
            except (TypeError, ValueError, json.JSONDecodeError):
                return {"Recorded value": str(value)}

        history = queue.sort_values("Created_At", ascending=False)
        for history_number, (_, decision) in enumerate(history.iterrows(), start=1):
            decision_title = (
                f"{decision.get('Created_At', '')} | "
                f"{decision.get('Task', 'Task')} | "
                f"{decision.get('Action_Type', 'Decision')} | "
                f"{decision.get('Status', 'Status')}"
            )
            with st.expander(decision_title, expanded=(history_number == 1)):
                meta_left, meta_right = st.columns(2)
                with meta_left:
                    st.markdown(f"**Owner:** {decision.get('Owner', '') or 'Not specified'}")
                    st.markdown(f"**Reviewer:** {decision.get('Reviewer', '') or 'Not reviewed'}")
                with meta_right:
                    st.markdown(f"**Reviewed at:** {decision.get('Reviewed_At', '') or 'Pending review'}")
                    st.markdown(f"**Action ID:** {decision.get('Action_ID', '')}")

                if str(decision.get("Details", "")).strip():
                    st.markdown("**Reason / recommendation**")
                    st.write(str(decision.get("Details", "")))

                before_values = decision_payload(decision.get("Before_JSON", ""))
                after_values = decision_payload(decision.get("After_JSON", ""))
                all_fields = list(dict.fromkeys(list(before_values.keys()) + list(after_values.keys())))
                comparison = pd.DataFrame([
                    {
                        "Field": field.replace("_", " "),
                        "Before": json.dumps(before_values.get(field, "—"), ensure_ascii=False, default=str)
                                  if isinstance(before_values.get(field, "—"), (dict, list)) else str(before_values.get(field, "—")),
                        "After": json.dumps(after_values.get(field, "—"), ensure_ascii=False, default=str)
                                 if isinstance(after_values.get(field, "—"), (dict, list)) else str(after_values.get(field, "—")),
                    }
                    for field in all_fields
                ])
                st.markdown("**Before and after comparison**")
                st.dataframe(comparison, use_container_width=True, hide_index=True)

# ============================ RISK & MITIGATION ============================
with tab_mitigations:
    st.subheader("Risk register")
    if risks.empty:
        st.success("No open task risks.")
    else:
        risk_view = risks.copy()
        risk_view["Priority_Rank"] = risk_view["Severity"].map(
            {"Critical": 1, "High": 2, "Medium": 3, "Low": 4}
        ).fillna(5).astype(int)
        risk_view = risk_view.sort_values(["Priority_Rank", "Score"], ascending=[True, False])
        counts = risk_view["Severity"].value_counts()
        p1, p2, p3, p4 = st.columns(4)
        p1.metric("Critical", int(counts.get("Critical", 0)))
        p2.metric("High", int(counts.get("High", 0)))
        p3.metric("Medium", int(counts.get("Medium", 0)))
        p4.metric("Low", int(counts.get("Low", 0)))
        st.markdown("#### Risk prioritisation")
        priority_view = risk_view[["Risk_ID", "Task", "Owner", "Score", "Severity", "Schedule"]].copy()
        priority_view.insert(0, "Priority", range(1, len(priority_view) + 1))
        st.dataframe(priority_view, use_container_width=True, hide_index=True)
        # Load saved risk statuses and append one display-only column to the existing register.
        # All original risk-register columns and their order remain unchanged.
        risk_status = read_csv(RISK_STATUS_FILE, RISK_STATUS_COLUMNS)
        saved_status_by_risk = dict(zip(risk_status["Risk_ID"], risk_status["Status"]))
        risk_view["Risk Status"] = risk_view["Risk_ID"].map(saved_status_by_risk).fillna("Open")

        st.markdown("#### Risk register details")
        st.dataframe(
            risk_view.drop(columns=["Priority_Rank"]),
            use_container_width=True,
            hide_index=True
        )
        st.caption("Probability and impact are qualitative rule-based screening, not statistically measured probabilities.")

        # Persist risk status separately so it remains available across app restarts.
        status_options = ["Open", "Under Monitoring", "Mitigation In Progress", "Mitigated", "Closed"]
        st.markdown("#### Risk status")
        status_risk_id = st.selectbox("Select risk to update status", risks["Risk_ID"].tolist(), key="risk_status_select")
        existing_status = risk_status.loc[risk_status["Risk_ID"] == status_risk_id, "Status"]
        current_status = existing_status.iloc[-1] if not existing_status.empty and existing_status.iloc[-1] in status_options else "Open"
        chosen_status = st.selectbox(
            "Risk status",
            status_options,
            index=status_options.index(current_status),
            key=f"risk_status_value_{status_risk_id}"
        )
        if st.button("Save risk status", key="save_risk_status"):
            risk_status = risk_status[risk_status["Risk_ID"] != status_risk_id]
            risk_status = pd.concat([risk_status, pd.DataFrame([{
                "Risk_ID": status_risk_id, "Status": chosen_status, "Last_Updated": now_text()
            }])], ignore_index=True)
            write_csv(risk_status, RISK_STATUS_FILE, RISK_STATUS_COLUMNS)
            audit("Risk Status Updated", status_risk_id, before=current_status, after=chosen_status)
            st.success("Risk status saved.")
            st.rerun()

    st.divider()
    st.subheader("Mitigation approval and execution")
    mitigation = read_csv(MITIGATION_FILE, MITIGATION_COLUMNS)
    if not risks.empty:
        risk_id = st.selectbox("Select risk", risks["Risk_ID"].tolist(), key="mit_risk")
        selected = risks[risks["Risk_ID"] == risk_id].iloc[0]
        st.write(f"**{selected['Task']}** • Owner: {selected['Owner']} • Severity: {selected['Severity']}")
        st.markdown("**Risk recommendation**")
        st.info(selected["Recommendation"])
        st.markdown("**Proposed mitigation action**")
        mitigation_action = st.text_area(
            "Describe the specific preventive or corrective action",
            placeholder="Example: Assign an additional tester, prioritise critical test cases and review defects daily.",
            key=f"mit_action_{risk_id}"
        )
        reviewer = st.text_input("Reviewer name", "Project Lead", key="mit_reviewer")
        reviewer_note = st.text_area("Review notes", key="mit_note")
        if st.button("Approve mitigation recommendation", key="approve_mitigation"):
            if not mitigation_action.strip():
                st.warning("Enter a specific mitigation action before approval.")
            else:
                active = mitigation[
                    (mitigation["Risk_ID"] == risk_id)
                    & (mitigation["Approval_Status"] == "Approved")
                    & (~mitigation["Verification_Status"].isin(["Verified", "Ineffective"]))
                    & (mitigation["Mitigation_ID"].astype(str).str.strip() != "")
                ]
                if not active.empty:
                    st.warning("An active mitigation already exists for this risk.")
                else:
                    mid = "MIT-" + uuid.uuid4().hex[:10].upper()
                    rec = {
                        "Mitigation_ID": mid, "Risk_ID": risk_id,
                        "Task": selected["Task"], "Owner": selected["Owner"],
                        "Recommendation": selected["Recommendation"],
                        "Mitigation_Action": mitigation_action.strip(),
                        "Evidence_Files": "", "Approval_Status": "Approved",
                        "Execution_Status": "Not Started",
                        "Verification_Status": "Not Verified",
                        "Created_At": now_text(), "Approved_At": now_text(),
                        "Execution_Started_At": "", "Execution_Completed_At": "",
                        "Verified_At": "",
                        "Reviewer_Notes": f"{reviewer}: {reviewer_note}"
                    }
                    mitigation = pd.concat([mitigation, pd.DataFrame([rec])], ignore_index=True)
                    write_csv(mitigation, MITIGATION_FILE, MITIGATION_COLUMNS)
                    audit("Mitigation Approved", selected["Task"], details=mitigation_action.strip(), outcome="Approved", actor=reviewer)
                    st.success("Mitigation approved and added to the execution tracker.")
                    st.rerun()

    # Only records with a real ID and explicit approval can appear in the tracker.
    approved_mitigations = mitigation[
        (mitigation["Mitigation_ID"].astype(str).str.strip() != "")
        & (mitigation["Approval_Status"].astype(str).str.strip().str.lower() == "approved")
    ].copy()
    if not approved_mitigations.empty:
        st.markdown("#### Execution tracker")
        tracker_cols = [
            "Mitigation_ID", "Risk_ID", "Task", "Owner", "Recommendation",
            "Mitigation_Action", "Approval_Status", "Execution_Status", "Verification_Status"
        ]
        st.dataframe(approved_mitigations[tracker_cols], use_container_width=True, hide_index=True)

        st.markdown("#### Attach mitigation evidence")
        evidence_mid = st.selectbox(
            "Select approved mitigation",
            approved_mitigations["Mitigation_ID"].tolist(),
            key="risk_evidence_mitigation"
        )
        evidence_files = st.file_uploader(
            "Choose evidence files (any file format; multiple files allowed)",
            accept_multiple_files=True,
            key=f"risk_evidence_upload_{evidence_mid}"
        )
        if st.button("Save mitigation evidence", key="save_risk_evidence"):
            if not evidence_files:
                st.warning("Choose at least one file.")
            else:
                os.makedirs(RISK_EVIDENCE_DIR, exist_ok=True)
                saved_names = []
                for uploaded in evidence_files:
                    safe_name = re.sub(r"[^A-Za-z0-9._-]", "_", os.path.basename(uploaded.name))
                    stored_name = f"{evidence_mid}_{uuid.uuid4().hex[:8]}_{safe_name}"
                    stored_path = os.path.join(RISK_EVIDENCE_DIR, stored_name)
                    with open(stored_path, "wb") as file_handle:
                        file_handle.write(uploaded.getbuffer())
                    saved_names.append(stored_name)
                ix = mitigation.index[mitigation["Mitigation_ID"] == evidence_mid][0]
                previous = str(mitigation.loc[ix, "Evidence_Files"]).strip()
                mitigation.loc[ix, "Evidence_Files"] = ";".join(filter(None, [previous, *saved_names]))
                write_csv(mitigation, MITIGATION_FILE, MITIGATION_COLUMNS)
                audit("Mitigation Evidence Uploaded", evidence_mid, details=", ".join(saved_names))
                st.success("Evidence saved. Files are stored locally and will remain after restarting the app.")
                st.rerun()

        mid = st.selectbox("Mitigation to update", approved_mitigations["Mitigation_ID"].tolist(), key="mit_update")
        ix = mitigation.index[mitigation["Mitigation_ID"] == mid][0]
        record = mitigation.loc[ix]
        saved_evidence = [name for name in str(record["Evidence_Files"]).split(";") if name.strip()]
        if saved_evidence:
            st.markdown("**Saved evidence files**")
            for saved_name in saved_evidence:
                saved_path = os.path.join(RISK_EVIDENCE_DIR, os.path.basename(saved_name))
                if os.path.isfile(saved_path):
                    with open(saved_path, "rb") as file_handle:
                        st.download_button(
                            f"Download: {saved_name}",
                            file_handle.read(),
                            file_name=saved_name,
                            key=f"download_risk_evidence_{mid}_{saved_name}"
                        )
        exec_note = st.text_area("Execution / verification evidence", key="mit_exec_note")
        a, b, c = st.columns(3)
        with a:
            if st.button("Start execution", disabled=record["Execution_Status"] != "Not Started", key="mit_start"):
                mitigation.loc[ix, ["Execution_Status", "Execution_Started_At"]] = ["In Progress", now_text()]
                mitigation.loc[ix, "Reviewer_Notes"] = str(record["Reviewer_Notes"]) + "\nStarted: " + exec_note
                write_csv(mitigation, MITIGATION_FILE, MITIGATION_COLUMNS)
                audit("Mitigation Execution Started", record["Task"], details=exec_note)
                st.rerun()
        with b:
            if st.button("Complete execution", disabled=record["Execution_Status"] != "In Progress", key="mit_complete"):
                mitigation.loc[ix, ["Execution_Status", "Execution_Completed_At"]] = ["Completed", now_text()]
                mitigation.loc[ix, "Reviewer_Notes"] = str(record["Reviewer_Notes"]) + "\nCompleted: " + exec_note
                write_csv(mitigation, MITIGATION_FILE, MITIGATION_COLUMNS)
                audit("Mitigation Execution Completed", record["Task"], details=exec_note)
                st.rerun()
        with c:
            if st.button("Verify effective", disabled=record["Execution_Status"] != "Completed" or record["Verification_Status"] in ["Verified", "Ineffective"], key="mit_verify"):
                if not exec_note.strip():
                    st.warning("Enter evidence before verification.")
                else:
                    mitigation.loc[ix, ["Verification_Status", "Verified_At"]] = ["Verified", now_text()]
                    mitigation.loc[ix, "Reviewer_Notes"] = str(record["Reviewer_Notes"]) + "\nVerified: " + exec_note
                    write_csv(mitigation, MITIGATION_FILE, MITIGATION_COLUMNS)
                    audit("Mitigation Verified", record["Task"], details=exec_note)
                    st.rerun()
    else:
        st.info("No approved mitigation actions yet. Approve a mitigation above to create the first execution tracker entry.")

# ================================ AUDIT ================================
def audit_readable_value(value):
    """Render stored JSON snapshots as readable field/value text."""
    raw = "" if value is None else str(value).strip()
    if not raw:
        return "—"
    try:
        parsed = json.loads(raw)
    except (TypeError, ValueError):
        return raw
    if isinstance(parsed, dict):
        if not parsed:
            return "—"
        return "\n".join(
            f"{str(key).replace('_', ' ')}: {json.dumps(val, ensure_ascii=False, default=str) if isinstance(val, (dict, list)) else str(val)}"
            for key, val in parsed.items()
        )
    if isinstance(parsed, list):
        return "\n".join(
            f"{index + 1}. {json.dumps(item, ensure_ascii=False, default=str)}"
            for index, item in enumerate(parsed)
        )
    return str(parsed)

with tab_audit:
    st.subheader("Audit log & change history")
    st.caption("Each recorded event includes who performed it, the previous value, the new value and the outcome wherever applicable. System-generated events are attributed to Project Control Tower; approval events show the reviewer when a reviewer name is entered.")
    log=read_csv(AUDIT_FILE,AUDIT_COLUMNS)
    if log.empty:
        st.info("No audit events yet. Changes and approvals will appear here.")
    else:
        filter_event=st.multiselect("Filter event type",sorted(log["Event"].unique().tolist()),default=sorted(log["Event"].unique().tolist()))
        filtered=log[log["Event"].isin(filter_event)].sort_values("Timestamp",ascending=False).copy()
        # Existing audit data is preserved. Empty historical Details are explained in the display only.
        filtered["Before"] = filtered["Before"].apply(audit_readable_value)
        filtered["After"] = filtered["After"].apply(audit_readable_value)
        filtered["Details"] = filtered["Details"].apply(
            lambda value: str(value).strip() if str(value).strip() else "No additional details were entered for this event."
        )
        filtered = filtered.rename(columns={"Actor": "User / Reviewer"})
        st.dataframe(
            filtered,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Before": st.column_config.TextColumn("Before", width="large"),
                "After": st.column_config.TextColumn("After", width="large"),
                "Details": st.column_config.TextColumn("Details", width="large"),
                "User / Reviewer": st.column_config.TextColumn("User / Reviewer", width="medium"),
            }
        )
        st.download_button("Download full audit history",csv_download_bytes(log),"audit_log.csv","text/csv",key="download_audit_history")
        st.download_button(
            "Download full audit history (Excel)",
            excel_download_bytes(log, "Audit History"),
            "audit_log.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_audit_history_excel"
        )

# ================================= REPORTS ================================
with tab_reports:
    from io import BytesIO
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
        REPORTLAB_AVAILABLE = True
    except ImportError:
        REPORTLAB_AVAILABLE = False

    st.subheader("Executive project report")

    # Read the latest persisted records so the report reflects saved status,
    # approvals, execution updates, testing checklist and audit events.
    report_risk_status = read_csv(RISK_STATUS_FILE, RISK_STATUS_COLUMNS)
    report_mitigation = read_csv(MITIGATION_FILE, MITIGATION_COLUMNS)
    report_testing = read_csv(TESTING_FILE, TESTING_COLUMNS)
    report_audit = read_csv(AUDIT_FILE, AUDIT_COLUMNS)

    report_risks = risks.copy()
    if not report_risks.empty:
        status_lookup = dict(zip(report_risk_status["Risk_ID"], report_risk_status["Status"]))
        report_risks["Risk Status"] = report_risks["Risk_ID"].map(status_lookup).fillna("Open")
        report_risks["Priority"] = report_risks["Severity"].map(
            {"Critical": 1, "High": 2, "Medium": 3, "Low": 4}
        ).fillna(5).astype(int)
        report_risks = report_risks.sort_values(["Priority", "Score"], ascending=[True, False])
        report_risks.insert(0, "Priority Rank", range(1, len(report_risks) + 1))

    report_approved_mitigations = report_mitigation[
        (report_mitigation["Mitigation_ID"].astype(str).str.strip() != "")
        & (report_mitigation["Approval_Status"].astype(str).str.strip().str.lower() == "approved")
    ].copy()

    # Count only proposals that are explicitly awaiting a reviewer decision.
    # "Approved & Applied" is a completed decision, not a pending approval.
    report_approval_queue = read_csv(APPROVAL_FILE, APPROVAL_COLUMNS)
    approval_status_normalized = (
        report_approval_queue["Status"].fillna("").astype(str).str.strip().str.lower()
    )
    report_pending_approvals = report_approval_queue[
        approval_status_normalized.isin(["pending approval", "pending"])
    ].copy()

    report = {
        "Project": project_name,
        "Project Lead": project_lead,
        "Report Date": now_text(),
        "Project Health": health,
        "Total Tasks": total,
        "Completed": done,
        "Open": open_count,
        "Average Progress": round(avg, 1),
        "High Risk Tasks": high_count,
        "Overdue Tasks": overdue_count,
        "Top Attention Items": view[view["Risk"].isin(["High", "Medium"])][["Task", "Owner", "Risk", "Schedule"]].to_dict("records") if not view.empty else [],
        "Risk Register": report_risks.drop(columns=["Priority"], errors="ignore").to_dict("records") if not report_risks.empty else [],
        "Risk Status Summary": report_risk_status.to_dict("records"),
        "Approved Mitigations": report_approved_mitigations.to_dict("records"),
        "Testing & Quality": report_testing.to_dict("records"),
        "Pending Approvals": report_pending_approvals.to_dict("records"),
    }

    st.markdown(f"""
    <div class="metric-card" style="margin:10px 0 14px 0;padding:20px 22px;">
      <div class="metric-label">EXECUTIVE PROJECT SUMMARY</div>
      <div style="font-size:1.35rem;font-weight:700;color:#f5f7ff;margin:8px 0 4px 0;">{html.escape(str(project_name))}</div>
      <div style="color:#aebdd8;font-size:.86rem;">Project lead: {html.escape(str(project_lead))} &nbsp; • &nbsp; Report date: {html.escape(str(report['Report Date']))}</div>
      <div style="margin-top:14px;"><span class="status-pill">{html.escape(str(health))}</span></div>
    </div>
    """, unsafe_allow_html=True)
    r1,r2,r3,r4,r5 = st.columns(5)
    for col, label, value in [
        (r1,"TOTAL TASKS",total),(r2,"COMPLETED",done),(r3,"OPEN",open_count),
        (r4,"AVERAGE PROGRESS",f"{avg:.1f}%"),(r5,"HIGH-RISK TASKS",high_count)]:
        with col:
            st.markdown(f'<div class="metric-card"><div class="metric-label">{label}</div><div class="metric-value">{value}</div></div>',unsafe_allow_html=True)

    st.markdown("### Management attention")
    attention_report = report["Top Attention Items"]
    if attention_report:
        attention_df = pd.DataFrame(attention_report).rename(columns={"Risk":"Risk level","Schedule":"Schedule signal"})
        st.dataframe(attention_df,use_container_width=True,hide_index=True)
    else:
        st.success("No high- or medium-risk tasks currently require attention.")
    st.caption(f"Overdue tasks: {overdue_count}. Completed tasks are excluded from overdue counts.")

    st.markdown("### Risk prioritisation and status")
    if report_risks.empty:
        st.info("No risks are currently recorded.")
    else:
        risk_display_cols = [c for c in ["Priority Rank", "Risk_ID", "Task", "Owner", "Score", "Severity", "Schedule", "Risk Status"] if c in report_risks.columns]
        st.dataframe(report_risks[risk_display_cols], use_container_width=True, hide_index=True)

    st.markdown("### Mitigation approval and execution")
    if report_approved_mitigations.empty:
        st.info("No mitigation actions have been approved yet. Proposed/unapproved actions are not included as approved execution work.")
    else:
        mitigation_display_cols = [c for c in ["Mitigation_ID", "Risk_ID", "Task", "Owner", "Mitigation_Action", "Approval_Status", "Execution_Status", "Verification_Status"] if c in report_approved_mitigations.columns]
        st.dataframe(report_approved_mitigations[mitigation_display_cols], use_container_width=True, hide_index=True)

    st.markdown("### Testing and quality")
    if report_testing.empty:
        st.info("No testing checklist records are available.")
    else:
        st.dataframe(report_testing, use_container_width=True, hide_index=True)

    st.markdown("### Decisions and next steps")
    pending_approvals = report["Pending Approvals"]
    if pending_approvals:
        st.warning(f"{len(pending_approvals)} approval decision(s) are still pending. Review them in Approval Centre.")
    else:
        st.success("No pending approval decisions are recorded.")
    not_started_or_active = report_approved_mitigations[
        ~report_approved_mitigations["Execution_Status"].astype(str).str.lower().isin(["completed", "complete"])
    ] if not report_approved_mitigations.empty else report_approved_mitigations
    if not not_started_or_active.empty:
        st.write(f"- Follow up {len(not_started_or_active)} approved mitigation action(s) that are not marked completed.")
    if not report_risks.empty and (report_risks["Risk Status"].astype(str).str.lower().isin(["open", "under monitoring", "in progress"])).any():
        st.write("- Review open / monitored risks and update their status after mitigation progress or new evidence.")
    if not report_testing.empty and (report_testing["Status"].astype(str).str.lower() != "completed").any():
        st.write("- Follow up testing checklist items that are not marked Completed.")
    if not pending_approvals and not_started_or_active.empty and (report_testing.empty or (report_testing["Status"].astype(str).str.lower() == "completed").all()):
        st.write("- No outstanding next-step items were identified from the current approval, mitigation and testing records.")

    if st.button("Generate AI executive narrative",key="exec_report"):
        prompt=f"Write a concise executive PMO report for {project_name}. Use only these facts:\n{json.dumps(report,default=str)}\nInclude status, achievements, exceptions, decisions needed and next steps. Do not invent facts."
        st.session_state.executive_report=ask_ai(prompt) or local_agent_report("Reporting",view,risks)
    if st.session_state.get("executive_report"):
        st.markdown(st.session_state.executive_report)

    # Build a readable PDF executive report (instead of making JSON the primary snapshot).
    def make_report_pdf():
        buffer = BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=landscape(A4), rightMargin=14*mm, leftMargin=14*mm, topMargin=13*mm, bottomMargin=13*mm)
        styles = getSampleStyleSheet()
        styles.add(ParagraphStyle(name="SmallCell", parent=styles["BodyText"], fontSize=7, leading=9))
        story = [Paragraph("Executive Project Report", styles["Title"]),
                 Paragraph(f"<b>Project:</b> {html.escape(str(project_name))} &nbsp;&nbsp; <b>Project Lead:</b> {html.escape(str(project_lead))}", styles["BodyText"]),
                 Paragraph(f"<b>Report date:</b> {html.escape(str(report['Report Date']))} &nbsp;&nbsp; <b>Project health:</b> {html.escape(str(health))}", styles["BodyText"]), Spacer(1, 8)]
        summary_rows = [["Total Tasks", "Completed", "Open", "Average Progress", "High-Risk Tasks", "Overdue Tasks"],
                        [str(total), str(done), str(open_count), f"{avg:.1f}%", str(high_count), str(overdue_count)]]
        t = Table(summary_rows, repeatRows=1)
        t.setStyle(TableStyle([("BACKGROUND", (0,0),(-1,0), colors.HexColor("#243653")), ("TEXTCOLOR",(0,0),(-1,0),colors.white), ("GRID",(0,0),(-1,-1),.4,colors.grey), ("PADDING",(0,0),(-1,-1),6)]))
        story += [t, Spacer(1, 10)]
        def add_section(title, frame, columns):
            story.append(Paragraph(title, styles["Heading2"]))
            if frame is None or frame.empty:
                story.append(Paragraph("No records available.", styles["BodyText"]))
                story.append(Spacer(1, 6))
                return
            cols = [c for c in columns if c in frame.columns]
            rows = [[Paragraph(f"<b>{html.escape(str(c))}</b>", styles["SmallCell"]) for c in cols]]
            for _, rec in frame[cols].fillna("").iterrows():
                rows.append([Paragraph(html.escape(str(rec[c]))[:500], styles["SmallCell"]) for c in cols])
            widths = [doc.width / max(1, len(cols))] * len(cols)
            table = Table(rows, colWidths=widths, repeatRows=1, hAlign="LEFT")
            table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#243653")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.35,colors.grey),("VALIGN",(0,0),(-1,-1),"TOP"),("PADDING",(0,0),(-1,-1),4)]))
            story.extend([table, Spacer(1, 8)])
        add_section("Management attention", pd.DataFrame(attention_report), ["Task", "Owner", "Risk", "Schedule"])
        add_section("Risk prioritisation and status", report_risks, ["Priority Rank", "Risk_ID", "Task", "Owner", "Score", "Severity", "Schedule", "Risk Status"])
        add_section("Approved mitigation actions", report_approved_mitigations, ["Mitigation_ID", "Risk_ID", "Task", "Owner", "Mitigation_Action", "Approval_Status", "Execution_Status", "Verification_Status"])
        add_section("Testing and quality checklist", report_testing, ["Checklist_ID", "Checklist_Item", "Status", "Owner", "Target_Date", "Comments_or_Blocker"])
        add_section("Audit history (latest 30 events)", report_audit.sort_values("Timestamp", ascending=False).head(30), ["Timestamp", "Event", "Entity", "Details", "Actor", "Outcome"])
        doc.build(story)
        return buffer.getvalue()

    if REPORTLAB_AVAILABLE:
        pdf_bytes = make_report_pdf()
        st.download_button("Download executive report (PDF)", pdf_bytes, "executive_project_report.pdf", "application/pdf", key="download_executive_pdf")
    else:
        st.warning("PDF export requires ReportLab. Install it once using: pip install reportlab")

   
    st.markdown("### Excel downloads")
    st.caption("The complete PMO workbook is a separate multi-sheet Excel file. Individual Excel registers are also available below.")

    # One Excel workbook containing the main PMO report registers.
    excel_buffer = BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        export_sheets = [
            (pd.DataFrame([{"Project": project_name, "Project Lead": project_lead, "Report Date": report["Report Date"], "Project Health": health,
                            "Total Tasks": total, "Completed": done, "Open": open_count, "Average Progress (%)": round(avg,1),
                            "High Risk Tasks": high_count, "Overdue Tasks": overdue_count}]), "Executive Summary"),
            (view, "Task Register"),
            (report_risks.drop(columns=["Priority"], errors="ignore"), "Risk Register"),
            (report_risk_status, "Risk Status"),
            (report_mitigation, "Mitigation Tracker"),
            (report_testing, "Testing Quality"),
            (report_audit, "Audit History"),
            (read_csv(APPROVAL_FILE, APPROVAL_COLUMNS), "Approval History"),
        ]
        for sheet_frame, sheet_name in export_sheets:
            readable_export_frame(sheet_frame).to_excel(writer, sheet_name=sheet_name, index=False)
            _format_excel_sheet(writer.sheets[sheet_name])
    st.download_button("Download complete PMO report (Excel)", excel_buffer.getvalue(), "complete_pmo_report.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="download_complete_pmo_excel")

    st.markdown("#### Individual Excel registers")
    st.download_button("Download task register (Excel)", excel_download_bytes(view, "Task Register"), "project_data.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="download_tasks_reports_excel")
    st.download_button("Download risk register (Excel)", excel_download_bytes(report_risks.drop(columns=["Priority"], errors="ignore"), "Risk Register"), "risk_register.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="download_risk_register_report_excel")
    st.download_button("Download mitigation tracker (Excel)", excel_download_bytes(report_mitigation, "Mitigation Tracker"), "mitigation_actions.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="download_mitigation_report_excel")
    st.download_button("Download testing checklist (Excel)", excel_download_bytes(report_testing, "Testing Quality"), "testing_quality.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="download_testing_report_excel")
    st.download_button("Download audit history (Excel)", excel_download_bytes(report_audit, "Audit History"), "audit_log.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="download_audit_report_excel")

st.markdown("---")
st.markdown('<div class="small-muted">AI Project Control Tower • Human-in-the-loop PMO demonstration • Local CSV persistence • No external project system is modified</div>',unsafe_allow_html=True)
