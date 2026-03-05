import streamlit as st
import time
import os
import base64
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime

# -------------------------
# Internal SOP Viewer Logic
# -------------------------
def render_sop_standalone():
    """Renders the premium SOP document using the full Streamlit page width."""
    st.set_page_config(page_title="SOP-QA-DEV-10 Viewer", layout="wide")
    
    current_dir = os.path.dirname(os.path.abspath(__file__))
    sop_path = os.path.join(current_dir, "static", "sop_technical.html")
    
    try:
        with open(sop_path, "r", encoding="utf-8") as f:
            sop_html = f.read()
        
        # We use a large height to ensure the document is fully visible
        # or we could use st.markdown with unsafe_allow_html but components.html is safer for full docs
        st.components.v1.html(sop_html, height=1200, scrolling=True)
    except Exception as e:
        st.error(f"Failed to load SOP document: {e}")
    st.stop()

# Check for internal routing via query parameters
if "view_sop" in st.query_params:
    render_sop_standalone()

# -------------------------
# Hardcoded system data (exact values from the brief)
# -------------------------
SCENARIOS = [
    {
        "type": "pH",
        "process_step": "Buffer Preparation",
        "target": "7.0 ± 0.2",
        "equipment_id": "EQ-PH-102",
        "instrument": "pH Meter #PH-102",
        "observed_val": "6.5",
        "specification": "6.8 – 7.2",
        "severity": "Major",
        "root_cause": "pH probe calibration drift",
        "impact": "Potential product quality risk",
        "immediate_action": ["Hold batch", "Re-calibrate pH probe"],
        "operator_mes": "OP-042",
        "operator_lims": "QA-LAB-01",
        "detection_point": "Final Buffer Check",
        "deviation_id": "DEV-PH-001"
    },
    {
        "type": "Temperature",
        "process_step": "Bioreactor Incubation",
        "target": "37.0 ± 0.5 °C",
        "equipment_id": "BIO-STR-505",
        "instrument": "Temp Sensor #TS-505",
        "observed_val": "38.2 °C",
        "specification": "36.5 – 37.5 °C",
        "severity": "Critical",
        "root_cause": "Cooling jacket valve malfunction",
        "impact": "Cell viability and yield degradation",
        "immediate_action": ["Engage secondary cooling", "Isolate reactor"],
        "operator_mes": "OP-118",
        "operator_lims": "QA-BIO-05",
        "detection_point": "In-process Monitoring",
        "deviation_id": "DEV-TEMP-002"
    },
    {
        "type": "Conductivity",
        "process_step": "Column Equilibration",
        "target": "12.0 ± 1.0 mS/cm",
        "equipment_id": "CHROM-COL-01",
        "instrument": "Cond Sensor #CS-01",
        "observed_val": "14.5 mS/cm",
        "specification": "11.0 – 13.0 mS/cm",
        "severity": "Moderate",
        "root_cause": "Buffer salt concentration error",
        "impact": "Protein binding efficiency risk",
        "immediate_action": ["Stop flow", "Verify buffer concentration"],
        "operator_mes": "OP-099",
        "operator_lims": "QA-CHEM-12",
        "detection_point": "Column Inlet Check",
        "deviation_id": "DEV-COND-003"
    }
]

# Initialize Status if not present
for s in SCENARIOS:
    if "Status" not in s: s["Status"] = "To-do"

def generate_deviation_docx(dev, doc_data):
    """Generates a professional .docx file in the /investigationdocs folder."""
    doc = Document()
    
    # Header Table (DevMgt style)
    header_table = doc.add_table(rows=3, cols=3)
    header_table.style = 'Table Grid'
    
    # Row 1
    cell = header_table.cell(0, 0)
    cell.text = "DevMgt (Advanced)"
    cell.paragraphs[0].runs[0].bold = True
    
    cell = header_table.cell(0, 1)
    cell.text = "Template - CAPA form"
    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    cell = header_table.cell(0, 2)
    cell.text = f"Document no.: {dev.get('Batch ID', 'N/A')}\nVersion: 1.0"
    
    # Row 2
    header_table.cell(1, 0).text = f"Owner: {doc_data.get('Owner', 'N/A')}\nDate: {doc_data.get('Date', 'N/A')}"
    header_table.cell(1, 1).text = f"Approved by: {doc_data.get('Approver', 'N/A')}\nDate: {doc_data.get('AppDate', 'N/A')}"
    header_table.cell(1, 2).text = f"Effective date:\n{doc_data.get('EffectiveDate', 'N/A')}"
    
    doc.add_paragraph() # Spacer
    
    # Title
    title = doc.add_heading('Input for Corrective/Preventive action', level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Input Table
    input_table = doc.add_table(rows=2, cols=2)
    input_table.style = 'Table Grid'
    input_table.cell(0, 0).text = f"Notified Body: [ ]\nComplaints: [ ]\nOther: [X] {doc_data.get('OtherInfo', '')}"
    input_table.cell(0, 1).text = f"Ref: {dev.get('Deviation ID', 'N/A')}\nDate: {datetime.now().strftime('%Y-%m-%d')}"
    
    cell = input_table.cell(1, 0).merge(input_table.cell(1, 1))
    cell.text = f"Description of issue triggering the CAPA:\n{dev.get('root_cause', 'N/A')}"
    
    doc.add_paragraph()
    
    doc.add_heading('Summary Scope', level=2)
    scope_p = doc.add_paragraph(f"CAPA Scope: {doc_data.get('Scope', 'N/A')}")
    
    # Detail Section
    doc.add_heading('1.0 Event Description', level=2)
    doc.add_paragraph(doc_data.get('DetailedDescription', 'N/A'))
    
    doc.add_heading('2.0 Immediate Actions / Correction', level=2)
    doc.add_paragraph(doc_data.get('ImmediateActions', 'N/A'))

    doc.add_heading('3.0 Investigation & Analysis', level=2)
    doc.add_paragraph(f"Equipment: {dev.get('Equipment', 'N/A')}")
    doc.add_paragraph(f"Process Step: {dev.get('CPP', 'N/A').split(':')[0]}")
    doc.add_paragraph(f"Confirmed Root Cause: {dev.get('InvestigationData', {}).get('SelectedRootCause', 'N/A')}")
    
    doc.add_heading('4.0 Impact & Risk Assessment', level=2)
    doc.add_paragraph(dev.get('ReportingData', {}).get('Impact', 'N/A'))
    
    doc.add_heading('5.0 Corrective & Preventive Actions (CAPA)', level=2)
    doc.add_paragraph(doc_data.get('CAPAPlan', 'N/A'))

    doc.add_heading('6.0 Batch Disposition', level=2)
    doc.add_paragraph(f"Proposed Disposition: {doc_data.get('Disposition', 'Pending')}")

    # Path
    filename = f"DevMgt_Record_{dev.get('Deviation ID', 'DEV')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    save_path = os.path.join("investigationdocs", filename)
    
    # Create dir if not exists (redundant but safe)
    if not os.path.exists("investigationdocs"):
        os.makedirs("investigationdocs")
        
    doc.save(save_path)
    return save_path

# Ordered flow steps (for internal tracking)
FLOW_ORDER = [
    "MES",
    "LIMS",
    "Deviation Detection",
    "Operator Assessment",
    "Root Cause & Impact",
    "QMS Analytics",
]

def render_document_preview_html(dev, doc_data):
    """Generates high-fidelity HTML preview of the deviation record."""
    nature = dev.get("ReportingData", {}).get("Nature", "N/A")
    impact = dev.get("ReportingData", {}).get("Impact", "N/A")
    investigation = "N/A"
    if "InvestigationData" in dev:
        inv = dev["InvestigationData"]
        investigation = f"Confirmed Root Cause: {inv.get('SelectedRootCause', 'Pending')}"
        
    html = f"""<div style="font-family: 'Inter', sans-serif; border: 1px solid #e2e8f0; padding: 30px; border-radius: 8px; background: white; color: #1e293b; line-height: 1.6;">
<div style="display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #3b82f6; padding-bottom: 15px; margin-bottom: 25px;">
<div style="font-size: 1.5rem; font-weight: 800; color: #1e3a8a;">DevMgt</div>
<div style="text-align: right;">
<div style="font-size: 1.2rem; font-weight: 700; color: #334155;">DEVIATION RECORD</div>
<div style="font-size: 0.8rem; color: #64748b;">Form ID: QMS-DEV-{dev['Batch ID']}</div>
</div>
</div>
<table style="width: 100%; border-collapse: collapse; margin-bottom: 25px; font-size: 0.9rem;">
<tr style="background: #f8fafc;">
<td style="padding: 8px; border: 1px solid #e2e8f0; font-weight: 700; width: 25%;">Deviation ID</td>
<td style="padding: 8px; border: 1px solid #e2e8f0; width: 25%;">{dev.get('Deviation ID', 'N/A')}</td>
<td style="padding: 8px; border: 1px solid #e2e8f0; font-weight: 700; width: 25%;">Date of Report</td>
<td style="padding: 8px; border: 1px solid #e2e8f0; width: 25%;">{doc_data.get('Date', 'N/A')}</td>
</tr>
<tr>
<td style="padding: 8px; border: 1px solid #e2e8f0; font-weight: 700;">Batch Number</td>
<td style="padding: 8px; border: 1px solid #e2e8f0;">{dev['Batch ID']}</td>
<td style="padding: 8px; border: 1px solid #e2e8f0; font-weight: 700;">Owner / Initiator</td>
<td style="padding: 8px; border: 1px solid #e2e8f0;">{doc_data.get('Owner', 'N/A')}</td>
</tr>
<tr style="background: #f8fafc;">
<td style="padding: 8px; border: 1px solid #e2e8f0; font-weight: 700;">Process Step</td>
<td style="padding: 8px; border: 1px solid #e2e8f0;">{dev.get('CPP', 'N/A').split(':')[0]}</td>
<td style="padding: 8px; border: 1px solid #e2e8f0; font-weight: 700;">Approver</td>
<td style="padding: 8px; border: 1px solid #e2e8f0;">{doc_data.get('Approver', 'N/A')}</td>
</tr>
</table>
<div style="margin-bottom: 20px;">
<div style="font-weight: 700; color: #1e3a8a; border-left: 4px solid #3b82f6; padding-left: 10px; margin-bottom: 10px; background: #eff6ff; padding-top: 5px; padding-bottom: 5px;">1.0 DEVIATION DESCRIPTION</div>
<div style="padding: 10px; border: 1px solid #f1f5f9; border-radius: 4px; background: #fdfdfd;">{doc_data.get('DetailedDescription', nature)}</div>
</div>
<div style="margin-bottom: 20px;">
<div style="font-weight: 700; color: #1e3a8a; border-left: 4px solid #3b82f6; padding-left: 10px; margin-bottom: 10px; background: #eff6ff; padding-top: 5px; padding-bottom: 5px;">2.0 INVESTIGATION FINDINGS</div>
<div style="padding: 10px; border: 1px solid #f1f5f9; border-radius: 4px; background: #fdfdfd;">{investigation}</div>
</div>
<div style="margin-bottom: 20px;">
<div style="font-weight: 700; color: #1e3a8a; border-left: 4px solid #3b82f6; padding-left: 10px; margin-bottom: 10px; background: #eff6ff; padding-top: 5px; padding-bottom: 5px;">3.0 IMPACT ASSESSMENT</div>
<div style="padding: 10px; border: 1px solid #f1f5f9; border-radius: 4px; background: #fdfdfd;">{impact}</div>
</div>
<div style="margin-bottom: 20px;">
<div style="font-weight: 700; color: #1e3a8a; border-left: 4px solid #3b82f6; padding-left: 10px; margin-bottom: 10px; background: #eff6ff; padding-top: 5px; padding-bottom: 5px;">4.0 CAPA PLAN</div>
<div style="padding: 10px; border: 1px solid #f1f5f9; border-radius: 4px; background: #fefce8; border-color: #fef08a;">{doc_data.get('CAPAPlan', 'N/A')}</div>
</div>
<div style="font-size: 0.75rem; color: #94a3b8; text-align: center; margin-top: 30px; border-top: 1px dashed #e2e8f0; padding-top: 10px;">
Electronically generated by DevMgt Advanced Deviation Management. System Version: 3.0.0
</div>
</div>"""
    return html

# -------------------------
# UI helpers
# -------------------------
def init_state():
    """Initialize session state used to control flow progression."""
    if "role" not in st.session_state:
        st.session_state.role = "QA Lead"  # Default role
    if "screen" not in st.session_state:
        if st.session_state.role in ["QA Lead", "Quality Investigator"]:
            st.session_state.screen = "Deviation Management"
    if "step" not in st.session_state:
        st.session_state.step = 0  # how many systems are revealed (0..len(FLOW_ORDER))
    if "log" not in st.session_state:
        st.session_state.log = []
    # flag used to display a deviation alert in MES when LIMS reports OOS
    if "show_deviation_alert" not in st.session_state:
        st.session_state.show_deviation_alert = False
    # helper to request a programmatic screen change on next render
    if "screen_override" not in st.session_state:
        st.session_state.screen_override = None
    if "lims_queue" not in st.session_state:
        st.session_state.lims_queue = []
    
    # NEW: Persistent audit trail and batch counter
    if "audit_trail" not in st.session_state:
        st.session_state.audit_trail = [
            {
                "batch_id": "N/A",
                "time": "09:00", 
                "event": "System Initialization", 
                "operator": "SYS-INIT",
                "cpp": "N/A",
                "equipment": "MES-SRV-01",
                "status": "SUCCESS",
                "deviation": False,
                "acknowledged": False
            }
        ]
    if "batch_counter" not in st.session_state:
        st.session_state.batch_counter = 1
    
    # NEW: Acknowledged deviations storage
    if "acknowledged_deviations" not in st.session_state:
        st.session_state.acknowledged_deviations = []
    if "current_view_dev" not in st.session_state:
        st.session_state.current_view_dev = None
    if "current_view_role" not in st.session_state:
        st.session_state.current_view_role = None

    # NEW: Scenario tracking
    if "current_scenario" not in st.session_state:
        st.session_state.current_scenario = SCENARIOS[0]
        
    if "show_preview" not in st.session_state:
        st.session_state.show_preview = False
        
    # Safety Check: Ensure existing acknowledged deviations have 'Deviation ID'
    for s in st.session_state.acknowledged_deviations:
        if "Deviation ID" not in s:
            s["Deviation ID"] = s.get("Batch ID", "N/A").replace("BATCH", "DEV")

def badge(text: str, color: str = "#ddd"):
    """Small inline colored badge using markup (returns HTML)."""
    return f'<span style="background:{color};color:white;padding:4px 8px;border-radius:6px;font-size:12px;">{text}</span>'

# -------------------------
# Panel rendering functions (modular)
# -------------------------

def mes_panel(visible: bool):
    """Render MES panel with KPIs and process timeline to mimic MES UI.
    Recent events rendered as rows with an Action column to acknowledge deviations.
    Acknowledge button opens a modal with details and confirm/cancel actions.
    """
    scenario = st.session_state.current_scenario
    with st.expander("MES — Manufacturing Execution System ⚙️", expanded=visible):
        st.markdown('<div class="mes-card">', unsafe_allow_html=True)
        # Top row: batch overview and equipment KPI
        col1, col2 = st.columns([3, 1])
        with col1:
            st.markdown(f"""
                <div style='margin-bottom: 20px;'>
                    <h3 style='margin: 0; font-size: 1.5rem;'>Batch Overview</h3>
                    <p style='color: var(--text-muted); font-size: 0.9rem;'>Current active pharmaceutical production run</p>
                </div>
            """, unsafe_allow_html=True)
            current_batch_id = f"BATCH-2026-{st.session_state.batch_counter:03d}"
            
            # Info Grid
            ic1, ic2, ic3 = st.columns(3)
            with ic1: st.markdown(f"<p style='color: var(--text-muted); font-size: 0.75rem; margin-bottom: 2px;'>BATCH ID</p><p style='font-weight: 700; color: #1e293b;'>{current_batch_id}</p>", unsafe_allow_html=True)
            with ic2: st.markdown(f"<p style='color: var(--text-muted); font-size: 0.75rem; margin-bottom: 2px;'>PROCESS STEP</p><p style='font-weight: 700; color: #1e293b;'>{scenario['process_step']}</p>", unsafe_allow_html=True)
            with ic3: st.markdown(f"<p style='color: var(--text-muted); font-size: 0.75rem; margin-bottom: 2px;'>TARGET {scenario['type']}</p><p style='font-weight: 700; color: #1e293b;'>{scenario['target']}</p>", unsafe_allow_html=True)

            # Modern timeline tracker
            st.markdown("<div style='margin-top: 25px; margin-bottom: 10px; font-weight: 600; font-size: 0.85rem; color: var(--text-muted);'>PROCESS TIMELINE</div>", unsafe_allow_html=True)
            steps = ["Raw Materials", "Mixing", "Buffer Preparation", "Final Check"]
            if scenario["process_step"] not in steps:
                steps = ["Pilot Setup", "In-process Monitoring", scenario["process_step"], "Final Review"]
            
            timeline_cols = st.columns(len(steps))
            for i, s in enumerate(steps):
                is_active = s == scenario["process_step"]
                is_done = steps.index(s) < steps.index(scenario.get("process_step", steps[0])) if scenario["process_step"] in steps else False
                color = "#2563eb" if is_active else "#10b981" if is_done else "#94a3b8"
                weight = "700" if is_active else "500"
                timeline_cols[i].markdown(f"<div style='border-top: 3px solid {color}; padding-top: 8px;'><span style='font-size: 0.7rem; color: {color}; font-weight: {weight};'>{s}</span></div>", unsafe_allow_html=True)
                
        with col2:
            st.markdown("<h3 style='margin: 0; font-size: 1.2rem; text-align: center;'>Status</h3>", unsafe_allow_html=True)
            st.markdown(f"""
                <div style='background: white; border: 1px solid #e2e8f0; border-radius: 12px; padding: 20px; text-align: center; margin-top: 15px;'>
                    <p style='color: var(--text-muted); font-size: 0.75rem; margin-bottom: 4px;'>EQUIPMENT ID</p>
                    <p style='font-weight: 800; color: #2563eb; font-size: 1.1rem; margin-bottom: 12px;'>{scenario['equipment_id']}</p>
                    <div class='premium-badge' style='background: #dcfce7; color: #166534;'>
                        <span style='width: 8px; height: 8px; background: #22c55e; border-radius: 50%; display: inline-block;'></span>
                        OPERATIONAL
                    </div>
                </div>
            """, unsafe_allow_html=True)

        st.markdown("---")
        # Recent events table with additional pharmaceutical manufacturing details
        st.markdown("**Recent Events (Audit Trail)**")
        # Use persistent audit trail from session state
        events = st.session_state.audit_trail

        # Header row - adjusted widths for 8 columns
        # [Time, Event, Operator, CPP, Equipment, Status, Deviation, Action]
        cols_spec = [0.8, 2.0, 1.2, 1.2, 1.5, 1.5, 1.0, 1.5]
        hcols = st.columns(cols_spec)
        headers = ["Time", "Event", "Operator", "CPP", "Equipment", "Status", "Deviation", "Action"]
        for col, head in zip(hcols, headers):
            col.markdown(f"**{head}**")

        # Render rows with action buttons
        for idx, ev in enumerate(events):
            c = st.columns(cols_spec)
            c[0].write(ev["time"])
            c[1].write(ev["event"])
            c[2].write(ev["operator"])
            c[3].write(ev["cpp"])
            c[4].write(ev["equipment"])
            
            # Status badge
            stat_color = "#27AE60" # Green
            if "OOS" in ev["status"] or "FAIL" in ev["status"]:
                stat_color = "#EB5757" # Red
            elif "PENDING" in ev["status"]:
                stat_color = "#f2994a" # Orange
            c[5].markdown(badge(ev["status"], stat_color), unsafe_allow_html=True)

            if ev["deviation"]:
                c[6].markdown(badge("YES", "#F2994A"), unsafe_allow_html=True)
                
                # Check if already acknowledged
                if ev.get("acknowledged"):
                    c[7].button("Acknowledged", key=f"ack_done_{idx}", disabled=True)
                else:
                    # Acknowledge button now redirects to Deviation Management screen
                    if c[7].button("Acknowledge", key=f"ack_{idx}"):
                        # Mark as acknowledged
                        ev["acknowledged"] = True
                        # Record the deviation details
                        # Use the deviation_id from the event if it exists, otherwise fallback to current scenario
                        dev_id = ev.get("deviation_id", scenario.get("deviation_id", "N/A"))
                        st.session_state.acknowledged_deviations.append({
                            "Batch ID": ev.get("batch_id", "N/A"),
                            "Deviation ID": dev_id,
                            "Time": ev["time"],
                            "Event": ev["event"],
                            "Operator": ev["operator"],
                            "CPP": ev["cpp"],
                            "Equipment": ev["equipment"],
                            "Deviation Type": ev["status"], # Captures "OOS DETECTED" or similar
                            "Status": "To-do",
                            "Severity": predict_severity(ev["event"]),
                            "WorkflowStep": 2 
                        })
                        st.session_state.screen_override = "Deviation Management"
                        st.rerun()
            else:
                c[6].write("")
                c[7].write("-")

        st.markdown('</div>', unsafe_allow_html=True)



def lims_panel(visible: bool):
    """Render LIMS panel mimicking a lab result dashboard with a prominent OOS indicator.
    This implementation reads the test result from session state ('lims_result') if present so
    the UI reflects the user's action of 'Run Test' in the LIMS screen.
    """
    # Choose the source of the result: session (if test was run) or the current scenario
    scenario = st.session_state.current_scenario
    result = st.session_state.get("lims_result", {
        "Test Type": scenario["type"],
        "Observed": scenario["observed_val"],
        "Specification": scenario["specification"],
        "Result Status": "OOS"
    })

    with st.expander("LIMS — Laboratory Information Management System 🔬", expanded=visible):
        st.markdown('<div class="lims-card">', unsafe_allow_html=True)
        st.markdown(f"""
            <div style='display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 25px;'>
                <div>
                    <h3 style='margin: 0; font-size: 1.5rem;'>Analysis Report</h3>
                    <p style='color: var(--text-muted); font-size: 0.9rem;'>Analytical verification of critical process parameters</p>
                </div>
                <div class='premium-badge' style='background: #fee2e2; color: #991b1b; padding: 8px 16px; font-size: 0.85rem;'>
                    <span style='animation: pulse 2s infinite;'>⚠️</span> OOS DETECTED
                </div>
            </div>
        """, unsafe_allow_html=True)

        col1, col2 = st.columns([2, 1])
        with col1:
            st.markdown(f"""
                <div style='background: #f8fafc; border-radius: 12px; padding: 24px; border: 1px solid #e2e8f0;'>
                    <div style='display: grid; grid-template-columns: 1fr 1fr; gap: 20px;'>
                        <div>
                            <p style='color: var(--text-muted); font-size: 0.75rem; margin-bottom: 4px;'>PARAMETER</p>
                            <p style='font-weight: 700; color: #1e293b; font-size: 1.1rem;'>{scenario['type']}</p>
                        </div>
                        <div>
                            <p style='color: var(--text-muted); font-size: 0.75rem; margin-bottom: 4px;'>OBSERVED VALUE</p>
                            <p style='font-weight: 800; color: #ef4444; font-size: 1.2rem;'>{result['Observed']}</p>
                        </div>
                        <div>
                            <p style='color: var(--text-muted); font-size: 0.75rem; margin-bottom: 4px;'>SPECIFICATION</p>
                            <p style='font-weight: 600; color: #475569;'>{result['Specification']}</p>
                        </div>
                        <div>
                            <p style='color: var(--text-muted); font-size: 0.75rem; margin-bottom: 4px;'>INSTRUMENT</p>
                            <p style='font-weight: 600; color: #475569;'>{scenario['instrument']}</p>
                        </div>
                    </div>
                </div>
            """, unsafe_allow_html=True)

            # Detailed Sample Metadata
            sample = st.session_state.get("lims_sample")
            if sample:
                st.markdown("<br>", unsafe_allow_html=True)
                m1, m2, m3 = st.columns(3)
                with m1: st.write("**Batch ID:**", sample.get("Batch ID"))
                with m2: st.write("**Location:**", sample.get("Equipment ID"))
                with m3: st.write("**Point:**", sample.get("Sample Point"))
        with col2:
            st.markdown("<h4 style='margin-top:0;'>Lab Metadata</h4>", unsafe_allow_html=True)
            st.write("**Operator:**", scenario.get("operator_lims"))
            st.write("**Method:**", "USP <791>")
            st.progress(1.0)
            st.caption("Verification scan complete.")
        st.markdown('</div>', unsafe_allow_html=True)


def detection_panel(visible: bool):
    """Render Deviation Detection panel (kept small and clear)."""
    scenario = st.session_state.current_scenario
    with st.expander("Deviation Detection 🚩", expanded=visible):
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.subheader("Automated Detection")
        st.markdown(badge("Deviation Flag: Raised", "#F2994A"), unsafe_allow_html=True)
        st.write("Trigger: OOS result")
        st.write("Sample Point:", scenario["detection_point"])
        if visible:
            st.warning(f"Automated system raised a deviation based on {scenario['type']} OOS result.")
        st.markdown('</div>', unsafe_allow_html=True)


def operator_assessment_panel(visible: bool):
    """Render Operator Assessment panel (confirms severity and operator notes)."""
    scenario = st.session_state.current_scenario
    with st.expander("Operator Assessment 👩‍🔬", expanded=visible):
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.subheader("Operator / Shift Assessment")
        st.markdown(badge(scenario["severity"], "#B00020"), unsafe_allow_html=True)
        st.write("Deviation Description:", f"{scenario['type']} outside specification") 
        st.write("Equipment:", scenario["equipment_id"]) 
        if visible:
            st.error(f"Operator confirms {scenario['severity']} deviation. Batch may be impacted.")
        st.markdown('</div>', unsafe_allow_html=True)


def root_cause_panel(visible: bool):
    """Render Root Cause & Impact panel with findings and immediate actions."""
    scenario = st.session_state.current_scenario
    with st.expander("Root Cause & Impact Analysis 🧾", expanded=visible):
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.subheader("Investigation Findings")
        st.write("Root Cause:", scenario["root_cause"]) 
        st.write("Impact:", scenario["impact"]) 
        st.write("Immediate Action:")
        for action in scenario["immediate_action"]:
            st.write(f"- {action}")
        if visible:
            st.warning(f"Immediate actions applied: {', '.join(scenario['immediate_action'])}")
        st.markdown('</div>', unsafe_allow_html=True)


def qms_dashboard():
    """Renders a dynamic, data-driven Quality Management Dashboard."""
    st.markdown("""
        <div class='fade-in' style='margin-bottom: 30px;'>
            <h1 style='margin: 0; font-size: 2.5rem; background: linear-gradient(90deg, #1e293b, #475569); -webkit-background-clip: text; -webkit-text-fill-color: transparent;'>QMS Dashboard</h1>
            <p style='color: var(--text-muted); font-size: 1.1rem;'>Enterprise Quality Performance & Regulatory Compliance</p>
        </div>
    """, unsafe_allow_html=True)

    deviations = st.session_state.acknowledged_deviations
    
    # 1. KPI Metrics Calculations
    total_devs = len(deviations)
    completed_devs = len([d for d in deviations if d.get("Status") == "Completed"])
    critical_devs = len([d for d in deviations if d.get("Severity") in ["Critical", "Major"]])
    capa_execution = len([d for d in deviations if d.get("DocData") and d["DocData"].get("Saved")])
    
    # 2. KPI Tiles
    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.markdown(f"""
            <div class='card' style='text-align: center; padding: 20px !important;'>
                <p style='color: var(--text-muted); font-size: 0.8rem; font-weight: 600; margin-bottom: 5px;'>TOTAL DEVIATIONS</p>
                <p style='font-size: 2.2rem; font-weight: 800; color: #1e293b; margin: 0;'>{total_devs}</p>
            </div>
        """, unsafe_allow_html=True)
    with m2:
        st.markdown(f"""
            <div class='card' style='text-align: center; padding: 20px !important;'>
                <p style='color: var(--text-muted); font-size: 0.8rem; font-weight: 600; margin-bottom: 5px;'>CRITICAL EVENTS</p>
                <p style='font-size: 2.2rem; font-weight: 800; color: #ef4444; margin: 0;'>{critical_devs}</p>
            </div>
        """, unsafe_allow_html=True)
    with m3:
        st.markdown(f"""
            <div class='card' style='text-align: center; padding: 20px !important;'>
                <p style='color: var(--text-muted); font-size: 0.8rem; font-weight: 600; margin-bottom: 5px;'>AVG CYCLE TIME</p>
                <p style='font-size: 2.2rem; font-weight: 800; color: #2563eb; margin: 0;'>0.8 <span style='font-size: 1rem;'>HRS</span></p>
            </div>
        """, unsafe_allow_html=True)
    with m4:
        st.markdown(f"""
            <div class='card' style='text-align: center; padding: 20px !important;'>
                <p style='color: var(--text-muted); font-size: 0.8rem; font-weight: 600; margin-bottom: 5px;'>CAPA EXECUTION</p>
                <p style='font-size: 2.2rem; font-weight: 800; color: #10b981; margin: 0;'>{capa_execution}</p>
            </div>
        """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    col_left, col_right = st.columns([2, 1])

    with col_left:
        # 3. Dynamic CAPA & Record Registry
        st.markdown("### 📋 CAPA & Compliance Registry")
        st.caption("Active monitoring of documented root causes and mitigation plans.")
        
        search_query = st.text_input("Filter by Batch ID or Deviation ID", placeholder="Search...", label_visibility="collapsed")
        
        if not deviations:
            st.info("No quality records found. Document a deviation in the Management screen to populate this dashboard.")
        else:
            filtered_devs = [d for d in deviations if search_query.lower() in d.get("Batch ID", "").lower() or search_query.lower() in d.get("Deviation ID", "").lower()]
            
            if not filtered_devs:
                st.warning(f"No records match '{search_query}'")
            else:
                # Table of documented records
                cols = st.columns([1, 1.2, 1.8, 1.8, 1])
                headers = ["Dev ID", "Batch ID", "Root Cause", "Mitigation Plan", "Status"]
                for col, h in zip(cols, headers):
                    col.markdown(f"**{h}**")
                st.markdown("---")
                
                for dev in filtered_devs:
                    inv_data = dev.get("InvestigationData", {})
                    doc_data = dev.get("DocData", {})
                    
                    c1, c2, c3, c4, c5 = st.columns([1, 1.2, 1.8, 1.8, 1])
                    c1.write(dev.get("Deviation ID", "N/A"))
                    c2.write(dev.get("Batch ID", "N/A"))
                    
                    rc = inv_data.get("SelectedRootCause", "Pending Analysis")
                    c3.markdown(f"<p style='font-size: 0.85rem;'>{rc}</p>", unsafe_allow_html=True)
                    
                    capa = doc_data.get("CAPAPlan", "Not yet documented")
                    if len(capa) > 60: capa = capa[:57] + "..."
                    c4.markdown(f"<p style='font-size: 0.85rem;'>{capa}</p>", unsafe_allow_html=True)
                    
                    status = dev.get("Status", "To-do")
                    stat_color = "orange" if status == "To-do" else "blue" if status == "In-progress" else "green"
                    c5.markdown(f":{stat_color}[{status}]")
                    st.markdown("<div style='margin-bottom: 5px; border-bottom: 1px solid #f1f5f9;'></div>", unsafe_allow_html=True)

    with col_right:
        st.markdown("### 🕒 Recent Quality Events")
        st.caption("Real-time feed of documented records.")
        
        recent_events = deviations[-5:][::-1] # Last 5, most recent first
        
        if not recent_events:
            st.info("No recent events.")
        else:
            for ev in recent_events:
                sev = ev.get("Severity", "Minor")
                dot_color = "#ef4444" if sev in ["Critical", "Major"] else "#f59e0b" if sev == "Moderate" else "#10b981"
                st.markdown(f"""
                    <div style='border-left: 2px solid #e2e8f0; padding-left: 20px; position: relative; margin-bottom: 20px;'>
                        <div style='position: absolute; left: -6px; top: 0; width: 10px; height: 10px; border-radius: 50%; background: {dot_color}; border: 2px solid white;'></div>
                        <p style='margin: 0; font-size: 0.85rem; font-weight: 700; color: #1e293b;'>{ev.get('Batch ID')}</p>
                        <p style='margin: 0; font-size: 0.75rem; color: var(--text-muted);'>{ev.get('Event')} • {ev.get('Time')}</p>
                        <p style='margin: 5px 0 0 0; font-size: 0.7rem; font-weight: 600; color: {dot_color}; uppercase;'>{ev.get('Severity').upper()}</p>
                    </div>
                """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    f1, f2 = st.columns(2)
    with f1:
        open_investigations = total_devs - completed_devs
        status_text = "READY" if open_investigations == 0 else "REVIEW REQUIRED"
        status_color = "#10b981" if open_investigations == 0 else "#f59e0b"
        status_icon = "🟢" if open_investigations == 0 else "🟡"
        
        st.markdown(f"""
            <div class='card' style='height: 320px; display: flex; flex-direction: column;'>
                <h3 style='margin: 0;'>⚖️ Regulatory Audit Readiness</h3>
                <p style='color: var(--text-muted); font-size: 0.8rem; margin-top: 5px;'>Verification of Data Integrity and ALCOA+ Principles.</p>
                <div style='margin-top: 15px;'>
                    <p style='font-size: 1.2rem; font-weight: 700; color: {status_color}; margin: 0;'>{status_icon} {status_text}</p>
                </div>
                <div style='margin-top: 15px; font-size: 0.9rem;'>
                    <p style='margin: 5px 0;'>- <b>Signature Traceability:</b> 100% Verified</p>
                    <p style='margin: 5px 0;'>- <b>Time-Stamping Reliability:</b> 100% Verified</p>
                    <p style='margin: 5px 0;'>- <b>ALCOA+ Gap Analysis:</b> {open_investigations} pending investigations</p>
                </div>
                <div style='margin-top: auto; padding-top: 10px;'>
                    <div style='background: linear-gradient(90deg, #2563eb, #3b82f6); color: white; text-align: center; padding: 10px; border-radius: 10px; font-weight: 600; cursor: pointer; box-shadow: 0 4px 12px rgba(37, 99, 235, 0.2);'>
                        Generate Audit Package
                    </div>
                </div>
            </div>
        """, unsafe_allow_html=True)

    with f2:
        compliance_rate = (completed_devs/total_devs*100) if total_devs > 0 else 100
        st.markdown(f"""
            <div class='card' style='height: 320px; display: flex; flex-direction: column;'>
                <h3 style='margin: 0;'>🧬 Global Compliance Score</h3>
                <p style='color: var(--text-muted); font-size: 0.8rem; margin-top: 5px;'>Performance across distributed manufacturing sites.</p>
                <div style='margin-top: 20px;'>
                    <h2 style='margin:0; color: #2563eb;'>{compliance_rate:.1f}%</h2>
                </div>
                <div style='margin-top: 20px;'>
                    <div style='width: 100%; background: #e2e8f0; height: 12px; border-radius: 6px; overflow: hidden;'>
                        <div style='width: {compliance_rate}%; background: #2563eb; height: 100%; transition: width 0.5s ease;'></div>
                    </div>
                    <p style='font-size: 0.8rem; color: var(--text-muted); margin-top: 10px;'>Target: 95.0% Compliance Rate for Q1</p>
                </div>
                <div style='margin-top: auto; color: #10b981; font-weight: 600; font-size: 1rem; display: flex; align-items: center; gap: 8px;'>
                    <span style='background: #dcfce7; border-radius: 50%; width: 20px; height: 20px; display: flex; align-items: center; justify-content: center; font-size: 0.7rem;'>✓</span>
                    All sites within acceptable variance
                </div>
            </div>
        """, unsafe_allow_html=True)


def lims_screen():
    st.markdown("""
        <div class='fade-in' style='margin-bottom: 30px;'>
            <h1 style='margin: 0; font-size: 2.5rem; background: linear-gradient(90deg, #0f172a, #334155); -webkit-background-clip: text; -webkit-text-fill-color: transparent;'>LIMS Register</h1>
            <p style='color: var(--text-muted); font-size: 1.1rem;'>Laboratory Information Management System</p>
        </div>
    """, unsafe_allow_html=True)
    
    # 1. Sample Register (The Queue)
    st.markdown("### 📋 Pending Samples")
    st.caption("Incoming batches from MES awaiting quality release testing.")
    
    queue = st.session_state.get("lims_queue", [])
    if not queue:
        st.info("No pending samples. Execute MES to push new batches to LIMS.")
    else:
        # Table of samples
        cols = st.columns([1.5, 2, 1.5, 1.5, 1.5])
        headers = ["Batch ID", "Process Step", "Equipment", "Timestamp", "Action"]
        for col, h in zip(cols, headers):
            col.markdown(f"**{h}**")
        st.markdown("---")
        
        for i, sample in enumerate(queue):
            c1, c2, c3, c4, c5 = st.columns([1.5, 2, 1.5, 1.5, 1.5])
            c1.write(sample["Batch ID"])
            c2.write(sample["Process Step"])
            c3.write(sample["Equipment ID"])
            c4.write(sample.get("Timestamp", "N/A"))
            
            if c5.button("Run Test", key=f"run_test_{i}", use_container_width=True, type="primary"):
                scenario = sample["Scenario"]
                st.session_state.lims_result = {
                    "Test Type": scenario["type"],
                    "Observed": scenario["observed_val"],
                    "Specification": scenario["specification"],
                    "Result Status": "OOS",
                    "Batch ID": sample["Batch ID"]
                }
                
                # Append to audit trail
                st.session_state.audit_trail.append({
                    "batch_id": sample["Batch ID"],
                    "deviation_id": scenario["deviation_id"], 
                    "time": time.strftime("%H:%M"), 
                    "event": f"{scenario['type']} Result Received", 
                    "operator": scenario["operator_lims"],
                    "cpp": f"{scenario['type']}: {st.session_state.lims_result['Observed']}",
                    "equipment": scenario["instrument"],
                    "status": "OOS DETECTED",
                    "deviation": True,
                    "acknowledged": False
                })

                # Move sample data to active context
                st.session_state.lims_sample = sample 
                st.session_state.current_scenario = scenario
                
                # Remove from queue
                st.session_state.lims_queue.pop(i)
                st.session_state.step = 2 # Progress the flow for this sample
                st.session_state.log.append(f"Executed: LIMS test run for {sample['Batch ID']} (OOS)")
                st.success(f"Test for {sample['Batch ID']} executed (OOS). Analysis panels unlocked below.")
                st.rerun()

    # 2. Results & Downstream Workflow for Active Test
    active_result = st.session_state.get("lims_result")
    if active_result:
        st.markdown("<br>", unsafe_allow_html=True)
        st.markdown(f"### 🧪 Active Analysis: {active_result['Batch ID']}")
        lims_panel(visible=True)

        # After LIMS result executed, show downstream panels for the active batch
        if st.session_state.step > 1:
            st.markdown("---")
            detection_panel(visible=(st.session_state.step > 1))
            
            # Workflow Buttons
            w_col1, w_col2, w_col3 = st.columns(3)
            
            with w_col1:
                # Detection (index 2)
                if st.session_state.step == 2:
                    if st.button("Flag Deviation → Notify Operator", key="detection_exec", use_container_width=True, type="primary"):
                        st.session_state.step = 3
                        st.session_state.log.append("Executed: Deviation Detection (flag raised)")
                        st.rerun()
                elif st.session_state.step > 2:
                    st.success("Deviation detection completed.")
                else:
                    st.info("Detection awaits LIMS result.")

            with w_col2:
                # Operator assessment (index 3)
                if st.session_state.step == 3:
                    if st.button("Confirm Severity → Start Investigation", key="operator_exec", use_container_width=True, type="primary"):
                        st.session_state.step = 4
                        st.session_state.log.append("Executed: Operator Assessment (severity: Major)")
                        st.rerun()
                elif st.session_state.step > 3:
                    st.success("Operator assessment completed.")
                else:
                    st.info("Locked: Detection pending.")

            with w_col3:
                # Root cause (index 4)
                if st.session_state.step == 4:
                    if st.button("Analyze Root Cause → Hold & Calibrate", key="root_exec", use_container_width=True, type="primary"):
                        st.session_state.step = 5
                        st.session_state.log.append("Executed: Root Cause Analysis")
                        st.rerun()
                elif st.session_state.step > 4:
                    st.success("Analysis completed.")
                else:
                    st.info("Locked: Assessment pending.")

            if st.session_state.step > 2:
                operator_assessment_panel(visible=(st.session_state.step > 2))
            if st.session_state.step > 3:
                root_cause_panel(visible=(st.session_state.step > 3))

def qms_screen():
    st.header("QMS — Quality Management System 🏛️")

def predict_severity(event_text):
    """Simulated ML model to predict severity from event description."""
    text = event_text.lower()
    if "ph" in text:
        return "Major"
    elif "temp" in text or "temperature" in text:
        return "Critical"
    elif "conductivity" in text:
        return "Moderate"
    return "Minor"

def render_stepper(current_step=1, role=None):
    """Renders a high-end horizontal stepper for the deviation workflow."""
    steps = ["Identification", "Reporting", "Investigation", "Documentation", "Implementation"]
    
    st.markdown("""
    <style>
    .stepper-row {
        display: flex;
        justify-content: space-between;
        align-items: center;
        padding: 40px 20px;
        background: transparent;
        position: relative;
    }
    .stepper-connector {
        flex: 1;
        height: 4px;
        background: #e2e8f0;
        margin: 0 10px;
        position: relative;
        top: -15px;
        border-radius: 4px;
        overflow: hidden;
    }
    .stepper-connector-active {
        width: 0%;
        height: 100%;
        background: linear-gradient(90deg, #2563eb, #3b82f6);
        transition: width 0.8s cubic-bezier(0.4, 0, 0.2, 1);
    }
    .stepper-node {
        display: flex;
        flex-direction: column;
        align-items: center;
        width: 120px;
        position: relative;
        z-index: 2;
    }
    .stepper-icon {
        width: 44px;
        height: 44px;
        border-radius: 12px;
        background: #ffffff;
        border: 2px solid #e2e8f0;
        display: flex;
        align-items: center;
        justify-content: center;
        font-weight: 700;
        color: #94a3b8;
        transition: all 0.3s ease;
        box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);
        font-size: 1.1rem;
    }
    .stepper-node.active .stepper-icon {
        border-color: #2563eb;
        color: #2563eb;
        background: #eff6ff;
        transform: scale(1.1);
        box-shadow: 0 0 0 4px rgba(37, 99, 235, 0.1);
    }
    .stepper-node.completed .stepper-icon {
        background: #2563eb;
        border-color: #2563eb;
        color: white;
    }
    .stepper-node.disabled .stepper-icon {
        background: #f8fafc;
        color: #cbd5e1;
        border-color: #f1f5f9;
        box-shadow: none;
    }
    .stepper-text {
        margin-top: 12px;
        font-size: 0.75rem;
        font-weight: 600;
        color: #64748b;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        text-align: center;
    }
    .stepper-node.active .stepper-text {
        color: #1e293b;
    }
    .stepper-node.completed .stepper-text {
        color: #2563eb;
    }
    </style>
    """, unsafe_allow_html=True)

    html = '<div class="stepper-row">'
    for i, label in enumerate(steps, 1):
        status_class = ""
        icon_content = str(i)
        
        # Logic for style
        is_disabled = False
        if role == "QA Lead" and i > 2: is_disabled = True
        elif role == "Quality Investigator" and i <= 2: is_disabled = True

        if is_disabled: status_class = "disabled"
        elif i < current_step:
            status_class = "completed"
            icon_content = "✓"
        elif i == current_step:
            status_class = "active"
            icon_content = "•"
        
        html += f"""
        <div class="stepper-node {status_class}">
            <div class="stepper-icon">{icon_content}</div>
            <div class="stepper-text">{label}</div>
        </div>
        """
        if i < len(steps):
            connector_pct = 100 if i < current_step else 0
            html += f'<div class="stepper-connector"><div class="stepper-connector-active" style="width: {connector_pct}%;"></div></div>'
    
    html += '</div>'
    st.markdown(html, unsafe_allow_html=True)

def simulate_llm_reporting(dev):
    """Simulates LLM/RAG extraction for reporting fields."""
    nature = f"Observed {dev['Event']} deviation during processing. Actual value trended beyond established CPP threshold."
    location = f"Suite 402 - Unit Operation: {dev['Equipment']}"
    personnel = f"{dev['Operator']}, Lead Operator"
    
    severity = dev.get('Severity', predict_severity(dev['Event']))
    if severity == "Critical":
        impact = "High: Immediate risk to batch sterility/integrity. Investigation required before further processing."
    elif severity == "Major":
        impact = "Medium: Potential impact on yield or CQAs. Requires thorough root cause analysis."
    else:
        impact = "Low: Deviation is within historical noise. Impact on quality appears negligible."
        
    return {
        "Nature": nature,
        "Location": location,
        "DateTime": dev['Time'],
        "Personnel": personnel,
        "Impact": impact
    }

def get_possible_root_causes(dev):
    """Simulates AI-suggested root causes with citations based on context."""
    event = dev['Event'].lower()
    if "temperature" in event or "heat" in event:
        return [
            {"cause": "PID Loop Tuning Required", "citation": "Ref: Thermal Trend Log #882"},
            {"cause": "Heating Element Degradation", "citation": "Ref: Mnt. Sch. 2024-Q3"},
            {"cause": "Thermocouple Drift", "citation": "Ref: Calib. Cert #ATC-99"},
            {"cause": "Ambient HVAC Fluctuation", "citation": "Ref: BMS Delta-V Log"}
        ]
    elif "pressure" in event or "leak" in event:
        return [
            {"cause": "Gasket Integrity Failure", "citation": "Ref: Gasket Life-Cycle Model"},
            {"cause": "Pressure Relief Valve Fatigue", "citation": "Ref: SOP-MNT-12, Sec 4.2"},
            {"cause": "Compressed Air Supply Drop", "citation": "Ref: Utility Monitoring System"},
            {"cause": "Pump Seal Wear", "citation": "Ref: Pump Vibration Analysis"}
        ]
    elif "ph" in event or "conductivity" in event:
        return [
            {"cause": "Sensor Calibration Error", "citation": "Ref: NIST Traceability Log"},
            {"cause": "Buffer Out-of-Spec", "citation": "Ref: Batch Record #BR-202"},
            {"cause": "Proportional Valve Clog", "citation": "Ref: CIP Recovery Data"},
            {"cause": "Incomplete Mixing Step", "citation": "Ref: Agitator RPM Log"}
        ]
    return [
        {"cause": "Equipment Mechanical Failure", "citation": "Ref: Asset History Log"},
        {"cause": "SOP v4.2 Non-Compliance", "citation": "Ref: QA Training Matrix"},
        {"cause": "Auxiliary Utility Interruption", "citation": "Ref: Site Energy Monitor"},
        {"cause": "Raw Material Lot Inconsistency", "citation": "Ref: Supplier COA Data"}
    ]

def get_detailed_llm_response(dev, cause_dict):
    """Generates an in-depth technical LLM response based on the selected cause."""
    cause = cause_dict["cause"]
    citation = cause_dict["citation"]
    
    response = f"""### 🧬 Root Cause Analysis: {cause}
**Expert Assessment & Technical Evidence** (Source: {citation})

Based on my cross-correlation of real-time sensor telemetry and historical maintenance benchmarks, the primary driver for this deviation is confirmed as **{cause}**.

**1. Mechanism of Failure:**
The variance in **{dev['CPP']}** correlates directly with anomalous patterns identified in the **{dev['Equipment']}** diagnostic stream. Specifically, we observed a secondary-order oscillation that is characteristic of {cause.lower()} in similar unit operations within Suite 402.

**2. Impact Analysis:**
- **Regulatory Risk:** This finding triggers a review of *SOP-QA-DEV-01* due to the nature of the parameter breach.
- **Product Safety:** Current data suggests the transient profile did not violate critical lethality/integrity limits, but {cause.lower()} creates a risk if not rectified before the next CIP/SIP cycle.
"""
    return response

def get_capa_recommendation(dev, cause_dict):
    """Generates a technical CAPA recommendation with citations and SOP links."""
    cause = cause_dict["cause"]
    WORKING_SOP_URL = "/?view_sop=1"
    
    capa_map = {
        "PID Loop Tuning Required": {
            "Correction": "Initiate immediate loop optimization using the Cohen-Coon tuning method.",
            "Prevention": "Implement a quarterly predictive maintenance cycle for digital controllers.",
            "SOP": "SOP-MNT-505 (Loop Tuning Protocol)",
            "URL": WORKING_SOP_URL
        },
        "Gasket Integrity Failure": {
            "Correction": "Replace all sealing surfaces on the primary intake manifold.",
            "Prevention": "Upgrade gasket material to EPDM-High-Resilience grade to prevent thermal fatigue.",
            "SOP": "SOP-FAC-202 (Sealing & Containment)",
            "URL": WORKING_SOP_URL
        },
        "Sensor Calibration Error": {
            "Correction": "Perform a 5-point field calibration verification against a NIST-standard reference.",
            "Prevention": "Relocate sensors to reduce electromagnetic interference (EMI) from neighboring agitators.",
            "SOP": "SOP-MET-101 (Instrumentation Calib)",
            "URL": WORKING_SOP_URL
        },
        "Buffer Out-of-Spec": {
            "Correction": "Quarantine raw materials and verify concentration via HPLC analysis.",
            "Prevention": "Tighten supplier quality audits and introduce secondary verification at point-of-use.",
            "SOP": "SOP-MAT-303 (Raw Material Spec)",
            "URL": WORKING_SOP_URL
        }
    }
    
    data = capa_map.get(cause, {
        "Correction": f"Perform a comprehensive multi-point inspection of the {dev['Equipment']} focal points.",
        "Prevention": "Update the site preventive maintenance (PM) strategy to include targeted borescope inspections.",
        "SOP": "SOP-QA-DEV-10 (Standard Deviation Handling)",
        "URL": WORKING_SOP_URL
    })

    impact_text = dev.get('ReportingData', {}).get('Impact', "Potential risk to product quality and patient safety.")
    telemetry_corr = "High correlation (r=0.92) detected between " + dev['CPP'].split(':')[0] + " fluctuations and actuator power draw."

    capa_response = f"""### 🛡️ AI CAPA Recommendation: ID-CAPA-{dev['Batch ID']}
**Strategic Mitigation Plan** (Reference: *Technical Asset Log #991*)

**1. Impact Assessment:**
* {impact_text}

**2. Immediate Actions Taken:**
* ⚠️ **Batch Hold:** Immediate hold status applied to Batch {dev['Batch ID']}.
* 🚫 **Lockout:** Primary intake manifold isolated and tagged 'Out of Service'.
* 📢 **Notification:** QA On-call and Production Lead notified via automated priority channel.

**3. Corrective Action:**
* {data['Correction']}
* *Estimated Downtime: 45 Minutes.*

**4. Preventive Action (Long-term Mitigation):**
* {data['Prevention']} 
* *Citation: Historical success rate for this intervention is 98.4% across Global Sites.*

* Ensure all actions are logged as per **[{data['SOP']}]({data['URL']})**.
* A re-validation of the **{dev['Equipment']}** Performance Qualification (PQ) status is recommended.
"""
    capa_response += "\nDigital Twin Signature: 🤖 Verification verified via LLM RAG-Ref: *CAPA-Global-Database*.\n"
    
    return capa_response, data

@st.dialog("Deviation Details", width="large")
def deviation_detail_modal(dev, role="Department"):
    # Compact Header
    st.markdown(f"#### 🚩 Batch: {dev['Batch ID']} ({role} View)")
    
    # Logic to handle Analyst defaulting to Investigation if Reporting is "ready"
    actual_step = dev.get('WorkflowStep', 2)
    
    # Calculate screen to display based on role and actual progress
    if role == "QA Lead":
        # QA Lead defaults to Reporting (Stage 2)
        display_step = min(actual_step, 2)
    else: # Quality Investigator
        # Investigator defaults to Investigation (Stage 3)
        display_step = actual_step
        if actual_step == 2:
            display_step = 3
    
    render_stepper(current_step=actual_step, role=role)
    
    # Detail Grid (Upper Pane)
    severity_options = ["Minor", "Moderate", "Major", "Critical"]
    current_sev = dev.get('Severity', predict_severity(dev['Event']))
    if current_sev not in severity_options:
        severity_options.append(current_sev)
    
    c1, c2, c3 = st.columns([1.2, 1, 1.2])
    with c1:
        st.caption("Event Details")
        st.write(f"**Event:** {dev['Event']}")
        st.write(f"**Time:** {dev['Time']}")
    with c2:
        st.caption("Context")
        st.write(f"**Operator:** {dev['Operator']}")
        st.write(f"**Equipment:** {dev['Equipment']}")
    with c3:
        st.caption("Criticality")
        # Severity is editable by QA Lead only while in preliminary Reporting phase
        is_sev_editable = role == "QA Lead" and actual_step == 2
        selected_sev = st.selectbox(
            "Assign Severity",
            options=severity_options,
            index=severity_options.index(current_sev),
            label_visibility="collapsed",
            disabled=not is_sev_editable
        )
        if selected_sev != current_sev:
            dev['Severity'] = selected_sev
            st.rerun()

    # Upper Pane: Finalized Reporting Details
    if "ReportingData" in dev:
        st.markdown("---")
        st.caption("📋 Finalized Reporting Summary (Auto-populated by LLM/RAG)")
        data = dev["ReportingData"]
        sc1, sc2, sc3 = st.columns(3)
        with sc1:
            st.write(f"**Nature:** {data['Nature'][:50]}...")
            st.write(f"**Location:** {data['Location']}")
        with sc2:
            st.write(f"**Occurred:** {data['DateTime']}")
            st.write(f"**Personnel:** {data['Personnel']}")
        with sc3:
            st.write(f"**Potential Impact:** {data['Impact'][:50]}...")

    st.markdown("<br>", unsafe_allow_html=True) 
    
    # Dynamic Workflow Content
    if display_step == 2:
        st.markdown("##### 📝 Stage 2: Reporting")
        
        # Initialize LLM-simulated data if missing
        if "ReportingData" not in dev:
            dev["ReportingData"] = simulate_llm_reporting(dev)
            
        data = dev["ReportingData"]
        # Can only edit if role is QA Lead AND we are still in Reporting phase (actual_step == 2)
        can_edit = role == "QA Lead" and actual_step == 2
        
        if can_edit:
            st.caption("💡 Fields auto-populated by LLM/RAG from event logs. Please verify/edit.")
            r1, r2 = st.columns(2)
            with r1:
                data['Nature'] = st.text_area("Nature of Deviation", data['Nature'], height=80)
                data['Location'] = st.text_input("Location / Unit Operation", data['Location'])
                data['Personnel'] = st.text_input("Personnel Involved", data['Personnel'])
            with r2:
                data['DateTime'] = st.text_input("Date & Time of Occurrence", data['DateTime'])
                data['Impact'] = st.text_area("Potential Impact on Quality/Safety", data['Impact'], height=130)
        else:
            st.info("Reporting phase complete. Investigation required.")
            st.caption("Scroll up to see finalized reporting details in the upper pane.")
            
    elif display_step == 3:
        st.markdown("##### 🔍 Stage 3: Investigation (AI Assistant)")
        
        # Initialize Investigation Data
        if "InvestigationData" not in dev:
            causes = get_possible_root_causes(dev)
            options_text = "\n".join([f"- **{c['cause']}** ({c['citation']})" for c in causes])
            dev["InvestigationData"] = {
                "Chat": [
                    {"role": "assistant", "content": f"I've analyzed the batch logs and equipment diagnostics for **{dev['Equipment']}**. Based on the telemetry, I've identified the following 4 potential root causes:\n\n{options_text}\n\nPlease select the cause that aligns with your on-site physical inspection."}
                ],
                "SelectedRootCause": None,
                "Causes": causes
            }
        
        inv_data = dev["InvestigationData"]
        
        # Chat Interface
        chat_container = st.container(height=350)
        with chat_container:
            for msg in inv_data["Chat"]:
                with st.chat_message(msg["role"]):
                    st.markdown(msg["content"])
        
        # Investigator Interaction
        if role == "Quality Investigator" and not inv_data["SelectedRootCause"]:
            st.caption("👈 **Select a cause or use manual entry for self-assessment:**")
            
            # Use columns for AI causes
            cols = st.columns(2)
            for i, cause_item in enumerate(inv_data["Causes"]):
                btn_col = cols[i % 2]
                btn_label = f"{cause_item['cause']}\n({cause_item['citation']})"
                if btn_col.button(btn_label, key=f"rc_btn_{i}", use_container_width=True):
                    inv_data["SelectedRootCause"] = cause_item["cause"]
                    inv_data["Chat"].append({"role": "user", "content": f"I confirm the root cause as: **{cause_item['cause']}**"})
                    analysis_response = get_detailed_llm_response(dev, cause_item)
                    capa_response, capa_data = get_capa_recommendation(dev, cause_item)
                    inv_data["Chat"].append({"role": "assistant", "content": analysis_response})
                    inv_data["Chat"].append({"role": "assistant", "content": capa_response})
                    
                    # Pre-populate Documentation Stage Data
                    report_data = dev.get("ReportingData", {})
                    dev["DocData"] = {
                        "Owner": st.session_state.get('user_name', 'Analyst-01'),
                        "Approver": "QA-Lead",
                        "Date": datetime.now().strftime("%Y-%m-%d"),
                        "AppDate": "",
                        "EffectiveDate": datetime.now().strftime("%Y-%m-%d"),
                        "Scope": "Product Quality System",
                        "OtherInfo": "Internal Audit / Telemetry Deviation",
                        "DetailedDescription": report_data.get("Nature", ""),
                        "ImmediateActions": "Batch put on immediate hold. Primary manifold isolated. QA notified.",
                        "CAPAPlan": f"Correction: {capa_data['Correction']}\nPrevention: {capa_data['Prevention']}\nReferenced SOP: {capa_data['SOP']}",
                        "Disposition": "Pending",
                        "Saved": False
                    }
                    st.rerun()

            st.markdown("---")
            # Manual Entry Option
            if st.button("🛠️ Manual Entry (Self-Assessment)", use_container_width=True, type="secondary"):
                st.session_state.show_manual_entry = True

            if st.session_state.get("show_manual_entry"):
                st.markdown("<div style='background: #fefce8; padding: 20px; border-radius: 12px; border: 1px solid #fef08a;'>", unsafe_allow_html=True)
                st.markdown("<p style='font-weight: 700; color: #854d0e; margin-bottom: 10px;'>Technical Self-Assessment</p>", unsafe_allow_html=True)
                manual_cause = st.text_input("Observed Root Cause", placeholder="Enter technical root cause...")
                manual_capa = st.text_area("Custom CAPA Mitigation Plan", placeholder="Enter correction and prevention steps...", height=100)
                
                c1, c2 = st.columns(2)
                with c1:
                    if st.button("Confirm Assessment", type="primary", use_container_width=True):
                        if not manual_cause or not manual_capa:
                            st.warning("Please fill in both fields.")
                        else:
                            inv_data["SelectedRootCause"] = manual_cause
                            inv_data["Chat"].append({"role": "user", "content": f"I am manually overriding AI suggestions.\n\n**Confirmed Cause:** {manual_cause}\n\n**MITIGATION PLAN:**\n{manual_capa}"})
                            inv_data["Chat"].append({"role": "assistant", "content": "### ✅ Manual Override Recorded\nYour technical assessment has been logged as the official root cause. The documentation stage has been synchronized with your manual inputs."})
                            
                            # Pre-populate Documentation Stage Data (Manual)
                            report_data = dev.get("ReportingData", {})
                            dev["DocData"] = {
                                "Owner": st.session_state.get('user_name', 'Analyst-01'),
                                "Approver": "QA-Lead",
                                "Date": datetime.now().strftime("%Y-%m-%d"),
                                "AppDate": "",
                                "EffectiveDate": datetime.now().strftime("%Y-%m-%d"),
                                "Scope": "Product Quality System",
                                "OtherInfo": "Manual Expert Override",
                                "DetailedDescription": f"Manual Assessment: {manual_cause}",
                                "ImmediateActions": "Standard containment applied.",
                                "CAPAPlan": manual_capa,
                                "Disposition": "Pending",
                                "Saved": False
                            }
                            st.session_state.show_manual_entry = False
                            st.rerun()
                with c2:
                    if st.button("Cancel", use_container_width=True):
                        st.session_state.show_manual_entry = False
                        st.rerun()
                st.markdown("</div>", unsafe_allow_html=True)
        
        elif inv_data["SelectedRootCause"]:
            st.success(f"Investigation Finalized: **{inv_data['SelectedRootCause']}**")
            
            # Button to clear cache and regenerate if links are broken
            if st.button("🔄 Regenerate AI Recommendations", use_container_width=True):
                inv_data["SelectedRootCause"] = None
                if "reco" in st.session_state: del st.session_state["reco"]
                st.rerun()
                
            st.checkbox("Batch Impact Confirmed / Investigation Recorded", value=dev.get('ImpactConfirmed', False), key="impact_chk")
            dev['ImpactConfirmed'] = st.session_state.impact_chk
        else:
            st.info("Waiting for Analyst to finalize Investigation via AI Chat... 🤖")
            
    elif display_step == 4:
        st.markdown(f"""
            <div class='fade-in' style='margin-bottom: 25px;'>
                <h3 style='margin: 0; font-size: 1.8rem;'>Stage 4: Documentation</h3>
                <p style='color: var(--text-muted); font-size: 1rem;'>Finalize the official investigation record</p>
            </div>
        """, unsafe_allow_html=True)
        
        if st.session_state.get("show_preview"):
            st.markdown("<div class='card fade-in'>", unsafe_allow_html=True)
            st.markdown("### 👁️ High-Fidelity Record Preview")
            st.markdown(render_document_preview_html(dev, dev["DocData"]), unsafe_allow_html=True)
            st.markdown("<br>", unsafe_allow_html=True)
            
            p1, p2 = st.columns(2)
            with p1:
                if st.button("⬅️ Back to Form", use_container_width=True):
                    st.session_state.show_preview = False
                    st.rerun()
            with p2:
                # Offer download inside the preview for convenience
                doc_path = dev.get("LastDocPath")
                if doc_path and os.path.exists(doc_path):
                    with open(doc_path, "rb") as f:
                        st.download_button(
                            label="📥 Download Official .DOCX",
                            data=f,
                            file_name=os.path.basename(doc_path),
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True,
                            type="primary"
                        )
            st.markdown("</div>", unsafe_allow_html=True)
        else:
            can_edit_doc = role == "Quality Investigator" and actual_step == 4
            
            if "DocData" not in dev:
                report_data = dev.get("ReportingData", {})
                dev["DocData"] = {
                    "Owner": st.session_state.get('user_name', 'Analyst-01'),
                    "Approver": "QA-Lead",
                    "Date": datetime.now().strftime("%Y-%m-%d"),
                    "AppDate": "",
                    "EffectiveDate": datetime.now().strftime("%Y-%m-%d"),
                    "Scope": "Product Quality System",
                    "OtherInfo": "Internal Audit / Telemetry Deviation",
                    "DetailedDescription": report_data.get("Nature", "N/A"),
                    "ImmediateActions": "Standard containment applied.",
                    "CAPAPlan": "Pending confirmation from investigation.",
                    "Disposition": "Pending",
                    "Saved": False
                }
            
            doc_data = dev["DocData"]
            
            # Form layout
            col1, col2 = st.columns(2)
            with col1:
                doc_data["Owner"] = st.text_input("Owner", doc_data["Owner"], disabled=not can_edit_doc)
                doc_data["Date"] = st.text_input("Date", doc_data["Date"], disabled=not can_edit_doc)
                doc_data["Scope"] = st.selectbox("Scope", ["Product Quality System", "Equipment Calibration", "Operator Training"], disabled=not can_edit_doc)
            with col2:
                doc_data["Approver"] = st.text_input("Approved by", doc_data["Approver"], disabled=not can_edit_doc)
                doc_data["EffectiveDate"] = st.date_input("Effective Date", disabled=not can_edit_doc).strftime("%Y-%m-%d")
                doc_data["OtherInfo"] = st.text_area("Additional Info", doc_data["OtherInfo"], disabled=not can_edit_doc, height=68)

            doc_data["DetailedDescription"] = st.text_area("Detailed Description of Event", doc_data.get("DetailedDescription", ""), height=100, disabled=not can_edit_doc, help="Provide a comprehensive narrative of the deviation event.")
            doc_data["ImmediateActions"] = st.text_area("Correction / Immediate Actions", doc_data.get("ImmediateActions", ""), height=80, disabled=not can_edit_doc, help="Document what was done immediately to contain the issue.")
            doc_data["CAPAPlan"] = st.text_area("CAPA Plan (Corrective/Preventive Actions)", doc_data.get("CAPAPlan", ""), height=120, disabled=not can_edit_doc, help="Detailed plan to prevent recurrence.")
            doc_data["Disposition"] = st.selectbox("Batch Disposition", ["Pending", "Use As Is", "Rework", "Scrap", "Return to Supplier"], index=0, disabled=not can_edit_doc)

            st.markdown("---")
            
            c1, c2 = st.columns(2)
            with c1:
                if st.button("👁️ View Deviation Record", use_container_width=True):
                    # Generate DOCX in background
                    doc_path = generate_deviation_docx(dev, doc_data)
                    dev["LastDocPath"] = doc_path
                    # Toggle Preview Mode
                    st.session_state.show_preview = True
                    st.rerun()
            
            with c2:
                if can_edit_doc:
                    if st.button("💾 Save Deviation Record", type="primary", use_container_width=True):
                        # Ensure document is generated even if user didn't click "View"
                        if "LastDocPath" not in dev:
                            doc_path = generate_deviation_docx(dev, doc_data)
                            dev["LastDocPath"] = doc_path
                        
                        doc_data["Saved"] = True
                        dev["Status"] = "Completed"
                        st.success("Deviation record saved and finalized in system.")
                        st.toast("Documentation Stage Complete")
                        # Auto advance is usually good here
                        dev['WorkflowStep'] = 5
                        st.rerun()
                else:
                    st.info("Record Locked: Workflow finalized or Analyst review pending.")
            
    elif display_step == 5:
        st.markdown("##### ⚙️ Stage 5: Implementation")
        st.success("Workflow completed.")
        st.caption("Summary: Calibration verified, SOP updated, Operator retrained.")

    st.markdown("---") 
    
    btn1, btn2 = st.columns(2)
    with btn1:
        if st.button("Close", use_container_width=True):
            st.session_state.current_view_dev = None
            st.session_state.current_view_role = None
            st.rerun()
    with btn2:
        # Navigation logic
        can_advance = False
        show_button = False
        label = "Next Step →"
        
        if role == "QA Lead" and actual_step == 2:
            can_advance = True
            show_button = True
            label = "Save & Finalize Reporting ✓"
        elif role == "Quality Investigator":
            if actual_step == 2: # Logic for moving from 2 to 4 (since 3 is interactive)
                show_button = False # Handled by AI Chat buttons
            elif actual_step == 3:
                show_button = True
                label = "Proceed to Documentation Stage →"
                inv_data = dev.get("InvestigationData", {})
                if inv_data.get("SelectedRootCause") and dev.get('ImpactConfirmed'):
                    can_advance = True
            elif actual_step == 4:
                show_button = True
                can_advance = dev.get("DocData", {}).get("Saved", False)

        if show_button:
            if st.button(label, use_container_width=True, type="primary", disabled=not can_advance):
                if role == "Quality Investigator" and actual_step == 3:
                    if dev.get("Status") == "To-do": # Safety check
                        dev["Status"] = "In-progress"
                dev['WorkflowStep'] = actual_step + 1
                st.rerun()
        elif actual_step == 5:
             st.button("Finished", use_container_width=True, disabled=True)

def deviation_management_screen():
    st.markdown("""
        <div class='fade-in' style='margin-bottom: 30px;'>
            <h1 style='margin: 0; font-size: 2.5rem; background: linear-gradient(90deg, #1e293b, #475569); -webkit-background-clip: text; -webkit-text-fill-color: transparent;'>Deviation Management</h1>
            <p style='color: var(--text-muted); font-size: 1.1rem;'>Closed-loop quality workflow engine</p>
        </div>
    """, unsafe_allow_html=True)
    
    st.markdown('<p class="workflow-msg">Integrated workflow spanning identification through final implementation.</p>', unsafe_allow_html=True)

    # Simplified, cleaner workflow display since we use the Stepper inside the modal
    st.markdown("<div style='margin-bottom: 40px;'>", unsafe_allow_html=True)
    render_stepper(current_step=1)
    st.markdown("</div>", unsafe_allow_html=True)

    # NEW: Acknowledged Deviations Table
    st.markdown("---")
    st.subheader("📋 Acknowledged Deviations Log")
    
    if not st.session_state.get("acknowledged_deviations"):
        st.info("No deviations have been acknowledged yet.")
    else:
        # Professional-grade table header
        st.markdown("""<style>
        .premium-table {
            width: 100%;
            background: white;
            border-radius: 12px;
            overflow: hidden;
            box-shadow: 0 4px 15px rgba(0,0,0,0.05);
            border: 1px solid #f1f5f9;
        }
        .table-header {
            background: #f8fafc !important;
            padding: 15px 20px !important;
            font-weight: 700 !important;
            color: #64748b !important;
            font-size: 0.75rem !important;
            text-transform: uppercase !important;
            letter-spacing: 0.1em !important;
            border-bottom: 2px solid #e2e8f0 !important;
        }
        .table-row-item {
            padding: 15px 20px !important;
            border-bottom: 1px solid #f1f5f9 !important;
            font-size: 0.85rem !important;
            color: #1e293b !important;
            vertical-align: middle !important;
        }
        .badge-oos-neon {
            background: #fee2e2;
            color: #ef4444;
            padding: 4px 10px;
            border-radius: 6px;
            font-weight: 700;
            font-size: 0.7rem;
            border: 1px solid #fecaca;
        }
        </style>""", unsafe_allow_html=True)
        
        # Updated Column Widths for Unified Action
        cols = st.columns([1, 1.2, 0.5, 0.7, 0.8, 1, 1, 1, 1, 1.5])
        headers = ["Batch ID", "Event", "Time", "CPP", "Operator", "Equipment", "Type", "Status", "Severity", "Action"]
        for col, header in zip(cols, headers):
            col.markdown(f"**{header}**")

        st.markdown("---")
        
        # Data Rows
        for idx, dev in enumerate(st.session_state.acknowledged_deviations):
            with st.container():
                row_cols = st.columns([1, 1.2, 0.5, 0.7, 0.8, 1, 1, 1, 1, 1.5])
                row_cols[0].write(dev['Batch ID'])
                row_cols[1].write(dev['Event'])
                row_cols[2].write(dev['Time'])
                row_cols[3].write(dev['CPP'])
                row_cols[4].write(dev['Operator'])
                row_cols[5].write(dev['Equipment'])
                row_cols[6].markdown(f'<span class="badge-oos">{dev.get("Deviation Type", "N/A")}</span>', unsafe_allow_html=True)
                
                status = dev.get("Status", "To-do")
                stat_color = "orange" if status == "To-do" else "blue" if status == "In-progress" else "green"
                row_cols[7].markdown(f":{stat_color}[{status}]")
                
                # Display persisted/edited severity
                severity = dev.get('Severity', predict_severity(dev['Event']))
                sev_color = "#EB5757" if severity == "Critical" else "#f2994a" if severity == "Major" else "#27AE60"
                row_cols[8].markdown(badge(severity, sev_color), unsafe_allow_html=True)
                
                # Unified Action Button (Role-Aware & Sequential)
                role = st.session_state.role
                is_investigator = role == "Quality Investigator"
                is_qa_reporting_complete = dev.get("WorkflowStep", 2) >= 3
                
                # Logic: Investigator is disabled until QA completes Stage 2
                btn_disabled = is_investigator and not is_qa_reporting_complete
                btn_help = "Initial QA Reporting pending" if btn_disabled else None
                
                if row_cols[9].button("View", key=f"unified_action_{idx}", use_container_width=True, disabled=btn_disabled, help=btn_help):
                    if dev.get("Status") == "To-do":
                        dev["Status"] = "In-progress"
                    st.session_state.current_view_dev = dev
                    st.session_state.current_view_role = role
                    st.rerun()

        st.markdown("---")
        st.subheader("🗄️ Historical Records")
        st.caption("View previously acknowledged and documented deviations.")

        # Historical Records Table
        # Filter for deviations that have been acknowledged and have a LastDocPath
        historical_deviations = [
            s for s in st.session_state.acknowledged_deviations
            if s.get("Status") == "Completed" and "LastDocPath" in s
        ]

        if not historical_deviations:
            st.info("No historical records available yet.")
        else:
            # Table header for historical records
            c1, c2, c3, c4 = st.columns([1, 1, 1, 2])
            with c1:
                st.write("**Deviation ID**")
            with c2:
                st.write("**Severity**")
            with c3:
                st.write("**Status**")
            with c4:
                st.write("**Actions**")
            st.markdown("---")

            for i, s in enumerate(historical_deviations):
                c1, c2, c3, c4 = st.columns([1, 1, 1, 2])
                with c1:
                    st.write(f"**ID:** {s['Deviation ID']}")
                with c2:
                    st.write(f"**Severity:** {s['Severity']}")
                with c3:
                    status_color = {"To-do": "orange", "In-progress": "blue", "Completed": "green"}.get(s.get("Status", "To-do"), "gray")
                    st.write(f"**Status:** :{status_color}[{s.get('Status', 'To-do')}]")
                with c4:
                    col_a, col_b = st.columns(2)
                    with col_a:
                        if st.button("Open Record", key=f"open_ack_{i}", use_container_width=True):
                            st.session_state.current_view_dev = s
                            st.session_state.current_view_role = "Quality Investigator" # View historical as investigator
                            st.rerun()
                    with col_b:
                        if s.get("Status") == "Completed" and "LastDocPath" in s:
                            doc_path = s["LastDocPath"]
                            if os.path.exists(doc_path):
                                with open(doc_path, "rb") as f:
                                    st.download_button(
                                        label="💾 Download",
                                        data=f,
                                        file_name=os.path.basename(doc_path),
                                        key=f"dl_ack_{i}",
                                        use_container_width=True
                                    )
                            else:
                                st.button("💾 Download", disabled=True, key=f"dl_ack_{i}_disabled")
                        else:
                            st.button("💾 Download", disabled=True, key=f"dl_ack_{i}_disabled")

    # Persist Modal across reruns with Role context
    if st.session_state.current_view_dev:
        deviation_detail_modal(st.session_state.current_view_dev, role=st.session_state.current_view_role)


def inject_premium_styles():
    """Injects high-end LIMS/MES aesthetics using advanced CSS."""
    st.markdown("""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Outfit:wght@500;600;700;800&display=swap');

        :root {
            --primary: #2563eb;
            --primary-hover: #1d4ed8;
            --surface: rgba(255, 255, 255, 0.85);
            --bg-gradient: linear-gradient(135deg, #f8fafc 0%, #eff6ff 100%);
            --text-main: #1e293b;
            --text-muted: #64748b;
            --glass-border: rgba(255, 255, 255, 0.3);
            --glass-shadow: 0 8px 32px 0 rgba(31, 38, 135, 0.07);
        }

        /* App Background */
        .stApp {
            background: var(--bg-gradient);
            font-family: 'Inter', sans-serif;
        }

        /* Headers */
        h1, h2, h3, h4, h5, .stMarkdown h1, .stMarkdown h2, .stMarkdown h3 {
            font-family: 'Outfit', sans-serif !important;
            font-weight: 700 !important;
            color: #0f172a !important;
        }

        /* Glassmorphism Cards */
        .card, .mes-card, .lims-card, .qms-card {
            background: var(--surface) !important;
            backdrop-filter: blur(12px) !important;
            -webkit-backdrop-filter: blur(12px) !important;
            border: 1px solid var(--glass-border) !important;
            border-radius: 16px !important;
            padding: 24px !important;
            box-shadow: var(--glass-shadow) !important;
            margin-bottom: 24px !important;
            transition: transform 0.2s ease, box-shadow 0.2s ease;
        }
        
        .card:hover, .mes-card:hover, .lims-card:hover, .qms-card:hover {
            transform: translateY(-2px);
            box-shadow: 0 12px 40px 0 rgba(31, 38, 135, 0.1) !important;
        }

        /* Sidebar Styling */
        [data-testid="stSidebar"] {
            background-color: #ffffff !important;
            border-right: 1px solid #e2e8f0 !important;
        }
        
        .logo-container {
            padding: 20px 0;
            text-align: center;
            border-bottom: 1px solid #f1f5f9;
            margin-bottom: 20px;
        }
        
        .logo-text {
            font-family: 'Outfit', sans-serif;
            font-size: 2rem;
            font-weight: 800;
            background: linear-gradient(90deg, #2563eb, #3b82f6);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }

        /* Premium Buttons */
        .stButton button {
            border-radius: 10px !important;
            font-weight: 600 !important;
            padding: 0.6rem 1.2rem !important;
            transition: all 0.2s cubic-bezier(0.4, 0, 0.2, 1) !important;
            border: none !important;
        }
        
        .stButton button[kind="primary"] {
            background: linear-gradient(90deg, #2563eb, #3b82f6) !important;
            color: white !important;
            box-shadow: 0 4px 12px rgba(37, 99, 235, 0.2) !important;
        }
        
        .stButton button[kind="primary"]:hover {
            box-shadow: 0 6px 16px rgba(37, 99, 235, 0.3) !important;
            transform: scale(1.02);
        }

        /* Animations */
        @keyframes fadeIn {
            from { opacity: 0; transform: translateY(10px); }
            to { opacity: 1; transform: translateY(0); }
        }
        
        @keyframes pulse {
            0% { transform: scale(1); opacity: 1; }
            50% { transform: scale(1.05); opacity: 0.8; }
            100% { transform: scale(1); opacity: 1; }
        }

        .fade-in {
            animation: fadeIn 0.5s ease-out forwards;
        }

        /* Custom Badges */
        .premium-badge {
            padding: 6px 12px;
            border-radius: 20px;
            font-size: 0.75rem;
            font-weight: 600;
            letter-spacing: 0.025em;
            display: inline-flex;
            align-items: center;
            gap: 6px;
        }

        /* Workflow Graphics */
        .workflow-msg {
            color: var(--text-muted);
            font-size: 1rem;
            margin-bottom: 24px;
        }
        </style>
    """, unsafe_allow_html=True)

def main():
    st.set_page_config(
        page_title="DevMgt | Professional Deviation Management",
        page_icon="🚩",
        layout="wide",
        initial_sidebar_state="expanded"
    )
    init_state()
    inject_premium_styles()

    # Stylized Logo & Role Switcher in Sidebar
    st.sidebar.markdown('<div class="logo-container"><div class="logo-text">DevMgt</div><div style="font-size: 0.7rem; color: #64748b; font-weight: 600; letter-spacing: 2px;">ADVANCED QMS</div></div>', unsafe_allow_html=True)
    
    st.sidebar.markdown("### 👤 User Persona")
    roles = ["Production Operator", "Laboratory Analyst", "QA Lead", "Quality Investigator"]
    selected_role = st.sidebar.selectbox("Active Role", roles, index=roles.index(st.session_state.role), label_visibility="collapsed")
    
    if selected_role != st.session_state.role:
        st.session_state.role = selected_role
        # Enforce default screen for management roles
        if selected_role in ["QA Lead", "Quality Investigator"]:
            st.session_state.screen = "Deviation Management"
        else:
            # For MES/LIMS roles, reset to default (index 0)
            st.session_state.pop("screen", None)
        st.rerun()

    # RBAC Access Matrix
    role_access = {
        "Production Operator": ["MES"],
        "Laboratory Analyst": ["LIMS"],
        "QA Lead": ["QMS", "Deviation Management"],
        "Quality Investigator": ["QMS", "Deviation Management"]
    }
    
    available_screens = role_access.get(st.session_state.role, ["MES"])
    
    # Screen Selection Logic
    if st.session_state.get("screen_override"):
        st.session_state["screen"] = st.session_state.pop("screen_override")
        
    screen = st.sidebar.radio("Navigation", available_screens, key="screen", label_visibility="collapsed")

    if screen == "MES":
        mes_panel(visible=True)
        
        # Continuous Execution: Always enabled for Production Operators, otherwise check progress
        can_execute = (st.session_state.role == "Production Operator") or (st.session_state.step == 0) or ("lims_result" in st.session_state)
        
        if can_execute:
            st.markdown("<br>", unsafe_allow_html=True)
            button_label = "Execute MES → Send to LIMS" if len(st.session_state.lims_queue) == 0 else "Execute Next Batch → Add to LIMS Queue"
            if st.button(button_label, key=f"mes_exec_{st.session_state.batch_counter}", type="primary", use_container_width=True):
                # Increment batch counter always for new run
                if st.session_state.step > 0 or len(st.session_state.lims_queue) > 0:
                    st.session_state.batch_counter += 1
                
                # Reset flow flags for the new run logic
                st.session_state.show_deviation_alert = False
                
                # Switch to scenario
                st.session_state.current_scenario = SCENARIOS[(st.session_state.batch_counter - 1) % len(SCENARIOS)]
                scenario = st.session_state.current_scenario

                # Append to LIMS Queue instead of single sample
                new_sample = {
                    "Batch ID": f"BATCH-2026-{st.session_state.batch_counter:03d}",
                    "Process Step": scenario["process_step"],
                    "Equipment ID": scenario["equipment_id"],
                    "Sample Point": scenario["detection_point"],
                    "Scenario": scenario,
                    "Timestamp": time.strftime("%H:%M")
                }
                st.session_state.lims_queue.append(new_sample)
                
                # Append events to audit trail
                st.session_state.audit_trail.append({
                    "batch_id": new_sample["Batch ID"],
                    "time": time.strftime("%H:%M"), 
                    "event": f"MES Operations Started (Batch {st.session_state.batch_counter})", 
                    "operator": scenario["operator_mes"],
                    "cpp": f"Target {scenario['type']}: {scenario['target']}",
                    "equipment": scenario["equipment_id"],
                    "status": "RUNNING",
                    "deviation": False,
                    "acknowledged": False
                })
                st.session_state.audit_trail.append({
                    "batch_id": new_sample["Batch ID"],
                    "time": time.strftime("%H:%M"), 
                    "event": f"Data sent to LIMS (Batch {st.session_state.batch_counter})", 
                    "operator": "SYS-INT",
                    "cpp": "N/A",
                    "equipment": "LIMS-GATE-01",
                    "status": "SUCCESS",
                    "deviation": False,
                    "acknowledged": False
                })

                st.session_state.step = 1 # Mark flow as started
                st.session_state.log.append(f"Executed: MES for Batch {st.session_state.batch_counter}")
                st.success(f"Batch {st.session_state.batch_counter} completed successfully. Sample has been queued in LIMS for analysis.")
                st.rerun()
        else:
            st.info(f"MES is currently locked. Complete the investigation flow to release the system for the next run.")
    elif screen == "LIMS":
        lims_screen()
    elif screen == "QMS":
        qms_dashboard()
    elif screen == "Deviation Management":
        deviation_management_screen()

if __name__ == "__main__":
    main()