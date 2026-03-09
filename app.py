import streamlit as st
import time
import os
import base64
import pandas as pd
import numpy as np
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime

# -------------------------
# Multi-Agent Framework Logic
# -------------------------
class AgenticOrchestrator:
    @staticmethod
    def add_thought(dev, agent, thought):
        timestamp = datetime.now().strftime("%H:%M:%S")
        if "AgentState" not in dev:
            dev["AgentState"] = {
                "TriageAgent": {"status": "Idle", "last_thought": ""},
                "ResourceAgent": {"status": "Idle", "last_thought": ""},
                "ScientificAgent": {"status": "Idle", "last_thought": ""},
                "ComplianceAgent": {"status": "Idle", "last_thought": ""}
            }
        
        st.session_state.agent_thoughts.append({
            "agent": agent,
            "thought": thought,
            "time": timestamp,
            "dev_id": dev.get("Deviation ID", "N/A")
        })
        
        if agent in dev["AgentState"]:
            dev["AgentState"][agent]["last_thought"] = thought
            dev["AgentState"][agent]["status"] = "Active"

    @staticmethod
    def triage_deviation(dev):
        AgenticOrchestrator.add_thought(dev, "TriageAgent", f"Analyzing telemetry for {dev['Batch ID']}...")
        time.sleep(0.5)
        severity = predict_severity(dev['Event'])
        AgenticOrchestrator.add_thought(dev, "TriageAgent", f"Predicted Severity: {severity}. Flagging for QA review.")
        dev['Severity'] = severity
        return severity

    @staticmethod
    def suggest_assignment(dev):
        AgenticOrchestrator.add_thought(dev, "ResourceAgent", "Cross-referencing lab bandwidth and expertise...")
        time.sleep(0.8)
        # Find analyst with lowest bandwidth and relevant expertise
        candidates = [a for a in st.session_state.analysts_availability if a["status"] == "Available"]
        if not candidates:
            return "Queue (All Analysts Busy)"
        
        # Simple scoring: lower bandwidth is better
        suggestion = min(candidates, key=lambda x: x["bandwidth"])
        AgenticOrchestrator.add_thought(dev, "ResourceAgent", f"Recommended: {suggestion['name']} ({suggestion['expertise']} specialist, {suggestion['bandwidth']}% load).")
        dev['SuggestedAssignee'] = suggestion['name']
        return suggestion['name']

    @staticmethod
    def analyze_scientific_evidence(dev):
        AgenticOrchestrator.add_thought(dev, "ScientificAgent", f"Scrubbing telemetry and batch logs for {dev['Batch ID']}...")
        time.sleep(1.2)
        evidence = [
            f"Detected 15% drop in actuator power 10s before {dev['Event']}.",
            f"Historical correlation with SOP-MNT-505 drift detected.",
            f"Batch {dev['Batch ID']} telemetry shows temperature oscillation within limit but trending high."
        ]
        dev["ScientificEvidence"] = evidence
        AgenticOrchestrator.add_thought(dev, "ScientificAgent", f"Correlation index 0.92 found between power draw and {dev['Event']}.")
        return evidence

    @staticmethod
    def validate_compliance(dev):
        AgenticOrchestrator.add_thought(dev, "ComplianceAgent", "Validating deviation against SOP-QA-DEV-10 and site-specific protocols...")
        time.sleep(1.0)
        AgenticOrchestrator.add_thought(dev, "ComplianceAgent", "Verified against CFR Part 11 and site-specific Quality Manual Rev 4.0.")
        dev["ComplianceValidation"] = True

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
    capa_text = doc_data.get('CAPAPlan')
    if not capa_text:
        capa_text = f"Corrective: {doc_data.get('Corrective', 'N/A')}\nPreventive: {doc_data.get('Preventive', 'N/A')}"
    doc.add_paragraph(capa_text)

    doc.add_heading('6.0 Agent Insights & Analysis', level=2)
    doc.add_paragraph(f"Triage Severity: {dev.get('Severity', 'N/A')}")
    doc.add_paragraph(f"Assigned Expert: {dev.get('SuggestedAssignee', 'N/A')}")
    
    doc.add_heading('7.0 Scientific Evidence Logs', level=3)
    for evid in dev.get("ScientificEvidence", []):
        doc.add_paragraph(f"- {evid}", style='List Bullet')
    
    doc.add_heading('8.0 Regulatory & SOP Compliance', level=3)
    if dev.get("AgentState", {}).get("ComplianceAgent", {}).get("last_thought"):
        doc.add_paragraph(dev["AgentState"]["ComplianceAgent"]["last_thought"])

    doc.add_heading('9.0 AI-Suggested Risk & Monitoring', level=2)
    doc.add_paragraph(f"Risk Assessment: {doc_data.get('RiskAssessment', 'N/A')}")
    doc.add_paragraph(f"Effectiveness Criteria: {doc_data.get('EffectivenessCriteria', 'N/A')}")
    doc.add_paragraph(f"Monitoring Plan: {doc_data.get('MonitoringPlan', 'N/A')}")

    doc.add_heading('10.0 Batch Disposition', level=2)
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

def render_document_preview_html(dev, doc_data=None):
    """Generates high-fidelity HTML preview of the deviation record."""
    if doc_data is None: doc_data = {}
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
<div style="padding: 10px; border: 1px solid #f1f5f9; border-radius: 4px; background: #fefce8; border-color: #fef08a;">
    <b>Corrective:</b> {doc_data.get('Corrective', 'N/A')}<br>
    <b>Preventive:</b> {doc_data.get('Preventive', 'N/A')}
</div>
</div>
<div style="margin-bottom: 20px;">
<div style="font-weight: 700; color: #1e3a8a; border-left: 4px solid #3b82f6; padding-left: 10px; margin-bottom: 10px; background: #eff6ff; padding-top: 5px; padding-bottom: 5px;">5.0 AGENTIC INSIGHTS & AI ANALYSIS</div>
<div style="display: grid; grid-template-columns: 1fr 1fr; gap: 15px; font-size: 0.85rem;">
    <div style="padding: 10px; background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 4px;">
        <b>Triage Severity:</b> {dev.get('Severity', 'N/A')}<br>
        <b>Expert Assigned:</b> {dev.get('SuggestedAssignee', 'N/A')}
    </div>
    <div style="padding: 10px; background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 4px;">
        <b>Risk Level:</b> {doc_data.get('RiskAssessment', 'Medium')}<br>
        <b>SOP Reference:</b> SOP-QA-DEV-10
    </div>
</div>
<div style="margin-top: 10px; padding: 10px; font-size: 0.85rem; background: #f0fdf4; border: 1px solid #bbf7d0; border-radius: 4px;">
    <b>Effectiveness Criteria:</b> {doc_data.get('EffectivenessCriteria', 'N/A')}
</div>
<div style="margin-top: 10px; padding: 10px; font-size: 0.85rem; background: #f0f9ff; border: 1px solid #bae6fd; border-radius: 4px;">
    <b>Monitoring Plan:</b> {doc_data.get('MonitoringPlan', 'N/A')}
</div>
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

    # Multi-Agent Hub State is now handled per-deviation in AgentState
    
    if "analysts_availability" not in st.session_state:
        st.session_state.analysts_availability = [
            {"name": "Analyst Sarah", "bandwidth": 20, "expertise": "Chromatography", "status": "Available"},
            {"name": "Analyst David", "bandwidth": 85, "expertise": "Microbiology", "status": "Busy"},
            {"name": "Analyst Elena", "bandwidth": 45, "expertise": "Buffer Prep", "status": "Available"},
            {"name": "Analyst Marcus", "bandwidth": 10, "expertise": "pH/Potentiometry", "status": "Available"}
        ]
    
    if "chat_history" not in st.session_state:
        st.session_state.chat_history = {} # Keyed by Deviation ID
        
    # Pre-populate Historical Records from app_v1 patterns
    if not st.session_state.acknowledged_deviations:
        st.session_state.acknowledged_deviations = [
            {
                "Batch ID": "BATCH-2026-000",
                "Deviation ID": "DEV-TEMP-000",
                "Time": "04:30",
                "Event": "Temperature Spike in Core Reactor",
                "Operator": "OP-ADMIN",
                "CPP": "Temperature: 39.2°C",
                "Equipment": "BIO-STR-505",
                "Deviation Type": "OOS DETECTED",
                "Status": "Completed",
                "Severity": "Critical",
                "WorkflowStep": 5,
                "LastDocPath": "investigationdocs/DevMgt_Record_DEV-TEMP-000_ARCHIVE.docx",
                "InvestigationData": {
                    "SelectedRootCause": "Cooling jacket valve malfunction",
                    "Impact": "Cell viability risk documented and mitigated via bypass.",
                    "ImmediateActions": "Engage secondary cooling, Isolate reactor",
                    "CorrectiveAction": "Valve replaced and pressure tested.",
                    "PreventiveAction": "Quarterly valve stress test added to PM log."
                }
            }
        ]
    
    if "agent_thoughts" not in st.session_state:
        st.session_state.agent_thoughts = [] # Global thought stream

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

def render_agent_tiles(dev):
    """Renders contextual agent status tiles for a specific deviation."""
    if "AgentState" not in dev:
        dev["AgentState"] = {
            "TriageAgent": {"status": "Idle", "last_thought": ""},
            "ResourceAgent": {"status": "Idle", "last_thought": ""},
            "ScientificAgent": {"status": "Idle", "last_thought": ""},
            "ComplianceAgent": {"status": "Idle", "last_thought": ""}
        }
    
    cols = st.columns(4)
    for i, (name, data) in enumerate(dev["AgentState"].items()):
        with cols[i]:
            status_color = "#10b981" if data["status"] == "Active" else "#94a3b8"
            st.markdown(f"""
                <div class='card' style='padding: 15px !important; margin-bottom: 20px; border-top: 3px solid {status_color} !important;'>
                    <div style='display: flex; align-items: center; gap: 10px;'>
                        <div style='width: 10px; height: 10px; border-radius: 50%; background: {status_color};'></div>
                        <span style='font-weight: 700; font-size: 0.85rem;'>{name}</span>
                    </div>
                    <p style='font-size: 0.75rem; color: var(--text-muted); margin: 5px 0 0 0; min-height: 40px;'>{data['last_thought'] or 'Waiting for task...'}</p>
                </div>
            """, unsafe_allow_html=True)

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
        # Recent events table with premium styling
        st.markdown("**Process Audit Trail (Real-time)**")
        events = st.session_state.audit_trail

        # Compact Header
        h_cols = st.columns([0.8, 2.0, 1.2, 1.2, 1.5, 1.2, 1.0, 1.5])
        headers = ["TIME", "EVENT", "OP", "CPP", "EQUIP", "STATUS", "DEV", "ACTION"]
        for col, head in zip(h_cols, headers):
            col.markdown(f"<p style='font-size: 0.65rem; color: var(--text-muted); font-weight: 800;'>{head}</p>", unsafe_allow_html=True)

        for idx, ev in enumerate(events):
            with st.container():
                c = st.columns([0.8, 2.0, 1.2, 1.2, 1.5, 1.2, 1.0, 1.5])
                c[0].markdown(f"<span style='font-size: 0.75rem;'>{ev['time']}</span>", unsafe_allow_html=True)
                c[1].markdown(f"<span style='font-size: 0.75rem; font-weight: 600;'>{ev['event']}</span>", unsafe_allow_html=True)
                c[2].markdown(f"<span style='font-size: 0.75rem;'>{ev['operator']}</span>", unsafe_allow_html=True)
                c[3].markdown(f"<span style='font-size: 0.75rem; font-family: monospace;'>{ev['cpp']}</span>", unsafe_allow_html=True)
                c[4].markdown(f"<span style='font-size: 0.75rem;'>{ev['equipment']}</span>", unsafe_allow_html=True)
                
                stat_color = "#10b981" if "OK" in ev["status"] or "NORMAL" in ev["status"] else "#ef4444"
                c[5].markdown(f"<div class='badge-premium' style='color: {stat_color}; border-color: {stat_color}33;'>{ev['status']}</div>", unsafe_allow_html=True)
                
                if ev["deviation"]:
                    c[6].markdown("<div class='badge-premium' style='color: #f59e0b; border-color: #f59e0b33;'>YES</div>", unsafe_allow_html=True)
                    if ev.get("acknowledged"):
                        c[7].button("ACKNOWLEDGED", key=f"ack_done_{idx}", disabled=True, type="secondary")
                    else:
                        if c[7].button("ACKNOWLEDGE", key=f"ack_{idx}", type="primary"):
                            ev["acknowledged"] = True
                            dev_id = ev.get("deviation_id", scenario.get("deviation_id", "N/A"))
                            st.session_state.acknowledged_deviations.append({
                                "Batch ID": ev.get("batch_id", "N/A"),
                                "Deviation ID": dev_id,
                                "Time": ev["time"],
                                "Event": ev["event"],
                                "Operator": ev["operator"],
                                "CPP": ev["cpp"],
                                "Equipment": ev["equipment"],
                                "Deviation Type": ev["status"],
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
        st.markdown(f"""
            <div class='card' style='background: rgba(255, 255, 255, 0.02);'>
                <div style='display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 25px;'>
                    <div>
                        <h3 style='margin: 0; font-size: 1.5rem; background: none; -webkit-text-fill-color: #fff;'>Analysis Report</h3>
                        <p style='color: var(--text-muted); font-size: 0.85rem;'>Analytical verification of critical process parameters</p>
                    </div>
                    <div class='badge-premium' style='background: rgba(239, 68, 68, 0.1); color: #ef4444; border-color: rgba(239, 68, 68, 0.2);'>
                        ● OOS DETECTED
                    </div>
                </div>

                <div style='display: grid; grid-template-columns: 1fr 1fr; gap: 30px; background: rgba(255, 255, 255, 0.03); padding: 20px; border-radius: 12px; border: 1px solid var(--glass-border);'>
                    <div>
                        <p style='font-size: 0.65rem; color: var(--text-muted); font-weight: 800; text-transform: uppercase;'>Parameter</p>
                        <p style='font-weight: 700; color: #f8fafc; font-size: 1.1rem; margin: 5px 0;'>{scenario['type']}</p>
                    </div>
                    <div>
                        <p style='font-size: 0.65rem; color: var(--text-muted); font-weight: 800; text-transform: uppercase;'>Observed Value</p>
                        <p style='font-weight: 900; color: #ef4444; font-size: 1.3rem; margin: 5px 0;'>{result['Observed']}</p>
                    </div>
                    <div>
                        <p style='font-size: 0.65rem; color: var(--text-muted); font-weight: 800; text-transform: uppercase;'>Specification</p>
                        <p style='font-weight: 700; color: #94a3b8; font-size: 0.9rem; margin: 5px 0;'>{result['Specification']}</p>
                    </div>
                    <div>
                        <p style='font-size: 0.65rem; color: var(--text-muted); font-weight: 800; text-transform: uppercase;'>Instrument</p>
                        <p style='font-weight: 700; color: #94a3b8; font-size: 0.9rem; margin: 5px 0;'>{scenario['instrument']}</p>
                    </div>
                </div>
            </div>
        """, unsafe_allow_html=True)
        
        # Sample Metadata in columns
        sample = st.session_state.get("lims_sample")
        if sample:
            st.markdown("<br>", unsafe_allow_html=True)
            m1, m2, m3 = st.columns(3)
            with m1: st.write("**Batch ID:**", sample.get("Batch ID"))
            with m2: st.write("**Location:**", sample.get("Equipment ID"))
            with m3: st.write("**Point:**", sample.get("Sample Point"))


def detection_panel(visible: bool):
    """Render Deviation Detection panel (kept small and clear)."""
    scenario = st.session_state.current_scenario
    with st.expander("Deviation Detection 🚩", expanded=visible):
        st.markdown(f"""
            <div class='card' style='background: rgba(245, 158, 11, 0.05); border-left: 4px solid #f59e0b;'>
                <p style='font-size: 0.7rem; color: #f59e0b; font-weight: 800; text-transform: uppercase;'>Automated System Flag</p>
                <h3 style='margin: 10px 0; background: none; -webkit-text-fill-color: #fff;'>OOS Result Detected</h3>
                <div class='badge-premium' style='background: rgba(245, 158, 11, 0.1); color: #f59e0b;'>DEVIATION RAISED</div>
                <p style='font-size: 0.85rem; color: #94a3b8; margin-top: 15px;'>
                    <b>TRIGGER:</b> Critical parameter drift at <b>{scenario['detection_point']}</b>
                </p>
            </div>
        """, unsafe_allow_html=True)


def operator_assessment_panel(visible: bool):
    """Render Operator Assessment panel (confirms severity and operator notes)."""
    scenario = st.session_state.current_scenario
    with st.expander("Operator Assessment 👩‍🔬", expanded=visible):
        st.markdown(f"""
            <div class='card' style='background: rgba(239, 68, 68, 0.05); border-left: 4px solid #ef4444;'>
                <p style='font-size: 0.7rem; color: #ef4444; font-weight: 800; text-transform: uppercase;'>Shift Verification</p>
                <h3 style='margin: 10px 0; background: none; -webkit-text-fill-color: #fff;'>{scenario['severity'].upper()} IMPACT</h3>
                <div class='badge-premium' style='background: rgba(239, 68, 68, 0.1); color: #ef4444;'>VERIFIED BY OPERATOR</div>
                <p style='font-size: 0.85rem; color: #94a3b8; margin-top: 15px;'>
                    <b>ASSESSMENT:</b> {scenario['type']} outside specification on equipment <b>{scenario['equipment_id']}</b>.
                </p>
            </div>
        """, unsafe_allow_html=True)


def root_cause_panel(visible: bool):
    """Render Root Cause & Impact panel with findings and immediate actions."""
    scenario = st.session_state.current_scenario
    with st.expander("Root Cause & Impact Analysis 🧾", expanded=visible):
        st.markdown(f"""
            <div class='card' style='background: rgba(37, 99, 235, 0.05); border-left: 4px solid var(--primary);'>
                <p style='font-size: 0.7rem; color: var(--primary); font-weight: 800; text-transform: uppercase;'>Technical Investigation</p>
                <h3 style='margin: 10px 0; background: none; -webkit-text-fill-color: #fff;'>Investigation Findings</h3>
                <div style='font-size: 0.85rem; color: #e2e8f0;'>
                    <p style='margin: 8px 0;'><b>ROOT CAUSE:</b> {scenario['root_cause']}</p>
                    <p style='margin: 8px 0;'><b>IMPACT:</b> {scenario['impact']}</p>
                </div>
            </div>
        """, unsafe_allow_html=True)


def qms_dashboard():
    """Renders a dynamic, data-driven Quality Management Dashboard."""
    st.markdown("""
        <div class='fade-in' style='margin-bottom: 30px;'>
            <h1 style='margin: 0; font-size: 2.5rem; background: linear-gradient(90deg, #1e293b, #475569); -webkit-background-clip: text; -webkit-text-fill-color: transparent;'>Enterprise Quality Hub</h1>
            <p style='color: var(--text-muted); font-size: 1.1rem;'>Strategic compliance & operational excellence oversight</p>
        </div>
    """, unsafe_allow_html=True)

    deviations = st.session_state.acknowledged_deviations
    
    # 1. KPI Metrics
    total_devs = len(deviations)
    completed_devs = len([d for d in deviations if d.get("Status") == "Completed"])
    critical_devs = len([d for d in deviations if d.get("Severity") in ["Critical", "Major"]])
    capa_execution = len([d for d in deviations if d.get("DocData") and d["DocData"].get("Saved")])
    
    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.markdown(f"""
            <div class='card' style='text-align: center; padding: 20px !important;'>
                <p style='color: var(--text-muted); font-size: 0.8rem; font-weight: 600; margin-bottom: 5px;'>TOTAL DEVIATIONS</p>
                <p style='font-size: 2.2rem; font-weight: 800; color: var(--primary); margin: 0;'>{total_devs}</p>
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
                <p style='font-size: 2.2rem; font-weight: 800; color: #10b981; margin: 0;'>0.8h</p>
            </div>
        """, unsafe_allow_html=True)
    with m4:
        st.markdown(f"""
            <div class='card' style='text-align: center; padding: 20px !important;'>
                <p style='color: var(--text-muted); font-size: 0.8rem; font-weight: 600; margin-bottom: 5px;'>COMPLIANCE GAIN</p>
                <p style='font-size: 2.2rem; font-weight: 800; color: #8b5cf6; margin: 0;'>+18%</p>
            </div>
        """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # 2. Trends & Records
    t_col1, t_col2 = st.columns([2, 1])
    with t_col1:
        st.markdown("### 📈 Compliance Velocity")
        trend_data = pd.DataFrame({
            "Month": ["Jan", "Feb", "Mar", "Apr", "May", "Jun"],
            "Incidents": [45, 38, 42, 30, 25, 12],
            "Resolved": [40, 42, 40, 35, 28, 15]
        })
        st.area_chart(trend_data.set_index("Month"), height=250)
        
        st.markdown("### 📋 CAPA & Record Registry")
        if not deviations:
            st.info("No quality records found.")
        else:
            for d in deviations[-5:]:
                st.markdown(f"""
                    <div class='card' style='padding: 15px !important; margin-bottom: 10px;'>
                        <div style='display: flex; justify-content: space-between; align-items: center;'>
                            <div>
                                <h4 style='margin: 0;'>{d['Batch ID']} - {d['Event']}</h4>
                                <p style='font-size: 0.75rem; color: var(--text-muted);'>{d['Time']} | Site: Global Operations</p>
                            </div>
                            <div class='badge-premium'>{d.get('Status', 'To-do')}</div>
                        </div>
                    </div>
                """, unsafe_allow_html=True)

    with t_col2:
        st.markdown("### 🛡️ Audit Readiness")
        compliance_rate = (completed_devs/total_devs*100) if total_devs > 0 else 100
        st.markdown(f"""
            <div class='card'>
                <p style='font-size: 0.8rem; color: var(--text-muted);'>TRUST INDEX</p>
                <h2 style='margin:0; color: {("#10b981" if compliance_rate > 90 else "#f59e0b")};'>{compliance_rate:.1f}%</h2>
                <div style='width: 100%; background: rgba(255,255,255,0.05); height: 8px; border-radius: 4px; margin: 15px 0;'>
                    <div style='width: {compliance_rate}%; background: var(--primary); height: 100%;'></div>
                </div>
                <p style='font-size: 0.75rem; color: var(--text-muted);'>ALCOA+ Principles Verified</p>
                <hr style='opacity: 0.1; margin: 20px 0;'>
                <button style='width: 100%; background: var(--primary); color: white; border: none; padding: 12px; border-radius: 8px; font-weight: 600; cursor: pointer;'>
                    Generate Audit Package
                </button>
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

# qms_screen removed as it is consolidated into qms_dashboard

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
    
    # CSS is now handled by inject_premium_styles to prevent duplication
    pass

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
    if "temp" in event or "cooling" in event or "thermal" in event:
        return [
            {"cause": "PID Loop Tuning Required", "confidence": 0.88, "citation": "Ref: Historical Drift Log #712"},
            {"cause": "Heat Exchanger Fouling", "confidence": 0.65, "citation": "Ref: Thermal Efficiency Model v2.1"},
            {"cause": "Cooling Valve Stiction", "confidence": 0.42, "citation": "Ref: Maintenance Records SOP-MNT-101"},
            {"cause": "Ambient Humidity Interference", "confidence": 0.15, "citation": "Ref: Site Environmental Monitor"}
        ]
    elif "pressure" in event or "leak" in event:
        return [
            {"cause": "Gasket Integrity Failure", "confidence": 0.92, "citation": "Ref: Gasket Life-Cycle Model"},
            {"cause": "Pressure Relief Valve Fatigue", "confidence": 0.74, "citation": "Ref: SOP-MNT-12, Sec 4.2"},
            {"cause": "Compressed Air Supply Drop", "confidence": 0.51, "citation": "Ref: Utility Monitoring System"},
            {"cause": "Pump Seal Wear", "confidence": 0.38, "citation": "Ref: Pump Vibration Analysis"}
        ]
    elif "ph" in event or "conductivity" in event:
        return [
            {"cause": "Sensor Calibration Error", "confidence": 0.95, "citation": "Ref: NIST Traceability Log"},
            {"cause": "Buffer Out-of-Spec", "confidence": 0.82, "citation": "Ref: Batch Record #BR-202"},
            {"cause": "Proportional Valve Clog", "confidence": 0.55, "citation": "Ref: CIP Recovery Data"},
            {"cause": "Incomplete Mixing Step", "confidence": 0.31, "citation": "Ref: Agitator RPM Log"}
        ]
    return [
        {"cause": "Equipment Mechanical Failure", "confidence": 0.60, "citation": "Ref: Asset History Log"},
        {"cause": "SOP v4.2 Non-Compliance", "confidence": 0.45, "citation": "Ref: QA Training Matrix"},
        {"cause": "Auxiliary Utility Interruption", "confidence": 0.25, "citation": "Ref: Site Energy Monitor"},
        {"cause": "Raw Material Lot Inconsistency", "confidence": 0.10, "citation": "Ref: Supplier COA Data"}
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

* Ensure all actions are logged as per **SOP-QA-DEV-10**.
* A re-validation of the **{dev['Equipment']}** Performance Qualification (PQ) status is recommended.
"""
    capa_response += "\nDigital Twin Signature: 🤖 Verification verified via LLM RAG-Ref: *CAPA-Global-Database*.\n"
    
    return capa_response, data

@st.dialog("Agentic Deviation Control", width="large")
def deviation_detail_modal(dev, role="QA Lead"):
    # Automated Triage (Ensures agent is never stuck in 'Waiting')
    if "AgentState" not in dev or dev["AgentState"]["TriageAgent"]["status"] == "Idle":
        AgenticOrchestrator.triage_deviation(dev)
        st.rerun()
    
    # Handle specialized hub actions
    modal_action = st.session_state.get("modal_action")
    if modal_action == "scientific" and "ScientificEvidence" not in dev:
        AgenticOrchestrator.analyze_scientific_evidence(dev)
        st.session_state.modal_action = None # Clear after trigger
        st.rerun()
    elif modal_action == "compliance" and "ComplianceValidation" not in dev:
        AgenticOrchestrator.validate_compliance(dev)
        st.session_state.modal_action = None # Clear after trigger
        st.rerun()

    # Initialize chat history for this specific deviation
    dev_id = dev.get("Deviation ID", "N/A")
    if dev_id not in st.session_state.chat_history:
        st.session_state.chat_history[dev_id] = [
            {"role": "assistant", "content": f"Hello, I am your **Multi-Agent Orchestrator**. I've already performed a preliminary triage on Batch {dev['Batch ID']}. How can I assist you with the RCA or CAPA today?"}
        ]
    
    # Layout: Main Content (Left) + AI Assistant Sidebar (Right)
    col_main, col_side = st.columns([2, 1])
    
    with col_main:
        st.markdown(f"""
            <div style='display: flex; justify-content: space-between; align-items: center; margin-bottom: 15px;'>
                <h2 style='margin: 0; background: none; -webkit-text-fill-color: #fff;'>🚩 Batch: {dev['Batch ID']}</h2>
                <div class='badge-premium' style='background: rgba(37, 99, 235, 0.1); color: var(--primary);'>
                    DEVIATION ID: {dev.get('Deviation ID', 'N/A')}
                </div>
            </div>
        """, unsafe_allow_html=True)
        
        actual_step = dev.get('WorkflowStep', 2)
        render_stepper(current_step=actual_step, role=role)
        
        st.markdown("<br>", unsafe_allow_html=True)
        
        # Industry Feature: Batch Risk Profile
        with st.container():
            st.markdown("""
                <div class='card' style='padding: 15px !important; background: rgba(255, 255, 255, 0.02);'>
                    <p style='font-size: 0.7rem; color: var(--text-muted); font-weight: 700; margin-bottom: 10px; text-transform: uppercase;'>Batch Risk Profile</p>
                    <div style='display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px;'>
                        <div style='text-align: center;'>
                            <div style='font-size: 0.9rem; font-weight: 800; color: #10b981;'>LOW</div>
                            <div style='font-size: 0.55rem; color: var(--text-muted);'>SAFETY</div>
                        </div>
                        <div style='text-align: center;'>
                            <div style='font-size: 0.9rem; font-weight: 800; color: #f59e0b;'>MID</div>
                            <div style='font-size: 0.55rem; color: var(--text-muted);'>PURITY</div>
                        </div>
                        <div style='text-align: center;'>
                            <div style='font-size: 0.9rem; font-weight: 800; color: #10b981;'>LOW</div>
                            <div style='font-size: 0.55rem; color: var(--text-muted);'>POTENCY</div>
                        </div>
                        <div style='text-align: center;'>
                            <div style='font-size: 0.9rem; font-weight: 800; color: #2563eb;'>92%</div>
                            <div style='font-size: 0.55rem; color: var(--text-muted);'>EFFICACY</div>
                        </div>
                    </div>
                </div>
            """, unsafe_allow_html=True)

        # Agent Insights Panel
        with st.expander("🤖 Agent Reasoning & Intelligence Matrix", expanded=True):
            tabs = st.tabs(["🎯 Triage", "⚖️ Assignment", "🔬 Scientific", "📜 Compliance"])
            
            with tabs[0]: # Triage
                if "Severity" not in dev:
                    AgenticOrchestrator.triage_deviation(dev)
                
                st.markdown(f"<div class='badge-premium' style='background: rgba(16, 185, 129, 0.1); color: #10b981; margin-bottom: 10px;'>● TRIAGE VERIFIED: {dev.get('Severity', 'N/A')}</div>", unsafe_allow_html=True)
                if dev.get("AgentState", {}).get("TriageAgent", {}).get("last_thought"):
                    st.markdown(f"<p style='font-size: 0.85rem; color: #1e293b; line-height: 1.4; font-weight: 500;'>{dev['AgentState']['TriageAgent']['last_thought']}</p>", unsafe_allow_html=True)

            with tabs[1]: # Assignment
                if "SuggestedAssignee" not in dev:
                    AgenticOrchestrator.suggest_assignment(dev)
                
                st.markdown(f"<div class='badge-premium' style='background: rgba(37, 99, 235, 0.1); color: var(--primary); margin-bottom: 10px;'>● AI-RECOMMENDED EXPERT: {dev.get('SuggestedAssignee', 'N/A')}</div>", unsafe_allow_html=True)
                if dev.get("AgentState", {}).get("ResourceAgent", {}).get("last_thought"):
                    st.markdown(f"<p style='font-size: 0.85rem; color: #1e293b; line-height: 1.4; font-weight: 500;'>{dev['AgentState']['ResourceAgent']['last_thought']}</p>", unsafe_allow_html=True)
            
            with tabs[2]: # Scientific
                if "ScientificEvidence" not in dev:
                    AgenticOrchestrator.analyze_scientific_evidence(dev)
                
                st.markdown("<div class='badge-premium' style='background: rgba(124, 58, 237, 0.1); color: var(--secondary); margin-bottom: 10px;'>● TELEMETRY SCRUB COMPLETE</div>", unsafe_allow_html=True)
                for evid in dev.get("ScientificEvidence", []):
                    st.markdown(f"<div style='font-size: 0.8rem; color: #1e293b; margin-bottom: 6px; font-weight: 500;'>🔬 {evid}</div>", unsafe_allow_html=True)
            
            with tabs[3]: # Compliance
                st.link_button("📕 Review SOP-QA-DEV-10", f"{st.session_state.get('url_base', '')}/?view_sop=1", use_container_width=True)
                if not dev.get("AgentState", {}).get("ComplianceAgent", {}).get("last_thought"):
                    AgenticOrchestrator.validate_compliance(dev)
                
                if dev.get("AgentState", {}).get("ComplianceAgent", {}).get("last_thought"):
                    st.markdown(f"<div class='card' style='padding: 10px !important; margin-top: 10px; background: rgba(255,255,255,0.02); font-size: 0.8rem; color: #1e293b; font-weight: 500;'>{dev['AgentState']['ComplianceAgent']['last_thought']}</div>", unsafe_allow_html=True)

        st.markdown("---")
        # Workflow Sections (Stage 2, 3, 4, 5) - Condensed for Agentic efficiency
        if actual_step == 2:
            st.markdown("#### Stage 2: Reporting")
            # Reporting Data handling (similar to before but more streamlined)
            if "ReportingData" not in dev:
                dev["ReportingData"] = simulate_llm_reporting(dev)
            st.json(dev["ReportingData"])
            if st.button("Confirm Reporting Data", type="primary", use_container_width=True):
                dev['WorkflowStep'] = 3
                st.rerun()
        
        elif actual_step == 3:
            st.markdown("#### Stage 3: Investigation")
            if "InvestigationData" in dev and dev["InvestigationData"].get("SelectedRootCause"):
                st.success(f"Root Cause Confirmed: {dev['InvestigationData']['SelectedRootCause']}")
                if st.button("Proceed to Documentation", type="primary", use_container_width=True):
                    dev['WorkflowStep'] = 4
                    st.rerun()
            else:
                st.info("Please use the AI Assistant on the right to finalize the Investigation.")

        elif actual_step == 4:
            st.markdown("#### Stage 4: Documentation")
            st.markdown(render_document_preview_html(dev, st.session_state.get(f"edit_capa_{dev_id}", {})), unsafe_allow_html=True)
            
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("✍️ Finalize & Sign Deviation", type="primary", use_container_width=True):
                # Generate actual DOCX
                doc_path = generate_deviation_docx(dev, st.session_state.get(f"edit_capa_{dev_id}", {}))
                dev["LastDocPath"] = doc_path
                dev["Status"] = "Completed"
                dev['WorkflowStep'] = 5
                st.success("Deviation Finalized. Record generated.")
                st.rerun()
                
        elif actual_step == 5:
            st.markdown("#### Stage 5: Implementation (Completed)")
            st.success("This investigation is finalized and logged in the Archive.")
            if "LastDocPath" in dev:
                with open(dev["LastDocPath"], "rb") as f:
                    st.download_button(
                        "💾 Download Official Record (DOCX)",
                        data=f,
                        file_name=os.path.basename(dev["LastDocPath"]),
                        use_container_width=True
                    )

    with col_side:
        st.markdown("### 💬 AI Assistant")
        
        # Initialize phase-based state for this deviation
        if "chat_phases" not in st.session_state:
            st.session_state.chat_phases = {}
        if dev_id not in st.session_state.chat_phases:
            st.session_state.chat_phases[dev_id] = "initial"
            
        phase = st.session_state.chat_phases[dev_id]
        
        chat_container = st.container(height=450)
        with chat_container:
            for msg in st.session_state.chat_history[dev_id]:
                if msg["role"] == "assistant":
                    phase_label = "System Orchestrator"
                    if phase == "rca_selection": phase_label = "RCA Analysis Phase"
                    elif phase == "capa_edit": phase_label = "CAPA Formulation Phase"
                    elif phase == "approved": phase_label = "Finalization Phase"
                    
                    st.markdown(f"""
                        <div class="chat-phase-indicator">🤖 {phase_label}</div>
                        <div class="chat-bubble-ai">{msg['content']}</div>
                    """, unsafe_allow_html=True)
                else:
                    with st.chat_message("user"):
                        st.markdown(msg["content"])
            
            # Interactive elements INSIDE chat container
            if phase == "rca_selection":
                causes = get_possible_root_causes(dev)
                st.markdown("<p style='font-size: 0.75rem; font-weight: 700; color: var(--text-muted); margin-top: 15px; text-transform: uppercase; letter-spacing: 0.05rem;'>Select Root Cause Intervention:</p>", unsafe_allow_html=True)
                for c in causes:
                    btn_label = f"🎯 {c['cause']} ({int(c['confidence']*100)}% Match)"
                    if st.button(btn_label, key=f"rca_btn_{dev_id}_{c['cause']}", help=c['citation'], use_container_width=True):
                        chosen_cause = c
                        st.session_state[f"temp_rca_{dev_id}"] = chosen_cause
                        
                        # Pre-populate CAPA data from Reference SCENARIOS (app_v1 style)
                        ref_scenario = next((s for s in SCENARIOS if s["root_cause"] == chosen_cause["cause"]), SCENARIOS[0])
                        
                        st.session_state[f"edit_capa_{dev_id}"] = {
                            "Impact": ref_scenario.get("impact", dev.get('ReportingData', {}).get('Impact', "Potential risk to product quality.")),
                            "Immediate": ", ".join(ref_scenario.get("immediate_action", ["Batch Hold", "QA Notified"])),
                            "Corrective": ref_scenario.get("root_cause", "Investigation pending."),
                            "Preventive": f"Update PM schedule for {dev['Equipment']} and retrain staff on {ref_scenario['process_step']}.",
                            "RiskAssessment": f"Risk to consumer safety remains low due to downstream {dev.get('Equipment')} validation. Internal batch impact potential: Medium.",
                            "EffectivenessCriteria": f"Zero recurrence of {chosen_cause['cause']} in next 5 batches. Validation results within ±2% of spec.",
                            "MonitoringPlan": f"Increased sampling frequency at {dev.get('CPP', 'N/A').split(':')[0]} for 48 hours post-corrective action.",
                            "Owner": st.session_state.get("user_role", "QA Investigator"),
                            "Date": time.strftime("%Y-%m-%d"),
                            "Approver": "Quality Lead",
                            "DetailedDescription": dev.get('ReportingData', {}).get('Nature', "Observed OOS event during production.")
                        }
                        
                        # Corrective action specifics based on app_v1 reference patterns
                        if "calibration" in chosen_cause["cause"].lower():
                            st.session_state[f"edit_capa_{dev_id}"]["Corrective"] = "Re-calibrate instrument against NIST standards."
                        elif "valve" in chosen_cause["cause"].lower():
                            st.session_state[f"edit_capa_{dev_id}"]["Corrective"] = "Replace faulty valve assembly and pressure test."
                        elif "sensor" in chosen_cause["cause"].lower():
                            st.session_state[f"edit_capa_{dev_id}"]["Corrective"] = "Replace sensor and perform 5-point verification."
                        
                        st.session_state.chat_phases[dev_id] = "capa_edit"
                        st.session_state.chat_history[dev_id].append({"role": "assistant", "content": "RCA Confirmed. I've generated a draft mitigation plan. Please review and edit the details as needed."})
                        st.rerun()

            elif phase == "capa_edit":
                # Show CAPA details directly in chat-like format (non-editable initially)
                edit_data = st.session_state[f"edit_capa_{dev_id}"]
                st.markdown(f"""
                    <div class='card' style='background: rgba(37, 99, 235, 0.05); border-left: 4px solid var(--primary);'>
                        <div style='display: flex; align-items: center; gap: 8px; margin-bottom: 12px;'>
                            <span style='font-size: 1.2rem;'>📝</span>
                            <p style='font-size: 0.9rem; margin: 0; font-weight: 800; font-family: "Outfit", sans-serif;'>DRAFT CAPA & DOCUMENTATION</p>
                        </div>
                        <div style='font-size: 0.85rem; color: #1e293b; font-weight: 500;'>
                            <p style='margin: 8px 0;'><b>IMPACT:</b> {edit_data['Impact']}</p>
                            <p style='margin: 8px 0;'><b>IMMEDIATE:</b> {edit_data['Immediate']}</p>
                            <p style='margin: 8px 0;'><b>CORRECTIVE:</b> {edit_data['Corrective']}</p>
                            <p style='margin: 8px 0;'><b>PREVENTIVE:</b> {edit_data['Preventive']}</p>
                        </div>
                        <hr style='margin: 15px 0; border: none; border-top: 1px solid rgba(255,255,255,0.1);'>
                        <p style='font-size: 0.7rem; color: var(--primary); font-weight: 800; text-transform: uppercase;'>🤖 AI DOCUMENTATION EXTENSION</p>
                        <div style='font-size: 0.75rem; color: #475569; font-weight: 500;'>
                            <p style='margin: 4px 0;'>• <b>RISK:</b> {edit_data.get('RiskAssessment', 'N/A')}</p>
                            <p style='margin: 4px 0;'>• <b>EFFECTIVENESS:</b> {edit_data.get('EffectivenessCriteria', 'N/A')}</p>
                            <p style='margin: 4px 0;'>• <b>MONITORING:</b> {edit_data.get('MonitoringPlan', 'N/A')}</p>
                        </div>
                    </div>
                """, unsafe_allow_html=True)
                
                if st.button("✅ Approve & Log to QMS", key=f"approve_btn_{dev_id}", use_container_width=True, type="primary"):
                    # Save finalized data back to deviation
                    dev["InvestigationData"] = {
                        "SelectedRootCause": st.session_state[f"temp_rca_{dev_id}"]["cause"],
                        "Impact": edit_data["Impact"],
                        "ImmediateActions": edit_data["Immediate"],
                        "CorrectiveAction": edit_data["Corrective"],
                        "PreventiveAction": edit_data["Preventive"],
                        "RiskAssessment": edit_data.get("RiskAssessment"),
                        "EffectivenessCriteria": edit_data.get("EffectivenessCriteria"),
                        "MonitoringPlan": edit_data.get("MonitoringPlan")
                    }
                    st.session_state.chat_phases[dev_id] = "approved"
                    st.session_state.chat_history[dev_id].append({"role": "assistant", "content": f"### ✅ Deviation Approved\n\n**QMS ID:** QMS-DEV-{dev['Batch ID']}\n**Status:** Logged & Registered\n\nThe deviation report for Batch {dev['Batch ID']} has been finalized with your edits. You can now proceed to documentation signing."})
                    st.rerun()
            
            elif phase == "approved":
                st.success("Workflow Complete: Deviation Logged in QMS")
                if st.button("Reset Chat Workflow", key=f"reset_btn_{dev_id}", use_container_width=True):
                    st.session_state.chat_phases[dev_id] = "initial"
                    st.rerun()

        # State-driven interactive area (below chat history - reduced for purely flow control)
        st.markdown("---")
        
        if phase == "initial":
            if st.button("🚀 Start Root Cause Analysis", use_container_width=True, type="primary"):
                st.session_state.chat_phases[dev_id] = "rca_selection"
                st.session_state.chat_history[dev_id].append({"role": "assistant", "content": "I've analyzed the batch telemetry. Please select the most likely root cause from my findings below:"})
                st.rerun()

        # Optional arbitrary chat input (still active but phase logic takes priority for flow)
        if prompt := st.chat_input("Ask about RCA, CAPA or SOPs..."):
            st.session_state.chat_history[dev_id].append({"role": "user", "content": prompt})
            
            # Logic to handle conversational updates to CAPA
            if phase == "capa_edit":
                lower_p = prompt.lower()
                updated = False
                current_capa = st.session_state[f"edit_capa_{dev_id}"]
                
                # Check for keywords and simple extraction
                for field in ["corrective", "preventive", "impact", "immediate"]:
                    if field in lower_p:
                        for trigger in [" to ", " is ", " should be "]:
                            if trigger in lower_p:
                                # Update Title-cased key
                                key = field.capitalize()
                                current_capa[key] = prompt.split(trigger, 1)[1].strip()
                                updated = True
                
                if updated:
                    st.session_state.chat_history[dev_id].append({"role": "assistant", "content": "Understood. I have updated the CAPA plan with your changes. Please review the updated card above."})
                else:
                    st.session_state.chat_history[dev_id].append({"role": "assistant", "content": f"I'm listening. You can say 'Change {field} to [New Action]' to update the plan."})
            else:
                st.session_state.chat_history[dev_id].append({"role": "assistant", "content": "I'm listening. Note: Please use the structured workflow above to finalize the deviation record."})
            st.rerun()

    if st.button("Close Control Center", use_container_width=True):
        st.session_state.current_view_dev = None
        st.rerun()

def deviation_management_screen():
    """Renders the primary Deviation Management interface with workflow tracking."""
    st.markdown("""
        <div class='fade-in' style='margin-bottom: 30px;'>
            <h1 style='margin: 0; font-size: 2.8rem; background: linear-gradient(90deg, #1e293b, #475569); -webkit-background-clip: text; -webkit-text-fill-color: transparent;'>Deviation Management</h1>
            <p style='color: var(--text-muted); font-size: 1.1rem;'>Closed-loop quality workflow engine</p>
        </div>
    """, unsafe_allow_html=True)
    
    # Premium Workflow Overview
    with st.container():
        st.markdown("<div style='margin-bottom: 40px;'>", unsafe_allow_html=True)
        render_stepper(current_step=1)
        st.markdown("</div>", unsafe_allow_html=True)

    # Acknowledged Deviations Log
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
        </style>""", unsafe_allow_html=True)
        
        # Table Columns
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
                row_cols[6].markdown(f'<span class="badge-premium" style="background: rgba(37, 99, 235, 0.1); color: var(--primary); font-size: 0.65rem;">{dev.get("Deviation Type", "N/A")}</span>', unsafe_allow_html=True)
                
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
        historical_deviations = [
            s for s in st.session_state.acknowledged_deviations
            if s.get("Status") == "Completed" and "LastDocPath" in s
        ]

        if not historical_deviations:
            st.info("No historical records available yet.")
        else:
            c1, c2, c3, c4 = st.columns([1, 1, 1, 2])
            with c1: st.write("**ID**")
            with c2: st.write("**Severity**")
            with c3: st.write("**Status**")
            with c4: st.write("**Actions**")
            st.markdown("---")

            for i, s in enumerate(historical_deviations):
                c1, c2, c3, c4 = st.columns([1, 1, 1, 2])
                with c1: st.write(f"**{s['Batch ID']}**")
                with c2: st.write(s['Severity'])
                with c3: st.write(f":green[{s.get('Status', 'Completed')}]")
                with c4:
                    col_a, col_b = st.columns(2)
                    with col_a:
                        if st.button("Open Record", key=f"open_ack_{i}", use_container_width=True):
                            st.session_state.current_view_dev = s
                            st.session_state.current_view_role = "Quality Investigator"
                            st.rerun()
                    with col_b:
                        doc_path = s["LastDocPath"]
                        if os.path.exists(doc_path):
                            with open(doc_path, "rb") as f:
                                st.download_button("💾 Download", data=f, file_name=os.path.basename(doc_path), key=f"dl_ack_{i}", use_container_width=True)
                        else:
                            st.button("💾 Download", disabled=True, key=f"dl_ack_{i}_disabled")

def ai_hub_screen():
    """High-end Agentic AI Command Center with advanced analytics."""
    st.markdown("""
        <div class='fade-in' style='margin-bottom: 40px;'>
            <div style='display: flex; justify-content: space-between; align-items: flex-end;'>
                <div>
                    <h1 style='margin: 0; font-size: 3.2rem; line-height: 1;'>AI Command Center</h1>
                    <p style='color: var(--text-muted); font-size: 1.1rem; margin-top: 10px;'>Orchestrating autonomous quality & compliance workflows.</p>
                </div>
                <div style='text-align: right;'>
                    <div class='badge-premium' style='background: rgba(16, 185, 129, 0.1); border-color: rgba(16, 185, 129, 0.2); color: #10b981;'>
                        ● SYSTEM HEALTH: OPTIMAL
                    </div>
                    <p style='font-size: 0.7rem; color: var(--text-muted); margin-top: 5px; font-weight: 600;'>LAST SYNC: JUST NOW</p>
                </div>
            </div>
        </div>
    """, unsafe_allow_html=True)

    # Executive Metrics Row
    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.markdown("""
            <div class='card metric-container'>
                <p class='metric-label'>Compliance Confidence</p>
                <p class='metric-value'>98.4%</p>
                <p style='font-size: 0.7rem; color: #10b981; margin: 0; font-weight: 700;'>↑ 2.1% (Safe)</p>
            </div>
        """, unsafe_allow_html=True)
    with m2:
        st.markdown("""
            <div class='card metric-container'>
                <p class='metric-label'>AI TAT Savings</p>
                <p class='metric-value'>74.2h</p>
                <p style='font-size: 0.7rem; color: var(--primary); margin: 0; font-weight: 700;'>Cumulative this week</p>
            </div>
        """, unsafe_allow_html=True)
    with m3:
        st.markdown("""
            <div class='card metric-container'>
                <p class='metric-label'>Active Agents</p>
                <p class='metric-value'>12</p>
                <p style='font-size: 0.7rem; color: var(--secondary); margin: 0; font-weight: 700;'>Orchestration Peak</p>
            </div>
        """, unsafe_allow_html=True)
    with m4:
        st.markdown("""
            <div class='card metric-container'>
                <p class='metric-label'>Risk Index</p>
                <p class='metric-value'>Low</p>
                <p style='font-size: 0.7rem; color: #94a3b8; margin: 0; font-weight: 700;'>Site Average</p>
            </div>
        """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # Main Hub Content
    col_main, col_stats = st.columns([2.2, 1])

    with col_main:
        # Active Workflows
        st.markdown("### 🚦 Intelligent Workflow Orchestrator")
        active_deviations = [d for d in st.session_state.acknowledged_deviations if d.get("Status") != "Completed"]
        
        if not active_deviations:
            st.markdown("""
                <div class='card' style='text-align: center; padding: 60px !important; background: rgba(37, 99, 235, 0.02);'>
                    <div style='font-size: 3rem; margin-bottom: 20px;'>✨</div>
                    <h3 style='margin: 0;'>All Clear</h3>
                    <p style='color: var(--text-muted);'>Agents are currently monitoring background telemetry. No active deviations found.</p>
                </div>
            """, unsafe_allow_html=True)
        else:
            for idx, dev in enumerate(active_deviations):
                with st.container():
                    st.markdown(f"""
                        <div class='card' style='border-left: 5px solid var(--primary) !important;'>
                            <div style='display: flex; justify-content: space-between; align-items: start;'>
                                <div style='flex: 1;'>
                                    <div style='display: flex; align-items: center; gap: 10px; margin-bottom: 8px;'>
                                        <div class='badge-premium' style='background: rgba(37, 99, 235, 0.1); color: var(--primary);'>LIVE WORKFLOW</div>
                                        <span style='font-family: "Outfit", sans-serif; font-weight: 800; font-size: 1.1rem;'>{dev['Batch ID']}</span>
                                    </div>
                                    <h4 style='margin: 0; background: none; -webkit-text-fill-color: initial; color: #fff !important;'>{dev['Event']}</h4>
                                    <p style='font-size: 0.8rem; color: var(--text-muted); margin-top: 5px;'>
                                        <b>EQUIPMENT:</b> {dev['Equipment']} &nbsp; | &nbsp; <b>IDENTIFIED:</b> {dev['Time']}
                                    </p>
                                </div>
                                <div style='text-align: right;'>
                                    <div class='badge-premium' style='background: rgba(235, 87, 87, 0.1); color: #EB5757; border-color: rgba(235, 87, 87, 0.2);'>
                                        {dev.get('Severity', 'Critical')}
                                    </div>
                                    <p style='font-size: 0.7rem; color: var(--text-muted); margin-top: 10px; font-weight: 700;'>STAGE: {FLOW_ORDER[dev.get('WorkflowStep', 2)].upper()}</p>
                                </div>
                            </div>
                        </div>
                    """, unsafe_allow_html=True)
                    if st.button("🎯 ORCHESTRATE INVESTIGATION", key=f"ai_orchestrate_{idx}", use_container_width=True, type="primary"):
                        st.session_state.current_view_dev = dev
                        st.session_state.current_view_role = "Quality Investigator"
                        st.rerun()

        # Archive Preview
        st.markdown("<br>", unsafe_allow_html=True)
        st.markdown("### 🗄️ Automated Records Archive")
        historical_records = [d for d in st.session_state.acknowledged_deviations if d.get("Status") == "Completed"]
        
        if not historical_records:
            st.caption("No historical records in current session.")
        else:
            grid_cols = st.columns(2)
            for i, h_dev in enumerate(historical_records[:4]):
                with grid_cols[i % 2]:
                    st.markdown(f"""
                        <div class='card' style='padding: 15px !important; border-bottom: 3px solid #10b981 !important;'>
                            <div style='display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px;'>
                                <span style='font-family: "Outfit", sans-serif; font-weight: 800; font-size: 0.9rem;'>{h_dev['Batch ID']}</span>
                                <div class='badge-premium' style='background: rgba(16, 185, 129, 0.1); color: #10b981; font-size: 0.55rem;'>DOCUMENTED</div>
                            </div>
                            <p style='font-size: 0.75rem; color: var(--text-muted); margin: 0;'>{h_dev['Event']}</p>
                        </div>
                    """, unsafe_allow_html=True)
                    if st.button("View Archive", key=f"hist_btn_{i}", use_container_width=True):
                        st.session_state.current_view_dev = h_dev
                        st.session_state.current_view_role = "Quality Investigator"
                        st.rerun()

    with col_stats:
        # Analytics Sidebar
        st.markdown("### 📊 Agent Intelligence")
        
        # Trend Chart (Simulated)
        import pandas as pd
        chart_data = pd.DataFrame({
            "Day": ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"],
            "Manual TAT": [12, 14, 11, 15, 13, 16, 14],
            "AI TAT": [4, 3, 5, 2, 4, 3, 2]
        })
        st.markdown("<p style='font-size: 0.75rem; color: var(--text-muted); font-weight: 700; margin-bottom: 5px;'>TAT TREND (AI VS MANUAL)</p>", unsafe_allow_html=True)
        st.line_chart(chart_data.set_index("Day"), height=150, use_container_width=True)

        st.markdown("""
            <div class='card'>
                <p style='font-size: 0.75rem; color: var(--text-muted); font-weight: 700;'>AGENTIC ACCURACY</p>
                <div style='display: flex; align-items: baseline; gap: 8px;'>
                    <h2 style='margin: 0; color: #10b981; background: none; -webkit-text-fill-color: #10b981;'>99.4%</h2>
                    <span style='font-size: 0.7rem; color: #10b981; font-weight: 700;'>↑ 0.2%</span>
                </div>
                <div style='width: 100%; background: rgba(16, 185, 129, 0.1); height: 6px; border-radius: 3px; margin-top: 10px;'>
                    <div style='width: 99%; background: #10b981; height: 100%; border-radius: 3px;'></div>
                </div>
                <p style='font-size: 0.65rem; color: var(--text-muted); margin-top: 8px;'>Based on 182 autonomous validations.</p>
            </div>
        """, unsafe_allow_html=True)

        st.markdown("### 🧪 Lab Bandwidth")
        for analyst in st.session_state.analysts_availability:
            color = "#10b981" if analyst["bandwidth"] < 50 else "#f59e0b" if analyst["bandwidth"] < 80 else "#ef4444"
            st.markdown(f"""
                <div style='margin-bottom: 12px;'>
                    <div style='display: flex; justify-content: space-between; font-size: 0.8rem;'>
                        <span style='font-weight: 600; color: #e2e8f0;'>{analyst['name']}</span>
                        <span style='font-weight: 800; color: {color};'>{analyst['bandwidth']}%</span>
                    </div>
                    <div style='width: 100%; background: rgba(255, 255, 255, 0.05); height: 4px; border-radius: 2px; margin-top: 4px;'>
                        <div style='width: {analyst['bandwidth']}%; background: {color}; height: 100%; border-radius: 2px;'></div>
                    </div>
                </div>
            """, unsafe_allow_html=True)

# Historical Records Modal Refactor (Simplified for brevity in trace)


def inject_premium_styles():
    """Injects high-end, GenAI-native aesthetics using Glassmorphism 2.0."""
    st.markdown("""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Outfit:wght@500;600;700;800&display=swap');

        :root {
            --primary: #2563eb;
            --primary-glow: rgba(37, 99, 235, 0.4);
            --secondary: #7c3aed;
            --secondary-glow: rgba(124, 58, 237, 0.3);
            --accent: #10b981;
            --bg-dark: #0f172a;
            --bg-gradient: radial-gradient(circle at 20% 0%, #1e293b 0%, #0f172a 100%);
            --glass: rgba(255, 255, 255, 0.03);
            --glass-border: rgba(255, 255, 255, 0.08);
            --glass-strong: rgba(255, 255, 255, 0.05);
            --text-main: #f8fafc;
            --text-muted: #94a3b8;
            --shadow: 0 8px 32px 0 rgba(0, 0, 0, 0.3);
        }

        /* Full App Reset */
        .stApp {
            background: var(--bg-gradient);
            font-family: 'Inter', sans-serif;
            color: var(--text-main);
        }

        /* Headers with Outfit font */
        h1, h2, h3, h4, h5, .stMarkdown h1, .stMarkdown h2, .stMarkdown h3 {
            font-family: 'Outfit', sans-serif !important;
            font-weight: 700 !important;
            letter-spacing: -0.02em !important;
            color: var(--text-main) !important;
            background: linear-gradient(90deg, #fff, #94a3b8);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }

        /* Glassmorphism Cards & Expanders */
        .card, div[data-testid="stExpander"], section[data-testid="stSidebar"] > div {
            background: var(--glass) !important;
            backdrop-filter: blur(16px) !important;
            -webkit-backdrop-filter: blur(16px) !important;
            border: 1px solid var(--glass-border) !important;
            border-radius: 20px !important;
            padding: 24px !important;
            box-shadow: var(--shadow) !important;
            transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1) !important;
            margin-bottom: 24px !important;
        }

        .card:hover {
            background: var(--glass-strong) !important;
            border-color: rgba(255, 255, 255, 0.15) !important;
            transform: translateY(-4px);
            box-shadow: 0 12px 40px 0 rgba(0, 0, 0, 0.4) !important;
        }

        /* Metrics & Analytics Display */
        .metric-card {
            padding: 15px;
            border-left: 4px solid var(--primary);
            background: rgba(255, 255, 255, 0.02);
            border-radius: 8px;
        }
        .metric-value {
            font-size: 2.5rem;
            font-weight: 800;
            font-family: 'Outfit', sans-serif;
            color: #fff;
            margin: 0;
            line-height: 1;
        }
        .metric-label {
            font-size: 0.7rem;
            color: var(--text-muted);
            text-transform: uppercase;
            letter-spacing: 0.1rem;
            font-weight: 700;
            margin-bottom: 5px;
        }

        /* Sidebar Customization */
        [data-testid="stSidebar"] {
            background: rgba(15, 23, 42, 0.7) !important;
            backdrop-filter: blur(20px) !important;
            border-right: 1px solid var(--glass-border) !important;
        }

        .logo-text {
            font-family: 'Outfit', sans-serif;
            font-size: 2.2rem;
            font-weight: 900;
            letter-spacing: -2px;
            background: linear-gradient(135deg, #3b82f6, #8b5cf6);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            text-align: center;
            width: 100%;
        }

        /* Premium Interactive Elements */
        .stButton>button {
            border-radius: 12px !important;
            font-weight: 600 !important;
            letter-spacing: 0.02em !important;
            transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1) !important;
            border: 1px solid var(--glass-border) !important;
            background: rgba(255, 255, 255, 0.03) !important;
            color: #f8fafc !important;
            padding: 0.75rem 1.5rem !important;
        }

        .stButton>button:hover {
            background: var(--primary) !important;
            border-color: var(--primary) !important;
            box-shadow: 0 0 20px var(--primary-glow) !important;
            transform: scale(1.02);
        }

        .stButton>button[kind="primary"] {
            background: linear-gradient(135deg, var(--primary), var(--secondary)) !important;
            border: none !important;
        }

        /* Chat UI Reconstruction */
        .chat-bubble-ai {
            background: rgba(37, 99, 235, 0.08) !important;
            backdrop-filter: blur(8px) !important;
            border: 1px solid rgba(37, 99, 235, 0.2) !important;
            border-radius: 16px 16px 16px 4px !important;
            padding: 18px !important;
            color: #1e293b !important;
            font-size: 0.95rem !important;
            line-height: 1.6 !important;
            box-shadow: 0 4px 15px rgba(0,0,0,0.1) !important;
            font-weight: 500 !important;
        }

        .chat-phase-indicator {
            font-size: 0.65rem;
            text-transform: uppercase;
            letter-spacing: 0.15rem;
            color: var(--primary);
            font-weight: 800;
            margin-bottom: 12px;
            display: flex;
            align-items: center;
            gap: 8px;
            opacity: 0.8;
        }

        /* Pulse & Shimmer Effects */
        @keyframes pulse-glow {
            0% { box-shadow: 0 0 0 0 var(--primary-glow); }
            70% { box-shadow: 0 0 0 10px rgba(37, 99, 235, 0); }
            100% { box-shadow: 0 0 0 0 rgba(37, 99, 235, 0); }
        }
        .active-agent {
            animation: pulse-glow 2s infinite;
        }

        /* Custom Scrollbar */
        ::-webkit-scrollbar { width: 5px; height: 5px; }
        ::-webkit-scrollbar-track { background: transparent; }
        ::-webkit-scrollbar-thumb { background: var(--glass-border); border-radius: 10px; }
        ::-webkit-scrollbar-thumb:hover { background: var(--primary); }

        /* Stepper Component */
        .stepper-row {
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 20px 0;
            position: relative;
        }
        .stepper-connector {
            flex: 1;
            height: 2px;
            background: var(--glass-border);
            margin: 0 15px;
            position: relative;
            top: -12px;
        }
        .stepper-connector-active {
            height: 100%;
            background: var(--primary);
            box-shadow: 0 0 10px var(--primary-glow);
            transition: width 1s ease;
        }
        .stepper-node {
            display: flex;
            flex-direction: column;
            align-items: center;
            width: 100px;
            z-index: 2;
        }
        .stepper-icon {
            width: 32px;
            height: 32px;
            border-radius: 50%;
            background: var(--bg-dark);
            border: 2px solid var(--glass-border);
            display: flex;
            align-items: center;
            justify-content: center;
            font-weight: 800;
            font-size: 0.8rem;
            color: var(--text-muted);
            transition: all 0.3s ease;
        }
        .stepper-node.active .stepper-icon {
            border-color: var(--primary);
            color: var(--primary);
            box-shadow: 0 0 15px var(--primary-glow);
            transform: scale(1.2);
        }
        .stepper-node.completed .stepper-icon {
            background: var(--primary);
            border-color: var(--primary);
            color: white;
        }
        .stepper-text {
            margin-top: 8px;
            font-size: 0.6rem;
            font-weight: 700;
            color: var(--text-muted);
            text-transform: uppercase;
            letter-spacing: 0.05rem;
        }
        .stepper-node.active .stepper-text { color: var(--text-main); }
        .stepper-node.completed .stepper-text { color: var(--primary); }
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

    # Top-level modal trigger
    if st.session_state.get("current_view_dev"):
        deviation_detail_modal(st.session_state.current_view_dev, st.session_state.current_view_role or "QA Lead")

    # Standalone AI Hub Section
    is_ai_hub = st.session_state.get("screen") == "AI Hub"
    if st.sidebar.button("✨ AGENTIC AI HUB", use_container_width=True, type="primary" if is_ai_hub else "secondary"):
        st.session_state.screen = "AI Hub"
        st.rerun()

    st.sidebar.markdown("---")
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

    # RBAC Access Matrix (Legacy Systems)
    role_access = {
        "Production Operator": ["MES"],
        "Laboratory Analyst": ["LIMS"],
        "QA Lead": ["QMS", "Deviation Management"],
        "Quality Investigator": ["QMS", "Deviation Management"]
    }
    
    st.sidebar.markdown("### 🔗 System Connectors")
    available_screens = role_access.get(st.session_state.role, ["MES"])
    
    # Screen Selection Logic
    if st.session_state.get("screen_override"):
        st.session_state["screen"] = st.session_state.pop("screen_override")
        
    # If the current screen is AI Hub, we don't show the radio selection as "active" in the same way
    radio_index = 0
    if st.session_state.get("screen") in available_screens:
        radio_index = available_screens.index(st.session_state.screen)
        
    screen_selection = st.sidebar.radio("Legacy Navigation", available_screens, index=radio_index, label_visibility="collapsed")

    # Routing Logic
    if not is_ai_hub:
        st.session_state.screen = screen_selection
    
    screen = st.session_state.screen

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
    elif screen == "AI Hub":
        ai_hub_screen()

if __name__ == "__main__":
    main()