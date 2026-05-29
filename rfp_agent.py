"""
SAP S/4HANA Brownfield/Bluefield RFP Response Generator

Single-agent pipeline:
  Phase 1 - Autonomous document reading via tool_runner
  Phase 2 - 12-section content generation with prompt caching (1-hour TTL)
  Phase 3 - Word (.docx) and/or PowerPoint (.pptx) assembly

Usage:
  python rfp_agent.py \
    --rfp customer_rfp.pdf \
    --readiness sap_readiness_check.xlsx \
    --atc atc_report.pdf \
    --customer "ACME Corp" \
    --conversion-type brownfield \
    --output proposal.docx \
    --also-pptx
"""

from __future__ import annotations

import argparse
import sys
import textwrap
from pathlib import Path

import anthropic


# ---------------------------------------------------------------------------
# SAP expert persona — large, stable, cached once per run
# ---------------------------------------------------------------------------

SAP_EXPERT_SYSTEM_PROMPT = """You are a senior SAP Solution Architect with 15+ years of experience \
in SAP S/4HANA transformations, specializing in brownfield and bluefield conversions. \
You have deep expertise in:

- SAP S/4HANA architecture, migration tools (SUM, DMO, SAP Migration Cockpit, SWPM)
- SAP Readiness Check analysis: custom code scope, add-on compatibility, business function gaps
- ABAP Test Cockpit (ATC) findings: priority classification, remediation planning, effort estimation
- SAP Activate methodology phases: Prepare, Explore, Realize, Deploy, Run
- SAP landscape design: 3-tier (DEV/QAS/PRD), sandbox, production copy strategies
- SAP data migration: LTMC, LTMOM, SAP MDG, legacy data cleansing approaches
- Integration landscape: SAP Integration Suite (CPI), BTP, RFC/BAPI simplification in S/4HANA
- Industry best practices for SAP transformations across manufacturing, retail, utilities, \
chemicals, oil & gas, public sector, and high-tech
- Organizational Change Management (OCM): training needs analysis, adoption strategies, \
role mapping, SAP Enable Now
- Testing strategies: SIT, UAT, regression, performance testing with SAP Solution Manager / Focused Build
- Commercial structuring: T&M, fixed-price, hybrid models; resource pyramids; risk contingency

When responding, be specific, quantitative, and professional. Use SAP terminology correctly. \
Tailor all content to the specific customer context, conversion type, and findings from the \
input documents."""


# ---------------------------------------------------------------------------
# Document-analysis prompt (Phase 1)
# ---------------------------------------------------------------------------

DOCUMENT_ANALYSIS_PROMPT = """\
You have access to the read_document tool. Use it to read ALL three documents listed below \
(RFP, SAP Readiness Check, ATC report). Read each file fully before forming conclusions.

After reading all documents, produce a structured analysis covering:

### 1. CUSTOMER PROFILE
- Company name, industry vertical, geography, revenue scale (if mentioned)
- Current SAP landscape (ECC version, modules, custom objects count)
- Conversion type: brownfield (in-place SUM migration) or bluefield (new system, data migration)
- Strategic drivers and business objectives from the RFP

### 2. SCOPE SUMMARY
- SAP modules in scope (FI/CO, MM, SD, PP, WM/EWM, HR, etc.)
- Number of company codes / plants / sales organizations
- Integration touchpoints (external systems, interfaces)
- Key custom developments mentioned

### 3. SAP READINESS CHECK FINDINGS
- Custom code volume: total objects, % requiring adaptation (high / medium / low priority)
- Add-on / ISV compatibility issues
- Deprecated features or function modules to replace
- S/4HANA simplification impacts (e.g., material ledger mandatory, new G/L migration)
- Estimated custom code remediation effort (hours or person-days if derivable)

### 4. ATC FINDINGS
- Total ATC messages by priority (error / warning / info)
- Top 5 most critical finding categories (e.g., dynamic SELECT, hardcoded client, \
SELECT *, unauthorized authority checks)
- Estimated remediation effort by priority tier
- Objects requiring functional retesting after code changes

### 5. TIMELINE INDICATORS
- RFP requested go-live date or project duration
- Any phasing requirements (e.g., by country, by business unit)
- Parallel run / cutover constraints

### 6. COMMERCIAL SIGNALS
- Budget range or ceiling (if disclosed)
- Preferred commercial model (fixed-price, T&M, outcome-based)
- Evaluation criteria weightings

### 7. RISKS AND CONSTRAINTS
- Top 3–5 project risks inferred from the documents
- Compliance or regulatory constraints
- Resource or organizational constraints

Be thorough and extract all quantitative data points available."""


# ---------------------------------------------------------------------------
# 12 proposal sections
# ---------------------------------------------------------------------------

PROPOSAL_SECTIONS = [
    {
        "key": "executive_summary",
        "title": "1. Executive Summary",
        "guidance": """\
Write a compelling 400-word executive summary that:
- Acknowledges the customer's strategic transformation goals
- Confirms the conversion approach (brownfield/bluefield) with rationale
- Highlights our differentiating capabilities and relevant reference clients
- States proposed go-live date and high-level investment range
- Closes with a confidence statement and commitment to partnership""",
    },
    {
        "key": "customer_industry_context",
        "title": "2. Customer Industry Profile & Business Context",
        "guidance": """\
Describe:
- Industry vertical trends and digital transformation pressures driving the SAP move
- The customer's competitive landscape and strategic imperatives
- How SAP S/4HANA specifically addresses their industry challenges (use SAP industry-specific \
capabilities: e.g., SAP S/4HANA for Manufacturing, Mill Products, Retail, Utilities as applicable)
- Current SAP landscape maturity assessment
- Business drivers inferred from the RFP (cost reduction, real-time analytics, regulatory, M&A)""",
    },
    {
        "key": "scope_understanding",
        "title": "3. Understanding of Scope",
        "guidance": """\
Detail:
- Modules and functional areas in scope with current vs target state
- Organizational scope: company codes, plants, sales orgs, controlling areas
- Geographic rollout scope
- Interface and integration scope (external systems, middleware)
- Data migration scope: master data objects, transactional data open items
- Custom code scope based on ATC/Readiness Check findings
- Explicitly OUT of scope items to manage expectations
- Key assumptions underlying this scope definition""",
    },
    {
        "key": "conversion_approach",
        "title": "4. SAP S/4HANA Conversion Approach",
        "guidance": """\
Explain the recommended conversion strategy:
- Brownfield: in-place system conversion using SUM + DMO; preserve existing configuration, \
custom code, and history; steps: prerequisite checks → production copy → SUM execution → \
SPDD/SPAU adaptation → technical validation → go-live
- Bluefield: new S/4HANA system; selective data migration; fresh implementation of target \
processes; legacy decommission plan
- Or a hybrid/selective data approach if warranted
- Rationale for chosen approach based on Readiness Check and ATC findings
- Key conversion tools: SUM, DMO, SAP Readiness Check, SAP Transformation Navigator
- Pre-conversion remediation plan for high-priority ATC findings
- Custom code adaptation strategy (adapt vs retire vs replace with standard)""",
    },
    {
        "key": "solution_approach",
        "title": "5. Detailed Solution Approach",
        "guidance": """\
Per SAP Activate methodology, describe each phase:

**Prepare Phase** (weeks 1–4):
- Project kickoff, system landscape setup, project standards
- SAP Activate Roadmap Viewer configuration
- Sandox system provisioning, infrastructure sizing

**Explore Phase** (weeks 5–12):
- Fit-to-standard workshops per module
- Delta design for gaps (custom code / configuration)
- Data migration design and legacy data assessment
- Integration design for all interfaces
- Test strategy and test case design

**Realize Phase** (weeks 13–30+):
- Configuration and development sprints (3-week cycles)
- Custom code remediation per ATC priority
- Unit testing and string testing
- Data migration mock runs (at least 2 dress rehearsals)
- Integration testing cycles

**Deploy Phase** (weeks 31–36+):
- User acceptance testing
- Performance & volume testing
- Cutover planning and rehearsal
- Hypercare preparation

**Run Phase** (post go-live):
- Hypercare support (4–8 weeks)
- Knowledge transfer and steady-state support model""",
    },
    {
        "key": "landscape_strategy",
        "title": "6. Landscape & Infrastructure Strategy",
        "guidance": """\
Detail:
- Recommended 3-system landscape: DEV → QAS → PRD (plus sandbox and production copy)
- Sizing recommendations: CPU, memory, storage for HANA DB (use SAP Quick Sizer as reference)
- Deployment model: SAP on cloud (AWS/Azure/GCP), on-premise, or hybrid
- HANA database edition: SAP HANA Enterprise or SAP HANA Cloud
- High-availability and disaster recovery architecture
- System refresh strategy during the project
- Transport management (CTS+) and release management approach
- Network and connectivity requirements
- SAP Solution Manager or SAP Cloud ALM for project and landscape management""",
    },
    {
        "key": "timeline",
        "title": "7. Project Timeline & Phasing",
        "guidance": """\
Provide:
- Overall project duration with start and target go-live date aligned to RFP requirements
- Phase-by-phase timeline in a textual Gantt-style description:
  e.g., "Prepare: Month 1 | Explore: Months 1–3 | Realize: Months 3–9 | Deploy: Months 9–11 | \
  Run: Month 12+"
- Key milestones with target dates: project kickoff, sandbox conversion, DEV conversion, \
  QAS conversion, UAT sign-off, production cutover
- If phased rollout (by country or BU): show Phase 1 and Phase 2 timelines
- Dependencies and critical path items
- Cutover weekend schedule (freeze → conversion → smoke test → go-live decision)
- Note any timeline risks and mitigation (e.g., delayed system access, ATC backlog)""",
    },
    {
        "key": "impact_assessment",
        "title": "8. Impact Assessment",
        "guidance": """\
Assess impacts across dimensions:
- **Functional impact**: processes changing significantly in S/4HANA \
  (e.g., new asset accounting, universal journal, inventory valuation, credit management)
- **Technical impact**: custom objects to retire, adapt, or re-engineer (quantify from ATC)
- **Data impact**: data model changes requiring migration (customer/vendor to Business Partner, \
  material ledger activation, etc.)
- **Integration impact**: RFCs/BAPIs deprecated; APIs to replace with OData/CPI
- **User impact**: Fiori UX adoption vs. classic SAP GUI; training needs by role
- **Infrastructure impact**: HANA hardware requirements vs. current DB
- **Business continuity impact**: downtime window for conversion, parallel run needs
- Risk heat map: likelihood vs. impact for top 5 risks with mitigation measures""",
    },
    {
        "key": "testing_strategy",
        "title": "9. Testing Strategy & Quality Assurance",
        "guidance": """\
Define the end-to-end testing approach:
- **Unit Testing**: developer-led, per object, coverage target ≥85%
- **String / Integration Testing (SIT)**: cross-module process flows, interface testing
- **User Acceptance Testing (UAT)**: business-led, end-to-end scenarios, 3-week window
- **Regression Testing**: automated where possible using SAP TAO / ecATT / third-party tools
- **Performance & Volume Testing**: batch job benchmarks, peak load simulation on HANA
- **Cutover Testing**: 2× full dress rehearsal cutover runs on production copy
- **Data Migration Testing**: 2× mock loads with reconciliation reports (record counts, \
  financial balances)
- Test management tooling: SAP Solution Manager Test Suite / SAP Cloud ALM Test Management
- Defect management process, severity classification (P1–P4), resolution SLAs
- Go/no-go criteria for each phase gate""",
    },
    {
        "key": "ocm",
        "title": "10. Organizational Change Management (OCM)",
        "guidance": """\
Present the OCM framework covering:
- **Stakeholder Analysis**: sponsor, champion, impacted business owners, end users by role
- **Change Impact Assessment**: process changes by department, user population affected
- **Communication Plan**: key messages, channels, frequency, audience segmentation
- **Training Strategy**:
  - Training needs analysis by role (Fiori / new processes)
  - Training delivery modes: classroom, e-learning (SAP Enable Now), train-the-trainer
  - Training schedule aligned to UAT and go-live
- **Resistance Management**: early adopter program, super-user network, change champion network
- **Organizational Readiness Assessment**: pre-go-live readiness scorecard
- **Post Go-Live Adoption Monitoring**: KPIs for adoption (login rates, support ticket trends)
- OCM resourcing: dedicated OCM lead + change champions embedded in business""",
    },
    {
        "key": "project_governance",
        "title": "11. Project Governance & Risk Management",
        "guidance": """\
Define the governance model:
- **Steering Committee**: executive sponsors (customer + SI), meets monthly, escalation path
- **Project Management Office (PMO)**: weekly status reports, RAID log, financial tracking
- **Workstream Leads**: functional (per module), technical, data migration, OCM, infrastructure
- **Operating Rhythm**: daily standups, weekly workstream syncs, bi-weekly steering updates
- **Decision-Making Matrix**: RACI for key decisions (scope change, go-live approval, \
  budget variance >10%)
- **Change Control Process**: scope change request → impact assessment → approval threshold
- **Risk Register**: top 10 risks with probability, impact, owner, mitigation, contingency
- **Issue Escalation**: P1 issues resolved in <24h, P2 in <72h
- **Quality Gates**: entry/exit criteria for each SAP Activate phase
- **Tooling**: MS Project / Smartsheet / SAP Cloud ALM for project tracking""",
    },
    {
        "key": "commercial_proposal",
        "title": "12. Commercial Proposal",
        "guidance": """\
Structure the commercial section:
- **Engagement Model**: recommend Fixed-Price for Realize phase deliverables; T&M for \
  Explore and hypercare; provide rationale
- **Resource Model**:
  - Onshore / nearshore / offshore split and rationale
  - Key roles: Project Manager, Solution Architect, Functional Consultants (per module), \
    ABAP developers, Basis/infrastructure, OCM lead, PMO
  - Peak resource count by phase (e.g., ramp-up in Realize, ramp-down post go-live)
- **Effort Estimate Summary** (indicative, in person-days by phase):
  - Prepare: X person-days
  - Explore: X person-days
  - Realize: X person-days (largest; includes dev, config, testing)
  - Deploy: X person-days
  - Run/Hypercare: X person-days
- **Investment Summary**:
  - Professional services: $X (or range)
  - SAP licenses (if applicable / RISE with SAP)
  - Infrastructure / cloud hosting
  - Total project investment range
- **Payment Milestones**: tied to phase-gate approvals
- **Assumptions and Exclusions** underpinning the estimate
- **Validity Period**: this proposal is valid for 90 days from submission date
- **Why Us**: 3 differentiators (certifications, accelerators, reference clients, delivery model)""",
    },
]


# ---------------------------------------------------------------------------
# Phase 1: document reading via beta tool_runner
# ---------------------------------------------------------------------------

def read_document(file_path: str) -> str:
    """
    Read and extract text content from a document file.
    Supports PDF, DOCX, DOC, XLSX, XLS, and TXT formats.
    Use this to read the customer RFP, SAP Readiness Check, and ATC report.

    Args:
        file_path: Path to the document file to read.

    Returns:
        Extracted text content, or error message if reading fails.
    """
    path = Path(file_path)
    if not path.exists():
        return f"ERROR: File not found: '{file_path}'"

    suffix = path.suffix.lower()

    if suffix == ".pdf":
        try:
            import pdfplumber
            with pdfplumber.open(file_path) as pdf:
                parts = []
                for i, page in enumerate(pdf.pages, 1):
                    text = page.extract_text()
                    if text and text.strip():
                        parts.append(f"[Page {i}]\n{text.strip()}")
                return "\n\n".join(parts) or "(PDF: no extractable text found)"
        except ImportError:
            return "ERROR: pdfplumber not installed. Run: pip install pdfplumber"
        except Exception as exc:
            return f"ERROR reading PDF: {exc}"

    elif suffix in (".docx", ".doc"):
        try:
            import docx2txt
            text = docx2txt.process(file_path)
            return text.strip() or "(DOCX: no extractable text found)"
        except ImportError:
            pass
        try:
            from docx import Document as DocxDoc
            doc = DocxDoc(file_path)
            parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
            for table in doc.tables:
                for row in table.rows:
                    cells = [c.text.strip() for c in row.cells if c.text.strip()]
                    if cells:
                        parts.append(" | ".join(cells))
            return "\n".join(parts) or "(DOCX: no extractable text found)"
        except Exception as exc:
            return f"ERROR reading DOCX: {exc}"

    elif suffix in (".xlsx", ".xls"):
        try:
            import openpyxl
            wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
            parts = []
            for name in wb.sheetnames:
                ws = wb[name]
                parts.append(f"\n[Sheet: {name}]")
                for row in ws.iter_rows(values_only=True):
                    cells = [str(c) for c in row if c is not None]
                    if cells:
                        parts.append(" | ".join(cells))
            return "\n".join(parts) or "(Excel: no data found)"
        except ImportError:
            return "ERROR: openpyxl not installed. Run: pip install openpyxl"
        except Exception as exc:
            return f"ERROR reading Excel: {exc}"

    elif suffix == ".txt":
        try:
            return path.read_text(encoding="utf-8", errors="replace")
        except Exception as exc:
            return f"ERROR reading TXT: {exc}"

    else:
        return (
            f"ERROR: Unsupported file format '{suffix}'. "
            "Supported formats: .pdf, .docx, .doc, .xlsx, .xls, .txt"
        )


def analyze_documents(
    client: anthropic.Anthropic,
    rfp_path: str,
    readiness_path: str,
    atc_path: str,
) -> str:
    """Phase 1: read all three documents autonomously and return structured analysis."""
    print("Phase 1: Analyzing input documents...")

    # Build the tool schema manually (beta_tool decorator not available in all SDK versions)
    tool_schema = {
        "name": "read_document",
        "description": (
            "Read and extract text content from a document file. "
            "Supports PDF, DOCX, DOC, XLSX, XLS, and TXT formats. "
            "Use this to read the customer RFP, SAP Readiness Check, and ATC report."
        ),
        "input_schema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Path to the document file to read.",
                }
            },
            "required": ["file_path"],
        },
    }

    messages = [
        {
            "role": "user",
            "content": (
                f"{DOCUMENT_ANALYSIS_PROMPT}\n\n"
                f"Document paths:\n"
                f"- Customer RFP: {rfp_path}\n"
                f"- SAP Readiness Check: {readiness_path}\n"
                f"- ATC Report: {atc_path}\n\n"
                "Read all three files now, then produce the structured analysis."
            ),
        }
    ]

    # Agentic loop: let Claude call read_document as many times as needed
    while True:
        response = client.messages.create(
            model="claude-opus-4-8",
            max_tokens=8000,
            thinking={"type": "adaptive"},
            tools=[tool_schema],
            system=[
                {
                    "type": "text",
                    "text": SAP_EXPERT_SYSTEM_PROMPT,
                    "cache_control": {"type": "ephemeral"},
                }
            ],
            messages=messages,
        )

        # Append assistant response
        messages.append({"role": "assistant", "content": response.content})

        if response.stop_reason == "end_turn":
            break

        if response.stop_reason == "tool_use":
            tool_results = []
            for block in response.content:
                if block.type == "tool_use":
                    print(f"  Reading: {block.input.get('file_path', '?')}")
                    result_text = read_document(block.input["file_path"])
                    tool_results.append(
                        {
                            "type": "tool_result",
                            "tool_use_id": block.id,
                            "content": result_text,
                        }
                    )
            messages.append({"role": "user", "content": tool_results})
        else:
            # Unexpected stop reason - extract whatever text we have
            break

    # Extract final analysis text
    analysis_parts = []
    for block in response.content:
        if hasattr(block, "type") and block.type == "text":
            analysis_parts.append(block.text)
    return "\n\n".join(analysis_parts)


# ---------------------------------------------------------------------------
# Phase 2: section generation with prompt caching
# ---------------------------------------------------------------------------

def generate_all_sections(
    client: anthropic.Anthropic,
    document_analysis: str,
    customer_name: str,
    conversion_type: str,
) -> dict[str, str]:
    """Phase 2: generate all 12 proposal sections, reusing cached context."""
    print("Phase 2: Generating proposal sections (with prompt caching)...")

    # Build cached system context: SAP expert + document analysis
    # Place cache_control on the last block so both blocks are cached together
    cached_system = [
        {
            "type": "text",
            "text": SAP_EXPERT_SYSTEM_PROMPT,
        },
        {
            "type": "text",
            "text": (
                f"## PROJECT CONTEXT\n\n"
                f"Customer: {customer_name}\n"
                f"Conversion Type: {conversion_type.title()}\n\n"
                f"## DOCUMENT ANALYSIS RESULTS\n\n"
                f"{document_analysis}"
            ),
            "cache_control": {"type": "ephemeral", "ttl": "1h"},
        },
    ]

    sections: dict[str, str] = {}
    total = len(PROPOSAL_SECTIONS)

    for i, section in enumerate(PROPOSAL_SECTIONS, 1):
        print(f"  [{i}/{total}] Generating: {section['title']}")
        response = client.messages.create(
            model="claude-opus-4-8",
            max_tokens=3000,
            system=cached_system,
            messages=[
                {
                    "role": "user",
                    "content": (
                        f"Generate the '{section['title']}' section for the SAP S/4HANA "
                        f"{conversion_type.title()} conversion proposal for {customer_name}.\n\n"
                        f"Section guidance:\n{section['guidance']}\n\n"
                        "Write in professional proposal language. Be specific, using data points "
                        "from the document analysis. Use markdown formatting (## subheadings, "
                        "bullet lists, bold key terms). Aim for 400–600 words."
                    ),
                }
            ],
        )
        section_text = ""
        for block in response.content:
            if hasattr(block, "type") and block.type == "text":
                section_text += block.text
        sections[section["key"]] = section_text

    return sections


# ---------------------------------------------------------------------------
# Phase 3a: Word document assembly
# ---------------------------------------------------------------------------

def _add_paragraph_from_markdown(doc, line: str) -> None:
    """Add a paragraph to a python-docx Document, interpreting simple markdown."""
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    stripped = line.strip()
    if not stripped:
        doc.add_paragraph("")
        return

    if stripped.startswith("### "):
        p = doc.add_heading(stripped[4:], level=3)
    elif stripped.startswith("## "):
        p = doc.add_heading(stripped[3:], level=2)
    elif stripped.startswith("# "):
        p = doc.add_heading(stripped[2:], level=1)
    elif stripped.startswith(("- ", "* ", "• ")):
        text = stripped[2:]
        p = doc.add_paragraph(style="List Bullet")
        # Handle **bold** inline
        _add_run_with_bold(p, text)
    elif stripped.startswith(("1. ", "2. ", "3. ")):
        text = stripped[3:]
        p = doc.add_paragraph(style="List Number")
        _add_run_with_bold(p, text)
    else:
        p = doc.add_paragraph()
        _add_run_with_bold(p, stripped)


def _add_run_with_bold(paragraph, text: str) -> None:
    """Add runs to a paragraph, making **text** bold."""
    import re
    parts = re.split(r"\*\*(.+?)\*\*", text)
    for idx, part in enumerate(parts):
        if not part:
            continue
        run = paragraph.add_run(part)
        run.bold = (idx % 2 == 1)  # odd indices are inside ** **


def create_word_document(
    sections: dict[str, str],
    output_path: str,
    customer_name: str,
    conversion_type: str,
) -> None:
    """Phase 3a: assemble the proposal as a Word .docx file."""
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    print(f"Phase 3: Assembling Word document → {output_path}")
    doc = Document()

    # --- Title page ---
    doc.add_paragraph("")
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_p.add_run(f"SAP S/4HANA {conversion_type.title()} Conversion")
    run.bold = True
    run.font.size = Pt(24)
    run.font.color.rgb = RGBColor(0x00, 0x5F, 0x87)  # SAP blue

    sub_p = doc.add_paragraph()
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = sub_p.add_run("Proposal Response")
    run2.bold = True
    run2.font.size = Pt(18)

    cust_p = doc.add_paragraph()
    cust_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cust_p.add_run(f"Prepared for: {customer_name}").font.size = Pt(14)

    import datetime
    date_p = doc.add_paragraph()
    date_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    date_p.add_run(datetime.date.today().strftime("%B %d, %Y")).font.size = Pt(12)

    doc.add_page_break()

    # --- Table of Contents (manual) ---
    toc_heading = doc.add_heading("Table of Contents", level=1)
    for section in PROPOSAL_SECTIONS:
        p = doc.add_paragraph(style="List Number")
        p.add_run(section["title"])
    doc.add_page_break()

    # --- Sections ---
    for section in PROPOSAL_SECTIONS:
        key = section["key"]
        content = sections.get(key, "(Section content not generated)")

        doc.add_heading(section["title"], level=1)
        for line in content.splitlines():
            _add_paragraph_from_markdown(doc, line)
        doc.add_page_break()

    doc.save(output_path)
    print(f"  Saved: {output_path}")


# ---------------------------------------------------------------------------
# Phase 3b: PowerPoint assembly
# ---------------------------------------------------------------------------

def create_powerpoint(
    sections: dict[str, str],
    output_path: str,
    customer_name: str,
    conversion_type: str,
) -> None:
    """Phase 3b: assemble the proposal as a PowerPoint .pptx file."""
    import re
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN

    print(f"Phase 3: Assembling PowerPoint → {output_path}")

    SAP_BLUE = RGBColor(0x00, 0x5F, 0x87)
    WHITE = RGBColor(0xFF, 0xFF, 0xFF)
    DARK_GRAY = RGBColor(0x33, 0x33, 0x33)

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6]  # completely blank

    def add_text_box(slide, text, left, top, width, height,
                     font_size=18, bold=False, color=None, align=PP_ALIGN.LEFT,
                     word_wrap=True):
        txBox = slide.shapes.add_textbox(
            Inches(left), Inches(top), Inches(width), Inches(height)
        )
        tf = txBox.text_frame
        tf.word_wrap = word_wrap
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(font_size)
        run.font.bold = bold
        if color:
            run.font.color.rgb = color
        return txBox

    def add_filled_rect(slide, left, top, width, height, fill_color):
        shape = slide.shapes.add_shape(
            1,  # MSO_SHAPE_TYPE.RECTANGLE
            Inches(left), Inches(top), Inches(width), Inches(height),
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
        shape.line.fill.background()
        return shape

    # --- Title slide ---
    slide = prs.slides.add_slide(blank_layout)
    add_filled_rect(slide, 0, 0, 13.33, 7.5, SAP_BLUE)
    add_text_box(
        slide,
        f"SAP S/4HANA {conversion_type.title()} Conversion",
        0.5, 1.8, 12.33, 1.2,
        font_size=36, bold=True, color=WHITE, align=PP_ALIGN.CENTER,
    )
    add_text_box(
        slide, "Proposal Response",
        0.5, 3.2, 12.33, 0.8,
        font_size=24, bold=False, color=WHITE, align=PP_ALIGN.CENTER,
    )
    add_text_box(
        slide, f"Prepared for: {customer_name}",
        0.5, 4.2, 12.33, 0.6,
        font_size=18, color=WHITE, align=PP_ALIGN.CENTER,
    )
    import datetime
    add_text_box(
        slide, datetime.date.today().strftime("%B %d, %Y"),
        0.5, 5.0, 12.33, 0.5,
        font_size=14, color=WHITE, align=PP_ALIGN.CENTER,
    )

    # --- Agenda slide ---
    agenda_slide = prs.slides.add_slide(blank_layout)
    add_filled_rect(agenda_slide, 0, 0, 13.33, 1.0, SAP_BLUE)
    add_text_box(
        agenda_slide, "Agenda",
        0.3, 0.1, 12.0, 0.8,
        font_size=24, bold=True, color=WHITE,
    )
    agenda_items = "\n".join(s["title"] for s in PROPOSAL_SECTIONS)
    txBox = agenda_slide.shapes.add_textbox(
        Inches(0.5), Inches(1.2), Inches(12.33), Inches(5.8)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, section in enumerate(PROPOSAL_SECTIONS):
        p = tf.add_paragraph() if i > 0 else tf.paragraphs[0]
        p.text = f"  {section['title']}"
        p.font.size = Pt(14)
        p.font.color.rgb = DARK_GRAY

    # --- One slide per section ---
    for section in PROPOSAL_SECTIONS:
        key = section["key"]
        raw_content = sections.get(key, "")

        # Extract up to 8 bullet points from the section text
        bullets = []
        for line in raw_content.splitlines():
            line = line.strip()
            # Remove markdown decorators
            line = re.sub(r"\*\*(.+?)\*\*", r"\1", line)
            if line.startswith(("- ", "* ", "• ")):
                bullets.append(line[2:].strip())
            elif re.match(r"^\d+\.\s", line):
                bullets.append(re.sub(r"^\d+\.\s+", "", line).strip())
            if len(bullets) >= 8:
                break

        # If no bullets found, use the first 3 non-empty sentences
        if not bullets:
            sentences = re.split(r"(?<=[.!?])\s+", raw_content.replace("\n", " "))
            bullets = [s.strip() for s in sentences if len(s.strip()) > 20][:4]

        slide = prs.slides.add_slide(blank_layout)

        # SAP blue header bar
        add_filled_rect(slide, 0, 0, 13.33, 1.1, SAP_BLUE)
        add_text_box(
            slide, section["title"],
            0.3, 0.15, 12.5, 0.8,
            font_size=22, bold=True, color=WHITE,
        )

        # Bullet content area
        if bullets:
            txBox = slide.shapes.add_textbox(
                Inches(0.5), Inches(1.3), Inches(12.33), Inches(5.8)
            )
            tf = txBox.text_frame
            tf.word_wrap = True
            for i, bullet in enumerate(bullets):
                p = tf.add_paragraph() if i > 0 else tf.paragraphs[0]
                p.text = f"• {bullet}"
                p.font.size = Pt(16)
                p.font.color.rgb = DARK_GRAY
                p.space_after = Pt(6)
        else:
            add_text_box(
                slide, "(Content to be customized)",
                0.5, 1.3, 12.33, 1.0,
                font_size=14, color=DARK_GRAY,
            )

    prs.save(output_path)
    print(f"  Saved: {output_path}")


# ---------------------------------------------------------------------------
# CLI entry point
# ---------------------------------------------------------------------------

def detect_conversion_type(document_analysis: str) -> str:
    """Infer brownfield vs bluefield from Phase 1 analysis text."""
    analysis_lower = document_analysis.lower()
    brownfield_hits = analysis_lower.count("brownfield") + analysis_lower.count("in-place") + analysis_lower.count("sum ")
    bluefield_hits = analysis_lower.count("bluefield") + analysis_lower.count("new implementation") + analysis_lower.count("greenfield")
    return "brownfield" if brownfield_hits >= bluefield_hits else "bluefield"


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Generate SAP S/4HANA RFP response proposal (Word/PowerPoint)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=textwrap.dedent("""\
            Examples:
              # Generate Word document
              python rfp_agent.py --rfp rfp.pdf --readiness readiness.xlsx \\
                --atc atc.pdf --customer "ACME Corp" --output proposal.docx

              # Generate both Word and PowerPoint
              python rfp_agent.py --rfp rfp.pdf --readiness readiness.xlsx \\
                --atc atc.pdf --customer "ACME Corp" --conversion-type brownfield \\
                --output proposal.docx --also-pptx
        """),
    )
    parser.add_argument("--rfp", required=True, help="Customer RFP file (PDF or DOCX)")
    parser.add_argument(
        "--readiness", required=True,
        help="SAP Readiness Check report (PDF, DOCX, or XLSX)",
    )
    parser.add_argument("--atc", required=True, help="ATC report (PDF or DOCX)")
    parser.add_argument("--customer", required=True, help='Customer name, e.g. "ACME Corp"')
    parser.add_argument(
        "--conversion-type",
        choices=["brownfield", "bluefield", "auto"],
        default="auto",
        help="Conversion approach (default: auto-detect from documents)",
    )
    parser.add_argument(
        "--output", required=True,
        help="Output file path (.docx or .pptx)",
    )
    parser.add_argument(
        "--also-pptx",
        action="store_true",
        help="Also generate a .pptx file alongside the primary output",
    )
    parser.add_argument(
        "--also-docx",
        action="store_true",
        help="Also generate a .docx file alongside the primary output",
    )

    args = parser.parse_args()

    # Validate input files
    for flag, path in [("--rfp", args.rfp), ("--readiness", args.readiness), ("--atc", args.atc)]:
        if not Path(path).exists():
            print(f"ERROR: {flag} file not found: '{path}'", file=sys.stderr)
            sys.exit(1)

    output_path = Path(args.output)
    if output_path.suffix.lower() not in (".docx", ".pptx"):
        print("ERROR: --output must end in .docx or .pptx", file=sys.stderr)
        sys.exit(1)

    # Initialise Anthropic client (reads ANTHROPIC_API_KEY from environment)
    client = anthropic.Anthropic()

    # Phase 1: document analysis
    document_analysis = analyze_documents(
        client, args.rfp, args.readiness, args.atc
    )
    if not document_analysis.strip():
        print("ERROR: Document analysis returned empty. Check input files.", file=sys.stderr)
        sys.exit(1)

    # Determine conversion type
    conversion_type = args.conversion_type
    if conversion_type == "auto":
        conversion_type = detect_conversion_type(document_analysis)
        print(f"  Auto-detected conversion type: {conversion_type}")

    # Phase 2: section generation
    sections = generate_all_sections(
        client, document_analysis, args.customer, conversion_type
    )

    # Phase 3: document assembly
    suffix = output_path.suffix.lower()
    stem = output_path.stem
    parent = output_path.parent

    if suffix == ".docx":
        create_word_document(sections, str(output_path), args.customer, conversion_type)
        if args.also_pptx:
            pptx_path = parent / f"{stem}.pptx"
            create_powerpoint(sections, str(pptx_path), args.customer, conversion_type)
    elif suffix == ".pptx":
        create_powerpoint(sections, str(output_path), args.customer, conversion_type)
        if args.also_docx:
            docx_path = parent / f"{stem}.docx"
            create_word_document(sections, str(docx_path), args.customer, conversion_type)

    print("\nDone! Proposal generated successfully.")


if __name__ == "__main__":
    main()
