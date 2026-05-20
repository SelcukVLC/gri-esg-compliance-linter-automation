# GRI ESG Compliance Linter & Document Automation Engine

An NLP-driven regulatory compliance auditor and document automation engine that programmatically parses drafted corporate sustainability reports, audits their completeness against the global **GRI Standards (2021 Reference Framework)**, and dynamically generates styled corporate Word reports and widescreen PowerPoint slide decks.

This project represents a highly practical **RegTech (Regulatory Technology)** application, designed to automate the painful manual review and presentation cycles faced by ESG compliance auditors, research analysts, and investment banking teams.

---

## 🏛️ Financial & Industry Context

To be eligible for global sustainability funds and premier domestic indices (such as the **BIST Sustainability Index** in Turkey), public corporations are mandated to disclose environmental, social, and governance (ESG) metrics mapped to the **Global Reporting Initiative (GRI)** framework. 

Research departments and investment brokerages spend thousands of operational hours manually cross-referencing drafted corporate statements to verify that all mandatory disclosures (e.g., carbon emissions under *GRI 305*, water stewardship under *GRI 303*, or governance models under *GRI 2*) are fully accounted for and correctly cited. 

This engine solves this operational bottleneck by:
1. **Auditing** drafted manuscripts in seconds to pinpoint compliance gaps.
2. **Generating** structured audit reports for governance reviews.
3. **Compiling** presentation-ready decks for executive boards and institutional investors.

---

## ⚙️ System Workflow & Architecture

The following diagram illustrates the automated execution pipeline from a raw draft manuscript to final verified compliance outputs:

```mermaid
graph TD
    A[Start Pipeline: main.py] --> B[ESGDataManager]
    B -->|Checks / Generates| C[data/sample_sustainability_draft.docx]
    C --> D[ESGComplianceLinter]
    D -->|Parses & Audits| E{GRI Citation Checker}
    E -->|Extracts Citations| F[Cited Disclosures Grid]
    E -->|Finds Deficits| G[Compliance Gaps & Risks]
    F & G --> H[Console Report Output]
    H --> I[ESGPresentationEngine]
    H --> J[ESGReportEngine]
    I -->|Generates Widescreen Slide Deck| K[outputs/GRI_Compliance_Audit_Deck.pptx]
    J -->|Generates Styled Word Audit| L[outputs/GRI_Compliance_Audit_Report.docx]
```

---

## 🛠️ Core Features & Engineering Modules

1. **Automated Data Sandbox (`data_manager.py`):**
   - Programmatically generates a safe, sanitized mock sustainability report (`data/sample_sustainability_draft.docx`) containing sample chapters and specific GRI citations.
   - This ensures the entire repository is fully functional out of the box with **zero** external binary dependencies or confidentiality risks.

2. **Regex-Based Regulatory Linter (`linter.py`):**
   - Parses the target Word document paragraph-by-paragraph and table-by-table.
   - Uses optimized regular expressions to capture strict `GRI XXX` or loose `XXX-X` citation formats.
   - Cross-references matches against a 21-point master GRI baseline to calculate an overall **Compliance Score**.

3. **High-Fidelity PowerPoint Slide Generator (`presentation_engine.py`):**
   - Dynamically compiles a widescreen (16:9) PowerPoint deck (`outputs/GRI_Compliance_Audit_Deck.pptx`) utilizing modern corporate design principles.
   - Enforces an elite, Bocconi-inspired deep navy color palette (`#0F1E36`, `#1B3A4B`, `#2C5F7C`) with solid card-based container layouts, avoiding default templates.
   - Visualizes compliance metrics (Compliance Score, Total Cited, Outstanding Gaps) side-by-side.

4. **Styled Report Compiler (`report_engine.py`):**
   - Generates a beautifully formatted Microsoft Word audit report (`outputs/GRI_Compliance_Audit_Report.docx`).
   - Features structured cover pages, custom heading styles, beautifully padded data matrices, and an actionable 100% remediation roadmap.

---

## 📁 Repository Structure

```text
├── data/
│   └── sample_sustainability_draft.docx  # Programmatically generated sample report draft
├── outputs/
│   ├── GRI_Compliance_Audit_Deck.pptx    # Automatically compiled corporate presentation
│   └── GRI_Compliance_Audit_Report.docx  # Automatically compiled Word audit report
├── .gitignore                            # Strict exclusion rules blocking binary deliverables
├── README.md                             # High-impact documentation and workflow overview
├── data_manager.py                       # Directory builder and sandbox mock data generator
├── linter.py                             # Document parser and GRI compliance linter engine
├── main.py                               # Unified entry point and console logger interface
├── presentation_engine.py                # Premium PowerPoint shape, card, and slide builder
├── report_engine.py                      # Styled Word document compiler and roadmap formatter
└── requirements.txt                      # Python dependencies list
```

---

## 🚀 Setup & Execution (Sandbox Mode)

### 1. Installation
Install the necessary document processing libraries:
```bash
pip install -r requirements.txt
```

### 2. Run the Unified Pipeline
Execute the main entry point to run the sandbox audit:
```bash
python main.py
```

Upon execution, the pipeline will:
1. Initialize the directories and generate the sandbox manuscript.
2. Run the linter to verify citations.
3. Print a beautiful, color-coded audit summary in the terminal.
4. Compile and save the final slide deck and report inside the `outputs/` directory.

---

## 🔒 Confidentiality & Security Measures

> [!IMPORTANT]
> **To protect proprietary organizational data and adhere to copyright limits, all generated final deliverables (`outputs/*.docx`, `outputs/*.pptx`) and sample drafts (`data/*.docx`) are strictly excluded from this repository via `.gitignore`.**
>
> Running the python pipeline locally dynamically builds these files on the fly on your machine, proving engineering capabilities with zero leakage risk.
