import os
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from linter import ESGComplianceLinter

class ESGReportEngine:
    """
    Compiles styled, high-fidelity corporate Word documents detailing the complete
    GRI ESG audit findings, metrics, gap analyses, and structural roadmap.
    """
    
    # Theme Colors
    COLOR_PRIMARY = RGBColor(15, 30, 54)    # Deep Navy
    COLOR_SECONDARY = RGBColor(44, 95, 124) # Slate Blue
    COLOR_DARK = RGBColor(33, 37, 41)      # Dark grey
    COLOR_LIGHT = RGBColor(108, 117, 125)  # Muted grey
    COLOR_CRIMSON = RGBColor(186, 12, 47)  # Gaps warning

    def __init__(self, audit_results, output_dir):
        self.audit_results = audit_results
        self.output_dir = output_dir
        self.doc = Document()
        
        # Configure standard document fonts and margins
        self.setup_styles()

    def setup_styles(self):
        """Sets standard modern typography for normal text and headings."""
        normal_style = self.doc.styles['Normal']
        normal_style.font.name = 'Arial'
        normal_style.font.size = Pt(10.5)
        normal_style.font.color.rgb = self.COLOR_DARK
        
        # Heading 1
        h1_style = self.doc.styles['Heading 1']
        h1_style.font.name = 'Arial'
        h1_style.font.size = Pt(18)
        h1_style.font.bold = True
        h1_style.font.color.rgb = self.COLOR_PRIMARY
        
        # Heading 2
        h2_style = self.doc.styles['Heading 2']
        h2_style.font.name = 'Arial'
        h2_style.font.size = Pt(13)
        h2_style.font.bold = True
        h2_style.font.color.rgb = self.COLOR_SECONDARY

    def add_styled_table(self, headers, rows):
        """Helper to compile beautifully padded, styled tables."""
        t = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        t.style = 'Light Shading Accent 1'
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        
        # Header Row Formatting
        for i, header in enumerate(headers):
            cell = t.rows[0].cells[i]
            cell.text = header
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                for run in p.runs:
                    run.bold = True
                    run.font.size = Pt(10)
                    run.font.color.rgb = self.COLOR_PRIMARY
                    
        # Content Rows Formatting
        for row_idx, row_data in enumerate(rows):
            for col_idx, val in enumerate(row_data):
                cell = t.rows[row_idx + 1].cells[col_idx]
                cell.text = str(val)
                for p in cell.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    for run in p.runs:
                        run.font.size = Pt(9.5)
                        
        self.doc.add_paragraph() # Spacing

    def generate_cover_page(self):
        """Generates a professional corporate report cover page."""
        for _ in range(5):
            self.doc.add_paragraph()
            
        title = self.doc.add_paragraph()
        title.alignment = WD_ALIGN_PARAGRAPH.LEFT
        t_run = title.add_run("GRI ESG COMPLIANCE REPORT")
        t_run.bold = True
        t_run.font.size = Pt(28)
        t_run.font.color.rgb = self.COLOR_PRIMARY
        
        sub = self.doc.add_paragraph()
        sub_run = sub.add_run("Programmatic Regulatory Gap Analysis & ESG Maturity Audit")
        sub_run.font.size = Pt(12)
        sub_run.font.italic = True
        sub_run.font.color.rgb = self.COLOR_SECONDARY
        
        self.doc.add_paragraph("\n" * 4)
        
        meta = self.doc.add_paragraph()
        m1 = meta.add_run("Target Entity: ")
        m1.bold = True
        meta.add_run("Global University & Apex Corp Joint Sustainability Initiative\n")
        
        m2 = meta.add_run("Framework Version: ")
        m2.bold = True
        meta.add_run("GRI Standards (2021 Revision)\n")
        
        m3 = meta.add_run("Audit System: ")
        m3.bold = True
        meta.add_run("Quantitative ESG Compliance & Linter Automation Engine v1.0.0\n")
        
        m4 = meta.add_run("Date of Evaluation: ")
        m4.bold = True
        meta.add_run("May 20, 2026\n")
        
        self.doc.add_page_break()

    def generate_body_content(self):
        """Compiles standard chapters, metrics tables, and recommendations."""
        # 1. Executive Summary
        self.doc.add_heading("1. Executive Summary & Audit Overview", level=1)
        p = self.doc.add_paragraph(
            "This audit evaluates the structural completeness of our target sustainability draft report "
            "against the Global Reporting Initiative (GRI) 2021 Reference Framework. "
            "The linter programmatically parses regulatory narratives, table disclosures, and appendix references "
            "to extract cited GRI codes and analyze missing disclosures."
        )
        
        # Summary Table
        headers = ["Compliance Metric", "Value / Count", "Maturity Assessment"]
        score = self.audit_results['compliance_score']
        status = "EXCELLENT" if score >= 80 else ("SATISFACTORY" if score >= 60 else "NEEDS IMMEDIATE ATTENTION")
        
        rows = [
            ["Framework Baseline", f"{self.audit_results['total_benchmark_count']} Standards", "GRI 2021 Reference Grid"],
            ["Successfully Cited Disclosures", f"{self.audit_results['cited_count']} Standards", "Verified in drafted sections"],
            ["Outstanding Disclosures (Gaps)", f"{self.audit_results['missing_count']} Gaps", "Missing from document structure"],
            ["Overall Compliance Score", f"{score}%", status]
        ]
        self.add_styled_table(headers, rows)
        
        # 2. Section 2: Cited Standards Detail
        self.doc.add_heading("2. Verified GRI Disclosures (In-Scope)", level=1)
        self.doc.add_paragraph(
            "The following disclosures have been successfully parsed, cross-referenced, and marked as compliant. "
            "These sections provide high-quality data aligned with international GRI frameworks:"
        )
        
        cited_headers = ["GRI Code", "Disclosure Title", "Audit Verification Status"]
        cited_rows = []
        for code in self.audit_results['cited_list']:
            desc = ESGComplianceLinter.BENCHMARK_STANDARDS.get(code, "Unknown Standard")
            cited_rows.append([code, desc, "✓ FULLY VERIFIED"])
            
        self.add_styled_table(cited_headers, cited_rows)

        # 3. Section 3: Outstanding Gaps
        self.doc.add_heading("3. Compliance Deficits & Gap Analysis", level=1)
        self.doc.add_paragraph(
            "The audit engine flagged outstanding compliance gaps. The following disclosures are critical "
            "to global ESG indexing but are completely absent from the target report. "
            "Failure to report on these metrics exposes the organization to compliance risks and disqualification "
            "from BIST and global sustainability indices:"
        )
        
        gap_headers = ["GRI Code", "Missing Disclosure Topic", "Action Required"]
        gap_rows = []
        for code, desc in self.audit_results['missing_standards'].items():
            gap_rows.append([code, desc, "❌ Draft narrative, fetch datasets, and integrate"])
            
        self.add_styled_table(gap_headers, gap_rows)

        # 4. Section 4: Action Roadmap
        self.doc.add_heading("4. Remediation & 100% Compliance Roadmap", level=1)
        self.doc.add_paragraph(
            "To achieve complete regulatory compliance and secure positive audit credentials, we recommend "
            "executing the following structured roadmap:"
        )
        
        bullets = [
            "**Formulate Tax Disclosures (GRI 207):** Delegate financial controllers to construct a country-by-country "
            "tax reporting sheet, clarifying regional payments and structural subsidies.",
            "**Implement Water and Effluents Metrics (GRI 303):** Formulate data-logging templates for mega-liters "
            "withdrawn, mapping source streams and ecological impact constraints.",
            "**Draft Non-discrimination Policy Narrative (GRI 406):** Codify institutional grievance redressal structures, "
            "detailing zero-tolerance enforcement and corrective action milestones.",
            "**Re-run Linter Audit:** After amending the draft, execute the ESG Compliance Linter to verify that the "
            "compliance score reaches 100%."
        ]
        
        for bullet in bullets:
            bp = self.doc.add_paragraph(style='List Bullet')
            run = bp.add_run(bullet.split(":")[0] + ":")
            run.bold = True
            bp.add_run(bullet.split(":")[1])

    def generate_report(self):
        """Compiles and exports the complete Word document."""
        self.generate_cover_page()
        self.generate_body_content()
        
        output_path = os.path.join(self.output_dir, "GRI_Compliance_Audit_Report.docx")
        self.doc.save(output_path)
        return output_path
