import os
from docx import Document
from docx.shared import Pt, Inches

class ESGDataManager:
    """
    Manages data folders and programmatically generates safe, non-proprietary
    mock sustainability draft reports to ensure the repository is runnable out-of-the-box.
    """
    
    def __init__(self, base_dir):
        self.base_dir = base_dir
        self.data_dir = os.path.join(base_dir, "data")
        self.sample_draft_path = os.path.join(self.data_dir, "sample_sustainability_draft.docx")

    def setup_directories(self):
        """Creates necessary directory structures."""
        os.makedirs(self.data_dir, exist_ok=True)
        os.makedirs(os.path.join(self.base_dir, "outputs"), exist_ok=True)

    def generate_mock_sustainability_draft(self, force=False):
        """
        Programmatically generates an elegant, sanitized mock Word document draft
        with specific GRI standards cited (and others intentionally omitted) to test the linter.
        """
        self.setup_directories()

        if os.path.exists(self.sample_draft_path) and not force:
            return self.sample_draft_path

        doc = Document()
        
        # Kapak Sayfası (Title Page)
        doc.add_paragraph("\n" * 4)
        title = doc.add_paragraph("ANNUAL SUSTAINABILITY REPORT DRAFT")
        title.runs[0].bold = True
        title.runs[0].font.size = Pt(28)
        
        subtitle = doc.add_paragraph("Global University & Apex Corp Joint Sustainability Initiative")
        subtitle.runs[0].italic = True
        subtitle.runs[0].font.size = Pt(14)
        
        doc.add_page_break()

        # Bölüm 1: Genel Bakış (Universal Disclosures)
        doc.add_heading("1. Corporate Profile & Governance Framework", level=1)
        doc.add_paragraph(
            "This report has been compiled in accordance with the GRI 2 (General Disclosures 2021) guidelines. "
            "Our organization is committed to providing absolute transparency regarding its structural and ethical policies."
        )
        
        doc.add_heading("1.1. Materiality Assessment (GRI 3)", level=2)
        doc.add_paragraph(
            "Based on double-materiality principles outlined in GRI 3 (Material Topics 2021), we identified "
            "our key structural areas of impact: Energy efficiency, carbon emissions, employee diversity, and data privacy."
        )

        # Bölüm 2: Ekonomik Etki (Economic Series)
        doc.add_heading("2. Financial Growth & Indirect Economic Impacts", level=1)
        doc.add_paragraph(
            "Under the disclosure guidelines of GRI 201, the direct economic value generated and distributed "
            "amounts to $45.8 Million in revenues, with a total operational overhead of $29.2 Million."
        )
        
        doc.add_heading("2.1. Market Presence (GRI 202)", level=2)
        doc.add_paragraph(
            "Consistent with standard entry-level wages defined in GRI 202, our minimum starting salaries "
            "exceed the local regulatory minimums by 24% on average across all operating regions."
        )
        doc.add_paragraph(
            "[AUDIT NOTE]: We have intentionally omitted tax reporting details (GRI 207) and anti-corruption measures "
            "due to pending structural reorganization. These compliance metrics will be added in future revisions."
        )

        # Bölüm 3: Çevresel Sorumluluk (Environmental Series)
        doc.add_heading("3. Environmental Footprint & Material Stewardship", level=1)
        doc.add_paragraph(
            "We aim to transition 100% of our operations to clean energy. Our electricity grid consumption is monitored "
            "closely under the GRI 302-1 standard. Total energy consumption within the organization is audited yearly."
        )
        
        doc.add_heading("3.1. Greenhouse Gas Emissions (GRI 305)", level=2)
        doc.add_paragraph(
            "Direct Scope 1 GHG emissions are tracked via the GRI 305-1 protocol, showing a 12% reduction year-over-year. "
            "Indirect Scope 2 GHG emissions (GRI 305-2) are audited under local utility factors."
        )
        doc.add_paragraph(
            "[AUDIT NOTE]: Water withdrawal statistics (GRI 303) and waste management processes (GRI 306) are currently "
            "under operational review and are not yet fully mapped into this draft version."
        )

        # Bölüm 4: Sosyal Sorumluluk (Social Series)
        doc.add_heading("4. Talent Management & Privacy Safeguards", level=1)
        doc.add_paragraph(
            "To support our human capital, employee turnover and recruitment are managed and reported under "
            "GRI 401 guidelines. Our workforce statistics show a highly stable retention rate."
        )
        
        doc.add_heading("4.1. Data Privacy and Information Security (GRI 418)", level=2)
        doc.add_paragraph(
            "Customer privacy is protected under strict regulatory frameworks. For the current period, zero substantiated "
            "complaints regarding customer data breaches were recorded, satisfying the GRI 418-1 disclosure metrics."
        )

        doc.save(self.sample_draft_path)
        return self.sample_draft_path
