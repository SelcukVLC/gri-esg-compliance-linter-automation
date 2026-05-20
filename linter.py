import re
import os
from docx import Document

class ESGComplianceLinter:
    """
    An NLP-driven regulatory compliance auditor that parses corporate sustainability reports
    and audits their GRI (Global Reporting Initiative) disclosure completeness.
    """
    
    # Master list of benchmark GRI standards for institutional ESG reporting
    BENCHMARK_STANDARDS = {
        # Universal Standards
        "GRI 2": "General Disclosures 2021",
        "GRI 3": "Material Topics 2021",
        # Economic Series (GRI 200)
        "GRI 201": "Economic Performance",
        "GRI 202": "Market Presence",
        "GRI 205": "Anti-corruption",
        "GRI 207": "Tax",
        # Environmental Series (GRI 300)
        "GRI 301": "Materials",
        "GRI 302": "Energy",
        "GRI 303": "Water and Effluents",
        "GRI 305": "Emissions",
        "GRI 306": "Waste",
        # Social Series (GRI 400)
        "GRI 401": "Employment",
        "GRI 403": "Occupational Health and Safety",
        "GRI 404": "Training and Education",
        "GRI 405": "Diversity and Equal Opportunity",
        "GRI 406": "Non-discrimination",
        "GRI 413": "Local Communities",
        "GRI 414": "Supplier Social Assessment",
        "GRI 415": "Public Policy",
        "GRI 416": "Customer Health and Safety",
        "GRI 418": "Customer Privacy"
    }

    def __init__(self, document_path):
        self.document_path = document_path
        self.cited_disclosures = set()
        self.audit_results = {}

    def extract_citations(self):
        """
        Parses the Word document paragraph by paragraph and cell by cell
        to extract GRI references using optimized regular expressions.
        """
        if not os.path.exists(self.document_path):
            raise FileNotFoundError(f"Target document not found at: {self.document_path}")

        doc = Document(self.document_path)
        all_text = []

        # Extract text from paragraphs
        for para in doc.paragraphs:
            if para.text.strip():
                all_text.append(para.text)

        # Extract text from tables to ensure absolute coverage
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        all_text.append(cell.text)

        full_content = "\n".join(all_text)

        # Regex patterns to capture various citation styles: "GRI 302", "GRI 302-1", or loose "302-1" references
        # Captures GRI followed by 3 digits, or standalone 3 digits starting with 2, 3, or 4 in a standard context
        gri_patterns = [
            r'\bGRI\s*(\d{3})\b',
            r'\b(2\d{2}|3\d{2}|4\d{2})-(?:\d+)\b',
            r'\b(?:GRI\s*)?(2\d{2}|3\d{2}|4\d{2})\b'
        ]

        found_standards = set()
        
        # Method 1: Strict matching for "GRI XXX"
        strict_matches = re.findall(r'\bGRI\s*(\d{3})\b', full_content, re.IGNORECASE)
        for match in strict_matches:
            standard_code = f"GRI {match}"
            if standard_code in self.BENCHMARK_STANDARDS:
                found_standards.add(standard_code)

        # Method 2: Loose matching for standard numbers "302-1", "305", etc.
        loose_matches = re.findall(r'\b(2\d{2}|3\d{2}|4\d{2})\b', full_content)
        for match in loose_matches:
            standard_code = f"GRI {match}"
            if standard_code in self.BENCHMARK_STANDARDS:
                found_standards.add(standard_code)

        # Special check for direct disclosure numbers
        sub_matches = re.findall(r'\b(2\d{2}|3\d{2}|4\d{2})-\d+\b', full_content)
        for match in sub_matches:
            standard_code = f"GRI {match}"
            if standard_code in self.BENCHMARK_STANDARDS:
                found_standards.add(standard_code)

        self.cited_disclosures = found_standards
        return self.cited_disclosures

    def perform_audit(self):
        """
        Compares cited disclosures against the global ESG benchmark,
        identifying compliance gaps and calculating readiness metrics.
        """
        self.extract_citations()

        cited_list = sorted(list(self.cited_disclosures))
        missing_standards = {}

        for code, desc in self.BENCHMARK_STANDARDS.items():
            if code not in self.cited_disclosures:
                missing_standards[code] = desc

        total_benchmark = len(self.BENCHMARK_STANDARDS)
        total_cited = len(self.cited_disclosures)
        compliance_score = (total_cited / total_benchmark) * 100 if total_benchmark > 0 else 0.0

        self.audit_results = {
            "total_benchmark_count": total_benchmark,
            "cited_count": total_cited,
            "cited_list": cited_list,
            "missing_count": len(missing_standards),
            "missing_standards": missing_standards,
            "compliance_score": round(compliance_score, 2)
        }
        
        return self.audit_results
