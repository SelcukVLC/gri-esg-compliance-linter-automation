import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from linter import ESGComplianceLinter

class ESGPresentationEngine:
    """
    Compiles high-fidelity, presentation-ready corporate slide decks summarizing
    the ESG compliance audit results, utilizing modern corporate design principles.
    """
    
    # Premium Corporate Color Palette
    COLOR_NAVY_DARK = RGBColor(15, 30, 54)     # Primary dark background / title font (#0F1E36)
    COLOR_TEAL = RGBColor(27, 58, 75)          # Theme accent blue/teal (#1B3A4B)
    COLOR_SLATE = RGBColor(44, 95, 124)        # Secondary slate blue (#2C5F7C)
    COLOR_BACKGROUND = RGBColor(245, 246, 248) # Off-white card background (#F5F6F8)
    COLOR_WHITE = RGBColor(255, 255, 255)
    COLOR_TEXT_DARK = RGBColor(33, 37, 41)     # Dark charcoal font
    COLOR_TEXT_LIGHT = RGBColor(108, 117, 125) # Muted grey font
    COLOR_WARNING = RGBColor(186, 12, 47)      # Crimson red accent for gaps
    COLOR_SUCCESS = RGBColor(40, 167, 69)      # Green accent

    def __init__(self, audit_results, output_dir):
        self.audit_results = audit_results
        self.output_dir = output_dir
        self.prs = Presentation()
        
        # Set 16:9 widescreen slides (industry standard)
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)

    def add_background_to_slide(self, slide, color=COLOR_BACKGROUND):
        """Creates a solid background color shape behind the slide."""
        bg_shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5)
        )
        bg_shape.fill.solid()
        bg_shape.fill.fore_color.rgb = color
        bg_shape.line.fill.background() # No border
        return bg_shape

    def add_header(self, slide, title_text, category_text="ESG COMPLIANCE REPORT"):
        """Adds a standardized, elegant header to a content slide."""
        # Top banner category text
        cat_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.4))
        cat_tf = cat_box.text_frame
        cat_tf.word_wrap = True
        cat_tf.margin_left = cat_tf.margin_right = cat_tf.margin_top = cat_tf.margin_bottom = 0
        p_cat = cat_tf.paragraphs[0]
        p_cat.text = category_text.upper()
        p_cat.font.name = "Arial"
        p_cat.font.size = Pt(10)
        p_cat.font.bold = True
        p_cat.font.color.rgb = self.COLOR_SLATE

        # Primary slide title
        title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.7), Inches(11.7), Inches(0.6))
        title_tf = title_box.text_frame
        title_tf.word_wrap = True
        title_tf.margin_left = title_tf.margin_right = title_tf.margin_top = title_tf.margin_bottom = 0
        p_title = title_tf.paragraphs[0]
        p_title.text = title_text
        p_title.font.name = "Arial"
        p_title.font.size = Pt(24)
        p_title.font.bold = True
        p_title.font.color.rgb = self.COLOR_NAVY_DARK

    def create_title_slide(self):
        """Generates a stunning deep navy title slide."""
        slide_layout = self.prs.slide_layouts[6] # Blank slide
        slide = self.prs.slides.add_slide(slide_layout)
        self.add_background_to_slide(slide, self.COLOR_NAVY_DARK)

        # Title textbox
        title_box = slide.shapes.add_textbox(Inches(1.0), Inches(2.2), Inches(11.3), Inches(2.0))
        tf = title_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        
        p = tf.paragraphs[0]
        p.text = "GRI ESG Compliance Audit"
        p.font.name = "Arial"
        p.font.size = Pt(44)
        p.font.bold = True
        p.font.color.rgb = self.COLOR_WHITE
        
        # Subtitle
        p2 = tf.add_paragraph()
        p2.text = "Automated Regulatory Review & Gap Analysis Engine"
        p2.font.name = "Arial"
        p2.font.size = Pt(18)
        p2.font.color.rgb = self.COLOR_SLATE
        
        # Footer details
        footer_box = slide.shapes.add_textbox(Inches(1.0), Inches(5.5), Inches(11.3), Inches(1.0))
        ftf = footer_box.text_frame
        ftf.word_wrap = True
        ftf.margin_left = ftf.margin_right = ftf.margin_top = ftf.margin_bottom = 0
        
        pf1 = ftf.paragraphs[0]
        pf1.text = "Prepared by: Quantitative ESG Compliance Suite"
        pf1.font.name = "Arial"
        pf1.font.size = Pt(11)
        pf1.font.color.rgb = self.COLOR_WHITE
        
        pf2 = ftf.add_paragraph()
        pf2.text = "Data Scope: Global Reporting Initiative (GRI) Standard 2021 Reference Framework"
        pf2.font.name = "Arial"
        pf2.font.size = Pt(10)
        pf2.font.italic = True
        pf2.font.color.rgb = self.COLOR_SLATE

    def create_overview_slide(self):
        """Generates a summary slide showing score and audit metrics in side-by-side cards."""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        self.add_background_to_slide(slide)
        self.add_header(slide, "Audit Executive Summary", "Overview & Assessment")

        # 3 Metrics Cards (Side-by-Side)
        card_w = Inches(3.6)
        card_h = Inches(4.5)
        top_pos = Inches(1.8)
        left_positions = [Inches(0.8), Inches(4.8), Inches(8.8)]

        # Card 1: Compliance Score
        card1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left_positions[0], top_pos, card_w, card_h)
        card1.fill.solid()
        card1.fill.fore_color.rgb = self.COLOR_WHITE
        card1.line.fill.background()
        tf1 = card1.text_frame
        tf1.word_wrap = True
        tf1.margin_left = tf1.margin_right = tf1.margin_top = tf1.margin_bottom = Inches(0.4)
        
        p = tf1.paragraphs[0]
        p.text = "COMPLIANCE SCORE"
        p.font.name = "Arial"
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = self.COLOR_SLATE
        
        p_val = tf1.add_paragraph()
        p_val.text = f"{self.audit_results['compliance_score']}%"
        p_val.font.name = "Arial"
        p_val.font.size = Pt(56)
        p_val.font.bold = True
        # Green if >= 70%, otherwise warning
        p_val.font.color.rgb = self.COLOR_SUCCESS if self.audit_results['compliance_score'] >= 70.0 else self.COLOR_WARNING
        
        p_desc = tf1.add_paragraph()
        p_desc.text = "\nThis metric evaluates the proportion of expected GRI disclosures present in the audited report against our standard 21-point ESG baseline."
        p_desc.font.name = "Arial"
        p_desc.font.size = Pt(10)
        p_desc.font.color.rgb = self.COLOR_TEXT_LIGHT

        # Card 2: Cited Standards
        card2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left_positions[1], top_pos, card_w, card_h)
        card2.fill.solid()
        card2.fill.fore_color.rgb = self.COLOR_WHITE
        card2.line.fill.background()
        tf2 = card2.text_frame
        tf2.word_wrap = True
        tf2.margin_left = tf2.margin_right = tf2.margin_top = tf2.margin_bottom = Inches(0.4)
        
        p = tf2.paragraphs[0]
        p.text = "DISCLOSURES CITED"
        p.font.name = "Arial"
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = self.COLOR_SLATE
        
        p_val = tf2.add_paragraph()
        p_val.text = str(self.audit_results['cited_count'])
        p_val.font.name = "Arial"
        p_val.font.size = Pt(56)
        p_val.font.bold = True
        p_val.font.color.rgb = self.COLOR_TEAL
        
        p_desc = tf2.add_paragraph()
        p_desc.text = f"\nOut of {self.audit_results['total_benchmark_count']} benchmark guidelines, {self.audit_results['cited_count']} were actively cited in your report draft, indicating solid structural compliance."
        p_desc.font.name = "Arial"
        p_desc.font.size = Pt(10)
        p_desc.font.color.rgb = self.COLOR_TEXT_LIGHT

        # Card 3: Missing Standards
        card3 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left_positions[2], top_pos, card_w, card_h)
        card3.fill.solid()
        card3.fill.fore_color.rgb = self.COLOR_WHITE
        card3.line.fill.background()
        tf3 = card3.text_frame
        tf3.word_wrap = True
        tf3.margin_left = tf3.margin_right = tf3.margin_top = tf3.margin_bottom = Inches(0.4)
        
        p = tf3.paragraphs[0]
        p.text = "OUTSTANDING GAPS"
        p.font.name = "Arial"
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = self.COLOR_SLATE
        
        p_val = tf3.add_paragraph()
        p_val.text = str(self.audit_results['missing_count'])
        p_val.font.name = "Arial"
        p_val.font.size = Pt(56)
        p_val.font.bold = True
        p_val.font.color.rgb = self.COLOR_WARNING
        
        p_desc = tf3.add_paragraph()
        p_desc.text = f"\n{self.audit_results['missing_count']} disclosure gaps remain. These crucial topics are missing from the report structure and must be added before submitting for certification."
        p_desc.font.name = "Arial"
        p_desc.font.size = Pt(10)
        p_desc.font.color.rgb = self.COLOR_TEXT_LIGHT

    def create_cited_slide(self):
        """Creates a grid of all cited standards in the report."""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        self.add_background_to_slide(slide)
        self.add_header(slide, "Compliance Successes: Cited GRI Standards", "Disclosure Coverage")

        # Two-column layout container
        list_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(11.7), Inches(5.0))
        tf = list_box.text_frame
        tf.word_wrap = True
        
        p = tf.paragraphs[0]
        p.text = "The following GRI disclosures were successfully matched and verified in the draft document:"
        p.font.name = "Arial"
        p.font.size = Pt(12)
        p.font.italic = True
        p.font.color.rgb = self.COLOR_TEXT_DARK
        tf.add_paragraph()

        # Print the cited standards neatly
        cited_list = self.audit_results['cited_list']
        if not cited_list:
            p_none = tf.add_paragraph()
            p_none.text = "• No cited standards found."
            p_none.font.size = Pt(14)
            p_none.font.color.rgb = self.COLOR_WARNING
        else:
            # We will use columns by placing two distinct textboxes for premium visual balance
            mid = (len(cited_list) + 1) // 2
            col1_list = cited_list[:mid]
            col2_list = cited_list[mid:]
            
            # Left Column Textbox
            col1_box = slide.shapes.add_textbox(Inches(0.8), Inches(2.4), Inches(5.5), Inches(4.3))
            c1_tf = col1_box.text_frame
            c1_tf.word_wrap = True
            for i, code in enumerate(col1_list):
                p_item = c1_tf.paragraphs[0] if i == 0 else c1_tf.add_paragraph()
                p_item.text = f"✓ {code}: {ESGComplianceLinter.BENCHMARK_STANDARDS[code]}"
                p_item.font.name = "Arial"
                p_item.font.size = Pt(13)
                p_item.font.bold = True
                p_item.font.color.rgb = self.COLOR_TEAL
            
            # Right Column Textbox
            if col2_list:
                col2_box = slide.shapes.add_textbox(Inches(6.8), Inches(2.4), Inches(5.5), Inches(4.3))
                c2_tf = col2_box.text_frame
                c2_tf.word_wrap = True
                for i, code in enumerate(col2_list):
                    p_item = c2_tf.paragraphs[0] if i == 0 else c2_tf.add_paragraph()
                    p_item.text = f"✓ {code}: {ESGComplianceLinter.BENCHMARK_STANDARDS[code]}"
                    p_item.font.name = "Arial"
                    p_item.font.size = Pt(13)
                    p_item.font.bold = True
                    p_item.font.color.rgb = self.COLOR_TEAL

    def create_gaps_slide(self):
        """Displays key outstanding gaps in a styled cautionary container."""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        self.add_background_to_slide(slide)
        self.add_header(slide, "Outstanding Gaps & Compliance Deficits", "Regulatory Risks")

        # Caution container card
        gap_card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.8), Inches(11.7), Inches(4.8))
        gap_card.fill.solid()
        gap_card.fill.fore_color.rgb = self.COLOR_WHITE
        gap_card.line.color.rgb = self.COLOR_WARNING
        gap_card.line.width = Pt(1.5)
        
        gtf = gap_card.text_frame
        gtf.word_wrap = True
        gtf.margin_left = gtf.margin_right = gtf.margin_top = gtf.margin_bottom = Inches(0.4)
        
        p = gtf.paragraphs[0]
        p.text = "⚠️ THE FOLLOWING REQUIRED ESG STANDARDS ARE ABSENT IN CURRENT DRAFT:"
        p.font.name = "Arial"
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = self.COLOR_WARNING
        
        gtf.add_paragraph() # spacing

        missing = self.audit_results['missing_standards']
        if not missing:
            p_none = gtf.add_paragraph()
            p_none.text = "Congratulations! Zero gaps detected. The report is fully compliant."
            p_none.font.size = Pt(14)
            p_none.font.color.rgb = self.COLOR_SUCCESS
        else:
            # Show a select subset of missing standards so it fits nicely
            missing_items = list(missing.items())
            
            # Divide into two columns for layout premium balance
            mid = (len(missing_items) + 1) // 2
            col1 = missing_items[:mid]
            col2 = missing_items[mid:]
            
            # Create internal sub textboxes for layout
            sub_col1_box = slide.shapes.add_textbox(Inches(1.2), Inches(2.6), Inches(5.2), Inches(3.6))
            s1_tf = sub_col1_box.text_frame
            s1_tf.word_wrap = True
            for i, (code, desc) in enumerate(col1[:8]):  # Cap at 8 per column to prevent overflow
                p_item = s1_tf.paragraphs[0] if i == 0 else s1_tf.add_paragraph()
                p_item.text = f"• {code}: {desc}"
                p_item.font.name = "Arial"
                p_item.font.size = Pt(11)
                p_item.font.color.rgb = self.COLOR_TEXT_DARK
            
            if col2:
                sub_col2_box = slide.shapes.add_textbox(Inches(6.8), Inches(2.6), Inches(5.2), Inches(3.6))
                s2_tf = sub_col2_box.text_frame
                s2_tf.word_wrap = True
                for i, (code, desc) in enumerate(col2[:8]):
                    p_item = s2_tf.paragraphs[0] if i == 0 else s2_tf.add_paragraph()
                    p_item.text = f"• {code}: {desc}"
                    p_item.font.name = "Arial"
                    p_item.font.size = Pt(11)
                    p_item.font.color.rgb = self.COLOR_TEXT_DARK

    def generate_deck(self):
        """Builds and saves the complete PowerPoint presentation."""
        self.create_title_slide()
        self.create_overview_slide()
        self.create_cited_slide()
        self.create_gaps_slide()
        
        output_path = os.path.join(self.output_dir, "GRI_Compliance_Audit_Deck.pptx")
        self.prs.save(output_path)
        return output_path
