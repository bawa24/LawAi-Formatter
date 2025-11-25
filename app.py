import streamlit as st
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
import io

def format_for_delhi_hc(doc):
    """
    Strict Compliance with Delhi HC Practice Directions (Clause 3.1)
    """
    # 1. Setup Page Layout (A4 + Strict Margins)
    sections = doc.sections
    for section in sections:
        section.page_height = Inches(11.69) # A4 Height
        section.page_width = Inches(8.27)   # A4 Width
        
        # --- MARGIN RULES (Clause 3.1) ---
        section.left_margin = Inches(1.75)  # The Gutter
        section.top_margin = Inches(1.5)    # Top Stamp Space
        section.bottom_margin = Inches(1.5) # FIXED: Was 1.0, Rule says 1.5
        
        # Rule doesn't specify Right margin, but 1.0 is standard convention
        section.right_margin = Inches(1.0) 

    # 2. Fix Text Styles (Clause 3.1)
    for paragraph in doc.paragraphs:
        paragraph_format = paragraph.paragraph_format
        
        # Line Spacing 1.5
        paragraph_format.line_spacing = 1.5 
        
        # Justification: Full
        paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
        
        # Force Font Style
        for run in paragraph.runs:
            run.font.name = 'Times New Roman'
            run.font.size = Pt(14)

    return doc

# --- The Frontend ---
st.set_page_config(page_title="Delhi HC Formatter", page_icon="⚖️")

st.title("⚖️ Delhi High Court Formatter (Clause 3.1)")
st.markdown("""
**Ensures strict compliance with E-Filing Practice Directions:**
* **Margins:** Left 1.75" | Top 1.5" | Bottom 1.5"
* **Font:** Times New Roman | Size 14
* **Spacing:** 1.5 Lines | Justified
""")

uploaded_file = st.file_uploader("Upload Word Document (.docx)", type=["docx"])

if uploaded_file is not None:
    doc = Document(uploaded_file)
    
    if st.button("✨ Apply Formatting Rules"):
        with st.spinner("Aligning to Clause 3.1 Specs..."):
            formatted_doc = format_for_delhi_hc(doc)
            
            buffer = io.BytesIO()
            formatted_doc.save(buffer)
            buffer.seek(0)
            
            st.success("✅ Margins & Fonts Fixed! (Remember to Save as PDF)")
            
            st.download_button(
                label="Download Compliant .docx",
                data=buffer,
                file_name=f"DHC_Compliant_{uploaded_file.name}",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )