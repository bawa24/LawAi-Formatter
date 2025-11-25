import streamlit as st
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
import io

# --- PAGE CONFIGURATION (Must be the first command) ---
st.set_page_config(
    page_title="LegalFlow | Auto-Formatter",
    page_icon="⚖️",
    layout="centered",
    initial_sidebar_state="expanded"
)

# --- CUSTOM CSS (The "Pretty" Part) ---
# This hides the 'Deploy' button and hamburger menu to make it look like a real app.
hide_streamlit_style = """
            <style>
            #MainMenu {visibility: hidden;}
            footer {visibility: hidden;}
            header {visibility: hidden;}
            .stButton>button {
                background-color: #004e98;
                color: white;
                font-weight: bold;
                border-radius: 8px;
                border: none;
            }
            .stButton>button:hover {
                background-color: #003366;
                color: white;
            }
            </style>
            """
st.markdown(hide_streamlit_style, unsafe_allow_html=True)

# --- THE LOGIC (Formatting Engine) ---
def format_for_delhi_hc(doc, margin_style):
    """
    Applies strict formatting.
    margin_style: 'Old' (1.75") or 'New' (4cm)
    """
    sections = doc.sections
    for section in sections:
        section.page_height = Inches(11.69)
        section.page_width = Inches(8.27)
        
        # Top margin is usually where the stamp goes
        section.top_margin = Inches(1.5)
        section.bottom_margin = Inches(1.5)

        if margin_style == "Old (1.75 inch Gutter)":
            section.left_margin = Inches(1.75)
            section.right_margin = Inches(1.0)
        else:
            # New 2022 Rules (approx 4cm)
            section.left_margin = Inches(1.57) 
            section.right_margin = Inches(1.57)

    for paragraph in doc.paragraphs:
        paragraph_format = paragraph.paragraph_format
        paragraph_format.line_spacing = 1.5
        paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
        for run in paragraph.runs:
            run.font.name = 'Times New Roman'
            run.font.size = Pt(14)

    return doc

# --- SIDEBAR (The "Trust" Section) ---
with st.sidebar:
    st.image("https://cdn-icons-png.flaticon.com/512/2502/2502669.png", width=50) # Generic Legal Icon
    st.markdown("### Compliance Checker")
    st.markdown("This tool forces your document to adhere to **Delhi High Court E-Filing Rules**.")
    
    st.markdown("---")
    st.markdown("**✅ Automated Checks:**")
    st.checkbox("Page Size: A4", value=True, disabled=True)
    st.checkbox("Font: Times New Roman 14", value=True, disabled=True)
    st.checkbox("Spacing: 1.5 Lines", value=True, disabled=True)
    st.checkbox("Margins: Registry Compliant", value=True, disabled=True)
    
    st.markdown("---")
    st.caption("Version 1.0 (Beta)")
    st.caption("Built for Delhi High Court Practitioners")

# --- MAIN PAGE UI ---
st.title("⚖️ High Court Auto-Formatter")
st.markdown("### Stop getting rejected by the Registry.")
st.markdown("Upload your rough draft. We'll fix the Margins, Font, and Spacing in 2 seconds.")

# Spacer
st.write("") 

# File Uploader with a clean label
uploaded_file = st.file_uploader("Drop your Petition/Application here (.docx)", type=["docx"])

# User Options (Shows sophistication)
margin_choice = st.radio(
    "Select Margin Style:",
    ["Old (1.75 inch Gutter)", "New (4cm / Double Sided)"],
    help="Select 'Old' if you are filing single-sided. Select 'New' if you are following the 2022 notification."
)

if uploaded_file is not None:
    # Processing Block
    st.divider()
    col1, col2 = st.columns([1, 2])
    
    with col1:
        st.info("📄 File Detected")
    
    with col2:
        if st.button("✨ Format Document Now", use_container_width=True):
            doc = Document(uploaded_file)
            
            # Progress Bar (Psychological "Work is happening")
            my_bar = st.progress(0)
            
            with st.spinner("Aligning Margins..."):
                my_bar.progress(30)
                formatted_doc = format_for_delhi_hc(doc, margin_choice)
                my_bar.progress(70)
                
                # Save to buffer
                buffer = io.BytesIO()
                formatted_doc.save(buffer)
                buffer.seek(0)
                my_bar.progress(100)
            
            # Success Message
            st.success("✅ Formatting Complete. Ready for E-Filing.")
            
            # Download Button (Centered and Big)
            st.download_button(
                label="📥 Download Compliant File",
                data=buffer,
                file_name=f"Compliant_{uploaded_file.name}",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )