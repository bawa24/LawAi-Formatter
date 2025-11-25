from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

# Create a new document
doc = Document()

# --- MAKE IT MESSY (Simulating a bad draft) ---
# 1. Set bad margins (Standard Word defaults: 1 inch)
sections = doc.sections
for section in sections:
    section.left_margin = Inches(1.0) # WRONG (Should be 1.75)
    section.right_margin = Inches(1.0)
    section.top_margin = Inches(1.0)  # WRONG (Should be 1.5)
    section.bottom_margin = Inches(1.0) # WRONG (Should be 1.5)

# 2. Add Title (Messy formatting)
title = doc.add_paragraph("IN THE HIGH COURT OF DELHI AT NEW DELHI")
title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
run = title.runs[0]
run.bold = True
run.font.name = 'Arial' # WRONG FONT
run.font.size = Pt(12)  # WRONG SIZE

# 3. Add Case Type
doc.add_paragraph("O.M.P. (I) (COMM.) NO. _____ OF 2025")

# 4. Add Parties
doc.add_paragraph("\nIN THE MATTER OF:")
p = doc.add_paragraph("Global Tech Solutions Pvt. Ltd.\n...Petitioner")
p.runs[0].bold = True
doc.add_paragraph("\nVERSUS\n")
r = doc.add_paragraph("Union of India & Ors.\n...Respondents")
r.runs[0].bold = True

# 5. Add Body Text (The real test)
doc.add_heading('\nPETITION UNDER SECTION 11 OF THE ARBITRATION ACT', level=1)

body_text = """
MOST RESPECTFULLY SHOWETH:

1. That the Petitioner is a company incorporated under the Companies Act, 1956 having its registered office at New Delhi. The present petition is being filed through its Authorized Representative.

2. That the Petitioner entered into a Service Agreement dated 01.01.2023 with the Respondent for providing software development services. A copy of the Agreement is annexed herewith.

3. That despite repeated reminders and invoices raised by the Petitioner, the Respondent has failed to clear the outstanding dues amounting to INR 50,00,000/- (Rupees Fifty Lakhs Only).

4. That Clause 15 of the Agreement contains an Arbitration Clause which states that "All disputes shall be referred to a Sole Arbitrator to be appointed by the Delhi High Court."

5. That the Petitioner sent a Legal Notice invoking arbitration on 01.10.2025, but the Respondent has failed to reply to the same.

6. That the cause of action arose in New Delhi as the Agreement was signed in Delhi and the payments were to be made in Delhi. This Hon'ble Court has the territorial jurisdiction to entertain this petition.

PRAYER:
In view of the facts and circumstances mentioned above, it is most respectfully prayed that this Hon'ble Court may be pleased to appoint a Sole Arbitrator to adjudicate the disputes between the parties.
"""

# Add the body text with "Bad" formatting (Arial 11, Single Spacing)
paragraph = doc.add_paragraph(body_text)
paragraph_format = paragraph.paragraph_format
paragraph_format.line_spacing = 1.0 # WRONG SPACING
for run in paragraph.runs:
    run.font.name = 'Calibri' # WRONG FONT
    run.font.size = Pt(11)    # WRONG SIZE

# Save the file
doc.save("messy_petition.docx")
print("✅ Created 'messy_petition.docx'. Upload this to your Streamlit app!")