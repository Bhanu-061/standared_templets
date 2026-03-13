import os
import shutil
from docx import Document
from datetime import datetime
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


# --------------------------------------------------
# CONFIGURATION
# --------------------------------------------------

TEMPLATE_PATH = r"D:\bhanu\OneDrive - Imagevision.ai India Pvt Ltd\bhanu_iv061\iso_process_documents_propspect\stendared_temp\Standared_templete.docx"

OUTPUT_FOLDER = "AI_ISO_SOP"
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

VERSION = "1.0"
DOCUMENT_ID = "AI-CV-SOP-001"

DOC_NAME = f"AI_CV_POC_SOP_v{VERSION}.docx"
OUTPUT_PATH = os.path.join(OUTPUT_FOLDER, DOC_NAME)

TODAY = datetime.today().strftime("%Y-%m-%d")


# --------------------------------------------------
# COPY TEMPLATE
# --------------------------------------------------

shutil.copy(TEMPLATE_PATH, OUTPUT_PATH)


# --------------------------------------------------
# LOAD DOCUMENT
# --------------------------------------------------

doc = Document(OUTPUT_PATH)


# --------------------------------------------------
# ADD TABLE BORDERS
# --------------------------------------------------

def set_table_borders(table):

    tbl = table._tbl
    tblPr = tbl.tblPr

    borders = OxmlElement('w:tblBorders')

    for border_name in ['top','left','bottom','right','insideH','insideV']:

        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '8')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')

        borders.append(border)

    tblPr.append(borders)


# --------------------------------------------------
# DOCUMENT HEADER
# --------------------------------------------------

doc.add_heading("Computer Vision AI Proof of Concept (POC) SOP", level=0)

doc.add_paragraph(f"Document ID: {DOCUMENT_ID}")
doc.add_paragraph(f"Version: {VERSION}")
doc.add_paragraph(f"Date: {TODAY}")
doc.add_paragraph("Prepared By: __________________")
doc.add_paragraph("Reviewed By: __________________")
doc.add_paragraph("Approved By: __________________")

doc.add_paragraph(
"Compliance: ISO 9001:2015 Quality Management System | ISO 27001:2022 Information Security Management"
)


# --------------------------------------------------
# REVISION HISTORY
# --------------------------------------------------

doc.add_heading("1. Document Revision History", level=1)

table = doc.add_table(rows=1, cols=4)

headers = ["Version","Date","Description","Approved By"]

for i,h in enumerate(headers):
    table.rows[0].cells[i].text = h

set_table_borders(table)


# --------------------------------------------------
# SECTION FUNCTION
# --------------------------------------------------

def add_section(title, fields):

    doc.add_heading(title, level=1)

    table = doc.add_table(rows=len(fields)+1, cols=4)

    headers = ["Process Step","Details / Evidence","Status","Responsible Person"]

    for i,h in enumerate(headers):
        table.rows[0].cells[i].text = h

    for i,field in enumerate(fields):

        table.rows[i+1].cells[0].text = field
        table.rows[i+1].cells[1].text = ""
        table.rows[i+1].cells[2].text = "☐ Pending   ☐ Completed"
        table.rows[i+1].cells[3].text = ""

    set_table_borders(table)


# --------------------------------------------------
# PROJECT INITIATION SECTIONS
# --------------------------------------------------

add_section(
"2. Project Definition & Scope",
[
"Client Name",
"Project Name",
"Business Problem Definition",
"Computer Vision Task Type (Detection / Classification / Segmentation)",
"Success Criteria / KPIs",
"POC Scope Definition",
"Deployment Environment (Edge / Cloud / On-Premise)"
]
)

add_section(
"3. Data Governance",
[
"Dataset Owner Identified",
"Data Source Documented",
"Data Access Control Defined",
"Sensitive Data Handling Policy",
"Dataset Storage Location",
"Dataset Retention Policy"
]
)

add_section(
"4. Data Collection Plan",
[
"Camera Specification Documented",
"Image Resolution Standard Defined",
"Lighting Conditions Documented",
"Dataset Diversity Plan",
"Edge Case Collection Strategy"
]
)

add_section(
"5. Data Annotation Governance",
[
"Annotation Tool Used",
"Annotation Format (YOLO / COCO / Pascal)",
"Class Definitions Approved",
"Annotation Guidelines Documented",
"Annotation Quality Review Process"
]
)

add_section(
"6. Dataset Quality Assurance",
[
"Duplicate Image Detection",
"Corrupted Image Removal",
"Annotation Accuracy Verification",
"Class Distribution Analysis",
"Dataset Version Control"
]
)

add_section(
"7. Dataset Partitioning",
[
"Training Dataset Size",
"Validation Dataset Size",
"Test Dataset Size",
"Data Leakage Prevention Check"
]
)

add_section(
"8. Model Development Plan",
[
"Model Architecture Selected",
"Framework Used (PyTorch / TensorFlow)",
"Training Environment Setup",
"Hyperparameter Configuration",
"Training Code Repository"
]
)

add_section(
"9. Security & Risk Assessment",
[
"Data Privacy Risk Assessment",
"Unauthorized Model Access Risk",
"Access Control Verification",
"Security Controls Implemented",
"Audit Log Enabled"
]
)

add_section(
"10. Deployment Planning",
[
"Production Hardware Identified",
"Latency Requirement Defined",
"Monitoring System Planned",
"Rollback Strategy Defined"
]
)


# --------------------------------------------------
# SAVE DOCUMENT
# --------------------------------------------------

doc.save(OUTPUT_PATH)

print("ISO-aligned AI Project SOP created successfully.")
print("Saved at:", OUTPUT_PATH)