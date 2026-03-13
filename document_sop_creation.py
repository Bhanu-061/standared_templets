import os
from docx import Document
from datetime import datetime

# -----------------------------
# Output Folder
# -----------------------------
output_folder = "ISO_AI_Document_Pack"
os.makedirs(output_folder, exist_ok=True)

today = datetime.today().strftime("%Y-%m-%d")

# -----------------------------
# Helper Function
# -----------------------------
def create_document(title, doc_id, fields, filename):

    doc = Document()

    doc.add_heading(title, level=0)

    doc.add_paragraph(f"Document ID: {doc_id}")
    doc.add_paragraph(f"Version: 1.0")
    doc.add_paragraph(f"Date: {today}")
    doc.add_paragraph("Prepared By: __________________")
    doc.add_paragraph("Reviewed By: __________________")
    doc.add_paragraph("Approved By: __________________")

    doc.add_paragraph(" ")

    table = doc.add_table(rows=len(fields)+1, cols=3)

    table.rows[0].cells[0].text = "Item"
    table.rows[0].cells[1].text = "Details / Evidence"
    table.rows[0].cells[2].text = "Status"

    for i, field in enumerate(fields):
        table.rows[i+1].cells[0].text = field
        table.rows[i+1].cells[1].text = ""
        table.rows[i+1].cells[2].text = "☐ Pending  ☐ Completed"

    doc.save(os.path.join(output_folder, filename))


# --------------------------------------------------
# 1. AI Project Requirement Specification
# --------------------------------------------------

create_document(
"AI Project Requirement Specification",
"AI-CV-REQ-001",
[
"Client Name",
"Project Name",
"Business Problem Description",
"Computer Vision Task Type",
"Expected Accuracy / KPI",
"Deployment Environment",
"Security Requirements",
"Regulatory Compliance Requirements"
],
"AI_Project_Requirement_Specification.docx"
)


# --------------------------------------------------
# 2. Dataset Governance & Management
# --------------------------------------------------

create_document(
"Dataset Governance and Management",
"AI-CV-DATA-002",
[
"Data Source Identified",
"Data Ownership Defined",
"Data Access Control Implemented",
"Sensitive Data Protection Measures",
"Dataset Storage Location",
"Dataset Version Control",
"Data Retention Policy"
],
"Dataset_Governance_and_Management.docx"
)


# --------------------------------------------------
# 3. Model Training Report
# --------------------------------------------------

create_document(
"Computer Vision Model Training Report",
"AI-CV-TRN-003",
[
"Model Architecture",
"Framework Used",
"Training Dataset Size",
"Training Parameters (Epochs / Batch Size)",
"Hardware Used",
"Training Duration",
"Training Loss Curve Reviewed"
],
"Model_Training_Report.docx"
)


# --------------------------------------------------
# 4. Model Validation Report
# --------------------------------------------------

create_document(
"Computer Vision Model Validation Report",
"AI-CV-VAL-004",
[
"Validation Dataset Size",
"Precision",
"Recall",
"Mean Average Precision (mAP)",
"Confusion Matrix Reviewed",
"Overfitting Analysis",
"Validation Approval"
],
"Model_Validation_Report.docx"
)


# --------------------------------------------------
# 5. Production Deployment Approval
# --------------------------------------------------

create_document(
"AI System Production Deployment Approval",
"AI-CV-DEP-005",
[
"System Integration Completed",
"Inference Speed Verified",
"Hardware Compatibility Verified",
"Security Controls Verified",
"Client Acceptance Testing Completed",
"Deployment Approval",
"Production Monitoring Enabled"
],
"Production_Deployment_Approval.docx"
)

print("ISO AI Documentation Pack Generated Successfully.")
print("Documents saved in:", output_folder)