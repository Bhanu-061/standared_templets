import os
from docx import Document
from datetime import datetime

# ----------------------------
# Configuration
# ----------------------------

output_folder = "AI_ISO_SOP"
os.makedirs(output_folder, exist_ok=True)

version = "1.0"
document_id = "AI-CV-SOP-001"

doc_name = f"AI_CV_POC_SOP_v{version}.docx"
output_path = os.path.join(output_folder, doc_name)

today = datetime.today().strftime("%Y-%m-%d")

# ----------------------------
# Create Document
# ----------------------------

doc = Document()

doc.add_heading("Computer Vision AI Proof of Concept (POC) SOP", level=0)

doc.add_paragraph(f"Document ID: {document_id}")
doc.add_paragraph(f"Version: {version}")
doc.add_paragraph(f"Date: {today}")
doc.add_paragraph("Prepared By: __________________")
doc.add_paragraph("Reviewed By: __________________")
doc.add_paragraph("Approved By: __________________")

doc.add_paragraph(
"Compliance: ISO 9001:2015 Quality Management System | ISO 27001:2022 Information Security Management"
)

# --------------------------------------------------
# Document Revision History
# --------------------------------------------------

doc.add_heading("1. Document Revision History", level=1)

table = doc.add_table(rows=1, cols=4)

table.rows[0].cells[0].text = "Version"
table.rows[0].cells[1].text = "Date"
table.rows[0].cells[2].text = "Description"
table.rows[0].cells[3].text = "Approved By"

# --------------------------------------------------
# Helper Function
# --------------------------------------------------

def add_section(title, fields):

    doc.add_heading(title, level=1)

    table = doc.add_table(rows=len(fields)+1, cols=4)

    table.rows[0].cells[0].text = "Process Step"
    table.rows[0].cells[1].text = "Details / Evidence"
    table.rows[0].cells[2].text = "Status"
    table.rows[0].cells[3].text = "Responsible Person"

    for i, field in enumerate(fields):

        table.rows[i+1].cells[0].text = field
        table.rows[i+1].cells[1].text = ""
        table.rows[i+1].cells[2].text = "☐ Pending  ☐ Completed"
        table.rows[i+1].cells[3].text = ""

# --------------------------------------------------
# Sections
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
"8. Model Development",
[
"Model Architecture Selected",
"Framework Used (PyTorch / TensorFlow)",
"Training Environment Setup",
"Hyperparameter Configuration",
"Training Code Repository"
]
)

add_section(
"9. Model Training Verification",
[
"Training Loss Curve Verified",
"Training Logs Stored",
"Experiment Tracking Tool Used",
"Reproducibility Verified"
]
)

add_section(
"10. Model Validation",
[
"Validation Dataset Integrity Check",
"Precision Score",
"Recall Score",
"Mean Average Precision (mAP)",
"Confusion Matrix Review"
]
)

add_section(
"11. Model Testing",
[
"Independent Test Dataset Used",
"Final Performance Metrics Documented",
"Failure Case Analysis Completed"
]
)

add_section(
"12. Model Governance",
[
"Model Version",
"Model Artifact Location (.pt file)",
"Training Dataset Version",
"Training Code Version (Git Commit)",
"Model Approval Status"
]
)

add_section(
"13. Security & Risk Assessment",
[
"Data Privacy Risk Assessment",
"Unauthorized Model Access Risk",
"Access Control Verification",
"Security Controls Implemented",
"Audit Log Enabled"
]
)

add_section(
"14. Model Optimization",
[
"Inference Speed Benchmark",
"Model Compression / Quantization",
"Hardware Compatibility Check"
]
)

add_section(
"15. System Integration",
[
"Camera Integration Verified",
"Data Pipeline Tested",
"AI Inference Pipeline Tested",
"Result Logging Enabled"
]
)

add_section(
"16. Deployment Readiness",
[
"Production Hardware Verified",
"Latency Testing Completed",
"Monitoring System Enabled",
"Rollback Plan Documented"
]
)

add_section(
"17. Client Acceptance Testing",
[
"POC Demonstration Completed",
"Client Validation Criteria Met",
"Client Approval Recorded"
]
)

add_section(
"18. Production Deployment",
[
"Deployment Environment Prepared",
"Model Deployed to Production",
"Monitoring System Activated"
]
)

add_section(
"19. Post Deployment Monitoring",
[
"Model Performance Monitoring",
"System Health Monitoring",
"Data Drift Detection",
"Retraining Strategy Defined"
]
)

# --------------------------------------------------
# Save Document
# --------------------------------------------------

doc.save(output_path)

print("ISO-aligned AI POC SOP document created successfully.")
print(output_path)