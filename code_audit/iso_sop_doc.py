"""
AI Computer Vision POC SOP Template Generator
ISO 9001:2015 & ISO 27001:2022 aligned

Creates a structured SOP template with professional tables
for Computer Vision AI projects.
"""

import os
from docx import Document
from datetime import datetime


# --------------------------------------------------
# CONFIGURATION
# --------------------------------------------------

OUTPUT_DIR = "AI_ISO_SOP"
os.makedirs(OUTPUT_DIR, exist_ok=True)

VERSION = "1.0"
DOCUMENT_ID = "AI-CV-SOP-001"

DOC_NAME = f"AI_CV_Project_POC_SOP_ISO_Compliance_v{VERSION}.docx"
OUTPUT_PATH = os.path.join(OUTPUT_DIR, DOC_NAME)

TODAY = datetime.today().strftime("%Y-%m-%d")


doc = Document()

doc.add_heading("Computer Vision AI Project – POC SOP", level=0)

# --------------------------------------------------
# DOCUMENT CONTROL TABLE
# --------------------------------------------------

doc.add_heading("Document Control", level=1)

table = doc.add_table(rows=6, cols=2)

table.rows[0].cells[0].text = "Document ID"
table.rows[0].cells[1].text = DOCUMENT_ID

table.rows[1].cells[0].text = "Version"
table.rows[1].cells[1].text = VERSION

table.rows[2].cells[0].text = "Date"
table.rows[2].cells[1].text = TODAY

table.rows[3].cells[0].text = "Prepared By"
table.rows[3].cells[1].text = ""

table.rows[4].cells[0].text = "Reviewed By"
table.rows[4].cells[1].text = ""

table.rows[5].cells[0].text = "Approved By"
table.rows[5].cells[1].text = ""


# --------------------------------------------------
# REVISION HISTORY
# --------------------------------------------------

doc.add_heading("Document Revision History", level=1)

table = doc.add_table(rows=1, cols=4)

headers = ["Version", "Date", "Description", "Approved By"]

for i, h in enumerate(headers):
    table.rows[0].cells[i].text = h


# --------------------------------------------------
# PROJECT INFORMATION
# --------------------------------------------------

doc.add_heading("Project Information", level=1)

table = doc.add_table(rows=6, cols=2)

fields = [
"Client Name",
"Project Name",
"Business Problem",
"Computer Vision Task Type",
"Deployment Environment",
"Success Criteria"
]

for i, field in enumerate(fields):

    table.rows[i].cells[0].text = field
    table.rows[i].cells[1].text = ""


# --------------------------------------------------
# STAKEHOLDERS TABLE
# --------------------------------------------------

doc.add_heading("Project Stakeholders", level=1)

table = doc.add_table(rows=1, cols=3)

headers = ["Role", "Name", "Responsibility"]

for i, h in enumerate(headers):
    table.rows[0].cells[i].text = h


# --------------------------------------------------
# DATASET SUMMARY
# --------------------------------------------------

doc.add_heading("Dataset Summary", level=1)

table = doc.add_table(rows=6, cols=2)

fields = [
"Dataset Owner",
"Dataset Source",
"Total Images",
"Number of Classes",
"Annotation Format",
"Dataset Storage Location"
]

for i, field in enumerate(fields):

    table.rows[i].cells[0].text = field
    table.rows[i].cells[1].text = ""


# --------------------------------------------------
# DATASET SPLIT TABLE
# --------------------------------------------------

doc.add_heading("Dataset Partition", level=1)

table = doc.add_table(rows=4, cols=2)

table.rows[0].cells[0].text = "Dataset Type"
table.rows[0].cells[1].text = "Number of Images"

table.rows[1].cells[0].text = "Training Dataset"
table.rows[2].cells[0].text = "Validation Dataset"
table.rows[3].cells[0].text = "Test Dataset"


# --------------------------------------------------
# MODEL DEVELOPMENT
# --------------------------------------------------

doc.add_heading("Model Development Details", level=1)

table = doc.add_table(rows=6, cols=2)

fields = [
"Model Architecture",
"Framework Used",
"Training Hardware",
"Batch Size",
"Learning Rate",
"Training Epochs"
]

for i, field in enumerate(fields):

    table.rows[i].cells[0].text = field
    table.rows[i].cells[1].text = ""


# --------------------------------------------------
# MODEL PERFORMANCE
# --------------------------------------------------

doc.add_heading("Model Validation Metrics", level=1)

table = doc.add_table(rows=5, cols=2)

table.rows[0].cells[0].text = "Metric"
table.rows[0].cells[1].text = "Value"

metrics = ["Precision", "Recall", "mAP@50", "mAP@50-95"]

for i, metric in enumerate(metrics):

    table.rows[i+1].cells[0].text = metric


# --------------------------------------------------
# RISK ASSESSMENT
# --------------------------------------------------

doc.add_heading("Risk Assessment", level=1)

table = doc.add_table(rows=1, cols=4)

headers = ["Risk", "Impact", "Mitigation", "Owner"]

for i, h in enumerate(headers):
    table.rows[0].cells[i].text = h


# --------------------------------------------------
# SECURITY CONTROLS
# --------------------------------------------------

doc.add_heading("Security Controls (ISO 27001)", level=1)

table = doc.add_table(rows=5, cols=2)

fields = [
"Data Access Control",
"Encryption Policy",
"User Authentication",
"Audit Logging",
"Backup Strategy"
]

for i, field in enumerate(fields):

    table.rows[i].cells[0].text = field
    table.rows[i].cells[1].text = ""


# --------------------------------------------------
# DEPLOYMENT DETAILS
# --------------------------------------------------

doc.add_heading("Deployment Details", level=1)

table = doc.add_table(rows=5, cols=2)

fields = [
"Deployment Environment",
"Edge Device / Server",
"Inference Framework",
"Latency Requirement",
"Monitoring System"
]

for i, field in enumerate(fields):

    table.rows[i].cells[0].text = field
    table.rows[i].cells[1].text = ""


# --------------------------------------------------
# POST DEPLOYMENT MONITORING
# --------------------------------------------------

doc.add_heading("Post Deployment Monitoring", level=1)

table = doc.add_table(rows=4, cols=2)

fields = [
"Model Performance Monitoring",
"System Health Monitoring",
"Data Drift Monitoring",
"Retraining Strategy"
]

for i, field in enumerate(fields):

    table.rows[i].cells[0].text = field
    table.rows[i].cells[1].text = ""


# --------------------------------------------------
# SAVE DOCUMENT
# --------------------------------------------------

doc.save(OUTPUT_PATH)

print("ISO SOP document created successfully.")
print("Saved at:", OUTPUT_PATH)