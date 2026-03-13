"""
cv_model_experiment_audit_generator_v1.py

Description
-----------
Generates a Computer Vision Model Experiment Report from a YOLO training
experiment folder (runs/train/exp).

The report includes:
- Dataset information
- Training configuration
- Hardware environment
- Validation metrics
- Training visualizations

Compatible with:
- Google Colab
- AWS EC2 / SageMaker
- Linux / Windows

Standards alignment:
- ISO 9001:2015 (quality management traceability)
- ISO/IEC 27001:2022 (data governance and documentation)

Inputs Required
---------------
1. YOLO experiment folder (runs/train/exp)
2. data.yaml
3. SOP_Template.docx

Output
------
CV_Model_Experiment_Audit_Report_v1.0.docx
"""

import os
import yaml
import torch
import pandas as pd
from docx import Document
from docx.shared import Inches
from datetime import datetime


# -------------------------------------------------------
# CONFIGURATION
# -------------------------------------------------------

BASE_DIR = os.getcwd()

EXP_FOLDER = os.path.join(BASE_DIR, "runs/train/exp")
DATA_YAML = os.path.join(BASE_DIR, "data.yaml")
TEMPLATE_DOC =r"D:\bhanu\OneDrive - Imagevision.ai India Pvt Ltd\bhanu_iv061\iso_process_documents_propspect\stendared_temp\Standared_templete.docx"

OUTPUT_DOC = os.path.join(
    BASE_DIR,
    "CV_Model_Experiment_Audit_Report_v1.0.docx"
)


# -------------------------------------------------------
# UTILITY FUNCTIONS
# -------------------------------------------------------

def safe_yaml_load(path):
    """
    Safely loads a YAML file.

    Parameters
    ----------
    path : str
        Path to YAML file.

    Returns
    -------
    dict
        Parsed YAML dictionary or empty dict if file missing.
    """

    if not os.path.exists(path):
        print(f"Warning: YAML file not found -> {path}")
        return {}

    try:
        with open(path) as f:
            return yaml.safe_load(f)
    except Exception as e:
        print(f"YAML parsing error: {e}")
        return {}


def count_images(folder):
    """
    Counts image files in a directory recursively.

    Parameters
    ----------
    folder : str
        Folder containing dataset images.

    Returns
    -------
    int
        Total number of images.
    """

    if not os.path.exists(folder):
        return 0

    image_ext = (".jpg", ".jpeg", ".png", ".bmp")

    total = 0

    for root, _, files in os.walk(folder):

        for file in files:
            if file.lower().endswith(image_ext):
                total += 1

    return total


def safe_read_csv(path):
    """
    Safely reads CSV files.

    Parameters
    ----------
    path : str
        CSV file path.

    Returns
    -------
    pandas.DataFrame or None
    """

    if not os.path.exists(path):
        print("Warning: results.csv not found")
        return None

    try:
        return pd.read_csv(path)
    except Exception as e:
        print(f"CSV read error: {e}")
        return None


def detect_gpu():
    """
    Detects hardware environment.

    Returns
    -------
    dict
        GPU availability, GPU name, and torch version.
    """

    gpu_available = torch.cuda.is_available()

    gpu_name = "CPU"

    if gpu_available:
        try:
            gpu_name = torch.cuda.get_device_name(0)
        except:
            gpu_name = "Unknown GPU"

    return {
        "gpu_available": gpu_available,
        "gpu_name": gpu_name,
        "torch_version": torch.__version__
    }


def extract_metrics(results_csv):
    """
    Extracts validation metrics from YOLO results.csv.

    Parameters
    ----------
    results_csv : str

    Returns
    -------
    dict
        precision, recall, mAP50, mAP50-95
    """

    df = safe_read_csv(results_csv)

    if df is None or df.empty:
        return {
            "precision": "N/A",
            "recall": "N/A",
            "map50": "N/A",
            "map5095": "N/A"
        }

    try:

        last = df.iloc[-1]

        return {
            "precision": round(last.get("metrics/precision(B)", 0), 3),
            "recall": round(last.get("metrics/recall(B)", 0), 3),
            "map50": round(last.get("metrics/mAP50(B)", 0), 3),
            "map5095": round(last.get("metrics/mAP50-95(B)", 0), 3)
        }

    except Exception:
        return {
            "precision": "N/A",
            "recall": "N/A",
            "map50": "N/A",
            "map5095": "N/A"
        }


# -------------------------------------------------------
# MAIN DOCUMENT GENERATION
# -------------------------------------------------------

def generate_report():
    """
    Main function to generate the experiment documentation.

    This function:
    - Reads dataset information
    - Extracts training configuration
    - Extracts validation metrics
    - Collects hardware environment
    - Inserts training graphs
    - Saves final Word report
    """

    if not os.path.exists(TEMPLATE_DOC):
        raise FileNotFoundError("Template DOCX not found")

    doc = Document(TEMPLATE_DOC)

    doc.add_heading("Document Control", level=1)

    table = doc.add_table(rows=3, cols=2)

    table.rows[0].cells[0].text = "Generated Date"
    table.rows[0].cells[1].text = datetime.today().strftime("%Y-%m-%d")

    table.rows[1].cells[0].text = "Experiment Folder"
    table.rows[1].cells[1].text = EXP_FOLDER

    table.rows[2].cells[0].text = "Script Version"
    table.rows[2].cells[1].text = "v1.0"


    # ---------------------------
    # DATASET INFO
    # ---------------------------

    data = safe_yaml_load(DATA_YAML)

    train_path = data.get("train", "")
    val_path = data.get("val", "")
    class_names = data.get("names", [])

    train_images = count_images(train_path)
    val_images = count_images(val_path)

    doc.add_heading("Dataset Information", level=1)

    table = doc.add_table(rows=5, cols=2)

    table.rows[0].cells[0].text = "Train Dataset"
    table.rows[0].cells[1].text = train_path

    table.rows[1].cells[0].text = "Validation Dataset"
    table.rows[1].cells[1].text = val_path

    table.rows[2].cells[0].text = "Train Images"
    table.rows[2].cells[1].text = str(train_images)

    table.rows[3].cells[0].text = "Validation Images"
    table.rows[3].cells[1].text = str(val_images)

    table.rows[4].cells[0].text = "Classes"
    table.rows[4].cells[1].text = ", ".join(class_names)


    # ---------------------------
    # HARDWARE INFO
    # ---------------------------

    hw = detect_gpu()

    doc.add_heading("Hardware Environment", level=1)

    table = doc.add_table(rows=3, cols=2)

    table.rows[0].cells[0].text = "GPU Available"
    table.rows[0].cells[1].text = str(hw["gpu_available"])

    table.rows[1].cells[0].text = "GPU Name"
    table.rows[1].cells[1].text = hw["gpu_name"]

    table.rows[2].cells[0].text = "PyTorch Version"
    table.rows[2].cells[1].text = hw["torch_version"]


    # ---------------------------
    # METRICS
    # ---------------------------

    results_csv = os.path.join(EXP_FOLDER, "results.csv")

    metrics = extract_metrics(results_csv)

    doc.add_heading("Validation Metrics", level=1)

    table = doc.add_table(rows=4, cols=2)

    table.rows[0].cells[0].text = "Precision"
    table.rows[0].cells[1].text = str(metrics["precision"])

    table.rows[1].cells[0].text = "Recall"
    table.rows[1].cells[1].text = str(metrics["recall"])

    table.rows[2].cells[0].text = "mAP@50"
    table.rows[2].cells[1].text = str(metrics["map50"])

    table.rows[3].cells[0].text = "mAP@50-95"
    table.rows[3].cells[1].text = str(metrics["map5095"])


    # ---------------------------
    # ADD TRAINING GRAPHS
    # ---------------------------

    results_png = os.path.join(EXP_FOLDER, "results.png")

    if os.path.exists(results_png):
        doc.add_heading("Training Curves", level=1)
        doc.add_picture(results_png, width=Inches(6))


    conf_matrix = os.path.join(EXP_FOLDER, "confusion_matrix.png")

    if os.path.exists(conf_matrix):
        doc.add_heading("Confusion Matrix", level=1)
        doc.add_picture(conf_matrix, width=Inches(6))


    # ---------------------------
    # SAVE REPORT
    # ---------------------------

    doc.save(OUTPUT_DOC)

    print("Report generated successfully")
    print("Saved to:", OUTPUT_DOC)


# -------------------------------------------------------
# ENTRY POINT
# -------------------------------------------------------

if __name__ == "__main__":

    try:
        generate_report()

    except Exception as e:
        print("Fatal error:", e)