import os
import yaml
import torch
import pandas as pd
from docx import Document
from datetime import datetime

# ------------------------------------------------
# CONFIGURATION (Works for Colab & AWS)
# ------------------------------------------------

BASE_DIR = os.getcwd()

template_file = os.path.join(BASE_DIR, "stendared_temp/Standared_templete.docx")
dataset_yaml = os.path.join(BASE_DIR, "dataset.yaml")

# Auto detect YOLO training folder
train_folder = os.path.join(BASE_DIR, "runs/train")

exp_folder = None

if os.path.exists(train_folder):

    experiments = sorted(os.listdir(train_folder))

    if len(experiments) > 0:
        exp_folder = os.path.join(train_folder, experiments[-1])

# Training files
results_csv = os.path.join(exp_folder, "results.csv") if exp_folder else None
opt_yaml = os.path.join(exp_folder, "opt.yaml") if exp_folder else None
hyp_yaml = os.path.join(exp_folder, "hyp.yaml") if exp_folder else None
model_path = os.path.join(exp_folder, "weights/best.pt") if exp_folder else None

# Output folder
output_folder = os.path.join(BASE_DIR, "generated_documents")
os.makedirs(output_folder, exist_ok=True)

output_file = os.path.join(
    output_folder,
    "AI_CV_POC_SOP_AUTO_v1.0.docx"
)

# ------------------------------------------------
# LOAD TEMPLATE
# ------------------------------------------------

doc = Document(template_file)

doc.add_page_break()
doc.add_heading("Auto Generated Model Documentation", level=1)

doc.add_paragraph(
    f"Generated Date : {datetime.today().strftime('%Y-%m-%d')}"
)

# ------------------------------------------------
# DATASET INFORMATION
# ------------------------------------------------

class_names = []
train_path = "N/A"
val_path = "N/A"

if os.path.exists(dataset_yaml):

    with open(dataset_yaml) as f:
        data = yaml.safe_load(f)

    class_names = data.get("names", [])
    train_path = data.get("train", "N/A")
    val_path = data.get("val", "N/A")

doc.add_heading("Dataset Information", level=2)

table = doc.add_table(rows=5, cols=2)

table.rows[0].cells[0].text = "Training Dataset Path"
table.rows[0].cells[1].text = str(train_path)

table.rows[1].cells[0].text = "Validation Dataset Path"
table.rows[1].cells[1].text = str(val_path)

table.rows[2].cells[0].text = "Number of Classes"
table.rows[2].cells[1].text = str(len(class_names))

table.rows[3].cells[0].text = "Class Names"
table.rows[3].cells[1].text = ", ".join(class_names)

table.rows[4].cells[0].text = "Dataset YAML"
table.rows[4].cells[1].text = dataset_yaml

# ------------------------------------------------
# TRAINING CONFIGURATION
# ------------------------------------------------

epochs = batch_size = img_size = "N/A"

if opt_yaml and os.path.exists(opt_yaml):

    with open(opt_yaml) as f:
        opt = yaml.safe_load(f)

    epochs = opt.get("epochs", "N/A")
    batch_size = opt.get("batch_size", "N/A")
    img_size = opt.get("imgsz", "N/A")

doc.add_heading("Training Configuration", level=2)

table = doc.add_table(rows=3, cols=2)

table.rows[0].cells[0].text = "Epochs"
table.rows[0].cells[1].text = str(epochs)

table.rows[1].cells[0].text = "Batch Size"
table.rows[1].cells[1].text = str(batch_size)

table.rows[2].cells[0].text = "Image Size"
table.rows[2].cells[1].text = str(img_size)

# ------------------------------------------------
# HYPERPARAMETERS
# ------------------------------------------------

lr = momentum = weight_decay = "N/A"

if hyp_yaml and os.path.exists(hyp_yaml):

    with open(hyp_yaml) as f:
        hyp = yaml.safe_load(f)

    lr = hyp.get("lr0", "N/A")
    momentum = hyp.get("momentum", "N/A")
    weight_decay = hyp.get("weight_decay", "N/A")

doc.add_heading("Hyperparameters", level=2)

table = doc.add_table(rows=3, cols=2)

table.rows[0].cells[0].text = "Learning Rate"
table.rows[0].cells[1].text = str(lr)

table.rows[1].cells[0].text = "Momentum"
table.rows[1].cells[1].text = str(momentum)

table.rows[2].cells[0].text = "Weight Decay"
table.rows[2].cells[1].text = str(weight_decay)

# ------------------------------------------------
# MODEL METRICS
# ------------------------------------------------

precision = recall = map50 = map5095 = "N/A"

if results_csv and os.path.exists(results_csv):

    df = pd.read_csv(results_csv)

    last = df.iloc[-1]

    precision = round(last["metrics/precision(B)"], 3)
    recall = round(last["metrics/recall(B)"], 3)
    map50 = round(last["metrics/mAP50(B)"], 3)
    map5095 = round(last["metrics/mAP50-95(B)"], 3)

doc.add_heading("Model Validation Metrics", level=2)

table = doc.add_table(rows=4, cols=2)

table.rows[0].cells[0].text = "Precision"
table.rows[0].cells[1].text = str(precision)

table.rows[1].cells[0].text = "Recall"
table.rows[1].cells[1].text = str(recall)

table.rows[2].cells[0].text = "mAP@50"
table.rows[2].cells[1].text = str(map50)

table.rows[3].cells[0].text = "mAP@50-95"
table.rows[3].cells[1].text = str(map5095)

# ------------------------------------------------
# MODEL INFORMATION
# ------------------------------------------------

model_arch = "YOLO"

if model_path and os.path.exists(model_path):

    model = torch.load(model_path, map_location="cpu")

    if "model" in model:
        model_arch = model["model"].__class__.__name__

doc.add_heading("Model Information", level=2)

table = doc.add_table(rows=3, cols=2)

table.rows[0].cells[0].text = "Model File"
table.rows[0].cells[1].text = str(model_path)

table.rows[1].cells[0].text = "Model Architecture"
table.rows[1].cells[1].text = model_arch

table.rows[2].cells[0].text = "Model Version"
table.rows[2].cells[1].text = "1.0"

# ------------------------------------------------
# SAVE DOCUMENT
# ------------------------------------------------

doc.save(output_file)

print("SOP generated successfully")
print("File saved at:", output_file)