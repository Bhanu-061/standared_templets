# """
# cv_audit_pipeline.py
# ====================
# Auto-scan Computer Vision (YOLO) Experiment Audit Report Generator.

# DROP & RUN — just point at your experiment folder:
#     python cv_audit_pipeline.py
#     python cv_audit_pipeline.py --exp runs/train/exp2
#     python cv_audit_pipeline.py --exp runs/train/exp --version v1.3 --testcsv tests.csv

# AUTO-DETECTS:
#   - YOLO experiment folder  (runs/train/exp*)
#   - data.yaml, hyp.yaml, opt.yaml
#   - results.csv  (all metrics + best epoch)
#   - weights/best.pt + last.pt  (path, size, MD5 hash)
#   - All curve PNGs + prediction sample images
#   - Git log + changed files  (if inside a git repo)
#   - GPU / CPU / RAM / OS  (torch + psutil + platform)

# REPORT SECTIONS:
#   Part 1 - Initial Phase
#     1. Cover / Metadata
#     2. Document Revision History
#     3. Document Control
#     4. Dataset Information
#     5. Hardware & Software Environment
#     6. Training Hyperparameters
#   Part 2 - Execution Phase
#     7.  Validation Metrics + Accuracy Summary
#     8.  Training Artifacts & Model File Paths
#     9.  Visualizations (graphs + sample images)
#     10. Test Cases Table
#     11. Git Version History & Code Diff
#     12. Model Quality Assessment (ISO 25010)
#     13. Deployment Readiness
#     14. Sign-Off

# REQUIREMENTS:
#     pip install python-docx pyyaml pandas psutil
#     pip install gitpython          # optional, for git section
#     pip install torch              # optional, for GPU detection

# TEST CSV FORMAT (tests.csv):
#     test_id,description,input,expected,actual,pass_fail,notes
# """

# import os, sys, argparse, platform, hashlib, shutil
# from datetime import datetime
# from pathlib import Path

# # -- optional imports ---------------------------------------------------------
# try:
#     import torch;        TORCH_OK  = True
# except ImportError:      TORCH_OK  = False
# try:
#     import yaml;         YAML_OK   = True
# except ImportError:      YAML_OK   = False
# try:
#     import pandas as pd; PANDAS_OK = True
# except ImportError:      PANDAS_OK = False
# try:
#     import psutil;       PSUTIL_OK = True
# except ImportError:      PSUTIL_OK = False
# try:
#     import git;          GIT_OK    = True
# except ImportError:      GIT_OK    = False

# from docx import Document
# from docx.shared import Inches, Pt, RGBColor
# from docx.enum.text  import WD_ALIGN_PARAGRAPH
# from docx.enum.table import WD_ALIGN_VERTICAL
# from docx.oxml.ns    import qn
# from docx.oxml       import OxmlElement


# # =============================================================================
# #  COLOUR PALETTE
# # =============================================================================
# HEX = dict(
#     dark_blue   = "1F3864",
#     mid_blue    = "2E5FA3",
#     light_blue  = "D6E4F7",
#     dark_green  = "1E5631",
#     mid_green   = "2D7A47",
#     light_green = "D6F0E0",
#     gold        = "C9A227",
#     light_gray  = "F2F2F2",
#     white       = "FFFFFF",
#     red         = "C00000",
#     dark_navy   = "1A3A5C",
# )

# def hex2rgb(h):
#     return RGBColor(int(h[0:2],16), int(h[2:4],16), int(h[4:6],16))

# RGB = {k: hex2rgb(v) for k, v in HEX.items()}


# # =============================================================================
# #  XML / CELL HELPERS
# # =============================================================================

# def _shd(cell, fill):
#     tcPr = cell._tc.get_or_add_tcPr()
#     shd  = OxmlElement("w:shd")
#     shd.set(qn("w:val"),   "clear")
#     shd.set(qn("w:color"), "auto")
#     shd.set(qn("w:fill"),  fill)
#     tcPr.append(shd)

# def _borders(cell, color="AAAAAA", sz="6"):
#     tcPr = cell._tc.get_or_add_tcPr()
#     tcB  = OxmlElement("w:tcBorders")
#     for side in ("top","left","bottom","right"):
#         b = OxmlElement(f"w:{side}")
#         b.set(qn("w:val"),   "single")
#         b.set(qn("w:sz"),    sz)
#         b.set(qn("w:space"), "0")
#         b.set(qn("w:color"), color)
#         tcB.append(b)
#     tcPr.append(tcB)

# def _pad(cell, top=60, bot=60, left=100, right=100):
#     # Use python-docx margin properties (avoids raw XML schema issues)
#     from docx.shared import Twips
#     cell.paragraphs[0].paragraph_format.left_indent   = None
#     cell.paragraphs[0].paragraph_format.right_indent  = None
#     # Apply via table cell margins using OOXML 'w:tcMar' with valid element names
#     # Skipping raw tcMar to avoid schema validation errors — paragraph spacing handles spacing
#     pass

# def wc(cell, text, bold=False, italic=False, color=None,
#        size=9, align=WD_ALIGN_PARAGRAPH.LEFT,
#        fill=None, border="AAAAAA", border_sz="6"):
#     """Write styled text into a cell."""
#     # OOXML tcPr child order: tcBorders → shd → tcMar
#     _borders(cell, border, border_sz)
#     if fill:   _shd(cell, fill)
#     _pad(cell)
#     cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
#     p = cell.paragraphs[0]
#     p.alignment = align
#     p.paragraph_format.space_before = Pt(1)
#     p.paragraph_format.space_after  = Pt(1)
#     run = p.add_run(str(text) if text is not None else "")
#     run.bold         = bold
#     run.italic       = italic
#     run.font.name    = "Arial"
#     run.font.size    = Pt(size)
#     if color:
#         run.font.color.rgb = color


# # =============================================================================
# #  TABLE BUILDERS
# # =============================================================================

# def new_table(doc, cols, col_inches):
#     t = doc.add_table(rows=1, cols=cols)
#     t.style = "Table Grid"
#     return t

# def set_col_widths(table, col_inches):
#     for row in table.rows:
#         for j, cell in enumerate(row.cells):
#             cell.width = int(col_inches[j] * 1440)

# def add_hdr(table, labels, col_inches,
#             bg=HEX["dark_blue"], border=HEX["dark_blue"]):
#     row = table.rows[0]
#     for j, lbl in enumerate(labels):
#         wc(row.cells[j], lbl, bold=True, color=RGB["white"],
#            size=9, align=WD_ALIGN_PARAGRAPH.CENTER,
#            fill=bg, border=border, border_sz="8")
#     set_col_widths(table, col_inches)

# def add_row(table, vals, col_inches, stripe=False,
#             bolds=None, colors=None, fills=None,
#             border="AAAAAA"):
#     row = table.add_row()
#     bg  = HEX["light_gray"] if stripe else HEX["white"]
#     for j, val in enumerate(vals):
#         bold  = bolds[j]  if bolds  else False
#         col   = colors[j] if colors else (RGB["dark_blue"] if bold else None)
#         fill  = fills[j]  if fills  else bg
#         wc(row.cells[j], val, bold=bold, size=9,
#            color=col, fill=fill, border=border)
#     set_col_widths(table, col_inches)

# def kv_table(doc, pairs, w=(2.5, 6.0)):
#     t = new_table(doc, 2, w)
#     add_hdr(t, ["Field","Value / Auto-Detected"], w, bg=HEX["mid_blue"])
#     for i,(k,v) in enumerate(pairs):
#         add_row(t, [k, v or ""], w, stripe=i%2==0,
#                 bolds=[True,False])

# def iso_table(doc, rows,
#               w=(2.0, 2.8, 1.2, 1.4, 1.1)):
#     t = new_table(doc, 5, w)
#     add_hdr(t, ["Parameter / Step","Value / Evidence",
#                 "ISO Reference","Status","Responsible"], w)
#     for i,r in enumerate(rows):
#         add_row(t,
#                 [r.get("step",""), r.get("val",""),
#                  r.get("iso",""),  r.get("status","\u2610 Pending  \u2610 Done"),
#                  r.get("resp","")],
#                 w, stripe=i%2==0, bolds=[True,False,False,False,False])


# # =============================================================================
# #  DOCUMENT FORMATTING HELPERS
# # =============================================================================

# def add_title(doc, text, size=22, color=RGB["dark_blue"], bold=True):
#     p   = doc.add_paragraph()
#     run = p.add_run(text)
#     run.bold           = bold
#     run.font.name      = "Arial"
#     run.font.size      = Pt(size)
#     run.font.color.rgb = color
#     p.paragraph_format.space_before = Pt(4)
#     p.paragraph_format.space_after  = Pt(3)

# def add_section(doc, num, title, color=RGB["mid_blue"], size=13):
#     p   = doc.add_paragraph()
#     run = p.add_run(f"{num}. {title}")
#     run.bold           = True
#     run.font.name      = "Arial"
#     run.font.size      = Pt(size)
#     run.font.color.rgb = color
#     p.paragraph_format.space_before = Pt(10)
#     p.paragraph_format.space_after  = Pt(3)
#     pPr  = p._p.get_or_add_pPr()
#     pBdr = OxmlElement("w:pBdr")
#     bot  = OxmlElement("w:bottom")
#     bot.set(qn("w:val"),   "single")
#     bot.set(qn("w:sz"),    "6")
#     bot.set(qn("w:space"), "4")
#     bot.set(qn("w:color"), "2E75B6")
#     pBdr.append(bot)
#     pPr.insert(0, pBdr)  # pBdr must come before spacing in pPr

# def add_note(doc, text):
#     p   = doc.add_paragraph()
#     run = p.add_run(f"  {text}")
#     run.italic         = True
#     run.font.name      = "Arial"
#     run.font.size      = Pt(8)
#     run.font.color.rgb = RGB["mid_blue"]
#     p.paragraph_format.space_before = Pt(0)
#     p.paragraph_format.space_after  = Pt(4)

# def add_part_banner(doc, label, subtitle, bg=HEX["dark_blue"]):
#     doc.add_page_break()
#     p   = doc.add_paragraph()
#     run = p.add_run(f"  {label}")
#     run.bold           = True
#     run.font.name      = "Arial"
#     run.font.size      = Pt(22)
#     run.font.color.rgb = RGB["white"]
#     p.paragraph_format.space_before = Pt(4)
#     p.paragraph_format.space_after  = Pt(2)
#     pPr = p._p.get_or_add_pPr()
#     shd = OxmlElement("w:shd")
#     shd.set(qn("w:val"),   "clear")
#     shd.set(qn("w:color"), "auto")
#     shd.set(qn("w:fill"),  bg)
#     pPr.insert(0, shd)   # shd must come before spacing/jc in pPr
#     p2  = doc.add_paragraph()
#     r2  = p2.add_run(f"  {subtitle}")
#     r2.italic         = True
#     r2.font.name      = "Arial"
#     r2.font.size      = Pt(10)
#     r2.font.color.rgb = RGB["dark_blue"]
#     p2.paragraph_format.space_after = Pt(6)

# def add_img(doc, path, caption=None, width=5.8):
#     try:
#         doc.add_picture(str(path), width=Inches(width))
#         if caption:
#             p   = doc.add_paragraph()
#             run = p.add_run(caption)
#             run.italic         = True
#             run.font.name      = "Arial"
#             run.font.size      = Pt(8)
#             run.font.color.rgb = RGB["dark_blue"]
#             p.alignment        = WD_ALIGN_PARAGRAPH.CENTER
#     except Exception as e:
#         img_placeholder(doc, f"{caption or path} — {e}")

# def img_placeholder(doc, label):
#     p   = doc.add_paragraph()
#     run = p.add_run(f"  [ IMAGE PLACEHOLDER  —  {label} ]  ")
#     run.bold           = True
#     run.font.name      = "Arial"
#     run.font.size      = Pt(9)
#     run.font.color.rgb = RGB["mid_blue"]
#     pPr = p._p.get_or_add_pPr()
#     shd = OxmlElement("w:shd")
#     shd.set(qn("w:val"),   "clear")
#     shd.set(qn("w:color"), "auto")
#     shd.set(qn("w:fill"),  HEX["light_blue"])
#     pPr.insert(0, shd)   # shd must come before spacing in pPr
#     p.paragraph_format.space_before = Pt(4)
#     p.paragraph_format.space_after  = Pt(4)


# # =============================================================================
# #  AUTO-SCAN FUNCTIONS
# # =============================================================================

# def find_exp_folder(base, hint=None):
#     if hint and Path(hint).exists():
#         return Path(hint)
#     # newest folder containing results.csv
#     candidates = sorted(
#         Path(base).rglob("results.csv"),
#         key=lambda p: p.stat().st_mtime, reverse=True
#     )
#     if candidates:
#         return candidates[0].parent
#     # fallback: folder with best.pt
#     for p in Path(base).rglob("best.pt"):
#         return p.parent.parent
#     raise FileNotFoundError(
#         "No YOLO experiment folder detected. Use --exp <path> to specify one."
#     )

# def find_yaml(exp_folder, name):
#     for p in [exp_folder/name,
#               exp_folder.parent/name,
#               exp_folder.parent.parent/name]:
#         if p.exists():
#             return p
#     return None

# def load_yaml(path):
#     if not YAML_OK or not path or not Path(path).exists():
#         return {}
#     with open(path) as f:
#         return yaml.safe_load(f) or {}

# def count_images(folder):
#     if not folder or not Path(folder).exists():
#         return 0
#     exts = {".jpg",".jpeg",".png",".bmp",".webp"}
#     return sum(1 for p in Path(folder).rglob("*") if p.suffix.lower() in exts)

# def file_md5(path):
#     p = Path(path)
#     if not p.exists():
#         return "N/A"
#     h = hashlib.md5()
#     with open(p,"rb") as f:
#         for chunk in iter(lambda: f.read(8192), b""):
#             h.update(chunk)
#     return h.hexdigest()

# def file_mb(path):
#     p = Path(path)
#     return f"{p.stat().st_size/1e6:.2f} MB" if p.exists() else "N/A"

# def detect_hardware():
#     d = {}
#     d["python"]    = sys.version.split()[0]
#     d["os"]        = platform.platform()
#     d["cpu"]       = platform.processor() or platform.machine()
#     d["cpu_cores"] = str(os.cpu_count())
#     if PSUTIL_OK:
#         vm = psutil.virtual_memory()
#         d["ram"]  = f"{vm.total/1e9:.1f} GB"
#         dk = psutil.disk_usage(os.getcwd())
#         d["disk"] = f"{dk.free/1e9:.1f} GB free / {dk.total/1e9:.1f} GB total"
#     else:
#         d["ram"] = d["disk"] = "install psutil"
#     if TORCH_OK:
#         d["torch"]     = torch.__version__
#         d["cuda"]      = torch.version.cuda or "N/A"
#         d["gpu"]       = str(torch.cuda.is_available())
#         if torch.cuda.is_available():
#             d["gpu_name"]  = torch.cuda.get_device_name(0)
#             props = torch.cuda.get_device_properties(0)
#             d["gpu_vram"]  = f"{props.total_memory/1e9:.1f} GB"
#             d["gpu_count"] = str(torch.cuda.device_count())
#         else:
#             d["gpu_name"] = d["gpu_vram"] = d["gpu_count"] = "N/A"
#     else:
#         for k in ("torch","cuda","gpu","gpu_name","gpu_vram","gpu_count"):
#             d[k] = "install torch"
#     return d

# def extract_metrics(csv_path):
#     empty = {k:"N/A" for k in (
#         "precision","recall","map50","map5095",
#         "box_loss_train","obj_loss_train","cls_loss_train",
#         "box_loss_val","best_epoch","total_epochs")}
#     if not PANDAS_OK or not Path(csv_path).exists():
#         return empty
#     try:
#         df = pd.read_csv(csv_path)
#         df.columns = [c.strip() for c in df.columns]
#         last = df.iloc[-1]
#         def g(key):
#             for c in df.columns:
#                 if key.lower() in c.lower():
#                     try:    return round(float(last[c]), 4)
#                     except: return str(last[c])
#             return "N/A"
#         best_ep = "N/A"
#         for c in df.columns:
#             if "map50" in c.lower() and "95" not in c.lower():
#                 best_ep = str(int(df[c].idxmax()) + 1)
#                 break
#         return {
#             "precision":      g("precision"),
#             "recall":         g("recall"),
#             "map50":          g("mAP50("),
#             "map5095":        g("mAP50-95"),
#             "box_loss_train": g("train/box"),
#             "obj_loss_train": g("train/obj"),
#             "cls_loss_train": g("train/cls"),
#             "box_loss_val":   g("val/box"),
#             "best_epoch":     best_ep,
#             "total_epochs":   str(len(df)),
#         }
#     except Exception as e:
#         print(f"  Warning: metrics parse error — {e}")
#         return empty

# def get_git_info(folder):
#     info = {"available": False}
#     if not GIT_OK:
#         info["note"] = "gitpython not installed. Run: pip install gitpython"
#         return info
#     try:
#         repo = git.Repo(folder, search_parent_directories=True)
#         info["available"]   = True
#         info["branch"]      = repo.active_branch.name
#         info["last_commit"] = repo.head.commit.hexsha[:10]
#         info["commit_msg"]  = repo.head.commit.message.strip()[:120]
#         info["author"]      = str(repo.head.commit.author)
#         info["date"]        = datetime.fromtimestamp(
#                                   repo.head.commit.committed_date
#                               ).strftime("%Y-%m-%d %H:%M")
#         info["log"] = [
#             {"hash":   c.hexsha[:8],
#              "msg":    c.message.strip()[:80],
#              "author": str(c.author).split("<")[0].strip(),
#              "date":   datetime.fromtimestamp(c.committed_date).strftime("%Y-%m-%d")}
#             for c in list(repo.iter_commits())[:10]
#         ]
#         try:
#             diffs = repo.head.commit.diff("HEAD~1")
#             info["changed_files"] = [d.a_path for d in diffs]
#         except Exception:
#             info["changed_files"] = []
#     except Exception as e:
#         info["note"] = f"Not a git repo or error: {e}"
#     return info

# def load_test_cases(csv_path):
#     if not PANDAS_OK or not csv_path or not Path(csv_path).exists():
#         return []
#     try:
#         df = pd.read_csv(csv_path)
#         return df.to_dict("records")
#     except Exception as e:
#         print(f"  Warning: test CSV read error — {e}")
#         return []

# def find_images(exp_folder):
#     imgs = {}
#     for fname, key in [
#         ("results.png",          "results"),
#         ("confusion_matrix.png", "confusion_matrix"),
#         ("PR_curve.png",         "PR_curve"),
#         ("F1_curve.png",         "F1_curve"),
#         ("P_curve.png",          "P_curve"),
#         ("R_curve.png",          "R_curve"),
#         ("labels.jpg",           "labels"),
#         ("confusion_matrix_normalized.png", "confusion_matrix_norm"),
#     ]:
#         p = exp_folder / fname
#         if p.exists():
#             imgs[key] = p
#     preds = sorted(exp_folder.glob("val_batch*_pred*"))[:3]
#     if preds:
#         imgs["predictions"] = preds
#     label_imgs = sorted(exp_folder.glob("val_batch*_labels*"))[:2]
#     if label_imgs:
#         imgs["label_samples"] = label_imgs
#     return imgs


# # =============================================================================
# #  REPORT GENERATION
# # =============================================================================


# # =============================================================================
# #  POST-SAVE PATCH: fix python-docx settings.xml zoom attribute
# # =============================================================================

# def _patch_settings_zoom(docx_path):
#     """Remove malformed w:zoom element that python-docx writes without w:percent."""
#     import zipfile, re
#     p = Path(docx_path)
#     files = {}
#     with zipfile.ZipFile(p, 'r') as z:
#         for name in z.namelist():
#             files[name] = z.read(name)
#     if 'word/settings.xml' in files:
#         s = files['word/settings.xml'].decode('utf-8')
#         s = re.sub(r'<w:zoom[^/]*/>', '', s)
#         s = re.sub(r'<w:zoom[^>]*></w:zoom>', '', s)
#         files['word/settings.xml'] = s.encode('utf-8')
#     with zipfile.ZipFile(p, 'w', zipfile.ZIP_DEFLATED) as z:
#         for name, data in files.items():
#             z.writestr(name, data)


# def generate_report(exp_folder, version="v1.0", test_csv=None, notes=None):

#     exp_folder = Path(exp_folder)
#     TODAY      = datetime.today().strftime("%Y-%m-%d")
#     TIMESTAMP  = datetime.today().strftime("%Y%m%d_%H%M%S")
#     DOC_ID     = "AI-CV-EXP-002"
#     OUT_DIR    = Path("audit_reports")
#     OUT_DIR.mkdir(exist_ok=True)

#     print(f"\n{'='*60}")
#     print(f"  CV Audit Report Generator")
#     print(f"  Experiment : {exp_folder}")
#     print(f"  Version    : {version}")
#     print(f"{'='*60}")

#     # -- Scan ------------------------------------------------------------------
#     print("\n[ 1/8 ] Scanning experiment folder …")
#     data_yaml   = find_yaml(exp_folder, "data.yaml")
#     hyp_yaml    = find_yaml(exp_folder, "hyp.yaml") or \
#                   find_yaml(exp_folder, "hyp.scratch-low.yaml") or \
#                   find_yaml(exp_folder, "hyp.scratch.yaml")
#     opt_yaml    = find_yaml(exp_folder, "opt.yaml")
#     results_csv = exp_folder / "results.csv"
#     best_pt     = exp_folder / "weights" / "best.pt"
#     last_pt     = exp_folder / "weights" / "last.pt"

#     print("[ 2/8 ] Loading YAML configs …")
#     data    = load_yaml(data_yaml)
#     hyp     = load_yaml(hyp_yaml)
#     opt     = load_yaml(opt_yaml)
#     merged  = {**hyp, **opt}   # combined hyperparameter lookup

#     print("[ 3/8 ] Extracting metrics …")
#     metrics = extract_metrics(results_csv)

#     print("[ 4/8 ] Detecting hardware …")
#     hw = detect_hardware()

#     print("[ 5/8 ] Reading git history …")
#     git_info = get_git_info(exp_folder)

#     print("[ 6/8 ] Loading test cases …")
#     test_cases = load_test_cases(test_csv)

#     print("[ 7/8 ] Collecting images …")
#     imgs       = find_images(exp_folder)
#     classes    = data.get("names", [])
#     train_cnt  = count_images(data.get("train",""))
#     val_cnt    = count_images(data.get("val",""))

#     # -- Build document --------------------------------------------------------
#     print("[ 8/8 ] Building report …")
#     doc = Document()
#     for sec in doc.sections:
#         sec.top_margin    = Inches(0.75)
#         sec.bottom_margin = Inches(0.75)
#         sec.left_margin   = Inches(0.75)
#         sec.right_margin  = Inches(0.75)

#     # =========================================================================
#     # COVER
#     # =========================================================================
#     add_title(doc, "EXPERIMENT AUDIT REPORT", size=22)
#     add_title(doc, "Computer Vision Model  —  YOLO Training Documentation",
#               size=12, color=RGB["mid_blue"], bold=False)
#     doc.add_paragraph()

#     kv_table(doc, [
#         ("Document ID",       DOC_ID),
#         ("Report Version",    version),
#         ("Generated Date",    TODAY),
#         ("Classification",    "Confidential"),
#         ("Experiment Folder", str(exp_folder)),
#         ("Git Branch",        git_info.get("branch","N/A")),
#         ("Last Commit",       git_info.get("last_commit","N/A")),
#         ("Prepared By",       ""),
#         ("Reviewed By",       ""),
#         ("Compliance",        "ISO 9001:2015  |  ISO/IEC 27001:2022  |  ISO/IEC 25010:2023"),
#     ])

#     doc.add_paragraph()
#     add_section(doc, 1, "Document Revision History")
#     t = new_table(doc, 4, (1.0, 1.1, 4.6, 1.8))
#     add_hdr(t, ["Version","Date","Description","Approved By"], (1.0,1.1,4.6,1.8))
#     add_row(t, [version, TODAY, "Initial auto-generated report", ""],
#             (1.0,1.1,4.6,1.8), stripe=True, bolds=[True,False,False,False])
#     for i in range(2):
#         add_row(t, ["","","",""], (1.0,1.1,4.6,1.8), stripe=i%2==0)

#     # =========================================================================
#     # PART 1
#     # =========================================================================
#     add_part_banner(doc,
#         "PART 1  —  INITIAL PHASE",
#         "Project Setup  ·  Dataset  ·  Hardware  ·  Hyperparameters",
#         HEX["dark_blue"])

#     # -- 2. Document Control --------------------------------------------------
#     add_section(doc, 2, "Document Control")
#     kv_table(doc, [
#         ("Script",              "cv_audit_pipeline.py"),
#         ("Script Version",      "1.0"),
#         ("Report Version",      version),
#         ("Experiment Folder",   str(exp_folder)),
#         ("data.yaml",           str(data_yaml  or "not found")),
#         ("hyp.yaml",            str(hyp_yaml   or "not found")),
#         ("opt.yaml",            str(opt_yaml   or "not found")),
#         ("results.csv",         str(results_csv) if results_csv.exists() else "not found"),
#         ("Run Timestamp",       TIMESTAMP),
#         ("Operator / Engineer", ""),
#         ("Notes",               notes or ""),
#     ])

#     # -- 3. Dataset Information -----------------------------------------------
#     doc.add_paragraph()
#     add_section(doc, 3, "Dataset Information")
#     add_note(doc, "Auto-loaded from data.yaml. Image counts via recursive file scan.")
#     iso_table(doc, [
#         {"step":"data.yaml Path",          "val": str(data_yaml or "not found"),           "iso":"ISO 9001 §7.5.1"},
#         {"step":"Train Dataset Path",      "val": data.get("train",""),                    "iso":"ISO 9001 §8.4"},
#         {"step":"Validation Dataset Path", "val": data.get("val",""),                      "iso":"ISO 9001 §8.4"},
#         {"step":"Test Dataset Path",       "val": data.get("test","not defined"),           "iso":"ISO 9001 §8.4"},
#         {"step":"Train Image Count",       "val": str(train_cnt),                          "iso":"ISO 9001 §8.2.3"},
#         {"step":"Validation Image Count",  "val": str(val_cnt),                            "iso":"ISO 9001 §8.2.3"},
#         {"step":"Number of Classes (nc)",  "val": str(data.get("nc", len(classes))),       "iso":"ISO 25010 §4.1"},
#         {"step":"Class Names",             "val": ", ".join(str(c) for c in classes),      "iso":"ISO 25010 §4.1"},
#         {"step":"Annotation Format",       "val": "YOLO txt (one file per image)",         "iso":"ISO 27001 §8.1"},
#         {"step":"Train / Val / Test Split","val": "",                                      "iso":"ISO 9001 §8.4"},
#         {"step":"Data Leakage Prevention", "val": "\u2610 Verified — no overlap",          "iso":"ISO 27001 §8.2"},
#         {"step":"Duplicate Image Check",   "val": "",                                      "iso":"ISO 25010 §4.2.3"},
#         {"step":"Corrupted Image Removal", "val": "",                                      "iso":"ISO 25010 §4.2.1"},
#         {"step":"Dataset Version / Tag",   "val": "",                                      "iso":"ISO 9001 §7.5.3"},
#         {"step":"Dataset Source / Origin", "val": "",                                      "iso":"ISO 27001 §5.9"},
#     ])

#     # -- 4. Hardware & Software -----------------------------------------------
#     doc.add_paragraph()
#     add_section(doc, 4, "Hardware & Software Environment")
#     add_note(doc, "Auto-detected via torch, psutil, platform.")
#     kv_table(doc, [
#         ("Python Version",         hw["python"]),
#         ("Operating System",       hw["os"]),
#         ("CPU",                    hw["cpu"]),
#         ("CPU Core Count",         hw["cpu_cores"]),
#         ("RAM",                    hw["ram"]),
#         ("Disk Space",             hw["disk"]),
#         ("PyTorch Version",        hw["torch"]),
#         ("CUDA Version",           hw["cuda"]),
#         ("GPU Available",          hw["gpu"]),
#         ("GPU Name",               hw["gpu_name"]),
#         ("GPU VRAM",               hw["gpu_vram"]),
#         ("GPU Count",              hw["gpu_count"]),
#         ("Training Environment",   "Colab / EC2 / SageMaker / Local — specify"),
#         ("YOLO Version",           str(opt.get("yolo_version","")) or ""),
#         ("Mixed Precision (AMP)",  str(opt.get("amp","")) or ""),
#     ])

#     # -- 5. Training Hyperparameters ------------------------------------------
#     doc.add_paragraph()
#     add_section(doc, 5, "Training Hyperparameters")
#     add_note(doc, "Auto-loaded from hyp.yaml and opt.yaml. Empty cells = not found in YAML.")

#     HPARAMS = [
#         # (display name, yaml key(s), default)
#         ("epochs",             ["epochs"],             "100–300"),
#         ("imgsz",              ["imgsz","img_size"],   "640"),
#         ("batch",              ["batch_size","batch"],  "16 / -1"),
#         ("lr0",                ["lr0"],                "0.01"),
#         ("lrf",                ["lrf"],                "0.01"),
#         ("momentum",           ["momentum"],           "0.937"),
#         ("weight_decay",       ["weight_decay"],       "0.0005"),
#         ("warmup_epochs",      ["warmup_epochs"],      "3.0"),
#         ("warmup_momentum",    ["warmup_momentum"],    "0.8"),
#         ("warmup_bias_lr",     ["warmup_bias_lr"],     "0.1"),
#         ("box (loss gain)",    ["box"],                "0.05"),
#         ("cls (loss gain)",    ["cls"],                "0.5"),
#         ("obj (loss gain)",    ["obj"],                "1.0"),
#         ("iou_t",              ["iou_t"],              "0.20"),
#         ("anchor_t",           ["anchor_t"],           "4.0"),
#         ("fl_gamma",           ["fl_gamma"],           "0.0"),
#         ("hsv_h",              ["hsv_h"],              "0.015"),
#         ("hsv_s",              ["hsv_s"],              "0.7"),
#         ("hsv_v",              ["hsv_v"],              "0.4"),
#         ("degrees",            ["degrees"],            "0.0"),
#         ("translate",          ["translate"],          "0.1"),
#         ("scale",              ["scale"],              "0.5"),
#         ("shear",              ["shear"],              "0.0"),
#         ("flipud",             ["flipud"],             "0.0"),
#         ("fliplr",             ["fliplr"],             "0.5"),
#         ("mosaic",             ["mosaic"],             "1.0"),
#         ("mixup",              ["mixup"],              "0.0"),
#         ("copy_paste",         ["copy_paste"],         "0.0"),
#         ("optimizer",          ["optimizer"],          "SGD / Adam"),
#         ("patience",           ["patience"],           "50"),
#         ("cos_lr",             ["cos_lr"],             "False"),
#         ("label_smoothing",    ["label_smoothing"],    "0.0"),
#         ("device",             ["device"],             "0 / cpu"),
#         ("workers",            ["workers"],            "8"),
#         ("dropout",            ["dropout"],            "0.0"),
#     ]

#     w5 = (2.1, 1.7, 1.7, 1.2, 1.8)
#     t  = new_table(doc, 5, w5)
#     add_hdr(t, ["Hyperparameter","Value Used","Default","Source","Notes / Justification"], w5)
#     for i, (display, keys, default) in enumerate(HPARAMS):
#         val    = ""
#         source = ""
#         for k in keys:
#             if k in hyp:
#                 val    = str(hyp[k])
#                 source = "hyp.yaml"
#                 break
#             elif k in opt:
#                 val    = str(opt[k])
#                 source = "opt.yaml"
#                 break
#         add_row(t, [display, val, default, source, ""],
#                 w5, stripe=i%2==0, bolds=[True,False,False,False,False])

#     # =========================================================================
#     # PART 2
#     # =========================================================================
#     add_part_banner(doc,
#         "PART 2  —  EXECUTION PHASE",
#         "Metrics  ·  Artifacts  ·  Visualizations  ·  Tests  ·  Git  ·  Deployment",
#         HEX["dark_navy"])

#     # -- 6. Validation Metrics ------------------------------------------------
#     add_section(doc, 6, "Validation Metrics & Accuracy Summary",
#                 color=RGB["dark_green"])
#     add_note(doc, f"Auto-extracted from results.csv. Best epoch: {metrics['best_epoch']} / Total: {metrics['total_epochs']}.")

#     def pf(val, thresh):
#         try:
#             return "PASS  \u2713" if float(val) >= thresh else "FAIL  \u2717"
#         except:
#             return "\u2014"

#     MROWS = [
#         ("Precision (B)",        metrics["precision"],       ">=0.80", 0.80, "ISO 25010 §4.2.1"),
#         ("Recall (B)",           metrics["recall"],          ">=0.75", 0.75, "ISO 25010 §4.2.2"),
#         ("mAP@50",               metrics["map50"],           ">=0.75", 0.75, "ISO 25010 §4.2.3"),
#         ("mAP@50-95",            metrics["map5095"],         ">=0.50", 0.50, "ISO 25010 §4.2.3"),
#         ("Train Box Loss",       metrics["box_loss_train"],  "Converge","",  "ISO 9001 §8.5.1"),
#         ("Train Obj Loss",       metrics["obj_loss_train"],  "Converge","",  "ISO 9001 §8.5.1"),
#         ("Train Cls Loss",       metrics["cls_loss_train"],  "Converge","",  "ISO 9001 §8.5.1"),
#         ("Val Box Loss",         metrics["box_loss_val"],    "Converge","",  "ISO 9001 §8.6"),
#         ("Best Epoch",           metrics["best_epoch"],      "—",       "",  "ISO 9001 §9.1"),
#         ("Total Epochs",         metrics["total_epochs"],    "—",       "",  "ISO 9001 §9.1"),
#         ("Inference Time (ms)",  "",                         "<=50 ms","",   "ISO 25010 §8.1"),
#         ("Model Size (best.pt)", file_mb(best_pt),           "Document","",  "ISO 27001 §8.1"),
#     ]

#     wm = (2.1, 1.5, 1.3, 1.3, 2.3)
#     tm = new_table(doc, 5, wm)
#     add_hdr(tm, ["Metric","Value","Threshold","Pass / Fail","ISO Reference"],
#             wm, bg=HEX["dark_green"], border=HEX["dark_green"])
#     for i, (m, val, thresh, tnum, iso) in enumerate(MROWS):
#         res    = pf(val, tnum) if tnum != "" else "—"
#         bg     = HEX["light_green"] if i%2==0 else HEX["white"]
#         pf_col = RGB["dark_green"] if "PASS" in str(res) else (
#                  RGB["red"]        if "FAIL" in str(res) else None)
#         row    = tm.add_row()
#         wc(row.cells[0], m,     bold=True,  size=9, fill=bg, color=RGB["dark_green"], border=HEX["dark_green"])
#         wc(row.cells[1], val,   size=9,     fill=bg, color=RGB["mid_blue"], border=HEX["dark_green"])
#         wc(row.cells[2], thresh,size=9,     fill=bg, border=HEX["dark_green"])
#         wc(row.cells[3], res,   bold=True,  size=9, fill=bg, color=pf_col, border=HEX["dark_green"])
#         wc(row.cells[4], iso,   size=8,     fill=bg, color=RGB["dark_blue"], border=HEX["dark_green"])
#         set_col_widths(tm, wm)

#     # -- 7. Artifacts & Model File Paths --------------------------------------
#     doc.add_paragraph()
#     add_section(doc, 7, "Training Artifacts & Model File Paths")
#     add_note(doc, "File sizes and MD5 hashes auto-computed. Full paths shown for direct access.")

#     ARTIFACTS = [
#         ("weights/best.pt",              best_pt),
#         ("weights/last.pt",              last_pt),
#         ("results.csv",                  exp_folder/"results.csv"),
#         ("hyp.yaml",                     hyp_yaml  or exp_folder/"hyp.yaml"),
#         ("opt.yaml",                     opt_yaml  or exp_folder/"opt.yaml"),
#         ("data.yaml",                    data_yaml or exp_folder/"data.yaml"),
#         ("results.png",                  exp_folder/"results.png"),
#         ("confusion_matrix.png",         exp_folder/"confusion_matrix.png"),
#         ("PR_curve.png",                 exp_folder/"PR_curve.png"),
#         ("F1_curve.png",                 exp_folder/"F1_curve.png"),
#         ("P_curve.png",                  exp_folder/"P_curve.png"),
#         ("R_curve.png",                  exp_folder/"R_curve.png"),
#         ("labels.jpg",                   exp_folder/"labels.jpg"),
#         ("train_batch0.jpg",             exp_folder/"train_batch0.jpg"),
#         ("val_batch0_pred.jpg",          exp_folder/"val_batch0_pred.jpg"),
#     ]

#     wa = (1.8, 2.9, 0.9, 0.9, 2.0)
#     ta = new_table(doc, 5, wa)
#     add_hdr(ta, ["Artifact","Full Path","Size","Exists","MD5 Hash"], wa)
#     for i, (name, path) in enumerate(ARTIFACTS):
#         path = Path(path) if path else Path("")
#         ex   = "Yes \u2713" if path.exists() else "No \u2717"
#         sz   = file_mb(path)   if path.exists() else "—"
#         md5  = file_md5(path)  if path.exists() else "—"
#         bg   = HEX["light_gray"] if i%2==0 else HEX["white"]
#         ex_c = RGB["dark_green"] if "Yes" in ex else RGB["red"]
#         row  = ta.add_row()
#         wc(row.cells[0], name,         bold=True, size=8,  fill=bg)
#         wc(row.cells[1], str(path),    size=7,    fill=bg, color=RGB["mid_blue"])
#         wc(row.cells[2], sz,           size=8,    fill=bg)
#         wc(row.cells[3], ex, bold=True,size=8,    fill=bg, color=ex_c)
#         wc(row.cells[4], (md5[:16]+"…") if len(md5)>16 else md5,
#                            size=7,    fill=bg, color=RGB["dark_blue"])
#         set_col_widths(ta, wa)

#     # -- 8. Visualizations ----------------------------------------------------
#     doc.add_paragraph()
#     add_section(doc, 8, "Visualizations & Training Graphs")
#     add_note(doc, "Images auto-inserted from experiment folder. Blue placeholders = file not found.")

#     VIZ = [
#         ("results",               "Training Curves  —  Loss & Metrics over Epochs"),
#         ("confusion_matrix",      "Confusion Matrix"),
#         ("confusion_matrix_norm", "Confusion Matrix (Normalized)"),
#         ("PR_curve",              "Precision-Recall Curve"),
#         ("F1_curve",              "F1 Confidence Curve"),
#         ("P_curve",               "Precision Confidence Curve"),
#         ("R_curve",               "Recall Confidence Curve"),
#         ("labels",                "Class Label Distribution"),
#     ]
#     for key, caption in VIZ:
#         if key in imgs:
#             add_img(doc, imgs[key], caption=caption)
#         else:
#             img_placeholder(doc, caption)
#         doc.add_paragraph()

#     add_section(doc, "8b", "Sample Prediction Outputs & Ground Truth")
#     if "predictions" in imgs:
#         for p in imgs["predictions"]:
#             add_img(doc, p, caption=f"Prediction Output: {p.name}")
#             doc.add_paragraph()
#     else:
#         img_placeholder(doc, "val_batch0_pred.jpg  —  run validation to generate")
#         img_placeholder(doc, "val_batch1_pred.jpg")

#     if "label_samples" in imgs:
#         for p in imgs["label_samples"]:
#             add_img(doc, p, caption=f"Ground Truth Labels: {p.name}")
#             doc.add_paragraph()

#     # -- 9. Test Cases --------------------------------------------------------
#     doc.add_paragraph()
#     add_section(doc, 9, "Test Cases")

#     TCOLS   = ["test_id","description","input","expected","actual","pass_fail","notes"]
#     TCOLS_W = (0.6, 1.5, 1.5, 1.3, 1.3, 0.9, 1.4)

#     if test_cases:
#         add_note(doc, f"Loaded {len(test_cases)} test cases from CSV.")
#         cols = list(test_cases[0].keys())
#         cw   = [8.5/len(cols)] * len(cols)
#         tt   = new_table(doc, len(cols), cw)
#         add_hdr(tt, cols, cw)
#         for i, rd in enumerate(test_cases):
#             vals  = [str(rd.get(c,"")) for c in cols]
#             fills = [None] * len(cols)
#             for ci, col in enumerate(cols):
#                 v = str(rd.get(col,"")).lower()
#                 if "pass" in v and ("pass_fail" in col.lower() or "status" in col.lower()):
#                     fills[ci] = HEX["light_green"]
#                 elif "fail" in v and ("pass_fail" in col.lower() or "status" in col.lower()):
#                     fills[ci] = "FFD7D7"
#             add_row(tt, vals, cw, stripe=i%2==0, fills=fills)
#     else:
#         add_note(doc, "No test CSV found. Use --testcsv tests.csv   |   Expected columns: test_id, description, input, expected, actual, pass_fail, notes")
#         tt = new_table(doc, len(TCOLS), TCOLS_W)
#         add_hdr(tt, ["Test ID","Description","Input / Image","Expected",
#                      "Actual","Pass / Fail","Notes"], TCOLS_W)
#         for i in range(6):
#             add_row(tt, [""]*len(TCOLS), TCOLS_W, stripe=i%2==0)

#     # -- 10. Git Version History ----------------------------------------------
#     doc.add_paragraph()
#     add_section(doc, 10, "Git Version History & Code Changes")

#     if git_info.get("available"):
#         add_note(doc, f"Branch: {git_info['branch']}   Last commit: {git_info['last_commit']}   {git_info['date']}")
#         kv_table(doc, [
#             ("Branch",         git_info["branch"]),
#             ("Last Commit",    git_info["last_commit"]),
#             ("Commit Message", git_info["commit_msg"]),
#             ("Author",         git_info["author"]),
#             ("Commit Date",    git_info["date"]),
#         ])
#         doc.add_paragraph()
#         add_note(doc, "Recent commit log (up to 10):")
#         wg = (0.9, 1.3, 5.4, 0.9)
#         tg = new_table(doc, 4, wg)
#         add_hdr(tg, ["Hash","Date","Commit Message","Author"], wg)
#         for i, c in enumerate(git_info.get("log",[])):
#             add_row(tg, [c["hash"], c["date"], c["msg"], c["author"]],
#                     wg, stripe=i%2==0, bolds=[True,False,False,False])

#         if git_info.get("changed_files"):
#             doc.add_paragraph()
#             add_note(doc, "Files changed in last commit:")
#             wf = (4.5, 2.5, 1.5)
#             tf = new_table(doc, 3, wf)
#             add_hdr(tf, ["File Path","Change Type","ISO Reference"], wf)
#             for i, fp in enumerate(git_info["changed_files"]):
#                 add_row(tf, [fp, "Modified", "ISO 27001 §8.1"],
#                         wf, stripe=i%2==0)
#     else:
#         add_note(doc, git_info.get("note","Git info not available."))
#         iso_table(doc, [
#             {"step":"Git Repository URL",    "val":"", "iso":"ISO 27001 §8.1"},
#             {"step":"Branch Name",           "val":"", "iso":"ISO 9001 §7.5.3"},
#             {"step":"Current Commit Hash",   "val":"", "iso":"ISO 9001 §7.5.3"},
#             {"step":"Last Commit Message",   "val":"", "iso":"ISO 27001 §8.1"},
#             {"step":"Author / Engineer",     "val":"", "iso":"ISO 9001 §5.1"},
#             {"step":"Files Changed (count)", "val":"", "iso":"ISO 27001 §8.1"},
#             {"step":"Code Review Done",      "val":"\u2610 Yes  \u2610 No", "iso":"ISO 9001 §8.5.1"},
#             {"step":"Release Tag / Version", "val":version, "iso":"ISO 9001 §7.5.3"},
#         ])

#     # -- 11. Model Quality Assessment (ISO 25010) -----------------------------
#     doc.add_paragraph()
#     add_section(doc, 11, "Model Quality Assessment  —  ISO/IEC 25010")
#     iso_table(doc, [
#         {"step":"Functional Suitability", "val": f"mAP@50 = {metrics['map50']}",                  "iso":"ISO 25010 §4.2.1"},
#         {"step":"Performance Efficiency", "val": "Inference latency — fill after benchmark (ms)",  "iso":"ISO 25010 §8.1"},
#         {"step":"Reliability",            "val": f"Precision={metrics['precision']}  Recall={metrics['recall']}", "iso":"ISO 25010 §4.2.4"},
#         {"step":"Security",               "val": "Model MD5: "+file_md5(best_pt)[:16]+"…",         "iso":"ISO 25010 §4.2.6"},
#         {"step":"Maintainability",        "val": "Git: "+("Yes" if git_info.get("available") else "Not detected"), "iso":"ISO 25010 §4.2.7"},
#         {"step":"Portability",            "val": "Export: ONNX / TensorRT / TFLite",               "iso":"ISO 25010 §4.2.8"},
#         {"step":"Usability",              "val": "API / endpoint tested end-to-end",               "iso":"ISO 25010 §4.2.3"},
#         {"step":"Compatibility",          "val": "Tested on target deployment hardware",           "iso":"ISO 25010 §4.2.2"},
#     ])

#     # -- 12. Deployment Readiness ---------------------------------------------
#     doc.add_paragraph()
#     add_section(doc, 12, "Deployment Readiness")
#     iso_table(doc, [
#         {"step":"best.pt validated on held-out test set",    "val":"", "iso":"ISO 9001 §8.6"},
#         {"step":"Model exported (ONNX / TRT / TFLite)",      "val":"", "iso":"ISO 25010 §4.2.8"},
#         {"step":"Inference speed benchmarked (ms / image)",  "val":"", "iso":"ISO 25010 §8.1"},
#         {"step":"Target deployment environment defined",     "val":"", "iso":"ISO 9001 §8.5.1"},
#         {"step":"Monitoring / drift detection plan",         "val":"", "iso":"ISO 9001 §9.1"},
#         {"step":"Rollback strategy documented",              "val":"", "iso":"ISO 9001 §8.7"},
#         {"step":"Model card / spec documented",              "val":"", "iso":"ISO 27001 §7.5"},
#         {"step":"Stakeholder sign-off obtained",             "val":"", "iso":"ISO 9001 §8.2.3"},
#     ])

#     # -- 13. Sign-Off ---------------------------------------------------------
#     doc.add_paragraph()
#     add_section(doc, 13, "Sign-Off & Authorization")
#     ws = (2.0, 2.1, 2.0, 2.4)
#     ts = new_table(doc, 4, ws)
#     add_hdr(ts, ["Role","Name","Signature","Date"], ws)
#     for i, role in enumerate(["ML Engineer","QA / Validation Lead",
#                                "Data Scientist","Approved By"]):
#         add_row(ts, [role,"","",""], ws, stripe=i%2==0,
#                 bolds=[True,False,False,False])

#     # Footer
#     doc.add_paragraph()
#     p   = doc.add_paragraph()
#     run = p.add_run(
#         f"{DOC_ID}  |  {version}  |  {TODAY}  |  "
#         "ISO 9001:2015  ·  ISO/IEC 27001:2022  ·  ISO/IEC 25010:2023"
#     )
#     run.italic         = True
#     run.font.name      = "Arial"
#     run.font.size      = Pt(7)
#     run.font.color.rgb = RGB["dark_blue"]
#     p.alignment        = WD_ALIGN_PARAGRAPH.CENTER

#     # -- Save -----------------------------------------------------------------
#     out_name = f"CV_Audit_Report_{version}_{TIMESTAMP}.docx"
#     out_path = OUT_DIR / out_name
#     doc.save(out_path)
#     _patch_settings_zoom(out_path)

#     print(f"\n{'='*60}")
#     print(f"  Report saved  ->  {out_path}")
#     print(f"{'='*60}\n")
#     return out_path


# # =============================================================================
# #  CLI
# # =============================================================================

# def main():
#     ap = argparse.ArgumentParser(
#         description="Auto-scan YOLO experiment folder and generate ISO audit report."
#     )
#     ap.add_argument("--exp",     default=None,
#         help="YOLO experiment folder path  (default: auto-detect)")
#     ap.add_argument("--version", default="v1.0",
#         help="Model / report version tag  (default: v1.0)")
#     ap.add_argument("--testcsv", default=None,
#         help="Test cases CSV: test_id,description,input,expected,actual,pass_fail,notes")
#     ap.add_argument("--notes",   default=None,
#         help="Free-text notes for Document Control section")
#     args = ap.parse_args()

#     if args.exp:
#         exp = Path(args.exp)
#         if not exp.exists():
#             print(f"ERROR: Folder not found — {args.exp}")
#             sys.exit(1)
#     else:
#         try:
#             exp = find_exp_folder(os.getcwd())
#             print(f"  Auto-detected: {exp}")
#         except FileNotFoundError as e:
#             print(f"ERROR: {e}")
#             sys.exit(1)

#     generate_report(
#         exp_folder = exp,
#         version    = args.version,
#         test_csv   = args.testcsv,
#         notes      = args.notes,
#     )

# if __name__ == "__main__":
#     main()



















































"""
cv_audit_pipeline.py
====================
Auto-scan Computer Vision (YOLO) Experiment Audit Report Generator.

DROP & RUN — just point at your experiment folder:
    python cv_audit_pipeline.py
    python cv_audit_pipeline.py --exp runs/train/exp2
    python cv_audit_pipeline.py --exp runs/train/exp --version v1.3 --testcsv tests.csv

AUTO-DETECTS:
  - YOLO experiment folder  (runs/train/exp*)
  - data.yaml, hyp.yaml, opt.yaml
  - results.csv  (all metrics + best epoch)
  - weights/best.pt + last.pt  (path, size, MD5 hash)
  - All curve PNGs + prediction sample images
  - Git log + changed files  (if inside a git repo)
  - GPU / CPU / RAM / OS  (torch + psutil + platform)

REPORT SECTIONS:
  Part 1 - Initial Phase
    1. Cover / Metadata
    2. Document Revision History
    3. Document Control
    4. Dataset Information
    5. Hardware & Software Environment
    6. Training Hyperparameters
  Part 2 - Execution Phase
    7.  Validation Metrics + Accuracy Summary
    8.  Training Artifacts & Model File Paths
    9.  Visualizations (graphs + sample images)
    10. Test Cases Table
    11. Git Version History & Code Diff
    12. Model Quality Assessment (ISO 25010)
    13. Deployment Readiness
    14. Sign-Off

REQUIREMENTS:
    pip install python-docx pyyaml pandas psutil
    pip install gitpython          # optional, for git section
    pip install torch              # optional, for GPU detection

TEST CSV FORMAT (tests.csv):
    test_id,description,input,expected,actual,pass_fail,notes
"""

import os, sys, argparse, platform, hashlib, shutil
from datetime import datetime
from pathlib import Path

# -- optional imports ---------------------------------------------------------
try:
    import torch;        TORCH_OK  = True
except ImportError:      TORCH_OK  = False
try:
    import yaml;         YAML_OK   = True
except ImportError:      YAML_OK   = False
try:
    import pandas as pd; PANDAS_OK = True
except ImportError:      PANDAS_OK = False
try:
    import psutil;       PSUTIL_OK = True
except ImportError:      PSUTIL_OK = False
try:
    import git;          GIT_OK    = True
except ImportError:      GIT_OK    = False

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text  import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns    import qn
from docx.oxml       import OxmlElement


# =============================================================================
#  COLOUR PALETTE
# =============================================================================
HEX = dict(
    dark_blue   = "1F3864",
    mid_blue    = "2E5FA3",
    light_blue  = "D6E4F7",
    dark_green  = "1E5631",
    mid_green   = "2D7A47",
    light_green = "D6F0E0",
    gold        = "C9A227",
    light_gray  = "F2F2F2",
    white       = "FFFFFF",
    red         = "C00000",
    dark_navy   = "1A3A5C",
)

def hex2rgb(h):
    return RGBColor(int(h[0:2],16), int(h[2:4],16), int(h[4:6],16))

RGB = {k: hex2rgb(v) for k, v in HEX.items()}


# =============================================================================
#  XML / CELL HELPERS
# =============================================================================

def _shd(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  fill)
    tcPr.append(shd)

def _borders(cell, color="AAAAAA", sz="6"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcB  = OxmlElement("w:tcBorders")
    for side in ("top","left","bottom","right"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"),   "single")
        b.set(qn("w:sz"),    sz)
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), color)
        tcB.append(b)
    tcPr.append(tcB)

def _pad(cell, top=60, bot=60, left=100, right=100):
    # Use python-docx margin properties (avoids raw XML schema issues)
    from docx.shared import Twips
    cell.paragraphs[0].paragraph_format.left_indent   = None
    cell.paragraphs[0].paragraph_format.right_indent  = None
    # Apply via table cell margins using OOXML 'w:tcMar' with valid element names
    # Skipping raw tcMar to avoid schema validation errors — paragraph spacing handles spacing
    pass

def wc(cell, text, bold=False, italic=False, color=None,
       size=9, align=WD_ALIGN_PARAGRAPH.LEFT,
       fill=None, border="AAAAAA", border_sz="6"):
    """Write styled text into a cell."""
    # OOXML tcPr child order: tcBorders → shd → tcMar
    _borders(cell, border, border_sz)
    if fill:   _shd(cell, fill)
    _pad(cell)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    run = p.add_run(str(text) if text is not None else "")
    run.bold         = bold
    run.italic       = italic
    run.font.name    = "Arial"
    run.font.size    = Pt(size)
    if color:
        run.font.color.rgb = color


# =============================================================================
#  TABLE BUILDERS
# =============================================================================

def new_table(doc, cols, col_inches):
    t = doc.add_table(rows=1, cols=cols)
    t.style = "Table Grid"
    return t

def set_col_widths(table, col_inches):
    for row in table.rows:
        for j, cell in enumerate(row.cells):
            cell.width = int(col_inches[j] * 1440)

def add_hdr(table, labels, col_inches,
            bg=HEX["dark_blue"], border=HEX["dark_blue"]):
    row = table.rows[0]
    for j, lbl in enumerate(labels):
        wc(row.cells[j], lbl, bold=True, color=RGB["white"],
           size=9, align=WD_ALIGN_PARAGRAPH.CENTER,
           fill=bg, border=border, border_sz="8")
    set_col_widths(table, col_inches)

def add_row(table, vals, col_inches, stripe=False,
            bolds=None, colors=None, fills=None,
            border="AAAAAA"):
    row = table.add_row()
    bg  = HEX["light_gray"] if stripe else HEX["white"]
    for j, val in enumerate(vals):
        bold  = bolds[j]  if bolds  else False
        col   = colors[j] if colors else (RGB["dark_blue"] if bold else None)
        fill  = fills[j]  if fills  else bg
        wc(row.cells[j], val, bold=bold, size=9,
           color=col, fill=fill, border=border)
    set_col_widths(table, col_inches)

def kv_table(doc, pairs, w=(2.5, 6.0)):
    t = new_table(doc, 2, w)
    add_hdr(t, ["Field","Value / Auto-Detected"], w, bg=HEX["mid_blue"])
    for i,(k,v) in enumerate(pairs):
        add_row(t, [k, v or ""], w, stripe=i%2==0,
                bolds=[True,False])

def iso_table(doc, rows,
              w=(2.0, 2.8, 1.2, 1.4, 1.1)):
    t = new_table(doc, 5, w)
    add_hdr(t, ["Parameter / Step","Value / Evidence",
                "ISO Reference","Status","Responsible"], w)
    for i,r in enumerate(rows):
        add_row(t,
                [r.get("step",""), r.get("val",""),
                 r.get("iso",""),  r.get("status","\u2610 Pending  \u2610 Done"),
                 r.get("resp","")],
                w, stripe=i%2==0, bolds=[True,False,False,False,False])


# =============================================================================
#  DOCUMENT FORMATTING HELPERS
# =============================================================================

def add_title(doc, text, size=22, color=RGB["dark_blue"], bold=True):
    p   = doc.add_paragraph()
    run = p.add_run(text)
    run.bold           = bold
    run.font.name      = "Arial"
    run.font.size      = Pt(size)
    run.font.color.rgb = color
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(3)

def add_section(doc, num, title, color=RGB["mid_blue"], size=13):
    p   = doc.add_paragraph()
    run = p.add_run(f"{num}. {title}")
    run.bold           = True
    run.font.name      = "Arial"
    run.font.size      = Pt(size)
    run.font.color.rgb = color
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(3)
    pPr  = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    "6")
    bot.set(qn("w:space"), "4")
    bot.set(qn("w:color"), "2E75B6")
    pBdr.append(bot)
    pPr.insert(0, pBdr)  # pBdr must come before spacing in pPr

def add_note(doc, text):
    p   = doc.add_paragraph()
    run = p.add_run(f"  {text}")
    run.italic         = True
    run.font.name      = "Arial"
    run.font.size      = Pt(8)
    run.font.color.rgb = RGB["mid_blue"]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(4)

def add_part_banner(doc, label, subtitle, bg=HEX["dark_blue"]):
    doc.add_page_break()
    p   = doc.add_paragraph()
    run = p.add_run(f"  {label}")
    run.bold           = True
    run.font.name      = "Arial"
    run.font.size      = Pt(22)
    run.font.color.rgb = RGB["white"]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(2)
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  bg)
    pPr.insert(0, shd)   # shd must come before spacing/jc in pPr
    p2  = doc.add_paragraph()
    r2  = p2.add_run(f"  {subtitle}")
    r2.italic         = True
    r2.font.name      = "Arial"
    r2.font.size      = Pt(10)
    r2.font.color.rgb = RGB["dark_blue"]
    p2.paragraph_format.space_after = Pt(6)

def add_img(doc, path, caption=None, width=5.8):
    try:
        doc.add_picture(str(path), width=Inches(width))
        if caption:
            p   = doc.add_paragraph()
            run = p.add_run(caption)
            run.italic         = True
            run.font.name      = "Arial"
            run.font.size      = Pt(8)
            run.font.color.rgb = RGB["dark_blue"]
            p.alignment        = WD_ALIGN_PARAGRAPH.CENTER
    except Exception as e:
        img_placeholder(doc, f"{caption or path} — {e}")

def img_placeholder(doc, label):
    p   = doc.add_paragraph()
    run = p.add_run(f"  [ IMAGE PLACEHOLDER  —  {label} ]  ")
    run.bold           = True
    run.font.name      = "Arial"
    run.font.size      = Pt(9)
    run.font.color.rgb = RGB["mid_blue"]
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  HEX["light_blue"])
    pPr.insert(0, shd)   # shd must come before spacing in pPr
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)


# =============================================================================
#  AUTO-SCAN FUNCTIONS
# =============================================================================

def find_exp_folder(base, hint=None):
    if hint and Path(hint).exists():
        return Path(hint)
    # newest folder containing results.csv
    candidates = sorted(
        Path(base).rglob("results.csv"),
        key=lambda p: p.stat().st_mtime, reverse=True
    )
    if candidates:
        return candidates[0].parent
    # fallback: folder with best.pt
    for p in Path(base).rglob("best.pt"):
        return p.parent.parent
    raise FileNotFoundError(
        "No YOLO experiment folder detected. Use --exp <path> to specify one."
    )

def find_yaml(exp_folder, name):
    for p in [exp_folder/name,
              exp_folder.parent/name,
              exp_folder.parent.parent/name]:
        if p.exists():
            return p
    return None

def load_yaml(path):
    if not YAML_OK or not path or not Path(path).exists():
        return {}
    with open(path) as f:
        return yaml.safe_load(f) or {}

def resolve_dataset_path(raw, yaml_path=None, data_root=None):
    """
    Resolve a YOLO dataset path to an absolute Path, handling ALL formats:

      Format 1 - Absolute:          train: /data/images/train
      Format 2 - Relative to yaml:  train: images/train  |  train: ../images/train
      Format 3 - YOLOv8 style:      path: /project  +  train: images/train
      Format 4 - List:              train: [/data/a, /data/b]
      Format 5 - Labels dir given:  auto-swaps labels -> images

    Returns first existing resolved Path, or None if not found.
    Prints a diagnostic line so you can see exactly what was tried.
    """
    if not raw:
        return None

    yaml_dir = Path(yaml_path).parent.resolve() if yaml_path else Path.cwd()

    # Handle list — use first element
    if isinstance(raw, list):
        raw = raw[0]
    raw = str(raw).strip()

    candidates = []
    # 1. As-is (catches absolute paths)
    candidates.append(Path(raw))
    # 2. Relative to yaml directory  (most common YOLO layout)
    candidates.append(yaml_dir / raw)
    # 3. YOLOv8 path key root
    if data_root:
        candidates.append(Path(str(data_root)) / raw)
    # 4. Relative to yaml parent-parent (nested project structures)
    candidates.append(yaml_dir.parent / raw)
    # 5. Relative to cwd
    candidates.append(Path.cwd() / raw)

    tried = []
    for c in candidates:
        c = c.resolve()
        tried.append(str(c))
        if c.exists():
            return c
        # auto-swap labels <-> images
        swapped = Path(str(c).replace("/labels/", "/images/")
                              .replace("\\labels\\", "\\images\\"))
        if swapped != c and swapped.exists():
            return swapped

    print(f"  [count_images] Could not resolve path: {raw!r}")
    print(f"    Tried: {tried}")
    return None

def count_images(raw_path, yaml_path=None, data_root=None):
    """
    Count images by resolving a raw data.yaml path value.
    Returns (count:int, resolved_path:str).
    """
    resolved = resolve_dataset_path(raw_path, yaml_path, data_root)
    if resolved is None:
        return 0, str(raw_path or "not found")
    exts = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}
    count = sum(1 for p in resolved.rglob("*") if p.suffix.lower() in exts)
    return count, str(resolved)

def file_md5(path):
    p = Path(path)
    if not p.exists():
        return "N/A"
    h = hashlib.md5()
    with open(p,"rb") as f:
        for chunk in iter(lambda: f.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()

def file_mb(path):
    p = Path(path)
    return f"{p.stat().st_size/1e6:.2f} MB" if p.exists() else "N/A"

def detect_hardware():
    d = {}
    d["python"]    = sys.version.split()[0]
    d["os"]        = platform.platform()
    d["cpu"]       = platform.processor() or platform.machine()
    d["cpu_cores"] = str(os.cpu_count())
    if PSUTIL_OK:
        vm = psutil.virtual_memory()
        d["ram"]  = f"{vm.total/1e9:.1f} GB"
        dk = psutil.disk_usage(os.getcwd())
        d["disk"] = f"{dk.free/1e9:.1f} GB free / {dk.total/1e9:.1f} GB total"
    else:
        d["ram"] = d["disk"] = "install psutil"
    if TORCH_OK:
        d["torch"]     = torch.__version__
        d["cuda"]      = torch.version.cuda or "N/A"
        d["gpu"]       = str(torch.cuda.is_available())
        if torch.cuda.is_available():
            d["gpu_name"]  = torch.cuda.get_device_name(0)
            props = torch.cuda.get_device_properties(0)
            d["gpu_vram"]  = f"{props.total_memory/1e9:.1f} GB"
            d["gpu_count"] = str(torch.cuda.device_count())
        else:
            d["gpu_name"] = d["gpu_vram"] = d["gpu_count"] = "N/A"
    else:
        for k in ("torch","cuda","gpu","gpu_name","gpu_vram","gpu_count"):
            d[k] = "install torch"
    return d

def extract_metrics(csv_path):
    empty = {k:"N/A" for k in (
        "precision","recall","map50","map5095",
        "box_loss_train","obj_loss_train","cls_loss_train",
        "box_loss_val","best_epoch","total_epochs")}
    if not PANDAS_OK or not Path(csv_path).exists():
        return empty
    try:
        df = pd.read_csv(csv_path)
        df.columns = [c.strip() for c in df.columns]
        last = df.iloc[-1]
        def g(key):
            for c in df.columns:
                if key.lower() in c.lower():
                    try:    return round(float(last[c]), 4)
                    except: return str(last[c])
            return "N/A"
        best_ep = "N/A"
        for c in df.columns:
            if "map50" in c.lower() and "95" not in c.lower():
                best_ep = str(int(df[c].idxmax()) + 1)
                break
        return {
            "precision":      g("precision"),
            "recall":         g("recall"),
            "map50":          g("mAP50("),
            "map5095":        g("mAP50-95"),
            "box_loss_train": g("train/box"),
            "obj_loss_train": g("train/obj"),
            "cls_loss_train": g("train/cls"),
            "box_loss_val":   g("val/box"),
            "best_epoch":     best_ep,
            "total_epochs":   str(len(df)),
        }
    except Exception as e:
        print(f"  Warning: metrics parse error — {e}")
        return empty

def get_git_info(folder):
    info = {"available": False}
    if not GIT_OK:
        info["note"] = "gitpython not installed. Run: pip install gitpython"
        return info
    try:
        repo = git.Repo(folder, search_parent_directories=True)
        info["available"]   = True
        info["branch"]      = repo.active_branch.name
        info["last_commit"] = repo.head.commit.hexsha[:10]
        info["commit_msg"]  = repo.head.commit.message.strip()[:120]
        info["author"]      = str(repo.head.commit.author)
        info["date"]        = datetime.fromtimestamp(
                                  repo.head.commit.committed_date
                              ).strftime("%Y-%m-%d %H:%M")
        info["log"] = [
            {"hash":   c.hexsha[:8],
             "msg":    c.message.strip()[:80],
             "author": str(c.author).split("<")[0].strip(),
             "date":   datetime.fromtimestamp(c.committed_date).strftime("%Y-%m-%d")}
            for c in list(repo.iter_commits())[:10]
        ]
        try:
            diffs = repo.head.commit.diff("HEAD~1")
            info["changed_files"] = [d.a_path for d in diffs]
        except Exception:
            info["changed_files"] = []
    except Exception as e:
        info["note"] = f"Not a git repo or error: {e}"
    return info

def load_test_cases(csv_path):
    if not PANDAS_OK or not csv_path or not Path(csv_path).exists():
        return []
    try:
        df = pd.read_csv(csv_path)
        return df.to_dict("records")
    except Exception as e:
        print(f"  Warning: test CSV read error — {e}")
        return []

def find_images(exp_folder):
    imgs = {}
    for fname, key in [
        ("results.png",          "results"),
        ("confusion_matrix.png", "confusion_matrix"),
        ("PR_curve.png",         "PR_curve"),
        ("F1_curve.png",         "F1_curve"),
        ("P_curve.png",          "P_curve"),
        ("R_curve.png",          "R_curve"),
        ("labels.jpg",           "labels"),
        ("confusion_matrix_normalized.png", "confusion_matrix_norm"),
    ]:
        p = exp_folder / fname
        if p.exists():
            imgs[key] = p
    preds = sorted(exp_folder.glob("val_batch*_pred*"))[:3]
    if preds:
        imgs["predictions"] = preds
    label_imgs = sorted(exp_folder.glob("val_batch*_labels*"))[:2]
    if label_imgs:
        imgs["label_samples"] = label_imgs
    return imgs


# =============================================================================
#  REPORT GENERATION
# =============================================================================


# =============================================================================
#  POST-SAVE PATCH: fix python-docx settings.xml zoom attribute
# =============================================================================

def _patch_settings_zoom(docx_path):
    """Remove malformed w:zoom element that python-docx writes without w:percent."""
    import zipfile, re
    p = Path(docx_path)
    files = {}
    with zipfile.ZipFile(p, 'r') as z:
        for name in z.namelist():
            files[name] = z.read(name)
    if 'word/settings.xml' in files:
        s = files['word/settings.xml'].decode('utf-8')
        s = re.sub(r'<w:zoom[^/]*/>', '', s)
        s = re.sub(r'<w:zoom[^>]*></w:zoom>', '', s)
        files['word/settings.xml'] = s.encode('utf-8')
    with zipfile.ZipFile(p, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)


def generate_report(exp_folder, version="v1.0", test_csv=None, notes=None):

    exp_folder = Path(exp_folder)
    TODAY      = datetime.today().strftime("%Y-%m-%d")
    TIMESTAMP  = datetime.today().strftime("%Y%m%d_%H%M%S")
    DOC_ID     = "AI-CV-EXP-002"
    OUT_DIR    = Path("audit_reports")
    OUT_DIR.mkdir(exist_ok=True)

    print(f"\n{'='*60}")
    print(f"  CV Audit Report Generator")
    print(f"  Experiment : {exp_folder}")
    print(f"  Version    : {version}")
    print(f"{'='*60}")

    # -- Scan ------------------------------------------------------------------
    print("\n[ 1/8 ] Scanning experiment folder …")
    data_yaml   = find_yaml(exp_folder, "data.yaml")
    hyp_yaml    = find_yaml(exp_folder, "hyp.yaml") or \
                  find_yaml(exp_folder, "hyp.scratch-low.yaml") or \
                  find_yaml(exp_folder, "hyp.scratch.yaml")
    opt_yaml    = find_yaml(exp_folder, "opt.yaml")
    results_csv = exp_folder / "results.csv"
    best_pt     = exp_folder / "weights" / "best.pt"
    last_pt     = exp_folder / "weights" / "last.pt"

    print("[ 2/8 ] Loading YAML configs …")
    data    = load_yaml(data_yaml)
    hyp     = load_yaml(hyp_yaml)
    opt     = load_yaml(opt_yaml)
    merged  = {**hyp, **opt}   # combined hyperparameter lookup

    print("[ 3/8 ] Extracting metrics …")
    metrics = extract_metrics(results_csv)

    print("[ 4/8 ] Detecting hardware …")
    hw = detect_hardware()

    print("[ 5/8 ] Reading git history …")
    git_info = get_git_info(exp_folder)

    print("[ 6/8 ] Loading test cases …")
    test_cases = load_test_cases(test_csv)

    print("[ 7/8 ] Collecting images …")
    imgs       = find_images(exp_folder)
        # --- CLASS NAMES HANDLING (supports list or dict, multiple classes) ---
    raw_names = data.get("names", [])
    if isinstance(raw_names, dict):       # YOLOv5/YOLOv8 dict format: {0:'classA',1:'classB'}
        classes = [str(v) for k,v in sorted(raw_names.items(), key=lambda x: int(x[0]))]
    elif isinstance(raw_names, list):     # standard list format: ['classA','classB']
        classes = [str(c) for c in raw_names]
    else:
        classes = []
    # Resolve paths: pass yaml location + optional YOLOv8 'path' root key
    _data_root = data.get("path", None)   # YOLOv8 style root key
    train_cnt, train_resolved = count_images(
        data.get("train",""), yaml_path=data_yaml, data_root=_data_root)
    val_cnt,   val_resolved   = count_images(
        data.get("val",""),   yaml_path=data_yaml, data_root=_data_root)
    test_cnt,  test_resolved  = count_images(
        data.get("test",""),  yaml_path=data_yaml, data_root=_data_root)
    print(f"  Train images : {train_cnt}  ({train_resolved})")
    print(f"  Val images   : {val_cnt}  ({val_resolved})")
    if test_cnt:
        print(f"  Test images  : {test_cnt}  ({test_resolved})")

    # -- Build document --------------------------------------------------------
    print("[ 8/8 ] Building report …")
    doc = Document()
    for sec in doc.sections:
        sec.top_margin    = Inches(0.75)
        sec.bottom_margin = Inches(0.75)
        sec.left_margin   = Inches(0.75)
        sec.right_margin  = Inches(0.75)

    # =========================================================================
    # COVER
    # =========================================================================
    add_title(doc, "EXPERIMENT AUDIT REPORT", size=22)
    add_title(doc, "Computer Vision Model  —  YOLO Training Documentation",
              size=12, color=RGB["mid_blue"], bold=False)
    doc.add_paragraph()

    kv_table(doc, [
        ("Document ID",       DOC_ID),
        ("Report Version",    version),
        ("Generated Date",    TODAY),
        ("Classification",    "Confidential"),
        ("Experiment Folder", str(exp_folder)),
        ("Git Branch",        git_info.get("branch","N/A")),
        ("Last Commit",       git_info.get("last_commit","N/A")),
        ("Prepared By",       ""),
        ("Reviewed By",       ""),
        ("Compliance",        "ISO 9001:2015  |  ISO/IEC 27001:2022  |  ISO/IEC 25010:2023"),
    ])

    doc.add_paragraph()
    add_section(doc, 1, "Document Revision History")
    t = new_table(doc, 4, (1.0, 1.1, 4.6, 1.8))
    add_hdr(t, ["Version","Date","Description","Approved By"], (1.0,1.1,4.6,1.8))
    add_row(t, [version, TODAY, "Initial auto-generated report", ""],
            (1.0,1.1,4.6,1.8), stripe=True, bolds=[True,False,False,False])
    for i in range(2):
        add_row(t, ["","","",""], (1.0,1.1,4.6,1.8), stripe=i%2==0)

    # =========================================================================
    # PART 1
    # =========================================================================
    add_part_banner(doc,
        "PART 1  —  INITIAL PHASE",
        "Project Setup  ·  Dataset  ·  Hardware  ·  Hyperparameters",
        HEX["dark_blue"])

    # -- 2. Document Control --------------------------------------------------
    add_section(doc, 2, "Document Control")
    kv_table(doc, [
        ("Script",              "cv_audit_pipeline.py"),
        ("Script Version",      "1.0"),
        ("Report Version",      version),
        ("Experiment Folder",   str(exp_folder)),
        ("data.yaml",           str(data_yaml  or "not found")),
        ("hyp.yaml",            str(hyp_yaml   or "not found")),
        ("opt.yaml",            str(opt_yaml   or "not found")),
        ("results.csv",         str(results_csv) if results_csv.exists() else "not found"),
        ("Run Timestamp",       TIMESTAMP),
        ("Operator / Engineer", ""),
        ("Notes",               notes or ""),
    ])

    # -- 3. Dataset Information -----------------------------------------------
    doc.add_paragraph()
    add_section(doc, 3, "Dataset Information")
    add_note(doc, "Auto-loaded from data.yaml. Image counts via recursive file scan.")
    iso_table(doc, [
        {"step":"data.yaml Path",          "val": str(data_yaml or "not found"),           "iso":"ISO 9001 §7.5.1"},
        {"step":"Train Dataset Path (yaml)",  "val": data.get("train",""),                   "iso":"ISO 9001 §8.4"},
        {"step":"Train Dataset Path (resolved)","val": train_resolved,                     "iso":"ISO 9001 §8.4"},
        {"step":"Validation Dataset Path (yaml)","val": data.get("val",""),                "iso":"ISO 9001 §8.4"},
        {"step":"Val Dataset Path (resolved)", "val": val_resolved,                        "iso":"ISO 9001 §8.4"},
        {"step":"Test Dataset Path",          "val": data.get("test","not defined"),        "iso":"ISO 9001 §8.4"},
        {"step":"Train Image Count",          "val": str(train_cnt),                       "iso":"ISO 9001 §8.2.3"},
        {"step":"Validation Image Count",     "val": str(val_cnt),                         "iso":"ISO 9001 §8.2.3"},
        {"step":"Test Image Count",           "val": str(test_cnt) if test_cnt else "N/A", "iso":"ISO 9001 §8.2.3"},
        {"step":"Number of Classes (nc)",  "val": str(data.get("nc", len(classes))),       "iso":"ISO 25010 §4.1"},
        {"step":"Class Names", "val": ", ".join(str(c) for c in classes), "iso":"ISO 25010 §4.1"},
        {"step":"Annotation Format",       "val": "YOLO txt (one file per image)",         "iso":"ISO 27001 §8.1"},
        {"step":"Train / Val / Test Split","val": "",                                      "iso":"ISO 9001 §8.4"},
        {"step":"Data Leakage Prevention", "val": "\u2610 Verified — no overlap",          "iso":"ISO 27001 §8.2"},
        {"step":"Duplicate Image Check",   "val": "",                                      "iso":"ISO 25010 §4.2.3"},
        {"step":"Corrupted Image Removal", "val": "",                                      "iso":"ISO 25010 §4.2.1"},
        {"step":"Dataset Version / Tag",   "val": "",                                      "iso":"ISO 9001 §7.5.3"},
        {"step":"Dataset Source / Origin", "val": "",                                      "iso":"ISO 27001 §5.9"},
    ])

    # -- 4. Hardware & Software -----------------------------------------------
    doc.add_paragraph()
    add_section(doc, 4, "Hardware & Software Environment")
    add_note(doc, "Auto-detected via torch, psutil, platform.")
    kv_table(doc, [
        ("Python Version",         hw["python"]),
        ("Operating System",       hw["os"]),
        ("CPU",                    hw["cpu"]),
        ("CPU Core Count",         hw["cpu_cores"]),
        ("RAM",                    hw["ram"]),
        ("Disk Space",             hw["disk"]),
        ("PyTorch Version",        hw["torch"]),
        ("CUDA Version",           hw["cuda"]),
        ("GPU Available",          hw["gpu"]),
        ("GPU Name",               hw["gpu_name"]),
        ("GPU VRAM",               hw["gpu_vram"]),
        ("GPU Count",              hw["gpu_count"]),
        ("Training Environment",   "Colab / EC2 / SageMaker / Local — specify"),
        ("YOLO Version",           str(opt.get("yolo_version","")) or ""),
        ("Mixed Precision (AMP)",  str(opt.get("amp","")) or ""),
    ])

    # -- 5. Training Hyperparameters ------------------------------------------
    doc.add_paragraph()
    add_section(doc, 5, "Training Hyperparameters")
    add_note(doc, "Auto-loaded from hyp.yaml and opt.yaml. Empty cells = not found in YAML.")

    HPARAMS = [
        # (display name, yaml key(s), default)
        ("epochs",             ["epochs"],             "100–300"),
        ("imgsz",              ["imgsz","img_size"],   "640"),
        ("batch",              ["batch_size","batch"],  "16 / -1"),
        ("lr0",                ["lr0"],                "0.01"),
        ("lrf",                ["lrf"],                "0.01"),
        ("momentum",           ["momentum"],           "0.937"),
        ("weight_decay",       ["weight_decay"],       "0.0005"),
        ("warmup_epochs",      ["warmup_epochs"],      "3.0"),
        ("warmup_momentum",    ["warmup_momentum"],    "0.8"),
        ("warmup_bias_lr",     ["warmup_bias_lr"],     "0.1"),
        ("box (loss gain)",    ["box"],                "0.05"),
        ("cls (loss gain)",    ["cls"],                "0.5"),
        ("obj (loss gain)",    ["obj"],                "1.0"),
        ("iou_t",              ["iou_t"],              "0.20"),
        ("anchor_t",           ["anchor_t"],           "4.0"),
        ("fl_gamma",           ["fl_gamma"],           "0.0"),
        ("hsv_h",              ["hsv_h"],              "0.015"),
        ("hsv_s",              ["hsv_s"],              "0.7"),
        ("hsv_v",              ["hsv_v"],              "0.4"),
        ("degrees",            ["degrees"],            "0.0"),
        ("translate",          ["translate"],          "0.1"),
        ("scale",              ["scale"],              "0.5"),
        ("shear",              ["shear"],              "0.0"),
        ("flipud",             ["flipud"],             "0.0"),
        ("fliplr",             ["fliplr"],             "0.5"),
        ("mosaic",             ["mosaic"],             "1.0"),
        ("mixup",              ["mixup"],              "0.0"),
        ("copy_paste",         ["copy_paste"],         "0.0"),
        ("optimizer",          ["optimizer"],          "SGD / Adam"),
        ("patience",           ["patience"],           "50"),
        ("cos_lr",             ["cos_lr"],             "False"),
        ("label_smoothing",    ["label_smoothing"],    "0.0"),
        ("device",             ["device"],             "0 / cpu"),
        ("workers",            ["workers"],            "8"),
        ("dropout",            ["dropout"],            "0.0"),
    ]

    w5 = (2.1, 1.7, 1.7, 1.2, 1.8)
    t  = new_table(doc, 5, w5)
    add_hdr(t, ["Hyperparameter","Value Used","Default","Source","Notes / Justification"], w5)
    for i, (display, keys, default) in enumerate(HPARAMS):
        val    = ""
        source = ""
        for k in keys:
            if k in hyp:
                val    = str(hyp[k])
                source = "hyp.yaml"
                break
            elif k in opt:
                val    = str(opt[k])
                source = "opt.yaml"
                break
        add_row(t, [display, val, default, source, ""],
                w5, stripe=i%2==0, bolds=[True,False,False,False,False])

    # =========================================================================
    # PART 2
    # =========================================================================
    add_part_banner(doc,
        "PART 2  —  EXECUTION PHASE",
        "Metrics  ·  Artifacts  ·  Visualizations  ·  Tests  ·  Git  ·  Deployment",
        HEX["dark_navy"])

    # -- 6. Validation Metrics ------------------------------------------------
    add_section(doc, 6, "Validation Metrics & Accuracy Summary",
                color=RGB["dark_green"])
    add_note(doc, f"Auto-extracted from results.csv. Best epoch: {metrics['best_epoch']} / Total: {metrics['total_epochs']}.")

    def pf(val, thresh):
        try:
            return "PASS  \u2713" if float(val) >= thresh else "FAIL  \u2717"
        except:
            return "\u2014"

    MROWS = [
        ("Precision (B)",        metrics["precision"],       ">=0.80", 0.80, "ISO 25010 §4.2.1"),
        ("Recall (B)",           metrics["recall"],          ">=0.75", 0.75, "ISO 25010 §4.2.2"),
        ("mAP@50",               metrics["map50"],           ">=0.75", 0.75, "ISO 25010 §4.2.3"),
        ("mAP@50-95",            metrics["map5095"],         ">=0.50", 0.50, "ISO 25010 §4.2.3"),
        ("Train Box Loss",       metrics["box_loss_train"],  "Converge","",  "ISO 9001 §8.5.1"),
        ("Train Obj Loss",       metrics["obj_loss_train"],  "Converge","",  "ISO 9001 §8.5.1"),
        ("Train Cls Loss",       metrics["cls_loss_train"],  "Converge","",  "ISO 9001 §8.5.1"),
        ("Val Box Loss",         metrics["box_loss_val"],    "Converge","",  "ISO 9001 §8.6"),
        ("Best Epoch",           metrics["best_epoch"],      "—",       "",  "ISO 9001 §9.1"),
        ("Total Epochs",         metrics["total_epochs"],    "—",       "",  "ISO 9001 §9.1"),
        ("Inference Time (ms)",  "",                         "<=50 ms","",   "ISO 25010 §8.1"),
        ("Model Size (best.pt)", file_mb(best_pt),           "Document","",  "ISO 27001 §8.1"),
    ]

    wm = (2.1, 1.5, 1.3, 1.3, 2.3)
    tm = new_table(doc, 5, wm)
    add_hdr(tm, ["Metric","Value","Threshold","Pass / Fail","ISO Reference"],
            wm, bg=HEX["dark_green"], border=HEX["dark_green"])
    for i, (m, val, thresh, tnum, iso) in enumerate(MROWS):
        res    = pf(val, tnum) if tnum != "" else "—"
        bg     = HEX["light_green"] if i%2==0 else HEX["white"]
        pf_col = RGB["dark_green"] if "PASS" in str(res) else (
                 RGB["red"]        if "FAIL" in str(res) else None)
        row    = tm.add_row()
        wc(row.cells[0], m,     bold=True,  size=9, fill=bg, color=RGB["dark_green"], border=HEX["dark_green"])
        wc(row.cells[1], val,   size=9,     fill=bg, color=RGB["mid_blue"], border=HEX["dark_green"])
        wc(row.cells[2], thresh,size=9,     fill=bg, border=HEX["dark_green"])
        wc(row.cells[3], res,   bold=True,  size=9, fill=bg, color=pf_col, border=HEX["dark_green"])
        wc(row.cells[4], iso,   size=8,     fill=bg, color=RGB["dark_blue"], border=HEX["dark_green"])
        set_col_widths(tm, wm)

    # -- 7. Artifacts & Model File Paths --------------------------------------
    doc.add_paragraph()
    add_section(doc, 7, "Training Artifacts & Model File Paths")
    add_note(doc, "File sizes and MD5 hashes auto-computed. Full paths shown for direct access.")

    ARTIFACTS = [
        ("weights/best.pt",              best_pt),
        ("weights/last.pt",              last_pt),
        ("results.csv",                  exp_folder/"results.csv"),
        ("hyp.yaml",                     hyp_yaml  or exp_folder/"hyp.yaml"),
        ("opt.yaml",                     opt_yaml  or exp_folder/"opt.yaml"),
        ("data.yaml",                    data_yaml or exp_folder/"data.yaml"),
        ("results.png",                  exp_folder/"results.png"),
        ("confusion_matrix.png",         exp_folder/"confusion_matrix.png"),
        ("PR_curve.png",                 exp_folder/"PR_curve.png"),
        ("F1_curve.png",                 exp_folder/"F1_curve.png"),
        ("P_curve.png",                  exp_folder/"P_curve.png"),
        ("R_curve.png",                  exp_folder/"R_curve.png"),
        ("labels.jpg",                   exp_folder/"labels.jpg"),
        ("train_batch0.jpg",             exp_folder/"train_batch0.jpg"),
        ("val_batch0_pred.jpg",          exp_folder/"val_batch0_pred.jpg"),
    ]

    wa = (1.8, 2.9, 0.9, 0.9, 2.0)
    ta = new_table(doc, 5, wa)
    add_hdr(ta, ["Artifact","Full Path","Size","Exists","MD5 Hash"], wa)
    for i, (name, path) in enumerate(ARTIFACTS):
        path = Path(path) if path else Path("")
        ex   = "Yes \u2713" if path.exists() else "No \u2717"
        sz   = file_mb(path)   if path.exists() else "—"
        md5  = file_md5(path)  if path.exists() else "—"
        bg   = HEX["light_gray"] if i%2==0 else HEX["white"]
        ex_c = RGB["dark_green"] if "Yes" in ex else RGB["red"]
        row  = ta.add_row()
        wc(row.cells[0], name,         bold=True, size=8,  fill=bg)
        wc(row.cells[1], str(path),    size=7,    fill=bg, color=RGB["mid_blue"])
        wc(row.cells[2], sz,           size=8,    fill=bg)
        wc(row.cells[3], ex, bold=True,size=8,    fill=bg, color=ex_c)
        wc(row.cells[4], (md5[:16]+"…") if len(md5)>16 else md5,
                           size=7,    fill=bg, color=RGB["dark_blue"])
        set_col_widths(ta, wa)

    # -- 8. Visualizations ----------------------------------------------------
    doc.add_paragraph()
    add_section(doc, 8, "Visualizations & Training Graphs")
    add_note(doc, "Images auto-inserted from experiment folder. Blue placeholders = file not found.")

    VIZ = [
        ("results",               "Training Curves  —  Loss & Metrics over Epochs"),
        ("confusion_matrix",      "Confusion Matrix"),
        ("confusion_matrix_norm", "Confusion Matrix (Normalized)"),
        ("PR_curve",              "Precision-Recall Curve"),
        ("F1_curve",              "F1 Confidence Curve"),
        ("P_curve",               "Precision Confidence Curve"),
        ("R_curve",               "Recall Confidence Curve"),
        ("labels",                "Class Label Distribution"),
    ]
    for key, caption in VIZ:
        if key in imgs:
            add_img(doc, imgs[key], caption=caption)
        else:
            img_placeholder(doc, caption)
        doc.add_paragraph()

    add_section(doc, "8b", "Sample Prediction Outputs & Ground Truth")
    if "predictions" in imgs:
        for p in imgs["predictions"]:
            add_img(doc, p, caption=f"Prediction Output: {p.name}")
            doc.add_paragraph()
    else:
        img_placeholder(doc, "val_batch0_pred.jpg  —  run validation to generate")
        img_placeholder(doc, "val_batch1_pred.jpg")

    if "label_samples" in imgs:
        for p in imgs["label_samples"]:
            add_img(doc, p, caption=f"Ground Truth Labels: {p.name}")
            doc.add_paragraph()

    # -- 9. Test Cases --------------------------------------------------------
    doc.add_paragraph()
    add_section(doc, 9, "Test Cases")

    TCOLS   = ["test_id","description","input","expected","actual","pass_fail","notes"]
    TCOLS_W = (0.6, 1.5, 1.5, 1.3, 1.3, 0.9, 1.4)

    if test_cases:
        add_note(doc, f"Loaded {len(test_cases)} test cases from CSV.")
        cols = list(test_cases[0].keys())
        cw   = [8.5/len(cols)] * len(cols)
        tt   = new_table(doc, len(cols), cw)
        add_hdr(tt, cols, cw)
        for i, rd in enumerate(test_cases):
            vals  = [str(rd.get(c,"")) for c in cols]
            fills = [None] * len(cols)
            for ci, col in enumerate(cols):
                v = str(rd.get(col,"")).lower()
                if "pass" in v and ("pass_fail" in col.lower() or "status" in col.lower()):
                    fills[ci] = HEX["light_green"]
                elif "fail" in v and ("pass_fail" in col.lower() or "status" in col.lower()):
                    fills[ci] = "FFD7D7"
            add_row(tt, vals, cw, stripe=i%2==0, fills=fills)
    else:
        add_note(doc, "No test CSV found. Use --testcsv tests.csv   |   Expected columns: test_id, description, input, expected, actual, pass_fail, notes")
        tt = new_table(doc, len(TCOLS), TCOLS_W)
        add_hdr(tt, ["Test ID","Description","Input / Image","Expected",
                     "Actual","Pass / Fail","Notes"], TCOLS_W)
        for i in range(6):
            add_row(tt, [""]*len(TCOLS), TCOLS_W, stripe=i%2==0)

    # -- 10. Git Version History ----------------------------------------------
    doc.add_paragraph()
    add_section(doc, 10, "Git Version History & Code Changes")

    if git_info.get("available"):
        add_note(doc, f"Branch: {git_info['branch']}   Last commit: {git_info['last_commit']}   {git_info['date']}")
        kv_table(doc, [
            ("Branch",         git_info["branch"]),
            ("Last Commit",    git_info["last_commit"]),
            ("Commit Message", git_info["commit_msg"]),
            ("Author",         git_info["author"]),
            ("Commit Date",    git_info["date"]),
        ])
        doc.add_paragraph()
        add_note(doc, "Recent commit log (up to 10):")
        wg = (0.9, 1.3, 5.4, 0.9)
        tg = new_table(doc, 4, wg)
        add_hdr(tg, ["Hash","Date","Commit Message","Author"], wg)
        for i, c in enumerate(git_info.get("log",[])):
            add_row(tg, [c["hash"], c["date"], c["msg"], c["author"]],
                    wg, stripe=i%2==0, bolds=[True,False,False,False])

        if git_info.get("changed_files"):
            doc.add_paragraph()
            add_note(doc, "Files changed in last commit:")
            wf = (4.5, 2.5, 1.5)
            tf = new_table(doc, 3, wf)
            add_hdr(tf, ["File Path","Change Type","ISO Reference"], wf)
            for i, fp in enumerate(git_info["changed_files"]):
                add_row(tf, [fp, "Modified", "ISO 27001 §8.1"],
                        wf, stripe=i%2==0)
    else:
        add_note(doc, git_info.get("note","Git info not available."))
        iso_table(doc, [
            {"step":"Git Repository URL",    "val":"", "iso":"ISO 27001 §8.1"},
            {"step":"Branch Name",           "val":"", "iso":"ISO 9001 §7.5.3"},
            {"step":"Current Commit Hash",   "val":"", "iso":"ISO 9001 §7.5.3"},
            {"step":"Last Commit Message",   "val":"", "iso":"ISO 27001 §8.1"},
            {"step":"Author / Engineer",     "val":"", "iso":"ISO 9001 §5.1"},
            {"step":"Files Changed (count)", "val":"", "iso":"ISO 27001 §8.1"},
            {"step":"Code Review Done",      "val":"\u2610 Yes  \u2610 No", "iso":"ISO 9001 §8.5.1"},
            {"step":"Release Tag / Version", "val":version, "iso":"ISO 9001 §7.5.3"},
        ])

    # -- 11. Model Quality Assessment (ISO 25010) -----------------------------
    doc.add_paragraph()
    add_section(doc, 11, "Model Quality Assessment  —  ISO/IEC 25010")
    iso_table(doc, [
        {"step":"Functional Suitability", "val": f"mAP@50 = {metrics['map50']}",                  "iso":"ISO 25010 §4.2.1"},
        {"step":"Performance Efficiency", "val": "Inference latency — fill after benchmark (ms)",  "iso":"ISO 25010 §8.1"},
        {"step":"Reliability",            "val": f"Precision={metrics['precision']}  Recall={metrics['recall']}", "iso":"ISO 25010 §4.2.4"},
        {"step":"Security",               "val": "Model MD5: "+file_md5(best_pt)[:16]+"…",         "iso":"ISO 25010 §4.2.6"},
        {"step":"Maintainability",        "val": "Git: "+("Yes" if git_info.get("available") else "Not detected"), "iso":"ISO 25010 §4.2.7"},
        {"step":"Portability",            "val": "Export: ONNX / TensorRT / TFLite",               "iso":"ISO 25010 §4.2.8"},
        {"step":"Usability",              "val": "API / endpoint tested end-to-end",               "iso":"ISO 25010 §4.2.3"},
        {"step":"Compatibility",          "val": "Tested on target deployment hardware",           "iso":"ISO 25010 §4.2.2"},
    ])

    # -- 12. Deployment Readiness ---------------------------------------------
    doc.add_paragraph()
    add_section(doc, 12, "Deployment Readiness")
    iso_table(doc, [
        {"step":"best.pt validated on held-out test set",    "val":"", "iso":"ISO 9001 §8.6"},
        {"step":"Model exported (ONNX / TRT / TFLite)",      "val":"", "iso":"ISO 25010 §4.2.8"},
        {"step":"Inference speed benchmarked (ms / image)",  "val":"", "iso":"ISO 25010 §8.1"},
        {"step":"Target deployment environment defined",     "val":"", "iso":"ISO 9001 §8.5.1"},
        {"step":"Monitoring / drift detection plan",         "val":"", "iso":"ISO 9001 §9.1"},
        {"step":"Rollback strategy documented",              "val":"", "iso":"ISO 9001 §8.7"},
        {"step":"Model card / spec documented",              "val":"", "iso":"ISO 27001 §7.5"},
        {"step":"Stakeholder sign-off obtained",             "val":"", "iso":"ISO 9001 §8.2.3"},
    ])

    # -- 13. Sign-Off ---------------------------------------------------------
    doc.add_paragraph()
    add_section(doc, 13, "Sign-Off & Authorization")
    ws = (2.0, 2.1, 2.0, 2.4)
    ts = new_table(doc, 4, ws)
    add_hdr(ts, ["Role","Name","Signature","Date"], ws)
    for i, role in enumerate(["ML Engineer","QA / Validation Lead",
                               "Data Scientist","Approved By"]):
        add_row(ts, [role,"","",""], ws, stripe=i%2==0,
                bolds=[True,False,False,False])

    # Footer
    doc.add_paragraph()
    p   = doc.add_paragraph()
    run = p.add_run(
        f"{DOC_ID}  |  {version}  |  {TODAY}  |  "
        "ISO 9001:2015  ·  ISO/IEC 27001:2022  ·  ISO/IEC 25010:2023"
    )
    run.italic         = True
    run.font.name      = "Arial"
    run.font.size      = Pt(7)
    run.font.color.rgb = RGB["dark_blue"]
    p.alignment        = WD_ALIGN_PARAGRAPH.CENTER

    # -- Save -----------------------------------------------------------------
    out_name = f"CV_Audit_Report_{version}_{TIMESTAMP}.docx"
    out_path = OUT_DIR / out_name
    doc.save(out_path)
    _patch_settings_zoom(out_path)

    print(f"\n{'='*60}")
    print(f"  Report saved  ->  {out_path}")
    print(f"{'='*60}\n")
    return out_path


# =============================================================================
#  CLI
# =============================================================================

def main():
    ap = argparse.ArgumentParser(
        description="Auto-scan YOLO experiment folder and generate ISO audit report."
    )
    ap.add_argument("--exp",     default=None,
        help="YOLO experiment folder path  (default: auto-detect)")
    ap.add_argument("--version", default="v1.0",
        help="Model / report version tag  (default: v1.0)")
    ap.add_argument("--testcsv", default=None,
        help="Test cases CSV: test_id,description,input,expected,actual,pass_fail,notes")
    ap.add_argument("--notes",   default=None,
        help="Free-text notes for Document Control section")
    args = ap.parse_args()

    if args.exp:
        exp = Path(args.exp)
        if not exp.exists():
            print(f"ERROR: Folder not found — {args.exp}")
            sys.exit(1)
    else:
        try:
            exp = find_exp_folder(os.getcwd())
            print(f"  Auto-detected: {exp}")
        except FileNotFoundError as e:
            print(f"ERROR: {e}")
            sys.exit(1)

    generate_report(
        exp_folder = exp,
        version    = args.version,
        test_csv   = args.testcsv,
        notes      = args.notes,
    )

if __name__ == "__main__":
    main()