import time
import os
import re
import shutil
import logging
import warnings
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from traceback import format_exc
from pdfminer.high_level import extract_text as pdfminer_extract_text
import spacy
import spacy_transformers
import torch

warnings.filterwarnings("ignore")
logging.getLogger("pdfminer").setLevel(logging.ERROR)

# === Logging Setup ===
LOG_FILE = 'cv_parser.log'
logging.basicConfig(
    filename=LOG_FILE,
    level=logging.INFO,
    format='[%(asctime)s] %(levelname)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)

INPUT_FOLDER = r'D:\CV_PARSER\Input'
OUTPUT_FOLDER = r'D:\CV_PARSER\Output'
FAILED_FOLDER = os.path.join(OUTPUT_FOLDER, "Failed")
CONFIG_PATH = r'D:\DONOTDELETE\Post_processing.txt'
MODEL_PATH_FILE = r'D:\DONOTDELETE\CV_Parser_ModelPath.txt'
SUPPORTED_EXTS = {'.pdf', '.doc', '.docx'}
POLL_INTERVAL = 5  # seconds

os.makedirs(FAILED_FOLDER, exist_ok=True)

def extract_text_from_pdf(path):
    return pdfminer_extract_text(path)

def extract_text_from_docx(path):
    from docx import Document
    doc = Document(path)
    full_text = []

    for para in doc.paragraphs:
        if para.text.strip():
            full_text.append(para.text.strip())

    for table in doc.tables:
        for row in table.rows:
            row_text = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if row_text:
                full_text.append(' | '.join(row_text))

    return '\n'.join(full_text)

def extract_text_from_doc(path):
    import win32com.client
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = False
    try:
        doc = word.Documents.Open(path)
        doc.Activate()
        text = doc.Content.Text
    except Exception as e:
        logging.error(f"Failed to extract .doc file: {path} | Error: {e}")
        text = ""
    finally:
        try:
            doc.Close(False)
        except:
            pass
        word.Quit()
    return text

def extract_text_from_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == '.docx':
        return extract_text_from_docx(path)
    elif ext == '.doc':
        return extract_text_from_doc(path)
    elif ext == '.pdf':
        return extract_text_from_pdf(path)
    else:
        raise ValueError("Unsupported file format: " + ext)

def flatten_resume(text):
    return re.sub(r'\s+', ' ', text.replace('\n', ' ')).strip()

def refine_skills(skill_list):
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as config_file:
            caps_path = config_file.readline().strip()
    except FileNotFoundError:
        caps_path = None

    common_caps = set()
    if caps_path:
        try:
            with open(caps_path, "r", encoding="utf-8") as f:
                common_caps = set(line.strip().lower() for line in f if line.strip())
        except FileNotFoundError:
            pass

    cleaned = set()
    for skill in skill_list:
        skill_norm = skill.strip().lower()
        cleaned.add(skill_norm.upper() if skill_norm in common_caps else skill.strip())
    return sorted(cleaned)

def load_spacy_model():
    with open(MODEL_PATH_FILE, "r", encoding="utf-8") as f:
        model_path = f.read().strip()
    if torch.cuda.is_available():
        logging.info(f"Running on GPU: {torch.cuda.get_device_name(0)}")
    else:
        logging.warning("CUDA not available. Using CPU.")
    return spacy.load(model_path)

def process_file(file_path, nlp):
    filename = os.path.basename(file_path)
    filename_base, ext = os.path.splitext(filename)
    lock_file = file_path + ".lock"

    output_txt = os.path.join(OUTPUT_FOLDER, f"{filename_base}.txt")
    if os.path.exists(output_txt) or os.path.exists(lock_file):
        logging.info(f"Skipping file (already processed or locked): {file_path}")
        return

    open(lock_file, 'w').close()
    try:
        logging.info(f"Processing file: {file_path}")
        raw_text = extract_text_from_file(file_path)
        new_text = flatten_resume(raw_text)
        doc = nlp(new_text)

        high_conf_labels = {
            "Name", "Designation", "Email", "Contact", "DOB", "Address", "Pincode",
            "University", "10th", "12th", "Mstatus", "College", "School", "Gender",
            "ExpD", "EmplP", "H-Degree", "M-Degree", "B-Degree", "D-Degree",
            "CGPA", "Nationality", "Religion"
        }
        multi_value_labels = {"Tskills", "nTskills", "Language"}

        final_output = {}
        multi_values = defaultdict(dict)

        span_group = doc.spans.get("sc", [])
        scores = span_group.attrs.get("scores", [])

        for span, score in zip(span_group, scores):
            label = span.label_
            text = span.text.strip()
            norm_text = text.lower().replace(" ", "").replace("-", "").replace("_", "")
            if label in high_conf_labels:
                if label not in final_output or final_output[label][1] < score:
                    final_output[label] = (text, score)
            elif label in multi_value_labels:
                if norm_text not in multi_values[label] or score > multi_values[label][norm_text][1]:
                    multi_values[label][norm_text] = (text, score)

        ner_degrees = {}
        for ent in doc.ents:
            label = ent.label_
            text = ent.text.strip()
            norm_text = text.lower().replace(" ", "").replace("-", "").replace("_", "")
            if label in high_conf_labels and label not in final_output:
                final_output[label] = (text, 1.0)
            elif label in multi_value_labels and norm_text not in multi_values[label]:
                multi_values[label][norm_text] = (text, 1.0)
            if label in {"H-Degree", "M-Degree", "B-Degree", "D-Degree"} and label not in ner_degrees:
                ner_degrees[label] = (text, 1.0)

        degree_priority = ["H-Degree", "M-Degree", "B-Degree", "D-Degree"]
        selected_degree = "Label Not Found"
        for label in degree_priority:
            if label in final_output:
                selected_degree = final_output[label][0]
                break
        else:
            for label in degree_priority:
                if label in ner_degrees:
                    selected_degree = ner_degrees[label][0]
                    break

        debug_txt = os.path.join(OUTPUT_FOLDER, f"{filename_base}_all.txt")
        label_order = [
            "Contact", "Email", "Name", "DOB", "Gender", "Mstatus", "Address", "Pincode",
            "Designation", "University", "Tskills", "nTskills", "ExpD", "EmplP", "Language",
            "10th", "12th", "College", "School", "CGPA", "Nationality", "Religion"
        ]

        with open(output_txt, "w", encoding="utf-8") as f:
            f.write(f"{'Field':<15} : Value\n" + "-" * 70 + "\n")
            for label in label_order:
                if label in high_conf_labels:
                    val = final_output.get(label, ("Label Not Found",))[0]
                    f.write(f"{label:<15} : {val}\n")
                elif label in multi_value_labels:
                    items = [v[0] for v in multi_values[label].values() if v[0].strip()]
                    if label in {"Tskills", "nTskills"}:
                        items = refine_skills(items)
                    val = ", ".join(items) if items else "Label Not Found"
                    f.write(f"{label:<15} : {val}\n")
            f.write(f"{'Degree':<15} : {selected_degree}\n")

        with open(debug_txt, "w", encoding="utf-8") as df:
            df.write("=== SpanCat Predictions ===\n")
            df.write(f"{'Entity Text':<40} | {'Label':<15} | {'Score'}\n")
            df.write("-" * 70 + "\n")
            for span, score in zip(span_group, scores):
                df.write(f"{span.text:<40} | {span.label_:<15} | {score:.4f}\n")
            df.write("\n=== NER Predictions ===\n")
            df.write(f"{'Entity Text':<40} | {'Label':<15}\n")
            df.write("-" * 60 + "\n")
            for ent in doc.ents:
                df.write(f"{ent.text:<40} | {ent.label_}\n")

        shutil.move(file_path, os.path.join(OUTPUT_FOLDER, filename))
        logging.info(f"Successfully processed and moved: {file_path}")

    except Exception as e:
        logging.error(f"Error processing file: {file_path} | {e}")
        failed_txt = os.path.join(OUTPUT_FOLDER, f"{filename_base}.txt")
        failed_debug = os.path.join(OUTPUT_FOLDER, f"{filename_base}_all.txt")


        with open(failed_txt, "w", encoding="utf-8") as f:
            f.write(f"Error: {str(e)}\n")

        with open(failed_debug, "w", encoding="utf-8") as df:
            df.write("=== Exception Traceback ===\n")
            df.write(format_exc())

        shutil.move(file_path, os.path.join(FAILED_FOLDER, filename))
        logging.info(f"Moved failed file to: {FAILED_FOLDER}")

    finally:
        if os.path.exists(lock_file):
            os.remove(lock_file)

def is_file_ready(filepath, min_age_seconds=3):
    try:
        modified_time = os.path.getmtime(filepath)
        return (time.time() - modified_time) >= min_age_seconds
    except Exception:
        return False

def main():
    logging.info("Starting CV parser service...")
    nlp = load_spacy_model()
    logging.info("Model loaded. Monitoring folder...")

    while True:
        try:
            files = [
                f for f in os.listdir(INPUT_FOLDER)
                if os.path.splitext(f)[1].lower() in SUPPORTED_EXTS
            ]
            ready_files = [
                os.path.join(INPUT_FOLDER, f) for f in files
                if is_file_ready(os.path.join(INPUT_FOLDER, f))
            ]

            with ThreadPoolExecutor(max_workers=4) as executor:
                futures = [executor.submit(process_file, fpath, nlp) for fpath in ready_files]
                for future in as_completed(futures):
                    future.result()
        except Exception as e:
            logging.error(f"Exception in main loop: {e}")
        time.sleep(POLL_INTERVAL)

if __name__ == "__main__":
    main()
