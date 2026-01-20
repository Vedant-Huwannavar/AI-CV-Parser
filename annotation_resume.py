'''import time
import os
import re
import sys
import shutil
import logging
import warnings
from collections import defaultdict
from pdfminer.high_level import extract_text as pdfminer_extract_text
import spacy
import spacy_transformers
import torch

warnings.filterwarnings("ignore")
logging.getLogger("pdfminer").setLevel(logging.ERROR)

INPUT_FOLDER = r'D:\CV_PARSER\Input'
OUTPUT_FOLDER = r'D:\CV_PARSER\Output'
CONFIG_PATH = r'D:\DONOTDELETE\Post_processing.txt'
MODEL_PATH_FILE = r'D:\DONOTDELETE\CV_Parser_ModelPath.txt'

SUPPORTED_EXTS = {'.pdf', '.doc', '.docx'}
POLL_INTERVAL = 5  # seconds

def extract_text_from_pdf(path):
    return pdfminer_extract_text(path)

def extract_text_from_docx(path):
    from docx import Document
    doc = Document(path)
    return '\n'.join([para.text for para in doc.paragraphs])

def extract_text_from_doc(path):
    import win32com.client
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    doc = word.Documents.Open(path)
    text = doc.Content.Text
    doc.Close()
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
        print("[INFO] Running on GPU:", torch.cuda.get_device_name(0))
    else:
        print("[WARNING] CUDA not available. Using CPU.")
    return spacy.load(model_path)

def process_file(file_path, nlp):
    print(f"[PROCESSING] {os.path.basename(file_path)}")
    try:
        raw_text = extract_text_from_file(file_path)
        new_text = flatten_resume(raw_text)
    except Exception as e:
        print(f"[ERROR] Failed to extract: {e}")
        return

    doc = nlp(new_text)

    # === Extract NER entities only ===
    entities = []
    entity_id = 0
    seen = set()

    for ent in doc.ents:
        key = (ent.start_char, ent.end_char, ent.label_)
        if key not in seen:
            entities.append({
                "id": entity_id,
                "label": ent.label_,
                "start_offset": ent.start_char,
                "end_offset": ent.end_char
            })
            seen.add(key)
            entity_id += 1

    filename_base = os.path.splitext(os.path.basename(file_path))[0]
    annotated = {
        "id": filename_base,
        "text": new_text,
        "entities": entities,
        "relations": [],
        "comments": []
    }

    # === Save to Save/annotated_resume.jsonl ===
    save_folder = os.path.join(os.path.dirname(INPUT_FOLDER), "Save")
    os.makedirs(save_folder, exist_ok=True)
    full_output_path = os.path.join(save_folder, "annotated_resume.jsonl")

    with open(full_output_path, "a", encoding="utf-8") as jf:
        import json
        jf.write(json.dumps(annotated, ensure_ascii=False) + "\n")

    # === Also save to Output as human-readable TXT ===
    output_txt = os.path.join(OUTPUT_FOLDER, f"{filename_base}.txt")
    with open(output_txt, "w", encoding="utf-8") as f:
        f.write(f"{'Field':<15} : Value\n" + "-" * 70 + "\n")
        for ent in doc.ents:
            f.write(f"{ent.label_:<15} : {ent.text.strip()}\n")

    shutil.move(file_path, os.path.join(OUTPUT_FOLDER, os.path.basename(file_path)))
    print(f"[SUCCESS] Saved JSONL and TXT for: {filename_base}\n")

def main():
    print("[INFO] Loading spaCy model...")
    nlp = load_spacy_model()
    print("[INFO] Watching for new resumes...")

    while True:
        try:
            files = [
                f for f in os.listdir(INPUT_FOLDER)
                if os.path.splitext(f)[1].lower() in SUPPORTED_EXTS
            ]
            for fname in files:
                fpath = os.path.join(INPUT_FOLDER, fname)
                process_file(fpath, nlp)
        except Exception as e:
            print("[ERROR] Exception in main loop:", str(e))
        time.sleep(POLL_INTERVAL)

if __name__ == "__main__":
    main()'''
    
'''import time
import os
import re
import shutil
import logging
import warnings
from pdfminer.high_level import extract_text as pdfminer_extract_text
import spacy
import torch
import json

warnings.filterwarnings("ignore")
logging.getLogger("pdfminer").setLevel(logging.ERROR)

INPUT_FOLDER = r'D:\CV_PARSER\Input'
MODEL_PATH_FILE = r'D:\DONOTDELETE\CV_Parser_ModelPath.txt'
SUPPORTED_EXTS = {'.pdf', '.doc', '.docx'}
POLL_INTERVAL = 5 

def extract_text_from_pdf(path):
    return pdfminer_extract_text(path)

def extract_text_from_docx(path):
    from docx import Document
    doc = Document(path)
    return '\n'.join([para.text for para in doc.paragraphs])

def extract_text_from_doc(path):
    import win32com.client
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    doc = word.Documents.Open(path)
    text = doc.Content.Text
    doc.Close()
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

def load_spacy_model():
    with open(MODEL_PATH_FILE, "r", encoding="utf-8") as f:
        model_path = f.read().strip()
    if torch.cuda.is_available():
        print("[INFO] Running on GPU:", torch.cuda.get_device_name(0))
    else:
        print("[WARNING] CUDA not available. Using CPU.")
    return spacy.load(model_path)

def process_file(file_path, nlp, jsonl_path):
    print(f"[PROCESSING] {os.path.basename(file_path)}")
    try:
        raw_text = extract_text_from_file(file_path)
        new_text = flatten_resume(raw_text)
    except Exception as e:
        print(f"[ERROR] Failed to extract text from {file_path}: {e}")
        return

    doc = nlp(new_text)

    labels = []
    seen = set()

    for ent in doc.ents:
        key = (ent.start_char, ent.end_char, ent.label_)
        if key not in seen:
            labels.append([ent.start_char, ent.end_char, ent.label_])
            seen.add(key)

    annotated = {
        "text": new_text,
        "label": labels
    }

    with open(jsonl_path, "a", encoding="utf-8") as jf:
        jf.write(json.dumps(annotated, ensure_ascii=False) + "\n")

    os.remove(file_path)
    print(f"[DONE] Annotated and removed: {os.path.basename(file_path)}\n")

def main():
    print("[INFO] Loading spaCy model...")
    nlp = load_spacy_model()
    print("[INFO] Watching for new resumes...")

    save_folder = os.path.join(os.path.dirname(INPUT_FOLDER), "Save")
    os.makedirs(save_folder, exist_ok=True)
    jsonl_path = os.path.join(save_folder, "annotated_resume_vaibhav.jsonl")

    while True:
        try:
            files = [
                f for f in os.listdir(INPUT_FOLDER)
                if os.path.splitext(f)[1].lower() in SUPPORTED_EXTS
            ]
            for fname in files:
                fpath = os.path.join(INPUT_FOLDER, fname)
                process_file(fpath, nlp, jsonl_path)
        except Exception as e:
            print("[ERROR] Exception in main loop:", str(e))
        time.sleep(POLL_INTERVAL)

if __name__ == "__main__":
    main()'''


import time
import os
import re
import shutil
import logging
import warnings
from pdfminer.high_level import extract_text as pdfminer_extract_text
import spacy
import torch
import json

warnings.filterwarnings("ignore")
logging.getLogger("pdfminer").setLevel(logging.ERROR)

INPUT_FOLDER = r'D:\CV_PARSER\Input'
MODEL_PATH_FILE = r'D:\DONOTDELETE\CV_Parser_ModelPath.txt'
SUPPORTED_EXTS = {'.pdf', '.doc', '.docx'}
POLL_INTERVAL = 5 

def extract_text_from_pdf(path):
    return pdfminer_extract_text(path)

def extract_text_from_docx(path):
    from docx import Document
    doc = Document(path)
    return '\n'.join([para.text for para in doc.paragraphs])

def extract_text_from_doc(path):
    import win32com.client
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    doc = word.Documents.Open(path)
    text = doc.Content.Text
    doc.Close()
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

def load_spacy_model():
    with open(MODEL_PATH_FILE, "r", encoding="utf-8") as f:
        model_path = f.read().strip()
    if torch.cuda.is_available():
        print("[INFO] Running on GPU:", torch.cuda.get_device_name(0))
    else:
        print("[WARNING] CUDA not available. Using CPU.")
    return spacy.load(model_path)

def process_file(file_path, nlp, jsonl_path):
    print(f"[PROCESSING] {os.path.basename(file_path)}")
    try:
        raw_text = extract_text_from_file(file_path)
        new_text = flatten_resume(raw_text)
    except Exception as e:
        print(f"[ERROR] Failed to extract text from {file_path}: {e}")
        return

    doc = nlp(new_text)

    labels = []
    for ent in doc.ents:
        labels.append([ent.start_char, ent.end_char, ent.label_])  # Include all entities

    annotated = {
        "text": new_text,
        "label": labels
    }

    with open(jsonl_path, "a", encoding="utf-8") as jf:
        jf.write(json.dumps(annotated, ensure_ascii=False) + "\n")

    os.remove(file_path)
    print(f"[DONE] Annotated and removed: {os.path.basename(file_path)}\n")

def main():
    print("[INFO] Loading spaCy model...")
    nlp = load_spacy_model()
    print("[INFO] Watching for new resumes...")

    save_folder = os.path.join(os.path.dirname(INPUT_FOLDER), "Save")
    os.makedirs(save_folder, exist_ok=True)
    jsonl_path = os.path.join(save_folder, "annotated_resume_vedant.jsonl")

    while True:
        try:
            files = [
                f for f in os.listdir(INPUT_FOLDER)
                if os.path.splitext(f)[1].lower() in SUPPORTED_EXTS
            ]
            for fname in files:
                fpath = os.path.join(INPUT_FOLDER, fname)
                process_file(fpath, nlp, jsonl_path)
        except Exception as e:
            print("[ERROR] Exception in main loop:", str(e))
        time.sleep(POLL_INTERVAL)

if __name__ == "__main__":
    main()


