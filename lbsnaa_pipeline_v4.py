#!/usr/bin/env python3
"""
lbsnaa_pipeline_v3.py
- CLI --input_dir (or interactive prompt)
- Recursively process .pdf, .docx, .doc
- Adds 'folder' and 'sub_folder' columns (relative to input_dir)
- Modular prompts & sector/subsector Excel validation
- OpenAI default (gpt-4o-mini)
"""

import os, json, time, logging
from pathlib import Path
import fitz              # pip install pymupdf
import docx              # pip install python-docx
import pandas as pd
from dotenv import load_dotenv
from tqdm import tqdm
from openai import OpenAI


# ---------- Constants / Configuration ----------
CANONICAL_COLUMNS = [
    "SN",
    "Title / Case Study",
    "Author",
    "100_Word_Summary",
    "Sector",
    "Sub-sector",
    "Sector_keywords",
    "Crosscutting_Functional_Tags",
    "Relevance (1-5)",
    "Analytical_dept (1-5)",
    "Replicability (1-5)",
    "Pedagogical_value (1-5)",
    "Document_quality (1-5)",
    "Total_score_before",
    "Total_score_after",
    "Rating",
    "Recommendation",
    "file_name",
    "folder",
    "sub_folder"
]

# for GUI folder chooser (optional)
try:
    import tkinter as tk
    from tkinter import filedialog
    TK_AVAILABLE = True
except Exception:
    TK_AVAILABLE = False

# ---------------- CONFIG ----------------
MODEL_DEFAULT = "gpt-4o-mini"
MAX_TOKENS = 4000
TEMPERATURE = 0.2

PROMPT_DIR = Path("prompts")
EXCEL_PATH = Path("SectorSubsector.xlsx")

# ---------------- ENV & LOG ----------------
load_dotenv()
logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")
logger = logging.getLogger("lbsnaa_v3")

API_KEY = os.getenv("OPENAI_API_KEY")
if not API_KEY:
    raise EnvironmentError("OPENAI_API_KEY not set in environment/.env")
client = OpenAI(api_key=API_KEY)

# ---------------- PROMPTS & MAPPING ----------------
def load_prompts():
    parts = []
    for fname in ("prompt_core.txt","prompt_sector_subsector.txt","prompt_functional_tags.txt",
                  "prompt_evaluation_matrix.txt","prompt_constraints.txt"):
        p = PROMPT_DIR / fname
        if p.exists():
            parts.append(p.read_text(encoding="utf-8").strip())
        else:
            logger.warning(f"Prompt missing: {p}")
    logger.info(f"Loaded {len(parts)} prompt parts")
    return "\n\n".join(parts)

def load_sector_mapping(excel_path=EXCEL_PATH):
    df = pd.read_excel(excel_path)
    # flexible header detection
    cols = [c.lower() for c in df.columns]
    sector_col = None; sub_col = None
    for orig, lower in zip(df.columns, cols):
        if "sector" in lower and "sub" not in lower:
            sector_col = orig
    for orig, lower in zip(df.columns, cols):
        if "sub" in lower:
            sub_col = orig
    if not sector_col or not sub_col:
        # fallback to first two columns
        sector_col, sub_col = df.columns[0], df.columns[1]
    mapping = {}
    for _, row in df.iterrows():
        s = str(row[sector_col]).strip()
        ss = str(row[sub_col]).strip()
        mapping.setdefault(s, []).append(ss)
    logger.info(f"Loaded {len(mapping)} sectors from {excel_path}")
    return mapping

# ---------------- TEXT EXTRACTION ----------------
def extract_text_from_pdf(path: Path) -> str:
    out = []
    try:
        with fitz.open(path) as doc:
            for page in doc:
                out.append(page.get_text("text"))
    except Exception as e:
        logger.exception(f"PDF extract error {path}: {e}")
    return "\n\n".join(out).strip()

def extract_text_from_docx(path: Path) -> str:
    try:
        doc = docx.Document(path)
        paragraphs = [p.text for p in doc.paragraphs if p.text and p.text.strip()]
        return "\n\n".join(paragraphs).strip()
    except Exception as e:
        logger.exception(f"DOCX extract error {path}: {e}")
        return ""

def chunk_text(text: str, max_chars=3500):
    if not text:
        return []
    paras = [p.strip() for p in text.split("\n\n") if p.strip()]
    chunks, cur, cur_len = [], [], 0
    for p in paras:
        p_len = len(p) + 2
        if cur and (cur_len + p_len > max_chars):
            chunks.append("\n\n".join(cur))
            cur, cur_len = [p], p_len
        else:
            cur.append(p); cur_len += p_len
    if cur:
        chunks.append("\n\n".join(cur))
    return chunks

# ---------------- LLM ----------------
def chat_completion(messages, model=MODEL_DEFAULT, temperature=TEMPERATURE):
    for attempt in range(3):
        try:
            resp = client.chat.completions.create(
                model=model, messages=messages, temperature=temperature, max_tokens=MAX_TOKENS
            )
            # extract content robustly
            if hasattr(resp, "choices") and len(resp.choices) > 0:
                ch = resp.choices[0]
                if hasattr(ch, "message") and hasattr(ch.message, "content"):
                    return ch.message.content
                if hasattr(ch, "text"):
                    return ch.text
            return str(resp)
        except Exception as e:
            logger.warning(f"LLM attempt {attempt+1} failed: {e}")
            time.sleep(2 ** attempt)
    raise RuntimeError("LLM failed after retries")

# ---------------- Sector header helper (optional) ----------------
def build_sector_header():
    try:
        df = pd.read_excel(EXCEL_PATH)
        # detect columns
        cols = [c.lower() for c in df.columns]
        sector_col = None; sub_col = None
        for orig, lower in zip(df.columns, cols):
            if "sector" in lower and "sub" not in lower: sector_col = orig
        for orig, lower in zip(df.columns, cols):
            if "sub" in lower: sub_col = orig
        if not sector_col or not sub_col:
            sector_col, sub_col = df.columns[0], df.columns[1]
        header = "Authoritative sectors and sub-sectors (choose ONE each):\n"
        for sec, g in df.groupby(sector_col):
            subs = ", ".join(str(x).strip() for x in g[sub_col].dropna().unique())
            header += f"- {sec}: {subs}\n"
        header += "\n"
        return header
    except Exception:
        return ""

# ---------------- Extract & Consolidate ----------------
EXTRACTION_INSTRUCTION = (
    "Output EXACT JSON with keys: {Title, Author, 100_Word_Summary, Sector, Sub_sector, Sector_keywords, "
    "Crosscutting_Functional_Tags, Relevance, Analytical_depth, Replicability, Pedagogical_value, "
    "Document_quality, Recommendation}. Use integers 1-5 for scores; text fields or '' if unknown."
)

def extract_from_chunk(master_prompt, chunk_text):
    header = build_sector_header()
    system_msg = "You are an expert LBSNAA reviewer.\n\n" + header + master_prompt
    user_msg = EXTRACTION_INSTRUCTION + "\n\nFragment:\n" + (chunk_text or "")
    messages = [{"role":"system","content":system_msg},{"role":"user","content":user_msg}]
    raw = chat_completion(messages)
    try:
        s = raw.find("{"); e = raw.rfind("}") + 1
        data = json.loads(raw[s:e])
    except Exception:
        logger.warning("Failed to parse chunk JSON; returning defaults.")
        data = {"Title": "", "Author":"", "100_Word_Summary":"", "Sector":"", "Sub_sector":"",
                "Sector_keywords":"", "Crosscutting_Functional_Tags":"", "Relevance":0,
                "Analytical_depth":0, "Replicability":0, "Pedagogical_value":0,
                "Document_quality":0, "Recommendation":""}
    # ensure keys
    for k in ("Recommendation","Sector","Sub_sector"):
        if k not in data: data[k] = ""
    return data

def consolidate_chunks(master_prompt, chunk_results):
    user_msg = "Merge these chunk JSONS into one final JSON (apply evaluation rules). Return JSON only.\n"
    for i, r in enumerate(chunk_results, 1):
        user_msg += f"Chunk_{i}: {json.dumps(r, ensure_ascii=False)}\n"
    messages = [{"role":"system","content":"You are a consolidation expert.\n"+master_prompt},{"role":"user","content":user_msg}]
    raw = chat_completion(messages)
    try:
        s = raw.find("{"); e = raw.rfind("}") + 1
        data = json.loads(raw[s:e])
    except Exception:
        logger.warning("Consolidation failed; aggregating fallback.")
        # naive aggregation fallback
        data = {"Title":"","Author":"","100_Word_Summary":"","Sector":"","Sub_sector":"",
                "Sector_keywords":"","Crosscutting_Functional_Tags":"",
                "Relevance":0,"Analytical_depth":0,"Replicability":0,"Pedagogical_value":0,
                "Document_quality":0,"Recommendation":""}
        for jr in chunk_results:
            for k,v in jr.items():
                if not v: continue
                if k in ("Relevance","Analytical_depth","Replicability","Pedagogical_value","Document_quality"):
                    data[k] = data.get(k,0) + int(v)
                else:
                    if not data.get(k):
                        data[k] = v
                    else:
                        if isinstance(v,str) and v not in data[k]:
                            data[k] = data[k] + " | " + v
        n = max(1,len(chunk_results))
        for k in ("Relevance","Analytical_depth","Replicability","Pedagogical_value","Document_quality"):
            data[k] = int(round(data[k]/n))
    # clean recommendation to single last line if concatenated
    rec = str(data.get("Recommendation","")).replace("|","\n").strip()
    rec_lines = [r.strip() for r in rec.splitlines() if r.strip()]
    data["Recommendation"] = rec_lines[-1] if rec_lines else ""
    return data

# ---------------- Validation & scoring ----------------
def validate_sector_output(d,mapping):
    sec = d.get("Sector","").strip()
    sub = d.get("Sub_sector","").strip()
    if sec not in mapping:
        d["Sector"] = f"INVALID: {sec}"
        d["Sub_sector"] = ""
        return d
    if sub not in mapping.get(sec,[]):
        d["Sub_sector"] = f"INVALID: {sub}"
    return d

def compute_total_and_rating(d):
    keys = ("Relevance","Analytical_depth","Replicability","Pedagogical_value","Document_quality")
    vals = [int(d.get(k,0) or 0) for k in keys]
    total = sum(vals)
    d["Total_score"] = int(total)
    if total >= 21: d["Rating"]="Excellent"
    elif total >= 16: d["Rating"]="Good"
    elif total >= 11: d["Rating"]="Fair"
    else: d["Rating"]="Unsuitable"
    return d

import html
import re
from collections import OrderedDict

def clean_text_cell(x):
    """Return a single-line cleaned string with no pipes or newlines."""
    if x is None:
        return ""
    if isinstance(x, (int, float)):
        return str(int(x))
    if isinstance(x, list):
        x = ", ".join(str(i) for i in x)
    s = str(x)
    # replace pipe separators (used during naive merges)
    s = s.replace(" | ", "; ").replace("|", "; ")
    # collapse newlines and carriage returns into a space
    s = re.sub(r"[\r\n]+", " ", s)
    # unescape if any HTML escapes
    s = html.unescape(s)
    # collapse multiple spaces
    s = re.sub(r"\s+", " ", s).strip()
    return s

def normalize_result_dict(raw: dict, sn: int = None):
    """
    Convert the raw consolidated dict into an OrderedDict with canonical keys.
    Ensures numeric fields are ints.
    """
    # safe gets with different key-name variants
    def g(keys, default=""):
        for k in keys:
            if k in raw and raw[k] is not None and raw[k] != "":
                return raw[k]
        return default

    title = g(["Title", "Title / Case Study", "Title / CaseStudy", "title"], "")
    author = g(["Author", "author"], "")
    summary = g(["100_Word_Summary", "100_Word_Summary", "100_Word_Summary"], "")
    sector = g(["Sector", "sector"], "")
    subsector = g(["Sub_sector", "Sub-sector", "Subsector", "Sub Sector"], "")
    sector_keywords = g(["Sector_keywords", "Sector_keywords"], "")
    cross_tags = g(["Crosscutting_Functional_Tags", "Crosscutting_Functional_Tags"], "")

    # numeric fields may be named differently in different versions
    relevance = int(g(["Relevance", "Relevance (1-5)"], 0) or 0)
    analytical = int(g(["Analytical_depth", "Analytical_dept (1-5)", "Analytical_dept"], 0) or 0)
    replicability = int(g(["Replicability"], 0) or 0)
    pedagogical = int(g(["Pedagogical_value", "Pedagogical_value (1-5)"], 0) or 0)
    doc_quality = int(g(["Document_quality", "Document_quality (1-5)"], 0) or 0)

    total_before = raw.get("Total_score_before", raw.get("Total_score", ""))
    total_after = raw.get("Total_score_after", raw.get("Total_score", ""))

    # rating and recommendation
    rating = g(["Rating"], "")
    recommendation = g(["Recommendation_after", "Recommendation", "Recommendation_model"], "")

    file_name = g(["file_name", "file"], "")
    folder = g(["folder"], "")
    sub_folder = g(["sub_folder", "sub-folder", "subfolder"], "")

    od = OrderedDict()
    od["SN"] = sn if sn is not None else raw.get("SN", "")
    od["Title / Case Study"] = clean_text_cell(title)
    od["Author"] = clean_text_cell(author)
    od["100_Word_Summary"] = clean_text_cell(summary)
    od["Sector"] = clean_text_cell(sector)
    od["Sub-sector"] = clean_text_cell(subsector)
    od["Sector_keywords"] = clean_text_cell(sector_keywords)
    od["Crosscutting_Functional_Tags"] = clean_text_cell(cross_tags)
    od["Relevance (1-5)"] = int(relevance or 0)
    od["Analytical_dept (1-5)"] = int(analytical or 0)
    od["Replicability (1-5)"] = int(replicability or 0)
    od["Pedagogical_value (1-5)"] = int(pedagogical or 0)
    od["Document_quality (1-5)"] = int(doc_quality or 0)
    # ensure numeric or blank
    od["Total_score_before"] = int(total_before) if str(total_before).strip() != "" else ""
    od["Total_score_after"] = int(total_after) if str(total_after).strip() != "" else ""
    od["Rating"] = clean_text_cell(rating)
    od["Recommendation"] = clean_text_cell(recommendation)
    od["file_name"] = clean_text_cell(file_name)
    od["folder"] = clean_text_cell(folder)
    od["sub_folder"] = clean_text_cell(sub_folder)
    return od


# ---------------- Distribution calibration ----------------
def apply_distribution_constraints(df, top_pct=0.20, bottom_pct=0.20):
    import math
    if "Total_score" not in df.columns:
        df["Total_score_before"] = 0
        df["Total_score_after"] = 0
        return df
    df = df.copy().reset_index(drop=True)
    df["Total_score_before"] = df["Total_score"].astype(int)
    n = len(df)
    if n == 0:
        df["Total_score_after"] = df["Total_score_before"]
        return df
    top_count = max(1, int(round(top_pct*n)))
    bottom_count = max(1, int(round(bottom_pct*n)))
    df = df.sort_values("Total_score_before", ascending=False).reset_index(drop=True)
    hq = df["Total_score_before"].quantile(1.0-top_pct)
    lq = df["Total_score_before"].quantile(bottom_pct)
    df.loc[0:top_count-1,"Total_score_after"] = df.loc[0:top_count-1,"Total_score_before"].apply(lambda x:max(int(x),21,math.ceil(hq)))
    df.loc[n-bottom_count:n-1,"Total_score_after"] = df.loc[n-bottom_count:n-1,"Total_score_before"].apply(lambda x:min(int(x),10,math.floor(lq)))
    mid_s = top_count; mid_e = n - bottom_count - 1
    if mid_s <= mid_e:
        df.loc[mid_s:mid_e,"Total_score_after"] = df.loc[mid_s:mid_e,"Total_score_before"]
    df["Total_score_after"] = df["Total_score_after"].fillna(df["Total_score_before"]).astype(int)
    def rating_from_score(s):
        if s >= 21: return "Excellent"
        if s >= 16: return "Good"
        if s >= 11: return "Fair"
        return "Unsuitable"
    df["Rating"] = df["Total_score_after"].apply(rating_from_score)
    def rec_from_score(s):
        if s >= 21: return "Full-fledged Case Study, Peer Review Publication"
        if s >= 16: return "Full-fledged Case Study, In-house Publication"
        if s >= 11: return "Caselet, In-house Publication"
        return "Requires major revision / Archive"
    df["Recommendation_after"] = df["Total_score_after"].apply(rec_from_score)
    return df


import html, re
from collections import OrderedDict

def clean_text_cell(x):
    """Return a single-line cleaned string with no pipes or newlines."""
    if x is None:
        return ""
    if isinstance(x, (int, float)):
        return str(int(x))
    if isinstance(x, list):
        x = ", ".join(str(i) for i in x)
    s = str(x)
    # replace vertical-pipe separators used during naive merges
    s = s.replace(" | ", "; ").replace("|", "; ")
    # collapse newlines and carriage returns into a space
    s = re.sub(r"[\r\n]+", " ", s)
    # unescape HTML entities if any
    s = html.unescape(s)
    # collapse multiple whitespace
    s = re.sub(r"\s+", " ", s).strip()
    return s

def normalize_result_dict(raw: dict, sn: int = None):
    """
    Convert raw consolidated dict into an OrderedDict with canonical keys.
    """
    def g(keys, default=""):
        for k in keys:
            if k in raw and raw[k] not in (None, "", []):
                return raw[k]
        return default

    title = g(["Title", "Title / Case Study", "title"], "")
    author = g(["Author", "author"], "")
    summary = g(["100_Word_Summary", "100-Word_Summary", "summary"], "")
    sector = g(["Sector", "sector"], "")
    subsector = g(["Sub_sector", "Sub-sector", "Subsector"], "")
    sector_keywords = g(["Sector_keywords", "Sector_keywords"], "")
    cross_tags = g(["Crosscutting_Functional_Tags", "Crosscutting_Functional_Tags"], "")

    relevance = int(g(["Relevance", "Relevance (1-5)"], 0) or 0)
    analytical = int(g(["Analytical_depth", "Analytical_dept (1-5)", "Analytical_dept"], 0) or 0)
    replicability = int(g(["Replicability"], 0) or 0)
    pedagogical = int(g(["Pedagogical_value", "Pedagogical_value (1-5)"], 0) or 0)
    doc_quality = int(g(["Document_quality", "Document_quality (1-5)"], 0) or 0)

    total_before = raw.get("Total_score_before", raw.get("Total_score", ""))
    total_after = raw.get("Total_score_after", raw.get("Total_score", ""))

    rating = g(["Rating"], "")
    recommendation = g(["Recommendation_after", "Recommendation", "Recommendation_model"], "")
    file_name = g(["file_name", "file"], "")
    folder = g(["folder"], "")
    sub_folder = g(["sub_folder", "sub-folder", "subfolder"], "")

    od = OrderedDict()
    od["SN"] = sn if sn is not None else raw.get("SN", "")
    od["Title / Case Study"] = clean_text_cell(title)
    od["Author"] = clean_text_cell(author)
    od["100_Word_Summary"] = clean_text_cell(summary)
    od["Sector"] = clean_text_cell(sector)
    od["Sub-sector"] = clean_text_cell(subsector)
    od["Sector_keywords"] = clean_text_cell(sector_keywords)
    od["Crosscutting_Functional_Tags"] = clean_text_cell(cross_tags)
    od["Relevance (1-5)"] = int(relevance or 0)
    od["Analytical_dept (1-5)"] = int(analytical or 0)
    od["Replicability (1-5)"] = int(replicability or 0)
    od["Pedagogical_value (1-5)"] = int(pedagogical or 0)
    od["Document_quality (1-5)"] = int(doc_quality or 0)
    od["Total_score_before"] = int(total_before) if str(total_before).strip() != "" else ""
    od["Total_score_after"] = int(total_after) if str(total_after).strip() != "" else ""
    od["Rating"] = clean_text_cell(rating)
    od["Recommendation"] = clean_text_cell(recommendation)
    od["file_name"] = clean_text_cell(file_name)
    od["folder"] = clean_text_cell(folder)
    od["sub_folder"] = clean_text_cell(sub_folder)
    return od

def save_normalized_results(results_df, output_file, canonical_cols=CANONICAL_COLUMNS):
    """
    Normalize the results_df (which may contain mixed keys), build canonical rows,
    and write a tidy TSV with consistent column order.
    """
    # Ensure results_df is a DataFrame
    import pandas as _pd
    df = _pd.DataFrame(results_df).reset_index(drop=True)

    normalized_rows = []
    for idx, row in df.iterrows():
        rawdict = row.to_dict()
        sn = rawdict.get("SN", idx + 1)
        nd = normalize_result_dict(rawdict, sn=sn)

        # prefer calibrated totals/ratings if present in df
        if "Total_score_before" in df.columns and rawdict.get("Total_score_before", "") != "":
            nd["Total_score_before"] = int(rawdict.get("Total_score_before"))
        if "Total_score_after" in df.columns and rawdict.get("Total_score_after", "") != "":
            nd["Total_score_after"] = int(rawdict.get("Total_score_after"))
        if "Rating" in df.columns and rawdict.get("Rating", "") != "":
            nd["Rating"] = clean_text_cell(rawdict.get("Rating"))
        if "Recommendation_after" in df.columns and rawdict.get("Recommendation_after", "") != "":
            nd["Recommendation"] = clean_text_cell(rawdict.get("Recommendation_after"))

        normalized_rows.append(nd)

    final_df = _pd.DataFrame(normalized_rows, columns=canonical_cols)
    # Write TSV
    Path(output_file).parent.mkdir(parents=True, exist_ok=True)
    final_df.to_csv(output_file, sep="\t", index=False)
    logger.info(f"Final normalized TSV saved to: {output_file}")
    return final_df


# ---------------- File location helpers ----------------
def file_location_columns(file_path: Path, input_root: Path):
    try:
        rel = file_path.relative_to(input_root)
        parts = list(rel.parts)
        if len(parts) == 1:
            return input_root.name, ""
        elif len(parts) == 2:
            return parts[0], ""
        else:
            return parts[0], parts[1]
    except Exception:
        # fallback simple
        parent = file_path.parent
        if parent == input_root:
            return input_root.name, ""
        sub = parent.name
        top = parent.parent.name if parent.parent != parent else parent.name
        return top, sub

# ---------------- Processing ----------------
def gather_files(input_root: Path):
    files = []
    for ext in ("*.pdf","*.PDF","*.docx","*.DOCX","*.doc","*.DOC"):
        files.extend(list(input_root.rglob(ext)))
    # make unique and sorted
    unique = sorted(list({p.resolve():p for p in files}.values()), key=lambda p:str(p).lower())
    return unique

def process_single_file(file_path: Path, master_prompt, mapping, input_root: Path):
    logger.info(f"Processing: {file_path}")
    text = ""
    if file_path.suffix.lower() == ".pdf":
        text = extract_text_from_pdf(file_path)
    elif file_path.suffix.lower() in (".docx",".doc"):
        text = extract_text_from_docx(file_path)
    if not text:
        logger.warning(f"No text extracted from {file_path}")
    chunks = chunk_text(text)
    chunk_results = [extract_from_chunk(master_prompt, c) for c in chunks] if chunks else [extract_from_chunk(master_prompt, text)]
    final = consolidate_chunks(master_prompt, chunk_results)
    final = validate_sector_output(final, mapping)
    final = compute_total_and_rating(final)
    folder, sub_folder = file_location_columns(file_path, input_root)
    final["folder"], final["sub_folder"] = folder, sub_folder
    final["file_name"] = file_path.name
    return final

# ---------------- MAIN ----------------
def prompt_for_input_dir(use_gui=False, initial_dir=None):
    """
    If use_gui=True and tkinter is available, opens a folder-selection dialog.
    Otherwise falls back to console prompt.
    Returns the selected path as a string (or None if user cancels).
    """
    if use_gui and TK_AVAILABLE:
        root = tk.Tk()
        root.withdraw()
        start = initial_dir if initial_dir and Path(initial_dir).exists() else str(Path.cwd())
        sel = filedialog.askdirectory(title="Select input folder (dissertations)", initialdir=start)
        root.destroy()
        return sel or None

    # console fallback
    inp = input("Enter path to input folder (or press Enter to use 'dissertations'): ").strip()
    return inp or "dissertations"


def main(input_dir: str = "", output_file: str = "outputs/results.tsv", ask: bool = False):
    """
    Main entrypoint.
    - If ask=True, opens GUI folder chooser (if tkinter available) or console prompt.
    - If input_dir provided and ask=False, uses that path directly.
    - If output_file is default or empty, auto-generate outputs/<folder>[_<subfolder>].tsv
      based on the selected input folder / first file relative path.
    """

    # 1) Determine input_dir (GUI/console fallback)
    if ask:
        # prompt_for_input_dir(use_gui=True, initial_dir=input_dir or None) should be defined earlier
        sel = prompt_for_input_dir(use_gui=True, initial_dir=input_dir or None)
        if sel:
            input_dir = sel
        else:
            logger.info("No GUI folder selected. Falling back to console prompt.")
            if not input_dir:
                input_dir = prompt_for_input_dir(use_gui=False)
    else:
        if not input_dir:
            input_dir = prompt_for_input_dir(use_gui=False)

    input_root = Path(input_dir)
    if not input_root.exists():
        logger.error(f"Input folder not found: {input_root}")
        return

    # 2) Load prompts and mapping
    master_prompt = load_prompts()
    mapping = load_sector_mapping()

    # 3) Gather files
    files = gather_files(input_root)
    if not files:
        logger.error(f"No .pdf/.docx/.doc files found under {input_root}")
        return

    logger.info(f"Found {len(files)} files under {input_root}")
    logger.info("Sample files:")
    for p in files[:5]:
        logger.info(" - " + str(p))

    # 4) Decide output filename if user didn't explicitly set one
    default_out_provided = (output_file == "outputs/results.tsv" or output_file.strip() == "")
    if default_out_provided:
        # choose folder & (optional) subfolder from the first file's relative path
        first_rel = files[0].relative_to(input_root)
        parts = list(first_rel.parts)
        folder_name = ""
        sub_folder_name = ""
        if len(parts) == 1:
            # file sits directly under input_root
            folder_name = input_root.name
            sub_folder_name = ""
        elif len(parts) == 2:
            # file under input_root/<folder>/file
            folder_name = parts[0]
            sub_folder_name = ""
        else:
            # file under input_root/<folder>/<sub>/...
            folder_name = parts[0]
            sub_folder_name = parts[1]

        # Construct filename safely (replace spaces with underscores)
        safe_folder = str(folder_name).strip().replace(" ", "_")
        safe_sub = str(sub_folder_name).strip().replace(" ", "_")
        if safe_sub:
            out_fname = f"{safe_folder}_{safe_sub}.tsv"
        else:
            out_fname = f"{safe_folder}.tsv"
        output_file = str(Path("outputs") / out_fname)

    # make sure output dir exists
    Path(output_file).parent.mkdir(parents=True, exist_ok=True)

    # 5) Process files
    rows = []
    for idx, file_path in enumerate(tqdm(files, desc="Processing files"), 1):
        try:
            consolidated = process_single_file(file_path, master_prompt, mapping, input_root)
            if consolidated is None:
                continue
            consolidated["SN"] = idx
            rows.append(consolidated)
            # intermittent save
            pd.DataFrame(rows).to_csv(output_file, sep="\t", index=False)
        except Exception as e:
            logger.exception(f"Failed to process {file_path}: {e}")

    if not rows:
        logger.error("No rows processed; exiting.")
        return

    # 6) Final calibration & output formatting
    results_df = pd.DataFrame(rows)
    if "Total_score" not in results_df.columns:
        results_df["Total_score"] = 0
    results_df = apply_distribution_constraints(results_df, top_pct=0.20, bottom_pct=0.20)

    # preserve model recommendation, use calibrated for reporting
    results_df["Recommendation_model"] = results_df.get("Recommendation", "")
    results_df["Recommendation"] = results_df["Recommendation_after"]

    # Save final results
    # After calibration (results_df exists and has Total_score_after, Recommendation_after)
    results_df["Recommendation_model"] = results_df.get("Recommendation", "")
    # If you want the deterministic recommendation in 'Recommendation' column:
    # results_df["Recommendation"] = results_df.get("Recommendation_after", results_df.get("Recommendation", ""))

    # Save a normalized tidy TSV with canonical columns
    final_df = save_normalized_results(results_df, output_file)
    logger.info(f"Completed. Normalized results shape: {final_df.shape}")

    logger.info(f"✅ Completed. Results saved to {output_file}")
    logger.info(f"Batch size: {len(results_df)}; Rating counts:\n{results_df['Rating'].value_counts().to_dict()}")
    return results_df



if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--input_dir", default="", help="Folder with dissertations (pdf/docx). If empty, script will prompt.")
    parser.add_argument("--output_file", default="outputs/results.tsv", help="TSV output path")
    parser.add_argument("--ask", action="store_true", help="Open a GUI folder chooser to pick input_dir (overrides --input_dir if used)")
    args = parser.parse_args()
    main(args.input_dir, args.output_file, ask=args.ask)

