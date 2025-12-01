#!/usr/bin/env python3
"""
LBSNAA Dissertation Review & Classification Pipeline (v2)
---------------------------------------------------------
Default: OpenAI API (gpt-4o-mini)
Modular prompt architecture (prompts/ folder)
Strict validation against SectorSubsector.xlsx
"""

import os, json, time, logging, fitz, pandas as pd, docx # MODIFICATION: Added 'docx' for DOCX file handling
from pathlib import Path
from dotenv import load_dotenv
from tqdm import tqdm
from openai import OpenAI

# ----------------------------------------------------------
# CONFIGURATION
# ----------------------------------------------------------
MODEL_DEFAULT = "gpt-4o-mini"
MAX_TOKENS = 4000
TEMPERATURE = 0.2

PROMPT_DIR = Path("prompts")
OUTPUT_DIR = Path("outputs")
EXCEL_PATH = Path("SectorSubsector.xlsx")

# ----------------------------------------------------------
# ENV + LOGGING SETUP
# ----------------------------------------------------------
load_dotenv()
logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")
logger = logging.getLogger("lbsnaa_v2")

api_key = os.getenv("OPENAI_API_KEY")
if not api_key:
    raise EnvironmentError("❌ OPENAI_API_KEY not found. Please add it to .env or environment variables.")
client = OpenAI(api_key=api_key)

# ----------------------------------------------------------
# PROMPT LOADING
# ----------------------------------------------------------
def load_prompts(prompt_dir=PROMPT_DIR):
    parts = []
    for f in [
        "prompt_core.txt",
        "prompt_sector_subsector.txt",
        "prompt_functional_tags.txt",
        "prompt_evaluation_matrix.txt",
        "prompt_constraints.txt",
    ]:
        path = prompt_dir / f
        if not path.exists():
            logger.warning(f"⚠️ Missing prompt file: {path}")
            continue
        text = path.read_text(encoding="utf-8").strip()
        parts.append(text)
    master_prompt = "\n\n".join(parts)
    logger.info(f"Loaded {len(parts)} prompt sections.")
    return master_prompt

# ----------------------------------------------------------
# SECTOR / SUB-SECTOR VALIDATION
# ----------------------------------------------------------
def load_sector_mapping(excel_path=EXCEL_PATH):
    df = pd.read_excel(excel_path)
    mapping = {}
    for _, row in df.iterrows():
        sector = str(row["Sector"]).strip()
        subsector = str(row["Sub-sector"]).strip()
        mapping.setdefault(sector, []).append(subsector)
    logger.info(f"Loaded {len(mapping)} sectors from {excel_path}.")
    return mapping

def validate_sector_output(result, mapping):
    sector = result.get("Sector", "").strip()
    subsector = result.get("Sub_sector", "").strip()
    valid_sectors = set(mapping.keys())
    if sector not in valid_sectors:
        result["Sector"] = f"INVALID: {sector}"
        result["Sub_sector"] = ""
        return result
    valid_subs = set(mapping[sector])
    if subsector not in valid_subs:
        result["Sub_sector"] = f"INVALID: {subsector}"
    return result

# ----------------------------------------------------------
# PDF TEXT EXTRACTION
# ----------------------------------------------------------
def extract_text_from_pdf(pdf_path):
    text = ""
    try:
        with fitz.open(pdf_path) as doc:
            for page in doc:
                text += page.get_text("text")
        return text.strip()
    except Exception as e:
        logger.error(f"❌ Failed to extract text from PDF {pdf_path.name}: {e}")
        return ""

# ----------------------------------------------------------
# DOCX TEXT EXTRACTION (MODIFICATION: New function)
# ----------------------------------------------------------
def extract_text_from_docx(docx_path):
    """Extracts text from a DOCX file."""
    try:
        doc = docx.Document(docx_path)
        # Use \n\n to separate paragraphs for better chunking compatibility
        text = "\n\n".join([p.text for p in doc.paragraphs if p.text.strip()])
        return text.strip()
    except Exception as e:
        logger.error(f"❌ Failed to extract text from DOCX {docx_path.name}: {e}")
        return ""


def chunk_text(text, max_chars=3500):
    paragraphs = [p.strip() for p in text.split("\n\n") if p.strip()]
    chunks, cur, cur_len = [], [], 0
    for p in paragraphs:
        p_len = len(p) + 2
        if cur_len + p_len > max_chars and cur:
            chunks.append("\n\n".join(cur))
            cur, cur_len = [p], p_len
        else:
            cur.append(p)
            cur_len += p_len
    if cur:
        chunks.append("\n\n".join(cur))
    return chunks

# ----------------------------------------------------------
# LLM CALL
# ----------------------------------------------------------
def chat_completion(messages, model=MODEL_DEFAULT, temperature=TEMPERATURE):
    for attempt in range(3):
        try:
            resp = client.chat.completions.create(
                model=model,
                messages=messages,
                temperature=temperature,
                max_tokens=MAX_TOKENS,
            )
            return resp.choices[0].message.content
        except Exception as e:
            logger.warning(f"⚠️ LLM call attempt {attempt+1} failed: {e}")
            time.sleep(2 ** attempt)
    raise RuntimeError("LLM request failed after retries.")

# ----------------------------------------------------------
# CHUNK EXTRACTION + CONSOLIDATION
# ----------------------------------------------------------
def extract_from_chunk(master_prompt, chunk_text):
# === dynamically build header from Excel mapping ===
    try:
        df = pd.read_excel(EXCEL_PATH)
        sector_header = "Authoritative LBSNAA Sectors and Sub-sectors (choose ONE from each):\n"
        for sector, group in df.groupby("Sector"):
            subs = ", ".join(str(x).strip() for x in group["Sub-sector"].dropna().unique())
            sector_header += f"- {sector}: {subs}\n"
        sector_header += "\n"
    except Exception as e:
        sector_header = "(⚠️ Could not load sector list dynamically; using fallback prompt.)\n"

    # === combine system message ===
    system_msg = (
        "You are an expert reviewer at LBSNAA.\n"
        "Follow all institutional rules and classifications strictly.\n\n"
        + sector_header
        + master_prompt
    )

    user_msg = (
        "Analyse the following dissertation fragment and output a JSON object with EXACT keys:\n"
        "{Title, Author, 100_Word_Summary, Sector, Sub_sector, Sector_keywords, "
        "Crosscutting_Functional_Tags, Relevance, Relevance_reason, Analytical_depth, Analytical_depth_reason, "
        "Replicability, Replicability_reason, Pedagogical_value, Pedagogical_value_reason, "
        "Document_quality, Document_quality_reason, Recommendation}\n\n"
        "Each reason should be 1 sentence. DO NOT copy any example numeric values from the prompt; score based on the fragment."
        "\n\nFragment:\n" + chunk_text
    )

    messages = [
        {"role": "system", "content": system_msg},
        {"role": "user", "content": user_msg},
    ]
    raw = chat_completion(messages)
    try:
        start, end = raw.find("{"), raw.rfind("}") + 1
        data = json.loads(raw[start:end])
        # Ensure Recommendation key exists
        if "Recommendation" not in data:
            data["Recommendation"] = ""
        return data
    except Exception:
        logger.warning(f"⚠️ JSON parse failed for chunk; returning minimal fields.")
        return {
            "Title": "", "Author": "", "100_Word_Summary": "",
            "Sector": "", "Sub_sector": "", "Sector_keywords": "",
            "Crosscutting_Functional_Tags": "",
            "Relevance": 0, "Analytical_depth": 0, "Replicability": 0,
            "Pedagogical_value": 0, "Document_quality": 0,
            "Recommendation": ""
        }


def suggest_recommendation_from_score(total_score):
    """Default recommendation mapping if LLM did not provide one."""
    if total_score >= 21:
        return "Full-fledged Case Study, Peer Review Publication"
    elif total_score >= 16:
        return "Full-fledged Case Study, In-house Publication"
    elif total_score >= 11:
        return "Caselet, In-house Publication"
    else:
        return "Requires major revision / Archive"

def consolidate_chunks(master_prompt, chunk_results):
    user_msg = "Combine these chunk-level JSON objects into a single coherent summary and evaluation:\n"
    for i, r in enumerate(chunk_results, 1):
        user_msg += f"Chunk_{i}: {json.dumps(r, ensure_ascii=False)}\n"
    user_msg += (
        "\nReturn final JSON with same keys and computed scores, applying scoring rules from the evaluation matrix. "
        "Ensure the JSON includes the field 'Recommendation' chosen from the exact allowed options in the master prompt."
    )
    messages = [
        {"role": "system", "content": "You are a consolidation expert at LBSNAA.\n" + master_prompt},
        {"role": "user", "content": user_msg},
    ]
    raw = chat_completion(messages)
    try:
        start, end = raw.find("{"), raw.rfind("}") + 1
        data = json.loads(raw[start:end])
    except Exception:
        logger.warning("⚠️ Consolidation JSON parse failed; using simple aggregate fallback.")
        # fallback aggregate
        data = {
            "Title": "", "Author": "", "100_Word_Summary": "",
            "Sector": "", "Sub_sector": "", "Sector_keywords": "",
            "Crosscutting_Functional_Tags": "",
            "Relevance": 0, "Analytical_depth": 0, "Replicability": 0,
            "Pedagogical_value": 0, "Document_quality": 0,
            "Recommendation": ""
        }
        for jr in chunk_results:
            for k, v in jr.items():
                if not v:
                    continue
                if k in ["Relevance", "Analytical_depth", "Replicability", "Pedagogical_value", "Document_quality"]:
                    data[k] = int(data.get(k, 0)) + int(v)
                else:
                    if not data.get(k):
                        data[k] = v
                    else:
                        # merge strings conservatively
                        if isinstance(v, str) and v not in data[k]:
                            data[k] = data[k] + " | " + v
        # average numeric fields
        n = max(1, len(chunk_results))
        for k in ["Relevance", "Analytical_depth", "Replicability", "Pedagogical_value", "Document_quality"]:
            data[k] = int(round(data[k] / n))
    # ensure Recommendation exists and is a valid choice; otherwise fallback
    valid_recs = {
        "Full-fledged Case Study, Peer Review Publication",
        "Full-fledged Case Study, In-house Publication",
        "Caselet, In-house Publication",
        "Requires minor editing and faculty mentoring, suitable for in-house publication",
        "Requires major revision / Archive"
    }
    rec = data.get("Recommendation", "")
    if rec not in valid_recs:
        # compute total from numeric components if available
        numeric_total = sum(int(data.get(k, 0)) for k in ["Relevance", "Analytical_depth", "Replicability", "Pedagogical_value", "Document_quality"])
        suggested = suggest_recommendation_from_score(numeric_total)
        data["Recommendation"] = suggested
    return data


# ----------------------------------------------------------
# PROCESS SINGLE FILE (MODIFICATION: Changed 'pdf_path' to 'file_path')
# ----------------------------------------------------------
def process_file(file_path, master_prompt, mapping):
    file_type = file_path.suffix.lower()
    text = ""
    
    # MODIFICATION: Dynamic text extraction based on file type
    if file_type == '.pdf':
        text = extract_text_from_pdf(file_path)
    elif file_type == '.docx':
        text = extract_text_from_docx(file_path)
    else:
        logger.error(f"❌ Unsupported file type: {file_path.name}. Skipping.")
        return None # Return None to skip processing

    if not text:
        logger.error(f"❌ No text extracted from {file_path.name}. Skipping.")
        return None
        
    chunks = chunk_text(text)
    logger.info(f"{file_path.name}: {len(chunks)} chunk(s).")

    chunk_results = [extract_from_chunk(master_prompt, c) for c in chunks]
    consolidated = consolidate_chunks(master_prompt, chunk_results)
    validated = validate_sector_output(consolidated, mapping)

    numeric_fields = [
        "Relevance", "Analytical_depth", "Replicability", "Pedagogical_value", "Document_quality",
    ]
    total = sum(int(validated.get(k, 0)) for k in numeric_fields)
    validated["Total_score"] = total
    if total >= 21:
        validated["Rating"] = "Excellent"
    elif total >= 16:
        validated["Rating"] = "Good"
    elif total >= 11:
        validated["Rating"] = "Fair"
    else:
        validated["Rating"] = "Unsuitable"
    validated["file_name"] = file_path.name
    return validated

# ----------------------------------------------------------
# CALIBRATION FUNCTION — Enforce 20–20 rule
# ----------------------------------------------------------
def apply_distribution_constraints(df):
    """
    Rebalances scores to enforce institutional 20–20 rule.
    Adds Total_score_before and Total_score_after columns.
    """
    if len(df) < 5 or "Total_score" not in df.columns:
        return df

    # Keep the original LLM total score
    df["Total_score_before"] = df["Total_score"].copy()

    # Sort descending by score
    df = df.sort_values("Total_score", ascending=False).reset_index(drop=True)
    n = len(df)
    top_cutoff = max(1, int(0.2 * n))
    bottom_cutoff = max(1, int(0.2 * n))

    # Quantile-based dynamic thresholds (optional refinement)
    high_threshold = df["Total_score"].quantile(0.8)
    low_threshold = df["Total_score"].quantile(0.2)

    # Apply 20% Excellent / 20% Unsuitable constraint
    df.loc[:top_cutoff - 1, "Rating"] = "Excellent"
    df.loc[:top_cutoff - 1, "Total_score"] = df.loc[:top_cutoff - 1, "Total_score"].clip(lower=max(21, high_threshold))

    df.loc[n - bottom_cutoff :, "Rating"] = "Unsuitable"
    df.loc[n - bottom_cutoff :, "Total_score"] = df.loc[n - bottom_cutoff :, "Total_score"].clip(upper=min(10, low_threshold))

    # Reassign middle group
    middle = df.loc[top_cutoff : n - bottom_cutoff - 1]
    df.loc[top_cutoff : n - bottom_cutoff - 1, "Rating"] = middle["Total_score"].apply(
        lambda s: "Good" if s >= 16 else "Fair"
    )

    # Rename new column to distinguish calibrated scores
    df.rename(columns={"Total_score": "Total_score_after"}, inplace=True)

    return df


# ----------------------------------------------------------
# MAIN (MODIFICATION: Updated file selection logic)
# ----------------------------------------------------------
def main(input_dir="dissertations", output_file="outputs/results.tsv"):
    master_prompt = load_prompts()
    mapping = load_sector_mapping()

    input_path = Path(input_dir)
    pdf_files = list(input_path.glob("*.pdf"))
    docx_files = list(input_path.glob("*.docx"))
    
    files = sorted(pdf_files + docx_files) # Combine and sort the list of files

    if not files:
        logger.error(f"No PDF or DOCX files found in {input_dir}")
        return

    results = []
    # MODIFICATION: Changed description to reflect both file types
    for i, file_path in enumerate(tqdm(files, desc="Processing Documents"), 1):
        try:
            r = process_file(file_path, master_prompt, mapping)
            
            if r is None:
                continue # Skip if file processing failed or was unsupported
            
            r["SN"] = i
            results.append(r)
            pd.DataFrame(results).to_csv(output_file, sep="\t", index=False)
        except Exception as e:
            logger.exception(f"❌ Failed: {file_path} ({e})")

    results_df = pd.DataFrame(results)

    # Apply calibration step
    results_df = apply_distribution_constraints(results_df)

    # Save calibrated output
    results_df.to_csv(output_file, sep="\t", index=False)

    logger.info(
        f"✅ Completed. 20–20 rule applied. Results with before/after scores saved to {output_file}"
    )


# ----------------------------------------------------------
# ENTRYPOINT
# ----------------------------------------------------------
if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="LBSNAA Dissertation Review Pipeline v2")
    parser.add_argument("--input_dir", default="dissertations", help="Folder with dissertation PDFs")
    parser.add_argument("--output_file", default="outputs/results.tsv", help="Output TSV file")
    args = parser.parse_args()
    main(args.input_dir, args.output_file)