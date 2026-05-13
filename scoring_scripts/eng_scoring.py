"""
eng_scoring.py — English ASR results scorer with word-level matching.

Processes model CSVs against a benchmark sentence list and writes per-participant
Excel workbooks with Exact and Homophone scoring sheets, plus a combined workbook
across all models.

Install
-------
    pip install cmudict openpyxl pandas

Usage
-----
    1. Set the path variables in the CONFIG section below.
    2. python eng_scoring.py

Input
-----
    Benchmark CSV  : one sentence per row, sentence text in column 0.
    Model CSVs     : columns [sentence_index, filename, ai_transcription].
                     Place each model's CSVs in a named subfolder under RESULTS_DIR.

Output
------
    One Excel workbook per model CSV (Exact + Homophone sheets).
    One combined workbook across all models (Exact + Homophone + Summary sheets).

Scoring
-------
    Exact     : case-insensitive word match, punctuation stripped.
    Homophone : CMU-phoneme-equivalent words also count as a match.
                Stress numbers are stripped (AH1 == AH0) for lenient matching.
                Words absent from CMUdict fall back to exact matching.
"""

import os
import re
import string
from collections import Counter, defaultdict

import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── CONFIG ────────────────────────────────────────────────────────────────────

BENCHMARK_CSV = "eng_sentence.csv"
RESULTS_DIR   = os.path.join("asr_results", "eng_results")
OUTPUT_DIR    = os.path.join(RESULTS_DIR, "excel_outputs")

MODEL_FOLDERS = [
    "whisper_large_v3_eng",
]

# 0-based column indices inside each model CSV
COL_INDEX    = 0
COL_FILENAME = 1
COL_AI_TEXT  = 2

# 0-based column index for the sentence text inside the benchmark CSV
COL_BENCHMARK = 0

# Number of var columns — set to the max word count in your benchmark sentences
N_VARS = 7

# ─────────────────────────────────────────────────────────────────────────────


# ── CMU Pronouncing Dictionary ────────────────────────────────────────────────

def load_cmu_homophones() -> tuple[dict, dict]:
    """
    Build word->phoneme and phoneme->word maps from CMUdict.
    Returns (word_to_phones, phones_to_words), both empty dicts if cmudict is unavailable.
    """
    try:
        import cmudict
        raw = cmudict.dict()
    except ImportError:
        print("WARNING: cmudict not installed. Run: pip install cmudict")
        print("         Homophone sheet will be skipped.")
        return {}, {}

    def strip_stress(phones):
        return tuple(re.sub(r"\d", "", p) for p in phones)

    word_to_phones  = defaultdict(set)
    phones_to_words = defaultdict(set)

    for word, pronunciations in raw.items():
        w = word.lower()
        for pron in pronunciations:
            key = strip_stress(pron)
            word_to_phones[w].add(key)
            phones_to_words[key].add(w)

    word_to_phones  = {w: frozenset(ps) for w, ps in word_to_phones.items()}
    phones_to_words = {ps: frozenset(ws) for ps, ws in phones_to_words.items()}

    print(f"CMUdict loaded: {len(word_to_phones)} words, "
          f"{len(phones_to_words)} unique phoneme sequences")
    return word_to_phones, phones_to_words


def get_homophones(word: str, word_to_phones: dict, phones_to_words: dict) -> frozenset:
    """Return all words sharing any pronunciation with the given word, including itself."""
    w = word.lower()
    if w not in word_to_phones:
        return frozenset([w])
    result = set()
    for phone_key in word_to_phones[w]:
        result |= phones_to_words.get(phone_key, set())
    return frozenset(result) if result else frozenset([w])


# ── Text normalisation ────────────────────────────────────────────────────────

def normalise(text: str) -> list:
    """Lowercase, strip punctuation, return list of words."""
    if not isinstance(text, str):
        return []
    text = text.lower()
    text = text.translate(str.maketrans("", "", string.punctuation))
    return text.split()


# ── Participant extraction ────────────────────────────────────────────────────

def extract_participant(filename: str) -> str:
    """Extract the participant ID prefix from a filename, falling back to the first token."""
    match = re.match(r"(SpARLab\w+?)[\W_]", filename, re.IGNORECASE)
    if match:
        return match.group(1)
    return re.split(r"[_.]", filename)[0]


# ── Core matching ─────────────────────────────────────────────────────────────

def _exact_counter(inferred_words: list) -> Counter:
    return Counter(inferred_words)


def _phonetic_counter(inferred_words: list,
                      word_to_phones: dict,
                      phones_to_words: dict) -> Counter:
    """Counter where each inferred word credits itself and all its homophones."""
    ctr = Counter()
    for w in inferred_words:
        for eq in get_homophones(w, word_to_phones, phones_to_words):
            ctr[eq] += 1
    return ctr


def match_words(benchmark_words: list, inferred_ctr: Counter) -> list:
    """
    Frequency-aware, order-independent word matching.
    Returns list of 1 (match) or 0 (mismatch) per benchmark word.
    """
    seen    = Counter()
    results = []
    for w in benchmark_words:
        seen[w] += 1
        results.append(1 if inferred_ctr[w] >= seen[w] else 0)
    return results


# ── Styles ────────────────────────────────────────────────────────────────────

MATCH_FILL  = PatternFill("solid", fgColor="C6EFCE")
MISS_FILL   = PatternFill("solid", fgColor="FFC7CE")
HEADER_FILL = PatternFill("solid", fgColor="4472C4")
VAR_HDR_E   = PatternFill("solid", fgColor="305496")
VAR_HDR_H   = PatternFill("solid", fgColor="2E75B6")

_thin  = Side(style="thin", color="AAAAAA")
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def _style(cell, fill=None, bold=False, align="center", wrap=True):
    cell.border    = BORDER
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if fill:
        cell.fill = fill
    if bold:
        cell.font = Font(bold=True)


def _hdr(cell, label, fill, font_color="FFFFFF"):
    cell.value     = label
    cell.fill      = fill
    cell.font      = Font(bold=True, color=font_color)
    cell.border    = BORDER
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


# ── Sheet writing ─────────────────────────────────────────────────────────────

FIXED_HEADERS = ["Participant", "Sentence #", "SentenceText", "AI Inferred", "NumWords"]
N_FIXED = len(FIXED_HEADERS)


def _write_headers(ws, var_fill):
    """Write the header row: fixed columns then var1..varN."""
    for col, label in enumerate(FIXED_HEADERS, 1):
        _hdr(ws.cell(1, col), label, HEADER_FILL)
    for i in range(N_VARS):
        _hdr(ws.cell(1, N_FIXED + 1 + i), f"var{i + 1}", var_fill)
        ws.column_dimensions[get_column_letter(N_FIXED + 1 + i)].width = 6
    for col, w in enumerate([14, 11, 40, 40, 10], 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"


def _write_row(ws, row_num: int, participant: str, sent_idx,
               benchmark_raw: str, ai_normalised: str,
               num_words: int, scores: list):
    """Write one data row; var cells beyond num_words are left blank."""
    fixed_vals = [participant, sent_idx, benchmark_raw, ai_normalised, num_words]
    for col, val in enumerate(fixed_vals, 1):
        _style(ws.cell(row_num, col, val),
               align="left" if col in (3, 4) else "center")

    for i in range(N_VARS):
        col  = N_FIXED + 1 + i
        cell = ws.cell(row_num, col)
        if i < len(scores):
            cell.value = scores[i]
            _style(cell, fill=MATCH_FILL if scores[i] == 1 else MISS_FILL, align="center")
        else:
            cell.border    = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[row_num].height = 20


# ── Per-CSV processor ─────────────────────────────────────────────────────────

def process_one_csv(ai_csv_path: str, bench_df: pd.DataFrame,
                    out_xlsx_path: str,
                    word_to_phones: dict, phones_to_words: dict) -> list:
    """
    Build one Excel workbook (Exact + Homophone sheets) for a single model CSV.
    Returns a list of summary dicts for use in the combined workbook.
    """
    ai_df = pd.read_csv(ai_csv_path, header=0, encoding="utf-8-sig")
    ai_df.columns = range(len(ai_df.columns))

    n_rows = min(len(ai_df), len(bench_df))
    if n_rows == 0:
        print(f"  WARNING: No rows in {os.path.basename(ai_csv_path)}")
        return []

    has_homo = bool(word_to_phones)

    wb       = openpyxl.Workbook()
    ws_exact = wb.active
    ws_exact.title = "Exact"
    _write_headers(ws_exact, VAR_HDR_E)

    if has_homo:
        ws_homo = wb.create_sheet("Homophone")
        _write_headers(ws_homo, VAR_HDR_H)

    summary = []
    for row_i in range(n_rows):
        sent_idx      = ai_df.iloc[row_i, COL_INDEX]
        fname         = str(ai_df.iloc[row_i, COL_FILENAME])
        ai_raw        = str(ai_df.iloc[row_i, COL_AI_TEXT])
        benchmark_raw = str(bench_df.iloc[row_i, COL_BENCHMARK])
        participant   = extract_participant(fname)

        bench_words    = normalise(benchmark_raw)
        inferred_words = normalise(ai_raw)
        ai_display     = " ".join(inferred_words)
        num_words      = len(bench_words)

        exact_ctr    = _exact_counter(inferred_words)
        exact_scores = match_words(bench_words, exact_ctr)

        row_num = row_i + 2
        _write_row(ws_exact, row_num, participant, sent_idx,
                   benchmark_raw, ai_display, num_words, exact_scores)

        if has_homo:
            homo_ctr    = _phonetic_counter(inferred_words, word_to_phones, phones_to_words)
            homo_scores = match_words(bench_words, homo_ctr)
            _write_row(ws_homo, row_num, participant, sent_idx,
                       benchmark_raw, ai_display, num_words, homo_scores)
        else:
            homo_scores = []

        e_match = sum(exact_scores)
        h_match = sum(homo_scores) if homo_scores else 0
        e_acc   = round(e_match / num_words, 4) if num_words else 0.0
        h_acc   = round(h_match / num_words, 4) if num_words else 0.0

        additional = [bench_words[i] for i in range(num_words)
                      if i < len(exact_scores) and i < len(homo_scores)
                      and exact_scores[i] == 0 and homo_scores[i] == 1]

        summary.append({
            "participant":              participant,
            "sentence_index":           sent_idx,
            "benchmark":                benchmark_raw,
            "ai_display":               ai_display,
            "num_words":                num_words,
            "exact_scores":             exact_scores,
            "homo_scores":              homo_scores,
            "exact_match":              e_match,
            "exact_mismatch":           num_words - e_match,
            "exact_accuracy":           e_acc,
            "homo_match":               h_match,
            "homo_mismatch":            num_words - h_match,
            "homo_accuracy":            h_acc,
            "additional_matched_words": " ".join(additional),
            "extra_matches":            h_match - e_match,
            "accuracy_gain":            round(h_acc - e_acc, 4),
        })

    os.makedirs(os.path.dirname(out_xlsx_path), exist_ok=True)
    wb.save(out_xlsx_path)
    print(f"  Saved: {os.path.basename(out_xlsx_path)}")
    return summary


# ── Combined workbook ─────────────────────────────────────────────────────────

def _write_combined_sheet(ws, all_rows: list, sheet_name: str, var_fill):
    """Write all rows into a combined sheet."""
    _write_headers(ws, var_fill)
    for row_num, r in enumerate(all_rows, 2):
        scores = r["exact_scores"] if sheet_name == "Exact" else r["homo_scores"]
        _write_row(ws, row_num,
                   r["participant"], r["sentence_index"],
                   r["benchmark"],   r["ai_display"],
                   r["num_words"],   scores)
    ws.freeze_panes = "A2"


def build_combined_workbook(all_results: dict, out_path: str, has_homo: bool):
    """
    Build a combined workbook across all models with Exact, Homophone, and Summary sheets.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    all_rows = []
    for model_name, csv_dict in all_results.items():
        for csv_stem, rows in csv_dict.items():
            for r in rows:
                all_rows.append({**r, "model": model_name, "csv_file": csv_stem})

    ws_exact = wb.create_sheet("Exact")
    _write_combined_sheet(ws_exact, all_rows, "Exact", VAR_HDR_E)

    if has_homo:
        ws_homo = wb.create_sheet("Homophone")
        _write_combined_sheet(ws_homo, all_rows, "Homophone", VAR_HDR_H)

    ws_sum = wb.create_sheet("Summary")
    sum_headers = ["Model", "CSV File", "Participant", "Sentence #",
                   "SentenceText", "AI Inferred", "NumWords",
                   "Exact Match", "Exact Mismatch", "Exact Accuracy"]
    if has_homo:
        sum_headers += ["Homo Match", "Homo Mismatch", "Homo Accuracy",
                        "Additional Matched Words", "Extra Matches", "Accuracy Gain"]

    sum_widths = [22, 22, 14, 11, 40, 40, 10, 11, 13, 13]
    if has_homo:
        sum_widths += [11, 13, 13, 35, 13, 13]

    for col, h in enumerate(sum_headers, 1):
        _hdr(ws_sum.cell(1, col), h, HEADER_FILL)
    ws_sum.row_dimensions[1].height = 28

    for row_num, r in enumerate(all_rows, 2):
        base_vals = [
            r["model"],          r["csv_file"],
            r["participant"],    r["sentence_index"],
            r["benchmark"],      r["ai_display"],
            r["num_words"],
            r["exact_match"],    r["exact_mismatch"],  r["exact_accuracy"],
        ]
        homo_vals = ([
            r["homo_match"],    r["homo_mismatch"],   r["homo_accuracy"],
            r["additional_matched_words"],
            r["extra_matches"], r["accuracy_gain"],
        ] if has_homo else [])

        for col, val in enumerate(base_vals + homo_vals, 1):
            cell = ws_sum.cell(row_num, col, val)
            _style(cell, align="left" if col in (5, 6, 14) else "center")

        pct_cols = [10] + ([13, 16] if has_homo else [])
        for pc in pct_cols:
            ws_sum.cell(row_num, pc).number_format = "0.00%"

        ws_sum.row_dimensions[row_num].height = 18

    for col, w in enumerate(sum_widths, 1):
        ws_sum.column_dimensions[get_column_letter(col)].width = w
    ws_sum.freeze_panes = "A2"

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)
    print(f"\nCombined workbook saved: {out_path}")


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    if not os.path.exists(BENCHMARK_CSV):
        raise FileNotFoundError(f"Benchmark CSV not found: {BENCHMARK_CSV}")

    bench_df = pd.read_csv(BENCHMARK_CSV, header=0, encoding="utf-8-sig")
    bench_df.columns = range(len(bench_df.columns))
    print(f"Benchmark loaded: {len(bench_df)} sentences\n")

    word_to_phones, phones_to_words = load_cmu_homophones()
    has_homo = bool(word_to_phones)

    all_results = {}

    for model_folder in MODEL_FOLDERS:
        model_dir = os.path.join(RESULTS_DIR, model_folder)
        if not os.path.isdir(model_dir):
            print(f"WARNING: Folder not found, skipping: {model_dir}")
            continue

        print(f"Processing model: {model_folder}")
        model_out_dir = os.path.join(OUTPUT_DIR, model_folder)
        ai_csvs       = sorted(f for f in os.listdir(model_dir) if f.endswith(".csv"))
        all_results[model_folder] = {}

        for ai_file in ai_csvs:
            ai_path  = os.path.join(model_dir, ai_file)
            csv_stem = os.path.splitext(ai_file)[0]
            out_xlsx = os.path.join(model_out_dir, f"{csv_stem}_results.xlsx")

            summary = process_one_csv(ai_path, bench_df, out_xlsx,
                                      word_to_phones, phones_to_words)
            all_results[model_folder][csv_stem] = summary

        print()

    combined_path = os.path.join(OUTPUT_DIR, "COMBINED_all_models.xlsx")
    build_combined_workbook(all_results, combined_path, has_homo)
    print("\nAll done.")


if __name__ == "__main__":
    main()