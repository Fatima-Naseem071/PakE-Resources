"""
Phoneme Error Rate (PER) and Out-of-Inventory (OOI) Rate
========================================================

Scores the Pakistani English (PakE) G2P evaluation set. The workbook holds
55 sentences with four system outputs and a linguist reference:

    E  eSpeak en-us output
    F  eSpeak en-gb output
    G  Pipeline output with en-us fallback   (Pipe+us)
    H  Pipeline output with en-gb fallback   (Pipe+gb)
    I  Reference IPA (Linguist)

The script reads these columns directly and does not run G2P.

PER: each IPA string is tokenised by greedy longest match over the phone
inventory below, after Unicode NFC normalisation and removal of spaces,
zero-width joiners and stress marks. PER is the total edit distance between
hypothesis and reference phone sequences divided by the total number of
reference phones, over all sentences.

OOI: the proportion of output phone tokens that fall outside the 74-phone
PakE inventory (paper, Section 2), with the long vowel æː added.
Punctuation and stress marks are not counted as phones.

Requirements
------------
    pip install openpyxl editdistance

Usage
-----
    python pake_evaluate.py --excel PakE_G2P_Evaluation_Set.xlsx
    python pake_evaluate.py --excel PakE_G2P_Evaluation_Set.xlsx --csv per_sentence_scores.csv
"""

import argparse
import csv
import unicodedata

import editdistance
import openpyxl

COL_ID, COL_SENT = 2, 3
SYSTEMS = [
    ("enus", "eSpeak en-us", 5),
    ("engb", "eSpeak en-gb", 6),
    ("pipe_us", "Pipe+us", 7),
    ("pipe_gb", "Pipe+gb", 8),
]
COL_REF = 9

STRESS_MARKS = ("\u02C8", "\u02CC")
PUNCTUATION = set(";:,.!?\u2014\u2026")


# --------------------------------------------------------------------------- #
# PER phone inventory, longest first for greedy tokenisation
# --------------------------------------------------------------------------- #

PHONEME_INVENTORY = sorted([
    # Pakistani English additional phones
    "t\u032A\u02B0", "d\u032A\u02B0", "\u0256\u02B0", "\u027D\u02B0",
    "\u0288\u02B0",
    "t\u032A", "d\u032A",
    "p\u02B0", "b\u02B0", "k\u02B0", "\u0261\u02B0",
    "t\u0283\u02B0", "d\u0292\u02B0",
    "m\u02B0", "n\u02B0", "l\u02B0", "r\u02B0", "j\u02B0",
    # Nasalised vowels
    "\u0251\u0303\u02D0", "e\u0303\u02D0", "i\u0303\u02D0",
    "o\u0303\u02D0", "u\u0303\u02D0", "\u0254\u0303\u02D0", "\u00E6\u0303\u02D0",
    "\u026A\u0303", "\u028A\u0303", "\u0259\u0303",
    # Long monophthongs (including collapse targets)
    "\u0251\u02D0", "i\u02D0", "u\u02D0", "\u025C\u02D0",
    "e\u02D0", "o\u02D0", "\u0254\u02D0", "\u00E6\u02D0",
    # Remaining diphthongs
    "a\u026A", "\u0251\u026A", "a\u028A", "\u0251\u028A", "\u0254\u026A",
    # Affricates / postalveolars
    "t\u0283", "d\u0292", "\u0283", "\u0292", "\u014B",
    # Pakistani English consonants
    "\u027D", "\u0256", "\u0288", "q", "\u0294", "x", "\u0263",
    # Single-character phones
    "p", "b", "k", "\u0261", "m", "n",
    "f", "v", "s", "z", "h", "\u0279", "r", "j", "l", "\u027E", "\u028B",
    # Vowels
    "\u026A", "\u028A", "\u0259", "\u028C", "\u025B", "\u00E6", "\u0254", "\u0252",
    "\u0250", "\u0268", "\u1D7B", "\u025A", "\u025D",
    # Length mark & punctuation
    "\u02D0",
    ";", ":", ",", ".", "!", "?", "\u2014", "\u2026",
], key=len, reverse=True)



# --------------------------------------------------------------------------- #
# OOI: the 74-phone PakE inventory (paper, Section 2), with æː added
# --------------------------------------------------------------------------- #

PAKE_INVENTORY = set(unicodedata.normalize("NFC", p) for p in """
p b k ɡ m n ŋ f v s z ʃ ʒ h tʃ dʒ j l ɹ r ɾ
ɪ ʊ ə ʌ ɛ æ ɔ ɒ ɑː iː uː ɜː ɔː ɐ aɪ ɑɪ aʊ ɑʊ ɔɪ
t̪ d̪ t̪ʰ d̪ʰ ɽ ɖ ʈ ʈʰ ɖʰ ɽʰ x ɣ pʰ bʰ kʰ ɡʰ tʃʰ dʒʰ mʰ nʰ lʰ rʰ jʰ
ɑ̃ː ẽː ĩː õː ũː ɔ̃ː æ̃ː ɪ̃ ʊ̃ ə̃ ʋ eː oː
æː
""".split())
# aɪ/ɑɪ and aʊ/ɑʊ are alternative notations of the same two diphthongs.

# Longest-first segmentation list: the inventory plus symbols espeak emits
# that the inventory excludes (collapsed phones, r-coloured vowels, reduced
# and glottal symbols, the collapsed diphthongs eɪ, oʊ, əʊ), so each
# multi-character unit is counted as one phone.
EXCLUDED_SYMBOLS = {
    "t", "d", "θ", "ð", "w", "q", "ʔ", "ɚ", "ɝ", "ᵻ", "ɨ", "i",
    "eɪ", "oʊ", "əʊ", "ː",
}
OOI_SEGMENT_LIST = sorted(
    PAKE_INVENTORY | EXCLUDED_SYMBOLS,
    key=len, reverse=True,
)



# --------------------------------------------------------------------------- #
# Tokenisation and metrics
# --------------------------------------------------------------------------- #

def tokenize_ipa(ipa_string, inventory):
    """Greedy longest-match IPA tokenisation. Unknown characters are kept as-is."""
    tokens, i = [], 0
    s = unicodedata.normalize("NFC", ipa_string or "")
    s = s.replace(" ", "").replace("\u200d", "")
    for mark in STRESS_MARKS:
        s = s.replace(mark, "")
    while i < len(s):
        for phone in inventory:
            if s.startswith(phone, i):
                tokens.append(phone)
                i += len(phone)
                break
        else:
            tokens.append(s[i])
            i += 1
    return tokens


def per_counts(reference_ipa, hypothesis_ipa):
    """Return (n_errors, n_reference_phones)."""
    ref = tokenize_ipa(reference_ipa, PHONEME_INVENTORY)
    hyp = tokenize_ipa(hypothesis_ipa, PHONEME_INVENTORY)
    return editdistance.eval(ref, hyp), len(ref)


def ooi_counts(ipa_string):
    """Return (n_out_of_inventory, n_phone_tokens, out_of_inventory_symbols)."""
    tokens = [t for t in tokenize_ipa(ipa_string, OOI_SEGMENT_LIST) if t not in PUNCTUATION]
    bad = [t for t in tokens if t not in PAKE_INVENTORY]
    return len(bad), len(tokens), bad


# --------------------------------------------------------------------------- #
# Workbook
# --------------------------------------------------------------------------- #

def read_sheet(excel_path, sheet_name=None):
    """Return one dict per sentence row; section heading rows are skipped."""
    wb = openpyxl.load_workbook(excel_path, read_only=True)
    ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]

    def cell(row, col):
        value = row[col - 1] if len(row) >= col else None
        return str(value).strip() if value is not None else ""

    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        sent_id, ref = cell(row, COL_ID), cell(row, COL_REF)
        if not sent_id or not ref:
            continue
        item = {"id": sent_id, "sentence": cell(row, COL_SENT), "ref": ref}
        for key, _, col in SYSTEMS:
            item[key] = cell(row, col)
        rows.append(item)
    return rows


def evaluate(excel_path, sheet_name=None, csv_path=None):
    rows = read_sheet(excel_path, sheet_name)
    per_tot = {key: [0, 0] for key, _, _ in SYSTEMS}
    ooi_tot = {key: [0, 0] for key in ["ref"] + [k for k, _, _ in SYSTEMS]}
    csv_rows = []

    for r in rows:
        out = {"id": r["id"], "sentence": r["sentence"]}
        bad, tok, _ = ooi_counts(r["ref"])
        ooi_tot["ref"][0] += bad
        ooi_tot["ref"][1] += tok
        for key, _, _ in SYSTEMS:
            err, n = per_counts(r["ref"], r[key])
            per_tot[key][0] += err
            per_tot[key][1] += n
            bad, tok, _ = ooi_counts(r[key])
            ooi_tot[key][0] += bad
            ooi_tot[key][1] += tok
            out[f"{key}_per"] = round(100 * err / n, 2) if n else ""
            out[f"{key}_ooi"] = round(100 * bad / tok, 2) if tok else ""
        csv_rows.append(out)

    n_ref = per_tot[SYSTEMS[0][0]][1]
    print(f"Sentences: {len(rows)}   Reference phones: {n_ref}\n")
    print(f"{'System':<16}{'PER %':>8}{'OOI %':>8}")
    print("-" * 32)
    rate = lambda a, b: 100 * a / b if b else 0.0
    print(f"{'Reference':<16}{'':>8}{rate(*ooi_tot['ref']):>8.1f}")
    for key, label, _ in SYSTEMS:
        print(f"{label:<16}{rate(*per_tot[key]):>8.1f}{rate(*ooi_tot[key]):>8.1f}")

    if csv_path:
        fields = ["id", "sentence"] + [f"{k}_{m}" for k, _, _ in SYSTEMS for m in ("per", "ooi")]
        with open(csv_path, "w", newline="", encoding="utf-8-sig") as fh:
            writer = csv.DictWriter(fh, fieldnames=fields)
            writer.writeheader()
            writer.writerows(csv_rows)
        print(f"\nPer-sentence scores written to {csv_path}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="PER and OOI for the PakE G2P evaluation set.")
    ap.add_argument("--excel", required=True, help="Evaluation workbook (.xlsx)")
    ap.add_argument("--sheet", default=None, help="Sheet name (default: first sheet)")
    ap.add_argument("--csv", default=None, help="Optional per-sentence output CSV")
    args = ap.parse_args()
    evaluate(args.excel, args.sheet, args.csv)
