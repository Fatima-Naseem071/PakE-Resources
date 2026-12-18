"""
Pakistani English (PakE) Grapheme-to-Phoneme Conversion
=======================================================

Converts English text into a Pakistani English IPA transcription.

Pipeline (lexicon first):
    1. Text cleaning: invisible characters removed, Unicode NFC applied,
       abbreviations expanded (Dr., Mr., Mrs., St., Rs. and others).
    2. Each token is routed in this order:
           lexicon -> Roman numeral list marker -> alphanumeric split
           -> integer -> eSpeak NG fallback
    3. eSpeak NG output receives the eight PakE phonemic collapses.
       Lexicon entries are used as written and receive no collapses.
    4. Stress marks are removed from the final transcription.

eSpeak NG is called as an external program through subprocess.

Requirements
------------
    eSpeak NG installed (https://github.com/espeak-ng/espeak-ng)
    pip install num2words

Usage
-----
    python pake_g2p.py --lexicon pake_lexicon.txt --text "Lahore hosted the meeting."
    python pake_g2p.py --lexicon pake_lexicon.txt --input sentences.txt --output ipa.txt
    python pake_g2p.py --lexicon pake_lexicon.txt --input sentences.txt --voice en-us

The lexicon is a UTF-8 text file with one entry per line: word<TAB>IPA.
An input file has one sentence per line; the output has one transcription
per line, in the same order.
"""

import argparse
import os
import re
import shutil
import subprocess
import sys
import unicodedata

from num2words import num2words

WINDOWS_ESPEAK_PATH = r"C:\Program Files\eSpeak NG\espeak-ng.exe"
ESPEAK_PATH = (
    shutil.which("espeak-ng")
    or (WINDOWS_ESPEAK_PATH if os.path.exists(WINDOWS_ESPEAK_PATH) else "espeak-ng")
)

STRESS_MARKS = ("\u02C8", "\u02CC")


# --------------------------------------------------------------------------- #
# eSpeak
# --------------------------------------------------------------------------- #

def g2p(text, voice="en-gb"):
    """Phonemise text with eSpeak NG. Returns an empty string on failure."""
    try:
        result = subprocess.run(
            [ESPEAK_PATH, "-q", "--ipa=3", "-v", voice],
            input=text,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            encoding="utf-8",
        )
        if result.returncode != 0:
            print(
                f"  [WARN] espeak {voice} failed on {text!r}: "
                f"{result.stderr.strip()}",
                file=sys.stderr,
            )
            return ""
        return unicodedata.normalize("NFC", " ".join(result.stdout.split()))
    except Exception as exc:
        print(f"  [WARN] espeak {voice} failed on {text!r}: {exc}", file=sys.stderr)
        return ""


# --------------------------------------------------------------------------- #
# Finalised Pakistani-English phonemic collapses
# --------------------------------------------------------------------------- #

# Consonant symbols that can precede a word-final vowel in eSpeak output,
# including the dental (U+032A) and aspiration (U+02B0) diacritics that end
# multi-character consonants such as t̪ and t̪ʰ.
_FINAL_CONSONANT = (
    "[pbtdkɡgmnŋfvszʃʒhjlɹrɾʈɖɽxɣʋθð"
    "\u032A\u02B0]"
)


def apply_pake_collapses(ipa):
    """Apply collapses ONLY to eSpeak output, never to lexicon entries.

    The eight PakE phonemic collapses (paper, Section 2.3 and Table 1):
        t      -> ʈ        (no plain alveolar /t/ in PakE)
        d      -> ɖ        (no plain alveolar /d/ in PakE)
        θ      -> t̪ʰ       (dental fricative collapse)
        ð      -> d̪        (dental fricative collapse)
        w      -> v        (labial approximant collapse)
        eɪ     -> eː       (diphthong monophthongisation)
        oʊ, əʊ -> oː       (diphthong monophthongisation)
        word-final ə, i after a consonant -> ɑː, iː   (final vowel lengthening)
    əɪ is also mapped to eː.

    The t->ʈ and d->ɖ rules use a negative lookahead so they do NOT fire on
    t̪/t̪ʰ/tʃ/tʃʰ or d̪/d̪ʰ/dʒ/dʒʰ (dental, aspirated-dental, and affricate
    forms are left untouched, including both the tie-bar t͡ʃ/d͡ʒ notation
    and eSpeak's zero-width-joiner t‍ʃ/d‍ʒ notation, since ZWJ is stripped
    on the first line before these rules run).
    """
    ipa = ipa.replace("\u200d", "")  # zero-width joiner (must run first)
    ipa = ipa.replace("e\u026A", "e\u02D0").replace("\u0259\u026A", "e\u02D0")
    ipa = ipa.replace("o\u028A", "o\u02D0").replace("\u0259\u028A", "o\u02D0")
    ipa = ipa.replace("\u03B8", "t\u032A\u02B0")
    ipa = ipa.replace("\u00F0", "d\u032A")
    ipa = ipa.replace("w", "v")
    ipa = re.sub(r"t(?![\u032A\u0283\u0361])", "\u0288", ipa)  # t -> ʈ
    ipa = re.sub(r"d(?![\u032A\u0292\u0361])", "\u0256", ipa)  # d -> ɖ
    # Word-final short vowel after a consonant is lengthened: ə -> ɑː, i -> iː
    ipa = re.sub(
        r"(%s[\u02C8\u02CC]?)\u0259(?=\s|$)" % _FINAL_CONSONANT,
        "\\1\u0251\u02D0", ipa,
    )
    ipa = re.sub(
        r"(%s[\u02C8\u02CC]?)i(?![\u02D0\u0303])(?=\s|$)" % _FINAL_CONSONANT,
        "\\1i\u02D0", ipa,
    )
    return unicodedata.normalize("NFC", ipa)


# --------------------------------------------------------------------------- #
# Routing
# --------------------------------------------------------------------------- #

ABBREVIATIONS = {
    "mrs": "misess", "mr": "mister", "dr": "doctor", "co": "company",
    "jr": "junior", "maj": "major", "gen": "general", "drs": "doctors",
    "rev": "reverend", "lt": "lieutenant", "hon": "honorable",
    "sgt": "sergeant", "capt": "captain", "esq": "esquire",
    "ltd": "limited", "col": "colonel", "ft": "fort", "rs": "rupees",
    "st": "street",
}

ROMAN_NUMERALS = {
    "i": "one", "ii": "two", "iii": "three", "iv": "four", "v": "five",
    "vi": "six", "vii": "seven", "viii": "eight", "ix": "nine", "x": "ten",
}

PUNCTUATION = set(";:,.!?\u00A1\u00BF\u2014\u2026\"\u00AB\u00BB\u201C\u201D")

_TOKEN_RE = re.compile(r"\([ivx]+\)|\w+|[^\w\s]", re.IGNORECASE)
_PAREN_ROMAN_RE = re.compile(
    r"^\((i|ii|iii|iv|v|vi|vii|viii|ix|x)\)$", re.IGNORECASE
)
_ALNUM_RE = re.compile(r"^(?=.*\d)(?=.*[^\W\d_])\w+$")
_ALNUM_SPLIT_RE = re.compile(r"\d+|[^\W\d_]+")
_INVISIBLE_RE = re.compile("[\u200b\u200c\u200d\u2060\ufeff\u00ad]")
_INTEGER_RE = re.compile(r"^\d+$")
_WORD_RE = re.compile(r"\w+")
_ABBREV_RE = {
    k: re.compile(r"\b%s\." % re.escape(k), re.IGNORECASE)
    for k in ABBREVIATIONS
}


def normalise_text(text):
    """Remove invisible formatting characters and apply Unicode NFC."""
    return unicodedata.normalize("NFC", _INVISIBLE_RE.sub("", text))


def expand_abbreviations(text):
    for key, pattern in _ABBREV_RE.items():
        text = pattern.sub(ABBREVIATIONS[key], text)
    return text


def analyze_token(token, lexicon, fallback_voice="en-gb"):
    """
    Route one token:

        lexicon -> roman -> alphanumeric -> integer -> eSpeak fallback

    Alphanumeric tokens are split at every letter/digit boundary (COVID19 ->
    COVID + 19; 19th -> 19 + th) and each segment is routed independently.

    Every eSpeak fallback uses the requested pipeline voice. This means
    Pipeline + EN-US and Pipeline + EN-GB differ only in their fallback voice;
    lexicon entries remain identical between the two variants.
    """
    lower = token.lower()

    if lower in lexicon:
        return lexicon[lower]

    roman = _PAREN_ROMAN_RE.match(token)
    if roman:
        return apply_pake_collapses(
            g2p(ROMAN_NUMERALS[roman.group(1).lower()], fallback_voice)
        )

    if _ALNUM_RE.match(lower):
        segments = _ALNUM_SPLIT_RE.findall(lower)
        parts = [
            analyze_token(segment, lexicon, fallback_voice)
            for segment in segments
        ]
        return " ".join(p for p in parts if p).strip()

    if _INTEGER_RE.match(lower):
        return apply_pake_collapses(
            g2p(num2words(int(lower)), fallback_voice)
        )

    if _WORD_RE.match(lower):
        return apply_pake_collapses(g2p(lower, fallback_voice))

    if token in PUNCTUATION:
        return token

    return ""


def pipeline_sentence(sentence, lexicon, fallback_voice="en-gb"):
    """
    Run the proposed pipeline.

    The pipeline is lexicon-first. OOV words, numeric expansions, and Roman
    numeral expansions use the selected eSpeak fallback voice.
    """
    normalised = expand_abbreviations(normalise_text(sentence))
    tokens = _TOKEN_RE.findall(normalised)

    parts = [
        analyze_token(tok, lexicon, fallback_voice)
        for tok in tokens
    ]

    return " ".join(p for p in parts if p).strip()




# --------------------------------------------------------------------------- #
# Lexicon and public interface
# --------------------------------------------------------------------------- #

def load_lexicon(path):
    lexicon = {}
    with open(path, "r", encoding="utf-8") as fh:
        for line in fh:
            if "\t" not in line:
                continue
            word, ipa = line.rstrip("\n").split("\t", 1)
            word = unicodedata.normalize("NFC", word.strip().lower())
            lexicon[word] = unicodedata.normalize("NFC", ipa.strip())
    return lexicon



def remove_stress(ipa):
    for mark in STRESS_MARKS:
        ipa = ipa.replace(mark, "")
    return ipa


def transcribe(sentence, lexicon, voice="en-gb"):
    """Return the PakE IPA transcription of one sentence, without stress marks."""
    return remove_stress(pipeline_sentence(sentence, lexicon, voice))


def main():
    global ESPEAK_PATH
    ap = argparse.ArgumentParser(description="Pakistani English G2P: English text to IPA.")
    ap.add_argument("--lexicon", required=True, help="Lexicon file (word<TAB>IPA)")
    group = ap.add_mutually_exclusive_group(required=True)
    group.add_argument("--text", help="A sentence to transcribe")
    group.add_argument("--input", help="Text file with one sentence per line")
    ap.add_argument("--output", help="Output file (default: print to screen)")
    ap.add_argument("--voice", default="en-gb", choices=["en-gb", "en-us"],
                    help="eSpeak NG fallback voice (default: en-gb)")
    ap.add_argument("--espeak", default=None, help="Path to the espeak-ng program")
    args = ap.parse_args()

    if args.espeak:
        ESPEAK_PATH = args.espeak

    lexicon = load_lexicon(args.lexicon)
    if args.text is not None:
        sentences = [args.text]
    else:
        with open(args.input, "r", encoding="utf-8") as fh:
            sentences = [line.rstrip("\n") for line in fh]

    lines = [transcribe(s, lexicon, args.voice) if s.strip() else "" for s in sentences]

    if args.output:
        with open(args.output, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n")
    else:
        print("\n".join(lines))


if __name__ == "__main__":
    main()
