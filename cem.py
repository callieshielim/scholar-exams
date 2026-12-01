#!/usr/bin/env python3
"""
Upload CEM questions to admin.11plusonline.co.uk

Usage:
    python cem.py [--dry-run] [--no-submit] [--start N] [--end N]

    --dry-run    Parse + preflight only, no browser.
    --no-submit  Fill the form for each question but DO NOT click Finish
                 (screenshots each to TEMP; safe for testing form fills).
    --start/--end  Upload only questions whose number is in the range.

Only change TOPIC and DOCX_PATH below per paper (same idea as cat4.py).

Supported CEM topics (key into TOPIC):
    "Comprehension"       -> COMPREHENSION.docx
    "General Maths"       -> MATHS_1.docx
    "Data Problems"       -> MATHS_1_DATA.docx
    "Shuffled Sentences"  -> SHUFFLED SENTENCES.docx
    "Missing Words"       -> MISSINGWORDS.docx
    "Pictures"            -> PICTURES.docx  (matrix image split into question
                             image + answer images; 5 options -> 4, see
                             parse_pictures)
    "Anagrams"            -> ANAGRAMS.docx  (sentence with one scrambled word
                             in CAPITALS; typed answer)
    "Multiple Meanings"   -> MULTIPLEMEANINGS.docx  (two sentences share one
                             missing word; typed answer, see
                             parse_multiple_meanings)
    "Selected Letters"    -> SELECTEDLETTERS.docx   (source word + clue ->
                             drag-and-drop letters, see parse_selected_letters)
    "Letter Connections"  -> LETTERCONNECTIONS.docx (letter-pair analogy ->
                             typed pair, see parse_letter_connections)
"""

import asyncio
import argparse
import base64
import os
import re
import sys
import zipfile
import random
import io
import contextlib
from collections import Counter
import docx
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.ns import qn
from playwright.async_api import async_playwright

# Force UTF-8 console output so unicode in the papers (→ “ ” – etc.) can't crash
# prints on Windows' default cp1252 console.
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


# ── User config — only change these two lines per paper ──────────────────────
TOPIC     = "Letter Connections"   # "Comprehension" | "Multiple Meanings" | "General Maths" | "Data Problems" | "Shuffled Sentences" | "Missing Words" | "Pictures" | "Anagrams" | "Selected Letters" | "Letter Connections"
DOCX_PATH = r"C:\Users\angel\Documents\Exceptional Academics\CEM\SET 5\LETTERCONNECTIONS.docx"
# ─────────────────────────────────────────────────────────────────────────────

print(DOCX_PATH)
print(os.path.exists(DOCX_PATH))

# ── Delay between uploads (seconds) — set both to 0 to disable ───────────────
DELAY_MIN = 20
DELAY_MAX = 45
# ─────────────────────────────────────────────────────────────────────────────

LOGIN_URL = "https://admin.11plusonline.co.uk/login"
ADD_URL   = "https://admin.11plusonline.co.uk/question-bank/question/add"
EMAIL     = "admin1@11plusonline.co.uk"
PASSWORD  = "password1"
IMG_DIR   = os.path.join(os.environ.get("TEMP", "/tmp"), "cem_upload_images")
SHOT_DIR  = os.path.join(os.environ.get("TEMP", "/tmp"), "cem_shots")

TEST_TYPE  = "CEM"
DIFFICULTY = "easy"
LETTERS4   = ["A", "B", "C", "D"]

# ── CEM map: TOPIC -> paper-level config ─────────────────────────────────────
# content:
#   "comprehension" : passage + 4 text answer options (docx has 5 -> shifted to 4)
#   "maths_text"    : typed numeric answer (General Maths, no images)
#   "maths_data"    : typed numeric answer + optional image (Data Problems)
#   "shuffled"      : string-array answer options (unlimited), correct = redundant word
#   "missing_words" : cloze passage; each blank = a word wrapped in <u>..</u> (CEM3)
#   "multiple_meanings" : two sentences share one missing word; typed answer
#   "letter_connections": letter-pair analogy; typed answer is the answer pair
# layout_card       : which Layout-Type card to click (0-based). Card 0 is correct
#                     for every supported CEM subject.
# expl_editor       : index of the rich-text editor used for Explanation Text
#                     (comprehension/maths/missing_words have a body editor at 0, so
#                      expl is 1; shuffled has no body editor, so expl is 0).
CEM_MAP = {
    "Comprehension": {"subject": "Comprehension", "content": "comprehension",
                      "expected": 15, "has_images": False, "layout_card": 0,
                      "expl_editor": 1},
    "Multiple Meanings": {"subject": "Multiple Meanings", "content": "multiple_meanings",
                      "expected": 21, "has_images": False, "layout_card": 0,
                      "expl_editor": 1},
    # Site layout CEM8: editor 0 = Question, input correctAnswer, editor 1 =
    # Explanation. The paper's A-E options are only used to turn the printed
    # answer letter into the pair that goes in the typed Correct Answer box.
    "Letter Connections": {"subject": "Letter Connections", "content": "letter_connections",
                      "expected": 21, "has_images": False, "layout_card": 0,
                      "expl_editor": 1},
    # Site layout CEM10: Passage Text (content.text) = the clue,
    # Question (content.questionText) = the source word (draggable tiles).
    # Correct Answer field, Explanation at 2.
    "Selected Letters": {"subject": "Selected Letters", "content": "selected_letters",
                      "expected": 21, "has_images": False, "layout_card": 0,
                      "expl_editor": 2},
    "General Maths": {"subject": "General Maths", "content": "maths_text",
                      "expected": 30, "has_images": False, "layout_card": 0,
                      "expl_editor": 1},
    "Data Problems": {"subject": "Data Problems", "content": "maths_data",
                      "expected": 16, "has_images": True,  "layout_card": 0,
                      "expl_editor": 1},
    "Shuffled Sentences": {"subject": "Shuffled Sentences", "content": "shuffled",
                      "expected": 20, "has_images": False, "layout_card": 0,
                      "expl_editor": 0},
    "Missing Words": {"subject": "Missing Words", "content": "missing_words",
                      "expected": 2, "has_images": False, "layout_card": 0,
                      "expl_editor": 1},
    # Site layout "Question text, image, 4 image-based answer options":
    # file input 0 = Image Content (the matrix), 1-4 = Answer Image A-D,
    # and ONE rich-text editor (Explanation) - there is no question-text box.
    # has_images=False: images are split per question in parse_pictures,
    # not extracted wholesale.
    "Pictures": {"subject": "Pictures", "content": "pictures",
                      "expected": 24, "has_images": False, "layout_card": 0,
                      "expl_editor": 0},
    # Site layout: editor 0 = Question (max 100 chars), input correctAnswer,
    # editor 1 = Explanation - same shape as General Maths, so it reuses the
    # typed-answer upload path.
    "Anagrams": {"subject": "Anagrams", "content": "anagrams",
                      "expected": 21, "has_images": False, "layout_card": 0,
                      "expl_editor": 1},
}

if TOPIC not in CEM_MAP:
    print(f"ERROR: Unknown/unsupported TOPIC '{TOPIC}'. Valid: {list(CEM_MAP)}")
    sys.exit(1)

CFG     = CEM_MAP[TOPIC]
SUBJECT = CFG["subject"]
CONTENT = CFG["content"]


# ── Helpers ──────────────────────────────────────────────────────────────────

def iter_block_items(doc):
    """Yield (kind, block) in document order.  kind is 'P' or 'T'."""
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag.endswith("}p"):
            yield ("P", Paragraph(child, doc))
        elif child.tag.endswith("}tbl"):
            yield ("T", Table(child, doc))


def para_image_count(p) -> int:
    """Number of embedded images anchored in this paragraph."""
    return len(p._p.findall(".//" + qn("a:blip")))


def table_to_text(tbl) -> str:
    lines = []
    for row in tbl.rows:
        cells = [c.text.strip() for c in row.cells]
        lines.append(" | ".join(cells))
    return "\n".join(lines)


def split_number_unit(value: str):
    """'90 km/h' -> ('90','km/h',True) ; '£84' -> ('84','£',True) ;
    '3/8' -> ('3/8','',True) (the site accepts fractions as a/b)."""
    value = (value or "").strip()
    m = re.search(r"\d[\d.,/]*", value)
    if not m:
        return value, "", False
    number = m.group(0).rstrip(".,")
    unit = (value[:m.start()] + " " + value[m.end():]).strip()
    # allow integers, decimals like 4.2, 4.45, 725.5 and simple fractions like 9/20
    tileable = bool(re.match(r"^(\d+(\.\d+)?|\d+/\d+)$", number))
    return number, unit, tileable


# ── Parsing dispatch ─────────────────────────────────────────────────────────

def parse_docx(path: str) -> list[dict]:
    doc = docx.Document(path)
    if CONTENT == "comprehension":
        return parse_comprehension(doc)
    if CONTENT == "multiple_meanings":
        return parse_multiple_meanings(doc)
    if CONTENT == "selected_letters":
        return parse_selected_letters(doc)
    if CONTENT == "letter_connections":
        return parse_letter_connections(doc)
    if CONTENT == "maths_text":
        return parse_maths_text(doc)
    if CONTENT == "maths_data":
        return parse_maths_data(doc)
    if CONTENT == "shuffled":
        return parse_shuffled(doc)
    if CONTENT == "missing_words":
        return parse_missing_words(doc)
    if CONTENT == "pictures":
        return parse_pictures(doc)
    if CONTENT == "anagrams":
        return parse_anagrams(doc)
    raise ValueError(CONTENT)


# ── Comprehension ────────────────────────────────────────────────────────────

def parse_comprehension(doc) -> list[dict]:
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    # locate the "Questions" header and the "Answer Key" header
    q_hdr = next((i for i, t in enumerate(paras)
                  if re.match(r"^Questions?\b", t, re.I) and len(t) < 40), None)
    a_hdr = next((i for i, t in enumerate(paras)
                  if re.search(r"Answer\s*Key|Answers?\s*(?:&|and)\s*Explanation", t, re.I)), None)
    if q_hdr is None or a_hdr is None:
        raise RuntimeError("Comprehension: could not find Questions / Answer Key headers")

    passage = "\n".join(paras[:q_hdr]).strip()

    # answer key: letter + explanation per question
    #   "Q1. d) <answer text> — <explanation>"  (SET 4)
    #   "Q1. b) <explanation>"                  (SET 5, no answer text / dash)
    # When there is no dash, the text is kept as the explanation unless it just
    # repeats the correct option (checked once the options are parsed below).
    answer_key: dict[int, tuple[str, str, bool]] = {}   # num -> (letter, expl, no_dash)
    for block in paras[a_hdr:]:
        for line in block.split("\n"):
            m = re.match(r"Q(\d+)\.\s*([a-e])\)\s*(.*)", line.strip(), re.I)
            if not m:
                continue
            num = int(m.group(1))
            letter = m.group(2).lower()
            rest = re.sub(r"^[–—-]\s*", "", m.group(3).strip())   # "b) – expl"
            expl_m = re.split(r"\s[–—-]\s", rest, maxsplit=1)
            if len(expl_m) > 1:
                answer_key[num] = (letter, expl_m[1].strip(), False)
            else:
                answer_key[num] = (letter, rest, True)

    # questions
    questions = []
    for para in paras[q_hdr + 1:a_hdr]:
        m = re.match(r"Q(\d+)\.\s+(.+)", para, re.DOTALL)
        if not m:
            continue
        num = int(m.group(1))
        if num not in answer_key:
            print(f"  WARNING: Q{num} has no answer-key entry; skipping")
            continue
        content = m.group(2).strip()
        parts = re.split(r"\n(?=[a-e]\))", content, maxsplit=1, flags=re.I)
        stem = parts[0].strip()
        opts_raw = parts[1] if len(parts) > 1 else ""
        opts = [o.strip() for o in re.split(r"\n?[a-e]\)\s*", opts_raw, flags=re.I) if o.strip()]

        if len(opts) != 5:
            print(f"  WARNING: Q{num} parsed {len(opts)} options (expected 5): {opts}")
        opts = (opts + [""] * 5)[:5]

        letter, expl, no_dash = answer_key[num]
        if no_dash:
            # "Q7. c) Why the World Keeps a Library of Seeds" is just the answer,
            # not an explanation -> drop it
            norm = lambda s: re.sub(r"[^a-z0-9]", "", s.lower())
            correct_opt = opts["abcde".index(letter)]
            if norm(expl) == norm(correct_opt):
                expl = ""
        # 5 -> 4 shift rule:
        #   answer == e : drop option a, so [b,c,d,e] shows as A,B,C,D and correct = D(3)
        #   otherwise   : drop option e, keep [a,b,c,d] and correct = index of letter
        if letter == "e":
            final_opts = opts[1:5]
            correct_index = 3
            shifted = True
        else:
            final_opts = opts[0:4]
            correct_index = "abcd".index(letter)
            shifted = False

        questions.append({
            "num": num,
            "title": TOPIC,
            "content": "comprehension",
            "question_text": stem,           # just the one-line question stem
            "passage": passage,              # rendered to an image at upload time
            "options": final_opts,
            "correct_index": correct_index,
            "explanation": expl,
            "image": None,                   # filled in main() with passage PNG
            "shifted": shifted,
            "orig_letter": letter.upper(),
            "needs_manual": False,
        })

    return sorted(questions, key=lambda q: q["num"])


# ── Multiple Meanings (one word completes both sentences) ────────────────────
# Docx layout per question:  "N. <sentence 1>\n<sentence 2>"  /
#                            "A. word\nB. word\nC. word\nD. word\nE. word"
# Answer key:  "C – word: explanation"  (no question numbers - matched to the
# questions in order; "Q1. C) ..." / "1. C ..." prefixes are also accepted).
#
# The site's Multiple Meanings layout (CEM8) is "Question text, direct text
# input for correct answer" - there are NO answer-option fields.  So the A-E
# choices are only used to sanity-check the answer key; the word itself goes
# into the Correct Answer input.

def _parse_mm_answer_line(line: str):
    """Return (num or None, letter, word, explanation) for one answer line."""
    text = line.strip()

    # "Q1. C) light: ..." / "1. C light: ..." / "1 C - light: ..."
    m = re.match(r"^(?:Q\s*)?(\d+)\s*[.)]?\s*([A-E])\b\s*[).:]?\s*(.*)$",
                 text, re.I)
    if m:
        num = int(m.group(1))
        letter = m.group(2).upper()
        rest = m.group(3).strip()
    else:
        # unnumbered "C – light: ..." / "C. light: ..." / "C) light: ..."
        m = re.match(r"^([A-E])\s*(?:[).:]\s*|[–—−-]\s*)(.*)$", text, re.I)
        if not m:
            return None
        num = None
        letter = m.group(1).upper()
        rest = m.group(2).strip()

    rest = re.sub(r"^[–—−-]\s*", "", rest)
    word, expl = "", rest
    if ":" in rest:
        word, expl = (s.strip() for s in rest.split(":", 1))
    else:
        parts = re.split(r"\s+[–—−-]\s+", rest, maxsplit=1)
        if len(parts) == 2:
            word, expl = parts[0].strip(), parts[1].strip()
    return num, letter, word, expl.strip()


def parse_multiple_meanings(doc) -> list[dict]:
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    a_hdr = next((i for i, t in enumerate(paras)
                  if re.match(r"^Answers?\b", t, re.I) and len(t) < 40), None)
    if a_hdr is None:
        raise RuntimeError("Multiple Meanings: could not find the Answers header")

    # answer key: unnumbered lines are matched to questions in document order
    answer_key: dict[int, tuple[str, str, str]] = {}
    next_auto = 1
    cur_num = None
    for block in paras[a_hdr + 1:]:
        for line in block.split("\n"):
            parsed = _parse_mm_answer_line(line)
            if parsed is None:
                # continuation of the previous answer's explanation
                if cur_num is not None and line.strip():
                    ltr, wrd, expl = answer_key[cur_num]
                    answer_key[cur_num] = (ltr, wrd, f"{expl} {line.strip()}".strip())
                continue
            num, letter, word, expl = parsed
            if num is None:
                num = next_auto
            next_auto = max(next_auto, num + 1)
            answer_key[num] = (letter, word, expl)
            cur_num = num

    # questions: "N." paragraph (two sentence lines), then the options paragraph
    blocks = []
    cur = None
    for para in paras[:a_hdr]:
        m = re.match(r"^(\d+)\.\s*(.*)$", para, re.S)
        if m:
            cur = {"num": int(m.group(1)), "text": m.group(2).strip()}
            blocks.append(cur)
        elif cur is not None:
            cur["text"] = (cur["text"] + "\n" + para).strip()

    questions = []
    for b in blocks:
        num = b["num"]
        if num not in answer_key:
            print(f"  WARNING: Q{num} has no answer-key entry; skipping")
            continue

        lines = b["text"].split("\n")
        opt_start = next((i for i, ln in enumerate(lines)
                          if re.match(r"^[A-E][.)]\s*", ln.strip())), None)
        if opt_start is None:
            stem, opts = b["text"].strip(), {}
        else:
            stem = "\n".join(lines[:opt_start]).strip()
            opts: dict[str, str] = {}
            last = None
            for ln in lines[opt_start:]:
                ln = ln.strip()
                if not ln:
                    continue
                om = re.match(r"^([A-E])[.)]\s*(.*)$", ln)
                if om:
                    last = om.group(1)
                    opts[last] = om.group(2).strip()
                elif last:
                    opts[last] = f"{opts[last]} {ln}".strip()
        opts_list = [opts.get(L, "") for L in "ABCDE"]

        letter, word, expl = answer_key[num]
        # CEM8 has a typed Correct Answer field, so upload the word itself.
        correct_answer = word or opts.get(letter, "")
        missing = [L for L in "ABCDE" if not opts.get(L)] if opts else []
        if missing:
            print(f"  WARNING: Q{num} missing option(s) {missing}: {opts}")

        # catch misaligned/unnumbered answer keys (they are matched by order)
        norm = lambda s: re.sub(r"[^a-z0-9]", "", s.lower())
        opt_at_letter = opts.get(letter, "")
        word_mismatch = bool(word and opt_at_letter
                             and norm(word) != norm(opt_at_letter))
        if word_mismatch:
            print(f"  WARNING: Q{num} answer key says {letter}={word!r} "
                  f"but option {letter} is {opt_at_letter!r}")

        questions.append({
            "num": num,
            "title": TOPIC,
            "content": "multiple_meanings",
            "question_text": stem,
            "question_html": _esc(stem).replace("\n", "<br>"),
            "options": opts_list,          # paper choices (not uploaded)
            "correct_answer": correct_answer,
            "answer_text": "",
            "explanation": expl,
            "image": None,
            "orig_letter": letter,
            "needs_manual": bool(missing) or word_mismatch,
        })

    return sorted(questions, key=lambda q: q["num"])


# ── Selected Letters (source word + clue -> drag-and-drop answer) ────────────

def parse_selected_letters(doc) -> list[dict]:
    # Docx layout: one paragraph (or a small block) per question:
    #   Source word: TRANSPORTATION
    #   Clue: where trains stop
    #   Answer: station
    # The CEM10 player shows the source word as draggable tiles and the clue
    # as a heading.  Passage Text (content.text) = clue, Question
    # (content.questionText) = source word.  Correct Answer = word to form.
    text = "\n".join(p.text for p in doc.paragraphs)
    pat = re.compile(
        r"Source\s*word:\s*([A-Za-z]+)\s*"
        r"Clue:\s*(.+?)\s*"
        r"Answer:\s*([A-Za-z]+)",
        re.I | re.S,
    )

    questions = []
    for i, m in enumerate(pat.finditer(text), 1):
        source = m.group(1).strip().upper()
        clue = re.sub(r"\s+", " ", m.group(2)).strip()
        answer = m.group(3).strip().lower()

        problems, warnings = [], []
        if not source:
            problems.append("no source word")
        if not clue:
            problems.append("no clue")
        if not answer:
            problems.append("no answer")
        if source and answer:
            missing = Counter(answer.lower()) - Counter(source.lower())
            if missing:
                missing_txt = ", ".join(f"{ch}x{n}" for ch, n in sorted(missing.items()))
                problems.append(f"'{answer}' cannot be formed from '{source}' "
                                f"(missing {missing_txt})")
            if answer.lower() == source.lower():
                problems.append("answer is the whole source word")
        if len(source) > QUESTION_MAX:
            warnings.append(f"source word is {len(source)} chars "
                            f"(Question box shows max {QUESTION_MAX})")

        expl = ""
        if source and answer:
            expl = (f"The letters of {source} can be selected to spell "
                    f"{answer.upper()}.")
        questions.append({
            "num": i,
            "title": TOPIC,
            "content": "selected_letters",
            "question_text": clue,
            "passage_text": source,
            "correct_answer": answer,
            "answer_text": "",
            "explanation": expl,
            "image": None,
            "needs_manual": bool(problems),
            "_problems": problems,
            "_warnings": warnings,
        })
    return sorted(questions, key=lambda q: q["num"])


# ── Letter Connections (letter-pair analogy -> typed pair) ──────────────────

def parse_letter_connections(doc) -> list[dict]:
    # Docx layout:
    #   Q1-Q10 are unnumbered and packed into one paragraph each:
    #       CF is to FI as KM is to ?
    #       A HZ
    #       B NQ
    #       ...
    #       Answer: A
    #   Q11-Q21 are numbered and split across paragraphs:
    #       11. BD is to EG as HJ is to ?
    #       A. LM
    #       ...
    #       Answer: D
    # The site's CEM8 layout is typed-answer, so the A-E choices are only
    # used to turn the printed answer letter into the pair we type in.
    lines = []
    for p in doc.paragraphs:
        for line in p.text.splitlines():
            line = line.strip()
            if line:
                lines.append(line)

    stem_re = re.compile(r"^(?:(\d+)\.\s*)?(.+?\?)\s*$")
    opt_re = re.compile(r"^([A-E])\s*[.)]?\s*([A-Z]{2})\s*$")
    ans_re = re.compile(r"^Answer\s*:\s*([A-E])\b", re.I)

    questions = []
    i = 0
    while i < len(lines):
        line = lines[i]
        sm = stem_re.match(line)
        if not sm or " is to " not in line:
            i += 1
            continue

        orig_num = int(sm.group(1)) if sm.group(1) else None
        stem = re.sub(r"\s+", " ", sm.group(2)).strip()
        i += 1

        opts: dict[str, str] = {}
        bad_lines = []
        while i < len(lines) and not ans_re.match(lines[i]):
            om = opt_re.match(lines[i])
            if om:
                opts[om.group(1)] = om.group(2)
            else:
                bad_lines.append(lines[i])
            i += 1

        answer_letter = ""
        if i < len(lines):
            am = ans_re.match(lines[i])
            if am:
                answer_letter = am.group(1).upper()
            i += 1

        num = len(questions) + 1
        correct_answer = opts.get(answer_letter, "")
        problems, warnings = [], []

        if not stem:
            problems.append("no question text")
        if len(opts) != 5:
            problems.append(f"expected 5 options, found {len(opts)} "
                            f"({sorted(opts)})")
        missing = [L for L in "ABCDE" if not opts.get(L)]
        if missing:
            problems.append(f"missing option(s) {missing}")
        if not answer_letter:
            problems.append("no 'Answer:' line")
        elif answer_letter not in opts:
            problems.append(f"answer letter {answer_letter} is not one of "
                            f"the options {sorted(opts)}")
        if not correct_answer:
            problems.append("no answer pair for the printed answer letter")
        elif not re.fullmatch(r"[A-Z]{2}", correct_answer):
            problems.append(f"answer pair {correct_answer!r} is not two letters")
        if len(stem) > QUESTION_MAX:
            warnings.append(f"question is {len(stem)} chars "
                            f"(Question box shows max {QUESTION_MAX})")
        if orig_num is not None and orig_num != num:
            warnings.append(f"printed number {orig_num} is out of order "
                            f"(expected {num})")
        if bad_lines:
            warnings.append(f"ignored unrecognised line(s): {bad_lines}")

        seen = {}
        for L in "ABCDE":
            txt = opts.get(L)
            if not txt:
                continue
            if txt in seen:
                warnings.append(f"options {seen[txt]} and {L} both say {txt}")
            else:
                seen[txt] = L

        questions.append({
            "num": num,
            "orig_num": orig_num,
            "title": TOPIC,
            "content": "letter_connections",
            "question_text": stem,
            "options": [opts.get(L, "") for L in "ABCDE"],
            "correct_answer": correct_answer,
            "answer_text": "",
            "explanation": "",
            "image": None,
            "orig_letter": answer_letter,
            "needs_manual": bool(problems),
            "_problems": problems,
            "_warnings": warnings,
        })

    return sorted(questions, key=lambda q: q["num"])


# ── General Maths (typed numeric answer, no images) ──────────────────────────

def parse_maths_text(doc) -> list[dict]:
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    a_hdr = next((i for i, t in enumerate(paras)
                  if re.search(r"Answers? and Explanation|^Answers?\b", t, re.I)
                  and len(t) < 40), len(paras))

    # answer key: "Q1. c) 210 – explanation" (explanation on the same line), or
    #             "Q11. a) 4:23 p.m." followed by explanation line(s) (SET 1 Q11-30)
    answer_key: dict[int, tuple[str, str, str]] = {}   # num -> (letter, value, expl)
    cur = None
    for block in paras[a_hdr:]:
        for line in block.split("\n"):
            line = line.strip()
            if not line:
                continue
            m = re.match(r"Q(\d+)\.\s*([a-d])\)\s*(.+)", line, re.I)
            if not m:
                # continuation of the previous answer's explanation
                if cur is not None:
                    letter, value, expl = answer_key[cur]
                    answer_key[cur] = (letter, value, f"{expl} {line}".strip())
                continue
            num = int(m.group(1))
            letter = m.group(2).lower()
            rest = m.group(3)
            vparts = re.split(r"\s[–—-]\s", rest, maxsplit=1)
            # "8 × (2 + 2) –" with the explanation on the next line(s)
            value = re.sub(r"\s+[–—-]$", "", vparts[0].strip())
            expl = vparts[1].strip() if len(vparts) > 1 else ""
            answer_key[num] = (letter, value, expl)
            cur = num

    questions = []
    for para in paras[:a_hdr]:
        m = re.match(r"Q(\d+)\.\s+(.+)", para, re.DOTALL)
        if not m:
            continue
        num = int(m.group(1))
        if num not in answer_key:
            continue
        content = m.group(2).strip()
        stem = re.split(r"\n(?=[a-d]\))", content, maxsplit=1, flags=re.I)[0].strip()

        letter, value, expl = answer_key[num]
        number, unit, tileable = split_number_unit(value)
        questions.append({
            "num": num,
            "title": TOPIC,
            "content": "maths",
            "question_text": stem,
            "correct_answer": number,
            "answer_text": unit,
            "orig_value": value,
            "explanation": expl,
            "image": None,
            "needs_manual": not tileable,
        })

    return sorted(questions, key=lambda q: q["num"])


# ── Data Problems (typed numeric answer + optional image) ────────────────────
#
# Two layouts are supported:
#   SET 1/2 : number and stem often share a paragraph; options are separated by
#             em-spaces or one per line; charts sit inside the question.
#   SET 3/4/5 : "1.  stem" numbering; five pipe-separated options ("A 4 | B 5
#             | ... E 11"); each chart is its own paragraph *before* the pair
#             of questions that use it; answer key is "1. B (5) — ...".
# Images persist until the next chart appears, so consecutive questions that
# share a chart (e.g. Q1 and Q2) both receive it.

def _parse_option_text(text: str):
    """Return {letter: value} for a block of options, or None.

    Handles pipes ("A 4 | B 5"), em-spaces ("A 280\u2003B 240"), one option
    per line ("A 2\\nB 2.5") and A-E (SET 4/5 use 5 options).  A single
    plain option line ("A group of pupils…") is not treated as options -
    callers handle standalone "A) …" paragraphs separately.
    """
    raw = (text or "").strip()
    if not raw:
        return None
    segs = [s.strip() for s in
            re.split(r"[\u2003\n]+", re.sub(r"[ \t]*\|[ \t]*", "\u2003", raw))
            if s.strip()]
    opts: dict[str, str] = {}
    for seg in segs:
        m = re.match(r"^([A-E])\s*(?:[).:]\s*|\s+)(.*)$", seg)
        if m:
            opts[m.group(1)] = m.group(2).strip()
        elif opts:                     # continuation of the previous option
            last = next(reversed(opts))
            opts[last] = f"{opts[last]} {seg}".strip()
        else:
            return None
    if "A" not in opts or len(opts) < 2:
        return None
    return opts


def parse_maths_data(doc) -> list[dict]:
    expected = CFG["expected"]
    questions: dict[int, dict] = {}
    cur = None
    next_num = 1
    img_running = 0               # running image index (1-based) as they appear
    scenario_img_run = None       # latest chart image; applies to following Qs
    shares: dict[int, int] = {}   # q_num -> q_num whose image it reuses
    ignored_texts: set[str] = set()   # chart titles, skipped in the answer key
    in_answers = False

    for kind, block in iter_block_items(doc):
        if kind == "T":
            if cur is not None:
                cur["question_text"] = (cur["question_text"] + "\n" + table_to_text(block)).strip()
            continue

        text = block.text.strip()
        nimg = para_image_count(block)

        if _is_answers_header(text):
            in_answers = True
            cur = None
            continue

        if in_answers:
            continue

        # new question?  starts with the next expected number not followed by a
        # digit; the optional punctuation covers "1.", "1)", "1" alone, "1 stem"
        started = False
        if text and next_num <= expected:
            mnum = re.match(rf"^{next_num}(?!\d)\s*[).:]?\s*(.*)$", text, re.DOTALL)
            if mnum:
                cur = {
                    "num": next_num, "title": TOPIC, "content": "maths",
                    "question_text": "", "correct_answer": "", "answer_text": "",
                    "orig_value": "", "explanation": "", "image": None,
                    "options": {}, "needs_manual": False, "_img_run": None,
                }
                questions[next_num] = cur
                if scenario_img_run is not None:
                    cur["_img_run"] = scenario_img_run
                remainder = mnum.group(1).strip()
                if remainder:
                    cur["question_text"] = remainder
                next_num += 1
                started = True

        if nimg:
            for _ in range(nimg):
                img_running += 1
                # An image in the current question's own paragraph (before its
                # options) belongs to it; otherwise it introduces the next
                # question(s) and becomes the running scenario image.
                if cur is not None and not cur["options"] and cur["_img_run"] is None:
                    cur["_img_run"] = img_running
                else:
                    scenario_img_run = img_running

        if cur is None:
            if text:
                ignored_texts.add(text)
            continue

        if not started and text:
            opts = _parse_option_text(text)
            if opts:
                cur["options"] = opts
            else:
                # one option per paragraph, e.g. "A) 1 hour 45 minutes"
                m_one = re.match(r"^([A-E])\)\s*(.+)$", text, re.S)
                if m_one and m_one.group(1) not in cur["options"]:
                    cur["options"][m_one.group(1)] = m_one.group(2).strip()
                elif not cur["options"]:
                    # prose continuation of the current question (SET 1-3) -
                    # but text after the options is a chart title (SET 4/5).
                    cur["question_text"] = (cur["question_text"] + "\n" + text).strip()
                else:
                    ignored_texts.add(text)

        # shared-image detection (scan the current question's growing text)
        ct = cur["question_text"]
        # "answer questions 4 AND 5" -> the later number shares this question's image
        for mm in re.finditer(r"questions?\s+(\d+)\s*(?:and|&|,)\s*(\d+)", ct, re.I):
            a, b = int(mm.group(1)), int(mm.group(2))
            owner = cur["num"]
            if b != owner:
                shares[b] = owner
            if a != owner:
                shares[a] = owner
        # "the shape in Q8" / "in Q 8"
        for mm in re.finditer(r"\bin\s+Q\.?\s*(\d+)", ct, re.I):
            shares[cur["num"]] = int(mm.group(1))

    # resolve shared images: a question with no own image reuses the source's image
    for qn_, src in shares.items():
        if qn_ in questions and questions[qn_]["_img_run"] is None:
            if src in questions and questions[src]["_img_run"] is not None:
                questions[qn_]["_img_run"] = questions[src]["_img_run"]
                questions[qn_]["_shared_from"] = src

    # answer key: "1 B" (SET 1), "1 D 24 - 9 = 15" (SET 2) or
    #             "1. B (5) — Ben read…" (SET 4/5)
    answer_key = _parse_data_answer_key(doc, ignored_texts)
    for num, (letter, expl, paren_val) in answer_key.items():
        if num in questions:
            q = questions[num]
            value = q["options"].get(letter, "") or paren_val or ""
            number, unit, tileable = split_number_unit(value)
            q["correct_answer"] = number
            q["answer_text"] = unit
            q["orig_value"] = value
            q["explanation"] = expl
            q["correct_letter"] = letter
            # Answers like "Coach 3" / "Year 5" have text before the number and
            # can't be typed as a plain numeric answer -> flag for review.
            letter_before_number = bool(re.match(r"^[^0-9]*[A-Za-z]", value))
            q["needs_manual"] = (q["needs_manual"] or not tileable
                                 or value == "" or letter_before_number)

    return [questions[n] for n in sorted(questions)]


def _is_answers_header(text: str) -> bool:
    """Standalone 'ANSWERS' / 'Answers and Explanations' / 'Answers and Working'
    heading only.  A bare ^ANSWERS?\\b match also fired on question text such as
    "Answer this sum:" (CEM SET 2 Q7), which silently ended the question
    list at Q7 and made the answer key parse from the wrong place."""
    return bool(re.match(
        r"^ANSWERS?(?:\s*(?:and|&)\s*(?:EXPLANATIONS?|WORKING))?\s*:?$",
        text.strip(), re.I))


def _parse_data_answer_key(doc, ignored_texts=None) -> dict[int, tuple[str, str, str]]:
    ignored_texts = ignored_texts or set()
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    a_idx = next((i for i, t in enumerate(paras) if _is_answers_header(t)), None)
    key: dict[int, tuple[str, list]] = {}
    if a_idx is None:
        return {}
    cur = None
    for t in paras[a_idx + 1:]:
        if t in ignored_texts:      # chart titles repeated in the answers
            continue
        # "1 B" (explanation on following lines - SET 1),
        # "1 D 24 - 9 = 15" (explanation on the same line - SET 2 Q1-10),
        # "Q11. C) 17/45 – ..." (SET 2 Q11-16) or
        # "1. B (5) — ..." (SET 4/5).
        # Numbers must run in sequence so an explanation line that happens
        # to start with "<number> <capital>" can't start a new entry.
        m = re.match(r"^Q?(\d+)\.?\s+([A-E])\)?(?=\s|$)\s*(.*)$", t, re.S)
        if m and (cur is None or int(m.group(1)) == cur + 1):
            cur = int(m.group(1))
            rest = m.group(3).strip()
            value = ""
            pv = re.match(r"^\(([^)]*)\)\s*[—–-]?\s*(.*)$", rest, re.S)
            if pv:                  # "B (5) — Ben read…"
                value, rest = pv.group(1).strip(), pv.group(2).strip()
            key[cur] = (m.group(2), [rest] if rest else [], value)
        elif cur is not None:
            key[cur][1].append(t)
    return {n: (let, " ".join(exp).strip(), val)
            for n, (let, exp, val) in key.items()}


# ── Shuffled Sentences (string-array options, correct = redundant word) ──────

def parse_shuffled(doc) -> list[dict]:
    questions = []
    cur = None

    def flush():
        nonlocal cur
        if cur and cur.get("frags") and cur.get("answer_letter"):
            letters = sorted(cur["frags"].keys())          # A..I
            options = [cur["frags"][l] for l in letters]
            letter = cur["answer_letter"]
            if letter not in letters:
                print(f"  WARNING: Q{cur['num']} answer '{letter}' not among fragments")
            else:
                correct_index = letters.index(letter)
                expl = ""
                if cur.get("correct_sentence"):
                    expl = f"Correct sentence: {cur['correct_sentence']}"
                # Sanity check: the fragments minus the answer word must be
                # exactly the words of the correct sentence (catches papers
                # where a needed word is missing, e.g. CEM SET 1 Q6 "bus").
                mismatch = None
                if cur.get("correct_sentence"):
                    sent = Counter(w.lower() for w in re.findall(r"[A-Za-z']+", cur["correct_sentence"]))
                    rest = Counter(o.strip().lower() for o in options)
                    rest[cur["frags"][letter].strip().lower()] -= 1
                    rest = +rest
                    if rest != sent:
                        mismatch = (sorted((sent - rest).elements()), sorted((rest - sent).elements()))
                questions.append({
                    "num": cur["num"],
                    "title": TOPIC,
                    "content": "shuffled",
                    "question_text": None,          # no question body on this layout
                    "options": options,
                    "correct_index": correct_index,
                    "correct_word": cur["frags"][letter],
                    "explanation": expl,
                    "image": None,
                    "needs_manual": False,
                    "_sentence_mismatch": mismatch,
                })
        cur = None

    for para in doc.paragraphs:
        t = para.text.strip()
        if not t:
            continue
        mnum = re.match(r"^Q(\d+)$", t)
        if mnum:
            flush()
            cur = {"num": int(mnum.group(1)), "frags": {}, "answer_letter": None,
                   "correct_sentence": ""}
            continue
        if cur is None:
            continue
        # Fragments are lettered A, B, C, ... - usually A-I, but a paper may
        # add more (e.g. "J - bus"), so accept any capital letter.
        if re.match(r"^[A-Z]\s*[-–]\s*", t):
            for line in t.split("\n"):
                m = re.match(r"^([A-Z])\s*[-–]\s*(.+)$", line.strip())
                if m:
                    cur["frags"][m.group(1)] = m.group(2).strip()
        elif re.match(r"^Answer:", t, re.I):
            am = re.search(r"Answer:\s*([A-Z])\b", t, re.I)
            if am:
                cur["answer_letter"] = am.group(1).upper()
            sm = re.search(r"Correct sentence:\s*(.+)", t, re.I | re.S)
            if sm:
                cur["correct_sentence"] = sm.group(1).strip()
        elif re.match(r"^Correct sentence:", t, re.I):
            # Q11+ put "Correct sentence:" in its own paragraph, not on the
            # "Answer:" line - previously dropped, leaving no explanation.
            cur["correct_sentence"] = re.sub(r"^Correct sentence:\s*", "", t, flags=re.I).strip()

    flush()
    return sorted(questions, key=lambda q: q["num"])


# ── Missing Words (partial-letter cloze) ────────────────────────────────────
# The passage is kept EXACTLY as the paper (stem letters stay visible); only the
# MISSING letters of each word are underlined <u></u> — those become the blank the
# pupil types, and the underlined text is the stored answer.  e.g.
#   docx  : "unusu___(1)____"  answer "unusually"  ->  unusu<u>ally</u>
#           "preca____(2)ly"   answer "precariously" -> preca<u>rious</u>ly
_BLANK_TOKEN = re.compile(r"[A-Za-z_]*\(\d+\)[A-Za-z_]*")            # whole blank token
_BLANK_SPLIT = re.compile(r"([A-Za-z]*)_*\((\d+)\)_*([A-Za-z]*)")     # prefix | n | suffix
EXPLANATION_MAX = 1000   # site validation: "Explanation must not exceed 1000 characters" (HTML counted)


def _esc(t: str) -> str:
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _missing_letters(answer: str, prefix: str, suffix: str):
    """Return the middle letters of `answer` that aren't shown as stem prefix/suffix.
    Returns (missing, ok) where ok is False if prefix/suffix don't match the answer."""
    a = answer
    ok = True
    if prefix and a.lower().startswith(prefix.lower()):
        mid = a[len(prefix):]
    else:
        mid = a
        ok = ok and not prefix
    if suffix and mid.lower().endswith(suffix.lower()):
        mid = mid[:len(mid) - len(suffix)]
    elif suffix:
        ok = False
    return mid, (ok and bool(mid))


def parse_missing_words(doc) -> list[dict]:
    """One question per passage. A file may hold several passages, each laid
    out as  [Passage title] / passage paras / Questions / ... / Answers / ...
    (e.g. CEM SET 1 has "Passage (Set 1)" and "Passage (Set 1 – No. 2)").

    Previously the whole file was treated as ONE passage: only the first
    Questions/Answers headers were used, and every "N word" line after the
    first Answers header was read as an answer - so passage 2's answers
    silently overwrote passage 1's and passage 2 was never uploaded.
    """
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    def is_q(t):
        return bool(re.match(r"^Questions?\b", t, re.I)) and len(t) < 40

    def is_a(t):
        return bool(re.match(r"^Answers?\b", t, re.I)) and len(t) < 40

    # A block ends after its Answers section, i.e. at the first paragraph
    # after an Answers header that isn't an answer line ("N word").
    blocks, start, in_ans = [], 0, False
    for i, t in enumerate(paras):
        if is_a(t):
            in_ans = True
        elif in_ans and not all(re.match(r"^\d+\s+\S", ln.strip()) for ln in t.split("\n") if ln.strip()):
            blocks.append(paras[start:i])
            start, in_ans = i, False
    blocks.append(paras[start:])
    blocks = [b for b in blocks if any(is_q(t) for t in b) or any(is_a(t) for t in b)]
    if not blocks:
        raise RuntimeError("Missing Words: could not find Questions / Answers headers")

    return [_parse_missing_words_block(b, n) for n, b in enumerate(blocks, 1)]


def _parse_missing_words_block(paras, num) -> dict:
    q_idx = next((i for i, t in enumerate(paras)
                  if re.match(r"^Questions?\b", t, re.I) and len(t) < 40), None)
    a_idx = next((i for i, t in enumerate(paras)
                  if re.match(r"^Answers?\b", t, re.I) and len(t) < 40), None)
    if q_idx is None or a_idx is None:
        raise RuntimeError(f"Missing Words passage {num}: could not find Questions / Answers headers")

    # answers: "1 unusually", "2 precariously", ...
    answers: dict[int, str] = {}
    for block in paras[a_idx + 1:]:
        for line in block.split("\n"):
            m = re.match(r"^(\d+)\s+(.+)$", line.strip())
            if m:
                answers[int(m.group(1))] = m.group(2).strip()

    # passage = everything between an optional "Passage" title and "Questions"
    # skip leading heading lines such as "Set 4" / "Passage" / "Passage (Set 1)"
    # (SET 4 has two of them; only one was skipped before, so "Set 4" and
    # "Passage" were uploaded as the first lines of the passage)
    p_start = 0
    while (p_start < q_idx and len(paras[p_start]) < 60
           and re.match(r"^(Passage|Set)\b", paras[p_start], re.I)
           and not re.search(r"\(\d+\)", paras[p_start])):
        p_start += 1
    passage_paras = paras[p_start:q_idx]

    blank_nums = []
    bad_split = []          # blanks whose stem prefix/suffix didn't match the answer

    # ── question passage: stem letters kept, missing letters underlined ──────
    def build_passage():
        out = []
        for para in passage_paras:
            def repl(m):
                prefix, n, suffix = m.group(1), int(m.group(2)), m.group(3)
                blank_nums.append(n)
                answer = answers.get(n, "")
                mid, ok = _missing_letters(answer, prefix, suffix)
                if not ok:
                    bad_split.append(n)
                    # fall back to underlining the whole answer word
                    return f"<u>{_esc(answer or m.group(0))}</u>"
                return f"{_esc(prefix)}<u>{_esc(mid)}</u>{_esc(suffix)}"
            out.append(_BLANK_SPLIT.sub(repl, para))
        return "<br>".join(out)

    # ── explanation: full passage, each complete answer word bold+italic ────
    # The site rejects explanations over 1000 characters and counts the HTML
    # tags too (CEM SET 1 passage 2 = 1046 with <b><i>, 900 visible). Use the
    # richest format that fits: bold+italic -> bold only -> answer list.
    def build_explanation(wrap):
        out = []
        for para in passage_paras:
            def repl(m):
                n = int(re.search(r"\((\d+)\)", m.group(0)).group(1))
                word = answers.get(n, m.group(0))
                return wrap(_esc(word))
            out.append(_BLANK_TOKEN.sub(repl, para))
        return "<br>".join(out)

    passage_html = build_passage()
    explanation_html = build_explanation(lambda w: f"<b><i>{w}</i></b>")
    if len(explanation_html) > EXPLANATION_MAX:
        explanation_html = build_explanation(lambda w: f"<b>{w}</b>")
    if len(explanation_html) > EXPLANATION_MAX:
        explanation_html = "<br>".join(f"{n}. <b>{_esc(a)}</b>" for n, a in sorted(answers.items()))

    # human-readable preview: [missing] shown in brackets
    passage_preview = passage_html.replace("<u>", "[").replace("</u>", "]").replace("<br>", " ")

    missing = sorted(set(range(1, len(answers) + 1)) - set(blank_nums))
    extra = sorted(set(blank_nums) - set(answers.keys()))

    q = {
        "num": num,
        "title": TOPIC,
        "content": "missing_words",
        "question_text": None,
        "passage_html": passage_html,
        "explanation_html": explanation_html,
        "passage_preview": passage_preview,
        "answers": answers,
        "n_blanks": len(blank_nums),
        "image": None,
        "needs_manual": bool(missing or extra or bad_split),
        "_missing": missing,
        "_extra": extra,
        "_bad_split": sorted(set(bad_split)),
    }
    return q


# ── Pictures (matrix image -> question image + 4 answer images) ─────────────
# Docx layout per question:  "N."  /  [one composite image]  /  "Answer: X"  /
# "Explanation: ...".  Each composite = the matrix on the left + 5 labelled
# options A-E on the right. The site layout takes exactly 4 answer images, so
# the same 5 -> 4 rule as Comprehension is applied:
#   answer E  -> drop option A, upload [B,C,D,E] as A-D, correct = D
#   otherwise -> drop option E, upload [A,B,C,D],        correct = same letter

def _load_nvr_splitter():
    """Reuse london.py's NVR splitter (it already handles 'stem left, 5
    labelled options right' composites). Imported lazily so other CEM topics
    don't depend on london.py / numpy / Pillow."""
    here = os.path.dirname(os.path.abspath(__file__))
    if here not in sys.path:
        sys.path.insert(0, here)
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            import london
    except SystemExit:
        raise RuntimeError("could not import london.py (check its TOPIC/DOCX_PATH config)")
    return london.split_nvr_image


def parse_pictures(doc) -> list[dict]:
    from PIL import Image
    split_nvr_image = _load_nvr_splitter()

    out_dir = os.path.join(IMG_DIR, "pictures")
    os.makedirs(out_dir, exist_ok=True)
    for f in os.listdir(out_dir):
        try:
            os.remove(os.path.join(out_dir, f))
        except OSError:
            pass

    rels = doc.part.rels
    paras = []
    for p in doc.paragraphs:
        blobs = []
        # images are assigned in document order (Word sometimes anchors the
        # picture inside the "Answer:" paragraph, e.g. CEM SET 2 Q12)
        for blip in p._p.findall(".//" + qn("a:blip")):
            rid = blip.get(qn("r:embed"))
            if rid in rels:
                blobs.append(rels[rid].target_part.blob)
        paras.append({"text": p.text.strip(), "blobs": blobs,
                      "letter": None, "expl": ""})

    # Some papers put the answer key at the end ("1. E - explanation")
    # instead of an inline "Answer:"/"Explanation:" pair under each matrix.
    key_re = re.compile(r"^\s*(\d+)\.?\s*[).:]?\s*([A-E])\b(.*)$", re.I)
    key_hits = [i for i, p in enumerate(paras)
                if p["text"] and key_re.match(p["text"])]
    key_start = None
    for i in key_hits:
        m = key_re.match(paras[i]["text"])
        if m and int(m.group(1)) == 1 and sum(1 for j in key_hits if j >= i) >= 3:
            key_start = i
            break

    raw, cur, pending = [], None, []
    for i, p in enumerate(paras):
        if key_start is not None and i >= key_start:
            break
        t = p["text"]
        # "1." / "16" / "24" - some papers omit the trailing dot
        m = re.match(r"^(\d+)\.?$", t)
        if m:
            cur = {"num": int(m.group(1)), "blobs": [], "letter": None, "expl": ""}
            raw.append(cur)
            cur["blobs"].extend(p["blobs"])
            continue
        if cur is None:
            # a matrix placed before its number (CEM SET 4 Q1 has no "1.")
            pending.extend(p["blobs"])
            continue
        cur["blobs"].extend(p["blobs"])

        am = re.search(r"Answer\s*:?\s*([A-E])\b", t, re.I)
        if am:
            cur["letter"] = am.group(1).upper()
            trail = re.match(r"^\s*Answer\s*:?\s*[A-E]\b(.*)$", t, re.I)
            trailing = re.sub(r"^[^A-Za-z0-9]+", "", trail.group(1)).strip() if trail else ""
            if trailing and not cur["expl"]:
                cur["expl"] = trailing
        em = re.search(r"Explanation\s*:\s*(.+)", t, re.I | re.S)
        if em:
            cur["expl"] = em.group(1).strip()

    # The first matrix may be unnumbered: create the missing leading blocks.
    if raw and pending:
        if raw[0]["num"] == 1:
            raw[0]["blobs"] = pending + raw[0]["blobs"]
        else:
            prefix = []
            for n in range(1, raw[0]["num"]):
                blobs = [pending.pop(0)] if pending else []
                prefix.append({"num": n, "blobs": blobs, "letter": None, "expl": ""})
            if pending:
                prefix[-1]["blobs"].extend(pending)
            raw = prefix + raw

    # Merge a trailing answer key into the question blocks.
    key = {}
    cur_key = None
    if key_start is not None:
        for p in paras[key_start:]:
            t = p["text"]
            if not t:
                continue
            m = key_re.match(t)
            if m:
                num, letter = int(m.group(1)), m.group(2).upper()
                expl = re.sub(r"^[^A-Za-z0-9]+", "", m.group(3)).strip()
                key[num] = (letter, expl)
                cur_key = num
            elif cur_key is not None:
                letter, expl = key[cur_key]
                key[cur_key] = (letter, f"{expl} {t}".strip())
    for r in raw:
        if r["num"] in key:
            letter, expl = key[r["num"]]
            if r["letter"] is None:
                r["letter"] = letter
            if not r["expl"]:
                r["expl"] = expl

    questions = []
    for r in raw:
        n, problems = r["num"], []
        stem_path, opt_paths = None, []
        if len(r["blobs"]) != 1:
            problems.append(f"expected 1 image, found {len(r['blobs'])}")
        else:
            try:
                img = Image.open(io.BytesIO(r["blobs"][0]))
                img.load()
                stem, opts = split_nvr_image(img)
                if stem is None:
                    raise RuntimeError("no matrix found left of the options")
                stem_path = os.path.join(out_dir, f"q{n}_matrix.png")
                stem.save(stem_path)
                for L, o in zip("ABCDE", opts):
                    op = os.path.join(out_dir, f"q{n}_opt{L}.png")
                    o.save(op)
                    opt_paths.append(op)
            except Exception as e:
                problems.append(f"could not split image ({e})")
        letter = r["letter"]
        if letter is None:
            problems.append("no 'Answer:' line")
        if not r["expl"]:
            problems.append("no 'Explanation:' line")

        shifted = letter == "E"
        keep = [1, 2, 3, 4] if shifted else [0, 1, 2, 3]
        correct_index = 3 if shifted else ("ABCD".index(letter) if letter else 0)
        questions.append({
            "num": n,
            "title": TOPIC,
            "content": "pictures",
            "question_text": None,          # layout has no question-text box
            "stem_image": stem_path,
            "all_option_images": opt_paths,
            "option_images": [opt_paths[i] for i in keep] if len(opt_paths) == 5 else [],
            "correct_index": correct_index,
            "orig_letter": letter,
            "shifted": shifted,
            "explanation": r["expl"],
            "image": None,
            "needs_manual": bool(problems),
            "_problems": problems,
        })
    return sorted(questions, key=lambda q: q["num"])


# ── Anagrams (sentence with one scrambled CAPITALS word, typed answer) ──────
# Docx layout per question:  "N."  /  sentence  /  "Answer: word"
# e.g. "We stayed inside, LTAHGUOH the rain soon eased."  ->  although
# The docx has no explanations, so one is generated from the letters.

QUESTION_MAX = 100   # site counter on the Question box ("0 / 100")


def parse_anagrams(doc) -> list[dict]:
    raw, cur = [], None
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t or re.match(r"^ANAGRAMS?$", t, re.I):
            continue
        m = re.match(r"^(\d+)\.$", t)
        if m:
            cur = {"num": int(m.group(1)), "sentence": "", "answer": ""}
            raw.append(cur)
            continue
        if cur is None:
            continue
        am = re.match(r"^Answer:\s*(.*)$", t, re.I)
        if am:
            cur["answer"] = am.group(1).strip()
        else:
            cur["sentence"] = (cur["sentence"] + " " + t).strip()

    questions = []
    for r in raw:
        sentence, answer = r["sentence"], r["answer"]
        problems, warnings = [], []
        scrambled = re.findall(r"\b[A-Z]{3,}\b", sentence)
        if not sentence:
            problems.append("no sentence")
        if len(scrambled) != 1:
            problems.append(f"expected exactly 1 scrambled CAPITALS word, found {scrambled}")
        if not answer:
            problems.append("no 'Answer:' line")
        if len(scrambled) == 1 and answer:
            if sorted(scrambled[0].lower()) != sorted(answer.lower()):
                problems.append(f"'{scrambled[0]}' is not an anagram of '{answer}'")
            if scrambled[0].lower() == answer.lower():
                problems.append(f"'{scrambled[0]}' is not scrambled")
            # answer already printed elsewhere in the sentence gives it away
            if re.search(rf"\b{re.escape(answer)}\b", sentence.replace(scrambled[0], ""), re.I):
                warnings.append(f"answer '{answer}' also appears unscrambled in the sentence")
        if len(sentence) > QUESTION_MAX:
            warnings.append(f"sentence is {len(sentence)} chars (Question box shows max {QUESTION_MAX})")

        expl = ""
        question_html = None
        if len(scrambled) == 1 and answer:
            expl = f"The letters {scrambled[0]} rearrange to spell {answer.upper()}."
        if len(scrambled) == 1:
            # Site format (see the layout's preview card): the scrambled word
            # is lowercase and underlined - "the clear <u>kys</u> above her".
            before, after = sentence.split(scrambled[0], 1)
            question_html = f"{_esc(before)}<u>{scrambled[0].lower()}</u>{_esc(after)}"
        questions.append({
            "num": r["num"],
            "title": TOPIC,
            "content": "anagrams",
            "question_text": sentence,
            "question_html": question_html,
            "correct_answer": answer,
            "answer_text": "",
            "orig_value": answer,
            "explanation": expl,
            "image": None,
            "needs_manual": bool(problems),
            "_problems": problems,
            "_warnings": warnings,
        })
    return sorted(questions, key=lambda q: q["num"])


# ── Image extraction ─────────────────────────────────────────────────────────

def extract_images(docx_path: str, out_dir: str) -> list[str]:
    os.makedirs(out_dir, exist_ok=True)
    for f in os.listdir(out_dir):
        try:
            os.remove(os.path.join(out_dir, f))
        except OSError:
            pass
    paths = []
    with zipfile.ZipFile(docx_path) as z:
        media = sorted(
            [f for f in z.namelist() if f.startswith("word/media/")],
            key=lambda x: int(re.search(r"\d+", os.path.basename(x)).group()),
        )
        for i, m in enumerate(media, start=1):
            ext = os.path.splitext(m)[1]
            dest = os.path.join(out_dir, f"img{i}{ext}")
            with z.open(m) as src, open(dest, "wb") as dst:
                dst.write(src.read())
            paths.append(dest)
    return paths


def render_text_image(text: str, out_path: str, *, width: int = 1000,
                      font_size: int = 24, padding: int = 40,
                      bg=(255, 255, 255), fg=(17, 17, 17)) -> str:
    """Render a block of (multi-paragraph) text to a PNG for upload.

    Used for Comprehension: the whole passage becomes a single tall image so the
    site's required-image layout is satisfied, while the question text field only
    holds the one-line question stem."""
    from PIL import Image, ImageDraw, ImageFont

    try:
        font = ImageFont.truetype("arial.ttf", font_size)
    except Exception:
        font = ImageFont.load_default()
    try:
        title_font = ImageFont.truetype("arialbd.ttf", font_size + 4)
    except Exception:
        title_font = font

    measure = ImageDraw.Draw(Image.new("RGB", (10, 10)))
    max_w = width - 2 * padding

    def wrap(par: str, fnt) -> list[str]:
        words = par.split()
        if not words:
            return [""]
        lines, cur = [], words[0]
        for w in words[1:]:
            trial = cur + " " + w
            if measure.textlength(trial, font=fnt) <= max_w:
                cur = trial
            else:
                lines.append(cur)
                cur = w
        lines.append(cur)
        return lines

    line_h = font_size + 10
    para_gap = font_size // 2

    # first paragraph (the "Passage (...): Title" line) rendered bold as a heading
    paragraphs = [p for p in text.split("\n")]
    layout = []          # (line_text, font)
    for i, par in enumerate(paragraphs):
        fnt = title_font if i == 0 else font
        for ln in wrap(par, fnt):
            layout.append((ln, fnt))
        layout.append(("", None))            # blank spacer between paragraphs

    height = padding * 2 + sum(
        (line_h if ln else para_gap) for ln, _ in layout)
    img = Image.new("RGB", (width, max(height, padding * 2 + line_h)), bg)
    draw = ImageDraw.Draw(img)
    y = padding
    for ln, fnt in layout:
        if ln:
            draw.text((padding, y), ln, font=fnt, fill=fg)
            y += line_h
        else:
            y += para_gap
    img.save(out_path)
    return out_path


# ── Preflight ────────────────────────────────────────────────────────────────

def preflight_check(questions, img_paths, skip_prompt=False) -> bool:
    print("\n" + "=" * 62)
    print("PRE-FLIGHT CHECK")
    print("=" * 62)
    print(f"  Test type        : {TEST_TYPE}")
    print(f"  TOPIC / Subject  : {TOPIC}")
    print(f"  Content model    : {CONTENT}")
    print(f"  Questions parsed : {len(questions)}")
    print(f"  Expected count   : {CFG['expected']}")
    if CFG["has_images"]:
        print(f"  Images extracted : {len(img_paths)}")
    print()

    errors = []
    if CONTENT == "maths_data":
        # Data papers vary in length (SET 1: 16, SET 2: 10), so "expected"
        # is only an upper bound here. What matters is that numbering is
        # 1..N with no gaps; every question also needs an answer (checked
        # per-question below), which ties the count to the answer key.
        nums = [q["num"] for q in questions]
        if nums != list(range(1, len(nums) + 1)):
            errors.append(f"  x Question numbers are not 1..N in order: {nums}")
        elif len(questions) != CFG["expected"]:
            print(f"  ! {len(questions)} questions (SET 1 had {CFG['expected']}) - OK if this paper is shorter\n")
    elif len(questions) != CFG["expected"]:
        errors.append(f"  x Expected {CFG['expected']} questions, got {len(questions)}")
    for q in questions:
        if CONTENT == "comprehension":
            if not (q["question_text"] or "").strip():
                errors.append(f"  x Q{q['num']} empty question text")
            if len(q["options"]) != 4 or any(not o for o in q["options"]):
                errors.append(f"  x Q{q['num']} options not 4/complete: {q['options']}")
            if not (0 <= q["correct_index"] < 4):
                errors.append(f"  x Q{q['num']} correct index out of range")
        elif CONTENT == "multiple_meanings":
            if not (q["question_text"] or "").strip():
                errors.append(f"  x Q{q['num']} empty question text")
            if not (q["correct_answer"] or "").strip():
                errors.append(f"  x Q{q['num']} has no correct answer value")
            html_len = len(q.get("question_html") or "")
            if html_len > QUESTION_MAX:
                print(f"  ! Q{q['num']} question is {html_len} chars incl. <br> "
                      f"(editor counter suggests {QUESTION_MAX}; uploads anyway)")
        elif CONTENT == "shuffled":
            if len(q["options"]) < 2:
                errors.append(f"  x Q{q['num']} has {len(q['options'])} options (expected several)")
            if not (0 <= q["correct_index"] < len(q["options"])):
                errors.append(f"  x Q{q['num']} correct index out of range")
            if q.get("_sentence_mismatch"):
                need, spare = q["_sentence_mismatch"]
                errors.append(f"  x Q{q['num']} fragments don't build the correct sentence once the answer "
                              f"is removed (sentence needs {need}, fragments have extra {spare})")
        elif CONTENT == "missing_words":
            if q["_missing"]:
                errors.append(f"  x blanks with no answer text: {q['_missing']}")
            if q["_extra"]:
                errors.append(f"  x blank numbers with no matching answer: {q['_extra']}")
            if q["n_blanks"] == 0:
                errors.append("  x no blanks detected in passage")
            if q["_bad_split"]:
                # The visible stem letters (e.g. "unusu___") don't match the
                # answer word - almost always a wrong/misaligned answer key.
                errors.append(f"  x passage {q['num']}: stem letters don't match answers for blanks "
                              f"{q['_bad_split']} - check the answer key")
        elif CONTENT == "pictures":
            for prob in q["_problems"]:
                errors.append(f"  x Q{q['num']} {prob}")
            if not q["_problems"] and len(q["option_images"]) != 4:
                errors.append(f"  x Q{q['num']} has {len(q['option_images'])} answer images (site needs exactly 4)")
        elif CONTENT == "anagrams":
            for prob in q["_problems"]:
                errors.append(f"  x Q{q['num']} {prob}")
            for w in q["_warnings"]:
                print(f"  ! Q{q['num']} {w}")
        elif CONTENT == "selected_letters":
            for prob in q["_problems"]:
                errors.append(f"  x Q{q['num']} {prob}")
            for w in q["_warnings"]:
                print(f"  ! Q{q['num']} {w}")
        elif CONTENT == "letter_connections":
            for prob in q["_problems"]:
                errors.append(f"  x Q{q['num']} {prob}")
            for w in q["_warnings"]:
                print(f"  ! Q{q['num']} {w}")
        else:  # maths
            if not (q["question_text"] or "").strip():
                errors.append(f"  x Q{q['num']} empty question text")
            if not q["correct_answer"]:
                errors.append(f"  x Q{q['num']} has no correct answer value")
        img_run = q.get("_img_run")
        if img_run is not None and img_run > len(img_paths):
            errors.append(f"  x Q{q['num']} references image #{img_run} but only {len(img_paths)} extracted")
        expl = q.get("explanation_html") or q.get("explanation") or ""
        if len(expl) > EXPLANATION_MAX:
            errors.append(f"  x Q{q['num']} explanation is {len(expl)} chars (site max {EXPLANATION_MAX}) - shorten it")

    if errors:
        print("\n".join(errors))
        print("\nAborting — fix the docx and try again.")
        return False

    print("  OK: counts look right\n")
    print("Questions to upload:")
    manual = []
    for q in questions:
        bits = [f"Q{q['num']:>2}"]
        if CONTENT == "comprehension":
            bits.append(f"correct={LETTERS4[q['correct_index']]}")
            if q["shifted"]:
                bits.append(f"(shifted: was {q['orig_letter']}=e -> dropped A)")
        elif CONTENT == "multiple_meanings":
            bits.append(f"answer={q['correct_answer']!r}")
            bits.append(f"(paper {q['orig_letter']})")
        elif CONTENT == "selected_letters":
            bits.append(f"answer={q['correct_answer']!r}")
            bits.append(f"source={q['passage_text']!r}")
        elif CONTENT == "letter_connections":
            bits.append(f"answer={q['correct_answer']!r}")
            bits.append(f"(paper {q['orig_letter']})")
        elif CONTENT == "shuffled":
            letter = chr(ord('A') + q["correct_index"])
            bits.append(f"correct={letter}:{q['correct_word']!r}")
            bits.append(f"{len(q['options'])} opts")
        elif CONTENT == "missing_words":
            bits.append(f"{q['n_blanks']} blanks (partial-letter, only missing letters underlined)")
        elif CONTENT == "pictures":
            bits.append(f"paper={q['orig_letter']} -> site={LETTERS4[q['correct_index']]}")
            bits.append("(dropped option A)" if q["shifted"] else "(dropped option E)")
        else:
            bits.append(f"answer={q['correct_answer']!r}")
            if q["answer_text"]:
                bits.append(f"unit={q['answer_text']!r}")
            img_run = q.get("_img_run")
            if img_run:
                src = q.get("_shared_from")
                bits.append(f"img=img{img_run}" + (f" (shared from Q{src})" if src else ""))
            elif CFG["has_images"]:
                bits.append("img=NONE")
        if q["needs_manual"]:
            bits.append("!! MANUAL")
            manual.append(q["num"])
        print("   " + "  ".join(bits))
        if CONTENT == "shuffled":
            print(f"        opts: {q['options']}")
        elif CONTENT == "missing_words":
            print(f"        answers: {q['answers']}")
            print(f"        passage: {q['passage_preview'][:160]}...")
            if q["_bad_split"]:
                print(f"        !! stem/answer mismatch on blanks {q['_bad_split']} "
                      f"(fell back to whole-word underline)")
        elif CONTENT == "pictures":
            print(f"        expl: {q['explanation'][:100]}")
        else:
            preview = (q["question_text"] or "").replace("\n", " ")[:100]
            print(f"        Q: {preview}")
            if CONTENT == "comprehension":
                print(f"        opts: {q['options']}")
                if q.get("image"):
                    print(f"        img: {os.path.basename(q['image'])} (passage)")
            elif CONTENT == "multiple_meanings":
                print(f"        paper opts: {q['options']}")
            elif CONTENT == "selected_letters":
                print(f"        source: {q['passage_text']}")
            elif CONTENT == "letter_connections":
                print(f"        paper opts: {q['options']}")
    print()
    if manual:
        print(f"NOTE: Q{', Q'.join(map(str, manual))} flagged MANUAL "
              f"(review after upload).\n")

    if skip_prompt:
        return True

    while True:
        ans = input("Proceed with upload? [y/n]: ").strip().lower()
        if ans == "y":
            return True
        if ans == "n":
            print("Aborted by user.")
            return False
        print("Please type y or n.")


# ── Browser helpers ──────────────────────────────────────────────────────────

async def login(page):
    await page.goto(LOGIN_URL)
    await page.wait_for_load_state("networkidle")
    await page.fill('input[type="email"], input[name="email"]', EMAIL)
    await page.fill('input[type="password"], input[name="password"]', PASSWORD)
    await page.click('button[type="submit"]')
    await page.wait_for_load_state("networkidle")
    await page.wait_for_timeout(1500)
    if "login" in page.url:
        raise RuntimeError("Login failed — check credentials")
    print("Logged in\n")


async def select_dropdowns(page):
    await page.wait_for_selector("select")
    selects = await page.query_selector_all("select")
    await selects[0].select_option(label=TEST_TYPE)
    await page.wait_for_timeout(500)
    selects = await page.query_selector_all("select")
    await selects[1].select_option(label=SUBJECT)
    await page.wait_for_timeout(900)


async def select_layout(page, card_index):
    """Click the Nth layout card when multiple exist. Single-layout subjects
    (Comprehension, Data Problems) auto-select their only layout — nothing to click."""
    await page.wait_for_timeout(400)
    n = await page.evaluate(
        """() => Array.from(document.querySelectorAll('input[type=radio]'))
            .filter(r => ['easy','medium','hard'].indexOf((r.value||'').toLowerCase())===-1).length""")
    if n == 0:
        return  # single auto-selected layout
    ok = await page.evaluate(
        """(idx) => {
            const radios = Array.from(document.querySelectorAll('input[type=radio]'))
                .filter(r => ['easy','medium','hard'].indexOf((r.value||'').toLowerCase())===-1);
            if (!radios[idx]) return false;
            let el = radios[idx], card = el;
            for (let i=0;i<6 && card;i++){ if((card.className||'').toString().includes('cursor-pointer')) break; card=card.parentElement; }
            (card||el).click(); el.click();
            return true;
        }""", card_index)
    if not ok:
        raise RuntimeError(f"Layout card #{card_index} not found")
    await page.wait_for_timeout(700)


async def set_difficulty(page, value):
    await page.evaluate(
        """(val) => { const r = document.querySelector(`input[type=radio][value="${val}"]`);
            if (r && !r.checked) r.click(); }""", value)


async def set_editor(page, editor_index, text):
    editors = await page.query_selector_all(".rsw-ce")
    if len(editors) <= editor_index:
        raise RuntimeError(f"Editor #{editor_index} not found (found {len(editors)})")
    await page.evaluate(
        """([el, t]) => { el.focus(); el.innerText = t;
            el.dispatchEvent(new Event('input', {bubbles:true}));
            el.dispatchEvent(new Event('change', {bubbles:true})); }""",
        [editors[editor_index], text])


async def set_editor_html(page, editor_index, html):
    editors = await page.query_selector_all(".rsw-ce")
    if len(editors) <= editor_index:
        raise RuntimeError(f"Editor #{editor_index} not found (found {len(editors)})")
    await page.evaluate(
        """([el, h]) => { el.focus(); el.innerHTML = h;
            el.dispatchEvent(new Event('input', {bubbles:true}));
            el.dispatchEvent(new Event('change', {bubbles:true})); }""",
        [editors[editor_index], html])


async def inject_image(page, file_input_index, img_path):
    with open(img_path, "rb") as f:
        img_b64 = base64.b64encode(f.read()).decode()
    name = os.path.basename(img_path)
    mime = "image/png" if name.lower().endswith(".png") else "image/jpeg"
    ok = await page.evaluate(
        """(args) => {
            const [idx, b64, fname, mime] = args;
            const inputs = document.querySelectorAll('input[type="file"]');
            if (!inputs[idx]) return false;
            const bin = atob(b64), ab = new ArrayBuffer(bin.length), ia = new Uint8Array(ab);
            for (let i=0;i<bin.length;i++) ia[i]=bin.charCodeAt(i);
            const file = new File([ab], fname, {type: mime});
            const dt = new DataTransfer(); dt.items.add(file);
            inputs[idx].files = dt.files;
            inputs[idx].dispatchEvent(new Event('change', {bubbles:true}));
            inputs[idx].dispatchEvent(new Event('input', {bubbles:true}));
            return true;
        }""", [file_input_index, img_b64, name, mime])
    if not ok:
        raise RuntimeError(f"File input [{file_input_index}] not found")


async def fill_options(page, options):
    for i, opt in enumerate(options):
        sel = f'input[name="answers.{i}.text"]'
        el = await page.query_selector(sel)
        if el is None:
            raise RuntimeError(f"Answer input {sel} not found")
        await page.fill(sel, opt)


async def set_correct(page, index):
    sel = f'button[data-testid="answer-{index}-correct"]'
    for _ in range(3):
        state = await page.evaluate(
            """(sel) => { const el = document.querySelector(sel);
                return el ? el.getAttribute('aria-checked') : 'missing'; }""", sel)
        if state == "true":
            return
        if state == "missing":
            raise RuntimeError(f"Correct toggle {sel} not found")
        await page.evaluate("(sel) => document.querySelector(sel).click()", sel)
        await page.wait_for_timeout(250)


def _uniquify(options):
    """The site rejects duplicate answer text ('Answer text must be unique').
    Shuffled sentences legitimately repeat words (e.g. three 'the's), so append
    invisible zero-width spaces to 2nd+ duplicates. Correct answer is toggle/index
    based, so grading is unaffected and students see identical-looking tiles."""
    seen, out = {}, []
    for o in options:
        seen[o] = seen.get(o, 0) + 1
        out.append(o + ("\u200b" * (seen[o] - 1)))
    return out


async def ensure_options(page, count):
    """Click '+Add answer option' until `count` answer inputs exist (Shuffled Sentences)."""
    for _ in range(count + 2):
        n = await page.evaluate(
            "() => document.querySelectorAll('input[name^=\"answers.\"][name$=\".text\"]').length")
        if n >= count:
            break
        await page.evaluate(
            """() => { const b = Array.from(document.querySelectorAll('button'))
                .find(b => /add answer option/i.test((b.textContent||''))); if (b) b.click(); }""")
        await page.wait_for_timeout(300)
    n = await page.evaluate(
        "() => document.querySelectorAll('input[name^=\"answers.\"][name$=\".text\"]').length")
    if n < count:
        raise RuntimeError(f"Could only create {n}/{count} answer options")


# ── Upload one question ──────────────────────────────────────────────────────

async def upload_question(page, q, img_paths, dry_run, no_submit):
    print(f"-> Q{q['num']} ...", end=" ", flush=True)
    if dry_run:
        print("[DRY RUN]")
        return

    await page.goto(ADD_URL)
    await page.wait_for_load_state("networkidle")
    await select_dropdowns(page)
    await select_layout(page, CFG["layout_card"])
    await set_difficulty(page, DIFFICULTY)
    await page.fill('input[name="questionTitle"]', q["title"][:120])

    if CONTENT == "shuffled":
        # string-array options; correct = the redundant word
        opts = _uniquify(q["options"])
        await ensure_options(page, len(opts))
        await fill_options(page, opts)
        await set_correct(page, q["correct_index"])
    elif CONTENT == "missing_words":
        # passage HTML with each blank word wrapped in <u></u> (CEM3 layout)
        await page.wait_for_selector('.rsw-ce', timeout=10000)
        await set_editor_html(page, 0, q["passage_html"])
        await page.wait_for_timeout(200)
    elif CONTENT == "pictures":
        # 0 = Image Content (matrix), 1-4 = Answer Image A-D
        await page.wait_for_selector('button[data-testid="answer-0-correct"]', timeout=10000)
        for idx, path in enumerate([q["stem_image"]] + q["option_images"]):
            await inject_image(page, idx, path)
            try:
                async with page.expect_response(
                    lambda r: "upload-image" in r.url and r.status == 200, timeout=20000):
                    pass
            except Exception:
                await page.wait_for_timeout(2000)
            await page.wait_for_timeout(600)
        await set_correct(page, q["correct_index"])
    elif CONTENT == "comprehension":
        await page.wait_for_selector('input[name="answers.0.text"]', timeout=10000)
        # passage is rendered to an image -> first file input (layout requires it)
        if q.get("image"):
            await inject_image(page, 0, q["image"])
            try:
                async with page.expect_response(
                    lambda r: "upload-image" in r.url and r.status == 200, timeout=20000):
                    pass
            except Exception:
                await page.wait_for_timeout(2000)
            await page.wait_for_timeout(600)
        await set_editor(page, 0, q["question_text"])   # one-line question stem
        await page.wait_for_timeout(150)
        await fill_options(page, q["options"])
        await set_correct(page, q["correct_index"])
    elif CONTENT == "selected_letters":
        await page.wait_for_selector('.rsw-ce', timeout=10000)
        await set_editor(page, 0, f"Clue: {q['question_text']}")   # Passage Text = clue
        await set_editor(page, 1, q["passage_text"])    # Question = source word
        await page.wait_for_timeout(150)
        await page.fill('input[name="correctAnswer"]', q["correct_answer"])
    else:  # maths_text / maths_data / multiple_meanings / letter_connections
        await page.wait_for_selector('input[name="correctAnswer"]', timeout=10000)
        # optional question image (Data Problems) -> first file input
        img_run = q.get("_img_run")
        if CFG["has_images"] and img_run:
            img_path = img_paths[img_run - 1]
            await inject_image(page, 0, img_path)
            try:
                async with page.expect_response(
                    lambda r: "upload-image" in r.url and r.status == 200, timeout=20000):
                    pass
            except Exception:
                await page.wait_for_timeout(2000)
            await page.wait_for_timeout(600)
        if q.get("question_html"):
            await set_editor_html(page, 0, q["question_html"])   # anagrams: <u>scrambled</u>
        else:
            await set_editor(page, 0, q["question_text"])
        await page.wait_for_timeout(150)
        await page.fill('input[name="correctAnswer"]', q["correct_answer"])
        if q["answer_text"]:
            at = await page.query_selector('input[name="answerText"]')
            if at is not None:
                await page.fill('input[name="answerText"]', q["answer_text"])

    # explanation text -> editor at content-specific index
    if CONTENT == "missing_words":
        if q.get("explanation_html"):
            try:
                await set_editor_html(page, CFG["expl_editor"], q["explanation_html"])
            except Exception:
                pass
    elif q.get("explanation"):
        try:
            await set_editor(page, CFG["expl_editor"], q["explanation"])
        except Exception:
            pass

    if no_submit:
        os.makedirs(SHOT_DIR, exist_ok=True)
        shot = os.path.join(SHOT_DIR, f"{TOPIC.replace(' ', '_')}_q{q['num']}.png")
        await page.screenshot(path=shot, full_page=True)
        print(f"[NO-SUBMIT] screenshot -> {shot}")
        return

    # submit
    create_resp = None
    try:
        async with page.expect_response(
            lambda r: "admin/questions" in r.url and r.request.method == "POST",
            timeout=25000
        ) as resp_info:
            try:
                btn = page.locator('button', has_text="Finish").last
                await btn.scroll_into_view_if_needed()
                await btn.click(timeout=5000)
            except Exception:
                await page.evaluate(
                    """() => { const b=[...document.querySelectorAll('button')]
                        .find(b=>(b.innerText||'').trim()==='Finish'); if (b) b.click(); }""")
        create_resp = await resp_info.value
    except Exception:
        create_resp = None

    if create_resp is not None:
        if create_resp.status == 201:
            print("OK")
            return
        try:
            body = await create_resp.text()
        except Exception:
            body = "<could not read body>"
        os.makedirs(SHOT_DIR, exist_ok=True)
        shot = os.path.join(SHOT_DIR, f"error_q{q['num']}.png")
        await page.screenshot(path=shot, full_page=True)
        raise RuntimeError(f"Server {create_resp.status}: {body[:500]} shot={shot}")

    # fallback: response not captured, try text-based detection
    try:
        await page.wait_for_function(
            "document.body.innerText.includes('created')"
            " || !window.location.href.includes('/add')",
            timeout=20000)
        print("OK")
    except Exception:
        diag = await page.evaluate(
            """() => { const errs=[...document.querySelectorAll('[role=alert], .text-destructive, .text-red-500, p, [data-sonner-toast], .toast')]
                .map(e=>(e.innerText||'').trim())
                .filter(t=>t && /error|required|select|must|invalid|please/i.test(t));
                return {url: location.href, errs: [...new Set(errs)].slice(0,10)}; }""")
        os.makedirs(SHOT_DIR, exist_ok=True)
        shot = os.path.join(SHOT_DIR, f"error_q{q['num']}.png")
        await page.screenshot(path=shot, full_page=True)
        raise RuntimeError(f"Submit failed url={diag['url']} errs={diag['errs']} shot={shot}")


# ── Main ─────────────────────────────────────────────────────────────────────

async def main(args):
    print(f"Parsing {os.path.basename(DOCX_PATH)} ...")
    questions = parse_docx(DOCX_PATH)

    img_paths = []
    if CFG["has_images"]:
        print("Extracting images ...")
        img_paths = extract_images(DOCX_PATH, IMG_DIR)

    if CONTENT == "comprehension" and questions:
        print("Rendering passage image ...")
        os.makedirs(IMG_DIR, exist_ok=True)
        passage_img = os.path.join(IMG_DIR, "comprehension_passage.png")
        render_text_image(questions[0]["passage"], passage_img)
        print(f"  passage -> {passage_img}")
        for q in questions:
            q["image"] = passage_img

    if not preflight_check(questions, img_paths,
                           skip_prompt=args.dry_run or args.no_submit or args.yes):
        sys.exit(1)

    upload_qs = questions
    if args.start or args.end:
        lo = args.start or 1
        hi = args.end or max(q["num"] for q in questions)
        upload_qs = [q for q in questions if lo <= q["num"] <= hi]
        print(f"\nFiltered to Q{lo}-Q{hi}: {len(upload_qs)} questions\n")

    if args.dry_run:
        print("\n[DRY RUN — no browser, no uploads]\n")
        return

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False)
        page = await browser.new_page()
        await page.set_viewport_size({"width": 1400, "height": 1000})

        async def on_response(resp):
            if "upload-image" in resp.url:
                print(f"    [net] upload-image -> {resp.status}", flush=True)
        page.on("response", on_response)

        await login(page)

        failed = []
        for i, q in enumerate(upload_qs):
            try:
                await upload_question(page, q, img_paths, False, args.no_submit)
            except Exception as e:
                print(f"x  ({e})")
                failed.append(q["num"])

            if i < len(upload_qs) - 1 and DELAY_MIN > 0 and not args.no_submit:
                delay = random.randint(DELAY_MIN, DELAY_MAX)
                print(f"   waiting {delay}s before next question ...", flush=True)
                await asyncio.sleep(delay)

        await browser.close()

    print(f"\n{'=' * 62}")
    ok = len(upload_qs) - len(failed)
    print(f"Done: {ok}/{len(upload_qs)} processed")
    if failed:
        print(f"Failed: Q{', Q'.join(map(str, failed))}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--no-submit", action="store_true")
    parser.add_argument("--yes", action="store_true",
                        help="skip the interactive confirmation prompt")
    parser.add_argument("--start", type=int)
    parser.add_argument("--end", type=int)
    asyncio.run(main(parser.parse_args()))
