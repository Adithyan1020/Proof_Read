#!/usr/bin/env python3
"""
Temples of Kerala - content proof-checker (follows the "Checklist for Temple Data Entry").

Checks the CONTENT of a laid-out PDF (same template as 306-315.pdf / 326-340.pdf /
379-390.pdf). Font sizes, spacing and margins are not checked.

Errors: spelling mistakes; missing, extra or misplaced full stops and commas; spacing; and
words the book must not use (slave, demon, serpent god, monkey king, visitor).
Everything else (grammar, missing content, order, layout) is a warning.

Always checked (no API needed)
  * temple count and numbering, footer wording 'Kerala X to Y'
  * title wording, location line 'Place, Taluk, Dist. District.'
  * full stops, commas and spacing (listed first for every temple): missing space after a
    comma or full stop, space before a comma or full stop, two or more spaces between
    words, no comma before 'and'
  * spelling: British spelling, names spelt differently from the title (and, with --ai,
    every spelling mistake the AI finds)
  * Key highlights: bullet points (the map link line need not be one); railway station;
    government and local buses; parking; accommodation; dining; special
    instructions; contact details; map link. Distances from nearby towns are optional.
  * at least 7 photographs per temple
  * district and state: not named anywhere in the text (the line under the title gives the district)
  * Festivals: 2 or 3 paragraphs, not more
  * language rules: British spelling, no comma before 'and', 'Asura' not
    'demon', 'Naga Devatha' not 'serpent gods', never 'monkey king', 'devotees' not 'visitors', 'Lord Hanuman / Hanuman Swamy',
    'sub deity' not 'subsidiary deity', never the term 'slave', 'am/pm', repeated words,
    name spellings

With --ai (an AI model reads every temple: Claude Haiku 5.5 via aicredits.in, Groq as free backup)
  * order: Introduction > History > Legend > Architecture > Festivals >
    Offerings > Timings > Key highlights, and missing sections
  * Introduction: 4-5+ sentences, location, main deity, significance
  * History: when it was built, who built it, who administers it now (and any historical
    importance and renovations); dates or periods, no legend mixed in
  * Legend: given
  * Architecture, in three parts: from the road up to the Sreekovil (entrance > pathway >
    flagpost > mandapas > Nalambalam > path to Sreekovil); the Sreekovil itself (shape >
    art > main deity); the sub deities
  * Festivals: English month, a short description of each
  * Offerings: at least 3 main offerings; one line on each is enough, or none
  * Timings: the 8 items in order (opening ... closing pooja, then closing time)
  * grammar, punctuation, British English, contradictions between paragraphs
  Long content is not flagged, except a Festivals section of more than 3 paragraphs.
  Without --ai the section order is only a keyword guess.

Usage:
    python proofcheck.py file1.pdf [file2.pdf ...]      (or a folder)
    python proofcheck.py *.pdf --ai                     (full check with the AI)
    python proofcheck.py *.pdf --ai --provider groq     (Groq only: free, but a weaker review)
    python proofcheck.py *.pdf -v                       (also list each paragraph and its section)

--ai needs  pip install anthropic  and, in the .env file next to this script:
    AICREDITS_API_KEY=...    Claude, the main AI (paid; stops at MONTHLY_LIMIT_INR a month)
    GROQ_API_KEY=gsk_...     Groq, the free backup when Claude cannot answer
AI results are cached in .proofcheck_ai_cache.json next to the PDFs, so
re-running an unchanged document costs nothing.

Inputs: PDF (laid-out book pages) and Word files (.docx, or .doc via LibreOffice).
A Word file may hold one temple or several; each entry starts at its title.
If a Word entry uses section headings (INTRODUCTION, HISTORY, LEGEND, ...),
the section order is checked exactly from them, even without --ai.

Output, next to each input file:
  <name>_proofcheck.txt  - the report; every issue ends with where it is:
                           PDF: viewer page, e.g. [p12]   Word: paragraph, e.g. [para 7: "The circular..."]
  <name>_marked.pdf      - PDF copy, each issue highlighted (red = error, yellow = warning) with a note
  <name>_marked.docx     - Word copy, each issue highlighted (pink = error, yellow = warning)
                           with a Word comment explaining it
Word paragraph numbers count only paragraphs that contain text.
Requires: pip install pymupdf
"""
import argparse
import difflib
import hashlib
import json
import os
import re
import sys
import threading
import time
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pymupdf

# ================================================================ CHECKLIST RULES
SECTIONS = ["Introduction", "History", "Legend", "Architecture",
            "Festivals", "Offerings", "Timings", "Key highlights"]
BODY_SECTIONS = SECTIONS[:7]               # Key highlights is found from the layout

INTRO_MIN_SENTENCES = 4
OFFERINGS_MIN = 3
FESTIVALS_MAX_PARAGRAPHS = 3        # the only upper limit: other long content is never flagged
MIN_PHOTOS = 7

# One paragraph each: the walk in from the road, the Sreekovil itself, the sub deities.
ARCHITECTURE_PARTS = [
    ["Entrance as seen from the road", "Pathway to the temple", "Flagpost / Dwajasthambam",
     "Mandapas and other structures", "Nalambalam", "Pathway to the Sreekovil"],
    ["Sreekovil shape and speciality", "Murals, carvings, sculptures", "Main deity and idol"],
    ["Sub deities and their locations"]]
HISTORY_ITEMS = ["when it was built", "who built it", "historical importance", "important renovations",
                 "who administers the temple now"]
HISTORY_OPTIONAL = {"historical importance", "important renovations"}   # not every temple has these
TIMING_ORDER = ["Morning opening time", "Opening pooja", "Noon pooja", "Noon closing time",
                "Evening reopening time", "Evening pooja", "Closing pooja", "Evening closing time"]

KEY_HIGHLIGHT_ITEMS = {
    "railway station distance": r"railway|station",
    "government bus service": r"ksrtc|government|govt\.?|state transport",
    "local bus service": r"local bus|private bus|local\b.*\bbus|bus.*\blocal",
    "parking": r"\bpark",
    "accommodation": r"accommodation|lodg|guest ?house|\bstay\b|hotels?",
    "dining / food": r"\bfood|dining|restaurant|canteen|eateries|hotels?",
    "special instructions for devotees": r"dress|instruction|requested|must\b|should\b|not allowed|"
                                         r"prohibit|permitted|mobile phone|footwear",
    "contact details": r"contact|phone|\+91|\b\d{10,}\b",
}
KEY_HIGHLIGHT_OPTIONAL = {"special instructions for devotees"}   # not every temple has this
MAPS_URL_RE = re.compile(r"https?://(maps\.app\.goo\.gl|goo\.gl/maps|www\.google\.[a-z.]+/maps)/\S+")
SUBTITLE_RE = re.compile(r"^[A-Z][\w'\- ]*(, [A-Z][\w'\- ]*)*, Dist\. [A-Z][a-z]+\.?$")
SUBTITLE_ENDS_WITH_PERIOD = True
FOOTER_FORMAT = "Kerala {first} to {last}"
# The district and state are not named in the text. 'Kerala' describing something else
# ('Kerala style', 'architecture of Kerala') or in a name ('Kerala Varma') is fine.
DISTRICTS = ("Thiruvananthapuram|Kollam|Pathanamthitta|Alappuzha|Kottayam|Idukki|Ernakulam|Thrissur|Palakkad|"
             "Malappuram|Kozhikode|Wayanad|Kannur|Kasaragod|Kasargod")
DISTRICT_STATE_RE = re.compile(
    rf"\b(?:{DISTRICTS})\s+[Dd]istrict\b(?!\s+[A-Z])|\b[Dd]istrict of (?:{DISTRICTS})\b|\bDist\.? (?:{DISTRICTS})\b|"
    r"\b[Ss]tate of Kerala\b|\bKerala [Ss]tate\b(?!\s+[A-Z])|"
    r"(?:\b[\w'’]+,?\s+){0,2}(?<!style of )(?<!styles of )(?<!architecture of )(?<!tradition of )(?<!traditions of )"
    r"\bKerala\b(?=\s*(?:[.,;:)]|$)|['’]s\b(?! (?:traditional|architect|style))|"
    r"\s+(?:and|or|is|was|are|were|has|have|with|that|which|who|where|for|to|from|in|on|at|by|as|during|dedicated|known)\b)")
SMALL_WORDS = {"of", "and", "the", "at", "in", "on", "a", "an"}

ENGLISH_MONTHS = r"\b(January|February|March|April|May|June|July|August|September|October|November|December)\b"
# Users from other states do not use Malayalam months: AI findings about them are not shown.
MALAYALAM_MONTH_RE = re.compile(r"\bMalayalam (?:calendar )?months?\b", re.I)
DATE_OR_PERIOD = (r"\b(1[0-9]{3}|20[0-2][0-9])s?\b|\b\d{1,2}(st|nd|rd|th)[- ]century\b|\bcentur(y|ies)\b|"
                  r"\b(AD|CE|BC|BCE)\b|\bera\b|\bperiod\b|\bdynasty\b|\breign\b|\binscription")

# American -> British spellings (whole words, case-insensitive).
# Word families are expanded with their endings; words valid in British English with
# another meaning (tire, curb, practice) are left out.
def _spellings():
    out = {}
    # -or -> -our. Endings like -ous, -ary, -ific are left out: "humorous", "honorary" are British too.
    for us in ["color", "honor", "favor", "neighbor", "labor", "behavior", "harbor", "vapor", "armor",
               "rumor", "splendor", "fervor", "valor", "vigor", "odor", "savior", "parlor", "flavor",
               "humor", "endeavor", "clamor", "candor", "demeanor", "ardor", "rancor", "tumor"]:
        uk = us[:-2] + "our"
        for end in ["", "s", "ed", "ing", "ful", "fully", "less", "able", "ably", "er", "ers",
                    "ite", "ites", "hood", "hoods", "ly", "ist", "ists"]:
            out[us + end] = uk + end
    out["armory"], out["armories"] = "armoury", "armouries"
    # -er -> -re ("meter" is handled in SPELLING_CONTEXT: a water meter is a meter)
    for us in ["center", "theater", "fiber", "liter", "kilometer", "centimeter", "millimeter",
               "caliber", "saber", "somber", "specter", "scepter", "luster", "meager",
               "sepulcher", "miter", "maneuver"]:
        uk = "manoeuvre" if us == "maneuver" else us[:-2] + "re"
        out[us], out[us + "s"] = uk, uk + "s"
        out[us + "ed"], out[us + "ing"] = uk[:-1] + "ed", uk[:-1] + "ing"
    out["centerpiece"], out["centerpieces"] = "centrepiece", "centrepieces"
    # final l doubled before an ending
    for base in ["travel", "cancel", "label", "model", "fuel", "jewel", "level", "marvel", "signal",
                 "quarrel", "counsel", "total", "channel", "tunnel", "duel", "rival", "equal", "panel",
                 "pedal", "shovel", "dial", "enamel", "grovel", "revel", "swivel", "chisel", "bevel",
                 "pencil", "spiral", "initial", "barrel", "kennel", "funnel", "tassel", "unravel"]:
        for end in ["ed", "ing", "er", "ers"]:
            out[base + end] = base + "l" + end
    out["counselor"], out["counselors"] = "counsellor", "counsellors"
    out["jeweler"], out["jewelers"], out["jewelry"] = "jeweller", "jewellers", "jewellery"
    out["marvelous"], out["marvelously"] = "marvellous", "marvellously"
    for end in ["ed", "ing", "er", "ers"]:
        out["worship" + end] = "worshipp" + end
        out["kidnap" + end] = "kidnapp" + end
    # -yze -> -yse (-ize is found by a pattern in language_rules)
    for base in ["analy", "paraly", "cataly", "dialy"]:
        for end in ["ze", "zes", "zed", "zing", "zer", "zers"]:
            out[base + end] = base + "s" + end[1:]
    # -og -> -ogue, -se/-ce
    for us in ["catalog", "dialog", "analog", "prolog", "epilog", "monolog"]:
        out[us], out[us + "s"] = us + "ue", us + "ues"
    for us, uk in [("defense", "defence"), ("offense", "offence"), ("pretense", "pretence")]:
        out[us], out[us + "s"] = uk, uk + "s"
    # single words and small families
    for us, uk in {
        "gray": "grey", "grays": "greys", "grayish": "greyish", "graying": "greying",
        "mold": "mould", "molds": "moulds", "molded": "moulded", "molding": "moulding",
        "moldings": "mouldings", "moldy": "mouldy", "smolder": "smoulder", "smoldering": "smouldering",
        "molt": "moult", "plow": "plough", "plows": "ploughs", "plowed": "ploughed", "plowing": "ploughing",
        "program": "programme", "programs": "programmes", "aluminum": "aluminium", "cozy": "cosy",
        "ax": "axe", "sulfur": "sulphur", "sulfuric": "sulphuric",
        "archeology": "archaeology", "archeological": "archaeological",
        "archeologist": "archaeologist", "archeologists": "archaeologists",
        "esthetic": "aesthetic", "esthetics": "aesthetics", "aging": "ageing",
        "acknowledgment": "acknowledgement", "acknowledgments": "acknowledgements",
        "judgment": "judgement", "judgments": "judgements",
        "enroll": "enrol", "enrolls": "enrols", "enrollment": "enrolment",
        "fulfill": "fulfil", "fulfills": "fulfils", "fulfillment": "fulfilment",
        "instill": "instil", "instills": "instils", "distill": "distil", "distills": "distils",
        "enthrall": "enthral", "enthralls": "enthrals",
        "installment": "instalment", "installments": "instalments",
        "skillful": "skilful", "skillfully": "skilfully", "willful": "wilful", "willfully": "wilfully",
        "practicing": "practising", "practiced": "practised",
        "woolen": "woollen", "woolens": "woollens",
        "skeptic": "sceptic", "skeptics": "sceptics", "skeptical": "sceptical", "skepticism": "scepticism",
        "pajamas": "pyjamas", "mustache": "moustache", "donut": "doughnut", "donuts": "doughnuts",
        "airplane": "aeroplane", "airplanes": "aeroplanes", "sanitarium": "sanatorium",
        "artifact": "artefact", "artifacts": "artefacts",
    }.items():
        out[us] = uk
    return out


US_TO_UK = _spellings()
# Words flagged only in some contexts: word -> (British form, words before it that mean
# it is correct as written, words after it that mean the same). Compared in lower case.
SPELLING_CONTEXT = {
    "meter": ("metre", {"water", "gas", "electricity", "electric", "parking", "taxi", "speed",
                        "light", "flow", "power", "exposure"}, {"reading", "readings", "box"}),
    "meters": ("metres", {"water", "gas", "electricity", "electric", "parking", "taxi", "speed",
                          "light", "flow", "power", "exposure"}, {"reading", "readings", "box"}),
    # British: licence is the noun, license the verb ("to license", "will license")
    "license": ("licence", {"to", "will", "would", "may", "must", "shall", "can", "not"}, set()),
}
for _w in SPELLING_CONTEXT:
    US_TO_UK.pop(_w, None)
IZE_EXCEPTIONS = {"size", "seize", "prize", "capsize", "maize", "baize", "downsize", "oversize", "resize",
                  "assize", "citiz"}

# ======================================================== LAYOUT DETECTION ONLY
# Words with more than one accepted spelling: an entry should use one of them throughout.
# Whole words only, case ignored; add a group whenever a new mix-up turns up.
VARIANT_SPELLINGS = [
    ["Pooja", "Puja"], ["Poojas", "Pujas"],
    ["Saraswati", "Saraswathi", "Sarasvati"],
    ["Ganapathy", "Ganapathi", "Ganapati"],
    ["Sreekovil", "Srikovil", "Sreekoil", "Srikoil"],
    ["Bhagavathy", "Bhagavathi", "Bhagavati"],
    ["Ayyappa", "Ayyappan"],
    ["Sastha", "Shastha", "Sasta", "Shasta"],
    ["Shiva", "Siva"], ["Shivaratri", "Sivaratri", "Shivarathri", "Sivarathri"],
    ["Nalambalam", "Naalambalam"],
    ["Dwajasthambam", "Dhwajasthambam", "Dhwajasthambham", "Dwajasthambham"],
    ["Devaswom", "Devaswam"],
    ["Nivedyam", "Naivedyam", "Nivedya", "Naivedya"],
    ["Deeparadhana", "Deepaaradhana", "Deeparadhanai"],
    ["Prasadam", "Prasad"],
    ["Payasam", "Paayasam"], ["Paalpayasam", "Palpayasam"],
    ["Theertham", "Thirtham", "Tirtham"],
    ["Utsavam", "Ulsavam", "Uthsavam"],
    ["Pradakshina", "Pradakshinam"],
    ["Chuttambalam", "Chuttampalam"],
    ["Balikkallu", "Balikkal"],
    ["Navaratri", "Navarathri"],
    ["Vijayadashami", "Vijayadasami"],
    ["Ekadashi", "Ekadasi"],
    ["Abhishekam", "Abhishekham"],
    ["Mahavishnu", "Maha Vishnu"],
]

TITLE_COLOR = 0xBD081B
COLOR_TOLERANCE = 24
BULLET_CHARS = {"•", "", "", "�", "▪", "●", "◦", "", "-", "–", "*"}

# ==================================================================== AI (--ai)
# Main AI: Claude Haiku 5.5 through the aicredits.in gateway (paid in rupees, key AICREDITS_API_KEY).
# Backup: Groq's free tier (key GROQ_API_KEY), used when Claude cannot answer: the monthly limit
# is reached, the balance is used up, the service is down, or there is no key.
AI_PROVIDER = "claude"              # main AI: "claude" or "groq"
AI_BACKUP = "groq"                  # "" = no backup
AI_LABEL = "AI"

CLAUDE_MODEL = "claude-haiku-5-5"
CLAUDE_BASE_URL = "https://api.aicredits.in"   # "" = Anthropic directly, with ANTHROPIC_API_KEY
CLAUDE_EFFORT = "high"              # low / medium / high: how hard Claude thinks (thinking is billed as output)
CLAUDE_WORKERS = 4                  # temples checked at the same time
CLAUDE_MAX_OUTPUT = 32000           # reply allowance, thinking included
# Rs per million tokens (input, output) on aicredits.in, checked 2026-12-11. They follow the
# USD/INR rate: check aicredits.in/pricing now and then.
CLAUDE_PRICES_INR = {
    "claude-haiku-5-5": (9.75, 48.74),
    "claude-sonnet-5-5": (194.96, 974.82),
}
MONTHLY_LIMIT_INR = 700             # no Claude requests once this month's spend reaches this (0 = no limit)
LIMIT_RESERVE_INR = 1.0             # kept free for each request still running, so the limit is not overshot
SPEND_FILE = Path(__file__).resolve().parent / ".proofcheck_ai_spend.json"   # spend per month, all runs

GROQ_MODEL = "openai/gpt-oss-120b"
GROQ_URL = "https://api.groq.com/openai/v1/chat/completions"
GROQ_EFFORT = "low"                 # low keeps each request inside the free tier limit
GROQ_TPM = 8000                     # tokens per minute on the Groq plan (free tier: 8000)
GROQ_MAX_OUTPUT = 6000              # reply allowance; made smaller automatically if Groq refuses the request
GROQ_MIN_OUTPUT = 1800              # below this the review cannot fit, so the request is not sent
AI_PROMPT_VERSION = "8"             # cached results are redone when this, the prompt or the tool changes

AI_SYSTEM = f"""You are the editor of the reference book "Temples of Kerala - Unique Features". You check one temple entry against the house checklist below and report what an editor must fix.

The entry arrives as numbered paragraphs, extracted from a two-column PDF; a paragraph may continue the one before it. The Key highlights list is checked separately and is not included.

CHECKLIST

Order of content: Introduction, History, Legend, Architecture, Festivals, Offerings, Timings.

Introduction: at least 4-5 sentences; a brief introduction to the temple, its location, main deity and significance. The district and state are not required: the place name alone gives the location.

History: when the temple was built, who built it, any historical importance, any important renovations, and who administers it now. Only recorded, documented history, with years, dates, periods or documented events wherever possible. History must not be mixed with legends, myths or folktales.

Legend: the important legend or legends of the temple.

Architecture: three parts, each in this order. First, what a devotee sees from the road up to the Sreekovil: {"; ".join(ARCHITECTURE_PARTS[0])}. Second, the Sreekovil itself: {"; ".join(ARCHITECTURE_PARTS[1])}. Third, the sub deities: {"; ".join(ARCHITECTURE_PARTS[2])}. Each part is one paragraph, but a part that the page layout splits over two is fine. The main deity and the sub deities belong at the end of the architecture section, the main deity first and the sub deities after it: a main deity described before the sub deities is correct, never report it. A deity the entry presents as being as important as the main deity, or as the reason the temple is famous (such as Goddess Saraswati at a Dakshina Mookambika temple), is not a sub deity: her shrine may be described beside or right after the main deity, and must not be reported as a sub deity out of place. Items that do not exist at a temple may be absent.

Festivals: the important festivals and auspicious days, each yearly festival with the English month, a short description of each, and the religious or traditional significance of important days, in 2 or 3 paragraphs.

Offerings: at least 3 main offerings. One line about each is enough, and an offering given by name only is also fine: never report a missing description.

Timings, in this order: {"; ".join(TIMING_ORDER)}. Each pooja comes before the closing time that follows it.

General: British English grammar, spelling and punctuation; no comma immediately before "and". Use "Asura" instead of "demon"; "Naga Devatha" instead of "serpent gods"; the name (such as "Lord Hanuman" or "Sugriva") instead of "monkey king" or "monkey god"; "Lord Hanuman", "Hanuman Swamy" or "Anjaneya" instead of a bare "Hanuman"; "sub deity" instead of "subsidiary deity" ("sub-deity" with a hyphen is also fine: never report it). Use "devotees" instead of "visitors". Do not use the term "slave" (or "slavery", "enslaved"): rephrase it.

HOW TO REPORT

- labels: the one section each paragraph is mainly about. A passing mention of another topic does not change its section.
- missing_sections: sections with no content anywhere. Legend is missing only if no legend or traditional belief is given at all.
- misplaced: content that sits in the wrong place in the section order, with paragraph numbers, the section it belongs to, and where it should go. A brief cross-reference is not misplaced.
- introduction: whether the introduction gives the location, the main deity and the significance.
- history_missing: which of these the history section does not give. A period, a tradition about the builder, or a statement that the date or builder is not known counts as given.
- architecture_issues: items described out of the required order, the three parts themselves out of order (such as the Sreekovil paragraph coming before the paragraph on the way in from the road: always report this), parts mixed in one paragraph (such as sub deities in the Sreekovil paragraph), or main deity / sub deities placed outside the end of the architecture section.
- festival_issues: yearly festivals without an English month, or festivals without a short description. Never mention Malayalam months in a finding, missing or present: the readers come from other states and do not use them. Say only that the festival has no English month. Observances that come round every month or week (Ekadashi, Thiruvonam, Ayilyam, Moolam and other star days, Sankranthi, Fridays and other weekdays) have no month: never ask for one.
- offerings_count: how many distinct main offerings are given, by name or with a description.
- timings_missing: required timing items not given. timings_order_issues: items given out of order.
- content_issues: history mixed with legend; statements in the entry that contradict each other. Never report a claim for being unverified, unsourced or stated as fact without evidence: that is not checked. Quote the exact words.
LENGTH IS NEVER A PROBLEM: never report a section, paragraph, sentence or description for being long, detailed or not concise, or for having more paragraphs, sentences, festivals or offerings than the checklist suggests (the number of festival paragraphs is counted separately). Report only content that is missing or too short.

Report only real problems. Return empty lists when a part is fine."""

# Proofreading is a request of its own, so the language gets the AI's full attention.
LANGUAGE_RULES = """House style: never suggest adding a comma before "and"; time ranges such as 10:00–10:30 am take no spaces around the dash; Malayalam and Sanskrit words and names (Ushapooja, Uchapooja, Pinvilakku, Naga-raja) are spelt as the entry spells them: report them only when the entry spells the same word two different ways, and never split, join or re-hyphenate them. Report clear errors only, not style preferences. Skip American spellings, the comma before "and", lower-case am/pm and mixed spellings of common temple words (Puja and Pooja, Saraswati and Saraswathi and the like); those are checked separately."""
LANGUAGE_SYSTEM = f"""You are the proofreader of the reference book "Temples of Kerala - Unique Features". You read one temple entry and report its language errors. Only the language is your job: the content, its order and missing information are checked by someone else.

The entry arrives as numbered paragraphs, extracted from a two-column PDF or a Word file; a paragraph may continue the one before it.

Go through the entry one sentence at a time, from the first to the last, and check each sentence for:
1. spelling: misspelt English words, and the same name spelt two different ways in the entry;
2. commas: missing (such as after an introductory phrase, around a clause that adds information, or between the items of a list), extra (such as between a subject and its verb) or misplaced;
3. full stops: missing, extra or misplaced;
4. spacing: two words run together, no space after a comma or full stop, a space before one;
5. grammar: subject and verb agreement, tense, articles, prepositions, a wrong or missing word, a sentence that does not hold together;
6. other punctuation, and terminology.

British English. Use "Asura" instead of "demon"; "Naga Devatha" instead of "serpent gods"; the name (such as "Lord Hanuman" or "Sugriva") instead of "monkey king" or "monkey god"; "sub deity" instead of "subsidiary deity" ("sub-deity" is also fine). Use "devotees" instead of "visitors". Do not use the term "slave".

{LANGUAGE_RULES}

Report each error once, at most 40. Quote the exact words of the entry (a few words around the error), and give the same words corrected, changing only the error. type is spelling, comma, full stop, spacing, punctuation, grammar or terminology. Return an empty list when the entry has no errors."""
# Groq's free plan has no room for two requests, so there one request does both jobs.
GROQ_SYSTEM = f"""{AI_SYSTEM}

- language_issues: read every sentence and report spelling, comma, full stop and spacing errors first, then grammar and terminology. At most 25. Quote the exact words (a few words around the error) and give the corrected words. {LANGUAGE_RULES}"""

STR_LIST = {"type": "array", "items": {"type": "string"}}
AI_SCHEMA = {
    "type": "object",
    "properties": {
        "labels": {"type": "array", "items": {
            "type": "object",
            "properties": {"paragraph": {"type": "integer"},
                           "section": {"type": "string", "enum": BODY_SECTIONS}},
            "required": ["paragraph", "section"], "additionalProperties": False}},
        "missing_sections": {"type": "array", "items": {"type": "string", "enum": BODY_SECTIONS}},
        "misplaced": {"type": "array", "items": {
            "type": "object",
            "properties": {"paragraphs": {"type": "string"},
                           "section": {"type": "string", "enum": BODY_SECTIONS},
                           "problem": {"type": "string"}},
            "required": ["paragraphs", "section", "problem"], "additionalProperties": False}},
        "introduction": {
            "type": "object",
            "properties": {"gives_location": {"type": "boolean"},
                           "gives_main_deity": {"type": "boolean"},
                           "gives_significance": {"type": "boolean"}},
            "required": ["gives_location", "gives_main_deity", "gives_significance"],
            "additionalProperties": False},
        "history_missing": {"type": "array", "items": {"type": "string", "enum": HISTORY_ITEMS}},
        "architecture_issues": STR_LIST,
        "festival_issues": STR_LIST,
        "offerings_count": {"type": "integer"},
        "timings_missing": {"type": "array", "items": {"type": "string", "enum": TIMING_ORDER}},
        "timings_order_issues": STR_LIST,
        "content_issues": {"type": "array", "items": {
            "type": "object",
            "properties": {"category": {"type": "string", "enum": [
                               "history mixed with legend", "contradiction", "other"]},
                           "quote": {"type": "string"},
                           "problem": {"type": "string"}},
            "required": ["category", "quote", "problem"], "additionalProperties": False}},
    },
    "required": ["labels", "missing_sections", "misplaced", "introduction", "history_missing",
                 "architecture_issues", "festival_issues", "offerings_count", "timings_missing",
                 "timings_order_issues", "content_issues"],
    "additionalProperties": False,
}
LANGUAGE_SCHEMA = {
    "type": "object",
    "properties": {
        "language_issues": {"type": "array", "items": {
            "type": "object",
            "properties": {"type": {"type": "string", "enum": [
                               "spelling", "comma", "full stop", "spacing", "punctuation", "grammar", "terminology"]},
                           "quote": {"type": "string"},
                           "correction": {"type": "string"},
                           "reason": {"type": "string"}},
            "required": ["type", "quote", "correction", "reason"], "additionalProperties": False}},
    },
    "required": ["language_issues"],
    "additionalProperties": False,
}
GROQ_SCHEMA = dict(AI_SCHEMA, properties={**AI_SCHEMA["properties"], **LANGUAGE_SCHEMA["properties"]},
                   required=AI_SCHEMA["required"] + ["language_issues"])
CLAUDE_TOOL = {"name": "report_review", "description": "Submit the checklist review of this temple entry.",
               "input_schema": AI_SCHEMA, "strict": True}
# Kept out of AI_SYSTEM: the second check reads that too, and would then remove every language finding.
CLAUDE_TOOL_NOTE = ("\n\nNever report spelling, punctuation, grammar or terminology, or the number of sentences in the "
                    "introduction: those are checked separately."
                    "\n\nSubmit the review by calling the report_review tool once. Do not write it as text.")
LANGUAGE_EFFORT = "high"
LANGUAGE_TOOL = {"name": "report_language", "description": "Submit the language errors found in this temple entry.",
                 "input_schema": LANGUAGE_SCHEMA, "strict": True}
LANGUAGE_TOOL_NOTE = "\n\nSubmit the errors by calling the report_language tool once. Do not write them as text."

# Second check: a separate Claude call reads the entry again and removes findings that are wrong.
VERIFY = True                       # False = report the first review as it is
VERIFY_EFFORT = "medium"            # the second check needs less thinking than the review
VERIFY_SYSTEM = f"""You are the senior editor of the reference book "Temples of Kerala - Unique Features". Another editor has checked one temple entry and listed findings. Your job is to remove the findings that are wrong, so the data-entry team only sees real problems.

The other editor worked from these instructions, the first for the content and the second for the language:

<instructions>
{AI_SYSTEM}
</instructions>

<language_instructions>
{LANGUAGE_SYSTEM}
</language_instructions>

Read the entry and then every numbered finding. Reject a finding when:
- it misreads the entry: the words it quotes are not there, or the entry already does what the finding asks for;
- neither set of instructions asks for it, or it goes against the set it belongs to (for example asking for a month for an observance that comes round every month, or asking for the main deity to come after the sub deities);
- it is a style preference rather than a clear error, or it suggests a comma before "and";
- it says a claim is unverified, unsourced or lacks evidence (that is not checked);
- it repeats another finding: keep the clearest one and reject the repeats.

Keep every finding that is a real problem under the instructions, even when its wording breaks a rule (such as naming a Malayalam month). When unsure, keep it. Return only the rejected findings, each with its number and a short reason."""
VERIFY_TOOL = {"name": "report_rejections", "description": "Submit the findings that are wrong.", "strict": True,
               "input_schema": {"type": "object", "properties": {"rejected": {"type": "array", "items": {
                   "type": "object", "properties": {"id": {"type": "integer"}, "reason": {"type": "string"}},
                   "required": ["id", "reason"], "additionalProperties": False}}},
                   "required": ["rejected"], "additionalProperties": False}}
VERIFY_TOOL_NOTE = "\n\nSubmit your decision by calling the report_rejections tool once. Do not write it as text."
VERIFIED_LISTS = ["misplaced", "history_missing", "architecture_issues", "festival_issues",
                  "timings_order_issues", "content_issues", "language_issues"]

# Keyword weights for the guess used without --ai (lower-case regexes)
KEYWORDS = {
    "History": [
        (r"\bhistor\w*", 3), (r"\bcentur\w*", 2), (r"\byears old\b", 3), (r"\brecords?\b", 2),
        (r"\bconstructed\b", 2), (r"\brenovat\w*", 2), (r"\bdevaswom\b", 2), (r"\broyal\b", 1),
        (r"\brulers?\b", 2), (r"\bmanaged\b", 2), (r"\bfounded\b", 2), (r"\bestablished\b", 1),
        (r"\binscriptions?\b", 3), (r"\bdynast\w*", 3), (r"\bkingdom\b", 2), (r"\bera\b", 1),
        (r"\badministration\b", 2), (r"\bancient\b", 1), (r"\bbuilt\b", 1), (r"\bdates? back\b", 3),
        (r"\bmedieval\b", 2), (r"\bfamil(y|ies)\b", 1), (r"\bkings?\b", 1),
    ],
    "Legend": [
        (r"\blegends?\b", 4), (r"\bmyth\w*", 4), (r"\bpuran\w*", 3), (r"\bstory\b", 2),
        (r"\btale\b", 2), (r"\blore\b", 2), (r"\baccording to (tradition|belief)\b", 3),
        (r"\bdivine\b", 1), (r"\bappeared\b", 1), (r"\bsage\b", 2), (r"\bdevaprasnam\b", 2),
        (r"\bmanifest\w*", 1), (r"\bswayambhu\b", 1), (r"\bslay\w*|\bslew\b|\bkilled\b", 2),
        (r"\basura\b|\bdemon\b|\bdarika\b", 2), (r"\bvision\b|\bdream\b", 2),
    ],
    "Architecture": [
        (r"\barchitect\w*", 3), (r"\bsreekovil\b", 2), (r"\bnalambalam\b", 2), (r"\bmandapam\b", 2),
        (r"\broofs?\b", 2), (r"\bpillars?\b", 2), (r"\bgopuram\b", 3), (r"\bpadippura\b", 3),
        (r"\bchuttambalam\b", 2), (r"\bbalikkallu\b", 2), (r"\bflagstaff\b|\bdhwaja\w*|\bkodimaram\b", 2),
        (r"\bwalls?\b", 1), (r"\bcarv\w*", 2), (r"\bsculpt\w*", 1), (r"\bgranite\b|\blaterite\b", 2),
        (r"\bplinth\b|\bfoundation\b", 2), (r"\bstorey\b|\btiered\b", 2), (r"\bmurals?\b", 2),
        (r"\bsub-?deit\w*", 3), (r"\benshrined\b", 2), (r"\bsub-?shrines?\b", 3), (r"\bidols?\b", 1),
        (r"\bfacing (east|west|north|south)\b", 2),
    ],
    "Festivals": [
        (r"\bfestivals?\b", 3), (r"\butsavam\b|\bmahotsavam\b", 3), (r"\baarattu\b|\barattu\b|\bkodiyettam\b", 3),
        (r"\bcelebrat\w*", 2), (r"\bnavarath?ri\b", 2), (r"\bshivarat\w*|\bsivarat\w*", 2),
        (r"\bvishu\b|\bonam\b", 2), (r"\bprocession\w*", 2), (r"\bmalayalam month\b", 2), (r"\bannual\b", 1),
    ],
    "Offerings": [
        (r"\bofferings?\b", 3), (r"\bvazhipad\w*", 4), (r"\bpayasam\b", 2), (r"\bpushpanjali\b", 2),
        (r"\barchana\b", 2), (r"\bnivedy\w*", 1), (r"\bhomam\b", 1), (r"\bneerajanam\b", 2),
        (r"\boffer(ed)?\b", 1), (r"\bdosham\b", 2), (r"\bthulabharam\b|\bguruthi\b|\bmuttarukkal\b", 2),
    ],
    "Timings": [
        (r"\b\d{1,2}[:.]\d{2}\s*(a\.?m|p\.?m)\b", 4), (r"\b\d{1,2}\s*(a\.?m|p\.?m)\b", 3),
        (r"\bopens?\b|\bcloses?\b|\breopens?\b", 2), (r"\bnirmal\w*", 2), (r"\busha pooja\b", 2),
        (r"\bucha pooja\b", 2), (r"\bathazha pooja\b", 2), (r"\bdeeparadhana\b", 2),
        (r"\bdaily (rituals|poojas?)\b", 3), (r"\btimings?\b", 3),
    ],
}
CLASSIFY_MIN_SCORE = 3


# ======================================================================= HELPERS
def rgb(c):
    return (c >> 16) & 255, (c >> 8) & 255, c & 255


def color_ok(c, ref):
    return all(abs(a - b) <= COLOR_TOLERANCE for a, b in zip(rgb(c), rgb(ref)))


def short(t, n=60):
    t = " ".join(t.split())
    return t if len(t) <= n else t[: n - 3] + "..."


def plain(t):
    """Text for comparing a quote with the entry: one kind of quote mark, dash and space, lower case."""
    t = re.sub(r"[‘’]", "'", re.sub(r"[“”]", '"', re.sub(r"[‐‑–—]", "-", t)))
    return " ".join(t.lower().split()).strip(" .")


def page_list(pages):
    pages = sorted(set(pages))
    out, i = [], 0
    while i < len(pages):
        j = i
        while j + 1 < len(pages) and pages[j + 1] == pages[j] + 1:
            j += 1
        out.append(str(pages[i]) if i == j else f"{pages[i]}-{pages[j]}")
        i = j + 1
    return ", ".join(out)


def sentences(text):
    text = re.sub(r"\b(Dist|St|Sri|Dr|Mr|Mrs|No|approx|e\.g|i\.e)\.", r"\1", text)
    return [s for s in re.split(r"(?<=[.!?])\s+(?=[A-Z\"'(])", text.strip()) if len(s.split()) >= 3]


MARK_COLORS = {"ERROR": (1.0, 0.55, 0.55), "WARN": (1.0, 0.88, 0.2)}
WORD_STRIP = ".,;:!?()[]{}\"'“”‘’"


def find_word(page, word, skip_prev=(), skip_next=()):
    """Rectangles of whole-word matches on a PDF page (case-insensitive)."""
    words = page.get_text("words")
    out = []
    for i, w in enumerate(words):
        if w[4].strip(WORD_STRIP).lower() != word.lower():
            continue
        prev = words[i - 1][4].strip(WORD_STRIP) if i else ""
        nxt = words[i + 1][4].strip(WORD_STRIP) if i + 1 < len(words) else ""
        if prev in skip_prev or nxt in skip_next:
            continue
        out.append(pymupdf.Rect(w[:4]))
    return out


def find_quote(page, quote):
    """Rectangles of a phrase on a PDF page; tries the full quote, then its start and its end."""
    quote = " ".join(quote.split())
    if " " not in quote:
        return find_word(page, quote) or page.search_for(quote)
    hits = page.search_for(quote)
    if hits:
        return hits
    words = quote.split()
    for part in (" ".join(words[:7]), " ".join(words[-7:])):
        if len(part) >= 12:
            hits = page.search_for(part)
            if hits:
                return hits
    return []


class PdfMarker:
    """Highlights and notes in a PDF. Locations are (page index, Rect)."""

    def __init__(self, doc):
        self.doc = doc

    def mark(self, level, note, quote, pages, word, rects, anchor):
        hits = list(rects)
        for p in pages:
            if quote:
                hits += [(p, r) for r in find_quote(self.doc[p], quote)]
            elif word:
                hits += [(p, r) for r in find_word(self.doc[p], *word)]
        found = []
        for p, r in hits:
            page = self.doc[p]
            a = page.add_highlight_annot(r)
            a.set_colors(stroke=MARK_COLORS[level])
            a.set_info(content=note, title="Proof-check")
            a.update()
            found.append(p)
        if not hits and anchor is not None:
            p, r = anchor
            page = self.doc[p]
            a = page.add_text_annot(pymupdf.Point(max(r.x0 - 18, 2), r.y0), note, icon="Comment")
            a.set_colors(stroke=MARK_COLORS[level])
            a.set_info(title="Proof-check")
            a.update()
            found.append(p)
        return found, len(hits) or len(found)

    def label(self, found):
        return f"p{page_list([p + 1 for p in found])}"


class Report:
    """Collects report lines; a marker (PDF or Word) puts a matching highlight or note into the file."""

    def __init__(self, counts=None, marker=None, marks=None):
        self.lines = []
        self.counts = counts if counts is not None else Counter()
        self.marker = marker
        self.marks = marks if marks is not None else Counter()

    def head(self, text):
        self.lines += ["", text, "-" * len(text)]

    def add(self, level, msg, quote=None, pages=(), word=None, rects=(), anchor=None):
        """
        quote  - phrase to highlight in `pages` (PDF page indexes, or Word paragraph indexes)
        word   - (word, skip_prev, skip_next) whole-word match in `pages`
        rects  - [(location, area)] places to highlight
        anchor - (location, area) where a note goes if nothing above is found
        """
        self.counts[level] += 1
        where = ""
        if self.marker is not None and level in MARK_COLORS:
            found, n = self.marker.mark(level, f"{level}: {msg}", quote, pages, word, rects, anchor)
            self.marks[level] += n
            if found:
                where = f"  [{self.marker.label(found)}]"
        tag = {"ERROR": "[ERROR]", "WARN": "[WARN] ", "OK": "[OK]   ", "INFO": "[INFO] "}[level]
        self.lines.append(f"  {tag} {msg}{where}")

    def text(self):
        """The report. Within each temple errors come first, then warnings."""
        out, run = [], []
        for line in "\n".join(self.lines).split("\n"):
            if ITEM_LINE_RE.match(line) or line.startswith("        "):
                run.append(line)
                continue
            out += order_issues(run) + [line]
            run = []
        return "\n".join(out + order_issues(run))


ITEM_LINE_RE = re.compile(r"^  \[(ERROR|WARN|OK|INFO)\]")
FIRST_ISSUES = re.compile(r"(Full stop|Comma|Spacing|Punctuation)\b")
SPELLING_ISSUES = re.compile(r"(Spelling|British spelling)\b")


def issue_priority(line):
    msg = line[10:]
    return 0 if FIRST_ISSUES.match(msg) else 1 if SPELLING_ISSUES.match(msg) else 2


def order_issues(run):
    """Errors first, then issue lines sorted by importance (keeping their order otherwise); listing lines after them."""
    items = [l for l in run if ITEM_LINE_RE.match(l)]
    return sorted(items, key=lambda l: (not l.startswith("  [ERROR]"), issue_priority(l))) + [l for l in run if not ITEM_LINE_RE.match(l)]


# ================================================================ PAGE PARSING
def page_items(page):
    """Spans with a layout role, text blocks, photo rectangles and small drawn shapes of one page."""
    h, w = page.rect.height, page.rect.width
    spans = []
    for b in page.get_text("dict")["blocks"]:
        if b.get("type") != 0:
            continue
        for l in b["lines"]:
            for i, s in enumerate(l["spans"]):
                if not s["text"].strip():
                    continue
                spans.append({"text": s["text"], "font": s["font"], "size": s["size"], "color": s["color"],
                              "bbox": s["bbox"], "y0": s["bbox"][1], "x0": s["bbox"][0],
                              "line_start": i == 0})
    for s in spans:
        y0, y1 = s["bbox"][1], s["bbox"][3]
        t = s["text"].strip()
        reddish = rgb(s["color"])[0] > 150 and rgb(s["color"])[2] < 80
        if y1 < 40 and re.fullmatch(r"\d{2,4}", t):
            s["role"] = "header"
        elif y0 > h - 45 and (re.fullmatch(r"\d{1,3}", t) or t.lower().startswith("kerala")):
            s["role"] = "pagenum" if t.isdigit() else "footer"
        elif MAPS_URL_RE.search(t) or t.startswith("http"):
            s["role"] = "url"
        elif t.lower().startswith("key highlight"):
            s["role"] = "keyhl"
        elif "Bold" in s["font"] and s["size"] >= 23 and (color_ok(s["color"], TITLE_COLOR) or reddish):
            s["role"] = "title"
        elif "Bold" in s["font"] and 16 <= s["size"] < 23 and reddish:
            s["role"] = "subtitle"
        else:
            s["role"] = "body"
    blocks = [{"bbox": b[:4], "text": b[4]} for b in page.get_text("blocks")
              if b[6] == 0 and b[4].strip() and 40 <= b[1] <= h - 45]
    photos = []
    for img in page.get_images(full=True):
        for r in page.get_image_rects(img[0]):
            if r.is_valid and not r.is_empty and r.width > 60 and r.height > 60 and r.width < w * 0.95:
                photos.append(r)
    dots = [d["rect"] for d in page.get_drawings() if d["rect"].width < 9 and d["rect"].height < 9]
    return {"spans": spans, "blocks": blocks, "photos": photos, "dots": dots}


def is_cover(pg):
    return any(s["size"] > 45 and "KERALA" in s["text"].upper() for s in pg["spans"])


def build_paragraphs(pages_blocks):
    """Join text blocks into paragraphs in reading order (top to bottom per page)."""
    pars = []
    for pno, blocks in pages_blocks:
        for b in sorted(blocks, key=lambda b: (round(b["bbox"][1]), b["bbox"][0])):
            t = " ".join(re.sub(r"(?<=\w)-\s*\n\s*(?=\w)", "-", b["text"]).split())   # "foot-" + "tall": one word
            area = (pno, pymupdf.Rect(b["bbox"]))
            if pars and not re.search(r"[.!?:)\"'”’]$", pars[-1]["text"]):
                pars[-1]["text"] += " " + t
                pars[-1]["areas"].append(area)
            else:
                pars.append({"page": pno, "text": t, "areas": [area]})
    return pars


def par_areas(pars, idxs):
    """Highlight areas for the paragraphs with these 0-based indexes."""
    return [a for i in idxs if 0 <= i < len(pars) for a in pars[i]["areas"]]


def par_anchor(pars, idxs, fallback):
    """Note position at the top-left of the first of these paragraphs."""
    for i in idxs:
        if 0 <= i < len(pars):
            return pars[i]["areas"][0]
    return fallback


# ============================================================ KEYWORD GUESS
def classify(par):
    low = par.lower()
    scores = {sec: sum(w * len(re.findall(p, low)) for p, w in pats) for sec, pats in KEYWORDS.items()}
    best = max(scores, key=scores.get)
    return best if scores[best] >= CLASSIFY_MIN_SCORE else None


def keyword_labels(pars):
    order = {s: i for i, s in enumerate(SECTIONS)}
    current = "Introduction"
    for i, p in enumerate(pars):
        p["section"] = "Introduction" if i == 0 else (classify(p["text"]) or current)
        current = p["section"]
    for i in range(1, len(pars) - 1):       # absorb one-paragraph jumps backwards
        a, b, c = pars[i - 1]["section"], pars[i]["section"], pars[i + 1]["section"]
        if b != a and b != c and order[b] < order[a]:
            pars[i]["section"] = a
    if len(pars) > 1 and order[pars[-1]["section"]] < order[pars[-2]["section"]]:
        pars[-1]["section"] = pars[-2]["section"]


def sequence(pars):
    seq = []
    for p in pars:
        if not seq or seq[-1] != p["section"]:
            seq.append(p["section"])
    return seq


def keyword_structure(rep, pars, verbose, title_anchor):
    keyword_labels(pars)
    seq = sequence(pars)
    order = {s: i for i, s in enumerate(SECTIONS)}
    missing = [s for s in BODY_SECTIONS if s not in seq]
    back, top = defaultdict(list), -1
    for i, p in enumerate(pars):
        if order[p["section"]] < top:
            back[p["section"]].append(i)
        top = max(top, order[p["section"]])
    rep.add("INFO", "Structure (keyword guess): " + " > ".join(seq))
    if missing:
        rep.add("WARN", f"Section(s) not found: {', '.join(missing)} (guess - run with --ai to confirm)",
                anchor=title_anchor)
    for sec, idxs in back.items():
        rep.add("WARN", f"Possibly out of order: {sec} paragraph after a later section (guess - run with --ai to confirm)",
                rects=par_areas(pars, idxs))
    district_state(rep, pars)
    intro = pars[0]["text"] if pars else ""
    n = len(sentences(intro))
    if pars and n < INTRO_MIN_SENTENCES:
        rep.add("WARN", f"Introduction: first paragraph has {n} sentence(s), checklist asks for at least "
                        f"{INTRO_MIN_SENTENCES}-5", anchor=par_anchor(pars, [0], title_anchor))
    if verbose:
        for i, p in enumerate(pars):
            rep.lines.append(f"        p{p['page'] + 1:<3} [{i + 1:>2}] {p['section']:<13} {short(p['text'], 50)}")


# ================================================================== AI CHECK
def load_dotenv(path=Path(__file__).resolve().parent / ".env"):
    """Read KEY=value lines from the .env file next to this script. Variables already set
    in the environment (e.g. on Render) win over the file."""
    try:
        lines = Path(path).read_text(encoding="utf-8-sig").splitlines()
    except OSError:
        return
    for line in lines:
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        name, value = line.split("=", 1)
        name = name.strip().removeprefix("export ").strip()
        value = value.strip().strip('"').strip("'")
        if name and name not in os.environ:
            os.environ[name] = value


load_dotenv()

AI_NAMES = {"claude": "Claude", "groq": "Groq"}


class AIChecker:
    """Sends each temple to the AI for the checklist review: the main AI first, the backup if it
    cannot answer. Results are cached on disk, so an unchanged temple is never sent twice."""

    def __init__(self, cache_path, model=None, provider=AI_PROVIDER):
        self.cache_path = Path(cache_path)
        try:
            self.cache = json.loads(self.cache_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            self.cache = {}
        self.keys = {"claude": os.environ.get("AICREDITS_API_KEY" if CLAUDE_BASE_URL else "ANTHROPIC_API_KEY", ""),
                     "groq": os.environ.get("GROQ_API_KEY", "")}
        self.keys = {k: v.strip() for k, v in self.keys.items()}
        self.models = {"claude": CLAUDE_MODEL, "groq": GROQ_MODEL}
        if model:
            self.models[provider] = model
        wanted = [provider] + ([AI_BACKUP] if AI_BACKUP and AI_BACKUP != provider else [])
        self.chain = [name for name in wanted if self.keys[name]]
        if not self.chain:
            sys.exit("--ai: no API key found. Put   AICREDITS_API_KEY=...   (Claude) and/or   GROQ_API_KEY=gsk_...\n"
                     "     in the .env file next to proofcheck.py (or set them as environment variables).")
        if self.chain[0] != provider:
            print(f"Note: no key for {AI_NAMES[provider]}, so {AI_NAMES[self.chain[0]]} checks every temple.",
                  file=sys.stderr)
        self.provider = self.chain[0]
        self.model = self.models[self.provider]
        if "claude" in self.chain:
            import anthropic                      # pip install anthropic
            self.anthropic = anthropic
            self.client = anthropic.Anthropic(api_key=self.keys["claude"], base_url=CLAUDE_BASE_URL or None)
        self.pool = ThreadPoolExecutor(max_workers=CLAUDE_WORKERS if self.provider == "claude" else 1)
        self.usage = {"calls": 0, "in": 0, "out": 0, "cost": 0.0, "paid": 0, "backup": 0}
        self._lock = threading.Lock()
        self._running = 0                         # Claude requests sent and not yet answered
        self.skip = {}                            # provider -> (skipped until this time, reason)

    def submit(self, title, pars):
        raw = json.dumps([self.provider, self.model, CLAUDE_EFFORT if self.provider == "claude" else GROQ_EFFORT,
                          AI_PROMPT_VERSION, AI_SYSTEM, CLAUDE_TOOL_NOTE, CLAUDE_TOOL, LANGUAGE_SYSTEM, LANGUAGE_TOOL, LANGUAGE_EFFORT,
                          title, [p["text"] for p in pars]])
        k = hashlib.sha256(raw.encode("utf-8")).hexdigest()
        kv = hashlib.sha256(json.dumps([k, self.models["claude"], VERIFY_EFFORT, VERIFY_SYSTEM, VERIFY_TOOL])
                            .encode("utf-8")).hexdigest() if self.verifies else None
        if (kv or k) in self.cache:
            return self.pool.submit(lambda: (self.cache[kv or k], None))
        return self.pool.submit(self._review, k, kv, title, pars)

    @property
    def verifies(self):
        return VERIFY and "claude" in self.chain

    def _review(self, k, kv, title, pars):
        """The content review and the proofreading side by side, then (if on) the second check of both.
        Each is cached on its own, so one that failed is retried next run without paying for the others."""
        user = f"Temple: {title}\n\n" + "\n\n".join(f"[{i + 1}] {p['text']}" for i, p in enumerate(pars))
        with ThreadPoolExecutor(max_workers=1) as side:
            language = side.submit(self._language, k + ":language", user)
            data, err = (self.cache[k], None) if k in self.cache else self._ask(k, user)
            found, lerr = language.result()
        if data is None:
            return data, err
        if found is not None:
            data = dict(data, language_issues=found)
        elif "language_issues" not in data:           # Groq's review already includes the language
            return dict(data, language_issues=[], _language_error=lerr), None
        entry = plain(" ".join(p["text"] for p in pars))
        real = [l for l in data["language_issues"] if plain(l["quote"]) in entry]
        data = dict(data, language_issues=real)       # an error quoted from words that are not there is not real
        if not kv:
            return data, None
        verified, verr = self._verify(user, data)
        if verified is None:
            return dict(data, _verify={"error": verr}), None
        with self._lock:
            self.cache[kv] = verified
        return verified, None

    def _language(self, kl, user):
        """The proofreading request (Claude only): a list of language errors, or None and the reason."""
        if kl in self.cache:
            return self.cache[kl], None
        until, why = self.skip.get("claude", (0, "")) if "claude" in self.chain else (float("inf"), "no Claude key")
        if time.time() < until:
            return None, why
        res, err = self._claude(user, LANGUAGE_SYSTEM + LANGUAGE_TOOL_NOTE, LANGUAGE_TOOL, LANGUAGE_EFFORT, main=False)
        if res is None:
            return None, err
        with self._lock:
            self.cache[kl] = res.get("language_issues", [])
        return self.cache[kl], None

    def _verify(self, user, data):
        """Ask Claude which findings are wrong and return the review without them."""
        findings = [(f, i) for f in VERIFIED_LISTS for i in range(len(data.get(f, [])))]
        if not findings:
            return dict(data, _verify={"dropped": []}), None
        lines = []
        for n, (f, i) in enumerate(findings, 1):
            item = data[f][i]
            if f == "misplaced":
                text = f"Order: paragraph(s) {item['paragraphs']} ({item['section']}): {item['problem']}"
            elif f == "history_missing":
                text = f"History does not give: {item}"
            elif f == "content_issues":
                text = f"Content ({item['category']}): \"{item['quote']}\" - {item['problem']}"
            elif f == "language_issues":
                text = f"{item['type'].capitalize()}: \"{item['quote']}\" -> \"{item['correction']}\" ({item['reason']})"
            else:
                text = f"{f.split('_')[0].capitalize()}: {item}"
            lines.append(f"{n}. {text}")
        ask = f"{user}\n\nFINDINGS\n\n" + "\n".join(lines)
        until, why = self.skip.get("claude", (0, ""))
        if time.time() < until:
            return None, why
        res, err = self._claude(ask, VERIFY_SYSTEM + VERIFY_TOOL_NOTE, VERIFY_TOOL, VERIFY_EFFORT, main=False)
        if res is None:
            return None, err
        reasons = {r["id"]: r["reason"] for r in res.get("rejected", []) if 1 <= r.get("id", 0) <= len(findings)}
        out = {key: (list(v) if key in VERIFIED_LISTS else v) for key, v in data.items()}
        dropped = []
        for n in sorted(reasons, reverse=True):       # from the end, so earlier indexes stay valid
            f, i = findings[n - 1]
            dropped.append({"finding": lines[n - 1].split(". ", 1)[1], "reason": reasons[n]})
            del out[f][i]
        out["_verify"] = {"dropped": dropped[::-1]}
        return out, None

    def _ask(self, k, user):
        errs = []
        for i, name in enumerate(self.chain):
            until, why = self.skip.get(name, (0, ""))
            if time.time() < until:
                errs.append(f"{AI_NAMES[name]}: {why}")
                continue
            data, err = (self._claude if name == "claude" else self._groq)(user)
            if data is not None:
                with self._lock:
                    self.cache[k] = data
                    self.usage["backup"] += bool(i)
                return data, None
            errs.append(f"{AI_NAMES[name]}: {err}")
        return None, "; ".join(errs)

    # ---------------------------------------------------------------- spend
    @staticmethod
    def _read_spend():
        try:
            return json.loads(SPEND_FILE.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    def spent_this_month(self):
        """Rs spent on Claude this month (local time), by every run on this computer."""
        return self._read_spend().get(time.strftime("%Y-%m"), 0.0)

    def _record(self, tokens_in, tokens_out, cost=0.0, main=True):
        with self._lock:
            u = self.usage
            u["calls"] += 1
            u["in"] += tokens_in
            u["out"] += tokens_out
            if cost:
                u["cost"] += cost
                u["paid"] += main                 # temples reviewed; second checks add cost, not temples
                spend = self._read_spend()
                month = time.strftime("%Y-%m")
                spend[month] = spend.get(month, 0.0) + cost
                SPEND_FILE.write_text(json.dumps(spend, indent=1), encoding="utf-8")

    def usage_text(self, since=None):
        """Tokens and cost so far, or since an earlier copy of self.usage."""
        with self._lock:
            u = dict(self.usage)
        if since:
            u = {k: u[k] - since.get(k, 0) for k in u}
        if not u["calls"]:
            return "AI usage: no AI answers (results came from the cache, or every request failed - see the report)"
        lines = [f"AI usage ({AI_NAMES[self.provider]} {self.model}): {u['calls']} call(s), "
                 f"{u['in']:,} input + {u['out']:,} output tokens"]
        if u["backup"]:
            lines.append(f"  {u['backup']} temple(s) checked by the {AI_NAMES[self.chain[-1]]} backup "
                         f"because {AI_NAMES[self.provider]} could not answer")
        if u["paid"]:
            lines.append(f"  cost: Rs {u['cost']:.2f} (about Rs {u['cost'] / u['paid']:.2f} a temple)")
        if "claude" in self.chain and MONTHLY_LIMIT_INR:
            lines.append(f"  spent this month: Rs {self.spent_this_month():.2f} of the Rs {MONTHLY_LIMIT_INR} limit")
        return "\n".join(lines)

    # ---------------------------------------------------------------- Claude
    def _claude(self, user, system=AI_SYSTEM + CLAUDE_TOOL_NOTE, tool=CLAUDE_TOOL, effort=CLAUDE_EFFORT, main=True):
        a = self.anthropic
        with self._lock:
            spent = self.spent_this_month()
            if MONTHLY_LIMIT_INR and spent + (self._running + 1) * LIMIT_RESERVE_INR > MONTHLY_LIMIT_INR:
                return None, f"monthly limit reached (Rs {spent:.2f} of Rs {MONTHLY_LIMIT_INR} spent)"
            self._running += 1
        try:
            # Not streamed (the gateway's stream events are malformed), and the review comes back
            # through a tool, because the gateway drops output_config.format.
            resp = self.client.messages.create(
                model=self.models["claude"],
                max_tokens=CLAUDE_MAX_OUTPUT,
                timeout=600,
                system=system,
                output_config={"effort": effort},
                tools=[tool],
                tool_choice={"type": "auto"},          # auto, so Claude thinks before it reports
                messages=[{"role": "user", "content": user}],
            )
        except a.AuthenticationError:
            self.skip["claude"] = (float("inf"), "the API key was refused (check AICREDITS_API_KEY)")
            return None, self.skip["claude"][1]
        except a.APIStatusError as e:
            if e.status_code == 402 or "balance" in str(e.message).lower():
                self.skip["claude"] = (time.time() + 600, "balance used up - top up at aicredits.in")
                return None, self.skip["claude"][1]
            return None, f"error {e.status_code}: {short(str(e.message), 160)}"
        except a.APIConnectionError:
            return None, "network error"
        except Exception as e:                        # anything unexpected: let the backup try
            return None, f"unexpected error ({type(e).__name__}: {short(str(e), 100)})"
        finally:
            with self._lock:
                self._running -= 1
        price = CLAUDE_PRICES_INR.get(self.models["claude"])
        u = resp.usage
        self._record(u.input_tokens, u.output_tokens,
                     (u.input_tokens * price[0] + u.output_tokens * price[1]) / 1e6 if price else 0.0, main)
        if resp.stop_reason == "refusal":
            return None, "the model declined this request"
        if resp.stop_reason == "max_tokens":
            return None, "response was cut off"
        review = next((b.input for b in resp.content if b.type == "tool_use" and b.name == tool["name"]), None)
        return (review, None) if isinstance(review, dict) else (None, "no review in the response")

    # ---------------------------------------------------------------- Groq
    def _groq(self, user):
        import urllib.error
        import urllib.request
        est_in = int(len(GROQ_SYSTEM + user + json.dumps(GROQ_SCHEMA)) / 4.2)   # rough token count
        if est_in + GROQ_MIN_OUTPUT > GROQ_TPM:
            return None, f"entry too long for the plan's {GROQ_TPM} tokens/minute (about {est_in} tokens of text)"
        body = {
            "model": self.models["groq"],
            "reasoning_effort": GROQ_EFFORT,
            "max_completion_tokens": GROQ_MAX_OUTPUT,
            "temperature": 0.2,
            "messages": [{"role": "system", "content": GROQ_SYSTEM}, {"role": "user", "content": user}],
            "response_format": {"type": "json_schema",
                                "json_schema": {"name": "temple_review", "strict": True, "schema": GROQ_SCHEMA}},
        }
        for attempt in range(6):
            req = urllib.request.Request(GROQ_URL, data=json.dumps(body).encode("utf-8"), method="POST", headers={
                "Content-Type": "application/json", "Authorization": f"Bearer {self.keys['groq']}",
                "User-Agent": "proofcheck/1.0"})
            try:
                with urllib.request.urlopen(req, timeout=300) as r:
                    resp = json.loads(r.read().decode("utf-8"))
                break
            except urllib.error.HTTPError as e:
                detail = e.read().decode("utf-8", "replace")
                if e.code == 413 and body["max_completion_tokens"] - 1500 >= GROQ_MIN_OUTPUT:
                    body["max_completion_tokens"] -= 1500     # too big for the plan: smaller reply allowance
                    continue
                if e.code == 429:
                    m = re.search(r"try again in (?:(\d+)h)?(?:(\d+)m)?(?:([\d.]+)s)?", detail)
                    wait = (int(m.group(1) or 0) * 3600 + int(m.group(2) or 0) * 60 + float(m.group(3) or 0)) if m else 0
                    if re.search(r"per day|\(TPD\)|\(RPD\)", detail) or wait > 90:   # daily limit: skip Groq a while
                        self.skip["groq"] = (time.time() + max(wait, 600), "daily limit reached")
                        return None, "daily limit reached"
                    if attempt < 5:                            # per-minute limit: wait as told, then retry
                        time.sleep((wait or 15 * (attempt + 1)) + 1)
                        continue
                    return None, "rate limit"
                if e.code == 401:
                    self.skip["groq"] = (float("inf"), "the API key was refused (check GROQ_API_KEY)")
                    return None, self.skip["groq"][1]
                if e.code == 413:
                    return None, f"entry too long for the plan's {GROQ_TPM} tokens/minute limit"
                try:
                    detail = json.loads(detail)["error"]["message"]
                except (ValueError, KeyError, TypeError):
                    pass
                return None, f"error {e.code}: {short(str(detail), 160)}"
            except (urllib.error.URLError, TimeoutError, OSError) as e:
                return None, f"network error ({e})"
        else:
            return None, "rate limit"
        u = resp.get("usage") or {}
        self._record(u.get("prompt_tokens", 0), u.get("completion_tokens", 0))
        choice = resp["choices"][0]
        if choice.get("finish_reason") == "length":
            return None, "response was cut off"
        try:
            return json.loads(choice["message"]["content"]), None
        except (TypeError, ValueError, KeyError):
            return None, "unreadable response"

    def save_cache(self):
        with self._lock:                          # answers may still be arriving
            text = json.dumps(self.cache, indent=1)
        self.cache_path.write_text(text, encoding="utf-8")

    def save(self):
        self.pool.shutdown(wait=True)
        self.save_cache()

def para_numbers(numbers, n):
    return [int(x) - 1 for x in re.findall(r"\d+", numbers) if 0 < int(x) <= n]


def district_state(rep, pars):
    """The district and state are not named in any section, the Introduction included."""
    for p in pars:
        for q in dict.fromkeys(m.group(0) for m in DISTRICT_STATE_RE.finditer(p["text"])):
            rep.add("WARN", f"District / state: \"{short(q, 70)}\" - do not mention the district or state",
                    quote=q, pages=sorted({a[0] for a in p["areas"]}), anchor=p["areas"][0])


def section_rules(rep, pars, title_anchor):
    """Checklist counts that need only the section of each paragraph (no Claude)."""
    idx = defaultdict(list)
    for i, p in enumerate(pars):
        idx[p["section"]].append(i)

    def at(sec):
        return par_anchor(pars, idx[sec], title_anchor)

    def text_of(sec):
        return " ".join(pars[i]["text"] for i in idx[sec])

    n = len(sentences(text_of("Introduction")))
    if idx["Introduction"] and n < INTRO_MIN_SENTENCES:
        rep.add("WARN", f"Introduction: {n} sentence(s) - checklist asks for at least {INTRO_MIN_SENTENCES}-5",
                anchor=at("Introduction"))
    if idx["History"] and not re.search(DATE_OR_PERIOD, text_of("History"), re.I):
        rep.add("WARN", "History: no years, dates or historical periods mentioned", anchor=at("History"))
    fest = text_of("Festivals")
    if fest and not re.search(ENGLISH_MONTHS, fest):
        rep.add("WARN", "Festivals: no English months given", anchor=at("Festivals"))
    if len(idx["Festivals"]) > FESTIVALS_MAX_PARAGRAPHS:
        rep.add("WARN", f"Festivals: {len(idx['Festivals'])} paragraphs - checklist asks for only 2 or "
                        f"{FESTIVALS_MAX_PARAGRAPHS}", anchor=at("Festivals"))
    district_state(rep, pars)


def changed_words(old, new, context=3):
    """Only the part of a sentence that a correction changes, with a few words around it."""
    a, b = old.split(), new.split()
    norm = lambda ws: [w.replace("‑", "-").replace(" ", " ") for w in ws]
    ops = [o for o in difflib.SequenceMatcher(None, norm(a), norm(b), autojunk=False).get_opcodes() if o[0] != "equal"]
    if not ops:
        return None
    i1, j1 = max(ops[0][1] - context, 0), max(ops[0][3] - context, 0)
    i2, j2 = ops[-1][2] + context, ops[-1][4] + context
    before = ("..." if i1 else "") + " ".join(a[i1:i2]) + ("..." if i2 < len(a) else "")
    after = ("..." if j1 else "") + " ".join(b[j1:j2]) + ("..." if j2 < len(b) else "")
    return short(before, 90), short(after, 90)


def ai_structure(rep, data, pars, verbose, tpages, title_anchor):
    """Claude's verdict plus the checklist counts for one temple, marked in the PDF."""
    labels = {l["paragraph"]: l["section"] for l in data["labels"]}
    for i, p in enumerate(pars):
        p["section"] = labels.get(i + 1, "Introduction" if i == 0 else pars[i - 1]["section"])
    idx = defaultdict(list)
    for i, p in enumerate(pars):
        idx[p["section"]].append(i)

    def at(sec):                      # note at the start of a section
        return par_anchor(pars, idx[sec], title_anchor)

    def text_of(sec):
        return " ".join(pars[i]["text"] for i in idx[sec])

    def quoted(q):                    # highlight a quote; note at its paragraph if not found
        key = " ".join(q.split()[:5]).lower()
        hit = [i for i, p in enumerate(pars) if key and key in p["text"].lower()]
        return dict(quote=q, pages=sorted({pars[i]["areas"][0][0] for i in hit}) or tpages,
                    anchor=par_anchor(pars, hit, title_anchor))

    rep.add("INFO", f"Structure ({AI_LABEL}): " + " > ".join(sequence(pars)))
    if "_language_error" in data:
        rep.add("WARN", f"AI proofreading not done ({data['_language_error']}): check spelling, commas and full stops by hand")
    check = data.get("_verify")
    if check and "error" in check:
        rep.add("INFO", f"Second check not done ({check['error']}): findings below are unchecked")
    elif check and check["dropped"]:
        rep.add("INFO", f"Second check removed {len(check['dropped'])} finding(s) as wrong"
                        + ("" if verbose else " (-v lists them)"))
        if verbose:
            for d in check["dropped"]:
                rep.lines.append(f"        removed: {short(d['finding'], 110)}\n                 why: {d['reason']}")

    # order
    if data["missing_sections"]:
        rep.add("WARN", f"Section(s) missing: {', '.join(data['missing_sections'])}", anchor=title_anchor)
    for m in data["misplaced"]:
        nums = para_numbers(m["paragraphs"], len(pars))
        rep.add("WARN", f"Order: {m['section']} content out of place - {m['problem']}",
                rects=par_areas(pars, nums), anchor=title_anchor)
    if not data["missing_sections"] and not data["misplaced"]:
        rep.add("OK", "All sections present and in checklist order")

    section_rules(rep, pars, title_anchor)
    gaps = [k for k, v in (("location", "gives_location"), ("main deity", "gives_main_deity"),
                           ("significance", "gives_significance")) if not data["introduction"][v]]
    if gaps:
        rep.add("WARN", f"Introduction does not give: {', '.join(gaps)}", anchor=at("Introduction"))
    for optional, note in ((False, ""), (True, " (add if the temple has any)")):
        gaps = [h for h in HISTORY_ITEMS if h in data["history_missing"] and (h in HISTORY_OPTIONAL) == optional]
        if gaps and idx["History"]:                   # a missing section is reported above
            rep.add("WARN", f"History does not give{note}: {'; '.join(gaps)}", anchor=at("History"))
    for issue in data["architecture_issues"]:
        rep.add("WARN", f"Architecture: {issue}", anchor=at("Architecture"))
    for issue in data["festival_issues"]:
        issue = re.sub(r"\s*\([^()]*\bMalayalam\b[^()]*\)", "", issue)     # drop the remark, keep the finding
        if MALAYALAM_MONTH_RE.search(issue):
            continue
        rep.add("WARN", f"Festivals: {issue}", anchor=at("Festivals"))

    # offerings
    if data["offerings_count"] < OFFERINGS_MIN:
        rep.add("WARN", f"Offerings: {data['offerings_count']} main offering(s) given - checklist asks for at least "
                        f"{OFFERINGS_MIN}", anchor=at("Offerings"))

    # timings
    if data["timings_missing"]:
        rep.add("WARN", f"Timings missing: {', '.join(data['timings_missing'])}", anchor=at("Timings"))
    for issue in data["timings_order_issues"]:
        rep.add("WARN", f"Timings order: {issue}", anchor=at("Timings"))

    # content and language - highlighted where quoted
    for c in data["content_issues"]:
        if MALAYALAM_MONTH_RE.search(c["problem"]):
            continue
        rep.add("WARN", f"Content ({c['category']}): \"{short(c['quote'], 70)}\" - {c['problem']}", **quoted(c["quote"]))
    for l in data["language_issues"]:
        change = changed_words(l["quote"], l["correction"])
        if change is None:            # the "correction" changes nothing visible: skip it
            continue
        before, after = change
        if re.search(r",\s+and\b", l["correction"]) and not re.search(r",\s+and\b", l["quote"]):
            continue                  # house style: no comma before "and"
        kind = l.get("type", "grammar")
        banned = kind == "terminology" and any(re.search(rx, l["quote"], re.I) for rx, _ in BANNED_WORDS)
        level = "ERROR" if banned or kind in ("spelling", "comma", "full stop", "spacing") else "WARN"
        rep.add(level, f"{kind.capitalize()}: \"{before}\" -> \"{after}\" ({l['reason']})", **quoted(l["quote"]))

    if verbose:
        for i, p in enumerate(pars):
            rep.lines.append(f"        p{p['page'] + 1:<3} [{i + 1:>2}] {p['section']:<13} {short(p['text'], 50)}")


# ============================================================= LANGUAGE RULES
# Words the book must not use: (pattern, advice shown before the word). Always errors.
BANNED_WORDS = [
    (r"\bdemon[- ]kings?\b|\bdemons?\b|\bdemoness(?:es)?\b", "use 'Asura' instead of"),
    (r"\b(?:serpent|snake)[- ](?:gods?|goddess(?:es)?|deit\w+)\b", "use 'Naga Devatha' instead of"),
    (r"\bmonkey[- ](?:kings?|gods?|deit\w+)\b", "use the name (such as 'Lord Hanuman' or 'Sugriva') instead of"),
    (r"\b(?:en)?slav(?:e|es|ed|ery|ing|ish)\b", "rephrase the sentence without the term"),
    (r"\bvisitors?\b", "use 'devotee' / 'devotees' instead of"),
]


def language_rules(rep, text, tpages):
    words = Counter(w.lower() for w in re.findall(r"[A-Za-z]+", text))
    us = {w: (US_TO_UK[w], (), ()) for w in words if w in US_TO_UK}
    for m in re.findall(r"\b[A-Za-z]{3,}iz(?:e|es|ed|ing|ation|ations)\b", text):
        stem = m.lower()
        if not any(stem.startswith(x) for x in IZE_EXCEPTIONS):
            us[stem] = (re.sub(r"iz", "is", stem, count=1), (), ())
    for w, (uk, before, after) in SPELLING_CONTEXT.items():
        if w not in words:
            continue
        for m in re.finditer(rf"\b{w}\b", text, re.I):
            prev = re.findall(r"[A-Za-z]+", text[max(0, m.start() - 40):m.start()])[-1:]
            nxt = re.findall(r"[A-Za-z]+", text[m.end():m.end() + 40])[:1]
            if not (prev and prev[0].lower() in before) and not (nxt and nxt[0].lower() in after):
                skip_prev = before | {x.capitalize() for x in before}
                skip_next = after | {x.capitalize() for x in after}
                us[w] = (uk, skip_prev, skip_next)
                break
    for k, (v, skip_prev, skip_next) in sorted(us.items()):
        rep.add("ERROR", f"British spelling: {k} -> {v}", word=(k, skip_prev, skip_next), pages=tpages)

    for c in dict.fromkeys(m.group(0) for m in re.finditer(r"\b[\w'-]+(?: [\w'-]+)?, and\b", text)):
        rep.add("ERROR", f"Comma before 'and': \"{c}\" -> \"{c.replace(', and', ' and')}\"", quote=c, pages=tpages)

    rules = [("ERROR", rx, advice) for rx, advice in BANNED_WORDS]
    rules.append(("WARN", r"\bsubsidiary deit\w+\b", "use 'sub deity' or 'other deity' instead of"))
    for level, rx, advice in rules:
        for k in dict.fromkeys(m.group(0) for m in re.finditer(rx, text, re.I)):
            rep.add(level, f"Terminology: {advice} '{k}'", quote=k, pages=tpages)
    bare = [m for m in re.finditer(r"\bHanuman\b", text)
            if not re.search(r"(Lord|Sree|Sri)\s+$", text[max(0, m.start() - 6):m.start()])
            and not re.match(r"\s+(Swamy|Swami|Jayanthi|Jayanti)", text[m.end():m.end() + 10])]
    if bare:
        rep.add("WARN", f"Terminology: bare 'Hanuman' {len(bare)}x - use 'Lord Hanuman', 'Hanuman Swamy' or 'Anjaneya'",
                word=("Hanuman", {"Lord", "Sree", "Sri"}, {"Swamy", "Swami", "Jayanthi", "Jayanti"}), pages=tpages)

    for r in dict.fromkeys(m.group(0) for m in re.finditer(r"\b(\w+)\s+\1\b", text, re.I) if not m.group(1).isdigit()):
        rep.add("WARN", f"Repeated word: '{r}'", quote=r, pages=tpages)
    caps = list(dict.fromkeys(re.findall(r"\b\d{1,2}[:.]\d{2}\s*(?:AM|PM|A\.M\.|P\.M\.)", text)))
    if caps:                          # one report line, but every time is highlighted
        found = []
        for t in caps:
            if rep.marker:
                f, n = rep.marker.mark("WARN", f"WARN: Use lower-case am/pm: '{t}' -> '{t.lower()}'",
                                       t, tpages, None, (), None)
                rep.marks["WARN"] += n
                found += f
        loc = f"  [{rep.marker.label(found)}]" if rep.marker and found else ""
        eg = ", ".join(f"'{t}'" for t in caps[:3]) + (" ..." if len(caps) > 3 else "")
        rep.counts["WARN"] += 1
        rep.lines.append(f"  [WARN]  Time should use lower-case am/pm ({len(caps)}x, e.g. {eg}){loc}")
    if "\ufffd" in text:
        rep.add("WARN", "Unrenderable character in text - check dashes and quotes")


# (pattern, message label, fix). Each match keeps a word on both sides so it can be highlighted.
SPACING_RULES = [
    (r"[A-Za-z'’)\]]+,(?=[A-Za-z(])[\w'’(]+", "Comma: no space after it",
     lambda q: q.replace(",", ", ", 1)),
    (r"\b[A-Za-z][a-z]+\.(?=[A-Za-z]{2})[A-Za-z]+", "Full stop: no space after it",
     lambda q: q.replace(".", ". ", 1)),
    (r"[\w'’)\]]+ +,(?: *[\w'’(]+)?", "Comma: space before it",
     lambda q: re.sub(r" +, *(?=\S)", ", ", re.sub(r" +,$", ",", q))),
    (r"[A-Za-z'’)\]]+ +\.(?![.\d])(?: *[\w'’(]+)?", "Full stop: space before it",
     lambda q: re.sub(r" +\. *(?=\S)", ". ", re.sub(r" +\.$", ".", q))),
    (r"[\w'’)\]]+ +[;:!?](?: *[\w'’(]+)?", "Spacing: space before punctuation",
     lambda q: re.sub(r" +([;:!?])", r"\1", q)),
    (r"[A-Za-z'’)\]]+;(?=[A-Za-z(])[\w'’(]+", "Spacing: no space after semicolon",
     lambda q: q.replace(";", "; ", 1)),
]
DOUBLE_SPACE_RE = re.compile(r"[\w'’,.;:)\]]+ {2,}[\w'’(\[]+")
LINK_RE = re.compile(r"(?:https?://|www\.)\S+|\S+@\S+\.\S+")


def spacing_rules(rep, text, tpages, raw=()):
    """Missing or extra spaces around commas and full stops, and double spaces between words.
    text is whitespace-normalised, so double spaces are found in raw: [(location, text as typed)]."""
    clean = LINK_RE.sub(" ", text)                     # links and emails are not prose
    for rx, label, fix in SPACING_RULES:
        for q in dict.fromkeys(m.group(0).strip() for m in re.finditer(rx, clean)):
            rep.add("ERROR", f"{label}: \"{q}\" -> \"{fix(q)}\"", quote=q, pages=tpages)
    hits = defaultdict(list)
    for loc, t in raw:
        for m in DOUBLE_SPACE_RE.finditer(LINK_RE.sub(" ", t)):
            hits[m.group(0)].append(loc)
    if hits:                                           # one report line, every place highlighted
        found = []
        for q, locs in hits.items():
            if rep.marker:
                f, n = rep.marker.mark("ERROR", f"ERROR: Extra space: '{' '.join(q.split())}'", q,
                                       sorted(set(locs)), None, (), None)
                rep.marks["ERROR"] += n
                found += f
        loc = f"  [{rep.marker.label(found)}]" if rep.marker and found else ""
        shown = [" ".join(q.split()) for q in hits]
        eg = ", ".join(f"'{q}'" for q in shown[:4]) + (" ..." if len(shown) > 4 else "")
        rep.counts["ERROR"] += 1
        rep.lines.append(f"  [ERROR] Spacing: two or more spaces between words ({len(hits)} place(s): {eg}){loc}")


# ===================================================== CHECKS SHARED BY PDF/WORD
def key_highlights_missing(kh_text):
    """Checklist items not found in the Key highlights text (map link checked separately).
    Distances from nearby towns are an optional extra and are not required."""
    return [k for k, rx in KEY_HIGHLIGHT_ITEMS.items() if not re.search(rx, kh_text, re.I)]


def report_key_highlights(rep, missing, rects):
    """Missing items are warnings; ones not every temple has are listed apart."""
    required = [m for m in missing if m not in KEY_HIGHLIGHT_OPTIONAL]
    optional = [m for m in missing if m in KEY_HIGHLIGHT_OPTIONAL]
    if required:
        rep.add("WARN", "Key highlights missing: " + "; ".join(required), rects=rects)
    if optional:
        rep.add("WARN", "Key highlights missing (not every temple has this): " + "; ".join(optional), rects=rects)
    if not missing:
        rep.add("OK", "Key highlights complete")


def name_variants(rep, title, text, pages):
    """Words that look like a misspelling of a word in the temple's name."""
    for w in {w for w in title.split() if len(w) >= 6 and w not in ("Temple", "Bhagavathy", "Mahadeva")}:
        variants = Counter(x for x in re.findall(r"\b[A-Z][a-z]{4,}\b", text)
                           if x.lower() != w.lower() and x[0].lower() == w[0].lower()
                           and not w.lower().startswith(x.lower()) and abs(len(x) - len(w)) <= 2
                           and difflib.SequenceMatcher(None, x.lower(), w.lower()).ratio() >= 0.85)
        for v, c in variants.most_common():
            rep.add("WARN", f"Spelling: '{v}' ({c}x) differs from the title's '{w}'", word=(v, (), ()), pages=pages)


def variant_spellings(rep, text, pages):
    """Words spelt two accepted ways in one entry (Puja and Pooja): the team should pick one."""
    for group in VARIANT_SPELLINGS:
        found = Counter()
        for v in group:
            n = len(re.findall(rf"\b{re.escape(v)}\b", text, re.I))
            if n:
                found[v] = n
        if len(found) > 1:
            (main, n_main), *rest = found.most_common()
            others = " and ".join(f"'{v}' ({n}x)" for v, n in rest)
            rep.add("WARN", f"Spelling: '{main}' ({n_main}x) and {others} both used - use one spelling",
                    word=(rest[0][0], (), ()), pages=pages)   # the less used spelling is highlighted


def title_checks(rep, title, title_loc, pages):
    for w in [w for w in title.split() if w[0].islower() and w not in SMALL_WORDS]:
        rep.add("WARN", f"Title word not capitalised: '{w}'", word=(w, (), ()), pages=pages)
    if not re.search(r"\bTemple$", title):
        rep.add("WARN", "Title does not end with 'Temple'", rects=title_loc)
    if re.search(r"\bSri\b", title):
        rep.add("WARN", "Title uses 'Sri' - house spelling is 'Sree'", word=("Sri", (), ()), pages=pages)


def subtitle_checks(rep, subtitle, sub_loc, title_anchor):
    if not subtitle:
        rep.add("WARN", "Location line (subtitle) missing under the title", anchor=title_anchor)
    elif not SUBTITLE_RE.match(subtitle):
        # a missing comma or full stop is an error; any other difference from the format is a warning
        stops = re.search(r"[^,\s]\s+Dist\b|\bDist\b(?!\.)", subtitle) or SUBTITLE_ENDS_WITH_PERIOD != subtitle.endswith(".")
        rep.add("ERROR" if stops else "WARN",
                f"Location line should read 'Place, Taluk, Dist. District.' - got '{subtitle}'", rects=sub_loc)
    elif SUBTITLE_ENDS_WITH_PERIOD != subtitle.endswith("."):
        rep.add("ERROR", f"Location line {'must' if SUBTITLE_ENDS_WITH_PERIOD else 'must not'} end with a full stop: "
                         f"'{subtitle}'", rects=sub_loc)


def structure_jobs(rep, ai, ai_jobs, title, pars, locs, title_anchor, verbose):
    """Queue the Claude review, or run the keyword guess straight away."""
    if ai is not None and pars:
        slot = len(rep.lines)
        rep.lines.append("")
        ai_jobs.append((slot, ai.submit(title, pars), pars, locs, title_anchor))
    else:
        keyword_structure(rep, pars, verbose, title_anchor)


def finish_ai_jobs(rep, ai_jobs, verbose):
    """Put Claude's results back into each temple's place in the report."""
    for slot, fut, pars, locs, anchor in ai_jobs:
        data, err = fut.result()
        sub = Report(rep.counts, rep.marker, rep.marks)
        if data is None:
            sub.add("WARN", f"AI check failed ({err}) - keyword guess shown instead")
            keyword_structure(sub, pars, verbose, anchor)
        else:
            ai_structure(sub, data, pars, verbose, locs, anchor)
        rep.lines[slot] = "\n".join(sub.lines)


# ==================================================================== PDF CHECKER
def check_pdf(path, verbose=False, ai=None, marked_path=None):
    """Check one PDF. If marked_path is given, a copy with highlights and notes is saved there."""
    doc = pymupdf.open(path)
    rep = Report(marker=PdfMarker(doc) if marked_path else None)
    rep.lines += ["=" * 78, f"PROOF-CHECK: {Path(path).name}   ({len(doc)} pages)", "=" * 78]
    if ai is None:
        rep.lines.append("  Section order is a keyword guess. Run with --ai for the full checklist review.")

    m = re.search(r"(\d+)\s*[-_ ]\s*(\d+)", Path(path).stem)
    first_no, last_no = (int(m.group(1)), int(m.group(2))) if m else (None, None)
    pages = [page_items(p) for p in doc]

    # ---------------- document
    rep.head("Document")
    cover = 1 if pages and is_cover(pages[0]) else 0
    if cover:
        for s in pages[0]["spans"]:
            s["role"] = "cover"
        mm = re.search(r"(\d{2,4})\s*-\s*(\d{2,4})", " ".join(s["text"] for s in pages[0]["spans"]))
        if mm and first_no and (int(mm.group(1)), int(mm.group(2))) != (first_no, last_no):
            rep.add("WARN", f"Cover range {mm.group(0)} does not match file name range {first_no}-{last_no}",
                    quote=mm.group(0), pages=[0])
        elif mm and not first_no:
            first_no, last_no = int(mm.group(1)), int(mm.group(2))

    temples = []
    for i in range(cover, len(pages)):
        if any(s["role"] == "title" for s in pages[i]["spans"]):
            temples.append([])
        if temples:
            temples[-1].append(i)
    if first_no:
        want = last_no - first_no + 1
        rep.add("OK" if want == len(temples) else "WARN",
                f"{len(temples)} temple entries found, {want} expected for {first_no}-{last_no}")
    else:
        rep.add("INFO", f"{len(temples)} temple entries found (name the file like 306-315.pdf to check the count)")

    footers = Counter()
    footer_pages = defaultdict(list)
    for i in range(cover, len(pages)):
        ft = " ".join(s["text"].strip() for s in pages[i]["spans"] if s["role"] == "footer") or "(missing)"
        footers[ft] += 1
        footer_pages[ft].append(i + 1)
    want_footer = FOOTER_FORMAT.format(first=first_no, last=last_no) if first_no else None
    for ft, n in footers.most_common():
        if want_footer and ft != want_footer:
            fp = [x - 1 for x in footer_pages[ft]]
            if ft == "(missing)":
                rep.add("WARN", f"Footer missing - should be '{want_footer}'",
                        rects=[(x, pymupdf.Rect(0, doc[x].rect.height - 45, doc[x].rect.width, doc[x].rect.height))
                               for x in fp])
            else:
                rep.add("WARN", f"Footer reads '{ft}' - should be '{want_footer}'", quote=ft, pages=fp)
    if want_footer and set(footers) == {want_footer}:
        rep.add("OK", f"Footer '{want_footer}' on every page")

    # ---------------- temples
    ai_jobs = []
    for n, tp in enumerate(temples):
        first = pages[tp[0]]["spans"]
        titles = [s for s in first if s["role"] == "title"]
        subs = [s for s in first if s["role"] == "subtitle"]
        title = " ".join(s["text"].strip() for s in titles)
        subtitle = " ".join(s["text"].strip() for s in subs)
        hdr = [s["text"].strip() for s in first if s["role"] == "header"]
        rep.head(f"Temple {hdr[0] if hdr else '?'}: {title}  (pages {tp[0] + 1}-{tp[-1] + 1})")
        t0 = titles[0]["bbox"]
        title_anchor = (tp[0], pymupdf.Rect(t0))
        title_rects = [(tp[0], pymupdf.Rect(s["bbox"])) for s in titles]
        sub_rects = [(tp[0], pymupdf.Rect(s["bbox"])) for s in subs]

        if not hdr:
            rep.add("WARN", "Temple number missing at the top of the first page", anchor=title_anchor)
        elif first_no and hdr[0] != str(first_no + n):
            rep.add("WARN", f"Temple number is {hdr[0]}, expected {first_no + n}", quote=hdr[0], pages=[tp[0]])

        # title / location line
        title_checks(rep, title, title_rects, [tp[0]])
        subtitle_checks(rep, subtitle, sub_rects, title_anchor)

        # split body text / key highlights
        kh = [(p, s) for p in tp for s in pages[p]["spans"] if s["role"] == "keyhl"]
        urls = [(p, s) for p in tp for s in pages[p]["spans"] if s["role"] == "url"]
        title_texts = {" ".join(s["text"].split()) for s in titles + subs} | {title, subtitle, f"{title} {subtitle}"}
        body_blocks, kh_text = [], ""
        kp, ky = (kh[0][0], kh[0][1]["y0"]) if kh else (None, None)
        for p in tp:
            for b in pages[p]["blocks"]:
                txt = " ".join(b["text"].split())
                if txt in title_texts:
                    continue
                if kh and (p > kp or (p == kp and b["bbox"][1] >= ky - 2)) or "key highlight" in txt.lower():
                    kh_text += " " + txt
                elif not MAPS_URL_RE.search(txt):
                    body_blocks.append((p, b))
        by_page = defaultdict(list)
        for p, b in body_blocks:
            by_page[p].append(b)
        pars = build_paragraphs(sorted(by_page.items()))

        # key highlights
        if not kh:
            rep.add("WARN", "Key highlights section missing", anchor=title_anchor)
        else:
            kh_rect = [(kp, pymupdf.Rect(kh[0][1]["bbox"]))]
            uy = next((s["bbox"][3] for p, s in urls if p == kp), 10_000)
            kh_spans = [s for s in pages[kp]["spans"] if ky < s["y0"] < uy]
            glyphs = sum(1 for s in kh_spans if s["line_start"] and s["text"].strip()[:1] in BULLET_CHARS)
            x_kh = kh[0][1]["x0"]
            dots = sum(1 for d in pages[kp]["dots"] if ky < d.y0 < uy and d.x0 < x_kh + 40)
            if max(glyphs, dots) < 3:
                rep.add("WARN", "Key highlights are not in bullet points", rects=kh_rect)
            missing = key_highlights_missing(kh_text)
            if not urls:
                missing.append("map link")
            elif not MAPS_URL_RE.search(urls[0][1]["text"].strip()):
                rep.add("WARN", f"Map link is not a Google Maps link: {urls[0][1]['text'].strip()}",
                        rects=[(urls[0][0], pymupdf.Rect(urls[0][1]["bbox"]))])
            report_key_highlights(rep, missing, kh_rect)

        # photographs
        photos = set()
        for p in tp:
            for r in pages[p]["photos"]:
                is_map = kh and p == kp and r.y1 > ky - 20 and r.x0 > kh[0][1]["x0"] + 100
                if not is_map:
                    photos.add((p, round(r.x0), round(r.y0)))
        if len(photos) < MIN_PHOTOS:
            rep.add("WARN", f"Only {len(photos)} photograph(s) - checklist asks for at least {MIN_PHOTOS}-8",
                    anchor=title_anchor)

        # section order and checklist content
        structure_jobs(rep, ai, ai_jobs, title, pars, list(tp), title_anchor, verbose)

        # language rules and name spellings
        body_text = " ".join(p["text"] for p in pars) + " " + kh_text
        name_variants(rep, title, body_text, list(tp))
        variant_spellings(rep, body_text, list(tp))
        language_rules(rep, body_text, list(tp))
        raw = [(p, sp["text"]) for p in tp for sp in pages[p]["spans"] if sp["role"] in ("body", "keyhl")]
        spacing_rules(rep, body_text, list(tp), raw)

    finish_ai_jobs(rep, ai_jobs, verbose)
    rep.lines +=["", f"SUMMARY: {rep.counts['ERROR']} error(s), {rep.counts['WARN']} warning(s)"]
    if marked_path:
        doc.save(marked_path, garbage=3, deflate=True)
        rep.lines.append(f"Marked PDF: {marked_path}  ({rep.marks['ERROR']} red and {rep.marks['WARN']} yellow marks)")
    return rep


# =================================================================== WORD FILES
# Section headings recognised in Word entries (lower case, punctuation removed)
SECTION_HEADINGS = {
    "introduction": "Introduction", "intro": "Introduction",
    "history": "History", "historical background": "History",
    "legend": "Legend", "legends": "Legend", "myth": "Legend", "myths": "Legend",
    "legend and myth": "Legend", "legends and myths": "Legend", "mythology": "Legend",
    "architecture": "Architecture", "temple architecture": "Architecture",
    "festival": "Festivals", "festivals": "Festivals", "festivals and auspicious days": "Festivals",
    "offering": "Offerings", "offerings": "Offerings", "vazhipadu": "Offerings", "main offerings": "Offerings",
    "timings": "Timings", "temple timings": "Timings", "pooja timings": "Timings", "darshan timings": "Timings",
    "key highlight": "Key highlights", "key highlights": "Key highlights",
}
TITLE_MIN_SIZE = 24          # pt; paragraphs this large (or styled Title / Heading 1) start a temple entry
SUBTITLE_SIZE_RANGE = (16, 24)


def docx_runs(par):
    """Runs of a Word paragraph in order, including runs inside hyperlinks."""
    from docx.text.run import Run
    runs = []
    for item in par.iter_inner_content():
        runs += [item] if isinstance(item, Run) else list(item.runs)
    return runs


def docx_text(par):
    return "".join(r.text for r in docx_runs(par))


def docx_size(par):
    sizes = [r.font.size.pt for r in docx_runs(par) if r.text.strip() and r.font.size]
    if sizes:
        return max(sizes)
    st = par.style
    while st is not None:
        if st.font.size:
            return st.font.size.pt
        st = st.base_style
    return None


def docx_is_list(par):
    ppr = par._p.pPr
    style = (par.style.name if par.style is not None else "") or ""
    return ((ppr is not None and ppr.numPr is not None) or "List" in style
            or docx_text(par).strip()[:1] in BULLET_CHARS)


def docx_images(par):
    n = 0
    for path in (".//pic:pic", ".//v:imagedata"):
        try:
            n += len(par._p.xpath(path))
        except Exception:
            pass
    return n


def docx_paragraphs(doc):
    """All paragraphs in reading order, including those inside tables."""
    from docx.table import Table
    out, seen = [], set()

    def walk(container):
        for item in container.iter_inner_content():
            if isinstance(item, Table):
                for row in item.rows:
                    for cell in row.cells:
                        if id(cell._tc) not in seen:      # merged cells repeat
                            seen.add(id(cell._tc))
                            walk(cell)
            else:
                out.append(item)
    walk(doc)
    return out


def heading_of(text):
    norm = re.sub(r"[^a-z ]", "", text.lower()).strip()
    norm = re.sub(r"\s+", " ", norm)
    return SECTION_HEADINGS.get(norm) if len(norm.split()) <= 5 else None


def text_spans(text, quote):
    """(start, end) of a phrase in a paragraph's text; whitespace-tolerant, then case-insensitive."""
    words = quote.split()
    if not words:
        return []
    if len(words) == 1:
        rx = rf"(?<![\w-]){re.escape(words[0])}(?![\w-])"
    else:
        rx = r"\s+".join(re.escape(w) for w in words)
    for flags in (0, re.I):
        hits = [(m.start(), m.end()) for m in re.finditer(rx, text, flags)]
        if hits:
            return hits
    if len(words) > 7:
        return text_spans(text, " ".join(words[:7])) or text_spans(text, " ".join(words[-7:]))
    return []


def word_spans(text, word, skip_prev=(), skip_next=()):
    out = []
    for m in re.finditer(rf"(?<![\w-]){re.escape(word)}(?![\w-])", text, re.I):
        prev = re.findall(r"[\w]+", text[:m.start()])[-1:]
        nxt = re.findall(r"[\w]+", text[m.end():])[:1]
        if (prev and prev[0] in skip_prev) or (nxt and nxt[0] in skip_next):
            continue
        out.append((m.start(), m.end()))
    return out


class DocxMarker:
    """Highlights text in a Word document and attaches a Word comment. Locations are (paragraph index, None)."""

    def __init__(self, doc, paras):
        from docx.enum.text import WD_COLOR_INDEX
        self.doc = doc
        self.paras = paras
        self.colors = {"ERROR": WD_COLOR_INDEX.PINK, "WARN": WD_COLOR_INDEX.YELLOW}
        self.number = {}            # paragraph index -> number counting only non-empty paragraphs
        n = 0
        for i, p in enumerate(paras):
            if docx_text(p).strip():
                n += 1
                self.number[i] = n

    @staticmethod
    def _plain(run):
        from docx.oxml.ns import qn
        ok = {qn("w:rPr"), qn("w:t"), qn("w:tab"), qn("w:br"), qn("w:noBreakHyphen"), qn("w:softHyphen")}
        return all(child.tag in ok for child in run._r)

    def _split_at(self, par, pos):
        import copy
        from docx.text.run import Run
        off = 0
        for r in docx_runs(par):
            t = r.text
            if off < pos < off + len(t):
                if self._plain(r):
                    new = copy.deepcopy(r._r)
                    r._r.addnext(new)
                    r.text = t[:pos - off]
                    Run(new, r._parent).text = t[pos - off:]
                return
            off += len(t)

    def _isolate(self, par, start, end):
        self._split_at(par, start)
        self._split_at(par, end)
        inside, overlap, off = [], [], 0
        for r in docx_runs(par):
            a, b = off, off + len(r.text)
            if r.text and a >= start and b <= end:
                inside.append(r)
            if r.text and a < end and b > start:
                overlap.append(r)
            off = b
        return inside or overlap

    def _comment(self, runs, note):
        try:
            self.doc.add_comment(runs, text=note, author="Proof-check", initials="PC")
            return True
        except Exception:
            try:                                   # e.g. runs inside a hyperlink: comment the first run only
                self.doc.add_comment(runs[0], text=note, author="Proof-check", initials="PC")
                return True
            except Exception:
                return False

    def mark(self, level, note, quote, pages, word, rects, anchor):
        targets = [(p, None, None) for p, _ in rects]
        for p in pages:
            text = docx_text(self.paras[p])
            if quote:
                targets += [(p, s, e) for s, e in text_spans(text, quote)]
            elif word:
                targets += [(p, s, e) for s, e in word_spans(text, *word)]
        found = []
        for p, s, e in targets:
            par = self.paras[p]
            runs = self._isolate(par, s, e) if s is not None else [r for r in docx_runs(par) if r.text]
            if not runs:
                continue
            for r in runs:
                r.font.highlight_color = self.colors[level]
            if self._comment(runs, note):
                found.append(p)
        if not found and anchor is not None:
            par = self.paras[anchor[0]]
            runs = [r for r in docx_runs(par) if r.text] or [par.add_run("")]
            if self._comment(runs, note):
                found.append(anchor[0])
        return found, len(found)

    def label(self, found):
        ps = sorted(set(found))
        nums = ", ".join(str(self.number.get(p, p + 1)) for p in ps[:6]) + (" ..." if len(ps) > 6 else "")
        first = short(docx_text(self.paras[ps[0]]), 32)
        return f"para {nums}: \"{first}\"" if len(ps) == 1 else f"paras {nums}"


def is_map_line(text, par):
    """The Key highlights line with the Google Maps link ("Open the Google Map link", a bare URL, ...)."""
    return bool(MAPS_URL_RE.search(text) or re.match(r"\s*(https?://|www\.)", text)
                or re.search(r"(?i)\b(google\s*)?maps?\b|\blocation link\b", text)
                or any(h.address for h in par.hyperlinks))


def open_word(path):
    """Open .docx directly; convert .doc to .docx with LibreOffice first."""
    import docx
    path = Path(path)
    if path.suffix.lower() == ".docx":
        return docx.Document(str(path)), None
    import shutil
    import subprocess
    import tempfile
    soffice = shutil.which("soffice") or next(
        (p for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                     r"C:\Program Files (x86)\LibreOffice\program\soffice.exe") if Path(p).exists()), None)
    if not soffice:
        return None, "cannot read .doc files: install LibreOffice, or save the file as .docx in Word"
    out = Path(tempfile.mkdtemp(prefix="proofcheck_"))
    subprocess.run([soffice, "--headless", "--convert-to", "docx", "--outdir", str(out), str(path)],
                   capture_output=True, timeout=180)
    conv = out / (path.stem + ".docx")
    if not conv.exists():
        return None, "LibreOffice could not convert this .doc file"
    return docx.Document(str(conv)), None


def check_word(path, verbose=False, ai=None, marked_path=None):
    """Check a Word file (.docx or .doc) holding one or more temple entries."""
    rep = Report()
    doc, err = open_word(path)
    rep.lines += ["=" * 78, f"PROOF-CHECK: {Path(path).name}", "=" * 78]
    if doc is None:
        rep.add("ERROR", err)
        rep.lines += ["", f"SUMMARY: {rep.counts['ERROR']} error(s), {rep.counts['WARN']} warning(s)"]
        return rep
    if ai is None:
        rep.lines.append("  Without --ai only section headings (or a keyword guess) show the structure.")
    paras = docx_paragraphs(doc)
    if marked_path:
        rep.marker = DocxMarker(doc, paras)
    texts = [" ".join(docx_text(p).split()) for p in paras]
    sizes = [docx_size(p) for p in paras]

    def is_title(i):
        t = texts[i]
        if not t or heading_of(t) or len(t.split()) > 12 or re.search(r"\bDist\b|\bDistrict\b", t):
            return False              # a location line, however large its font, is not a title
        style = (paras[i].style.name if paras[i].style is not None else "") or ""
        return (sizes[i] or 0) >= TITLE_MIN_SIZE or style in ("Title", "Heading 1")

    starts = [i for i in range(len(paras)) if is_title(i)]
    merged = []                                  # a title wrapped over two paragraphs counts once
    for i in starts:
        if merged and i == merged[-1][-1] + 1:
            merged[-1].append(i)
        else:
            merged.append([i])
    if not merged:
        first = next((i for i, t in enumerate(texts) if t), None)
        merged = [[first]] if first is not None else []
    rep.head("Document")
    rep.add("INFO", f"{len(merged)} temple entr{'y' if len(merged) == 1 else 'ies'} found")

    ai_jobs = []
    for n, tidx in enumerate(merged):
        end = merged[n + 1][0] if n + 1 < len(merged) else len(paras)
        title = " ".join(texts[i] for i in tidx)
        rep.head(f"Temple: {title}")
        title_anchor = (tidx[0], None)
        title_checks(rep, title, [(i, None) for i in tidx], tidx)

        # location line: next non-empty paragraph if it is mid-sized or names a district
        k = next((i for i in range(tidx[-1] + 1, end) if texts[i]), None)
        sub_idx = None
        if k is not None and not heading_of(texts[k]) and (
                "Dist" in texts[k] or (sizes[k] and SUBTITLE_SIZE_RANGE[0] <= sizes[k] < SUBTITLE_SIZE_RANGE[1])):
            sub_idx = k
        subtitle_checks(rep, texts[sub_idx] if sub_idx is not None else "",
                        [(sub_idx, None)] if sub_idx is not None else [], title_anchor)

        # walk the entry: headings, body paragraphs, key highlights
        body_start = (sub_idx if sub_idx is not None else tidx[-1]) + 1
        headings, pars, kh_items, photos, kh_photos = [], [], [], 0, 0
        current, kh_head = None, None
        for i in range(body_start, end):
            photos += docx_images(paras[i])
            t = texts[i]
            if not t:
                continue
            h = heading_of(t)
            if h is None and re.match(r"(?i)key highlights?\s*[:\-]", t):   # "Key highlights: ..." on one line
                h = "Key highlights"
            if h:
                headings.append((i, h))
                current = h
                if h == "Key highlights":
                    kh_head = i
                    rest = re.sub(r"(?i)^key highlights?\s*[:\-–—.]*\s*", "", t)
                    if re.search(r"\w", rest):
                        kh_items.append((i, rest, docx_is_list(paras[i])))
                continue
            if current == "Key highlights":
                kh_items.append((i, t, docx_is_list(paras[i])))
                kh_photos += docx_images(paras[i])
            else:
                pars.append({"page": i, "text": t, "areas": [(i, None)], "heading": current})
        entry = list(range(tidx[0], end))

        # key highlights
        if kh_head is None:
            rep.add("WARN", "Key highlights section missing (add a 'Key highlights' heading)", anchor=title_anchor)
        else:
            kh_text = " ".join(t for _, t, _ in kh_items)
            kh_loc = [(kh_head, None)]
            items = [(i, b) for i, t, b in kh_items if not is_map_line(t, paras[i])]   # map line need not be a bullet
            plain = [i for i, b in items if not b]
            if plain:
                rep.add("WARN", f"Key highlights: {len(plain)} of {len(items)} item(s) are not bullet points",
                        rects=[(i, None) for i in plain])
            missing = key_highlights_missing(kh_text)
            links = [h.address for i, _, _ in kh_items for h in paras[i].hyperlinks if h.address]
            links += [m.group(0) for _, t, _ in kh_items for m in re.finditer(r"https?://\S+", t)]
            if not links:
                missing.append("map link")
            elif not any(MAPS_URL_RE.search(u) for u in links):
                rep.add("WARN", f"Map link is not a Google Maps link: {links[0]}", rects=kh_loc)
            report_key_highlights(rep, missing, kh_loc)
            photos -= kh_photos                      # a map screenshot is not a temple photograph
        if photos < MIN_PHOTOS:
            rep.add("WARN", f"Only {photos} photograph(s) - checklist asks for at least {MIN_PHOTOS}-8",
                    anchor=title_anchor)

        # structure from headings (exact) when the entry uses section headings
        uses_headings = len({h for _, h in headings if h != "Key highlights"}) >= 2
        if uses_headings:
            body_heads = list(headings)
            seq = [h for _, h in body_heads]
            rep.add("INFO", "Headings: " + " > ".join(seq))
            for sec in BODY_SECTIONS:
                if sec not in seq:
                    rep.add("WARN", f"Section missing: no '{sec}' heading", anchor=title_anchor)
            top = -1
            for i, h in body_heads:
                if SECTIONS.index(h) < top:
                    rep.add("WARN", f"Order: '{h}' heading comes after a later section", rects=[(i, None)])
                top = max(top, SECTIONS.index(h))
            for h, c in Counter(seq).items():
                if c > 1:
                    rep.add("WARN", f"'{h}' heading appears {c} times", anchor=title_anchor)
            for p in pars:
                p["section"] = p["heading"] or "Introduction"
            if ai is None:
                section_rules(rep, pars, title_anchor)
                if verbose:
                    for p in pars:
                        rep.lines.append(f"        para {p['page'] + 1:<4} {p['section']:<13} {short(p['text'], 50)}")
        if ai is not None or not uses_headings:
            structure_jobs(rep, ai, ai_jobs, title, pars, entry, title_anchor, verbose)

        body_text = " ".join(p["text"] for p in pars) + " " + " ".join(t for _, t, _ in kh_items)
        name_variants(rep, title, body_text, entry)
        variant_spellings(rep, body_text, entry)
        language_rules(rep, body_text, entry)
        spacing_rules(rep, body_text, entry, [(i, docx_text(paras[i])) for i in entry if i not in tidx])

    finish_ai_jobs(rep, ai_jobs, verbose)
    rep.lines += ["", f"SUMMARY: {rep.counts['ERROR']} error(s), {rep.counts['WARN']} warning(s)"]
    if marked_path:
        doc.save(marked_path)
        rep.lines.append(f"Marked copy: {marked_path}  ({rep.marks['ERROR']} pink and {rep.marks['WARN']} yellow "
                         f"highlights, each with a Word comment)")
    return rep


WORD_TYPES = {".docx", ".doc"}
INPUT_TYPES = {".pdf"} | WORD_TYPES


def main():
    ap = argparse.ArgumentParser(description="Proof-check Temples of Kerala PDFs against the data-entry checklist.")
    ap.add_argument("inputs", nargs="+", help="PDF or Word (.docx/.doc) files, or folders")
    ap.add_argument("-v", "--verbose", action="store_true", help="list every paragraph with its section")
    ap.add_argument("--no-save", action="store_true", help="do not write <name>_proofcheck.txt or <name>_marked.pdf")
    ap.add_argument("--ai", action="store_true", help="use an AI model for the full checklist review (needs an API key)")
    ap.add_argument("--provider", choices=["claude", "groq"], default=AI_PROVIDER,
                    help=f"main AI for --ai (default {AI_PROVIDER}; the other one is the backup)")
    ap.add_argument("--model", default=None,
                    help=f"model for the main AI (default {CLAUDE_MODEL} on Claude, {GROQ_MODEL} on Groq)")
    a = ap.parse_args()
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    files = []
    for i in a.inputs:
        p = Path(i)
        if p.is_dir():
            files += sorted(f for f in p.iterdir() if f.suffix.lower() in INPUT_TYPES
                            and not f.stem.endswith("_marked") and not f.name.startswith("~$"))
        elif not p.exists():
            print(f"Skipped '{i}': no such file or folder (put quotes around names with spaces)")
        elif p.suffix.lower() not in INPUT_TYPES:
            print(f"Skipped '{i}': not a PDF or Word file")
        else:
            files.append(p)
    if not files:
        sys.exit("No PDF or Word files found.")
    ai = None
    if a.ai:
        try:
            ai = AIChecker(Path(files[0]).resolve().parent / ".proofcheck_ai_cache.json", a.model, a.provider)
        except ImportError:
            sys.exit("--ai needs the Anthropic SDK:  pip install anthropic")
    stems = Counter(f.with_suffix("").resolve() for f in files)
    for f in files:
        word = f.suffix.lower() in WORD_TYPES
        tag = f"_{f.suffix[1:].lower()}" if stems[f.with_suffix("").resolve()] > 1 else ""   # same name, two types
        marked = None if a.no_save else str(f.with_name(f"{f.stem}{tag}_marked{'.docx' if word else '.pdf'}"))
        rep = (check_word if word else check_pdf)(str(f), a.verbose, ai, marked)
        print(rep.text() + "\n")
        if not a.no_save:
            out = f.with_name(f"{f.stem}{tag}_proofcheck.txt")
            out.write_text(rep.text(), encoding="utf-8")
            print(f"Report saved: {out}\n")
    if ai:
        ai.save()
        print(ai.usage_text())


if __name__ == "__main__":
    main()
