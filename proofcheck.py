#!/usr/bin/env python3
"""
Temples of Kerala - content proof-checker (follows the "Checklist for Temple Data Entry").

Checks the CONTENT of a laid-out PDF (same template as 306-315.pdf / 326-340.pdf /
379-390.pdf). Font sizes, spacing and margins are not checked.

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
  * language rules: British spelling, no comma before 'and', 'Asura' not
    'demon', 'Naga Devatha' not 'serpent gods', 'Lord Hanuman / Hanuman Swamy',
    'sub deity' not 'subsidiary deity', never the term 'slave', 'am/pm', repeated words,
    name spellings

With --ai (an AI model reads every temple; Groq gpt-oss-120b by default, Google Gemini as backup)
  * order: Introduction > History > Legend > Architecture > Festivals >
    Offerings > Timings > Key highlights, and missing sections
  * Introduction: 4-5+ sentences, location, main deity, significance
  * History: 1-2 paragraphs, dates or periods, no legend mixed in, no unverified claims
  * Legend: 1-2 paragraphs, concise
  * Architecture: entrance > pathway > flagpost > mandapas > Nalambalam >
    path to Sreekovil > Sreekovil > art > main deity > sub deities
  * Festivals: one paragraph at most, English and Malayalam months
  * Offerings: 3-4 main offerings, one sentence each
  * Timings: the 8 items in order (opening ... closing pooja)
  * grammar, punctuation, British English, unverified or over-elaborate content
  Without --ai the section order is only a keyword guess.

Usage:
    python proofcheck.py file1.pdf [file2.pdf ...]      (or a folder)
    python proofcheck.py *.pdf --ai                     (full check with the AI: Groq, Gemini as backup)
    python proofcheck.py *.pdf --ai --provider gemini   (Gemini first, Groq as backup)
    python proofcheck.py *.pdf --ai --provider claude   (use Claude Haiku instead)
    python proofcheck.py *.pdf -v                       (also list each paragraph and its section)

--ai with Groq (default) needs   GROQ_API_KEY=gsk_...   in the .env file next to this script, and
             GEMINI_API_KEY=...  for the backup, used when Groq's limit is reached, the entry is too
             long for Groq, or Groq is down.
--ai --provider claude needs:  pip install anthropic,  then  ant auth login  (or put the line
             ANTHROPIC_API_KEY=sk-ant-...  in the .env file).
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
HISTORY_MAX_PARAGRAPHS = 2
LEGEND_MAX_PARAGRAPHS = 2
FESTIVALS_MAX_PARAGRAPHS = 1
OFFERINGS_RANGE = (3, 4)
MIN_PHOTOS = 7

ARCHITECTURE_ORDER = ["Entrance", "Pathway to the temple", "Flagpost / Dwajasthambam",
                      "Mandapas and other structures", "Nalambalam",
                      "Pathway to the Sreekovil", "Sreekovil shape and speciality",
                      "Murals, carvings, sculptures", "Main deity and idol",
                      "Sub deities and their locations"]
TIMING_ORDER = ["Morning opening time", "Opening pooja", "Noon closing time", "Noon pooja",
                "Evening reopening time", "Evening pooja", "Evening closing time", "Closing pooja"]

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
MAPS_URL_RE = re.compile(r"https?://(maps\.app\.goo\.gl|goo\.gl/maps|www\.google\.[a-z.]+/maps)/\S+")
SUBTITLE_RE = re.compile(r"^[A-Z][\w'\- ]*(, [A-Z][\w'\- ]*)*, Dist\. [A-Z][a-z]+\.?$")
SUBTITLE_ENDS_WITH_PERIOD = True
FOOTER_FORMAT = "Kerala {first} to {last}"
SMALL_WORDS = {"of", "and", "the", "at", "in", "on", "a", "an"}

ENGLISH_MONTHS = r"\b(January|February|March|April|May|June|July|August|September|October|November|December)\b"
MALAYALAM_MONTHS = (r"\b(Chingam|Kanni|Thulam|Thulaam|Vrischikam|Vrishchikam|Vruschikam|Dhanu|Makaram|"
                    r"Kumbham|Kumbam|Meenam|Medam|Edavam|Idavam|Mithunam|Karkidakam|Karkkidakam|Karkataka)\b")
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
TITLE_COLOR = 0xBD081B
COLOR_TOLERANCE = 24
BULLET_CHARS = {"•", "", "", "�", "▪", "●", "◦", "", "-", "–", "*"}

# ==================================================================== AI (--ai)
AI_PROVIDER = "groq"                # "groq" (default), "gemini" or "claude"
AI_BACKUP = {"groq": "gemini", "gemini": "groq"}   # used when the main AI cannot answer; {} = no backup
GEMINI_MODELS = ["gemini-3.8-flash",     # free-tier models, best first; a model that is busy or at its
                 "gemini-3.5-flash",     # daily limit hands over to the next one
                 "gemini-3.5-flash-lite"]
GEMINI_MODEL = GEMINI_MODELS[0]
GEMINI_URL = "https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
GEMINI_WORKERS = 1                  # temples checked at the same time (the free tier allows few requests a minute)
GEMINI_MAX_OUTPUT = 32768           # reply allowance, thinking included
GEMINI_MAX_WAIT = 65                # on a per-minute limit, wait up to this many seconds before giving up
GROQ_MODEL = "openai/gpt-oss-120b"
GROQ_URL = "https://api.groq.com/openai/v1/chat/completions"
GROQ_EFFORT = "low"                  # low keeps each request inside the free tier limit
AI_MAX_OUTPUT = 6000                # reply allowance; made smaller automatically if Groq refuses the request
GROQ_TPM = 8000                     # tokens per minute on your Groq plan (free tier: 8000); raise if you upgrade
AI_MIN_OUTPUT = 1800                # below this the review cannot fit, so the request is not sent
AI_MODEL = "claude-haiku-5-5"       # used with --provider claude
AI_EFFORT = "medium"                # low / medium / high: how hard the model thinks
AI_LABEL = "AI"
AI_WORKERS = 1                      # Groq: one temple at a time (the free tier allows 8,000 tokens a minute)
CLAUDE_WORKERS = 4                  # Claude: temples checked at the same time
# Claude prices in US$ per million tokens: (input, output) for prompts up to LONG_PROMPT tokens,
# then for longer prompts. Checked 2026-12-10 at platform.claude.com/docs/en/about-claude/pricing.
AI_PRICES = {
    "claude-haiku-5-5": ((0.10, 0.50), (0.50, 2.50)),
    "claude-sonnet-5-5": ((2.00, 10.00), (2.00, 10.00)),
    "claude-opus-5-5": ((4.00, 20.00), (4.00, 20.00)),
}
LONG_PROMPT = 100_000
MONTHLY_TEMPLES = 2000              # the cost summary also projects the cost for this many temples
DAILY_LIMIT_INR = 100               # stop sending temples to Claude once today's spend reaches this (0 = no limit)
USD_TO_INR = 90                     # exchange rate used for the limit; update it now and then
AI_CALL_RESERVE_USD = 0.01          # kept free for each request still running, so the limit is not overshot
SPEND_FILE = Path(__file__).resolve().parent / ".proofcheck_ai_spend.json"   # spend per day, shared by every run
AI_PROMPT_VERSION = "4"             # bump to invalidate cached results after editing the prompt

AI_SYSTEM = f"""You are the editor of the reference book "Temples of Kerala - Unique Features". You check one temple entry against the house checklist below and report what an editor must fix.

The entry arrives as numbered paragraphs, extracted from a two-column PDF; a paragraph may continue the one before it. The Key highlights list is checked separately and is not included.

CHECKLIST

Order of content: Introduction, History, Legend, Architecture, Festivals, Offerings, Timings.

Introduction: at least 4-5 sentences; a brief introduction to the temple, its location, main deity and significance.

History: one large paragraph or two paragraphs. Only recorded, documented history, with years, dates, periods or documented events wherever possible. History must not be mixed with legends, myths or folktales. No unverified historical claims presented as fact.

Legend: one or two paragraphs. More than one important legend may be given. Precise and concise, without long explanations (for example, the meaning of mantras or their parts is not needed).

Architecture: describe in this order: {"; ".join(ARCHITECTURE_ORDER)}. The main deity and the sub deities belong at the end of the architecture section. Items that do not exist at a temple may be absent.

Festivals: the important festivals and auspicious days, each with the English month and the Malayalam month, a short description of each, and the religious or traditional significance of important days. One large paragraph at most.

Offerings: 3 or 4 main offerings, one sentence each describing it.

Timings, in this order: {"; ".join(TIMING_ORDER)}.

General: factual and concise, suitable for a reliable reference. No assumptions or unverified claims presented as fact. No unnecessary detail on rituals, mantras or traditional explanations. British English grammar, spelling and punctuation; no comma immediately before "and". Use "Asura" instead of "demon"; "Naga Devatha" instead of "serpent gods"; "Lord Hanuman", "Hanuman Swamy" or "Anjaneya" instead of a bare "Hanuman"; "sub deity" instead of "subsidiary deity". Do not use the term "slave" (or "slavery", "enslaved"): rephrase it.

HOW TO REPORT

- labels: the one section each paragraph is mainly about. A passing mention of another topic does not change its section.
- missing_sections: sections with no content anywhere. Legend is missing only if no legend or traditional belief is given at all.
- misplaced: content that sits in the wrong place in the section order, with paragraph numbers, the section it belongs to, and where it should go. A brief cross-reference is not misplaced.
- introduction: whether the introduction gives the location, the main deity and the significance.
- architecture_issues: items described out of the required order, or main deity / sub deities placed outside the end of the architecture section.
- festival_issues: festivals without an English month or a Malayalam month, without a short description, or a festivals section longer than one large paragraph.
- offerings_count: how many distinct main offerings are described. offerings_issues: offerings lacking a description, or descriptions much longer than one sentence each.
- timings_missing: required timing items not given. timings_order_issues: items given out of order.
- content_issues: history mixed with legend; unverified claims stated as fact; unnecessary elaboration of rituals, mantras or explanations; wording that is not concise. Quote the exact words.
- language_issues: read every sentence. Report first, as most important: spelling mistakes (misspelt English words, and the same name spelt two different ways in the entry), comma and full stop errors (missing, extra or misplaced), and spacing errors (two words run together, no space after a comma or full stop, a space before a comma or full stop). Then grammar and terminology errors. At most 25. Quote the exact words (a few words around the error) and give the corrected words; type is spelling, comma, full stop, spacing, punctuation, grammar or terminology. House style: never suggest adding a comma before "and"; time ranges such as 10:00–10:30 am take no spaces around the dash; Malayalam and Sanskrit words and names (Ushapooja, Uchapooja, Pinvilakku, Naga-raja) are spelt as the entry spells them: report them only when the entry spells the same word two different ways, and never split, join or re-hyphenate them. Report clear errors only, not style preferences. Skip American spellings and the comma before "and"; those are checked separately.

Report only real problems. Return empty lists when a part is fine."""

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
        "architecture_issues": STR_LIST,
        "festival_issues": STR_LIST,
        "offerings_count": {"type": "integer"},
        "offerings_issues": STR_LIST,
        "timings_missing": {"type": "array", "items": {"type": "string", "enum": TIMING_ORDER}},
        "timings_order_issues": STR_LIST,
        "content_issues": {"type": "array", "items": {
            "type": "object",
            "properties": {"category": {"type": "string", "enum": [
                               "history mixed with legend", "unverified claim",
                               "unnecessary elaboration", "not concise", "other"]},
                           "quote": {"type": "string"},
                           "problem": {"type": "string"}},
            "required": ["category", "quote", "problem"], "additionalProperties": False}},
        "language_issues": {"type": "array", "items": {
            "type": "object",
            "properties": {"type": {"type": "string", "enum": [
                               "spelling", "comma", "full stop", "spacing", "punctuation", "grammar", "terminology"]},
                           "quote": {"type": "string"},
                           "correction": {"type": "string"},
                           "reason": {"type": "string"}},
            "required": ["type", "quote", "correction", "reason"], "additionalProperties": False}},
    },
    "required": ["labels", "missing_sections", "misplaced", "introduction", "architecture_issues",
                 "festival_issues", "offerings_count", "offerings_issues", "timings_missing",
                 "timings_order_issues", "content_issues", "language_issues"],
    "additionalProperties": False,
}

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
        """The report. Within each temple, full stop / comma / spacing issues come first, then spelling."""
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
    """Issue lines sorted by importance (keeping their order otherwise); listing lines after them."""
    items = [l for l in run if ITEM_LINE_RE.match(l)]
    return sorted(items, key=issue_priority) + [l for l in run if not ITEM_LINE_RE.match(l)]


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
            t = " ".join(b["text"].split())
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
    intro = pars[0]["text"] if pars else ""
    n = len(sentences(intro))
    if pars and n < INTRO_MIN_SENTENCES:
        rep.add("WARN", f"Introduction: first paragraph has {n} sentence(s), checklist asks for at least "
                        f"{INTRO_MIN_SENTENCES}-5", anchor=par_anchor(pars, [0], title_anchor))
    if verbose:
        for i, p in enumerate(pars):
            rep.lines.append(f"        p{p['page'] + 1:<3} [{i + 1:>2}] {p['section']:<13} {short(p['text'], 50)}")


# ================================================================ CLAUDE CHECK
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


class AIChecker:
    """Sends each temple to the AI for the checklist review. Results are cached on disk."""

    def __init__(self, cache_path, model=None, provider=AI_PROVIDER):
        self.provider = provider
        self.cache_path = Path(cache_path)
        try:
            self.cache = json.loads(self.cache_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            self.cache = {}
        workers = {"groq": AI_WORKERS, "gemini": GEMINI_WORKERS}.get(provider, CLAUDE_WORKERS)
        self.pool = ThreadPoolExecutor(max_workers=workers)
        self.calls = 0
        self.usage = {"calls": 0, "in": 0, "out": 0, "cost": 0.0, "backup": 0}
        self._usage_lock = threading.Lock()
        self._running = 0                         # requests sent and not yet answered
        if provider == "claude":
            self._init_claude(model or AI_MODEL)
            self._ask = self._ask_claude
            return
        self.keys = {"groq": os.environ.get("GROQ_API_KEY", "").strip(),
                     "gemini": os.environ.get("GEMINI_API_KEY", "").strip()}
        self.models = {"groq": GROQ_MODEL, "gemini": GEMINI_MODEL}
        self.models[provider] = self.model = model or self.models[provider]
        if not self.keys[provider]:
            name = "GROQ_API_KEY=gsk_..." if provider == "groq" else "GEMINI_API_KEY=..."
            sys.exit(f"--ai: no {provider.title()} key found. Put the line   {name}\n"
                     "     in the .env file next to proofcheck.py (or set it as an environment variable).")
        backup = AI_BACKUP.get(provider)
        self.chain = [provider] + ([backup] if backup and self.keys[backup] else [])
        self.out_until = {"groq": 0.0, "gemini": 0.0}   # a provider at its limit is skipped until this time
        self.out_why = {}
        self.gemini_models = [model] if model and provider == "gemini" else GEMINI_MODELS
        self.model_out_until = {}                       # Gemini model -> skipped until this time
        self.gemini_answers = {}                        # Gemini model -> temples it checked
        self._ask = self._ask_chain

    def _init_claude(self, model):
        import anthropic                          # only needed with the Claude provider
        self.anthropic = anthropic
        self.model = model
        try:
            self.client = anthropic.Anthropic()   # API key, or an `ant auth login` profile
            self.client.models.retrieve(model)    # free call: checks credentials and model name
        except (TypeError, anthropic.AuthenticationError):
            sys.exit("--ai: no Claude API credentials found. Run `ant auth login` or set ANTHROPIC_API_KEY.")
        except anthropic.NotFoundError:
            sys.exit(f"--ai: model '{model}' not found.")
        except anthropic.APIConnectionError:
            sys.exit("--ai: cannot reach the Claude API (network error).")

    def _record(self, tokens_in, tokens_out, cache_read=0, cache_write=0):
        """Add one request's tokens and cost to the running totals."""
        price = AI_PRICES.get(self.model) if self.provider == "claude" else None
        cost = 0.0
        if price:
            p_in, p_out = price[1] if tokens_in + cache_read + cache_write > LONG_PROMPT else price[0]
            cost = (tokens_in * p_in + cache_write * p_in * 1.25 + cache_read * p_in * 0.1 + tokens_out * p_out) / 1e6
        with self._usage_lock:
            self.usage["calls"] += 1
            self.usage["in"] += tokens_in + cache_read + cache_write
            self.usage["out"] += tokens_out
            self.usage["cost"] += cost
            if cost:
                spend = self._read_spend()
                today = time.strftime("%Y-%m-%d")
                spend = {d: v for d, v in spend.items() if d >= time.strftime("%Y-%m-%d", time.localtime(time.time() - 31 * 86400))}
                spend[today] = spend.get(today, 0.0) + cost
                SPEND_FILE.write_text(json.dumps(spend, indent=1), encoding="utf-8")

    @staticmethod
    def _read_spend():
        try:
            return json.loads(SPEND_FILE.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    def spent_today(self):
        """US$ spent on Claude today (local date), by every run on this computer."""
        return self._read_spend().get(time.strftime("%Y-%m-%d"), 0.0)

    def _limited(self):
        return self.provider == "claude" and self.model in AI_PRICES and DAILY_LIMIT_INR > 0

    def _ask_within_limit(self, k, title, pars):
        """Send the request only if today's spend, plus a reserve for requests still running,
        stays under DAILY_LIMIT_INR."""
        if self._limited():
            with self._usage_lock:
                spent = self.spent_today() * USD_TO_INR
                reserve = (self._running + 1) * AI_CALL_RESERVE_USD * USD_TO_INR
                if spent + reserve > DAILY_LIMIT_INR:
                    return None, (f"daily AI limit reached (Rs {spent:.2f} of Rs {DAILY_LIMIT_INR} spent today) "
                                  f"- try again tomorrow or raise DAILY_LIMIT_INR")
                self._running += 1
        try:
            return self._ask(k, title, pars)
        finally:
            if self._limited():
                with self._usage_lock:
                    self._running -= 1

    def usage_text(self, since=None):
        """Tokens and cost so far, or since an earlier copy of self.usage."""
        with self._usage_lock:
            u = dict(self.usage)
        if since:
            u = {k: u[k] - since.get(k, 0) for k in u}
        if not u["calls"]:
            return f"AI usage ({self.provider} {self.model}): no AI calls (all results came from the cache)"
        line = (f"AI usage ({self.provider} {self.model}): {u['calls']} call(s), "
                f"{u['in']:,} input + {u['out']:,} output tokens")
        if u["backup"]:
            b = AI_BACKUP[self.provider]
            line += (f"\n  {u['backup']} temple(s) checked by the {b.title()} backup "
                     f"because {self.provider.title()} could not answer")
        if getattr(self, "gemini_answers", None):
            line += "\n  Gemini models used: " + ", ".join(f"{m} {n}x" for m, n in self.gemini_answers.items())
        if self.provider != "claude" or self.model not in AI_PRICES:
            return line + "\n  cost: not tracked for this provider - see its billing page"
        each = u["cost"] / u["calls"]
        text = (line + f" = ${u['cost']:.4f} (Rs {u['cost'] * USD_TO_INR:.2f})\n"
                f"  about ${each:.4f} a temple; {MONTHLY_TEMPLES:,} temples would cost about "
                f"${each * MONTHLY_TEMPLES:.2f} (Rs {each * MONTHLY_TEMPLES * USD_TO_INR:,.0f})")
        if DAILY_LIMIT_INR > 0:
            text += (f"\n  spent today: Rs {self.spent_today() * USD_TO_INR:.2f} of the Rs {DAILY_LIMIT_INR} "
                     f"daily limit")
        return text

    def submit(self, title, pars):
        raw = json.dumps([self.provider, self.model, AI_PROMPT_VERSION, AI_EFFORT, title, [p["text"] for p in pars]])
        k = hashlib.sha256(raw.encode("utf-8")).hexdigest()
        if k in self.cache:
            return self.pool.submit(lambda: (self.cache[k], None))
        return self.pool.submit(self._ask_within_limit, k, title, pars)

    def _mark_out(self, name, seconds, why):
        """Skip this provider for a while (its daily limit is reached, or its key is refused)."""
        self.out_until[name] = time.time() + seconds
        self.out_why[name] = why

    def _ask_chain(self, k, title, pars):
        """The main AI first; if it cannot answer (limit reached, entry too long, service down),
        the same temple goes to the backup."""
        errs = []
        for i, name in enumerate(self.chain):
            if time.time() < self.out_until[name]:
                errs.append(f"{name.title()} skipped ({self.out_why[name]})")
                continue
            data, err = (self._call_groq if name == "groq" else self._call_gemini)(title, pars)
            if data is not None:
                self.cache[k] = data
                if i:
                    with self._usage_lock:
                        self.usage["backup"] += 1
                return data, None
            errs.append(f"{name.title()}: {err}")
        if len(self.chain) == 1 and self.provider in AI_BACKUP:
            errs.append(f"no {AI_BACKUP[self.provider].upper()}_API_KEY set for the backup")
        return None, "; ".join(errs)

    def _call_gemini(self, title, pars):
        """Try each Gemini model in turn: a model that is busy or at its daily limit hands over
        to the next one (free-tier limits are counted per model)."""
        errs = []
        for model in self.gemini_models:
            if time.time() < self.model_out_until.get(model, 0):
                continue
            data, err, next_model = self._call_gemini_model(model, title, pars)
            if data is not None:
                with self._usage_lock:
                    self.gemini_answers[model] = self.gemini_answers.get(model, 0) + 1
                return data, None
            errs.append(f"{model} {err}")
            if not next_model:
                break
        return None, "; ".join(errs) or "every model is at its daily limit"

    def _call_gemini_model(self, model, title, pars):
        """One Gemini model. Returns (data, error, whether the next model may help)."""
        import urllib.error
        import urllib.request
        article = "\n\n".join(f"[{i + 1}] {p['text']}" for i, p in enumerate(pars))
        body = {
            "systemInstruction": {"parts": [{"text": AI_SYSTEM}]},
            "contents": [{"role": "user", "parts": [{"text": f"Temple: {title}\n\n{article}"}]}],
            "generationConfig": {"responseMimeType": "application/json", "responseJsonSchema": AI_SCHEMA,
                                 "maxOutputTokens": GEMINI_MAX_OUTPUT},
        }
        url = GEMINI_URL.format(model=model)
        for attempt in range(3):
            req = urllib.request.Request(url, data=json.dumps(body).encode("utf-8"), method="POST", headers={
                "Content-Type": "application/json", "x-goog-api-key": self.keys["gemini"]})
            try:
                with urllib.request.urlopen(req, timeout=300) as r:
                    resp = json.loads(r.read().decode("utf-8"))
                break
            except urllib.error.HTTPError as e:
                detail = e.read().decode("utf-8", "replace")
                try:
                    err = json.loads(detail)["error"]
                except (ValueError, KeyError, TypeError):
                    err = {"message": detail}
                if e.code == 429:
                    quotas = " ".join(v.get("quotaId", "") for d in err.get("details", [])
                                      for v in d.get("violations", []))
                    if "PerDay" in quotas or "per day" in err.get("message", "").lower():
                        self.model_out_until[model] = time.time() + 3600   # try this model again in an hour
                        return None, "daily limit reached", True
                    wait = next((float(d["retryDelay"].rstrip("s")) for d in err.get("details", [])
                                 if "retryDelay" in d), 30.0)
                    if wait <= GEMINI_MAX_WAIT and attempt < 2:       # per-minute limit: wait, then retry
                        time.sleep(wait + 1)
                        continue
                    return None, "rate limit", True
                if e.code == 402:
                    self._mark_out("gemini", 3600, "credit used up")
                    return None, "credit used up (add credit in AI Studio)", False
                if e.code in (401, 403):
                    self._mark_out("gemini", float("inf"), "key refused")
                    return None, "the API key was refused (check GEMINI_API_KEY)", False
                if e.code == 404:                                    # model withdrawn: skip it from now on
                    self.model_out_until[model] = float("inf")
                    return None, "model not available", True
                if e.code >= 500:                                    # busy or down: next model
                    return None, f"busy (error {e.code})", True
                return None, f"error {e.code}: {short(str(err.get('message', detail)), 160)}", False
            except (urllib.error.URLError, TimeoutError, OSError) as e:
                return None, f"network error ({e})", False
        else:
            return None, "rate limit", True
        self.calls += 1
        u = resp.get("usageMetadata") or {}
        self._record(u.get("promptTokenCount", 0), u.get("candidatesTokenCount", 0) + u.get("thoughtsTokenCount", 0))
        cand = (resp.get("candidates") or [{}])[0]
        reason = cand.get("finishReason", "")
        if reason == "MAX_TOKENS":
            return None, "response was cut off", True
        text = "".join(pt.get("text", "") for pt in (cand.get("content") or {}).get("parts", []) if not pt.get("thought"))
        if not text:
            return None, f"no answer ({reason or resp.get('promptFeedback', {}).get('blockReason', 'unknown')})", True
        try:
            return json.loads(text), None, False
        except ValueError:
            return None, "unreadable response", True

    def _call_groq(self, title, pars):
        import urllib.error
        import urllib.request
        article = "\n\n".join(f"[{i + 1}] {p['text']}" for i, p in enumerate(pars))
        prompt = AI_SYSTEM + title + article + json.dumps(AI_SCHEMA)
        est_in = int(len(prompt) / 4.2)                      # rough token count (measured: ~4.5 chars a token)
        if est_in + AI_MIN_OUTPUT > GROQ_TPM:
            return None, (f"entry too long for the plan's {GROQ_TPM} tokens/minute (about {est_in} tokens of text)")
        out = AI_MAX_OUTPUT
        body = {
            "model": self.models["groq"],
            "reasoning_effort": GROQ_EFFORT,
            "max_completion_tokens": out,
            "temperature": 0.2,
            "messages": [{"role": "system", "content": AI_SYSTEM},
                         {"role": "user", "content": f"Temple: {title}\n\n{article}"}],
            "response_format": {"type": "json_schema",
                                "json_schema": {"name": "temple_review", "strict": True, "schema": AI_SCHEMA}},
        }
        for attempt in range(6):
            body["max_completion_tokens"] = out
            req = urllib.request.Request(GROQ_URL, data=json.dumps(body).encode("utf-8"), method="POST", headers={
                "Content-Type": "application/json", "Authorization": f"Bearer {self.keys['groq']}",
                "User-Agent": "proofcheck/1.0"})
            try:
                with urllib.request.urlopen(req, timeout=300) as r:
                    resp = json.loads(r.read().decode("utf-8"))
                break
            except urllib.error.HTTPError as e:
                detail = e.read().decode("utf-8", "replace")
                if e.code == 413 and out - 1500 >= AI_MIN_OUTPUT:   # too big for the plan: smaller reply allowance
                    out -= 1500
                    continue
                if e.code == 429:
                    m = re.search(r"try again in (?:(\d+)h)?(?:(\d+)m)?(?:([\d.]+)s)?", detail)
                    wait = (int(m.group(1) or 0) * 3600 + int(m.group(2) or 0) * 60 + float(m.group(3) or 0)) if m else 0
                    if not wait:
                        try:
                            wait = float(e.headers.get("retry-after") or 0)
                        except ValueError:
                            wait = 0
                    if re.search(r"per day|\(TPD\)|\(RPD\)", detail) or wait > 90:   # daily limit: skip Groq a while
                        self._mark_out("groq", max(wait, 600), "daily limit reached")
                        return None, "daily limit reached"
                    if attempt < 5:                                # per-minute limit: wait as told, then retry
                        time.sleep((wait or 15 * (attempt + 1)) + 1)
                        continue
                    return None, "rate limit"
                if e.code == 413:
                    return None, f"entry too long for the plan's {GROQ_TPM} tokens/minute limit"
                if e.code == 401:
                    self._mark_out("groq", float("inf"), "key refused")
                    return None, "the API key was refused (check GROQ_API_KEY)"
                try:
                    detail = json.loads(detail)["error"]["message"]
                except (ValueError, KeyError, TypeError):
                    pass
                return None, f"error {e.code}: {short(str(detail), 160)}"
            except (urllib.error.URLError, TimeoutError, OSError) as e:
                return None, f"network error ({e})"
        else:
            return None, "rate limit"
        self.calls += 1
        u = resp.get("usage") or {}
        self._record(u.get("prompt_tokens", 0), u.get("completion_tokens", 0))
        choice = resp["choices"][0]
        if choice.get("finish_reason") == "length":
            return None, "response was cut off"
        try:
            return json.loads(choice["message"]["content"]), None
        except (TypeError, ValueError, KeyError):
            return None, "unreadable response"

    def _ask_claude(self, k, title, pars):
        article = "\n\n".join(f"[{i + 1}] {p['text']}" for i, p in enumerate(pars))
        a = self.anthropic
        try:
            with self.client.messages.stream(
                model=self.model,
                max_tokens=64000,
                system=AI_SYSTEM,
                output_config={"effort": AI_EFFORT,
                               "format": {"type": "json_schema", "schema": AI_SCHEMA}},
                messages=[{"role": "user", "content": f"Temple: {title}\n\n{article}"}],
            ) as stream:
                resp = stream.get_final_message()
        except a.AuthenticationError:
            return None, "no valid credentials (run `ant auth login` or set ANTHROPIC_API_KEY)"
        except a.RateLimitError:
            return None, "rate limited - try again later"
        except a.APIStatusError as e:
            return None, f"API error {e.status_code}: {e.message}"
        except a.APIConnectionError:
            return None, "network error"
        self.calls += 1
        u = resp.usage
        self._record(u.input_tokens, u.output_tokens,
                     u.cache_read_input_tokens or 0, u.cache_creation_input_tokens or 0)
        if resp.stop_reason == "refusal":
            return None, "the model declined this request"
        if resp.stop_reason == "max_tokens":
            return None, "response was cut off"
        text = next((b.text for b in resp.content if b.type == "text"), None)
        try:
            data = json.loads(text)
        except (TypeError, ValueError):
            return None, "unreadable response"
        self.cache[k] = data
        return data, None

    def save(self):
        self.pool.shutdown(wait=True)
        self.cache_path.write_text(json.dumps(self.cache, indent=1), encoding="utf-8")


def para_numbers(numbers, n):
    return [int(x) - 1 for x in re.findall(r"\d+", numbers) if 0 < int(x) <= n]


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
        rep.add("ERROR", f"Introduction: {n} sentence(s) - checklist asks for at least {INTRO_MIN_SENTENCES}-5",
                anchor=at("Introduction"))
    if len(idx["History"]) > HISTORY_MAX_PARAGRAPHS:
        rep.add("WARN", f"History: {len(idx['History'])} paragraphs - checklist asks for one large paragraph or two",
                anchor=at("History"))
    if idx["History"] and not re.search(DATE_OR_PERIOD, text_of("History"), re.I):
        rep.add("WARN", "History: no years, dates or historical periods mentioned", anchor=at("History"))
    if len(idx["Legend"]) > LEGEND_MAX_PARAGRAPHS:
        rep.add("WARN", f"Legend: {len(idx['Legend'])} paragraphs - checklist asks for one or two, kept concise",
                anchor=at("Legend"))
    fest = text_of("Festivals")
    if len(idx["Festivals"]) > FESTIVALS_MAX_PARAGRAPHS:
        rep.add("WARN", f"Festivals: {len(idx['Festivals'])} paragraphs - checklist allows one large paragraph at most",
                anchor=at("Festivals"))
    if fest:
        has_ml, has_en = re.search(MALAYALAM_MONTHS, fest), re.search(ENGLISH_MONTHS, fest)
        msg = ("Malayalam months given without the English months" if has_ml and not has_en else
               "English months given without the Malayalam months" if has_en and not has_ml else
               "no months given" if not has_en and not has_ml else None)
        if msg:
            rep.add("ERROR", f"Festivals: {msg}", anchor=at("Festivals"))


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

    # order
    if data["missing_sections"]:
        rep.add("ERROR", f"Section(s) missing: {', '.join(data['missing_sections'])}", anchor=title_anchor)
    for m in data["misplaced"]:
        nums = para_numbers(m["paragraphs"], len(pars))
        rep.add("ERROR", f"Order: {m['section']} content out of place - {m['problem']}",
                rects=par_areas(pars, nums), anchor=title_anchor)
    if not data["missing_sections"] and not data["misplaced"]:
        rep.add("OK", "All sections present and in checklist order")

    section_rules(rep, pars, title_anchor)
    gaps = [k for k, v in (("location", "gives_location"), ("main deity", "gives_main_deity"),
                           ("significance", "gives_significance")) if not data["introduction"][v]]
    if gaps:
        rep.add("ERROR", f"Introduction does not give: {', '.join(gaps)}", anchor=at("Introduction"))
    for issue in data["architecture_issues"]:
        rep.add("WARN", f"Architecture: {issue}", anchor=at("Architecture"))
    for issue in data["festival_issues"]:
        rep.add("WARN", f"Festivals: {issue}", anchor=at("Festivals"))

    # offerings
    lo, hi = OFFERINGS_RANGE
    if not lo <= data["offerings_count"] <= hi:
        rep.add("WARN", f"Offerings: {data['offerings_count']} main offerings described - checklist asks for {lo}-{hi}",
                anchor=at("Offerings"))
    for issue in data["offerings_issues"]:
        rep.add("WARN", f"Offerings: {issue}", anchor=at("Offerings"))

    # timings
    if data["timings_missing"]:
        rep.add("ERROR", f"Timings missing: {', '.join(data['timings_missing'])}", anchor=at("Timings"))
    for issue in data["timings_order_issues"]:
        rep.add("WARN", f"Timings order: {issue}", anchor=at("Timings"))

    # content and language - highlighted where quoted
    for c in data["content_issues"]:
        rep.add("WARN", f"Content ({c['category']}): \"{short(c['quote'], 70)}\" - {c['problem']}", **quoted(c["quote"]))
    for l in data["language_issues"]:
        change = changed_words(l["quote"], l["correction"])
        if change is None:            # the "correction" changes nothing visible: skip it
            continue
        before, after = change
        if re.search(r",\s+and\b", l["correction"]) and not re.search(r",\s+and\b", l["quote"]):
            continue                  # house style: no comma before "and"
        kind = l.get("type", "grammar")
        level = "ERROR" if kind in ("spelling", "comma", "full stop", "spacing", "punctuation") else "WARN"
        rep.add(level, f"{kind.capitalize()}: \"{before}\" -> \"{after}\" ({l['reason']})", **quoted(l["quote"]))

    if verbose:
        for i, p in enumerate(pars):
            rep.lines.append(f"        p{p['page'] + 1:<3} [{i + 1:>2}] {p['section']:<13} {short(p['text'], 50)}")


# ============================================================= LANGUAGE RULES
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

    rules = [
        (r"\bdemon[- ]kings?\b|\bdemons?\b|\bdemoness\b", "use 'Asura' instead of"),
        (r"\bserpent[- ](gods?|deit\w+)\b|\bsnake[- ](gods?|deit\w+)\b", "use 'Naga Devatha' instead of"),
        (r"\bsubsidiary deit\w+\b", "use 'sub deity' or 'other deity' instead of"),
    ]
    for rx, advice in rules:
        for k in dict.fromkeys(m.group(0) for m in re.finditer(rx, text, re.I)):
            rep.add("WARN", f"Terminology: {advice} '{k}'", quote=k, pages=tpages)
    for k in dict.fromkeys(m.group(0) for m in re.finditer(r"\b(?:en)?slav(?:e|es|ed|ery|ing|ish)\b", text, re.I)):
        rep.add("ERROR", f"Terminology: do not use the term '{k}' - rephrase it", quote=k, pages=tpages)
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


def name_variants(rep, title, text, pages):
    """Words that look like a misspelling of a word in the temple's name."""
    for w in {w for w in title.split() if len(w) >= 6 and w not in ("Temple", "Bhagavathy", "Mahadeva")}:
        variants = Counter(x for x in re.findall(r"\b[A-Z][a-z]{4,}\b", text)
                           if x.lower() != w.lower() and x[0].lower() == w[0].lower()
                           and not w.lower().startswith(x.lower()) and abs(len(x) - len(w)) <= 2
                           and difflib.SequenceMatcher(None, x.lower(), w.lower()).ratio() >= 0.85)
        for v, c in variants.most_common():
            rep.add("WARN", f"Spelling: '{v}' ({c}x) differs from the title's '{w}'", word=(v, (), ()), pages=pages)


def title_checks(rep, title, title_loc, pages):
    for w in [w for w in title.split() if w[0].islower() and w not in SMALL_WORDS]:
        rep.add("ERROR", f"Title word not capitalised: '{w}'", word=(w, (), ()), pages=pages)
    if not re.search(r"\bTemple$", title):
        rep.add("WARN", "Title does not end with 'Temple'", rects=title_loc)
    if re.search(r"\bSri\b", title):
        rep.add("WARN", "Title uses 'Sri' - house spelling is 'Sree'", word=("Sri", (), ()), pages=pages)


def subtitle_checks(rep, subtitle, sub_loc, title_anchor):
    if not subtitle:
        rep.add("ERROR", "Location line (subtitle) missing under the title", anchor=title_anchor)
    elif not SUBTITLE_RE.match(subtitle):
        rep.add("ERROR", f"Location line should read 'Place, Taluk, Dist. District.' - got '{subtitle}'", rects=sub_loc)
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
            rep.add("ERROR", f"Cover range {mm.group(0)} does not match file name range {first_no}-{last_no}",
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
        rep.add("OK" if want == len(temples) else "ERROR",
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
                rep.add("ERROR", f"Footer missing - should be '{want_footer}'",
                        rects=[(x, pymupdf.Rect(0, doc[x].rect.height - 45, doc[x].rect.width, doc[x].rect.height))
                               for x in fp])
            else:
                rep.add("ERROR", f"Footer reads '{ft}' - should be '{want_footer}'", quote=ft, pages=fp)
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
            rep.add("ERROR", "Temple number missing at the top of the first page", anchor=title_anchor)
        elif first_no and hdr[0] != str(first_no + n):
            rep.add("ERROR", f"Temple number is {hdr[0]}, expected {first_no + n}", quote=hdr[0], pages=[tp[0]])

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
            rep.add("ERROR", "Key highlights section missing", anchor=title_anchor)
        else:
            kh_rect = [(kp, pymupdf.Rect(kh[0][1]["bbox"]))]
            uy = next((s["bbox"][3] for p, s in urls if p == kp), 10_000)
            kh_spans = [s for s in pages[kp]["spans"] if ky < s["y0"] < uy]
            glyphs = sum(1 for s in kh_spans if s["line_start"] and s["text"].strip()[:1] in BULLET_CHARS)
            x_kh = kh[0][1]["x0"]
            dots = sum(1 for d in pages[kp]["dots"] if ky < d.y0 < uy and d.x0 < x_kh + 40)
            if max(glyphs, dots) < 3:
                rep.add("ERROR", "Key highlights are not in bullet points", rects=kh_rect)
            missing = key_highlights_missing(kh_text)
            if not urls:
                missing.append("map link")
            elif not MAPS_URL_RE.search(urls[0][1]["text"].strip()):
                rep.add("ERROR", f"Map link is not a Google Maps link: {urls[0][1]['text'].strip()}",
                        rects=[(urls[0][0], pymupdf.Rect(urls[0][1]["bbox"]))])
            if missing:
                rep.add("ERROR", "Key highlights missing: " + "; ".join(missing), rects=kh_rect)
            else:
                rep.add("OK", "Key highlights complete")

        # photographs
        photos = set()
        for p in tp:
            for r in pages[p]["photos"]:
                is_map = kh and p == kp and r.y1 > ky - 20 and r.x0 > kh[0][1]["x0"] + 100
                if not is_map:
                    photos.add((p, round(r.x0), round(r.y0)))
        if len(photos) < MIN_PHOTOS:
            rep.add("ERROR", f"Only {len(photos)} photograph(s) - checklist asks for at least {MIN_PHOTOS}-8",
                    anchor=title_anchor)

        # section order and checklist content
        structure_jobs(rep, ai, ai_jobs, title, pars, list(tp), title_anchor, verbose)

        # language rules and name spellings
        body_text = " ".join(p["text"] for p in pars) + " " + kh_text
        name_variants(rep, title, body_text, list(tp))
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
            rep.add("ERROR", "Key highlights section missing (add a 'Key highlights' heading)", anchor=title_anchor)
        else:
            kh_text = " ".join(t for _, t, _ in kh_items)
            kh_loc = [(kh_head, None)]
            items = [(i, b) for i, t, b in kh_items if not is_map_line(t, paras[i])]   # map line need not be a bullet
            plain = [i for i, b in items if not b]
            if plain:
                rep.add("ERROR", f"Key highlights: {len(plain)} of {len(items)} item(s) are not bullet points",
                        rects=[(i, None) for i in plain])
            missing = key_highlights_missing(kh_text)
            links = [h.address for i, _, _ in kh_items for h in paras[i].hyperlinks if h.address]
            links += [m.group(0) for _, t, _ in kh_items for m in re.finditer(r"https?://\S+", t)]
            if not links:
                missing.append("map link")
            elif not any(MAPS_URL_RE.search(u) for u in links):
                rep.add("ERROR", f"Map link is not a Google Maps link: {links[0]}", rects=kh_loc)
            if missing:
                rep.add("ERROR", "Key highlights missing: " + "; ".join(missing), rects=kh_loc)
            else:
                rep.add("OK", "Key highlights complete")
            photos -= kh_photos                      # a map screenshot is not a temple photograph
        if photos < MIN_PHOTOS:
            rep.add("ERROR", f"Only {photos} photograph(s) - checklist asks for at least {MIN_PHOTOS}-8",
                    anchor=title_anchor)

        # structure from headings (exact) when the entry uses section headings
        uses_headings = len({h for _, h in headings if h != "Key highlights"}) >= 2
        if uses_headings:
            body_heads = list(headings)
            seq = [h for _, h in body_heads]
            rep.add("INFO", "Headings: " + " > ".join(seq))
            for sec in BODY_SECTIONS:
                if sec not in seq:
                    rep.add("ERROR", f"Section missing: no '{sec}' heading", anchor=title_anchor)
            top = -1
            for i, h in body_heads:
                if SECTIONS.index(h) < top:
                    rep.add("ERROR", f"Order: '{h}' heading comes after a later section", rects=[(i, None)])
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
    ap.add_argument("--provider", choices=["gemini", "groq", "claude"], default=AI_PROVIDER,
                    help=f"AI service for --ai (default {AI_PROVIDER})")
    ap.add_argument("--model", default=None,
                    help=f"model for --ai (default {GEMINI_MODEL} on Gemini, {GROQ_MODEL} on Groq, {AI_MODEL} on Claude)")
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
            sys.exit("--ai with Claude needs the Anthropic SDK:  pip install anthropic")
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
