#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_kg.py - AyurOntology: build the OWL 2 DL ontology and the RDF knowledge
graph from the three refined Nighantu workbooks.

Reimplementation written from the Methods of the paper (Sections 3.3-3.5):
a deterministic, rule-based pipeline; no machine-learning component.

    python build_kg.py \
        --bhav Bhavaprakasha_Nighantu_Final.xlsx \
        --dhan Dhanvantari_Nighantu_Final.xlsx \
        --raja Raja_Nighantu_Final.xlsx \
        --outdir release

Outputs (under --outdir)
    ontology/AyurOntology.ttl        schema (14 classes, 21 object properties,
                                     11 datatype properties)
    kg/AyurKG.nt                     the knowledge graph, N-Triples
    data/entries_normalised.csv      one row per head-word entry, normalised
    data/expert_validation_sample.csv  100 derived assertions for expert verification
                                     (50 target conditions, 50 attribute-value mappings)
    results/build_stats.json         exact counts of the build
    results/review_unmapped.csv      values the rules could not map (for review)

    python build_kg.py --selftest    run the unit tests of the dosha rules only

Requirements: Python >= 3.10, pandas, openpyxl.

IMPORTANT - what this file is and is not
    * The original build script was not available when this file was written.
      This is a fresh implementation of the rules as they are described in the
      paper. Counts (triples, individuals, synonyms ...) will therefore NOT be
      identical to the numbers printed in the paper; rerun, then update the
      paper from results/build_stats.json.
    * The dosha-effect rule contains the correction found in the expert
      validation: an agent ending (-krt, -kara, -karttri ...) does not mean
      "increase" when the stem before it is a word for destruction or
      pacification (nasa, vinasa, dhvamsa, ksaya, samana, prasamana ...).
      See DEC_STEMS below.
    * Choices that the paper does not specify are marked "ASSUMPTION" in the
      comments, so that they can be reviewed and changed in one place.
"""
import argparse
import csv
import hashlib
import json
import os
import re
import sys
import unicodedata
from collections import Counter, defaultdict

# --------------------------------------------------------------------------- #
# 0. Configuration
# --------------------------------------------------------------------------- #

# Namespace: the address of the repository. The IRIs are identifiers; they are
# not resolvable web resources. Pass --ns to use another namespace (for example a
# registered w3id.org address); it must end with / or #.
DEFAULT_NS = "https://github.com/shivayurveda/Ayur_nighantu_ontology/"

NIGHANTUS = {
    "BHAV": "Bhavaprakasha Nighantu",
    "DHAN": "Dhanvantari Nighantu",
    "RAJA": "Raja Nighantu",
}

RDF = "http://www.w3.org/1999/02/22-rdf-syntax-ns#"
RDFS = "http://www.w3.org/2000/01/rdf-schema#"
XSD = "http://www.w3.org/2001/XMLSchema#"
SA = "sa-Deva"

# --------------------------------------------------------------------------- #
# 1. Text helpers
# --------------------------------------------------------------------------- #

def nfc(s):
    return unicodedata.normalize("NFC", str(s))


def is_empty(v):
    if v is None:
        return True
    s = str(v).strip()
    return s in ("", "nan", "None", "-", "\u2013", "\u2014")  # - en-dash em-dash


def collapse(s):
    return re.sub(r"\s+", " ", nfc(s)).strip()


def short_hash(s, n=12):
    return hashlib.sha1(nfc(s).encode("utf-8")).hexdigest()[:n]


_BRACKET = re.compile(r"[\(\[]([^\)\]]*)[\)\]]")


def split_outside(cell):
    """Split a cell on comma, semicolon and slash that are outside brackets."""
    out, cur, depth = [], "", 0
    for ch in nfc(cell):
        if ch in "([":
            depth += 1
        elif ch in ")]":
            depth = max(0, depth - 1)
        if ch in ",;/" and depth == 0:
            out.append(cur)
            cur = ""
        else:
            cur += ch
    out.append(cur)
    return [o.strip() for o in out if o.strip()]


def split_qualifier(term):
    """'कषाय (बाल)' -> ('कषाय', 'बाल'). Several bracket groups are joined."""
    quals = [collapse(q) for q in _BRACKET.findall(term) if collapse(q)]
    core = collapse(_BRACKET.sub(" ", term))
    return core, ("; ".join(quals) if quals else None)


_END = re.compile(r"(?:\u0903|\u0902|\u092e\u094d)$")  # visarga, anusvara, -म्


def strip_final(s):
    """Remove final visarga, anusvara or -म् (head words, synonyms, karma)."""
    return _END.sub("", s)


def norm_name(s):
    """Head words and synonyms: remove bracketed glosses, final ः ं म्."""
    core, _ = split_qualifier(s)
    return strip_final(core.replace(" ", ""))


# --------------------------------------------------------------------------- #
# 2. Controlled vocabularies (Section 3.3)
# --------------------------------------------------------------------------- #
# canonical Devanagari form -> ASCII name used in the IRI.
CANON = {
    "rasa": {"मधुर": "Madhura", "अम्ल": "Amla", "लवण": "Lavana", "कटु": "Katu",
             "तिक्त": "Tikta", "कषाय": "Kashaya", "क्षार": "Kshara"},
    "virya": {"उष्ण": "Ushna", "शीत": "Sheeta"},
    "vipaka": {"मधुर": "Madhura", "अम्ल": "Amla", "कटु": "Katu"},
    "guna": {"गुरु": "Guru", "लघु": "Laghu", "शीत": "Sheeta", "उष्ण": "Ushna",
             "स्निग्ध": "Snigdha", "रूक्ष": "Ruksha", "मन्द": "Manda",
             "तीक्ष्ण": "Tikshna", "स्थिर": "Sthira", "सर": "Sara",
             "मृदु": "Mridu", "कठिन": "Kathina", "विशद": "Vishada",
             "पिच्छिल": "Picchila", "श्लक्ष्ण": "Shlakshna", "खर": "Khara",
             "सूक्ष्म": "Sukshma", "स्थूल": "Sthula", "सान्द्र": "Sandra",
             "द्रव": "Drava"},
}
# alternative names -> canonical form
ALIAS = {
    "rasa": {"स्वादु": "मधुर", "आम्ल": "अम्ल", "कटुक": "कटु", "तुवर": "कषाय"},
    "virya": {"शीतल": "शीत", "हिम": "शीत", "शिशिर": "शीत",
              # confirmed by the authors: kosna = isat + usna; intensity is not retained.
              "कोष्ण": "उष्ण"},
    "vipaka": {"स्वादु": "मधुर", "आम्ल": "अम्ल", "कटुक": "कटु"},
    "guna": {"शीतल": "शीत", "हिम": "शीत", "शिशिर": "शीत", "गुरू": "गुरु", "गुर्वी": "गुरु", "लघ्वी": "लघु",
             "मृद्वी": "मृदु", "कठोर": "कठिन", "तीक्ष्णा": "तीक्ष्ण"},
}
VOCAB = {k: dict(v) for k, v in {kk: {**CANON[kk], **ALIAS[kk]} for kk in CANON}.items()}
# Intensity prefixes (paper: अति-, ईषत्-). Confirmed by the authors: ईषदम्ल = a bit
# sour, अत्यम्ल = very sour, अल्प- = a bit; intensity is not retained, so all map
# to the base value. ASSUMPTION (not yet confirmed): किञ्चित्-, सु- (सुमधुर). Negations (अनुष्ण, नात्युष्ण, अनम्ल) are NOT stripped.
_PREFIXES = sorted(["अति", "अत्य", "ईषत्", "ईषद्", "ईषद", "किञ्चित्", "किञ्चिद्",
                    "किञ्चिद", "अल्प", "सु"], key=len, reverse=True)
_MATRA = {"\u0941": "उ", "\u093e": "आ", "\u093f": "इ", "\u0940": "ई",
          "\u0942": "ऊ", "\u0943": "ऋ", "\u0947": "ए", "\u094b": "ओ"}
_INFLECT = re.compile(r"(?:\u0903|\u0902|\u092e\u094d)$")  # ः ं म्
_FEM = re.compile(r"[\u093e\u0940]$")                    # final ा ी


def _strip_prefixes(s):
    """Candidate forms of s without an intensity prefix (undoing a+a sandhi)."""
    out = []
    for p in _PREFIXES:
        if s.startswith(p) and len(s) > len(p):
            rest = s[len(p):]
            out.append(rest)
            if rest[0] in _MATRA:
                out.append(_MATRA[rest[0]] + rest[1:])
            elif "\u0915" <= rest[0] <= "\u0939":
                out.append("अ" + rest)
    return out


def map_vocab(raw, kind):
    """Return the canonical Devanagari value, or None if it does not map.
    Feminine endings, the comparative -तर and intensity prefixes are removed
    during mapping, so intensity is not retained (paper, Section 3.3)."""
    s = collapse(raw).replace(" ", "")
    table = VOCAB[kind]
    cands = []
    for base in (s, _INFLECT.sub("", s)):
        cands.append(base)
        cands.append(_FEM.sub("", base))
    more = []
    for c in cands:
        for c2 in [c] + _strip_prefixes(c):
            more += [c2, re.sub(r"तर$", "", c2)]
    for c in cands + more:
        if c in table:
            return ALIAS[kind].get(c, c)
    return None


# --------------------------------------------------------------------------- #
# 3. Dosha effects and target conditions (Section 3.3)
# --------------------------------------------------------------------------- #
# Dosha names (lexicon below). A bare "दोष" is deliberately not a dosha name
# (confirmed by the authors: दोषघ्न, दोषहर, दोषजित् stay unmapped). "ानिल" is the sandhi form of a+anila (कफानिल = कफ + अनिल).
DOSHA_NAMES = {
    "Tridosha": ["त्रिदोष", "दोषत्रय", "सन्निपात", "सर्वदोष"],
    "Vata": ["वात", "मारुत", "अनिल", "ानिल", "पवन", "समीरण", "समीर", "वायु", "मरुत्", "मरुद्"],
    "Pitta": ["पित्त"],
    "Kapha": ["कफ", "श्लेष्म", "बलास"],
}
_NAME2DOSHA = {n: d for d, names in DOSHA_NAMES.items() for n in names}
DOSHA_RE = re.compile("|".join(sorted(map(re.escape, _NAME2DOSHA), key=len, reverse=True)))

# Words that may stand between the dosha name and the ending, e.g. वात-आमय-हर,
# कफ-आर्ति-जित्, वात-आदि-दोष-नुत्, पित्त-अस्र-नाशन, कफ-उदर-हर, श्लेष्म-रुजा-पह
# (sandhi vowel ा or ो optionally present).
# "अस्र" (blood) is a filler: पित्तास्रनाशन = destroys Pitta and blood (authors, review of 2026).
FILLER = r"(?:[\u093e\u094b]?(?:मय|र्ति|दि|दोष|रोग|विकार|व्याधि|गद|स्र|दर|रुज))*"
FILLER_RE = re.compile(FILLER)
# final case / gender endings that may follow an ending
_E = r"(?:\u0903|\u0902|\u092e\u094d|\u093e|\u0940|\u0947|\u093e\u0903|\u094c)?"

# DECREASE ----------------------------------------------------------------- #
# Stems that mean destruction / pacification. If one of them occurs after the
# dosha name, the effect is a DECREASE, EVEN WHEN the term ends in an agent
# ending (-krt, -kara, -karttri). CORRECTION made after the expert validation:
# "पित्तनाशकृत्", "कफार्तिध्वंसकर", "वातामयविनाशकृत्" were wrongly derived as
# increases because the agent ending was read as "increase".
#   confirmed by the authors: नाश, विनाश, ध्वंस, क्षय, शमन, प्रशमन
#   confirmed by the authors (review sheet, 2026): शान्ति, निकृन्तन, व्यपोह, णाश, शामन
# (णाश = प्रणाशन, शामन = शामनी: spelling variants found in the data)
DEC_STEMS = ["नाश", "णाश", "ध्वंस", "क्षय", "शमन", "शामन", "शान्ति", "निकृन्तन", "व्यपोह"]
DEC_STEM_RE = re.compile("|".join(DEC_STEMS))
# Ordinary decrease endings (-apaha, -ghna, -jit, -hara, -hrt, -nut ...)
DEC_END = (r"(?:\u093e?पह(?:ार(?:ि|ी|िणी|िनी))?|घ्न|हर|हृत्|नुत्|प्रणुत्|जित्"
           r"|हन्त्र|हन्त|हार(?:ि|ी|िणी|िनी)?|ह|हन्"
           r"|हित|\u093eदूषक)")        # हित "good for", ादूषक "does not vitiate": decrease (authors, 2026)
DEC_END_RE = re.compile(DEC_END + _E + "$")

# INCREASE ----------------------------------------------------------------- #
# NOTE: "ादूषक" (अ + दूषक) is a DECREASE ending, see DEC_END.
INC_END = (r"(?:कृत्|कर्त्र|कर|कारक|कार(?:ि|ी|िणी|िनी)|करी|प्रद|द|ल|ल्पद"
           r"|(?:वि)?वर्(?:ध|द्ध)(?:न|क|िनी|ि)?|(?:प्र)?कोप(?:न|ण|ि|िणी|िनी)?(?:कर|कृत्)?"
           r"|जनक|जनन|\u093eवह|वह|दूषक|\u093e?ल्पद)")
INC_END_RE = re.compile(INC_END + _E + "$")



# Terms read by hand (authors): मरुद्धर = मरुत् + हर (sandhi)
SPECIAL_TERMS = {"मरुद्धर": [("Vata", "decrease")]}


def effect_label(dosha, direction):
    return f"{dosha}{'Decrease' if direction == 'decrease' else 'Increase'}"


def derive_dosha_effects(term):
    """Return a list of (dosha, direction) for ONE dosha-karma term, or [].

    direction is 'decrease' or 'increase'. Terms that the rules cannot
    interpret return [] and are kept as raw karma terms."""
    t = collapse(split_qualifier(term)[0]).replace(" ", "")
    if not t:
        return []
    if strip_final(t) in SPECIAL_TERMS:
        return list(SPECIAL_TERMS[strip_final(t)])
    mentions = list(DOSHA_RE.finditer(t))
    if not mentions:
        return []
    before = t[:mentions[0].start()]
    # negation: नाति-पित्तल "not markedly pitta-increasing", अ-वातल, न-...
    if before.endswith("नाति") or before in ("अ", "न"):
        return []
    after = t[mentions[-1].end():]
    rest = after[FILLER_RE.match(after).end():]
    if not rest:
        # a bare dosha name as a karma term means "causes it" (authors, 2026)
        if len(mentions) == 1 and t == mentions[0].group(0) and t != "ानिल":
            return [(_NAME2DOSHA[t], "increase")]
        return []
    if DEC_STEM_RE.search(rest):
        direction = "decrease"            # destruction stem wins over -krt/-kara
    elif DEC_END_RE.match(rest):
        direction = "decrease"
    elif INC_END_RE.match(rest):
        direction = "increase"
    else:
        return []
    doshas = []
    for m in mentions:
        d = _NAME2DOSHA[m.group(0)]
        if d not in doshas:
            doshas.append(d)
    return [(d, direction) for d in doshas]


# Target conditions: from a term that ends in a removal ending, the stem is the
# condition acted on (ज्वरहर -> ज्वर).
COND_RE = re.compile(
    r"^(?P<stem>.+?)(?:\u093e?पह(?:ार(?:ि|ी|िणी|िनी))?|घ्न|हर|हृत्|नुत्|प्रणुत्|जित्"
    r"|(?:वि)?नाश(?:न|क|ि|िन|कृत्)?|ध्वंस(?:न|कर|ि)?|(?:प्र)?शमन|हार(?:ि|ी|िणी|िनी)?"
    r"|हन्त्र|हन्त|हा|निकृन्तन|व्यपोह)(?:\u0903|\u0902|\u092e\u094d|\u093e|\u0940|\u0947|\u093e\u0903|ि|िनी|िणी)?$"
)
_GENERIC = {"रोग", "व्याधि", "दोष", "विकार", "आमय", "गद"}


def _dosha_only(stem):
    s = DOSHA_RE.sub("", stem)
    s = FILLER_RE.sub("", s, count=1) if FILLER_RE.match(s).end() else s
    return s == ""


def derive_condition(term):
    """Condition named in a removal term, or None."""
    core = collapse(split_qualifier(term)[0]).replace(" ", "")
    m = COND_RE.match(core)
    if not m:
        return None
    stem = m.group("stem")
    if len(stem) < 2 or stem in _GENERIC or _dosha_only(stem):
        return None
    return stem


# Indication / contraindication sub-lists introduced by markers (paper 3.3):
#   "... ; हित -- कास, श्वास ; अहित -- ज्वर"
_MARKER = re.compile(r"(अहित|हित)\s*[-\u2013\u2014]{1,2}\s*")
# ASSUMPTION: terms such as "कासहितम्" (-hita suffix) are NOT turned into
# indications unless --hita-suffix is given; the paper only mentions markers.
_HITA_SUFFIX = re.compile(r"^(?P<stem>.+?)(?P<neg>अ)?हित(?:\u0903|\u0902|\u092e\u094d|\u093e|\u0940)?$")


def split_markers(cell):
    """Return (main_text, [(kind, text), ...]); kind is 'hita' or 'ahita'."""
    cell = nfc(cell)
    parts = _MARKER.split(cell)
    main = parts[0]
    subs = []
    for i in range(1, len(parts), 2):
        subs.append(("ahita" if parts[i] == "अहित" else "hita", parts[i + 1]))
    return main, subs


# --------------------------------------------------------------------------- #
# 4. Reading the workbooks and normalising each row (Section 3.3)
# --------------------------------------------------------------------------- #

ATTR_COLS = [("rasa", "Rasa"), ("guna", "Guna"), ("virya", "Virya"), ("vipaka", "Vipaka")]
_CONSTIT_MARK = re.compile(r"(?:घटक|द्रव्य)\s*:")


def read_workbook(path, code):
    import pandas as pd
    sheets = pd.read_excel(path, sheet_name=None, dtype=str)
    rows = []
    for si, (sname, df) in enumerate(sheets.items(), start=1):
        syn_col = next((c for c in df.columns if str(c).startswith("Synonyms")), None)
        varga_name = None
        for ri, rec in enumerate(df.to_dict("records"), start=1):
            head = rec.get("Head word")
            if is_empty(head):
                continue
            if varga_name is None and not is_empty(rec.get("Varga name")):
                varga_name = collapse(rec["Varga name"])
            rows.append({
                "nig": code, "sheet_index": si, "sheet": sname, "row": ri,
                "varga": collapse(rec["Varga name"]) if not is_empty(rec.get("Varga name")) else (varga_name or sname),
                "head_raw": collapse(head),
                "syn_raw": None if syn_col is None or is_empty(rec.get(syn_col)) else nfc(rec[syn_col]),
                "rasa": rec.get("Rasa"), "guna": rec.get("Guna"),
                "virya": rec.get("Virya"), "vipaka": rec.get("Vipaka"),
                "dosha_karma": rec.get("Dosha karma"), "other_karma": rec.get("Other karma"),
                "verse": None if is_empty(rec.get("Sloka Text")) else nfc(rec["Sloka Text"]).strip(),
                "cooking": None if is_empty(rec.get("Cooking method")) else collapse(rec["Cooking method"]),
            })
    return rows


def parse_row(r, hita_suffix=False):
    """Fill r with the normalised content of the row."""
    r["head"] = norm_name(r["head_raw"])
    # synonyms and constituents ------------------------------------------------
    syns, consts = [], []
    if r["syn_raw"]:
        s = r["syn_raw"]
        m = _CONSTIT_MARK.search(s)
        syn_part, con_part = (s[:m.start()], s[m.end():]) if m else (s, "")
        syns = [norm_name(x) for x in split_outside(syn_part.strip(" ;"))]
        consts = [norm_name(x) for x in split_outside(con_part)]
    r["synonyms"] = list(dict.fromkeys(x for x in syns if x))
    r["constituents"] = list(dict.fromkeys(x for x in consts if x))
    # attributes: (value, qualifier) with standardisation flag ----------------
    for kind, col in ATTR_COLS:
        vals = []
        if not is_empty(r[kind]):
            for term in split_outside(r[kind]):
                core, qual = split_qualifier(term)
                if not core:
                    continue
                canon = map_vocab(core, kind)
                vals.append({"raw": core, "canon": canon, "qual": qual})
        r[kind + "_vals"] = vals
    # karma ---------------------------------------------------------------------
    indic, contra = [], []
    for col in ("dosha_karma", "other_karma"):
        terms = []
        if not is_empty(r[col]):
            main, subs = split_markers(r[col])
            for kind_, text in subs:
                for it in split_outside(text):
                    c = norm_name(it)
                    if c:
                        (indic if kind_ == "hita" else contra).append(c)
            for term in split_outside(main):
                core, qual = split_qualifier(term)
                core = strip_final(core.replace(" ", ""))
                if not core:
                    continue
                effects = derive_dosha_effects(term) if col == "dosha_karma" else []
                cond = derive_condition(term)
                if hita_suffix and col == "other_karma":
                    mh = _HITA_SUFFIX.match(core)
                    if mh and not DOSHA_RE.search(mh.group("stem")):
                        (contra if mh.group("neg") else indic).append(mh.group("stem"))
                terms.append({"label": core, "qual": qual, "effects": effects, "cond": cond})
        r[col + "_terms"] = terms
    r["indications"] = list(dict.fromkeys(indic))
    r["contraindications"] = list(dict.fromkeys(contra))
    return r


# --------------------------------------------------------------------------- #
# 5. Ontology (Section 3.4) - Turtle
# --------------------------------------------------------------------------- #

CLASSES = [
    ("Nighantu", "A source text"),
    ("Varga", "A chapter of a Nighantu"),
    ("DravyaEntry", "One head-word record of one Nighantu (unit of provenance)"),
    ("Dravya", "Canonical substance (head-word) concept across texts"),
    ("Synonym", "A listed name of a substance"),
    ("PharmacologicalAttribute", "Superclass of Rasa, Guna, Virya and Vipaka"),
    ("Rasa", "Taste"), ("Guna", "Quality"), ("Virya", "Potency"),
    ("Vipaka", "Post-digestive effect"),
    ("Karma", "An action term as written in the source (dosha-karma or other)"),
    ("DoshaEffect", "Normalised effect on Vata, Pitta, Kapha or Tridosha (decrease or increase)"),
    ("Condition", "A disease or symptom named in an action or an indication"),
    ("QualifiedAssertion", "An assertion that holds only for a part or state of the substance"),
]
BASE_CLASSES = ["Nighantu", "Varga", "DravyaEntry", "Dravya", "Synonym",
                "PharmacologicalAttribute", "Karma", "DoshaEffect", "Condition",
                "QualifiedAssertion"]
ATTR_CLASSES = ["Rasa", "Guna", "Virya", "Vipaka"]

# (name, domain, range, functional, super)
OBJ_PROPS = [
    ("inNighantu", "DravyaEntry", "Nighantu", True, None),
    ("partOfNighantu", "Varga", "Nighantu", True, None),
    ("inVarga", "DravyaEntry", "Varga", True, None),
    ("describesDravya", "DravyaEntry", "Dravya", True, None),
    ("hasSynonym", "DravyaEntry", "Synonym", False, None),
    ("hasAttribute", "DravyaEntry", "PharmacologicalAttribute", False, None),
    ("hasRasa", "DravyaEntry", "Rasa", False, "hasAttribute"),
    ("hasGuna", "DravyaEntry", "Guna", False, "hasAttribute"),
    ("hasVirya", "DravyaEntry", "Virya", False, "hasAttribute"),
    ("hasVipaka", "DravyaEntry", "Vipaka", False, "hasAttribute"),
    ("hasKarma", "DravyaEntry", "Karma", False, None),
    ("hasDoshaKarma", "DravyaEntry", "Karma", False, "hasKarma"),
    ("hasOtherKarma", "DravyaEntry", "Karma", False, "hasKarma"),
    ("hasDoshaEffect", "DravyaEntry", "DoshaEffect", False, None),
    ("hasIndication", "DravyaEntry", "Condition", False, None),
    ("hasContraindication", "DravyaEntry", "Condition", False, None),
    ("hasConstituent", "DravyaEntry", "Dravya", False, None),
    ("impliesDoshaEffect", "Karma", "DoshaEffect", False, None),
    ("alleviatesCondition", "Karma", "Condition", False, None),
    ("onEntry", "QualifiedAssertion", "DravyaEntry", True, None),
    ("hasQualifiedValue", "QualifiedAssertion", None, True, None),  # attribute or karma
]
# (name, domain, range)
DATA_PROPS = [
    ("hasHeadword", "DravyaEntry", "string"),
    ("sourceVerse", "DravyaEntry", "string"),
    ("sourceWorksheet", "DravyaEntry", "string"),
    ("sourceRow", "DravyaEntry", "integer"),
    ("cookingMethod", "DravyaEntry", "string"),
    ("constituentLabel", "DravyaEntry", "string"),
    ("rawLabel", None, "string"),
    ("isStandardised", None, "boolean"),
    ("viaProperty", "QualifiedAssertion", "string"),
    ("appliesTo", "QualifiedAssertion", "string"),
    ("vargaOrdinal", "Varga", "integer"),
]


def ontology_ttl(ns):
    L = []
    a = L.append
    a(f"@prefix : <{ns}> .")
    a(f"@prefix owl: <http://www.w3.org/2002/07/owl#> .")
    a(f"@prefix rdf: <{RDF}> .")
    a(f"@prefix rdfs: <{RDFS}> .")
    a(f"@prefix xsd: <{XSD}> .")
    a("")
    a(f"<{ns}ontology> a owl:Ontology ;")
    a('    rdfs:label "AyurOntology"@en ;')
    a('    rdfs:comment "Ontology for the pharmacological content of Nighantu entries (OWL 2 DL)."@en .')
    a("")
    for name, comment in CLASSES:
        a(f":{name} a owl:Class ; rdfs:label \"{name}\"@en ; rdfs:comment \"{comment}\"@en .")
    a("")
    for c in ATTR_CLASSES:
        a(f":{c} rdfs:subClassOf :PharmacologicalAttribute .")
    a("")
    a("[] a owl:AllDisjointClasses ; owl:members ( " + " ".join(":" + c for c in BASE_CLASSES) + " ) .")
    a("[] a owl:AllDisjointClasses ; owl:members ( " + " ".join(":" + c for c in ATTR_CLASSES) + " ) .")
    a("")
    for name, dom, rng, func, sup in OBJ_PROPS:
        parts = [f":{name} a owl:ObjectProperty", f'rdfs:label "{name}"@en', f"rdfs:domain :{dom}"]
        if rng:
            parts.append(f"rdfs:range :{rng}")
        else:
            parts.append("rdfs:range [ a owl:Class ; owl:unionOf ( :PharmacologicalAttribute :Karma ) ]")
        if sup:
            parts.append(f"rdfs:subPropertyOf :{sup}")
        a(" ;\n    ".join(parts) + " .")
        if func:
            a(f":{name} a owl:FunctionalProperty .")
    a("")
    a(":hasDoshaEffect owl:propertyChainAxiom ( :hasDoshaKarma :impliesDoshaEffect ) .")
    a("")
    for name, dom, rng in DATA_PROPS:
        parts = [f":{name} a owl:DatatypeProperty", f'rdfs:label "{name}"@en']
        if dom:
            parts.append(f"rdfs:domain :{dom}")
        parts.append(f"rdfs:range xsd:{rng}")
        a(" ;\n    ".join(parts) + " .")
    a("")
    return "\n".join(L) + "\n"


# --------------------------------------------------------------------------- #
# 6. Knowledge graph (Section 3.5) - N-Triples
# --------------------------------------------------------------------------- #

def esc(v):
    return (v.replace("\\", "\\\\").replace('"', '\\"').replace("\n", "\\n")
             .replace("\r", "\\r").replace("\t", "\\t"))


class Graph:
    def __init__(self, ns):
        self.ns = ns
        self.triples = set()
        self.kind = {}     # triple -> 'type' | 'relation' | 'literal'
        self.individuals = set()

    def iri(self, kind, ident):
        return f"{self.ns}{kind}/{ident}"

    def add_iri(self, s, p, o):
        t = f"<{s}> <{p}> <{o}> ."
        self.triples.add(t)
        self.kind[t] = "type" if p == RDF + "type" else "relation"

    def add_lit(self, s, p, value, lang=None, dt=None):
        lit = f'"{esc(str(value))}"'
        if lang:
            lit += f"@{lang}"
        elif dt:
            lit += f"^^<{XSD}{dt}>"
        t = f"<{s}> <{p}> {lit} ."
        self.triples.add(t)
        self.kind[t] = "literal"

    def typed(self, s, cls):
        self.add_iri(s, RDF + "type", self.ns + cls)
        self.individuals.add(s)


def build_graph(rows, ns):
    g = Graph(ns)
    P = lambda n: ns + n
    label = RDFS + "label"

    # Nighantu and Varga individuals
    nig_iri = {c: g.iri("nighantu", c) for c in NIGHANTUS}
    for c, name in NIGHANTUS.items():
        g.typed(nig_iri[c], "Nighantu")
        g.add_lit(nig_iri[c], label, name, lang="en")
    varga_iri = {}
    for r in rows:
        key = (r["nig"], r["sheet_index"])
        if key not in varga_iri:
            v = g.iri("varga", f"{r['nig']}-{r['sheet_index']:02d}")
            varga_iri[key] = v
            g.typed(v, "Varga")
            g.add_iri(v, P("partOfNighantu"), nig_iri[r["nig"]])
            g.add_lit(v, label, r["varga"], lang=SA)
            g.add_lit(v, P("vargaOrdinal"), r["sheet_index"], dt="integer")

    # Dravya concepts: entries with the same normalised head word
    head_nigs = defaultdict(set)
    for r in rows:
        head_nigs[r["head"]].add(r["nig"])
    dravya_iri = {h: g.iri("dravya", short_hash(h)) for h in head_nigs}
    for h, v in dravya_iri.items():
        g.typed(v, "Dravya")
        g.add_lit(v, label, h, lang=SA)

    attr_nonstd = Counter()
    unmapped = []
    karma_info = {}              # iri -> dict(label, effects, cond, columns)
    cond_iri = {}
    syn_links = 0
    syn_seen = set()
    qa_count = Counter()
    const_total = const_linked = 0

    def attribute_iri(kind, v):
        if v["canon"]:
            return g.iri(kind, CANON[kind][v["canon"]]), True
        return g.iri(kind, "raw-" + short_hash(v["raw"])), False

    def declare_attribute(kind, v):
        iri, std = attribute_iri(kind, v)
        cls = kind.capitalize()
        if iri not in g.individuals:
            g.typed(iri, cls)
            g.add_lit(iri, label, v["canon"] if std else v["raw"], lang=SA)
            g.add_lit(iri, P("isStandardised"), "true" if std else "false", dt="boolean")
            if not std:
                g.add_lit(iri, P("rawLabel"), v["raw"], lang=SA)
        return iri, std

    def condition(label_dev):
        if label_dev not in cond_iri:
            c = g.iri("condition", short_hash(label_dev))
            cond_iri[label_dev] = c
            g.typed(c, "Condition")
            g.add_lit(c, label, label_dev, lang=SA)
        return cond_iri[label_dev]

    def effect_iri(d, direction):
        e = g.iri("doshaeffect", effect_label(d, direction))
        if e not in g.individuals:
            g.typed(e, "DoshaEffect")
            g.add_lit(e, label, f"{d} {direction}s", lang="en")
        return e

    def karma(term):
        key = (term["label"],
               tuple(sorted(term["effects"])),
               term["cond"] or "")
        iri = g.iri("karma", short_hash("|".join([key[0], ";".join(f"{d}:{x}" for d, x in key[1]), key[2]])))
        if iri not in g.individuals:
            g.typed(iri, "Karma")
            g.add_lit(iri, label, term["label"], lang=SA)
            for d, direction in term["effects"]:
                g.add_iri(iri, P("impliesDoshaEffect"), effect_iri(d, direction))
            if term["cond"]:
                g.add_iri(iri, P("alleviatesCondition"), condition(term["cond"]))
            karma_info[iri] = {"label": term["label"], "dosha": False}
        return iri

    for r in rows:
        eid = f"{r['nig']}-{r['sheet_index']:02d}-{r['row']:03d}"
        e = g.iri("entry", eid)
        r["entry_id"] = eid
        g.typed(e, "DravyaEntry")
        g.add_iri(e, P("inNighantu"), nig_iri[r["nig"]])
        g.add_iri(e, P("inVarga"), varga_iri[(r["nig"], r["sheet_index"])])
        g.add_iri(e, P("describesDravya"), dravya_iri[r["head"]])
        g.add_lit(e, label, r["head_raw"], lang=SA)
        g.add_lit(e, P("hasHeadword"), r["head"], lang=SA)
        g.add_lit(e, P("sourceWorksheet"), r["sheet"])
        g.add_lit(e, P("sourceRow"), r["row"], dt="integer")
        if r["verse"]:
            g.add_lit(e, P("sourceVerse"), r["verse"], lang=SA)
        if r["cooking"]:
            g.add_lit(e, P("cookingMethod"), r["cooking"], lang="en")

        # synonyms
        for s in r["synonyms"]:
            si = g.iri("synonym", short_hash(s))
            if si not in g.individuals:
                g.typed(si, "Synonym")
                g.add_lit(si, label, s, lang=SA)
            g.add_iri(e, P("hasSynonym"), si)
            syn_links += 1
            syn_seen.add(s)
        # constituents
        for c in r["constituents"]:
            const_total += 1
            g.add_lit(e, P("constituentLabel"), c, lang=SA)
            if c in dravya_iri:
                const_linked += 1
                g.add_iri(e, P("hasConstituent"), dravya_iri[c])

        # attributes
        qn = 0
        for kind, _ in ATTR_COLS:
            prop = "has" + kind.capitalize()
            for v in r[kind + "_vals"]:
                iri, std = declare_attribute(kind, v)
                if not std:
                    attr_nonstd[kind] += 1
                    unmapped.append((r["entry_id"], kind, v["raw"], v["qual"] or ""))
                if v["qual"] is None:
                    g.add_iri(e, P(prop), iri)
                else:
                    qn += 1
                    qa = g.iri("qa", f"{eid}-{qn:02d}")
                    g.typed(qa, "QualifiedAssertion")
                    g.add_iri(qa, P("onEntry"), e)
                    g.add_lit(qa, P("viaProperty"), prop)
                    g.add_iri(qa, P("hasQualifiedValue"), iri)
                    g.add_lit(qa, P("appliesTo"), v["qual"], lang=SA)
                    qa_count[kind] += 1

        # karma
        for col, prop, is_dosha in (("dosha_karma_terms", "hasDoshaKarma", True),
                                    ("other_karma_terms", "hasOtherKarma", False)):
            for term in r[col]:
                k = karma(term)
                if is_dosha:
                    karma_info[k]["dosha"] = True
                if is_dosha and not term["effects"]:
                    unmapped.append((r["entry_id"], "dosha_karma", term["label"], term["qual"] or ""))
                if term["qual"] is None:
                    g.add_iri(e, P(prop), k)
                    if is_dosha:
                        for d, direction in term["effects"]:
                            g.add_iri(e, P("hasDoshaEffect"), effect_iri(d, direction))   # materialised
                else:
                    qn += 1
                    qa = g.iri("qa", f"{eid}-{qn:02d}")
                    g.typed(qa, "QualifiedAssertion")
                    g.add_iri(qa, P("onEntry"), e)
                    g.add_lit(qa, P("viaProperty"), prop)
                    g.add_iri(qa, P("hasQualifiedValue"), k)
                    g.add_lit(qa, P("appliesTo"), term["qual"], lang=SA)
                    qa_count["karma"] += 1
        for c in r["indications"]:
            g.add_iri(e, P("hasIndication"), condition(c))
        for c in r["contraindications"]:
            g.add_iri(e, P("hasContraindication"), condition(c))

    stats = {
        "entries": len(rows),
        "entries_by_nighantu": dict(Counter(r["nig"] for r in rows)),
        "vargas": len({(r["nig"], r["sheet_index"]) for r in rows}),
        "dravya_concepts": len(dravya_iri),
        "concepts_in_1_2_3_texts": [sum(1 for v in head_nigs.values() if len(v) == n) for n in (1, 2, 3)],
        "distinct_synonyms": len(syn_seen),
        "entry_synonym_links": syn_links,
        "karma_individuals": len(karma_info),
        "karma_dosha_other": [sum(1 for k in karma_info.values() if k["dosha"]),
                              sum(1 for k in karma_info.values() if not k["dosha"])],
        "condition_individuals": len(cond_iri),
        "qualified_assertions": sum(qa_count.values()),
        "qualified_by_kind": dict(qa_count),
        "constituents_total_linked": [const_total, const_linked],
        "non_standardised_attribute_values": dict(attr_nonstd),
        "triples": len(g.triples),
        "triples_type": sum(1 for t in g.triples if g.kind[t] == "type"),
        "triples_relation": sum(1 for t in g.triples if g.kind[t] == "relation"),
        "triples_literal": sum(1 for t in g.triples if g.kind[t] == "literal"),
        "individuals": len(g.individuals),
    }
    return g, stats, unmapped


# --------------------------------------------------------------------------- #
# 7. Outputs
# --------------------------------------------------------------------------- #

def write_outputs(outdir, ns, rows, g, stats, unmapped):
    for sub in ("ontology", "kg", "data", "results"):
        os.makedirs(os.path.join(outdir, sub), exist_ok=True)
    with open(os.path.join(outdir, "ontology", "AyurOntology.ttl"), "w", encoding="utf-8") as f:
        f.write(ontology_ttl(ns))
    with open(os.path.join(outdir, "kg", "AyurKG.nt"), "w", encoding="utf-8", newline="\n") as f:
        for t in sorted(g.triples):
            f.write(t + "\n")

    def vals(r, kind, whole=True):
        return "|".join((v["canon"] or "RAW:" + v["raw"]) for v in r[kind + "_vals"]
                        if (v["qual"] is None) == whole)

    def kt(r, col, whole=True):
        return "|".join(t["label"] for t in r[col] if (t["qual"] is None) == whole)

    cols = ["entry_id", "nighantu", "worksheet", "row", "varga", "head_raw", "head_norm",
            "synonyms", "rasa", "guna", "virya", "vipaka", "qualified_attributes",
            "dosha_karma", "dosha_effects", "other_karma", "qualified_karma", "conditions",
            "indications", "contraindications", "constituents", "verse"]
    with open(os.path.join(outdir, "data", "entries_normalised.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(cols)
        for r in rows:
            effs = sorted({effect_label(d, x) for t in r["dosha_karma_terms"] if t["qual"] is None
                           for d, x in t["effects"]})
            conds = sorted({t["cond"] for c in ("dosha_karma_terms", "other_karma_terms")
                            for t in r[c] if t["cond"] and t["qual"] is None})   # whole-substance only
            qattr = "|".join(f"{k}:{v['canon'] or v['raw']}({v['qual']})" for k, _ in ATTR_COLS
                             for v in r[k + "_vals"] if v["qual"])
            w.writerow([r["entry_id"], r["nig"], r["sheet"], r["row"], r["varga"], r["head_raw"], r["head"],
                        "|".join(r["synonyms"]),
                        vals(r, "rasa"), vals(r, "guna"), vals(r, "virya"), vals(r, "vipaka"), qattr,
                        kt(r, "dosha_karma_terms"), "|".join(effs), kt(r, "other_karma_terms"),
                        kt(r, "other_karma_terms", False) + ("|" if kt(r, "dosha_karma_terms", False) else "")
                        + kt(r, "dosha_karma_terms", False),
                        "|".join(conds), "|".join(r["indications"]), "|".join(r["contraindications"]),
                        "|".join(r["constituents"]), r["verse"] or ""])
    with open(os.path.join(outdir, "results", "review_unmapped.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["entry_id", "field", "value", "qualifier"])
        w.writerows(unmapped)
    with open(os.path.join(outdir, "results", "build_stats.json"), "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)


# --------------------------------------------------------------------------- #
# 7b. Sample of derived assertions for expert verification
# --------------------------------------------------------------------------- #

SAMPLE_SEED = 42
N_CONDITION = 50          # target-condition derivations
N_STANDARD = 40           # attribute values that mapped to a controlled value
N_NONSTANDARD = 10        # attribute values that did not map (all four attributes)


def write_validation_sample(outdir, rows, seed=SAMPLE_SEED):
    """100 derived assertions, drawn at random with a fixed seed, for the
    expert verification that the paper says has not been done: the target
    conditions (50) and the normalisation of rasa, guna, virya and vipaka
    values (40 standardised and 10 non-standardised). The judgement and
    comment columns are left empty."""
    import random
    rng = random.Random(seed)
    cond, std, nonstd = [], [], []
    for r in rows:
        base = {"nighantu": r["nig"], "entry_id": r["entry_id"], "head_word": r["head_raw"],
                "verse": r["verse"] or ""}
        for col, field in (("dosha_karma_terms", "Dosha karma"), ("other_karma_terms", "Other karma")):
            for t in r[col]:
                if t["cond"] and t["qual"] is None:
                    cond.append({**base, "type": "target condition", "field": field,
                                 "raw_text": t["label"], "derived": t["cond"]})
        for kind, col in ATTR_COLS:
            for v in r[kind + "_vals"]:
                item = {**base, "type": "attribute normalisation", "field": col,
                        "raw_text": v["raw"] + (f" ({v['qual']})" if v["qual"] else ""),
                        "derived": v["canon"] or "not standardised"}
                (std if v["canon"] else nonstd).append(item)
    pick = lambda pool, n: rng.sample(pool, min(n, len(pool)))
    sample = pick(cond, N_CONDITION) + pick(std, N_STANDARD) + pick(nonstd, N_NONSTANDARD)
    sample.sort(key=lambda d: (d["type"], d["nighantu"], d["entry_id"]))
    fields = ["sample_id", "type", "nighantu", "entry_id", "head_word", "field", "raw_text",
              "derived", "verse", "judgement (correct / partly / incorrect)", "comment"]
    path = os.path.join(outdir, "data", "expert_validation_sample.csv")
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(fields)
        for i, d in enumerate(sample, start=1):
            w.writerow([i, d["type"], d["nighantu"], d["entry_id"], d["head_word"], d["field"],
                        d["raw_text"], d["derived"], d["verse"], "", ""])
    return len(sample), {"target condition": min(N_CONDITION, len(cond)),
                         "standardised": min(N_STANDARD, len(std)),
                         "non-standardised": min(N_NONSTANDARD, len(nonstd))}


# --------------------------------------------------------------------------- #
# 8. Self-test of the rules
# --------------------------------------------------------------------------- #

SELFTEST = [
    # the three direction errors found in the expert validation
    ("पित्तनाशकृत्", [("Pitta", "decrease")]),
    ("कफार्तिध्वंसकरः", [("Kapha", "decrease")]),
    ("वातामयविनाशकृत्", [("Vata", "decrease")]),
    # same pattern elsewhere in the datasets
    ("कफनाशकृत्", [("Kapha", "decrease")]),
    ("कफक्षयकर", [("Kapha", "decrease")]),
    ("दोषत्रयक्षयकर", [("Tridosha", "decrease")]),
    ("पित्तप्रशमनकर्त्री", [("Pitta", "decrease")]),
    ("पित्तशमन", [("Pitta", "decrease")]),
    # ordinary cases from the validation sheet
    ("वातल", [("Vata", "increase")]),
    ("कफहृत्", [("Kapha", "decrease")]),
    ("कफजित्", [("Kapha", "decrease")]),
    ("मारुतापह", [("Vata", "decrease")]),
    ("दोषत्रयापह", [("Tridosha", "decrease")]),
    ("वातगदापह", [("Vata", "decrease")]),
    ("वातादिदोषनुत्", [("Vata", "decrease")]),
    ("ऊर्ध्ववातजित्", [("Vata", "decrease")]),
    ("वातश्लेष्महर", [("Vata", "decrease"), ("Kapha", "decrease")]),
    ("पित्तकफापहः", [("Pitta", "decrease"), ("Kapha", "decrease")]),
    ("कफवातजित्", [("Kapha", "decrease"), ("Vata", "decrease")]),
    ("सन्निपातापहारिणी", [("Tridosha", "decrease")]),
    ("अनिलहा", [("Vata", "decrease")]),
    ("पित्तहन्त्री", [("Pitta", "decrease")]),
    ("पित्तप्रकोपण", [("Pitta", "increase")]),
    ("पित्तप्रकोपकर", [("Pitta", "increase")]),
    ("कफकृत्", [("Kapha", "increase")]),
    ("वातकर", [("Vata", "increase")]),
    ("कफवर्धन", [("Kapha", "increase")]),
    ("पित्तवर्द्धन", [("Pitta", "increase")]),
    ("पित्तप्रकोपिणी", [("Pitta", "increase")]),
    ("पित्तप्रणाशन", [("Pitta", "decrease")]),
    ("वातशामनी", [("Vata", "decrease")]),
    ("मरुद्घ्न", [("Vata", "decrease")]),
    ("कफानिलकर", [("Kapha", "increase"), ("Vata", "increase")]),
    # must NOT give an effect
    ("नातिपित्तल", []),            # "not markedly pitta-increasing"
    ("वातसाधारण", []),
    ("दोषघ्नी", []),               # bare "dosha" is not a dosha name
    ("पित्तास्रकोपन", [("Pitta", "increase")]),    # increases Pitta and blood
    ("पित्तास्रनाशन", [("Pitta", "decrease")]),
    ("वातादूषक", [("Vata", "decrease")]),         # does not vitiate Vata
    ("पित्तदूषक", [("Pitta", "increase")]),
    ("कफ", [("Kapha", "increase")]),              # bare dosha name: causes it
    ("समीरण", [("Vata", "increase")]),
    ("मरुद्धर", [("Vata", "decrease")]),
    ("श्लेष्महित", [("Kapha", "decrease")]),
    ("अनिलहितम्", [("Vata", "decrease")]),
    ("कफोदरहरा", [("Kapha", "decrease")]),
    ("श्लेष्मरुजापहम्", [("Kapha", "decrease")]),
    ("वाताल्पद", [("Vata", "increase")]),
    ("अपित्तल", []),               # "not Pitta-increasing": no effect
    ("द्वन्द्वत्रिदोषशमन", [("Tridosha", "decrease")]),
]


def selftest():
    bad = 0
    for term, want in SELFTEST:
        got = derive_dosha_effects(term)
        if sorted(got) != sorted(want):
            bad += 1
            print("FAIL", term, "->", got, "expected", want)
    print(f"{len(SELFTEST) - bad}/{len(SELFTEST)} rule tests passed")
    cond_tests = [("ज्वरहर", "ज्वर"), ("हृद्रोगनुत्", "हृद्रोग"), ("कामलाहर", "कामला"),
                  ("वातास्रहर", None), ("कफामयहर", None), ("दीपन", None)]
    for term, want in cond_tests:
        got = derive_condition(term)
        if got != want:
            bad += 1
            print("FAIL condition", term, "->", got, "expected", want)
    return bad == 0


# --------------------------------------------------------------------------- #
# 9. Main
# --------------------------------------------------------------------------- #

def main(argv=None):
    ap = argparse.ArgumentParser(description="Build the AyurOntology ontology and RDF knowledge graph.")
    ap.add_argument("--bhav", default="Bhavaprakasha_Nighantu_Final.xlsx")
    ap.add_argument("--dhan", default="Dhanvantari_Nighantu_Final.xlsx")
    ap.add_argument("--raja", default="Raja_Nighantu_Final.xlsx")
    ap.add_argument("--outdir", default="release")
    ap.add_argument("--ns", default=DEFAULT_NS, help="namespace IRI (must end with / or #)")
    ap.add_argument("--hita-suffix", action="store_true",
                    help="treat -hita / -ahita terms in Other karma as indications / contraindications")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args(argv)

    ok = selftest()
    if a.selftest:
        return 0 if ok else 1
    if not ok:
        print("Rule self-test failed; not building.", file=sys.stderr)
        return 1

    rows = []
    for code, path in (("BHAV", a.bhav), ("DHAN", a.dhan), ("RAJA", a.raja)):
        rows += read_workbook(path, code)
    rows = [parse_row(r, a.hita_suffix) for r in rows]

    g, stats, unmapped = build_graph(rows, a.ns)

    # dosha-rule coverage (paper: share of dosha-karma terms the rules interpret)
    terms = [t for r in rows for t in r["dosha_karma_terms"]]
    stats["dosha_karma_terms"] = len(terms)
    stats["dosha_karma_terms_interpreted"] = sum(1 for t in terms if t["effects"])
    stats["dosha_karma_interpreted_pct"] = round(100 * stats["dosha_karma_terms_interpreted"] / max(1, len(terms)), 1)
    stats["entries_with_effect"] = sum(1 for r in rows if any(t["effects"] and t["qual"] is None for t in r["dosha_karma_terms"]))

    write_outputs(a.outdir, a.ns, rows, g, stats, unmapped)
    stats["validation_sample"] = write_validation_sample(a.outdir, rows)[1]
    with open(os.path.join(a.outdir, "results", "build_stats.json"), "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    print(json.dumps(stats, ensure_ascii=False, indent=2))
    print(f"\nWrote {a.outdir}/ontology, kg, data, results")
    return 0


if __name__ == "__main__":
    sys.exit(main())
