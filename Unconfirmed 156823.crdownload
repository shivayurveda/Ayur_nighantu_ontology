#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
evaluate.py - AyurOntology: evaluation of the released knowledge graph.

Implements the analyses of Section 3.6 of the paper that can be computed from
the release files:
    (a) structural integrity   - nine checks (Table 7)
    (b) competency questions   - twelve questions (Table 8); the SPARQL
                                 formulations are written to queries/CQ1-12.rq
    (c) retrieval benchmark    - 53 queries, two keyword baselines (Table 9, Fig. 2)
    (d) textual grounding      - surface forms of rasa, virya, dosha effect in the verse
    (e) cross-text analysis    - agreement between Nighantus, synonym ambiguity (Table 10, Fig. 3)
Reviewer validation (f) is a manual exercise and is not computed here.

    python build_kg.py   --bhav B.xlsx --dhan D.xlsx --raja R.xlsx --outdir release
    python evaluate.py   --bhav B.xlsx --dhan D.xlsx --raja R.xlsx --outdir release
    python evaluate.py   ... --sparql        # also run CQ1-12 with rdflib (if installed)

Design (as in the paper)
    * The graph side re-reads kg/AyurKG.nt from disk and answers every question
      with a small in-memory triple-pattern evaluator.
    * The expected side is computed from data/entries_normalised.csv, a different
      file written by build_kg.py before the graph is serialised, with different
      code. A question passes when the two answer sets are identical. This tests
      that the graph preserves, and the query retrieves, what the normalised
      records contain; it does not test the correctness of the records.
    * The benchmark reference is the curated data from which the graph is
      generated, so the graph reproduces it by construction.

Requirements: Python >= 3.10, pandas, openpyxl; matplotlib (figures, optional);
rdflib (only with --sparql). build_kg.py must be in the same folder.
"""
import argparse
import csv
import json
import os
import re
import sys
from collections import Counter, defaultdict
from itertools import combinations

import build_kg as B

NT_RE = re.compile(
    r'^<([^<>\s]+)> <([^<>\s]+)> (?:<([^<>\s]+)>|"((?:[^"\\]|\\.)*)"(?:@([A-Za-z-]+)|\^\^<([^<>\s]+)>)?) \.$')
RDF_TYPE = B.RDF + "type"
RDFS_LABEL = B.RDFS + "label"


def short(iri):
    return re.split(r"[/#]", iri)[-1]


def unesc(s):
    return (s.replace('\\"', '"').replace("\\n", "\n").replace("\\r", "\r")
             .replace("\\t", "\t").replace("\\\\", "\\"))


# --------------------------------------------------------------------------- #
# Graph loading and the in-memory pattern evaluator
# --------------------------------------------------------------------------- #

class KG:
    def __init__(self, path, ns):
        self.ns = ns
        self.n_lines = self.n_bad = 0
        self.types = defaultdict(set)       # subject -> {class short names}
        self.out = defaultdict(list)        # (subject, predicate short) -> [object]
        self.label = {}
        self.by_class = defaultdict(set)
        self.pred_count = Counter()
        self.entry_pred_triples = 0
        with open(path, encoding="utf-8") as f:
            for line in f:
                line = line.rstrip("\n")
                if not line:
                    continue
                self.n_lines += 1
                m = NT_RE.match(line)
                if not m:
                    self.n_bad += 1
                    continue
                s, p, oi, ol, lang, dt = m.groups()
                if p == RDF_TYPE:
                    c = short(oi)
                    self.types[s].add(c)
                    self.by_class[c].add(s)
                    continue
                pn = short(p)
                self.pred_count[pn] += 1
                if oi is not None:
                    self.out[(s, pn)].append(oi)
                else:
                    v = unesc(ol)
                    self.out[(s, pn)].append(v)
                    if p == RDFS_LABEL and (lang == B.SA or s not in self.label):
                        self.label[s] = v

    def objs(self, s, p):
        return self.out.get((s, p), [])

    def entries(self):
        return self.by_class["DravyaEntry"]

    def has(self, s, p, o_iri):
        return o_iri in self.out.get((s, p), [])

    def iri(self, kind, ident):
        return f"{self.ns}{kind}/{ident}"


# --------------------------------------------------------------------------- #
# Expected side: normalised records
# --------------------------------------------------------------------------- #

def load_records(path):
    recs = []
    with open(path, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            for k in ("synonyms", "rasa", "guna", "virya", "vipaka", "dosha_karma", "dosha_effects",
                      "other_karma", "conditions"):
                r[k + "_set"] = {x for x in r[k].split("|") if x}
            recs.append(r)
    return recs


def eid_of(iri):
    return short(iri)


# --------------------------------------------------------------------------- #
# (a) Structural integrity
# --------------------------------------------------------------------------- #

ENTRY_PROPS = ["inNighantu", "inVarga", "describesDravya", "hasSynonym", "hasRasa", "hasGuna",
               "hasVirya", "hasVipaka", "hasDoshaKarma", "hasOtherKarma", "hasDoshaEffect",
               "hasIndication", "hasContraindication", "hasConstituent"]


def structural(g):
    res = []
    E = g.entries()
    # SC1 cardinality of entries
    v = [e for e in E if not (len(g.objs(e, "inNighantu")) == 1 and len(g.objs(e, "inVarga")) == 1
                              and len(g.objs(e, "describesDravya")) == 1
                              and len(g.objs(e, "hasHeadword")) == 1)]
    res.append(("SC1", "Each entry has exactly one text, varga, substance and head word", len(E), len(v)))
    # SC2 domain and range of the entry-level properties and of the other object properties
    rng = {n: (d, r) for n, d, r, _, _ in B.OBJ_PROPS}
    attr_classes = {"Rasa", "Guna", "Virya", "Vipaka"}
    items = viol = 0
    for (s, p), objs in g.out.items():
        if p not in rng:
            continue
        d, r = rng[p]
        for o in objs:
            items += 1
            ok = d in g.types.get(s, ())
            if r is None:                      # hasQualifiedValue: attribute or karma
                ok = ok and bool(g.types.get(o, set()) & (attr_classes | {"Karma"}))
            else:
                ok = ok and (r in g.types.get(o, ()) or
                             (r == "PharmacologicalAttribute" and g.types.get(o, set()) & attr_classes))
            viol += not ok
    res.append(("SC2", "Domain and range of every object-property assertion", items, viol))
    # SC3 disjointness
    base = set(B.BASE_CLASSES) | set(B.ATTR_CLASSES)
    n_ind = len(g.types)
    viol = sum(1 for s, t in g.types.items() if len(t & base) > 1)
    res.append(("SC3", "No individual belongs to two disjoint classes", n_ind, viol))
    # SC4 / SC5 orphans
    used_dravya = {o for e in E for o in g.objs(e, "describesDravya")}
    D = g.by_class["Dravya"]
    res.append(("SC4", "Every substance concept is described by at least one entry", len(D), len(D - used_dravya)))
    used_syn = {o for e in E for o in g.objs(e, "hasSynonym")}
    S = g.by_class["Synonym"]
    res.append(("SC5", "Every synonym is attached to at least one entry", len(S), len(S - used_syn)))
    # SC6 qualified assertions
    Q = g.by_class["QualifiedAssertion"]
    bad = 0
    for q in Q:
        ok = (len(g.objs(q, "onEntry")) == 1 and len(g.objs(q, "hasQualifiedValue")) == 1
              and len(g.objs(q, "viaProperty")) == 1 and len(g.objs(q, "appliesTo")) >= 1)
        bad += not ok
    res.append(("SC6", "Every qualified assertion is complete (entry, value, property, scope)", len(Q), bad))
    # SC7 / SC8 property chain
    paths = set()
    for e in E:
        for k in g.objs(e, "hasDoshaKarma"):
            for x in g.objs(k, "impliesDoshaEffect"):
                paths.add((e, k, x))
    entailed = {(e, x) for e, _, x in paths}
    materialised = {(e, x) for e in E for x in g.objs(e, "hasDoshaEffect")}
    n_mat = sum(len(g.objs(e, "hasDoshaEffect")) for e in E)
    res.append(("SC7", "Every materialised dosha effect is entailed by the property chain", n_mat,
                len(materialised - entailed)))
    res.append(("SC8", "Every effect entailed by the chain is materialised", len(paths),
                len({(e, x) for e, _, x in paths} - materialised)))
    # SC9 file parses
    res.append(("SC9", "The N-Triples file parses without error", g.n_lines, g.n_bad))
    return res


# --------------------------------------------------------------------------- #
# (b) Competency questions
# --------------------------------------------------------------------------- #

def A(g, kind, dev):
    """IRI of a standard attribute individual from its Devanagari value."""
    return g.iri(kind, B.CANON[kind][dev])


DIPANA = {"दीपन", "दीपनी"}      # the action Dipana, with its feminine form


def kg_cq(g):
    """Answer sets from the graph (triple-pattern evaluation)."""
    E = g.entries()
    R = {}
    E_ = lambda f: {eid_of(e) for e in E if f(e)}
    hr = lambda e, kind, dev: g.has(e, "has" + kind.capitalize(), A(g, kind, dev))
    eff = lambda e, name: g.has(e, "hasDoshaEffect", g.iri("doshaeffect", name))
    karmas = lambda e: g.objs(e, "hasDoshaKarma") + g.objs(e, "hasOtherKarma")
    R[1] = E_(lambda e: hr(e, "rasa", "तिक्त"))
    R[2] = E_(lambda e: hr(e, "virya", "शीत") and hr(e, "rasa", "मधुर") and hr(e, "vipaka", "मधुर"))
    R[3] = E_(lambda e: eff(e, "PittaDecrease"))
    R[4] = E_(lambda e: eff(e, "TridoshaDecrease"))
    R[5] = E_(lambda e: any(g.label.get(k) in DIPANA for k in karmas(e)))
    syn = {s for s in g.by_class["Synonym"] if g.label.get(s) == "अमृता"}
    R[6] = {g.label[d] for e in E if set(g.objs(e, "hasSynonym")) & syn for d in g.objs(e, "describesDravya")}
    gud = {d for d in g.by_class["Dravya"] if g.label.get(d) == "गुडूची"}
    R[7] = {(g.label[s], short(n)) for e in E if set(g.objs(e, "describesDravya")) & gud
            for s in g.objs(e, "hasSynonym") for n in g.objs(e, "inNighantu")}
    by_d = defaultdict(list)
    for e in E:
        for d in g.objs(e, "describesDravya"):
            by_d[d].append(e)
    R[8] = {g.label[d] for d, es in by_d.items()
            if any(hr(a, "virya", "उष्ण") and hr(b, "virya", "शीत") and g.objs(a, "inNighantu") != g.objs(b, "inNighantu")
                   for a in es for b in es)}
    R[9] = E_(lambda e: any(g.label.get(c) == "ज्वर" for k in karmas(e) for c in g.objs(k, "alleviatesCondition")))
    dhan = g.iri("nighantu", "DHAN")
    amradi = {v for v in g.by_class["Varga"] if "आम्रादि" in g.label.get(v, "") and g.has(v, "partOfNighantu", dhan)}
    R[10] = E_(lambda e: set(g.objs(e, "inVarga")) & amradi and hr(e, "guna", "गुरु"))
    R[11] = {g.label[d] for d, es in by_d.items() if len({n for e in es for n in g.objs(e, "inNighantu")}) == 3}
    R[12] = E_(lambda e: hr(e, "rasa", "कटु") and hr(e, "virya", "उष्ण") and eff(e, "KaphaDecrease"))
    return R


def expected_cq(recs):
    """Answer sets from the normalised records (different code, different file)."""
    R = {}
    ids = lambda f: {r["entry_id"] for r in recs if f(r)}
    R[1] = ids(lambda r: "तिक्त" in r["rasa_set"])
    R[2] = ids(lambda r: "शीत" in r["virya_set"] and "मधुर" in r["rasa_set"] and "मधुर" in r["vipaka_set"])
    R[3] = ids(lambda r: "PittaDecrease" in r["dosha_effects_set"])
    R[4] = ids(lambda r: "TridoshaDecrease" in r["dosha_effects_set"])
    R[5] = ids(lambda r: bool(DIPANA & (r["other_karma_set"] | r["dosha_karma_set"])))
    R[6] = {r["head_norm"] for r in recs if "अमृता" in r["synonyms_set"]}
    R[7] = {(s, r["nighantu"]) for r in recs if r["head_norm"] == "गुडूची" for s in r["synonyms_set"]}
    per = defaultdict(lambda: defaultdict(set))
    for r in recs:
        per[r["head_norm"]][r["nighantu"]] |= r["virya_set"]
    R[8] = {h for h, t in per.items()
            if any("उष्ण" in t[a] and "शीत" in t[b] for a in t for b in t if a != b)}
    R[9] = ids(lambda r: "ज्वर" in r["conditions_set"])
    R[10] = ids(lambda r: r["nighantu"] == "DHAN" and "आम्रादि" in r["varga"] and "गुरु" in r["guna_set"])
    nig = defaultdict(set)
    for r in recs:
        nig[r["head_norm"]].add(r["nighantu"])
    R[11] = {h for h, n in nig.items() if len(n) == 3}
    R[12] = ids(lambda r: "कटु" in r["rasa_set"] and "उष्ण" in r["virya_set"] and "KaphaDecrease" in r["dosha_effects_set"])
    return R


CQ_TEXT = {
    1: "Which entries state Tikta (bitter) as a whole-substance taste?",
    2: "Which entries are Sheeta in virya, Madhura in rasa and Madhura in vipaka?",
    3: "Which entries decrease (pacify) Pitta?",
    4: "Which entries are described as tridosha-pacifying?",
    5: "Which entries carry the action Dipana (appetiser) as a whole-substance action?",
    6: "Which distinct substances bear the synonym Amrita (synonym resolution / polysemy)?",
    7: "List every synonym of Guduchi together with the Nighantu that records it.",
    8: "Which substances are Ushna in one Nighantu but Sheeta in another (cross-text conflict)?",
    9: "Which entries have an action that removes jvara (fever)?",
    10: "Which entries of the Amradi varga of the Dhanvantari Nighantu have the quality Guru?",
    11: "Which substances are recorded in all three Nighantus?",
    12: "Which entries are Katu in rasa, Ushna in virya and decrease Kapha?",
}


def sparql_queries(ns):
    I = lambda kind, ident: f"<{ns}{kind}/{ident}>"
    head = (f"PREFIX : <{ns}>\nPREFIX rdfs: <http://www.w3.org/2000/01/rdf-schema#>\n")
    q = {}
    q[1] = f"SELECT DISTINCT ?e WHERE {{ ?e :hasRasa {I('rasa','Tikta')} }}"
    q[2] = (f"SELECT DISTINCT ?e WHERE {{ ?e :hasVirya {I('virya','Sheeta')} ; :hasRasa {I('rasa','Madhura')} ; "
            f":hasVipaka {I('vipaka','Madhura')} }}")
    q[3] = f"SELECT DISTINCT ?e WHERE {{ ?e :hasDoshaEffect {I('doshaeffect','PittaDecrease')} }}"
    q[4] = f"SELECT DISTINCT ?e WHERE {{ ?e :hasDoshaEffect {I('doshaeffect','TridoshaDecrease')} }}"
    q[5] = ('SELECT DISTINCT ?e WHERE { VALUES ?l { "दीपन"@sa-Deva "दीपनी"@sa-Deva } '
            '?k rdfs:label ?l . ?e (:hasDoshaKarma|:hasOtherKarma) ?k }')
    q[6] = ('SELECT DISTINCT ?d WHERE { ?s a :Synonym ; rdfs:label "अमृता"@sa-Deva . '
            '?e :hasSynonym ?s ; :describesDravya ?d }')
    q[7] = ('SELECT DISTINCT ?name ?n WHERE { ?d a :Dravya ; rdfs:label "गुडूची"@sa-Deva . '
            '?e :describesDravya ?d ; :hasSynonym ?s ; :inNighantu ?n . ?s rdfs:label ?name }')
    q[8] = (f"SELECT DISTINCT ?d WHERE {{ ?a :describesDravya ?d ; :inNighantu ?na ; :hasVirya {I('virya','Ushna')} . "
            f"?b :describesDravya ?d ; :inNighantu ?nb ; :hasVirya {I('virya','Sheeta')} . FILTER(?na != ?nb) }}")
    q[9] = ('SELECT DISTINCT ?e WHERE { ?c rdfs:label "ज्वर"@sa-Deva . ?k :alleviatesCondition ?c . '
            '?e (:hasDoshaKarma|:hasOtherKarma) ?k }')
    q[10] = (f"SELECT DISTINCT ?e WHERE {{ ?e :inVarga ?v ; :hasGuna {I('guna','Guru')} . "
             f"?v :partOfNighantu {I('nighantu','DHAN')} ; rdfs:label ?l . FILTER(CONTAINS(STR(?l), \"आम्रादि\")) }}")
    q[11] = ("SELECT ?d WHERE { ?e :describesDravya ?d ; :inNighantu ?n } "
             "GROUP BY ?d HAVING (COUNT(DISTINCT ?n) = 3)")
    q[12] = (f"SELECT DISTINCT ?e WHERE {{ ?e :hasRasa {I('rasa','Katu')} ; :hasVirya {I('virya','Ushna')} ; "
             f":hasDoshaEffect {I('doshaeffect','KaphaDecrease')} }}")
    return {k: head + v + "\n" for k, v in q.items()}


def run_sparql(nt_path, queries):
    try:
        import rdflib
    except ImportError:
        return None
    gr = rdflib.Graph()
    gr.parse(nt_path, format="nt")
    out = {}
    for k, qtxt in queries.items():
        out[k] = len(list(gr.query(qtxt)))
    return out


# --------------------------------------------------------------------------- #
# (c) Retrieval benchmark
# --------------------------------------------------------------------------- #

RASA_FORMS = {"मधुर": ["मधुर", "स्वादु"], "अम्ल": ["अम्ल", "आम्ल"], "लवण": ["लवण"],
              "कटु": ["कटु", "कटुक"], "तिक्त": ["तिक्त"], "कषाय": ["कषाय", "तुवर"]}
# Baseline 1 searches for the query term and its classical alternative names only
# (no sandhi forms), as a user typing the term would.
VIRYA_FORMS = {"उष्ण": ["उष्ण"], "शीत": ["शीत", "शीतल", "हिम"]}
# Textual grounding also accepts common sandhi forms (paper, Section 3.6(d)):
# कटूष्ण, रसाम्ल, कट्वी, स्वाद्वी ...
GROUND_RASA = {**RASA_FORMS, "अम्ल": ["अम्ल", "आम्ल", "म्ल"], "कटु": ["कटु", "कटुक", "कटू", "कट्व"],
               "मधुर": ["मधुर", "स्वादु", "स्वाद्व"]}
GROUND_VIRYA = {"उष्ण": ["उष्ण", "ुष्ण", "ूष्ण", "ोष्ण", "ौष्ण"], "शीत": ["शीत", "शीतल", "हिम"]}
VIPAKA_FORMS = {k: RASA_FORMS[k] for k in ("मधुर", "अम्ल", "कटु")}
DOSHA_FORMS = {d: [n for n in names if n != "ानिल"] for d, names in B.DOSHA_NAMES.items()}
GUNA_FORMS = {g: [g] + [a for a, c in B.ALIAS["guna"].items() if c == g] for g in B.CANON["guna"]}


def prf(ret, ref):
    tp = len(ret & ref)
    p = tp / len(ret) if ret else 0.0
    r = tp / len(ref) if ref else 0.0
    f = 2 * p * r / (p + r) if p + r else 0.0
    return p, r, f


def benchmark(g, recs, raw):
    """raw: entry_id -> dict of raw cell texts."""
    def contains_any(text, forms):
        return any(f in text for f in forms)

    Q = []     # (type, name, reference set, verse keywords groups, cell field(s), cell keyword groups)

    def add(typ, name, ref, kws, cells):
        Q.append((typ, name, ref, kws, cells))

    ids = lambda f: {r["entry_id"] for r in recs if f(r)}
    for dev in RASA_FORMS:
        add("Rasa", f"rasa={dev}", ids(lambda r, d=dev: d in r["rasa_set"]), [RASA_FORMS[dev]], [("rasa",)])
    for dev in VIRYA_FORMS:
        add("Virya", f"virya={dev}", ids(lambda r, d=dev: d in r["virya_set"]), [VIRYA_FORMS[dev]], [("virya",)])
    for dev in VIPAKA_FORMS:
        add("Vipaka", f"vipaka={dev}", ids(lambda r, d=dev: d in r["vipaka_set"]), [VIPAKA_FORMS[dev]], [("vipaka",)])
    # dosha-effect pairs with at least five entries
    cnt = Counter(e for r in recs for e in r["dosha_effects_set"])
    pairs = [e for e, n in cnt.most_common() if n >= 5][:8]
    for e in sorted(pairs):
        dosha = re.sub(r"(Decrease|Increase)$", "", e)
        add("Dosha effect", f"effect={e}", ids(lambda r, e=e: e in r["dosha_effects_set"]),
            [DOSHA_FORMS[dosha]], [("dosha_karma",)])
    # eight most frequent gunas
    gc = Counter(x for r in recs for x in r["guna_set"] if not x.startswith("RAW:"))
    for dev, _ in gc.most_common(8):
        add("Guna", f"guna={dev}", ids(lambda r, d=dev: d in r["guna_set"]), [GUNA_FORMS[dev]], [("guna",)])
    # six most frequent rasa-virya conjunctions
    cc = Counter((a, b) for r in recs for a in r["rasa_set"] for b in r["virya_set"]
                 if a in RASA_FORMS and b in VIRYA_FORMS)
    for (a, b), _ in cc.most_common(6):
        add("Rasa + Virya", f"{a}+{b}", ids(lambda r, a=a, b=b: a in r["rasa_set"] and b in r["virya_set"]),
            [RASA_FORMS[a], VIRYA_FORMS[b]], [("rasa",), ("virya",)])
    # ten most frequent action terms (other karma)
    kc = Counter(k for r in recs for k in r["other_karma_set"])
    for k, _ in kc.most_common(10):
        add("Karma", f"karma={k}", ids(lambda r, k=k: k in r["other_karma_set"]), [[k]], [("other_karma",)])
    # ten frequent target conditions
    cdc = Counter(c for r in recs for c in r["conditions_set"])
    for c, _ in cdc.most_common(10):
        add("Condition", f"condition={c}", ids(lambda r, c=c: c in r["conditions_set"]), [[c]],
            [("other_karma", "dosha_karma")])

    rows = []
    verse = {r["entry_id"]: r["verse"] for r in recs}
    for typ, name, ref, kws, cells in Q:
        v = {e for e, t in verse.items() if t and all(contains_any(t, grp) for grp in kws)}
        c = set()
        for e, rw in raw.items():
            ok = True
            for grp, fields in zip(kws, cells):
                text = " ".join(rw.get(f) or "" for f in fields)
                ok = ok and contains_any(text, grp)
            if ok:
                c.add(e)
        rows.append({"type": typ, "query": name, "reference": len(ref),
                     "verse_P": prf(v, ref)[0], "verse_R": prf(v, ref)[1], "verse_F1": prf(v, ref)[2],
                     "cell_P": prf(c, ref)[0], "cell_R": prf(c, ref)[1], "cell_F1": prf(c, ref)[2]})
    # graph on the rasa, virya, vipaka and dosha-effect queries
    E = g.entries()
    graph_ok = 0
    graph_n = 0
    for typ, name, ref, _, _ in Q:
        got = None
        if typ == "Rasa":
            dev = name.split("=")[1]; got = {eid_of(e) for e in E if g.has(e, "hasRasa", A(g, "rasa", dev))}
        elif typ == "Virya":
            dev = name.split("=")[1]; got = {eid_of(e) for e in E if g.has(e, "hasVirya", A(g, "virya", dev))}
        elif typ == "Vipaka":
            dev = name.split("=")[1]; got = {eid_of(e) for e in E if g.has(e, "hasVipaka", A(g, "vipaka", dev))}
        elif typ == "Dosha effect":
            nm = name.split("=")[1]
            got = {eid_of(e) for e in E if g.has(e, "hasDoshaEffect", g.iri("doshaeffect", nm))}
        if got is not None:
            graph_n += 1
            graph_ok += got == ref
    order = ["Rasa", "Virya", "Vipaka", "Dosha effect", "Guna", "Rasa + Virya", "Karma", "Condition"]
    summary = []
    for t in order + ["All queries"]:
        sub = [r for r in rows if t == "All queries" or r["type"] == t]
        m = lambda k: sum(r[k] for r in sub) / len(sub)
        summary.append({"type": t, "queries": len(sub), **{k: round(m(k), 2) for k in
                        ("verse_P", "verse_R", "verse_F1", "cell_P", "cell_R", "cell_F1")}})
    return rows, summary, graph_ok, graph_n


# --------------------------------------------------------------------------- #
# (d) Textual grounding
# --------------------------------------------------------------------------- #

def grounding(recs):
    out = {}
    tot = Counter(); hit = Counter()
    for r in recs:
        v = r["verse"]
        if not v:
            continue
        for dev in r["rasa_set"]:
            if dev in GROUND_RASA:
                tot["rasa"] += 1; hit["rasa"] += any(f in v for f in GROUND_RASA[dev])
        for dev in r["virya_set"]:
            if dev in GROUND_VIRYA:
                tot["virya"] += 1; hit["virya"] += any(f in v for f in GROUND_VIRYA[dev])
        for e in r["dosha_effects_set"]:
            dosha = re.sub(r"(Decrease|Increase)$", "", e)
            tot["dosha"] += 1; hit["dosha"] += any(f in v for f in DOSHA_FORMS[dosha])
    for k in ("rasa", "virya", "dosha"):
        out[k] = {"assertions": tot[k], "with_surface_form": hit[k], "pct": round(100 * hit[k] / max(1, tot[k]), 1)}
    return out


# --------------------------------------------------------------------------- #
# (e) Cross-text analysis
# --------------------------------------------------------------------------- #

def cross_text(recs):
    per = defaultdict(lambda: defaultdict(lambda: defaultdict(set)))   # head -> text -> attr -> values
    for r in recs:
        for a in ("rasa", "virya", "vipaka"):
            per[r["head_norm"]][r["nighantu"]][a] |= {x for x in r[a + "_set"] if not x.startswith("RAW:")}
    table = {}
    for a in ("rasa", "virya", "vipaka"):
        same = part = none = 0
        for h, t in per.items():
            if len(t) < 2:
                continue
            for x, y in combinations(sorted(t), 2):
                sx, sy = t[x][a], t[y][a]
                if not sx or not sy:
                    continue
                if sx == sy:
                    same += 1
                elif sx & sy:
                    part += 1
                else:
                    none += 1
        n = same + part + none
        table[a] = {"pairs": n, "identical": same, "partial": part, "none": none,
                    "identical_pct": round(100 * same / max(1, n), 1), "partial_pct": round(100 * part / max(1, n), 1),
                    "none_pct": round(100 * none / max(1, n), 1)}
    nt = Counter(len(t) for t in per.values())
    syn_heads = defaultdict(set)
    for r in recs:
        for s in r["synonyms_set"]:
            syn_heads[s].add(r["head_norm"])
    amb = {s: h for s, h in syn_heads.items() if len(h) >= 2}
    top = sorted(amb.items(), key=lambda x: (-len(x[1]), x[0]))[:5]
    return {"concepts_by_n_texts": [nt[1], nt[2], nt[3]], "attribute_agreement": table,
            "distinct_synonyms": len(syn_heads), "ambiguous_synonyms": len(amb),
            "ambiguous_pct": round(100 * len(amb) / max(1, len(syn_heads)), 1),
            "max_heads_per_synonym": max((len(h) for h in amb.values()), default=0),
            "most_ambiguous": [[s, len(h)] for s, h in top]}


# --------------------------------------------------------------------------- #
# Figures (same layout as in the paper)
# --------------------------------------------------------------------------- #

def figures(outdir, summary, cross):
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except ImportError:
        print("matplotlib not installed: figures skipped")
        return
    os.makedirs(os.path.join(outdir, "results", "figures"), exist_ok=True)
    labels = ["Rasa", "Virya", "Vipaka", "Dosha\neffect", "Guna", "Rasa+Virya", "Karma", "Condition", "All (53)"]
    col = {"verse": "#C97B63", "cell": "#E0B65A", "graph": "#4A8F8A"}
    fig, axes = plt.subplots(1, 3, figsize=(12.5, 4.2), sharey=True)
    for ax, (key, title) in zip(axes, [("P", "Precision"), ("R", "Recall"), ("F1", "F1")]):
        x = range(len(summary))
        w = 0.27
        ax.bar([i - w for i in x], [s["verse_" + key] for s in summary], w, color=col["verse"],
               label="Keyword search on verse text")
        ax.bar([i for i in x], [s["cell_" + key] for s in summary], w, color=col["cell"],
               label="Keyword search on curated cell text")
        ax.bar([i + w for i in x], [1.0] * len(summary), w, color=col["graph"], label="Knowledge graph (reference-equal)")
        ax.set_xticks(list(x)); ax.set_xticklabels(labels, rotation=60, ha="right", fontsize=8)
        ax.set_title(title); ax.grid(axis="y", alpha=0.3); ax.set_ylim(0, 1.05)
    axes[0].set_ylabel("Macro-average over queries")
    h, l = axes[0].get_legend_handles_labels()
    fig.legend(h, l, loc="lower center", ncol=3, frameon=False, fontsize=9)
    fig.tight_layout(rect=(0, 0.08, 1, 1))
    fig.savefig(os.path.join(outdir, "results", "figures", "fig2_retrieval.png"), dpi=200)
    plt.close(fig)
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10.5, 3.8))
    v = cross["concepts_by_n_texts"]
    bars = a1.bar(["1 text", "2 texts", "3 texts"], v, color=["#9DB6D6", "#6A93C0", "#33628E"])
    for b_, n in zip(bars, v):
        a1.text(b_.get_x() + b_.get_width() / 2, n + 15, f"{n:,}", ha="center", fontsize=8)
    a1.set_ylabel("Number of Dravya concepts"); a1.set_title("(a) Texts attesting each substance")
    names = ["rasa", "virya", "vipaka"]; T = cross["attribute_agreement"]
    bottoms = [0, 0, 0]
    for key, lab, c in (("identical_pct", "identical value sets", "#4A8F8A"),
                        ("partial_pct", "partial overlap", "#E0B65A"), ("none_pct", "no shared value", "#C97B63")):
        vals = [T[n][key] for n in names]
        a2.bar(range(3), vals, bottom=bottoms, color=c, label=lab)
        bottoms = [b_ + x for b_, x in zip(bottoms, vals)]
    a2.set_xticks(range(3)); a2.set_xticklabels([f"{n.capitalize()}\n(n={T[n]['pairs']} pairs)" for n in names])
    a2.set_ylim(0, 100); a2.set_ylabel("% of text pairs"); a2.set_title("(b) Agreement between Nighantus")
    a2.legend(loc="lower right", fontsize=8)
    fig.tight_layout()
    fig.savefig(os.path.join(outdir, "results", "figures", "fig3_cross_text.png"), dpi=200)
    plt.close(fig)


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #

def main(argv=None):
    ap = argparse.ArgumentParser(description="Evaluate the AyurOntology release.")
    ap.add_argument("--bhav", default="Bhavaprakasha_Nighantu_Final.xlsx")
    ap.add_argument("--dhan", default="Dhanvantari_Nighantu_Final.xlsx")
    ap.add_argument("--raja", default="Raja_Nighantu_Final.xlsx")
    ap.add_argument("--outdir", default="release")
    ap.add_argument("--ns", default=B.DEFAULT_NS)
    ap.add_argument("--sparql", action="store_true", help="also run CQ1-12 with rdflib")
    a = ap.parse_args(argv)

    nt = os.path.join(a.outdir, "kg", "AyurKG.nt")
    g = KG(nt, a.ns)
    recs = load_records(os.path.join(a.outdir, "data", "entries_normalised.csv"))
    raw = {}
    for code, path in (("BHAV", a.bhav), ("DHAN", a.dhan), ("RAJA", a.raja)):
        for r in B.read_workbook(path, code):
            raw[f"{r['nig']}-{r['sheet_index']:02d}-{r['row']:03d}"] = {
                "rasa": r["rasa"], "guna": r["guna"], "virya": r["virya"], "vipaka": r["vipaka"],
                "dosha_karma": r["dosha_karma"], "other_karma": r["other_karma"]}
    raw = {k: {f: (v if isinstance(v, str) else "") for f, v in d.items()} for k, d in raw.items()}

    results = {}
    # (a)
    sc = structural(g)
    results["structural"] = [{"id": i, "check": t, "items": n, "violations": v, "passed": v == 0} for i, t, n, v in sc]
    # (b)
    qs = sparql_queries(a.ns)
    os.makedirs(os.path.join(a.outdir, "queries"), exist_ok=True)
    for k, t in qs.items():
        with open(os.path.join(a.outdir, "queries", f"CQ{k}.rq"), "w", encoding="utf-8") as f:
            f.write(f"# CQ{k}: {CQ_TEXT[k]}\n" + t)
    G, X = kg_cq(g), expected_cq(recs)
    sp = run_sparql(nt, qs) if a.sparql else None
    if a.sparql and sp is None:
        print("rdflib is not installed: SPARQL run skipped")
    cq = []
    for k in range(1, 13):
        cq.append({"id": f"CQ{k}", "question": CQ_TEXT[k], "expected": len(X[k]), "returned": len(G[k]),
                   "identical": G[k] == X[k], "rdflib_returned": None if sp is None else sp[k]})
    results["competency_questions"] = cq
    # (c)
    rows, summary, gok, gn = benchmark(g, recs, raw)
    results["retrieval_summary"] = summary
    results["graph_equals_reference"] = {"queries_run_on_graph": gn, "identical": gok}
    # (d), (e)
    results["grounding"] = grounding(recs)
    results["cross_text"] = cross_text(recs)
    # extras quoted in the text
    amr = [r for r in recs if "अमृता" in r["synonyms_set"]]
    results["cq6_heads"] = sorted({r["head_norm"] for r in amr})

    rd = os.path.join(a.outdir, "results")
    os.makedirs(rd, exist_ok=True)
    with open(os.path.join(rd, "results.json"), "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=2)
    with open(os.path.join(rd, "retrieval_queries.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        for r in rows:
            w.writerow({k: (round(v, 4) if isinstance(v, float) else v) for k, v in r.items()})
    figures(a.outdir, summary, results["cross_text"])

    print("Structural integrity")
    for r in results["structural"]:
        print(f"  {r['id']} {'PASS' if r['passed'] else 'FAIL'}  items={r['items']:>7}  violations={r['violations']}  {r['check']}")
    print("Competency questions")
    for r in cq:
        print(f"  {r['id']:5} expected={r['expected']:>5} returned={r['returned']:>5} identical={r['identical']}"
              + ("" if r["rdflib_returned"] is None else f" rdflib={r['rdflib_returned']}"))
    print("Retrieval benchmark (macro)")
    for s in summary:
        print("  ", s)
    print("Graph equals reference on", gok, "of", gn, "queries")
    print("Grounding", results["grounding"])
    print("Cross-text", json.dumps(results["cross_text"], ensure_ascii=False))
    ok = all(r["passed"] for r in results["structural"]) and all(r["identical"] for r in cq)
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
