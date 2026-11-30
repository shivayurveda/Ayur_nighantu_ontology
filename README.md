# AyurOntology

An OWL 2 DL ontology and an RDF knowledge graph for the pharmacological content of three Ayurvedic nighaṇṭus: the **Bhāvaprakāśa Nighaṇṭu**, the **Dhanvantari Nighaṇṭu** and the **Rāja Nighaṇṭu**. The graph is built by deterministic, rule-based code from refined spreadsheets of the three texts. Each entry keeps the verse it came from, so every statement can be traced to its source.

Repository: https://github.com/shivayurveda/Ayur_nighantu_ontology

This repository accompanies the paper *An Ontology Driven Knowledge Graph Framework for Semantic Representation of Ayurvedic Nighantus* (Panuganti, Rao and Gopi; citation and DOI to be added).

## What is in the release

| Path | Content |
|---|---|
| `build_kg.py` | Builds the ontology, the knowledge graph and the normalised entry table from the three workbooks. |
| `evaluate.py` | Runs the evaluation: nine integrity checks, twelve competency questions, the 53-query retrieval benchmark, textual grounding and cross-text analysis. |
| `ontology/AyurOntology.ttl` | The schema: 14 classes, 21 object properties, 11 datatype properties. |
| `kg/AyurKG.nt` | The knowledge graph in N-Triples (135,955 triples, 27,101 individuals). |
| `data/entries_normalised.csv` | One row per head-word entry, with normalised rasa, guṇa, vīrya, vipāka, karma, dosha effects, conditions and the source verse. |
| `data/expert_validation_sample.csv` | 100 derived assertions for expert verification: 50 target-condition derivations and 50 attribute-value mappings (40 standardised, 10 non-standardised), drawn at random with a fixed seed. The judgement columns are empty. |
| `queries/CQ1.rq` … `CQ12.rq` | SPARQL 1.1 formulations of the twelve competency questions. |
| `results/` | `results.json`, `build_stats.json`, `retrieval_queries.csv`, `review_unmapped.csv` and the figures used in the paper. |
| `source_workbooks/` | The three refined spreadsheets (Bhāvaprakāśa, Dhanvantari, Rāja), one sheet per varga. |
| `validation/expert_validation_final.xlsx` | The expert validation sample: 100 derived dosha-effect statements and their verse-versus-print comparison. |

## The resource in numbers

- 2,986 entries (973 Bhāvaprakāśa, 744 Dhanvantari, 1,269 Rāja) in 44 vargas, covering 2,219 substance concepts. Of these, 1,694 concepts are attested in one text, 309 in two and 216 in all three.
- 10,747 distinct synonyms, linked to entries 18,012 times.
- Rasa, guṇa, vīrya and vipāka values mapped to controlled vocabularies. Values that do not map are kept with their raw label and flagged as non-standardised, so nothing is discarded.
- Dosha effects (Vata, Pitta, Kapha, Tridosha; decrease or increase) are derived from karma terms. The rules interpret 94.8% of the 4,226 dosha-karma terms.
- Assertions that hold only for a part or state of the substance are kept as qualified assertions and are not merged into whole-substance statements.

## How to reproduce

Requirements: Python 3.10 or later, `pandas` and `openpyxl`. Optional: `matplotlib` (figures), `rdflib` (SPARQL check), `owlready2` and Java (HermiT classification).

```bash
pip install pandas openpyxl matplotlib rdflib owlready2

python build_kg.py --selftest        # rule tests; must print 50/50

python build_kg.py \
  --bhav "source_workbooks/Bhavaprakasha_Nighantu_Final (3).xlsx" \
  --dhan "source_workbooks/Dhanvantari_Nighantu_Final (2).xlsx" \
  --raja "source_workbooks/Raja_Nighantu_Final (3).xlsx" \
  --outdir release

python evaluate.py \
  --bhav "source_workbooks/Bhavaprakasha_Nighantu_Final (3).xlsx" \
  --dhan "source_workbooks/Dhanvantari_Nighantu_Final (2).xlsx" \
  --raja "source_workbooks/Raja_Nighantu_Final (3).xlsx" \
  --outdir release --sparql
```

Expected result: all nine integrity checks pass and all twelve competency questions return the expected answer sets. With `--sparql`, `rdflib` returns the same number of results for every query. The file names contain spaces and brackets, so keep the quotes. The Rāja workbook must be the corrected one (four verses fixed). The namespace of the generated IRIs is the repository address (`https://github.com/shivayurveda/Ayur_nighantu_ontology/`); the IRIs are identifiers and are not resolvable web resources. Pass `--ns <your namespace>` to `build_kg.py` and `evaluate.py` to use another one.

## Sources and provenance

The Sanskrit verses were obtained from the AyurPadaavali platform (https://ayurpadaavali.in/home; accessed 21 September 2026) and refined by the authors. The expert validation compared the verse text with these printed editions:

- Ojha, J., & Mishra, U. (Eds.). (2018). *Dhanvantari Nighaṇṭu* (with Hindi Guṇa-Karmātmaka commentary). Chaukhamba Surbharati Prakashan.
- Narahari Paṇḍita. (2021). *Rāja-nighaṇṭu* (I. Tripathi, Trans. & Comm., Dravyaguṇaprakāśikā Hindi commentary). Chaukhamba Krishnadas Academy.
- Bhāvamiśra. (2020). *Bhāvaprakāśa: With Vidyotinī Hindi commentary* (B. Mishra, Comm., & R. Vaishya, Notes; Part 1). Chaukhambha Sanskrit Bhawan.

## Known limitations

- The derived layers (dosha effects, conditions, qualified assertions) come from rules and are only partly validated. The validation sample is 100 statements judged by one reviewer, who is also an author, so no inter-rater agreement is available. Those statements were judged on an earlier version of the rules; the correction (a stem of destruction or pacification decides a decrease even before an agent ending such as -कृत् or -कर) has since been applied to the released graph.
- Target conditions are taken from the stem before a removal ending and are not verified. Some stems keep a sandhi form (for example अर्शो).
- The benchmark measures how well the graph preserves the normalised records. It does not measure the correctness of the records themselves.
- Verse transcription differences found in the validation sample have been corrected for the Rāja workbook only (four verses). Similar errors are likely in rows of the Bhāvaprakāśa and Dhanvantari workbooks that were not sampled.
- The dataset supports research use. It is not a source of medical advice.

## Licence

- Code (`build_kg.py`, `evaluate.py`): MIT licence, see `LICENSE`.
- Data, ontology and knowledge graph: CC BY 4.0, see `LICENSE-data`.

## Citation

Panuganti, S., Rao, D. M., & Gopi, K. (2026). An Ontology Driven Knowledge Graph Framework for Semantic Representation of Ayurvedic Nighantus. [Journal Name]. [DOI of the paper].

Dataset and code: https://doi.org/10.5281/zenodo.24679557
