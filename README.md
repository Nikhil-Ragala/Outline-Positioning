# Outline Positioning — SWYNEX Task 02

A reproducible positioning analysis for a fictional market-entry case, completed as part of the SWYNEX Business Marketing Strategy Internship.

> **Scope note:** This is a simulated project using the supplied synthetic practice data. The segment value propositions are strategic hypotheses—not validated customer findings or claims about an actual product.

## Project objective

Define and compare value propositions for two market segments using the supplied Task 02 dataset and the Task 01 segment model as the baseline.

## Executive summary

The analysis covers 24 records across three segments. It selects **Enterprise** and **Mid-market** for positioning:

- **Enterprise** is selected for its largest addressable market value.
- **Mid-market** is selected for its largest reachable market value and highest prospect-weighted conversion rate.

| Segment | Prospects | Weighted conversion | Addressable market value* | Reachable market value* |
|---|---:|---:|---:|---:|
| Enterprise | 3,465 | 6.36% | 15,671,327.00 | 881,773.25 |
| Mid-market | 2,749 | 6.73% | 14,251,718.00 | 960,936.14 |

\* Values are in unspecified source currency units. `annual_value` is assumed to represent annual value per prospect/customer; the supplied data dictionary does not explicitly define its basis.

## Proposed positioning

### Enterprise

- **Target profile (hypothesis):** Larger organisations that may have complex requirements and need to assess value across multiple teams or operations.
- **Value proposition:** A structured, scalable approach that can be evaluated against organisation-wide requirements, supported by a clear business-value case and an adoption path tailored to stakeholder needs.
- **Messaging pillars:** Scale and organisational fit; business case; adoption confidence.
- **Evidence to obtain:** Product capacity and architecture, implementation references, security/compliance documentation, service-level commitments, and quantified customer outcomes.

### Mid-market

- **Target profile (hypothesis):** Growing businesses seeking practical outcomes with manageable cost, effort, and adoption time.
- **Value proposition:** A focused, straightforward approach with transparent costs, manageable onboarding, and benefits that can be measured early.
- **Messaging pillars:** Practical outcomes; ease of adoption; value transparency.
- **Evidence to obtain:** Actual onboarding time, total cost, support coverage, product usability evidence, and customer outcome data.

## Method

The analysis calculates the following measures from the supplied records:

- **Addressable market value** = `prospects × annual_value`
- **Expected reachable prospects** = `prospects × conversion_pct / 100`
- **Reachable market value** = `expected reachable prospects × annual_value`
- **Weighted conversion rate** = `sum(expected reachable prospects) / sum(prospects) × 100`

The Task 01 segment model is used as the segment-selection baseline. The analysis preserves the supplied field names and does not silently impute missing required values.

## Validation

Three validation cases are included with expected and observed outcomes and evidence logs:

| Test | Scenario | Result |
|---|---|---|
| T01 | Normal input: supplied 24-row dataset | PASS — accepted |
| T02 | Missing required `annual_value` | PASS — rejected |
| T03 | Constraint violation: `conversion_pct = 125` | PASS — rejected |

Detailed results are in `validation/validation-results.csv`; individual evidence logs are in `validation/evidence/`.

## Repository structure

```text
input/       Original Task 02 source files and Task 01 baseline
output/      Positioning brief, workbook, and analysis CSVs
src/         Reproducible Python analysis script
validation/  Validation results, completed template, and evidence logs
README.md    Project overview and run instructions
assumptions.md
             Assumptions and limitations
```

Key deliverables:

- `output/positioning-brief.docx` — editable positioning brief
- `output/positioning-brief.md` — Markdown version of the brief
- `output/positioning-workbook.xlsx` — analysis and supporting evidence workbook
- `output/segment-metrics.csv` — segment-level metrics
- `output/record-level-analysis.csv` — record-level calculations

## Setup and execution

**Requirements:** Python 3.9 or later.

Install dependencies:

```powershell
python -m pip install pandas numpy openpyxl python-docx
```

Run from the repository root (the folder containing `input`, `output`, `src`, and `validation`):

```powershell
python src/run_analysis.py
```

The script reads the supplied inputs, checks constraints, recalculates segment metrics, regenerates the positioning brief and workbook, and writes validation evidence. It does not overwrite the supplied input files.

## Assumptions and limitations

- The case is fictional and uses the supplied practice data.
- `annual_value` is interpreted as annual value per prospect/customer; this interpretation is not explicitly defined in the data dictionary.
- Currency is not specified; monetary values are therefore shown in unspecified source currency units.
- Prospect counts are summed across records; no unique identifier is provided for deduplication.
- Competitor labels (Fictional A/B/C) are anonymous descriptors only. The data does not support competitor feature, pricing, strength, or performance comparisons.
- The dataset contains no customer interviews, buying criteria, product description, or capability list. Segment needs and value propositions are hypotheses requiring validation.
- No product-specific superiority claims should be made until supported by product evidence and customer research.

## Recommended next validation

Validate each proposition through customer interviews, product-fit checks, pricing research, and collection of credible proof points before using the positioning externally.
