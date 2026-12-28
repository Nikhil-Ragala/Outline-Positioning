# SWYNEX Internship — Task 02: Outline Positioning

## Objective
Define a value proposition and positioning direction for two market segments using the supplied fictional practice data and the preceding Task 01 segment model.

## Selected segments
- **Enterprise:** selected because it has the largest addressable market value in the Task 01 baseline.
- **Mid-market:** selected because it has the largest reachable market value and the highest prospect-weighted conversion rate in the Task 01 baseline.

The value propositions are strategic hypotheses. The supplied files do not provide customer interviews, product capabilities, buying criteria, prices or competitor feature data.

## Project structure
- `input/`: supplied Task 02 PDFs and CSV files, plus the Task 01 segment-model baseline.
- `output/positioning-brief.docx`: main editable Positioning Brief.
- `output/positioning-brief.md`: Markdown version of the brief.
- `output/positioning-workbook.xlsx`: segment evidence, competitor label counts, assumptions and validation.
- `output/segment-metrics.csv`: segment-level metrics recalculated from practice data.
- `output/record-level-analysis.csv`: row-level calculations.
- `output/competitor-label-counts.csv`: descriptive counts of anonymous competitor labels.
- `src/run_analysis.py`: reproducible analysis, validation and document generation.
- `validation/validation-results.csv`: completed validation cases.
- `validation/completed-validation-template.csv`: supplied validation template populated.
- `validation/evidence/`: individual evidence logs.

## Requirements
Python 3.9+ recommended. Install:
```powershell
python -m pip install pandas numpy openpyxl python-docx
```

## Run
Open PowerShell in the project root (the folder containing `input`, `output`, `src`, and `validation`) and run:
```powershell
python src/run_analysis.py
```
The script reads the original input files, checks constraints, calculates segment metrics, regenerates the positioning brief and workbook, and writes validation evidence. It does not overwrite the supplied input files.

## Method and assumptions
- The Task 01 segment model is used as the baseline for selecting the two segments.
- Enterprise is prioritised for addressable scale; Mid-market for reachable value and weighted conversion.
- `annual_value` is assumed to represent annual value per prospect/customer. The data dictionary does not explicitly define this.
- No currency is specified; monetary values are reported in unspecified source currency units.
- Competitor labels Fictional A/B/C are treated as anonymous descriptors only.
- Segment needs and positioning directions are hypotheses, not validated customer research findings.
- No product feature or capability information was supplied; do not make unverified product claims.
- Required missing values are rejected, not imputed. Prospects and annual value must be non-negative; conversion percentage must be between 0 and 100 inclusive.

## Validation
- T01 Normal input: supplied 24-row dataset is accepted.
- T02 Missing input: missing annual_value is rejected.
- T03 Constraint violation: conversion_pct=125 is rejected.

## Reproducibility
The source data and Task 01 baseline are preserved in `input/`. Install dependencies and run the command above to regenerate the outputs.
