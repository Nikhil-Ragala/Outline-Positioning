#!/usr/bin/env python3
"""Task 02: Outline positioning. Run from project root: python src/run_analysis.py"""
from pathlib import Path
import pandas as pd
import numpy as np
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
INPUT = ROOT / "input"
OUT = ROOT / "output"
VAL = ROOT / "validation"
OUT.mkdir(exist_ok=True)
VAL.mkdir(exist_ok=True)

REQUIRED = ["segment", "prospects", "conversion_pct", "annual_value", "competitor"]
SELECTED = ["Enterprise", "Mid-market"]
ALLOWED_SEGMENTS = {"Small business", "Mid-market", "Enterprise"}

def validate_input(data):
    errors = []
    missing_cols = [c for c in REQUIRED if c not in data.columns]
    if missing_cols:
        return [f"Missing required columns: {missing_cols}"]
    if data.empty:
        return ["Input dataset is empty."]
    missing = {c: int(n) for c, n in data[REQUIRED].isna().sum().items() if n}
    if missing:
        errors.append(f"Missing required values: {missing}")
    for col in ["prospects", "conversion_pct", "annual_value"]:
        if not pd.api.types.is_numeric_dtype(data[col]):
            errors.append(f"{col} must be numeric.")
    if pd.api.types.is_numeric_dtype(data["prospects"]) and (data["prospects"] < 0).any():
        errors.append("prospects cannot be negative.")
    if pd.api.types.is_numeric_dtype(data["annual_value"]) and (data["annual_value"] < 0).any():
        errors.append("annual_value cannot be negative.")
    if pd.api.types.is_numeric_dtype(data["conversion_pct"]):
        if ((data["conversion_pct"] < 0) | (data["conversion_pct"] > 100)).any():
            errors.append("conversion_pct must be between 0 and 100 inclusive.")
    if not data["segment"].dropna().isin(ALLOWED_SEGMENTS).all():
        errors.append(f"segment must be one of {sorted(ALLOWED_SEGMENTS)}.")
    return errors

def calculate_segment_metrics(data):
    d = data.copy()
    d["expected_reachable_prospects"] = d["prospects"] * d["conversion_pct"] / 100
    d["addressable_market_value"] = d["prospects"] * d["annual_value"]
    d["reachable_market_value"] = d["expected_reachable_prospects"] * d["annual_value"]
    g = d.groupby("segment", as_index=False).agg(
        source_records=("segment", "size"),
        total_prospects=("prospects", "sum"),
        expected_reachable_prospects=("expected_reachable_prospects", "sum"),
        addressable_market_value=("addressable_market_value", "sum"),
        reachable_market_value=("reachable_market_value", "sum")
    )
    g["weighted_conversion_pct"] = np.where(
        g["total_prospects"] > 0,
        g["expected_reachable_prospects"] / g["total_prospects"] * 100, 0
    )
    return d, g

def create_validation(raw):
    tests = []
    errors = validate_input(raw)
    tests.append(["T01", "Normal input",
                  "Accept the supplied 24-row dataset with required fields and valid constraints.",
                  f"{'Accepted' if not errors else 'Rejected'}; records={len(raw)}; errors={errors or 'none'}.",
                  "PASS" if not errors else "FAIL",
                  "validation/evidence/test-01-normal-input.txt"])
    missing = raw.copy()
    missing.loc[0, "annual_value"] = np.nan
    missing_errors = validate_input(missing)
    tests.append(["T02", "Missing input",
                  "Reject a record with missing annual_value; do not impute silently.",
                  f"{'Rejected' if missing_errors else 'Accepted'}; errors={missing_errors or 'none'}.",
                  "PASS" if missing_errors and any("Missing required values" in e for e in missing_errors) else "FAIL",
                  "validation/evidence/test-02-missing-input.txt"])
    invalid = raw.copy()
    invalid.loc[0, "conversion_pct"] = 125
    invalid_errors = validate_input(invalid)
    tests.append(["T03", "Constraint violation",
                  "Reject conversion_pct greater than 100%.",
                  f"{'Rejected' if invalid_errors else 'Accepted'}; errors={invalid_errors or 'none'}.",
                  "PASS" if any("between 0 and 100" in e for e in invalid_errors) else "FAIL",
                  "validation/evidence/test-03-constraint-violation.txt"])
    result = pd.DataFrame(tests, columns=["test_id","test_case","expected","observed","pass_fail","evidence"])
    for _, r in result.iterrows():
        content = (f"{r.test_id} — {r.test_case}\nExpected: {r.expected}\n"
                   f"Observed: {r.observed}\nResult: {r.pass_fail}\n")
        (ROOT / r.evidence).write_text(content, encoding="utf-8")
    result.to_csv(VAL / "validation-results.csv", index=False)
    template = pd.read_csv(INPUT / "validation-template.csv")
    for col in ["expected","observed","pass_fail","evidence"]:
        template[col] = result[col].values
    template.to_csv(VAL / "completed-validation-template.csv", index=False)
    return result

def write_brief(metrics, competitor_counts):
    selected = metrics[metrics["segment"].isin(SELECTED)].copy()
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(0.65); sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75); sec.right_margin = Inches(0.75)
    styles = doc.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(9.5)
    styles["Title"].font.name = "Aptos Display"
    styles["Title"].font.size = Pt(24)
    styles["Heading 1"].font.color.rgb = RGBColor(31, 78, 121)
    styles["Heading 1"].font.size = Pt(15)
    styles["Heading 2"].font.color.rgb = RGBColor(46, 116, 181)
    styles["Heading 2"].font.size = Pt(12)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("POSITIONING BRIEF")
    r.bold = True; r.font.size = Pt(25); r.font.color.rgb = RGBColor(31,78,121)
    p = doc.add_paragraph("Task 02 | Business Marketing Strategy Internship")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].italic = True
    p = doc.add_paragraph("Simulated market-entry case — synthetic practice data only")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("1. Executive summary", level=1)
    doc.add_paragraph(
        "This brief proposes distinct value propositions for the Enterprise and Mid-market segments. "
        "The selection builds on Task 01: Enterprise has the largest addressable market value, while "
        "Mid-market has the largest reachable market value and the highest prospect-weighted conversion "
        "rate. The source data contains market counts, conversion percentages, annual values and anonymous "
        "competitor labels; it does not contain product capabilities, customer interviews, buying criteria, "
        "prices or competitor feature information. Accordingly, the propositions below are positioning "
        "hypotheses for validation, not proven product claims."
    )

    doc.add_heading("2. Segment selection evidence", level=1)
    t = doc.add_table(rows=1, cols=5)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.style = "Light Shading Accent 1"
    headers = ["Segment","Prospects","Weighted conversion","Addressable value","Reachable value"]
    for i,h in enumerate(headers): t.rows[0].cells[i].text = h
    for _, row in selected.iterrows():
        cells = t.add_row().cells
        vals = [row["segment"], f'{row["total_prospects"]:,.0f}', f'{row["weighted_conversion_pct"]:.2f}%',
                f'{row["addressable_market_value"]:,.2f}', f'{row["reachable_market_value"]:,.2f}']
        for i,v in enumerate(vals): cells[i].text = str(v)
    doc.add_paragraph(
        "Values are expressed in unspecified source currency units because the data dictionary does not "
        "identify a currency. Annual value is treated as annual value per prospect/customer, consistent "
        "with the documented Task 01 assumption."
    )

    doc.add_heading("3. Value proposition — Enterprise", level=1)
    doc.add_paragraph("Target profile (hypothesis): Larger organisations with potentially complex requirements and a need to assess value across multiple teams or operations.")
    doc.add_heading("Proposed value proposition", level=2)
    doc.add_paragraph(
        "For enterprise organisations evaluating a solution for broader operational use, the proposed value "
        "is a structured, scalable approach that can be assessed against organisation-wide requirements, "
        "with a clear business-value case and an implementation path tailored to stakeholder needs."
    )
    doc.add_heading("Positioning statement", level=2)
    doc.add_paragraph(
        "For enterprise organisations seeking a solution that can support broader business requirements, "
        "the offering is positioned as a scalable and business-value-led option, supported by a clear "
        "evaluation and adoption plan."
    )
    doc.add_heading("Messaging pillars", level=2)
    for x in ["Scale and organisational fit — evaluate suitability across teams, locations or workflows.",
              "Business case — connect the proposed solution to measurable annual value and expected outcomes.",
              "Adoption confidence — explain implementation stages, governance, support and success measures."]:
        doc.add_paragraph(x, style="List Bullet")
    doc.add_paragraph("Proof required before making claims: product capacity and architecture evidence, implementation references, security/compliance documentation, service-level commitments and quantified customer outcomes.")

    doc.add_heading("4. Value proposition — Mid-market", level=1)
    doc.add_paragraph("Target profile (hypothesis): Growing businesses seeking useful business outcomes with manageable cost, effort and time to adopt.")
    doc.add_heading("Proposed value proposition", level=2)
    doc.add_paragraph(
        "For mid-market organisations that need practical business value without the complexity of an "
        "enterprise-scale programme, the proposed value is a focused, straightforward solution with "
        "transparent costs, a manageable onboarding path and benefits that can be measured early."
    )
    doc.add_heading("Positioning statement", level=2)
    doc.add_paragraph(
        "For growing mid-market organisations looking for practical improvements and a clear return on "
        "investment, the offering is positioned as an accessible, easy-to-adopt option with transparent "
        "value and a focused path to results."
    )
    doc.add_heading("Messaging pillars", level=2)
    for x in ["Practical outcomes — focus on the business problem and the result the customer needs.",
              "Ease of adoption — describe onboarding, training and time-to-value accurately.",
              "Value transparency — explain pricing structure, expected benefits and what is included."]:
        doc.add_paragraph(x, style="List Bullet")
    doc.add_paragraph("Proof required before making claims: actual onboarding time, total cost, support coverage, product usability evidence and customer outcome data.")

    doc.add_heading("5. Competitive context", level=1)
    doc.add_paragraph(
        "The dataset contains labels Fictional A, Fictional B and Fictional C, but provides no competitor "
        "product descriptions, prices, strengths or weaknesses. These labels are retained as descriptive "
        "context only. No claim that the proposed offering is cheaper, faster, better or more capable than "
        "a competitor is made. Competitive differentiation must be validated with licensed/public evidence "
        "or approved research before external use."
    )
    doc.add_heading("6. Positioning decisions and validation plan", level=1)
    for x in [
        "Prioritise Enterprise for addressable scale and Mid-market for reachable value.",
        "Use different messaging emphasis: scale/business case for Enterprise; practical outcomes/ease/value transparency for Mid-market.",
        "Treat segment needs as hypotheses until customer research confirms them.",
        "Validate each proposition through interviews, product-fit checks, pricing research and proof-point collection."
    ]: doc.add_paragraph(x, style="List Number")

    doc.add_heading("7. Assumptions and limitations", level=1)
    for x in [
        "The case is fictional and uses only the supplied practice data.",
        "annual_value is assumed to represent annual value per prospect/customer; the dictionary does not define its basis.",
        "Currency is not specified; all monetary values are reported in unspecified source currency units.",
        "Prospects are summed across rows; no unique identifier is supplied to deduplicate them.",
        "Competitor labels are anonymous and cannot support feature, price or performance comparisons.",
        "Customer needs and value propositions are strategic hypotheses, not findings from interviews.",
        "No product description or capability list was supplied; all product-specific proof points must be confirmed before external claims."
    ]: doc.add_paragraph(x, style="List Bullet")

    doc.add_heading("8. Conclusion", level=1)
    doc.add_paragraph(
        "The proposed positioning separates the two selected segments by their likely decision priorities: "
        "Enterprise is addressed through scale, organisational fit and business-case confidence; Mid-market "
        "through practical outcomes, ease of adoption and transparent value. These hypotheses provide a "
        "starting point for customer and product validation."
    )
    doc.add_paragraph("Prepared for the SWYNEX simulated Business Marketing Strategy Internship project.").runs[0].italic = True
    doc.save(OUT / "positioning-brief.docx")

    # Markdown copy for version control / easy review
    md = """# Positioning Brief — Task 02: Outline Positioning

**Context:** Fictional simulated market-entry project. Synthetic practice data only.

## Executive summary
This brief proposes distinct value propositions for Enterprise and Mid-market. Enterprise has the largest addressable market value; Mid-market has the largest reachable market value and highest prospect-weighted conversion rate. The propositions are hypotheses: the dataset does not include product capabilities, customer interviews, buying criteria, prices or competitor feature data.

## Segment selection evidence
| Segment | Prospects | Weighted conversion | Addressable value | Reachable value |
"""
    for _, row in selected.iterrows():
        md += f'| {row["segment"]} | {row["total_prospects"]:,.0f} | {row["weighted_conversion_pct"]:.2f}% | {row["addressable_market_value"]:,.2f} | {row["reachable_market_value"]:,.2f} |\n'
    md += """
Values use unspecified source currency units. `annual_value` is assumed to mean annual value per prospect/customer.

## Enterprise
**Target profile (hypothesis):** Larger organisations with potentially complex requirements and a need to assess value across multiple teams or operations.

**Value proposition:** A structured, scalable approach that can be assessed against organisation-wide requirements, with a clear business-value case and an implementation path tailored to stakeholder needs.

**Positioning statement:** For enterprise organisations seeking a solution that can support broader business requirements, the offering is positioned as a scalable and business-value-led option, supported by a clear evaluation and adoption plan.

**Messaging pillars:** Scale and organisational fit; business case; adoption confidence.

**Proof required:** Product capacity and architecture, implementation references, security/compliance documentation, service-level commitments and quantified customer outcomes.

## Mid-market
**Target profile (hypothesis):** Growing businesses seeking useful business outcomes with manageable cost, effort and time to adopt.

**Value proposition:** A focused, straightforward solution with transparent costs, a manageable onboarding path and benefits that can be measured early.

**Positioning statement:** For growing mid-market organisations looking for practical improvements and a clear return on investment, the offering is positioned as an accessible, easy-to-adopt option with transparent value and a focused path to results.

**Messaging pillars:** Practical outcomes; ease of adoption; value transparency.

**Proof required:** Actual onboarding time, total cost, support coverage, product usability evidence and customer outcome data.

## Competitive context
Competitor labels Fictional A/B/C are anonymous. No competitor feature, pricing or performance comparison is supported by the supplied data.

## Positioning decisions
1. Prioritise Enterprise for addressable scale and Mid-market for reachable value.
2. Emphasise scale/business case for Enterprise; practical outcomes/ease/value transparency for Mid-market.
3. Treat customer needs as hypotheses until research confirms them.
4. Validate through interviews, product-fit checks, pricing research and proof-point collection.

## Assumptions and limitations
- Fictional practice case only.
- `annual_value` assumed to be annual value per prospect/customer.
- Currency not specified.
- Prospects summed across rows; no unique ID exists for deduplication.
- Competitor labels do not support competitive claims.
- No product capability information or customer research was supplied.
"""
    (OUT / "positioning-brief.md").write_text(md, encoding="utf-8")

def write_workbook(metrics, competitor_counts, validation):
    wb = Workbook()
    ws = wb.active; ws.title = "Positioning Summary"
    ws.append(["Task 02 — Segment Positioning Summary"])
    ws.append(["Two selected segments based on Task 01 market sizing; monetary values use unspecified source currency units."])
    ws.append(["Segment","Prospects","Weighted conversion %","Addressable value","Reachable value","Positioning emphasis"])
    for _,r in metrics[metrics.segment.isin(SELECTED)].iterrows():
        emphasis = "Scale, organisational fit, business case" if r.segment=="Enterprise" else "Practical outcomes, ease, transparent value"
        ws.append([r.segment,int(r.total_prospects),float(r.weighted_conversion_pct),float(r.addressable_market_value),float(r.reachable_market_value),emphasis])
    ws.freeze_panes = "A4"
    ws2=wb.create_sheet("Competitor Labels")
    ws2.append(list(competitor_counts.columns))
    for row in competitor_counts.itertuples(index=False,name=None): ws2.append(list(row))
    ws3=wb.create_sheet("Assumptions")
    assumptions=[
        ["Item","Assumption / limitation"],
        ["Selected segments","Enterprise and Mid-market, selected from Task 01 results."],
        ["Annual value","Assumed annual value per prospect/customer; source dictionary does not define basis."],
        ["Currency","Not supplied; values use unspecified source currency units."],
        ["Customer needs","Segment needs and value propositions are hypotheses, not customer research findings."],
        ["Competitors","Fictional A/B/C are anonymous labels; no competitor feature/pricing claims are made."],
        ["Product capabilities","No product details supplied; proof points must be confirmed before external claims."],
        ["Data handling","No missing values are silently imputed; invalid constraints are rejected."]
    ]
    for row in assumptions: ws3.append(row)
    ws4=wb.create_sheet("Validation")
    ws4.append(list(validation.columns))
    for row in validation.itertuples(index=False,name=None): ws4.append(list(row))
    for sh in wb.worksheets:
        sh.sheet_view.showGridLines=False
        for c in sh[1]:
            c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="17365D")
        for col in sh.columns:
            letter=get_column_letter(col[0].column)
            width=min(max(max(len(str(c.value or "")) for c in col)+3,14),48)
            sh.column_dimensions[letter].width=width
        for row in sh.iter_rows():
            for c in row: c.alignment=Alignment(vertical="top",wrap_text=True)
    wb.save(OUT/"positioning-workbook.xlsx")

def main():
    raw = pd.read_csv(INPUT/"practice-data.csv")
    errors = validate_input(raw)
    if errors:
        raise SystemExit("Input validation failed: " + "; ".join(errors))
    # Confirm Task 01 baseline is present and contains selected segments.
    baseline = pd.read_csv(INPUT/"task-01-segment-model-baseline.csv")
    if not set(SELECTED).issubset(set(baseline["segment"])):
        raise SystemExit("Task 01 baseline does not contain both selected segments.")
    detail, metrics = calculate_segment_metrics(raw)
    metrics.to_csv(OUT/"segment-metrics.csv", index=False)
    detail.to_csv(OUT/"record-level-analysis.csv", index=False)
    comp = pd.crosstab(raw["segment"], raw["competitor"]).reset_index()
    comp.to_csv(OUT/"competitor-label-counts.csv", index=False)
    validation = create_validation(raw)
    write_brief(metrics, comp)
    write_workbook(metrics, comp, validation)
    print(f"Processed {len(raw)} records across {raw['segment'].nunique()} segments.")
    print("Selected positioning segments: Enterprise and Mid-market")
    print(metrics[metrics.segment.isin(SELECTED)].to_string(index=False))
    print("\\nValidation results:")
    print(validation[["test_id","pass_fail","observed"]].to_string(index=False))
    print("\\nOutputs written to output/ and validation/.")

if __name__ == "__main__":
    main()
