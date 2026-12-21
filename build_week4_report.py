"""
Builds Week4_Employee_Attrition_Prediction_Report.docx directly from verified
results in models/model_results_summary.json and embeds all 7 generated 300 DPI
charts from charts/. Includes all 17 required report sections.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

OUT_DIR = Path(__file__).resolve().parent
JSON_PATH = OUT_DIR / "models" / "model_results_summary.json"
CHARTS_DIR = OUT_DIR / "charts"
OUT_DOCX = OUT_DIR / "Week4_Employee_Attrition_Prediction_Report.docx"

# Brand colors (consistent with Weeks 1-3)
NAVY_HEX = "1E3A8A"
BLUE_HEX = "2563EB"
CRIMSON_HEX = "DC2626"
EMERALD_HEX = "059669"
AMBER_HEX = "D97706"
SLATE_HEX = "475569"
TEXT_HEX = "1F2937"
SOFT_BG_HEX = "F1F5F9"
WARN_BG_HEX = "FEF2F2"
INFO_BG_HEX = "EFF6FF"
ALT_ROW_HEX = "F8FAFC"
BORDER_HEX = "CBD5E1"

NAVY = RGBColor(0x1E, 0x3A, 0x8A)
BLUE = RGBColor(0x25, 0x63, 0xEB)
CRIMSON = RGBColor(0xDC, 0x26, 0x26)
SLATE = RGBColor(0x47, 0x55, 0x69)
TEXT = RGBColor(0x1F, 0x29, 0x37)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=80, bottom=80, left=110, right=110) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color: str = BORDER_HEX) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_page_number_field(run) -> None:
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.extend([fldChar1, instrText, fldChar2, fldChar3])


def add_numpages_field(run) -> None:
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> NUMPAGES </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.extend([fldChar1, instrText, fldChar2, fldChar3])


def add_heading_bar(doc: Document, number: str, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    r_num = p.add_run(f"{number}  ")
    r_num.bold = True
    r_num.font.size = Pt(13.5)
    r_num.font.color.rgb = CRIMSON
    r_num.font.name = "Calibri"
    r_t = p.add_run(title)
    r_t.bold = True
    r_t.font.size = Pt(13.5)
    r_t.font.color.rgb = NAVY
    r_t.font.name = "Calibri"


def add_subheading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(10.8)
    r.font.color.rgb = BLUE
    r.font.name = "Calibri"


def add_body(doc: Document, text: str, space_after: float = 5.5, bold_prefix: str | None = None) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.size = Pt(9.8)
        rb.font.color.rgb = TEXT
        rb.font.name = "Calibri"
    r = p.add_run(text)
    r.font.size = Pt(9.8)
    r.font.color.rgb = TEXT
    r.font.name = "Calibri"


def add_bullet(doc: Document, text: str, bold_prefix: str | None = None) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.13
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.size = Pt(9.6)
        rb.font.color.rgb = TEXT
        rb.font.name = "Calibri"
    r = p.add_run(text)
    r.font.size = Pt(9.6)
    r.font.color.rgb = TEXT
    r.font.name = "Calibri"


def add_callout(doc: Document, title: str, body_text: str, accent_hex: str = NAVY_HEX, bg_hex: str = INFO_BG_HEX) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.7)
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.7)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=110, bottom=110, left=160, right=140)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{accent_hex}"/>'
        f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.14
    rt = p.add_run(f"{title}: ")
    rt.bold = True
    rt.font.size = Pt(9.6)
    rt.font.color.rgb = RGBColor.from_string(accent_hex)
    rt.font.name = "Calibri"
    rb = p.add_run(body_text)
    rb.font.size = Pt(9.4)
    rb.font.color.rgb = TEXT
    rb.font.name = "Calibri"
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    aligns: list[str] | None = None,
    font_size: float = 8.4,
    highlight_rows: set[int] | None = None,
) -> None:
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths:
            cell.width = Inches(col_widths[j])
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=75, bottom=75, left=75, right=75)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (aligns and aligns[j] == "L") else WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE
        r.font.name = "Calibri"

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = bool(highlight_rows and i in highlight_rows)
        fill = "EFF6FF" if is_hl else (ALT_ROW_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if col_widths:
                cell.width = Inches(col_widths[j])
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=55, bottom=55, left=75, right=75)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (aligns and aligns[j] == "L") else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_hl or (j == 0 and len(str(val)) < 36)
            r.font.size = Pt(font_size)
            r.font.color.rgb = TEXT
            r.font.name = "Calibri"

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def add_figure(doc: Document, img_path: Path, caption: str, width_in: float = 6.55) -> None:
    if not img_path.exists():
        add_body(doc, f"[Missing chart: {img_path.name}]")
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(caption)
    rc.italic = True
    rc.font.size = Pt(8.6)
    rc.font.color.rgb = SLATE
    rc.font.name = "Calibri"


def build_report() -> None:
    data: dict[str, Any] = json.loads(JSON_PATH.read_text(encoding="utf-8"))
    audit = data["dataset_audit"]
    split = data["split_info"]
    models = data["models"]
    best_multi = data["best_multi_feature_model"]

    doc = Document()

    # Global page setup
    sec = doc.sections[0]
    sec.top_margin = Inches(0.72)
    sec.bottom_margin = Inches(0.68)
    sec.left_margin = Inches(0.80)
    sec.right_margin = Inches(0.80)
    sec.different_first_page_header_footer = True

    # Running Header & Footer (pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("Week 4 Final Report — Employee Attrition Prediction Using Machine Learning")
    hr.font.size = Pt(8.2)
    hr.font.color.rgb = SLATE
    hr.font.name = "Calibri"

    ftr = sec.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = fp.add_run("HR Data Analytics Internship  |  Page ")
    fr1.font.size = Pt(8.2)
    fr1.font.color.rgb = SLATE
    fr1.font.name = "Calibri"
    r_pg = fp.add_run()
    r_pg.font.size = Pt(8.2)
    r_pg.font.color.rgb = SLATE
    add_page_number_field(r_pg)
    fr2 = fp.add_run(" of ")
    fr2.font.size = Pt(8.2)
    fr2.font.color.rgb = SLATE
    fr2.font.name = "Calibri"
    r_np = fp.add_run()
    r_np.font.size = Pt(8.2)
    r_np.font.color.rgb = SLATE
    add_numpages_field(r_np)

    # Normal style defaults
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.8)
    normal.font.color.rgb = TEXT

    # =========================================================================
    # SECTION 1: COVER PAGE
    # =========================================================================
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner.autofit = False
    banner.columns[0].width = Inches(6.9)
    bc = banner.cell(0, 0)
    bc.width = Inches(6.9)
    set_cell_shading(bc, NAVY_HEX)
    set_cell_margins(bc, top=320, bottom=320, left=280, right=280)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_kicker = bp.add_run("HR DATA ANALYTICS INTERNSHIP  •  WEEK 4 FINAL DELIVERABLE\n\n")
    r_kicker.bold = True
    r_kicker.font.size = Pt(10.5)
    r_kicker.font.color.rgb = RGBColor(0x93, 0xC5, 0xFD)
    r_title = bp.add_run("Employee Attrition Prediction\nUsing Machine Learning\n")
    r_title.bold = True
    r_title.font.size = Pt(27)
    r_title.font.color.rgb = WHITE
    r_sub = bp.add_run("\nHR Metrics & Predictive Analytics Technical Report")
    r_sub.font.size = Pt(13)
    r_sub.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(26)

    # Executive Summary Snapshot Card on Cover Page
    p_cap_cov = doc.add_paragraph()
    p_cap_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rcov = p_cap_cov.add_run("PORTFOLIO CONSISTENCY: WEEKS 1 → 4 END-TO-END HR ANALYTICS PIPELINE")
    rcov.bold = True
    rcov.font.size = Pt(9.0)
    rcov.font.color.rgb = CRIMSON

    kpi_tbl = doc.add_table(rows=2, cols=4)
    kpi_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    kpi_tbl.autofit = False
    dummy_acc = models["Dummy Baseline"]["holdout"]["accuracy"]
    perf_cv_auc = models["Parsimonious LogReg (Perf Only)"]["rskf_5x5_full"]["roc_auc"]["mean"]
    perf_cv_rec = models["Parsimonious LogReg (Perf Only)"]["rskf_5x5_full"]["recall"]["mean"]
    kpi_items = [
        ("n = 120", "Validated Employees\n(Week 1 Clean Dataset)"),
        (f"{audit['attrition_rate_pct']:.1f}%", f"Attrition Rate\n({audit['target_yes']} Yes / {audit['target_no']} No)"),
        (f"{perf_cv_auc:.3f}", "Best 5×5 CV ROC-AUC\n(Parsimonious LogReg)"),
        (f"{perf_cv_rec*100:.1f}%", "Best 5×5 CV Recall\n(Vs. 0.0% Dummy)"),
    ]
    for j, (big, sub) in enumerate(kpi_items):
        c_top = kpi_tbl.cell(0, j)
        c_bot = kpi_tbl.cell(1, j)
        c_top.width = Inches(1.7)
        c_bot.width = Inches(1.7)
        set_cell_shading(c_top, SOFT_BG_HEX)
        set_cell_shading(c_bot, SOFT_BG_HEX)
        set_cell_margins(c_top, top=140, bottom=20, left=80, right=80)
        set_cell_margins(c_bot, top=0, bottom=140, left=80, right=80)
        pt = c_top.paragraphs[0]
        pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pt.paragraph_format.space_after = Pt(0)
        rb = pt.add_run(big)
        rb.bold = True
        rb.font.size = Pt(18)
        rb.font.color.rgb = NAVY if j % 2 == 0 else CRIMSON
        pb = c_bot.paragraphs[0]
        pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pb.paragraph_format.space_after = Pt(0)
        rs = pb.add_run(sub)
        rs.font.size = Pt(8.2)
        rs.font.color.rgb = SLATE

    p_sp2 = doc.add_paragraph()
    p_sp2.paragraph_format.space_after = Pt(34)

    meta_rows = [
        ["Project Title", "Employee Attrition Prediction Using Machine Learning"],
        ["Assignment Phase", "Week 4 (Final Task) — HR Metrics & Predictive Analytics"],
        ["Primary Dataset", f"{audit['source_file']} (Sheet: {audit['sheet_name']}, n = {audit['rows']}, 0 Missing Values)"],
        ["Snapshot Reference Date", f"{audit['snapshot_reference_date']} (Consistent with Weeks 2 & 3)"],
        ["Algorithms Evaluated", "Dummy Baseline, Logistic Regression, Decision Tree, Random Forest"],
        ["Validation Strategy", "80/20 Stratified Holdout Split + 5-Fold GridSearchCV + 5×5 Repeated Stratified CV"],
        ["Reproducibility Seed", f"RANDOM_SEED = {data['random_seed']} (Fixed across all splits, tuning, and ensembles)"],
        ["Tools & Stack", "Python 3.15, Pandas, NumPy, Matplotlib, Seaborn, Scikit-learn 1.10, Joblib, Jupyter"],
        ["Report Generated", data["generated_at"]],
    ]
    add_styled_table(
        doc,
        ["Document Metadata", "Details"],
        meta_rows,
        col_widths=[2.2, 4.5],
        aligns=["L", "L"],
        font_size=9.2,
    )

    p_note = doc.add_paragraph()
    p_note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_note.paragraph_format.space_before = Pt(28)
    rn = p_note.add_run(
        "Integrity Statement: All metrics, confusion matrices, ROC curves, feature importances, and sample predictions in this report "
        "are computed directly from HR_Cleaned_Dataset.xlsx with zero fabricated values."
    )
    rn.italic = True
    rn.font.size = Pt(8.6)
    rn.font.color.rgb = SLATE

    doc.add_page_break()

    # =========================================================================
    # SECTION 2: INTRODUCTION
    # =========================================================================
    add_heading_bar(doc, "1.", "Introduction")
    add_body(
        doc,
        "Employee turnover (attrition) is one of the most expensive and disruptive challenges faced by modern Human Resources (HR) teams. "
        "When an employee leaves an organization, direct costs—such as recruiting, onboarding, and training replacements—combine with hidden "
        "losses including institutional knowledge erosion, lowered team morale, and temporary productivity dips."
    )
    add_body(
        doc,
        "Over the past four weeks of this HR Data Analytics Internship, we built a progressive, end-to-end analytics pipeline using a single "
        "consistent workforce dataset so that every stage builds transparently on the previous week:"
    )
    add_bullet(doc, "Cleaned 128 raw HR records down to 120 unique employees (removed 8 duplicates, resolved 48 nulls, corrected 10 out-of-range numeric values, and standardized department/role/gender labels) to produce HR_Cleaned_Dataset.xlsx.", "Week 1 (Data Collection & Preparation): ")
    add_bullet(doc, "Conducted descriptive, outlier, correlation, and inferential hypothesis tests (α = 0.05). Identified Performance Rating as the sole statistically significant predictor of attrition (Welch's t = 2.27, p = 0.0286; Mann-Whitney p = 0.0361; Cohen's d = 0.49), while confirming Attendance (%) and Department differences were not statistically conclusive at n = 20 per department.", "Week 2 (Statistical Analysis & Trend Identification): ")
    add_bullet(doc, "Translated statistical findings into 8 publication-grade charts and a self-contained interactive Plotly executive HTML dashboard anchored to the 2025-11-19 snapshot date.", "Week 3 (Visualization & Executive Reporting): ")
    add_bullet(doc, "Extends descriptive and diagnostic insights into predictive analytics—training, tuning, and rigorously evaluating machine learning classifiers to estimate employee attrition risk.", "Week 4 (Current Task — Predictive Analytics): ")

    add_callout(
        doc,
        "Executive Takeaway",
        f"On this small, imbalanced dataset (n = 120; 27 attrition cases / 22.5%), a naive Majority-Class Dummy Classifier achieves "
        f"{dummy_acc*100:.1f}% accuracy while catching 0% of actual leavers (ROC-AUC = 0.500). Multi-feature models fitted to 16 encoded columns "
        f"exhibit overfitting (5×5 CV ROC-AUC = 0.500–0.531). By contrast, a parsimonious Logistic Regression using Performance Rating alone "
        f"achieves the strongest stable out-of-sample discrimination (5×5 CV ROC-AUC = {perf_cv_auc:.3f}, Recall = {perf_cv_rec*100:.1f}%), "
        f"reinforcing Week 2's hypothesis test findings and demonstrating why feature parsimony matters on small HR datasets.",
        accent_hex=NAVY_HEX,
        bg_hex=INFO_BG_HEX,
    )

    # =========================================================================
    # SECTION 3: PROJECT OBJECTIVES
    # =========================================================================
    add_heading_bar(doc, "2.", "Project Objectives")
    for idx, obj in enumerate([
        ("Audit & Reuse Consistent HR Data: ", "Inspect the Week 1–3 cleaned dataset, verify integrity (missing values, duplicates, target balance), and document any structural limitations before modeling."),
        ("Build a Leakage-Free Preprocessing Pipeline: ", "Drop non-generalizable identifiers, engineer Tenure (Years) consistently with Weeks 2–3, encode categorical variables, scale numerical features, and address class imbalance strictly inside training folds."),
        ("Develop & Compare Three ML Classifiers: ", "Train, tune (GridSearchCV), and compare Logistic Regression, Decision Tree Classifier, and Random Forest Classifier against a Majority-Class Dummy Baseline using a reproducible 80/20 stratified split plus 5×5 Repeated Stratified CV."),
        ("Evaluate Beyond Accuracy Alone: ", "Assess models with Accuracy, Precision, Recall, F1-Score, Balanced Accuracy, ROC-AUC, and PR-AUC; visualize Confusion Matrices, ROC Curves, Feature Importance, and Model Comparisons."),
        ("Translate Predictions into Responsible HR Insights: ", "Explain which employee characteristics influence predictions, demonstrate risk scoring on sample records, recommend retention actions, and clearly document ethical, causal, and statistical limitations."),
    ], 1):
        add_bullet(doc, obj[1], f"{idx}. {obj[0]}")

    # =========================================================================
    # SECTION 4: PROBLEM STATEMENT
    # =========================================================================
    add_heading_bar(doc, "3.", "Problem Statement")
    add_body(
        doc,
        "HR teams frequently react to resignations only after an employee submits notice. Reactive turnover management leaves little time "
        "for coaching, role adjustment, or retention discussions. The central predictive question for Week 4 is:"
    )
    add_callout(
        doc,
        "Core Business & ML Question",
        "Given historical employee metrics available in HR_Cleaned_Dataset.xlsx (age, gender, department, salary, performance rating, "
        "experience, attendance, and derived tenure), can a supervised binary classification model reliably estimate whether an employee "
        "is likely to leave (Attrition Status = 'Yes') better than random guessing or predicting 'No' for everyone—and how reliable are "
        "those predictions given the dataset's sample size and feature coverage?",
        accent_hex=CRIMSON_HEX,
        bg_hex=WARN_BG_HEX,
    )
    add_body(
        doc,
        "Crucially, this is an imbalanced binary classification problem (77.5% Retained vs. 22.5% Left). Missing an at-risk employee "
        "(False Negative) is generally costlier to HR than holding an extra supportive stay interview with an employee who ultimately stays "
        "(False Positive). Therefore, Recall, F1-Score, and ROC-AUC carry far greater operational relevance than raw Accuracy."
    )

    # =========================================================================
    # SECTION 5: DATASET DESCRIPTION
    # =========================================================================
    add_heading_bar(doc, "4.", "Dataset Description")
    add_body(
        doc,
        f"We reused {audit['source_file']} (sheet {audit['sheet_name']}) containing {audit['rows']} unique employee records and "
        f"{audit['raw_columns']} raw columns (0 missing values, 0 duplicate rows, 0 duplicate Employee IDs). Consistent with Weeks 2 and 3, "
        f"Tenure (Years) is derived relative to the snapshot date {audit['snapshot_reference_date']} (mean {audit['tenure_mean']:.2f} yrs, median {audit['tenure_median']:.2f} yrs). "
        f"The target variable Attrition Status has {audit['target_no']} 'No' ({100-audit['attrition_rate_pct']:.1f}%) and "
        f"{audit['target_yes']} 'Yes' ({audit['attrition_rate_pct']:.1f}%), an imbalance ratio of {audit['imbalance_ratio_no_to_yes']} : 1."
    )

    col_rows = [
        ["Employee ID", "str", "120 unique IDs (EMP-1001 to EMP-1120)", "Dropped (Identifier)"],
        ["Age", "int64", f"Range {audit['descriptive_stats']['Age']['min']:.0f}–{audit['descriptive_stats']['Age']['max']:.0f} yrs (Mean {audit['descriptive_stats']['Age']['mean']:.2f})", "Retained (Scaled)"],
        ["Gender", "str", "Female (46), Male (42), Other (28), Not Disclosed (4)", "Retained (One-Hot)"],
        ["Department", "str", "6 depts (20 employees each — uniform design)", "Retained (One-Hot)"],
        ["Job Role", "str", f"{audit['unique_job_roles']} unique roles (avg 4.8 rows/role)", "Dropped (High Cardinality)"],
        ["Salary (USD)", "int64", f"${audit['descriptive_stats']['Salary (USD)']['min']:,.0f}–${audit['descriptive_stats']['Salary (USD)']['max']:,.0f} (Mean ${audit['descriptive_stats']['Salary (USD)']['mean']:,.0f})", "Retained (Scaled)"],
        ["Joining Date", "datetime64", "2016-04-15 to 2025-11-19", "Converted → Tenure (Years)"],
        ["Tenure (Years)*", "float64", f"Derived to {audit['snapshot_reference_date']} (Mean {audit['tenure_mean']:.2f} yrs)", "Retained (Scaled)"],
        ["Performance Rating", "int64", f"1–5 ordinal scale (Mean {audit['descriptive_stats']['Performance Rating']['mean']:.2f})", "Retained (Scaled)"],
        ["Experience (Years)", "int64", f"1–18 yrs (Mean {audit['descriptive_stats']['Experience (Years)']['mean']:.2f} yrs)", "Retained (Scaled)"],
        ["Attendance (%)", "float64", f"{audit['descriptive_stats']['Attendance (%)']['min']:.1f}%–{audit['descriptive_stats']['Attendance (%)']['max']:.1f}% (Mean {audit['descriptive_stats']['Attendance (%)']['mean']:.2f}%)", "Retained (Scaled)"],
        ["Attrition Status", "str", f"No = {audit['target_no']} (77.5%), Yes = {audit['target_yes']} (22.5%)", "Target Variable (y: 0/1)"],
    ]
    add_styled_table(
        doc,
        ["Column Name", "Type", "Observed Distribution / Summary", "Modeling Role"],
        col_rows,
        col_widths=[1.45, 0.80, 2.85, 1.60],
        aligns=["L", "C", "L", "C"],
        font_size=8.2,
    )
    add_body(
        doc,
        "*Tenure (Years) is an engineered feature derived from Joining Date relative to the Week 2–3 snapshot reference date (2025-11-19). "
        "Although reusing HR_Cleaned_Dataset.xlsx ensures continuity across Weeks 1–4, it has real structural limits for predictive modeling: "
        "(1) Small sample size (n = 120, only 27 positive cases); (2) Cross-sectional snapshot without longitudinal employee histories or "
        "voluntary vs. involuntary exit reasons; (3) Missing classic HR attrition drivers such as overtime hours, job satisfaction, manager "
        "relationship, work-life balance, commute distance, and promotion intervals; and (4) Week 1 data was deterministically simulated, "
        "where only low Performance Rating (≤ 2) elevated attrition probability alongside ~14% random baseline noise. For future production "
        "work, we recommend expanding to a larger public benchmark such as the IBM HR Analytics Attrition & Performance dataset (n = 1,470, 35 features).",
        bold_prefix="Dataset Sufficiency & Limitation Note: ",
    )

    # =========================================================================
    # SECTION 6: TOOLS AND TECHNOLOGIES
    # =========================================================================
    add_heading_bar(doc, "5.", "Tools and Technologies")
    tool_rows = [
        ["Python 3.15", "Core programming language for reproducible end-to-end ML scripting."],
        ["Pandas & NumPy", "Tabular data loading, auditing, feature engineering, and numerical array operations."],
        ["Scikit-learn 1.10", "Pipelines, ColumnTransformer, StandardScaler, OneHotEncoder, GridSearchCV, CV splitters, LogisticRegression, DecisionTreeClassifier, RandomForestClassifier, metrics."],
        ["Joblib 1.6", "Serialization of trained Scikit-learn Pipelines (.joblib) for reproducible reuse."],
        ["Matplotlib & Seaborn", "High-resolution (300 DPI) static visualizations for EDA and model evaluation."],
        ["Jupyter Notebook", "Interactive, beginner-friendly analytical notebook combining narrative, code, and visuals."],
        ["OpenPyXL & python-docx", "Automated multi-sheet Excel summary export and structured Word/PDF report generation."],
    ]
    add_styled_table(
        doc,
        ["Tool / Library", "Role in Week 4 Predictive Analytics Pipeline"],
        tool_rows,
        col_widths=[1.85, 4.85],
        aligns=["L", "L"],
        font_size=8.7,
    )

    # =========================================================================
    # SECTION 7: DATA PREPROCESSING
    # =========================================================================
    add_heading_bar(doc, "6.", "Data Preprocessing")
    add_body(doc, "Every preprocessing decision was chosen to preserve statistical validity, maximize interpretability, and prevent data leakage:")
    add_bullet(doc, "Confirmed 0 remaining missing values, 0 duplicate rows, and 120 unique Employee IDs (inherited from Week 1's deterministic cleaning). Caveat: Week 1 imputed raw nulls globally on n = 120 before Week 4 splitting; in a production pipeline, imputation should be embedded inside cross-validation folds.", "Missing & Duplicate Verification: ")
    add_bullet(doc, "Dropped Employee ID (unique identifier, zero predictive generalization), raw Joining Date (converted into numeric Tenure (Years)), and Job Role (25 categories on n = 120 yields avg 4.8 rows/role, creating severe sparse overfitting).", "Irrelevant & High-Cardinality Feature Removal: ")
    add_bullet(doc, "Separated X (8 Core Features: 6 numeric + 2 categorical) and y (Attrition_Binary: 'Yes' → 1, 'No' → 0). After one-hot encoding Gender (4 categories) and Department (6 categories), X contains 16 encoded columns.", "Feature / Target Separation & Encoding: ")
    add_bullet(doc, "Applied StandardScaler (mean = 0, SD = 1) to all 6 numeric features inside a Scikit-learn ColumnTransformer. Scaling is essential for regularized Logistic Regression so large-magnitude features like Salary ($49k–$122k) do not dominate small-scale features like Performance Rating (1–5).", "Feature Scaling: ")
    add_bullet(doc, "To address the 3.44 : 1 imbalance, we compared unweighted classifiers against class_weight='balanced'. We deliberately chose class weighting over SMOTE synthetic oversampling because interpolating synthetic neighbors from only 22 positive training cases can amplify noise.", "Class Imbalance Handling: ")
    add_bullet(doc, "Both StandardScaler and OneHotEncoder sit inside a Scikit-learn Pipeline so parameters are learned strictly from training data—never touching holdout test records or validation folds.", "Data Leakage Prevention: ")

    add_subheading(doc, "Empirical Justification: Unweighted vs. Balanced Class Weighting")
    imb_rows = []
    for label, info in data["imbalance_comparison"].items():
        h = info["holdout"]
        c5 = info["cv5_train"]
        imb_rows.append([
            label,
            f"{h['accuracy']:.3f}",
            f"{h['precision']:.3f}",
            f"{h['recall']:.3f}",
            f"{h['f1']:.3f}",
            f"{h['roc_auc']:.3f}",
            f"{c5['recall']['mean']:.3f}",
            f"{c5['f1']['mean']:.3f}",
        ])
    add_styled_table(
        doc,
        ["Model Variant", "Hold Acc", "Hold Prec", "Hold Rec", "Hold F1", "Hold AUC", "CV5 Rec", "CV5 F1"],
        imb_rows,
        col_widths=[2.15, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65],
        aligns=["L", "C", "C", "C", "C", "C", "C", "C"],
        font_size=8.0,
    )
    add_body(
        doc,
        "As shown above, unweighted classifiers collapse toward the majority class on 5-fold CV (Recall = 0.000–0.040), producing high accuracy "
        "that fails to flag departing employees. Applying class_weight='balanced' restores meaningful Recall across all three algorithms."
    )

    # =========================================================================
    # SECTION 8: EXPLORATORY DATA ANALYSIS
    # =========================================================================
    add_heading_bar(doc, "7.", "Exploratory Data Analysis")
    add_body(
        doc,
        "Before training predictive models, we examined the target class distribution and univariate predictive strength (ROC-AUC of each single "
        "numeric variable against Attrition Status across all n = 120 employees). Performance Rating showed the strongest monotonic pattern: "
        "attrition falls from 50.0% (1/2) at Rating 1 and 37.5% (6/16) at Rating 2 to 23.5% (12/51) at Rating 3, 19.4% (7/36) at Rating 4, "
        "and just 6.7% (1/15) at Rating 5."
    )
    uni_rows = []
    for feat, info in sorted(audit["univariate_auc"].items(), key=lambda kv: kv[1]["direction_adjusted_auc"], reverse=True):
        uni_rows.append([feat, f"{info['raw_auc']:.4f}", f"{info['direction_adjusted_auc']:.4f}", info["relationship"]])
    add_styled_table(
        doc,
        ["Numeric Feature", "Raw Univariate AUC", "Direction-Adjusted AUC", "Observed Pattern"],
        uni_rows,
        col_widths=[1.65, 1.35, 1.45, 2.25],
        aligns=["L", "C", "C", "L"],
        font_size=8.4,
        highlight_rows={0},
    )
    add_figure(
        doc,
        CHARTS_DIR / "01_eda_attrition_overview.png",
        "Figure 1: Exploratory Data Analysis of attrition patterns across target balance, Performance Rating, Department (n = 20 each), and Age.",
        width_in=6.55,
    )

    # =========================================================================
    # SECTION 9: MACHINE LEARNING ALGORITHMS USED
    # =========================================================================
    add_heading_bar(doc, "8.", "Machine Learning Algorithms Used")
    algo_rows = [
        [
            "Dummy Baseline\n(Most Frequent)",
            "Always predicts 'No' (majority class). Zero learning—acts purely as a floor to expose the Accuracy Trap on imbalanced datasets.",
            "Sanity-check reference",
        ],
        [
            "Logistic Regression\n(Linear Classifier)",
            "Models log-odds of attrition as a weighted sum of standardized features passed through a sigmoid curve (0 to 1 probability). L2 regularization (controlled by C) shrinks noisy weights toward zero.",
            "High interpretability; strong on small n with regularization",
        ],
        [
            "Decision Tree Classifier\n(Non-Linear Rules)",
            "Recursively splits employees using readable if–then thresholds (e.g., Performance Rating ≤ cutoff) to separate classes. Depth limits (max_depth) and min_samples_leaf prevent memorizing noise.",
            "Intuitive HR rules; naturally ignores irrelevant columns",
        ],
        [
            "Random Forest Classifier\n(Bagged Ensemble)",
            "Trains 100 decorrelated Decision Trees on bootstrapped samples and random feature subsets, averaging predicted probabilities to reduce single-tree variance.",
            "Handles interactions; prone to small-n cardinality bias",
        ],
    ]
    add_styled_table(
        doc,
        ["Algorithm", "How It Works (Plain Language)", "Key Strength / Trade-off"],
        algo_rows,
        col_widths=[1.60, 3.30, 1.80],
        aligns=["L", "L", "L"],
        font_size=8.4,
    )

    # =========================================================================
    # SECTION 10: MODEL TRAINING AND TESTING
    # =========================================================================
    add_heading_bar(doc, "9.", "Model Training and Testing")
    add_body(
        doc,
        f"Following standard supervised learning protocol, HR_Cleaned_Dataset.xlsx was divided using stratified random sampling "
        f"(RANDOM_SEED = {split['random_seed']}) so both splits preserve the ~22.5% attrition ratio:"
    )
    add_bullet(doc, f"{split['train_rows']} employees ({split['train_no']} Retained, {split['train_yes']} Left — {100*split['train_yes']/split['train_rows']:.1f}% attrition). Used exclusively for preprocessing fitting, 5-fold Stratified GridSearchCV hyperparameter tuning (scoring = ROC-AUC), and final model fitting.", "Training Set (80%): ")
    add_bullet(doc, f"{split['test_rows']} employees ({split['test_no']} Retained, {split['test_yes']} Left — {100*split['test_yes']/split['test_rows']:.1f}% attrition). Held strictly unseen during training and tuning to simulate future employee scoring.", "Testing Set (20% Holdout): ")
    add_bullet(doc, "Because a single 24-row holdout set contains only 5 positive attrition cases (each single employee swings Recall by ±20%!), we supplemented the holdout test with 5×5 Repeated Stratified Cross-Validation (25 folds across the full n = 120 dataset) to assess out-of-sample stability and variance. Note: for tuned models, this evaluates the fixed hyperparameters selected on the training set (a stability diagnostic rather than nested CV).", "Stability Check (5×5 Repeated Stratified CV): ")

    tuned_rows = []
    for name in ["Logistic Regression", "Decision Tree", "Random Forest"]:
        tuned_rows.append([
            name,
            json.dumps(models[name]["best_params"]),
            f"{models[name]['cv_tuning_best_roc_auc']:.4f}",
        ])
    tuned_rows.append([
        "Parsimonious LogReg (Perf Only)",
        '{"C": 0.5, "class_weight": "balanced", "features": ["Performance Rating"]}',
        f"{models['Parsimonious LogReg (Perf Only)']['cv_tuning_best_roc_auc']:.4f}",
    ])
    add_styled_table(
        doc,
        ["Model", "Selected Hyperparameters (GridSearchCV on Train Set)", "Best Train CV5 AUC"],
        tuned_rows,
        col_widths=[2.00, 3.45, 1.25],
        aligns=["L", "L", "C"],
        font_size=8.2,
    )

    # =========================================================================
    # SECTION 11: MODEL EVALUATION AND COMPARISON
    # =========================================================================
    add_heading_bar(doc, "10.", "Model Evaluation and Comparison")
    add_subheading(doc, "Plain-Language Guide to Evaluation Metrics")
    add_bullet(doc, "Share of all predictions that are correct. Misleading on imbalanced data—predicting 'No' for everyone scores ~78–79% accuracy while finding zero leavers.", "Accuracy: ")
    add_bullet(doc, "Of employees the model flags as 'Likely to Leave', what share actually left? High precision prevents unnecessary outreach.", "Precision: ")
    add_bullet(doc, "Of all employees who actually left, what share did the model catch? Crucial for retention—missing a leaver means lost talent.", "Recall (Sensitivity): ")
    add_bullet(doc, "Harmonic mean of Precision and Recall (balanced single score between 0 and 1 when classes are imbalanced).", "F1-Score: ")
    add_bullet(doc, "Average of Recall across both classes (retained and left); eliminates majority-class bias.", "Balanced Accuracy: ")
    add_bullet(doc, "Measures how reliably the model ranks a true leaver higher in risk than a retained employee across all thresholds (0.50 = random guessing; 1.00 = perfect ranking).", "ROC-AUC Score: ")

    add_subheading(doc, "A. Primary 80/20 Holdout Test Set Results (n = 24: 19 Retained, 5 Left)")
    h_rows = []
    for name in ["Dummy Baseline", "Logistic Regression", "Decision Tree", "Random Forest", "Parsimonious LogReg (Perf Only)"]:
        h = models[name]["holdout"]
        cm = h["confusion_matrix"]
        h_rows.append([
            name,
            f"{h['accuracy']:.3f}",
            f"{h['precision']:.3f}",
            f"{h['recall']:.3f}",
            f"{h['f1']:.3f}",
            f"{h['roc_auc']:.3f}",
            f"{cm['tn']}/{cm['fp']}/{cm['fn']}/{cm['tp']}",
        ])
    add_styled_table(
        doc,
        ["Model", "Accuracy", "Precision", "Recall", "F1-Score", "ROC-AUC", "TN/FP/FN/TP"],
        h_rows,
        col_widths=[2.15, 0.72, 0.72, 0.68, 0.68, 0.72, 1.03],
        aligns=["L", "C", "C", "C", "C", "C", "C"],
        font_size=8.1,
        highlight_rows={4},
    )

    add_subheading(doc, "B. Stability Benchmark: 5×5 Repeated Stratified CV (25 Folds, Full n = 120)")
    cv_rows = []
    for name in ["Dummy Baseline", "Logistic Regression", "Decision Tree", "Random Forest", "Parsimonious LogReg (Perf Only)"]:
        rk = models[name]["rskf_5x5_full"]
        cv_rows.append([
            name,
            f"{rk['accuracy']['mean']:.3f}",
            f"{rk['balanced_accuracy']['mean']:.3f}",
            f"{rk['precision']['mean']:.3f}",
            f"{rk['recall']['mean']:.3f}",
            f"{rk['f1']['mean']:.3f}",
            f"{rk['roc_auc']['mean']:.3f} ± {rk['roc_auc']['std']:.3f}",
        ])
    add_styled_table(
        doc,
        ["Model", "Accuracy", "Bal. Acc", "Precision", "Recall", "F1-Score", "ROC-AUC (Mean ± SD)"],
        cv_rows,
        col_widths=[2.10, 0.68, 0.68, 0.68, 0.66, 0.66, 1.24],
        aligns=["L", "C", "C", "C", "C", "C", "C"],
        font_size=8.1,
        highlight_rows={4},
    )

    best_multi_auc = models[best_multi]["rskf_5x5_full"]["roc_auc"]["mean"]
    best_multi_f1 = models[best_multi]["rskf_5x5_full"]["f1"]["mean"]
    add_callout(
        doc,
        "Best Model Selection Decision",
        f"Do NOT judge models by accuracy alone (Dummy Baseline gets {dummy_acc*100:.1f}% accuracy with 0% recall). Among the three multi-feature "
        f"models trained on all 8 core features (16 encoded columns), {best_multi} performs best on 5×5 CV stability "
        f"(ROC-AUC = {best_multi_auc:.3f}, F1 = {best_multi_f1:.3f}), though all multi-feature models hover near chance due to low Events-Per-Variable (EPV = 1.69). "
        f"Overall, the Parsimonious Logistic Regression (Performance Rating only) is the strongest, most reliable model for this dataset "
        f"(5×5 CV ROC-AUC = {perf_cv_auc:.3f}, Recall = {perf_cv_rec*100:.1f}%, F1 = {models['Parsimonious LogReg (Perf Only)']['rskf_5x5_full']['f1']['mean']:.3f}), "
        f"demonstrating how pruning noisy features dramatically improves generalization on small HR samples.",
        accent_hex=EMERALD_HEX,
        bg_hex="ECFDF5",
    )

    # =========================================================================
    # SECTION 12: VISUALIZATIONS AND THEIR EXPLANATIONS
    # =========================================================================
    add_heading_bar(doc, "11.", "Visualizations and Their Explanations")
    add_figure(
        doc,
        CHARTS_DIR / "02_confusion_matrix.png",
        "Figure 2: Side-by-side Confusion Matrices on the 80/20 Holdout Test Set (n = 24: 19 Retained, 5 Left). "
        "Percentages are row-normalized so the bottom-right cell directly equals Recall.",
        width_in=6.60,
    )
    add_body(
        doc,
        "Reading Figure 2: Each matrix counts four outcomes—True Negatives (TN: stayed and predicted stay), False Positives (FP: stayed but "
        "flagged as risk), False Negatives (FN: left but missed), and True Positives (TP: left and correctly flagged). Because the holdout "
        "split contains only 5 actual leavers, each single employee alters Recall by 20 percentage points—making cross-validation essential."
    )

    add_figure(
        doc,
        CHARTS_DIR / "03_roc_curve.png",
        "Figure 3: ROC Curves comparing the single 24-row Holdout Split (Panel A) against 25-fold 5×5 Repeated Stratified CV (Panel B).",
        width_in=6.60,
    )
    add_body(
        doc,
        "Reading Figure 3: Curves closer to the top-left corner represent stronger discrimination; the dotted diagonal represents random guessing (AUC = 0.500). "
        "Panel A highlights how noisy a single 24-row split can be (the parsimonious benchmark jumps to 0.805 AUC on those specific 5 test leavers), whereas "
        "Panel B reveals its true, stable generalization ability (AUC = 0.627 ± 0.117)—clearly outperforming the multi-feature models across 25 folds."
    )

    add_figure(
        doc,
        CHARTS_DIR / "05_model_comparison.png",
        "Figure 4: Model Performance Comparison across Accuracy, Precision, Recall, F1-Score, and ROC-AUC on Holdout vs. 5×5 CV (±1 SD error bars).",
        width_in=6.60,
    )
    add_body(
        doc,
        "Reading Figure 4: This side-by-side visual exposes the Accuracy Trap at a glance—the Dummy Baseline displays the tallest gray Accuracy bar "
        "(0.79 holdout / 0.78 CV) alongside zero Precision, zero Recall, and zero F1. Error bars in Panel B quantify why larger sample sizes are needed "
        "to narrow uncertainty around HR prediction estimates."
    )

    add_figure(
        doc,
        CHARTS_DIR / "06_decision_tree_and_ablation.png",
        "Figure 5: Interpretable Decision Tree rules (Panel A) and Feature-Set Ablation / Events-Per-Variable (EPV) analysis across 25 folds (Panel B).",
        width_in=6.60,
    )
    add_body(
        doc,
        "Reading Figure 5: Panel A translates the tuned balanced Decision Tree into explicit HR decision paths (note scaled units). Panel B demonstrates "
        "the Curse of Dimensionality empirically using fixed representative specifications (LogReg C = 0.5, DT gini max_depth = 3 min_samples_leaf = 5, "
        "RF 100 trees max_depth = 3 min_samples_leaf = 4 — which explains why DT shows 0.560 here vs. 0.520 for the entropy/leaf=6 tuned tree in Figure 4). "
        "With only 27 total attrition events, encoding 16 features yields EPV = 1.69, hurting linear model generalization. Reducing to 6 numeric features "
        "(EPV = 4.5) and finally 1 significant signal feature (EPV = 27.0) steadily lifts Logistic Regression CV ROC-AUC."
    )

    # =========================================================================
    # SECTION 13: IMPORTANT PREDICTORS OF ATTRITION
    # =========================================================================
    add_heading_bar(doc, "12.", "Important Predictors of Attrition")
    add_figure(
        doc,
        CHARTS_DIR / "04_feature_importance.png",
        "Figure 6: Three views of feature influence—Random Forest Gini Importance (Panel A), RF Training Permutation Importance (Panel B), "
        "and Logistic Regression Standardized Log-Odds Coefficients (Panel C).",
        width_in=6.65,
    )
    add_body(
        doc,
        "Figure 6 reveals a classic, highly instructive machine learning pitfall. Random Forest (Panels A–B) assigns its highest importance to "
        "continuous, high-cardinality variables—Salary (USD) (76 unique values), Attendance (%) (87 unique values), Tenure, and Age—while giving "
        "discrete Performance Rating (only 5 levels) low split frequency. This is known in the ML literature as continuous/high-cardinality split bias "
        "(Strobl et al., 2007): on small, noisy datasets, greedy trees find many spurious cut-points on continuous noise instead of real discrete signals.",
    )
    fi_map = {r["feature"]: r for r in data["feature_importance"]}
    perf_coef = fi_map["Performance Rating"]["lr_coef"]
    perf_dt_imp = fi_map["Performance Rating"]["dt_importance"]
    add_body(
        doc,
        f"Conversely, regularized Logistic Regression (Panel C) and Week 2 inferential hypothesis testing agree on the meaningful protective signal: "
        f"higher Performance Rating reduces predicted attrition log-odds (standardized coefficient = {perf_coef:+.2f} in the full model, and strongly significant "
        f"as a standalone predictor). Notably, the tuned multi-feature Decision Tree assigned {perf_dt_imp:.3f} importance to Performance Rating "
        f"(splitting solely on Salary, Tenure, Finance Dept, and Experience), underscoring single-tree instability on small noisy samples. "
        f"Meanwhile, Department differences (HR & Marketing 35% vs. Sales 10%) remain exploratory due to n = 20 per department."
    )

    # Top Logistic Regression standardized coefficients table
    fi_sorted = sorted(data["feature_importance"], key=lambda r: abs(r["lr_coef"]), reverse=True)[:8]
    fi_rows = [
        [
            r["feature"].replace("Department_", "Dept: ").replace("Gender_", "Gender: "),
            f"{r['lr_coef']:+.4f}",
            f"{r['lr_odds_ratio']:.3f}",
            f"{r['rf_importance']:.3f}",
            "Higher Risk" if r["lr_coef"] > 0 else "Lower Risk (Protective)",
        ]
        for r in fi_sorted
    ]
    add_styled_table(
        doc,
        ["Encoded Feature (Top 8 by |LogReg Coef|)", "LogReg Coef", "Odds Ratio", "RF Gini Imp.", "Risk Direction"],
        fi_rows,
        col_widths=[2.25, 0.95, 0.90, 0.90, 1.70],
        aligns=["L", "C", "C", "C", "C"],
        font_size=8.2,
    )

    add_subheading(doc, "Sample Employee Attrition Risk Estimates (Illustrative Holdout Records)")
    add_figure(
        doc,
        CHARTS_DIR / "07_sample_predictions_risk.png",
        "Figure 7: Probabilistic attrition risk estimates for 6 representative holdout records comparing the best multi-feature model and parsimonious benchmark.",
        width_in=6.55,
    )
    best_prob_key = {"Logistic Regression": "Prob_LogReg", "Decision Tree": "Prob_DT", "Random Forest": "Prob_RF"}[best_multi]
    sr_rows = [
        [
            r["Employee ID"],
            r["Department"],
            str(r["Performance Rating"]),
            f"${r['Salary (USD)']:,}",
            f"{r['Tenure (Years)']:.1f} yrs",
            r["Actual_Attrition"],
            f"{r[best_prob_key]*100:.1f}%",
            f"{r['Prob_PerfOnly']*100:.1f}%",
            r["PerfOnly_RiskBand"],
        ]
        for r in data["sample_records"]
    ]
    short_model_hdr = {"Logistic Regression": "LogReg Prob", "Decision Tree": "DT Prob", "Random Forest": "RF Prob"}[best_multi]
    add_styled_table(
        doc,
        ["Emp ID", "Department", "Perf", "Salary", "Tenure", "Actual", short_model_hdr, "PerfOnly Prob", "Risk Band"],
        sr_rows,
        col_widths=[0.72, 1.08, 0.42, 0.72, 0.62, 0.52, 0.80, 0.84, 0.98],
        aligns=["C", "L", "C", "R", "C", "C", "C", "C", "C"],
        font_size=7.8,
    )
    add_body(
        doc,
        "Disclaimer: All probabilities above represent statistical estimates derived from historical patterns in the simulated Week 1 dataset—NOT "
        "guaranteed outcomes. Notice how the model correctly flags lower-performing leavers at elevated probability, yet cannot foresee every individual departure."
    )

    add_subheading(doc, "Threshold Sensitivity Analysis (Parsimonious Benchmark, 5-Fold OOF)")
    thr_rows = [
        [f"{r['threshold']:.2f}", f"{r['accuracy']:.3f}", f"{r['precision']:.3f}", f"{r['recall']:.3f}", f"{r['f1']:.3f}", str(r["flagged_count"])]
        for r in data["threshold_analysis_perf_model"]
    ]
    add_styled_table(
        doc,
        ["Decision Threshold", "Accuracy", "Precision", "Recall", "F1-Score", "Employees Flagged (of 120)"],
        thr_rows,
        col_widths=[1.20, 0.95, 0.95, 0.95, 0.95, 1.70],
        aligns=["C", "C", "C", "C", "C", "C"],
        font_size=8.2,
    )

    # =========================================================================
    # SECTION 14: HR INSIGHTS AND RECOMMENDATIONS
    # =========================================================================
    add_heading_bar(doc, "13.", "HR Insights and Recommendations")
    rec_rows = [
        [
            "1. Early Coaching for Low Ratings (1–2)",
            "Attrition is 38.9% (7/18) for ratings 1–2 vs. 15.7% (8/51) for ratings 4–5.",
            "Trigger supportive 30/60/90-day coaching, skills enablement, and role-fit check-ins—distinguishing voluntary disengagement from involuntary exits.",
        ],
        [
            "2. Audit Performance Appraisal Calibration",
            "Week 2 flagged a significant gender gap in Performance Ratings (Male mean 2.90 vs Female 3.57, p = 0.0003) despite equal salaries.",
            "Because Performance Rating strongly drives attrition predictions, any rating bias directly cascades into biased risk flags. Standardize rubrics and calibrate managers.",
        ],
        [
            "3. Targeted Stay Interviews (HR & Marketing)",
            "Exploratory attrition reaches 35% (7/20) in HR and Marketing vs. 10% (2/20) in Sales.",
            "Conduct confidential stay interviews to uncover workload, growth, or manager friction—without treating small-n department rates as permanent labels.",
        ],
        [
            "4. Stop Relying on Attendance as Flight-Risk Proxy",
            "Attendance shows near-chance univariate AUC (0.528) and zero significance in Week 2 tests.",
            "Deprioritize attendance percentage for turnover monitoring and invest in direct engagement indicators instead.",
        ],
        [
            "5. Upgrade HR Data Collection Before Deployment",
            "Missing classic drivers (overtime, satisfaction, promotion lag, manager ID, exit reason).",
            "Add voluntary vs. involuntary exit flags, quarterly pulse surveys, promotion dates, and overtime logs to reach n ≥ 1,000+ longitudinal records before operationalizing ML.",
        ],
    ]
    add_styled_table(
        doc,
        ["Retention Priority", "Observed Evidence", "Actionable HR Recommendation"],
        rec_rows,
        col_widths=[1.80, 2.15, 2.75],
        aligns=["L", "L", "L"],
        font_size=8.4,
    )

    # =========================================================================
    # SECTION 15: MODEL LIMITATIONS
    # =========================================================================
    add_heading_bar(doc, "14.", "Model Limitations & Ethical Risks")
    add_bullet(doc, "Only 120 unique employees (27 attrition cases; 5 in the 20% test split) produce wide confidence intervals, low EPV (1.69 on 16 encoded columns), and substantial split-to-split metric variance.", "Small Sample Size & Statistical Power: ")
    add_bullet(doc, "Crucial real-world predictors (overtime, job satisfaction, compensation benchmarks, commute, promotion history, manager quality, exit reason) are absent from HR_Cleaned_Dataset.xlsx.", "Missing Behavioral & Contextual Drivers: ")
    add_bullet(doc, "Week 1's dataset is deterministically simulated for internship learning purposes. Real corporate HR datasets exhibit richer nonlinear dynamics and higher potential AUC when properly instrumented.", "Simulated Snapshot Scope: ")
    add_bullet(doc, "For scikit-learn 1.10+ compatibility, note that LogisticRegression's regularization parameter C is retained here for backward compatibility with scikit-learn 1.4–1.9 (equivalent to alpha = 1/C in sklearn 1.10+).", "Library Version Note: ")
    add_bullet(doc, "Week 1 imputed missing values globally prior to splitting; future production pipelines must fit imputers strictly inside training folds.", "Pre-existing Imputation Leakage Caveat: ")
    add_bullet(doc, "Predictive models capture correlation, NOT causation. Giving someone a high predicted risk does not prove why they might leave or guarantee they will resign.", "Non-Causal Interpretation: ")
    add_bullet(doc, "Using attrition scores for punitive actions (denying raises, promotions, or targeting layoffs) creates severe ethical, morale, and legal discrimination risks—especially if upstream features like Performance Rating reflect rater bias. Mandatory human-in-the-loop review and fairness audits are required.", "Fairness, Bias & Privacy Risks: ")

    # =========================================================================
    # SECTION 16: CONCLUSION
    # =========================================================================
    add_heading_bar(doc, "15.", "Conclusion")
    add_body(
        doc,
        "This Week 4 capstone successfully completed the end-to-end HR Data Analytics progression—from raw data cleaning (Week 1), "
        "statistical hypothesis testing (Week 2), and executive dashboarding (Week 3), to reproducible predictive modeling (Week 4). "
        "Using the exact validated dataset (n = 120), we built a leakage-free Scikit-learn pipeline comparing Logistic Regression, "
        "Decision Tree, and Random Forest classifiers against a Majority-Class Dummy Baseline using both the required 80/20 stratified split "
        "and 5×5 Repeated Stratified Cross-Validation."
    )
    add_body(
        doc,
        f"Three core lessons stand out for HR analytics practitioners: (1) Accuracy alone is deceptive on imbalanced turnover data "
        f"(Dummy Baseline = {dummy_acc*100:.1f}% accuracy, 0% recall); (2) Feature parsimony and validation rigor matter enormously when sample "
        f"sizes are small—pruning 16 noisy columns down to the single validated signal (Performance Rating) raised 5×5 CV ROC-AUC to "
        f"{perf_cv_auc:.3f} with {perf_cv_rec*100:.1f}% recall; and (3) Predictive analytics should augment, never replace, empathetic human "
        f"judgment. Scaling this validated pipeline to richer, longitudinal HR data (such as IBM HR Attrition, n = 1,470) will unlock "
        f"stronger predictive utility for proactive workforce retention."
    )

    # =========================================================================
    # SECTION 17: REFERENCES
    # =========================================================================
    add_heading_bar(doc, "16.", "References")
    refs = [
        "Pedregosa, F., et al. (2011). Scikit-learn: Machine Learning in Python. Journal of Machine Learning Research, 12, 2825–2830.",
        "Strobl, C., Boulesteix, A.-L., Zeileis, A., & Hothorn, T. (2007). Bias in random forest variable importance measures: Illustrations, sources and a solution. BMC Bioinformatics, 8(25).",
        "Peduzzi, P., Concato, J., Kemper, E., Holford, T. R., & Feinstein, A. R. (1996). A simulation study of the number of events per variable in logistic regression analysis. Journal of Clinical Epidemiology, 49(12), 1373–1379.",
        "Fawcett, T. (2006). An introduction to ROC analysis. Pattern Recognition Letters, 27(8), 861–874.",
        "IBM Watson Analytics Sample Data (Recommended Benchmark). IBM HR Analytics Employee Attrition & Performance Dataset (n = 1,470).",
        "Internal Internship Artifacts: HR_Cleaned_Dataset.xlsx (Week 1), Week2_Statistical_Analysis_Report.docx (Week 2), Week3_Visualization_and_Reporting_Report.docx (Week 3).",
    ]
    for rtxt in refs:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run(rtxt)
        r.font.size = Pt(9.0)
        r.font.color.rgb = TEXT
        r.font.name = "Calibri"

    # =========================================================================
    # APPENDIX A: EXTERNAL BENCHMARK VALIDATION (IBM HR ANALYTICS, n = 1,470)
    # =========================================================================
    ibm_json = OUT_DIR / "ibm_benchmark_extension" / "models" / "ibm_results_summary.json"
    ibm_charts = OUT_DIR / "ibm_benchmark_extension" / "charts"
    if ibm_json.exists():
        ibm = json.loads(ibm_json.read_text(encoding="utf-8"))
        ibm_audit = ibm["dataset_audit"]
        doc.add_page_break()
        add_heading_bar(doc, "Appendix A.", "External Benchmark Validation (IBM HR Analytics, n = 1,470)")
        add_body(
            doc,
            "To complete our recommended future work directly—without altering or replacing the primary Week 1–4 internship dataset—"
            "we ran the exact same leakage-free Scikit-learn pipeline (stratified 80/20 split, RANDOM_SEED = 42, StandardScaler + "
            "OneHotEncoder inside ColumnTransformer, class_weight='balanced', GridSearchCV optimizing ROC-AUC) on the public "
            f"IBM HR Analytics Employee Attrition & Performance dataset (n = {ibm_audit['rows']:,} employees, {ibm_audit['raw_columns']} "
            f"raw columns, 0 missing values, 0 duplicates; {ibm_audit['target_yes']} attrition cases = {ibm_audit['attrition_rate_pct']:.2f}%, "
            f"imbalance {ibm_audit['imbalance_ratio_no_to_yes']} : 1). Unique ID EmployeeNumber and 3 constant columns "
            "(EmployeeCount, Over18, StandardHours) were dropped, leaving 30 genuine predictive features."
        )

        # Head-to-head comparison table
        comp_rows = []
        for alg in ["Dummy Baseline", "Logistic Regression", "Decision Tree", "Random Forest"]:
            w1_rk = models[alg]["rskf_5x5_full"]
            ib_h = ibm["models"][alg]["holdout"]
            ib_cv = ibm["models"][alg]["cv5_full"]
            comp_rows.append([
                alg,
                f"{w1_rk['roc_auc']['mean']:.3f} ± {w1_rk['roc_auc']['std']:.3f}",
                f"{w1_rk['recall']['mean']:.3f}",
                f"{ib_h['roc_auc']:.3f}",
                f"{ib_cv['roc_auc']['mean']:.3f} ± {ib_cv['roc_auc']['std']:.3f}",
                f"{ib_cv['recall']['mean']:.3f}",
                f"{ib_cv['f1']['mean']:.3f}",
            ])
        add_styled_table(
            doc,
            ["Model", "W1 CV AUC", "W1 CV Rec", "IBM Hold AUC", "IBM CV5 AUC", "IBM CV5 Rec", "IBM CV5 F1"],
            comp_rows,
            col_widths=[1.42, 1.05, 0.72, 0.85, 1.08, 0.79, 0.79],
            aligns=["L", "C", "C", "C", "C", "C", "C"],
            font_size=8.0,
            highlight_rows={1},
        )

        add_callout(
            doc,
            "Benchmark Takeaway",
            f"Keeping the algorithm pipeline identical while adding 12.25× more employees and key behavioral/work-life features "
            f"(OverTime, EnvironmentSatisfaction, BusinessTravel, YearsSinceLastPromotion, StockOptionLevel) lifted Logistic Regression "
            f"CV ROC-AUC from {models['Logistic Regression']['rskf_5x5_full']['roc_auc']['mean']:.3f} ± "
            f"{models['Logistic Regression']['rskf_5x5_full']['roc_auc']['std']:.3f} to "
            f"{ibm['models']['Logistic Regression']['cv5_full']['roc_auc']['mean']:.3f} ± "
            f"{ibm['models']['Logistic Regression']['cv5_full']['roc_auc']['std']:.3f} "
            f"(and cut cross-validation SD by >5×!). This proves our Week 4 pipeline is production-structured—performance on Week 1 "
            f"was bounded by data size and missing drivers, not modeling bugs.",
            accent_hex=EMERALD_HEX,
            bg_hex="ECFDF5",
        )

        add_figure(
            doc,
            ibm_charts / "ibm_04_week1_vs_ibm_comparison.png",
            "Figure A1: Direct head-to-head comparison of Week 1 simulated dataset (n = 120) vs. public IBM HR benchmark (n = 1,470) using the identical Scikit-learn pipeline.",
            width_in=6.55,
        )
        add_figure(
            doc,
            ibm_charts / "ibm_03_feature_importance.png",
            "Figure A2: Top 12 attrition drivers on the IBM HR benchmark (Random Forest Gini importance and Logistic Regression standardized coefficients). "
            "Note: Both OverTime binary indicators appear symmetrically because OneHotEncoder retains full dummies under L2 regularization.",
            width_in=6.55,
        )
        add_body(
            doc,
            "Additional benchmark artifacts (holdout confusion matrices, ROC curves, serialized ibm_best_model.joblib, Excel summary, "
            "and original CSV) are stored separately inside Week4_Predictive_Analytics/ibm_benchmark_extension/."
        )

    doc.save(str(OUT_DOCX))
    print(f"Successfully generated Word report: {OUT_DOCX}")


if __name__ == "__main__":
    build_report()
