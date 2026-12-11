import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# Initialize 16:9 Widescreen Presentation
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank_layout = prs.slide_layouts[6]

# Color Palette (Corporate Telecom Navy & Teal)
NAVY = RGBColor(15, 35, 65)
TEAL = RGBColor(0, 130, 150)
DARK_GRAY = RGBColor(45, 45, 45)
LIGHT_BG = RGBColor(244, 247, 250)
WHITE = RGBColor(255, 255, 255)
ACCENT_RED = RGBColor(210, 55, 55)
ACCENT_GREEN = RGBColor(40, 145, 75)

def add_header(slide, title_text, subtitle_text=""):
    # Top Banner Bar
    bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(1.15))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()

    # Accent Line
    line = slide.shapes.add_shape(1, Inches(0), Inches(1.15), Inches(13.333), Inches(0.06))
    line.fill.solid()
    line.fill.fore_color.rgb = TEAL
    line.line.fill.background()

    # Title Text
    tf = bar.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.6)
    tf.margin_top = Inches(0.18)
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.size = Pt(26)
    p.font.bold = True
    p.font.color.rgb = WHITE

    if subtitle_text:
        p2 = tf.add_paragraph()
        p2.text = subtitle_text
        p2.font.size = Pt(13)
        p2.font.color.rgb = RGBColor(190, 220, 235)

def add_bullets(slide, left, top, width, height, items, font_size=16):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    for idx, (heading, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(12)
        run_bold = p.add_run()
        run_bold.text = f"• {heading}: " if heading else "• "
        run_bold.font.bold = True
        run_bold.font.size = Pt(font_size)
        run_bold.font.color.rgb = NAVY

        run_text = p.add_run()
        run_text.text = body
        run_text.font.size = Pt(font_size)
        run_text.font.color.rgb = DARK_GRAY

def add_image_safe(slide, img_path, left, top, width=None, height=None):
    if os.path.exists(img_path):
        slide.shapes.add_picture(
            img_path,
            Inches(left),
            Inches(top),
            width=Inches(width) if width else None,
            height=Inches(height) if height else None,
        )
    else:
        box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(5), Inches(2))
        box.text_frame.text = f"[Chart not found: {img_path}]"

# ==============================================================================
# SLIDE 1: TITLE SLIDE
# ==============================================================================
s1 = prs.slides.add_slide(blank_layout)
bg = s1.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
bg.fill.solid()
bg.fill.fore_color.rgb = NAVY
bg.line.fill.background()

accent = s1.shapes.add_shape(1, Inches(0.9), Inches(2.1), Inches(1.2), Inches(0.08))
accent.fill.solid()
accent.fill.fore_color.rgb = TEAL
accent.line.fill.background()

title_box = s1.shapes.add_textbox(Inches(0.9), Inches(2.35), Inches(11.5), Inches(2.5))
tf1 = title_box.text_frame
tf1.word_wrap = True
p = tf1.paragraphs[0]
p.text = "Customer Churn Analysis for Telecom Industry"
p.font.size = Pt(40)
p.font.bold = True
p.font.color.rgb = WHITE

p_sub = tf1.add_paragraph()
p_sub.space_before = Pt(14)
p_sub.text = "Predictive Modeling, SQL Aggregation, Explainable AI (ELI5/SHAP) & Retention Strategy"
p_sub.font.size = Pt(20)
p_sub.font.color.rgb = RGBColor(175, 225, 235)

meta_box = s1.shapes.add_textbox(Inches(0.9), Inches(5.4), Inches(11.5), Inches(1.2))
tfm = meta_box.text_frame
pm = tfm.paragraphs[0]
pm.text = "Prepared by: Monis Farooq  |  Data Science Internship Project"
pm.font.size = Pt(16)
pm.font.bold = True
pm.font.color.rgb = WHITE

pm2 = tfm.add_paragraph()
pm2.space_before = Pt(6)
pm2.text = "Tech Stack: Python (Scikit-learn, ELI5, SHAP, Pandas) • SQL (SQLite) • PowerPoint"
pm2.font.size = Pt(14)
pm2.font.color.rgb = RGBColor(190, 205, 220)

# ==============================================================================
# SLIDE 2: OBJECTIVE & SQL DATA PIPELINE
# ==============================================================================
s2 = prs.slides.add_slide(blank_layout)
add_header(s2, "1. Project Objective & SQL Data Engineering", "End-to-end analytical workflow from raw telecom logs to customer segmentation")

add_bullets(s2, 0.7, 1.5, 5.8, 5.4, [
    ("Business Objective", "Predict customer churn in a competitive telecom market and design targeted retention strategies to reduce revenue loss."),
    ("Dataset Scope", "3,333 customer records covering account tenure, international/voicemail plans, shift-wise call duration, charges, and support calls."),
    ("SQLite Aggregation Pipeline", "Loaded raw records into a local SQLite database (telecom.db) and executed GROUP BY and CASE WHEN queries prior to ML modeling."),
    ("Engineered SQL Metrics", "Computed total_call_duration (sum of day, evening, night, intl minutes), total_complaints, usage_frequency, and total_recharge_amount.")
], font_size=16)

# Right-side SQL Query Card
card = s2.shapes.add_shape(1, Inches(6.8), Inches(1.55), Inches(5.8), Inches(5.2))
card.fill.solid()
card.fill.fore_color.rgb = LIGHT_BG
card.line.color.rgb = TEAL

ctf = card.text_frame
ctf.word_wrap = True
ctf.margin_left = Inches(0.3)
ctf.margin_top = Inches(0.25)
cp0 = ctf.paragraphs[0]
cp0.text = "SQL Aggregation Logic (SQLite)"
cp0.font.bold = True
cp0.font.size = Pt(16)
cp0.font.color.rgb = NAVY

sql_snippet = """SELECT customer_id, State,
  ROUND("Total day minutes" + "Total eve minutes"
      + "Total night minutes" + "Total intl minutes", 2)
      AS total_call_duration,
  "Customer service calls" AS total_complaints,
  ("Total day calls" + "Total eve calls"
      + "Total night calls" + "Total intl calls")
      AS usage_frequency,
  ROUND("Total day charge" + "Total eve charge"
      + "Total night charge" + "Total intl charge", 2)
      AS total_recharge_amount,
  CASE WHEN Churn = 'True' THEN 1 ELSE 0 END AS churn_flag
FROM raw_telecom_usage;"""

cp1 = ctf.add_paragraph()
cp1.space_before = Pt(10)
cp1.text = sql_snippet
cp1.font.name = "Consolas"
cp1.font.size = Pt(12)
cp1.font.color.rgb = DARK_GRAY

# ==============================================================================
# SLIDE 3: EXPLORATORY DATA ANALYSIS (EDA)
# ==============================================================================
s3 = prs.slides.add_slide(blank_layout)
add_header(s3, "2. Exploratory Data Analysis (EDA)", "Key behavioral patterns across churn rate, customer complaints, and call duration")

add_image_safe(s3, "eda_charts.png", left=0.5, top=1.45, width=12.3)

add_bullets(s3, 0.7, 5.45, 12.0, 1.7, [
    ("Baseline Churn Rate", "14.5% (483 of 3,333 customers) churned, creating an imbalanced binary classification problem handled via stratified splits and class weights."),
    ("The 4-Complaint Cliff", "Churn rate jumps sharply once a customer reaches 4 or more customer service calls, making unresolved support tickets a primary early warning signal.")
], font_size=15)

# ==============================================================================
# SLIDE 4: BINARY CLASSIFICATION MODEL EVALUATION
# ==============================================================================
s4 = prs.slides.add_slide(blank_layout)
add_header(s4, "3. Binary Classification Model Performance", "Comparing Logistic Regression (baseline) vs. Random Forest Classifier (80/20 split)")

add_bullets(s4, 0.7, 1.55, 11.8, 3.2, [
    ("Preprocessing & Split", "Applied binary encoding for International/Voicemail plans, StandardScaler for linear modeling, and an 80/20 stratified train-test split."),
    ("Logistic Regression (Baseline)", "Trained with class_weight='balanced'; captures linear trends but struggles with non-linear interactions between high call charges and complaints."),
    ("Random Forest Classifier (Selected Model)", "200 trees (max_depth=10, class_weight='balanced'); achieves ~94%+ accuracy and strong ROC-AUC (~0.91+), capturing complex churn rules."),
    ("Business Metric Priority", "Prioritized Recall and ROC-AUC alongside Accuracy so high-risk churners are caught before cancellation.")
], font_size=16)

# Highlight Callout Box
callout = s4.shapes.add_shape(1, Inches(0.7), Inches(5.1), Inches(11.9), Inches(1.6))
callout.fill.solid()
callout.fill.fore_color.rgb = LIGHT_BG
callout.line.color.rgb = NAVY
ctf4 = callout.text_frame
ctf4.word_wrap = True
ctf4.margin_left = Inches(0.3)
ctf4.margin_top = Inches(0.2)
p4 = ctf4.paragraphs[0]
p4.text = "Why Random Forest Was Selected for Production Scoring:"
p4.font.bold = True
p4.font.size = Pt(16)
p4.font.color.rgb = NAVY
p4_2 = ctf4.add_paragraph()
p4_2.space_before = Pt(6)
p4_2.text = "Random Forest isolates non-linear thresholds (such as high total recharge spend combined with international plan usage or >= 4 support calls) without overfitting, producing well-calibrated churn probabilities for segmentation."
p4_2.font.size = Pt(15)
p4_2.font.color.rgb = DARK_GRAY

# ==============================================================================
# SLIDE 5: MODEL EXPLAINABILITY (ELI5 & SHAP)
# ==============================================================================
s5 = prs.slides.add_slide(blank_layout)
add_header(s5, "4. Model Explainability (ELI5 & SHAP)", "Opening the black box to identify exact drivers pushing customers to churn")

add_image_safe(s5, "shap_summary.png", left=0.5, top=1.45, width=6.8)

add_bullets(s5, 7.5, 1.55, 5.3, 5.4, [
    ("#1 Total Recharge Amount (0.1193)", "Highest ELI5 permutation weight; high-billing customers (red SHAP dots > +0.3) face bill shock and defect to competitors."),
    ("#2 Total Complaints (0.0795)", "Repeated customer service calls strongly push SHAP values positive, confirming service dissatisfaction drives churn."),
    ("#3 International Plan (0.0474)", "Subscribers with active international plans exhibit markedly higher churn probability due to uncompetitive roaming rates."),
    ("Retention Anchor — Voicemail Plan", "Active voicemail plan users show negative SHAP values (down to -0.4), proving value-added stickiness reduces attrition.")
], font_size=15)

# ==============================================================================
# SLIDE 6: CUSTOMER SEGMENTATION
# ==============================================================================
s6 = prs.slides.add_slide(blank_layout)
add_header(s6, "5. Customer Segmentation Strategy", "Actionable cohorts derived from Random Forest churn probability and usage metrics")

add_image_safe(s6, "customer_segments.png", left=0.5, top=1.55, width=6.4)

add_bullets(s6, 7.1, 1.55, 5.7, 5.4, [
    ("Loyal Segment (~2,580 Customers | ~77.4%)", "Low predicted churn risk (< 50%), fewer than 4 complaints, and steady call/recharge engagement. Core revenue base."),
    ("At Risk Segment (~660 Customers | ~19.8%)", "High predicted churn probability (>= 50%) OR 4+ customer service complaints. Immediate intervention required to prevent loss."),
    ("Dormant Segment (~90 Customers | ~2.7%)", "Low current complaint count, but call duration (< 85% median) and usage frequency (< 90% median) indicate fading engagement."),
    ("Exported Deliverable", "Full customer-level scores saved to segmented_telecom_customers.csv for CRM campaign execution.")
], font_size=15)

# ==============================================================================
# SLIDE 7: FINAL ACTIONABLE RECOMMENDATIONS
# ==============================================================================
s7 = prs.slides.add_slide(blank_layout)
add_header(s7, "6. Final Retention Recommendations", "Targeted operational playbooks mapped to each customer segment")

segments_data = [
    ("AT RISK (~660 Users)", ACCENT_RED, [
        ("2-Complaint Escalation Rule", "Trigger priority Tier-2 support outreach automatically on a customer's 2nd complaint—before they hit the 4-complaint churn cliff."),
        ("Bill-Shock Relief & Roaming Packs", "Offer proactive 15–20% tariff discounts or discounted international add-on bundles to high-recharge users flagged by SHAP.")
    ]),
    ("DORMANT (~90 Users)", TEAL, [
        ("Win-Back Micro-Recharges", "Deploy automated SMS/app push campaigns with bonus talk-time and short-validity recharge packs to revive usage frequency."),
        ("Usage Check-In Survey", "Send a 1-click feedback prompt to identify network or pricing friction before silent attrition occurs.")
    ]),
    ("LOYAL (~2,580 Users)", ACCENT_GREEN, [
        ("Value-Added Stickiness", "Bundle complimentary Voicemail and cloud perks (proven by SHAP to lower churn risk) into mid-tier plans."),
        ("Annual Loyalty Rewards", "Introduce tenure milestones and referral bonuses to protect high-LTV subscribers from competitor poaching.")
    ])
]

for i, (seg_title, color, bullets) in enumerate(segments_data):
    left_pos = 0.6 + i * 4.15
    # Card Header
    hdr = s7.shapes.add_shape(1, Inches(left_pos), Inches(1.55), Inches(3.9), Inches(0.6))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = color
    hdr.line.fill.background()
    htf = hdr.text_frame
    hp = htf.paragraphs[0]
    hp.alignment = PP_ALIGN.CENTER
    hp.text = seg_title
    hp.font.bold = True
    hp.font.size = Pt(16)
    hp.font.color.rgb = WHITE

    # Card Body
    body = s7.shapes.add_shape(1, Inches(left_pos), Inches(2.15), Inches(3.9), Inches(4.7))
    body.fill.solid()
    body.fill.fore_color.rgb = LIGHT_BG
    body.line.color.rgb = color

    add_bullets(s7, left_pos + 0.15, 2.3, 3.6, 4.4, bullets, font_size=14)

output_file = "Telecom_Customer_Churn_Report.pptx"
prs.save(output_file)
print(f"Presentation saved successfully as {output_file}!")