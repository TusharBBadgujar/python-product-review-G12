from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "G12_slides_modern.pptx"

NAVY = RGBColor(15, 35, 64)
BLUE = RGBColor(48, 111, 216)
CYAN = RGBColor(72, 198, 213)
CORAL = RGBColor(255, 126, 103)
GOLD = RGBColor(245, 184, 65)
WHITE = RGBColor(255, 255, 255)
INK = RGBColor(35, 49, 71)
MUTED = RGBColor(102, 119, 143)
LIGHT = RGBColor(244, 247, 251)
PALE_BLUE = RGBColor(231, 240, 255)
PALE_CYAN = RGBColor(229, 247, 248)
PALE_CORAL = RGBColor(255, 238, 234)
LINE = RGBColor(218, 226, 237)


def add_text(slide, text, x, y, w, h, size=20, color=INK, bold=False,
             align=PP_ALIGN.LEFT, font="Aptos", valign=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    frame.clear()
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    frame.vertical_anchor = valign
    paragraph = frame.paragraphs[0]
    paragraph.text = text
    paragraph.alignment = align
    paragraph.font.name = font
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = color
    return box


def add_round_rect(slide, x, y, w, h, fill=WHITE, line=LINE, radius=True):
    shape_type = MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE if radius else MSO_AUTO_SHAPE_TYPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = line
    return shape


def add_footer(slide, number):
    add_text(slide, f"G12  /  PRODUCT REVIEW ANALYZER", 0.72, 7.08, 5.0, 0.18,
             size=8, color=MUTED, bold=True)
    add_text(slide, f"{number:02d}", 12.32, 7.03, 0.35, 0.22,
             size=9, color=BLUE, bold=True, align=PP_ALIGN.RIGHT)


def set_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def add_header(slide, title, eyebrow, number):
    add_text(slide, eyebrow.upper(), 0.72, 0.42, 5.5, 0.28,
             size=9, color=BLUE, bold=True)
    add_text(slide, title, 0.72, 0.78, 11.8, 0.65,
             size=30, color=NAVY, bold=True)
    add_round_rect(slide, 0.72, 1.48, 0.75, 0.07, fill=CORAL, line=CORAL, radius=False)
    add_footer(slide, number)


def add_bullet_list(slide, items, x, y, w, h, accent=BLUE, size=17):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = 0
    frame.margin_right = 0
    for i, item in enumerate(items):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.text = item
        paragraph.level = 0
        paragraph.font.name = "Aptos"
        paragraph.font.size = Pt(size)
        paragraph.font.color.rgb = INK
        paragraph.space_after = Pt(12)
        paragraph.text = "  " + item
        paragraph.runs[0].text = "●"
        paragraph.runs[0].font.color.rgb = accent
        paragraph.runs[0].font.size = Pt(8)
        if len(paragraph.runs) > 1:
            paragraph.runs[1].text = " " + item
            paragraph.runs[1].font.name = "Aptos"
            paragraph.runs[1].font.size = Pt(size)
            paragraph.runs[1].font.color.rgb = INK
    return box


def title_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = NAVY

    add_round_rect(slide, 8.65, -0.35, 5.3, 8.2, fill=BLUE, line=BLUE, radius=False)
    add_round_rect(slide, 9.45, 0.85, 3.65, 3.65, fill=CYAN, line=CYAN)
    add_round_rect(slide, 10.45, 1.85, 1.65, 1.65, fill=WHITE, line=WHITE)

    add_text(slide, "PYTHON PG  /  GROUP PROJECT G12", 0.72, 0.62, 7.0, 0.30,
             size=10, color=CYAN, bold=True)
    add_text(slide, "Product Review\nText & Rating\nAnalyzer", 0.72, 1.25, 7.35, 2.55,
             size=38, color=WHITE, bold=True)
    add_round_rect(slide, 0.72, 4.18, 0.75, 0.08, fill=CORAL, line=CORAL, radius=False)
    add_text(slide, "Turning customer comments into clear, useful insights", 0.72, 4.52, 7.2, 0.55,
             size=18, color=WHITE)
    add_text(slide, "Project P22  •  FM1118  •  FM1205", 0.72, 6.45, 7.2, 0.32,
             size=12, color=CYAN, bold=True)
    add_text(slide, "01", 12.32, 7.03, 0.35, 0.22,
             size=9, color=WHITE, bold=True, align=PP_ALIGN.RIGHT)
    set_notes(slide,
              "Opening line: We created a Python application that reads product reviews, cleans the text, "
              "compares it with star ratings, and finds mismatches. This project is P22, completed by team G12.")


def problem_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, "The problem: too many reviews", "Business problem", number)

    cards = [
        ("1", "Too much text", "Thousands of reviews are difficult to read manually.", CORAL, PALE_CORAL),
        ("2", "Ratings lack reasons", "A star score does not explain the customer's concern.", BLUE, PALE_BLUE),
        ("3", "Need clear output", "Convert review text into counts, categories and mismatches.", CYAN, PALE_CYAN),
    ]
    for i, (num, heading, body, accent, pale) in enumerate(cards):
        x = 0.72 + i * 4.08
        add_round_rect(slide, x, 2.05, 3.72, 3.55, fill=WHITE)
        add_round_rect(slide, x + 0.28, 2.38, 0.58, 0.58, fill=pale, line=pale)
        add_text(slide, num, x + 0.28, 2.48, 0.58, 0.25, size=16,
                 color=accent, bold=True, align=PP_ALIGN.CENTER)
        add_text(slide, heading, x + 0.28, 3.18, 3.08, 0.48,
                 size=20, color=NAVY, bold=True)
        add_text(slide, body, x + 0.28, 3.88, 3.08, 1.15,
                 size=16, color=MUTED)
    set_notes(slide,
              "Say: Sellers receive too many reviews to read every comment. A 1-to-5 rating may be useful, "
              "but it does not tell the exact reason. Our goal is to turn the text into a short and measurable summary.")


def objectives_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, "What the project does", "Project objectives", number)

    items = [
        ("01", "Clean", "Remove URLs, mentions, emojis and extra letters."),
        ("02", "Prepare", "Fix dates, validate fields and split words."),
        ("03", "Understand", "Compare positive and negative words with ratings."),
        ("04", "Report", "Create charts and export a cleaned CSV file."),
    ]
    for i, (num, title, body) in enumerate(items):
        y = 2.02 + i * 1.08
        add_round_rect(slide, 0.72, y, 11.85, 0.86, fill=WHITE)
        add_text(slide, num, 1.02, y + 0.27, 0.55, 0.25,
                 size=12, color=CORAL, bold=True)
        add_text(slide, title, 1.72, y + 0.18, 2.15, 0.38,
                 size=18, color=NAVY, bold=True)
        add_text(slide, body, 4.15, y + 0.19, 7.95, 0.38,
                 size=16, color=MUTED)
    set_notes(slide,
              "Say: The project has four simple stages. It cleans the messy text, prepares the data, "
              "understands sentiment, and creates reports. The output is both a cleaned dataset and three charts.")


def dataset_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, "The dataset at a glance", "Dataset", number)

    add_round_rect(slide, 0.72, 2.02, 4.35, 4.42, fill=NAVY, line=NAVY)
    add_text(slide, "3000", 1.15, 2.55, 3.5, 0.75,
             size=42, color=WHITE, bold=True)
    add_text(slide, "reviews generated", 1.15, 3.32, 3.5, 0.38,
             size=17, color=CYAN, bold=True)
    add_text(slide, "2972", 1.15, 4.45, 3.5, 0.75,
             size=42, color=WHITE, bold=True)
    add_text(slide, "valid records analysed", 1.15, 5.22, 3.5, 0.38,
             size=17, color=CYAN, bold=True)

    add_round_rect(slide, 5.42, 2.02, 7.15, 2.05, fill=WHITE)
    add_text(slide, "CATEGORIES", 5.78, 2.36, 2.0, 0.25,
             size=9, color=BLUE, bold=True)
    add_text(slide, "Electronics  •  Sports  •  Appliances  •  Fitness", 5.78, 2.92, 6.35, 0.48,
             size=18, color=NAVY, bold=True)
    add_text(slide, "Five products across four categories", 5.78, 3.52, 6.35, 0.28,
             size=14, color=MUTED)

    add_round_rect(slide, 5.42, 4.34, 7.15, 2.10, fill=WHITE)
    add_text(slide, "DATA NOISE", 5.78, 4.68, 2.0, 0.25,
             size=9, color=CORAL, bold=True)
    add_text(slide, "URLs  /  @mentions  /  emojis  /  mixed dates", 5.78, 5.24, 6.35, 0.42,
             size=17, color=NAVY, bold=True)
    add_text(slide, "The cleaning step makes this real-world-style data usable.", 5.78, 5.86, 6.35, 0.30,
             size=14, color=MUTED)
    set_notes(slide,
              "Say: We generated 3000 reviews in a deterministic way, so the results remain repeatable. "
              "After validation, 2972 records remained. The data contains five products in four categories and includes common text noise.")


def architecture_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, "How the system works", "Architecture", number)

    steps = [
        ("main.py", "Run pipeline", BLUE),
        ("generate_data", "Create dataset", CYAN),
        ("cleaning", "Clean & validate", CORAL),
        ("analysis", "Score & compare", GOLD),
        ("visuals", "Create outputs", BLUE),
    ]
    start_x = 0.72
    box_w = 2.15
    gap = 0.31
    for i, (name, desc, accent) in enumerate(steps):
        x = start_x + i * (box_w + gap)
        add_round_rect(slide, x, 2.45, box_w, 2.08, fill=WHITE)
        add_round_rect(slide, x, 2.45, box_w, 0.12, fill=accent, line=accent, radius=False)
        add_text(slide, name, x + 0.18, 2.93, box_w - 0.36, 0.38,
                 size=15, color=NAVY, bold=True)
        add_text(slide, desc, x + 0.18, 3.48, box_w - 0.36, 0.48,
                 size=13, color=MUTED)
        if i < len(steps) - 1:
            add_text(slide, "→", x + box_w + 0.03, 3.18, gap - 0.06, 0.35,
                     size=16, color=BLUE, bold=True, align=PP_ALIGN.CENTER)

    add_round_rect(slide, 2.12, 5.18, 9.1, 0.82, fill=PALE_BLUE)
    add_text(slide, "Final exports:  cleaned_reviews.csv  •  3 PNG charts  •  mismatch summary",
             2.38, 5.43, 8.58, 0.30, size=15, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
    set_notes(slide,
              "Say: The application starts in main.py. It loads or creates the dataset, cleans it, calculates results, "
              "and creates charts. Finally, it exports the cleaned data and a mismatch summary.")


def cleaning_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, "Cleaning makes text usable", "Text pre-processing", number)

    add_round_rect(slide, 0.72, 2.05, 5.35, 4.20, fill=NAVY, line=NAVY)
    add_text(slide, "BEFORE", 1.08, 2.42, 1.5, 0.28,
             size=9, color=CYAN, bold=True)
    add_text(slide, "“Sooo GOOD!!!  @shop\nwww.example.com 😍”", 1.08, 3.00, 4.45, 1.12,
             size=23, color=WHITE, bold=True)
    add_text(slide, "AFTER", 1.08, 4.72, 1.5, 0.28,
             size=9, color=CORAL, bold=True)
    add_text(slide, "so good", 1.08, 5.20, 4.45, 0.55,
             size=28, color=WHITE, bold=True)

    items = [
        ("A", "Remove links, mentions and emojis"),
        ("B", "Use lowercase and normal spacing"),
        ("C", "Reduce repeated letters"),
        ("D", "Remove common stop words"),
        ("E", "Store cleaned text and word tokens"),
    ]
    for i, (letter, text) in enumerate(items):
        y = 2.05 + i * 0.78
        add_round_rect(slide, 6.42, y, 6.15, 0.58, fill=WHITE)
        add_round_rect(slide, 6.62, y + 0.12, 0.34, 0.34, fill=PALE_BLUE, line=PALE_BLUE)
        add_text(slide, letter, 6.62, y + 0.17, 0.34, 0.16,
                 size=9, color=BLUE, bold=True, align=PP_ALIGN.CENTER)
        add_text(slide, text, 7.18, y + 0.14, 5.05, 0.26,
                 size=14, color=INK, bold=True)
    set_notes(slide,
              "Say: Cleaning means converting noisy text into a consistent format. We remove links, mentions and emojis, "
              "use lowercase, normalize repeated letters, and remove simple words such as 'the', 'is' and 'very'.")


def sentiment_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, "From words to a simple score", "Sentiment logic", number)

    add_round_rect(slide, 0.72, 2.06, 3.45, 3.92, fill=PALE_BLUE)
    add_text(slide, "POSITIVE WORDS", 1.08, 2.48, 2.75, 0.28,
             size=9, color=BLUE, bold=True)
    add_text(slide, "excellent\ngreat\nlove\nuseful", 1.08, 3.05, 2.75, 1.72,
             size=20, color=NAVY, bold=True)

    add_round_rect(slide, 4.48, 2.06, 3.45, 3.92, fill=PALE_CORAL)
    add_text(slide, "NEGATIVE WORDS", 4.84, 2.48, 2.75, 0.28,
             size=9, color=CORAL, bold=True)
    add_text(slide, "poor\nbroken\nhate\nterrible", 4.84, 3.05, 2.75, 1.72,
             size=20, color=NAVY, bold=True)

    add_round_rect(slide, 8.24, 2.06, 4.33, 1.72, fill=NAVY, line=NAVY)
    add_text(slide, "SENTIMENT SCORE", 8.60, 2.38, 3.6, 0.25,
             size=9, color=CYAN, bold=True)
    add_text(slide, "positive − negative", 8.60, 2.86, 3.5, 0.42,
             size=18, color=WHITE, bold=True)

    add_round_rect(slide, 8.24, 4.10, 4.33, 1.88, fill=WHITE)
    add_text(slide, "> 0  Positive", 8.60, 4.38, 3.55, 0.28,
             size=14, color=NAVY, bold=True)
    add_text(slide, "< 0  Negative", 8.60, 4.82, 3.55, 0.28,
             size=14, color=NAVY, bold=True)
    add_text(slide, "= 0  Neutral", 8.60, 5.26, 3.55, 0.28,
             size=14, color=NAVY, bold=True)
    set_notes(slide,
              "Say: We use a word list instead of a machine-learning model. Each positive word adds one point "
              "and each negative word removes one point. The final number decides whether the review is positive, negative or neutral.")


def mismatch_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, "A mismatch is a useful warning", "Rating vs. sentiment", number)

    add_round_rect(slide, 0.72, 2.05, 5.6, 4.25, fill=NAVY, line=NAVY)
    add_text(slide, "WHEN IS IT A MISMATCH?", 1.12, 2.48, 4.8, 0.28,
             size=10, color=CYAN, bold=True)
    add_text(slide, "Rating 4–5\n+ Negative words", 1.12, 3.05, 2.2, 1.05,
             size=22, color=WHITE, bold=True)
    add_text(slide, "OR", 3.42, 3.30, 0.62, 0.30,
             size=12, color=GOLD, bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, "Rating 1–2\n+ Positive words", 4.05, 3.05, 1.95, 1.05,
             size=22, color=WHITE, bold=True)
    add_round_rect(slide, 1.12, 5.18, 4.80, 0.58, fill=BLUE, line=BLUE)
    add_text(slide, "Example: 5-star rating + ‘poor quality’",
             1.32, 5.36, 4.40, 0.22, size=13, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

    add_round_rect(slide, 6.62, 2.05, 5.95, 4.25, fill=WHITE)
    add_text(slide, "256", 7.05, 2.45, 2.2, 0.75,
             size=42, color=CORAL, bold=True)
    add_text(slide, "mismatches found", 7.05, 3.18, 4.8, 0.32,
             size=16, color=NAVY, bold=True)
    add_text(slide, "256 ÷ 2972 × 100", 7.05, 4.22, 4.8, 0.35,
             size=18, color=MUTED)
    add_text(slide, "8.61%", 7.05, 4.78, 4.8, 0.58,
             size=34, color=BLUE, bold=True)
    add_text(slide, "of valid reviews", 7.05, 5.42, 4.8, 0.28,
             size=14, color=MUTED)
    set_notes(slide,
              "Say: We call a record a mismatch when a high rating contains negative words, or when a low rating contains positive words. "
              "The project found 256 mismatches out of 2972 records, which is 8.61 percent.")


def tools_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, "Python tools used", "Technology", number)

    tools = [
        ("Pandas", "Load, clean and summarize data", BLUE),
        ("NumPy", "Apply sentiment labels quickly", CYAN),
        ("Counter", "Count the top 20 words", CORAL),
        ("Dict + Set", "Store words for fast lookup", GOLD),
        ("Matplotlib", "Draw charts and graphs", BLUE),
        ("CSV / PNG", "Export final results", CYAN),
    ]
    for i, (name, desc, accent) in enumerate(tools):
        row, col = divmod(i, 3)
        x = 0.72 + col * 4.08
        y = 2.05 + row * 2.02
        add_round_rect(slide, x, y, 3.72, 1.66, fill=WHITE)
        add_round_rect(slide, x, y, 0.11, 1.66, fill=accent, line=accent, radius=False)
        add_text(slide, name, x + 0.34, y + 0.32, 3.05, 0.36,
                 size=17, color=NAVY, bold=True)
        add_text(slide, desc, x + 0.34, y + 0.84, 3.05, 0.44,
                 size=13, color=MUTED)
    set_notes(slide,
              "Say: Pandas handles the dataset, NumPy makes calculations efficient, Counter finds frequent words, "
              "and dictionaries and sets provide fast word lookup. Matplotlib creates the charts.")


def chart_slide(prs, number, title, eyebrow, chart, left_stats, takeaway, notes):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, title, eyebrow, number)

    add_round_rect(slide, 0.72, 2.02, 3.10, 4.46, fill=NAVY, line=NAVY)
    for i, (value, label, accent) in enumerate(left_stats):
        y = 2.50 + i * 1.20
        add_text(slide, value, 1.10, y, 2.32, 0.52,
                 size=30, color=accent, bold=True)
        add_text(slide, label, 1.10, y + 0.58, 2.32, 0.35,
                 size=13, color=WHITE)

    add_round_rect(slide, 4.08, 2.02, 8.49, 3.78, fill=WHITE)
    slide.shapes.add_picture(str(chart), Inches(4.30), Inches(2.18),
                             width=Inches(8.05), height=Inches(3.45))
    add_round_rect(slide, 4.08, 5.99, 8.49, 0.49, fill=PALE_BLUE)
    add_text(slide, takeaway, 4.34, 6.14, 7.98, 0.20,
             size=12, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
    set_notes(slide, notes)


def testing_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, "Quality is checked by tests", "Testing", number)

    tests = [
        ("01", "Cleaning", "URLs, emojis and repeated letters"),
        ("02", "Words", "Stop words and tokenization"),
        ("03", "Dates", "Mixed date parsing and validation"),
        ("04", "Sentiment", "Positive, negative and neutral results"),
        ("05", "Mismatch", "High/low rating conflict cases"),
    ]
    for i, (num, title, desc) in enumerate(tests):
        x = 0.72 + i * 2.42
        add_round_rect(slide, x, 2.12, 2.20, 2.28, fill=WHITE)
        add_text(slide, num, x + 0.22, 2.40, 0.55, 0.25,
                 size=11, color=CORAL, bold=True)
        add_text(slide, title, x + 0.22, 2.91, 1.76, 0.36,
                 size=16, color=NAVY, bold=True)
        add_text(slide, desc, x + 0.22, 3.48, 1.76, 0.60,
                 size=12, color=MUTED)

    add_round_rect(slide, 2.12, 5.12, 9.10, 0.88, fill=NAVY, line=NAVY)
    add_text(slide, "python -m unittest discover -s tests -v",
             2.42, 5.41, 8.50, 0.28, size=16, color=WHITE, bold=True,
             align=PP_ALIGN.CENTER)
    set_notes(slide,
              "Say: We tested both the cleaning functions and the analysis logic. These tests check URLs, emojis, repeated letters, dates, sentiment and mismatch cases. "
              "The command runs every test in the tests folder.")


def execution_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = LIGHT
    add_header(slide, "Run, output, deliver", "Execution", number)

    add_round_rect(slide, 0.72, 2.05, 4.05, 4.25, fill=NAVY, line=NAVY)
    add_text(slide, "1  RUN", 1.08, 2.48, 3.35, 0.28,
             size=10, color=CYAN, bold=True)
    add_text(slide, "python main.py", 1.08, 3.05, 3.35, 0.42,
             size=18, color=WHITE, bold=True)
    add_text(slide, "2  EXPORT", 1.08, 4.18, 3.35, 0.28,
             size=10, color=CYAN, bold=True)
    add_text(slide, "cleaned_reviews.csv\n3 PNG charts", 1.08, 4.72, 3.35, 0.85,
             size=17, color=WHITE, bold=True)

    outputs = [
        ("3000", "raw reviews"),
        ("2972", "clean records"),
        ("256", "mismatches"),
        ("8.61%", "mismatch rate"),
    ]
    for i, (value, label) in enumerate(outputs):
        col = i % 2
        row = i // 2
        x = 5.10 + col * 3.74
        y = 2.05 + row * 2.12
        add_round_rect(slide, x, y, 3.43, 1.78, fill=WHITE)
        add_text(slide, value, x + 0.28, y + 0.34, 2.85, 0.52,
                 size=28, color=BLUE if i != 2 else CORAL, bold=True)
        add_text(slide, label, x + 0.28, y + 1.02, 2.85, 0.28,
                 size=13, color=MUTED)
    set_notes(slide,
              "Say: Running main.py executes the complete pipeline. It generates 3000 raw reviews, cleans and validates them, "
              "and exports 2972 clean records plus charts. The key result is 256 mismatches, or 8.61 percent.")


def conclusion_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = NAVY

    add_text(slide, "CONCLUSION", 0.72, 0.72, 3.0, 0.28,
             size=9, color=CYAN, bold=True)
    add_text(slide, "A complete Python\nanalysis workflow", 0.72, 1.28, 7.25, 1.25,
             size=34, color=WHITE, bold=True)
    add_round_rect(slide, 0.72, 2.78, 0.75, 0.07, fill=CORAL, line=CORAL, radius=False)

    add_text(slide, "WHAT WE ACHIEVED", 0.72, 3.32, 3.0, 0.26,
             size=10, color=CYAN, bold=True)
    add_text(slide, "Clean text  •  Find themes  •  Compare ratings\nDetect mismatches  •  Create charts", 0.72, 3.78, 7.2, 0.95,
             size=18, color=WHITE, bold=True)

    add_round_rect(slide, 8.45, 1.05, 4.12, 4.98, fill=WHITE, line=WHITE)
    add_text(slide, "NEXT STEPS", 8.82, 1.48, 3.35, 0.28,
             size=10, color=BLUE, bold=True)
    add_text(slide, "01", 8.82, 2.10, 0.55, 0.28,
             size=11, color=CORAL, bold=True)
    add_text(slide, "Use an ML or transformer model", 9.45, 2.08, 2.62, 0.55,
             size=15, color=NAVY, bold=True)
    add_text(slide, "02", 8.82, 3.42, 0.55, 0.28,
             size=11, color=CORAL, bold=True)
    add_text(slide, "Load real review data through APIs", 9.45, 3.40, 2.62, 0.55,
             size=15, color=NAVY, bold=True)
    add_text(slide, "03", 8.82, 4.74, 0.55, 0.28,
             size=11, color=CORAL, bold=True)
    add_text(slide, "Build an interactive dashboard", 9.45, 4.72, 2.62, 0.55,
             size=15, color=NAVY, bold=True)

    add_text(slide, "Thank you", 0.72, 6.18, 2.8, 0.38,
             size=20, color=WHITE, bold=True)
    add_text(slide, "14", 12.32, 7.03, 0.35, 0.22,
             size=9, color=WHITE, bold=True, align=PP_ALIGN.RIGHT)
    set_notes(slide,
              "Conclusion: The project demonstrates a complete Python data-analysis flow from raw text to useful reports. "
              "It uses simple and interpretable lexicon sentiment. Future improvements are machine-learning sentiment, live data and an interactive dashboard.")


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    title_slide(prs)
    problem_slide(prs, 2)
    objectives_slide(prs, 3)
    dataset_slide(prs, 4)
    architecture_slide(prs, 5)
    cleaning_slide(prs, 6)
    sentiment_slide(prs, 7)
    mismatch_slide(prs, 8)
    tools_slide(prs, 9)
    chart_slide(
        prs, 10, "Star ratings are concentrated at 5",
        "Rating distribution",
        ROOT / "outputs/rating_distribution.png",
        [("3000", "reviews generated", CYAN),
         ("2972", "valid records", WHITE),
         ("5★", "highest volume", GOLD)],
        "Insight: Rating 5 appears most often in the analyzed dataset.",
        "Say: This chart shows how many reviews received each rating from 1 to 5. Rating 5 has the largest bar, "
        "while the chart gives an overview of the whole dataset.",
    )
    chart_slide(
        prs, 11, "Customers repeatedly mention quality",
        "Top 20 frequent words",
        ROOT / "outputs/top_words.png",
        [("20", "frequent words", CYAN),
         ("quality", "top theme", CORAL),
         ("useful", "common positive word", GOLD)],
        "Insight: Customers repeatedly discuss quality, usefulness and product performance.",
        "Say: The chart counts meaningful words after stop words are removed. Quality, useful and product are "
        "among the most common words, helping us understand common themes.",
    )
    chart_slide(
        prs, 12, "Star rating and text can disagree",
        "Rating vs. sentiment",
        ROOT / "outputs/rating_vs_sentiment.png",
        [("256", "mismatches", CORAL),
         ("8.61%", "mismatch rate", GOLD),
         ("3", "sentiment levels", CYAN)],
        "Insight: The scatter plot visually compares rating and calculated sentiment.",
        "Say: This chart compares every record's star rating with its calculated sentiment. It helps us see "
        "that a 5-star rating can occasionally contain negative words.",
    )
    testing_slide(prs, 13)
    execution_slide(prs, 14)
    conclusion_slide(prs, 15)

    prs.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    build()
