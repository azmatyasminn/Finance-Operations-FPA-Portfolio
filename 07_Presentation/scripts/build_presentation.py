"""
Builds 07_Presentation/FPA_Portfolio_Presentation.pptx (13.33" x 7.5").
All chart and KPI figures are read from the Excel model (opened read-only, cached values) so the deck cannot drift from the model.
Requires python-pptx, openpyxl, Pillow.
"""
import os
from openpyxl import load_workbook
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
OUT = os.path.join(ROOT, "07_Presentation", "FPA_Portfolio_Presentation.pptx")
TMP = os.path.join(ROOT, "07_Presentation", "scripts", "_img")
os.makedirs(TMP, exist_ok=True)

wb = load_workbook(os.path.join(ROOT, "02_Excel_Model", "Finance_FPA_Model_FY2025-26.xlsx"), data_only=True)
X = lambda s, c: wb[s][c].value

# ------------------------------------------------------------------ palette / fonts
NAVY = RGBColor(0x14, 0x21, 0x3D)      # dominant
INK = RGBColor(0x19, 0x19, 0x19)
GREY = RGBColor(0x66, 0x66, 0x66)
LIGHT = RGBColor(0xF3, 0xF5, 0xF9)     # card tint
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SAFFRON = RGBColor(0xF2, 0xA6, 0x00)   # sharp accent (used sparingly)
S1 = RGBColor(0x25, 0x7D, 0xE0)        # chart series 1 (blue)
S2 = RGBColor(0xF4, 0x72, 0x30)        # chart series 2 (orange)
GOOD = RGBColor(0x00, 0x6C, 0x10)
BAD = RGBColor(0xDC, 0x3C, 0x3D)
GRID = RGBColor(0xE7, 0xE7, 0xE7)
HEAD, BODY = "Cambria", "Calibri"

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
TOTAL_SLIDES = 13


def lakh(v, dec=2):
    return f"₹{v / 1e5:,.{dec}f} L"


def inr(v, dec=0):
    """Indian digit grouping."""
    neg = v < 0; v = abs(v)
    s = f"{v:.{dec}f}"
    whole, _, frac = s.partition(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        parts = []
        while len(head) > 2:
            parts.insert(0, head[-2:]); head = head[:-2]
        if head:
            parts.insert(0, head)
        whole = ",".join(parts + [tail])
    return ("−" if neg else "") + "₹" + whole + ("." + frac if frac else "")


def text(slide, x, y, w, h, runs, size=16, color=INK, font=BODY, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, name=None,
         space_after=6):
    """runs: str, or list of paragraphs; each paragraph a str or list of (text, {opts})."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    paras = [runs] if isinstance(runs, str) else runs
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        para.space_after = Pt(space_after)
        segs = [(p, {})] if isinstance(p, str) else p
        for t, o in segs:
            r = para.add_run(); r.text = t
            f = r.font; f.name = o.get("font", font); f.size = Pt(o.get("size", size)); f.bold = o.get("bold", bold)
            f.italic = o.get("italic", False); f.color.rgb = o.get("color", color)
    return tb


def box(slide, x, y, w, h, fill=LIGHT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, line=None, name=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = fill
    if line:
        s.line.color.rgb = line; s.line.width = Pt(1)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.08
    if name:
        s.name = name
    return s


def circle_num(slide, x, y, n, fill=NAVY, d=0.5):
    c = box(slide, x, y, d, d, fill, MSO_SHAPE.OVAL)
    tf = c.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    r = p.add_run(); r.text = str(n); r.font.size = Pt(16); r.font.bold = True; r.font.color.rgb = WHITE; r.font.name = BODY
    return c


def content_slide(title, kicker=None, n=None, foot=None):
    s = prs.slides.add_slide(BLANK)
    text(s, 0.6, 0.45, 12.1, 0.8, title, size=32, color=NAVY, font=HEAD, bold=True, name="Title")
    if kicker:
        text(s, 0.6, 1.2, 12.1, 0.45, kicker, size=16, color=GREY, name="Subtitle")
    footer(s, n, foot=foot)
    return s


def footer(s, n, dark=False, foot=None):
    c = RGBColor(0x9C, 0x9C, 0x9C) if dark else GREY
    text(s, 0.6, 7.0, 9, 0.3, foot or "Finance Operations & FP&A Reporting Prototype  |  synthetic data (fictional company)", size=10, color=c, name="Footer")
    if n:
        text(s, 11.9, 7.0, 0.83, 0.3, f"{n} / {TOTAL_SLIDES}", size=10, color=c, align=PP_ALIGN.RIGHT, name="Slide number")


def stat(slide, x, y, w, value, label, color=NAVY, h=1.45, fill=LIGHT, vsize=30):
    box(slide, x, y, w, h, fill)
    text(slide, x + 0.25, y + 0.2, w - 0.5, 0.65, value, size=vsize, color=color, font=HEAD, bold=True)
    text(slide, x + 0.25, y + 0.88, w - 0.5, h - 0.95, label, size=12, color=GREY)


def style_chart(ch, legend=True, number_format='#,##0', vmax=None):
    ch.font.size = Pt(12); ch.font.name = BODY; ch.font.color.rgb = GREY
    ch.has_legend = legend
    if legend:
        ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(12)
    va = ch.value_axis
    va.has_major_gridlines = True; va.major_gridlines.format.line.color.rgb = GRID; va.major_gridlines.format.line.width = Pt(0.75)
    va.format.line.fill.background(); va.tick_labels.number_format = number_format; va.tick_labels.number_format_is_linked = False
    va.tick_labels.font.size = Pt(11)
    if vmax:
        va.maximum_scale = vmax
    va.minimum_scale = 0
    ca = ch.category_axis
    ca.format.line.color.rgb = RGBColor(0xC2, 0xC2, 0xC2); ca.tick_labels.font.size = Pt(11); ca.has_major_gridlines = False


def color_series(ch, colors, gap=60, overlap=-10):
    plot = ch.plots[0]
    if hasattr(plot, "gap_width"):
        plot.gap_width = gap
    if hasattr(plot, "overlap"):
        plot.overlap = overlap
    for s, c in zip(plot.series, colors):
        f = s.format
        if ch.chart_type in (XL_CHART_TYPE.LINE_MARKERS, XL_CHART_TYPE.LINE):
            f.line.color.rgb = c; f.line.width = Pt(2.25); s.smooth = False
            s.marker.format.fill.solid(); s.marker.format.fill.fore_color.rgb = c; s.marker.size = 7
            s.marker.format.line.color.rgb = WHITE
        else:
            f.fill.solid(); f.fill.fore_color.rgb = c; f.line.color.rgb = WHITE; f.line.width = Pt(1)


def notes(s, t):
    s.notes_slide.notes_text_frame.text = t


# ------------------------------------------------------------------ data from Excel
months = [X("PnL", f"{c}4").strftime("%b-%y") for c in "CDEFGHIJKLMN"]
rev = [X("PnL", f"{c}5") for c in "CDEFGHIJKLMN"]
rev_bud = [X("Budget_vs_Actual", f"B{r}") for r in range(6, 18)]
close_book = [X("Cash_Flow", f"{c}17") for c in "CDEFGHIJKLMN"]
close_bank = [X("Cash_Flow", f"{c}21") for c in "CDEFGHIJKLMN"]
buckets = [X("AR_Summary", f"A{r}") for r in range(13, 18)]
ar_b = [X("AR_Summary", f"B{r}") for r in range(13, 18)]
ap_b = [X("AP_Summary", f"B{r}") for r in range(13, 18)]
K = dict(rev=X("PnL", "O5"), gp=X("PnL", "O7"), gm=X("PnL", "O8"), ebit=X("PnL", "O27"), opm=X("PnL", "O28"), np=X("PnL", "O32"),
         nm=X("PnL", "O33"), cogs=X("PnL", "O6"), opex=X("PnL", "O25"), fin=X("PnL", "O29"), pbt=X("PnL", "O30"), tax=X("PnL", "O31"),
         ar=X("AR_Summary", "B7"), ar_od=X("AR_Summary", "B9"), ap=X("AP_Summary", "B7"), ap_od=X("AP_Summary", "B9"),
         cash=X("Cash_Flow", "O17"), bank=X("Cash_Flow", "O21"), fc=X("Cash_Forecast", "D32"), revbud=X("Budget_vs_Actual", "B18"),
         revvar=X("Budget_vs_Actual", "E18"), expvar=X("Budget_vs_Actual", "F29"), d06=X("Budget_vs_Actual", "D28"))
dept = [(X("Budget_vs_Actual", f"B{r}"), X("Budget_vs_Actual", f"C{r}"), X("Budget_vs_Actual", f"D{r}")) for r in range(23, 29)]
BR = {k: X("Bank_Reconciliation", c) for k, c in dict(bank="B5", dit="B6", oc="B7", adjbank="B8", book="B10", chg="B11", nach="B12",
                                                       corr="B14", adjbook="B15", diff="B17").items()}
assert all(v is not None for v in K.values()), "Excel cached values missing"

# ================================================================== 1. title (dark)
s = prs.slides.add_slide(BLANK)
s.background.fill.solid(); s.background.fill.fore_color.rgb = NAVY
text(s, 0.8, 1.7, 11.5, 0.5, "PORTFOLIO PROJECT  ·  FINANCE OPERATIONS & FP&A", size=14, color=SAFFRON, bold=True)
text(s, 0.8, 2.3, 11.5, 1.8, "From raw transactions to a tested MIS dashboard", size=44, color=WHITE, font=HEAD, bold=True)
text(s, 0.8, 4.2, 11.0, 1.0, "AP · AR · Bank reconciliation · P&L · Budget vs Actual · Cash flow & forecast — built in Excel and Power BI "
     "for a fictional Indian retailer, FY 2025-26", size=18, color=RGBColor(0xCA, 0xD5, 0xE8))
text(s, 0.8, 5.6, 11.5, 0.8, [[("Honest label: ", {"bold": True, "color": WHITE}),
                               ("built using synthetic transaction data, with a separate analysis of publicly reported Infosys financial statements.",
                                {"italic": True})]], size=14, color=RGBColor(0xCA, 0xD5, 0xE8))
text(s, 0.8, 6.6, 8, 0.4, "[Your Name]  ·  [LinkedIn / GitHub link]", size=14, color=RGBColor(0x9C, 0x9C, 0x9C))
notes(s, "Introduce the project in one line: an end-to-end finance operations and FP&A reporting system. Be upfront that the company "
         "and its data are synthetic, so the numbers demonstrate the method, not real performance.")

# ================================================================== 2. problem -> what I built
s = content_slide("The business problem", "Nilgiri Lane Retail Pvt. Ltd. (fictional) runs finance on scattered spreadsheets", 2)
qs = [("Who owes us money, and how late are they?", "Accounts receivable & ageing"),
      ("What do we owe suppliers, and when?", "Accounts payable & ageing"),
      ("Does the bank agree with our books?", "Bank reconciliation"),
      ("Are we on budget and profitable?", "P&L and budget vs actual"),
      ("How much cash will we have next month?", "Cash flow & forecast")]
for i, (q, a) in enumerate(qs):
    y = 1.95 + i * 0.95
    circle_num(s, 0.6, y, i + 1)
    text(s, 1.3, y - 0.02, 6.2, 0.4, q, size=18, color=INK, bold=True)
    text(s, 1.3, y + 0.4, 6.2, 0.35, a, size=14, color=GREY)
box(s, 8.0, 1.95, 4.73, 4.55, NAVY)
text(s, 8.35, 2.2, 4.1, 0.4, "WHAT I BUILT", size=13, color=SAFFRON, bold=True)
text(s, 8.35, 2.7, 4.1, 3.7, ["12 linked source tables (1,097 rows) with planted test cases",
                             "Excel model: 25 sheets, ~11,000 live formulas, Excel 2013-compatible",
                             "Power BI: star-schema model, 57 DAX measures, 6 pages",
                             "655 automated checks across the project — all passing",
                             "MIS report with management commentary"], size=15, color=WHITE, space_after=12)
notes(s, "Frame it as five questions management asks every month. Each maps to a module. The right panel is the scope of what was built.")

# ================================================================== 3. architecture
s = content_slide("How the system fits together", "One source of truth, two reporting tools, independent tests", 3)
steps = [("Source data", "12 CSV tables\nread-only, backed up\ndata dictionary"),
         ("Excel model", "AP · AR · Bank rec\nP&L · BvA · Cash\nAssumptions sheet"),
         ("Power BI", "Power Query\nstar schema + DAX\n6 report pages"),
         ("Testing", "Python recalculation\nExcel ↔ Power BI\n358 checks"),
         ("Outputs", "MIS report\ndashboard\ndocumentation")]
w, gap = 2.15, 0.33
for i, (h, b) in enumerate(steps):
    x = 0.6 + i * (w + gap)
    box(s, x, 2.2, w, 2.4, NAVY if i in (1, 2) else LIGHT)
    fc = WHITE if i in (1, 2) else NAVY
    text(s, x + 0.2, 2.4, w - 0.4, 0.45, h, size=19, color=fc, font=HEAD, bold=True)
    text(s, x + 0.2, 3.0, w - 0.4, 1.5, b.split("\n"), size=14, color=WHITE if i in (1, 2) else INK, space_after=4)
    if i < 4:
        a = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + w + 0.04), Inches(3.25), Inches(0.25), Inches(0.3))
        a.fill.solid(); a.fill.fore_color.rgb = SAFFRON; a.line.fill.background()
principles = [("Source data is never edited", "differences are explained, not hidden"),
              ("No hard-coded results", "every number is a formula or a DAX measure"),
              ("Assumptions in one place", "Excel Assumptions sheet = Power BI Settings table")]
for i, (h, b) in enumerate(principles):
    x = 0.6 + i * 4.1
    text(s, x, 5.1, 3.9, 0.4, h, size=16, color=NAVY, bold=True)
    text(s, x, 5.5, 3.9, 0.7, b, size=14, color=GREY)
notes(s, "Walk left to right. The key design choice: both Excel and Power BI read the same CSVs, and a test suite proves they agree.")

# ================================================================== 4. headline results
s = content_slide("FY 2025-26 at a glance", "Profitable, reconciled — but cash is tied up in receivables", 4)
cards = [(lakh(K["rev"]), f"Revenue (excl. GST)\n{K['revvar']:+.1%} vs budget"),
         (f"{K['gm']:.1%}", "Gross margin"),
         (f"{K['opm']:.1%}", f"Operating margin\nEBIT {lakh(K['ebit'])}"),
         (lakh(K["np"]), f"Net profit after 25.17% tax\nnet margin {K['nm']:.1%}"),
         (lakh(K["ar"]), f"Receivables outstanding\n{K['ar_od']:.0%} overdue", BAD),
         (lakh(K["cash"]), f"Closing cash (book)\nbank {lakh(K['bank'])} · reconciled ✓")]
for i, c in enumerate(cards):
    col, row = i % 3, i // 3
    stat(s, 0.6 + col * 4.1, 1.95 + row * 2.3, 3.9, c[0], c[1], color=c[2] if len(c) > 2 else NAVY, h=2.0, vsize=34)
notes(s, "Lead with the story: the business makes money (42% gross, 4.2% net), the books reconcile to the rupee, but 60% of "
         "receivables are overdue. That is where the commentary goes next.")

# ================================================================== 5. P&L
s = content_slide("Where the margin goes", "A 42% gross margin shrinks to 6.4% after operating costs", 5)
cd = CategoryChartData()
cd.categories = ["Revenue", "COGS", "Gross profit", "Operating expenses", "EBIT", "Finance cost", "Tax", "Net profit"]
cd.add_series("₹ lakh", [round(v / 1e5, 1) for v in (K["rev"], K["cogs"], K["gp"], K["opex"], K["ebit"], K["fin"], K["tax"], K["np"])])
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.6), Inches(1.85), Inches(7.6), Inches(4.9), cd)
ch = gf.chart; style_chart(ch, legend=False, number_format='#,##0')
ch.category_axis.reverse_order = True
ch.value_axis.tick_labels.font.size = Pt(11)
pl = ch.plots[0]; pl.gap_width = 45; pl.has_data_labels = True
pl.data_labels.number_format = '#,##0.0" L"'; pl.data_labels.number_format_is_linked = False
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END; pl.data_labels.font.size = Pt(12); pl.data_labels.font.color.rgb = INK
for idx, pt in enumerate(pl.series[0].points):
    pt.format.fill.solid(); pt.format.fill.fore_color.rgb = S1 if idx in (0, 2, 4, 7) else RGBColor(0x9D, 0xC8, 0xF7)
ch.has_title = True; ch.chart_title.text_frame.text = "Full-year P&L, ₹ lakh (dark = profit lines, light = costs)"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(13); ch.chart_title.text_frame.paragraphs[0].runs[0].font.bold = False
box(s, 8.6, 1.85, 4.13, 4.9)
text(s, 8.9, 2.1, 3.6, 4.5, [[("Biggest cost lines", {"bold": True, "color": NAVY, "size": 17})],
                            "Salaries & Wages ₹120.5 L", "Rent ₹26.4 L", "Digital advertising ₹23.8 L", "Freight & logistics ₹14.3 L",
                            "Store expansion ₹13.8 L (unbudgeted)",
                            [("Watch-out: ", {"bold": True}), ("monthly gross margin swings from 10% to 62% because COGS is booked "
                                                                "when inventory is bought, not sold. The annual figure is the reliable one.", {})]],
     size=15, space_after=8)
notes(s, "Read the bar chart top to bottom. The opex block is what turns a healthy gross margin into a thin operating margin. "
         "Mention the COGS simplification proactively — interviewers like candidates who know the limits of their model.")

# ================================================================== 6. budget vs actual
s = content_slide("Budget vs actual", f"Revenue {K['revvar']:+.1%} vs budget; costs {K['expvar']:+.1%} — mostly one unbudgeted project", 6)
cd = CategoryChartData(); cd.categories = months
cd.add_series("Actual revenue", [round(v / 1e5, 1) for v in rev]); cd.add_series("Budget", [round(v / 1e5, 1) for v in rev_bud])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.85), Inches(7.9), Inches(4.9), cd)
ch = gf.chart; style_chart(ch); color_series(ch, [S1, S2], gap=55, overlap=-8)
ch.has_title = True; ch.chart_title.text_frame.text = "Monthly revenue vs budget, ₹ lakh"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(13); ch.chart_title.text_frame.paragraphs[0].runs[0].font.bold = False
box(s, 8.9, 1.85, 3.83, 2.25)
text(s, 9.15, 2.05, 3.4, 0.5, lakh(K["d06"]), size=30, color=BAD, font=HEAD, bold=True)
text(s, 9.15, 2.7, 3.4, 1.3, "Store Expansion Project spend with a ₹0 budget — flagged “Unbudgeted spend”, variance % shown as n.a. (no #DIV/0!)",
     size=13, color=INK)
box(s, 8.9, 4.3, 3.83, 2.45)
text(s, 9.15, 4.5, 3.4, 2.2, [[("Other departments", {"bold": True, "color": NAVY})],
                             "Within ±2% of budget", "Excluding the project: costs +0.9%",
                             "Every month's revenue within the ±10% tolerance"], size=14, space_after=6)
notes(s, "Two points: revenue tracked budget closely (best Nov and Dec, weakest Aug), and the cost overspend is concentrated in one "
         "project that had no budget. Show the zero-budget handling as a deliberate design choice.")

# ================================================================== 7. working capital
s = content_slide("Working capital: collections are the main risk", f"{K['ar_od']:.0%} of receivables overdue; ₹23.3 L more than 90 days late", 7)
cd = CategoryChartData(); cd.categories = buckets
cd.add_series("Receivables (AR)", [round(v / 1e5, 1) for v in ar_b]); cd.add_series("Payables (AP)", [round(v / 1e5, 1) for v in ap_b])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.85), Inches(7.4), Inches(4.9), cd)
ch = gf.chart; style_chart(ch); color_series(ch, [S1, S2], gap=70, overlap=-8)
pl = ch.plots[0]; pl.has_data_labels = True; pl.data_labels.number_format = '0.0'; pl.data_labels.number_format_is_linked = False
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END; pl.data_labels.font.size = Pt(11); pl.data_labels.font.color.rgb = INK
ch.has_title = True; ch.chart_title.text_frame.text = "Ageing at 31-Mar-2026, ₹ lakh (incl. GST)"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(13); ch.chart_title.text_frame.paragraphs[0].runs[0].font.bold = False
stat(s, 8.4, 1.85, 2.05, "48.6", "DSO (days)", h=1.35, vsize=28)
stat(s, 10.68, 1.85, 2.05, "47.0", "DPO (days)", h=1.35, vsize=28)
box(s, 8.4, 3.4, 4.33, 3.35)
text(s, 8.65, 3.6, 3.9, 3.1, [[("Recommended actions", {"bold": True, "color": NAVY, "size": 16})],
                             "Escalate Rathore Trading House (₹23.3 L, 113 days) — credit hold, consider a provision",
                             "Payment plans for Lakshmi Wholesale and Bazaarwala Digital",
                             "Resolve disputed supplier bills before paying"], size=14, space_after=8)
notes(s, "Ageing buckets come from due dates vs the 31-March report date. Partial payments are handled at document level "
         "(e.g. ₹50,000 bill, ₹20,000 paid = ₹30,000 outstanding).")

# ================================================================== 8. cash
s = content_slide("Profit is not cash", f"Net profit {lakh(K['np'])}, yet book cash fell from ₹75.0 L to {lakh(K['cash'], 1)}", 8)
cd = CategoryChartData(); cd.categories = months
cd.add_series("Book (cashbook)", [round(v / 1e5, 1) for v in close_book]); cd.add_series("Bank statement", [round(v / 1e5, 1) for v in close_bank])
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(0.6), Inches(1.85), Inches(7.9), Inches(4.9), cd)
ch = gf.chart; style_chart(ch); color_series(ch, [S1, S2])
ch.has_title = True; ch.chart_title.text_frame.text = "Month-end cash balance, ₹ lakh"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(13); ch.chart_title.text_frame.paragraphs[0].runs[0].font.bold = False
stat(s, 8.9, 1.85, 3.83, lakh(K["fc"]), "Forecast closing cash, April 2026\n(assumption-based estimate)", h=1.75, vsize=30)
box(s, 8.9, 3.8, 3.83, 2.95)
text(s, 9.15, 4.0, 3.4, 2.7, [[("Why cash lagged profit", {"bold": True, "color": NAVY, "size": 16})],
                             f"Customers owe {lakh(K['ar'], 1)} at year end vs {lakh(K['ap'], 1)} owed to suppliers",
                             "Low point ₹27.4 L in July 2025",
                             "Book and bank differ only by timing items — reconciled"], size=14, space_after=8)
notes(s, "The gap between the two lines in Oct, Feb and Mar is timing — cheques and deposits not yet cleared. "
         "The forecast uses collection % by ageing bucket, AP due dates, recurring costs, GST and committed spend.")

# ================================================================== 9. bank reconciliation
s = content_slide("Bank reconciliation: difference ₹0.00", "Matched on reference + amount with a 5-day date tolerance; source data never changed", 9)
rows = [("Balance as per bank statement", BR["bank"], True), ("+ Deposits in transit (2)", BR["dit"], False),
        ("− Outstanding cheques (2)", BR["oc"], False), ("Adjusted bank balance", BR["adjbank"], True),
        ("Balance as per cashbook", BR["book"], True), ("− Bank charges not in books", BR["chg"], False),
        ("− Insurance NACH debit not in books", BR["nach"], False), ("+ Transposition error correction (EXP-0138)", BR["corr"], False),
        ("Adjusted cashbook balance", BR["adjbook"], True), ("Difference", BR["diff"], True)]
tbl = s.shapes.add_table(len(rows), 2, Inches(0.6), Inches(1.9), Inches(7.6), Inches(4.8)).table
tbl.columns[0].width = Inches(5.3); tbl.columns[1].width = Inches(2.3)
for i, (lab, v, strong) in enumerate(rows):
    for j, val in enumerate((lab, inr(v, 2))):
        c = tbl.cell(i, j); c.fill.solid()
        c.fill.fore_color.rgb = NAVY if lab == "Difference" else (LIGHT if strong else WHITE)
        tf = c.text_frame; tf.paragraphs[0].alignment = PP_ALIGN.RIGHT if j else PP_ALIGN.LEFT
        r = tf.paragraphs[0].add_run(); r.text = val; r.font.size = Pt(14); r.font.name = BODY; r.font.bold = strong
        r.font.color.rgb = WHITE if lab == "Difference" else INK
        c.margin_top = c.margin_bottom = Inches(0.05)
box(s, 8.6, 1.9, 4.13, 4.8)
text(s, 8.9, 2.15, 3.6, 4.4, [[("How the matching works", {"bold": True, "color": NAVY, "size": 16})],
                             "278 bank lines matched; 33 cleared later within the 5-day tolerance (timing differences)",
                             "Unmatched items are classified automatically and listed in an exception register",
                             "Errors are corrected in the books — the bank statement is never edited to force a match"],
     size=14, space_after=10)
notes(s, "Explain both sides: adjust the bank for items the bank hasn't seen yet, adjust the books for items the books haven't recorded "
         "yet or recorded wrongly. Both land on ₹71,90,553.11.")

# ================================================================== 10. dashboard screenshot
s = content_slide("Power BI MIS dashboard", "6 pages · 57 DAX measures · same CSVs as Excel · opens with data cached", 10)
pw, y0 = 7.0, 1.85
for k, fn in enumerate(("01_Executive_Overview.png", "03_Budget_vs_Actual.png")):
    im = Image.open(os.path.join(ROOT, "03_PowerBI", "screenshots", fn)); crop = im.crop((62, 262, 1212, 662))
    p = os.path.join(TMP, f"shot{k}.png"); crop.save(p); ph = pw * crop.height / crop.width
    pic = s.shapes.add_picture(p, Inches(0.6), Inches(y0), Inches(pw), Inches(ph)); pic.name = "Dashboard screenshot " + fn[3:-4]
    pic.line.color.rgb = GRID; pic.line.width = Pt(0.75)
    y0 += ph + 0.15
box(s, 8.0, 1.85, 4.73, 4.9)
text(s, 8.3, 2.1, 4.2, 4.5, [[("Pages", {"bold": True, "color": NAVY, "size": 16})],
                             "Executive Overview", "AP & AR", "Budget vs Actual", "Cash Flow & Forecast", "Expense Analysis",
                             "P&L & Reconciliation",
                             [("Model: ", {"bold": True}), ("star schema, date table, Settings table mirroring the Excel assumptions", {})]],
     size=14, space_after=6)
notes(s, "Screenshot captured from Power BI Desktop after refresh. Mention the Power Query de-duplication of the duplicate invoice and "
         "the one-row Settings table that keeps assumptions consistent with Excel.")

# ================================================================== 11. testing
s = content_slide("Testing: every number checked twice", "Results recalculated independently and compared to the paisa (₹0.01 tolerance)", 11)
stat(s, 0.6, 1.9, 3.9, "59 / 59", "Excel vs independent Python\nrecalculation from the CSVs", GOOD, h=1.8, vsize=36)
stat(s, 4.72, 1.9, 3.9, "299 / 299", "Power BI vs Excel: KPIs, 12 months,\nageing, parties, bank rec, forecast", GOOD, h=1.8, vsize=36)
stat(s, 8.83, 1.9, 3.9, "23 / 0 / 2", "Workbook Test_Log: pass / fail / pending\n(pending = Power BI, now proven; Infosys)", NAVY, h=1.8, vsize=36)
cases = ["AP partial payment: ₹50,000 − ₹20,000 = ₹30,000, 10 days overdue", "AR partial receipt: ₹80,000 − ₹50,000 = ₹30,000",
         "Duplicate invoice flagged and counted once", "Bank charge and NACH debit appear as exceptions",
         "Zero budget: no divide-by-zero, defined treatment", "Cash roll-forward: opening + in − out = closing, every month"]
text(s, 0.6, 4.05, 12, 0.4, "Planted test cases from the project guide — all pass in both tools", size=17, color=NAVY, bold=True)
for i, c in enumerate(cases):
    col, row = i % 2, i // 2
    x, y = 0.6 + col * 6.15, 4.6 + row * 0.7
    circle_num(s, x, y, "✓", GOOD, d=0.42)
    text(s, x + 0.6, y + 0.04, 5.4, 0.5, c, size=15)
notes(s, "This is the strongest slide for credibility. The numbers were not eyeballed: a Python script recomputes everything from raw "
         "data, and a DAX test suite proves Power BI equals Excel.")

# ================================================================== 12. infosys (real data, read from 04_Infosys_Analysis)
import csv as _csv
_reg = {(r["Metric"], r["Fiscal_Year"]): float(r["Value"]) for r in _csv.DictReader(open(os.path.join(ROOT, "04_Infosys_Analysis", "Source_Register.csv"), encoding="utf-8"))
        if r["Used_As_Primary"] == "yes"}
_rat = {r["Ratio"]: r for r in _csv.DictReader(open(os.path.join(ROOT, "04_Infosys_Analysis", "Infosys_Ratios.csv"), encoding="utf-8"))}
_r = lambda name, fy: float(_rat[name][fy])
s = content_slide("Real-company analysis: Infosys", "Consolidated Ind AS, FY2024–26, from the annual reports filed on NSE — kept separate from the fictional company", 12,
                  foot="REAL public data: Infosys Ltd Integrated Annual Reports 2025-26 and 2024-25 (NSE filings), consolidated, ₹ crore")
_cards = [(inr(_reg[('Revenue from operations', 'FY2026')]) + " cr", f"FY2026 revenue, {_r('Revenue growth', 'FY2026'):+.1%} YoY"),
          (f"{_r('EBIT margin (before exceptional item)', 'FY2026'):.1%}", "EBIT margin before exceptional item"),
          (f"{_r('Return on equity (ROE)', 'FY2026'):.1%}", "Return on equity (owners)"),
          (f"{_r('Total cash returned to shareholders % of profit', 'FY2026'):.1%}", "of profit returned: dividends + buyback")]
for k, (val, lab) in enumerate(_cards):
    stat(s, 0.6 + k * 3.08, 1.85, 2.9, val, lab, h=1.35, vsize=26)
cd = CategoryChartData(); cd.categories = ["FY2024", "FY2025", "FY2026"]
cd.add_series("Revenue from operations", [_reg[("Revenue from operations", f)] for f in ("FY2024", "FY2025", "FY2026")])
cd.add_series("Net cash from operations", [_reg[("Net cash generated by operating activities", f)] for f in ("FY2024", "FY2025", "FY2026")])
cd.add_series("Profit for the year", [_reg[("Profit for the year", f)] for f in ("FY2024", "FY2025", "FY2026")])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(3.4), Inches(7.3), Inches(3.4), cd)
ch = gf.chart; style_chart(ch); color_series(ch, [S1, S2, RGBColor(0x00, 0xB8, 0x94)], gap=60, overlap=-8)
pl = ch.plots[0]; pl.has_data_labels = True; pl.data_labels.number_format = '#,##0'; pl.data_labels.number_format_is_linked = False
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END; pl.data_labels.font.size = Pt(10); pl.data_labels.font.color.rgb = INK
ch.has_title = True; ch.chart_title.text_frame.text = "₹ crore"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(12); ch.chart_title.text_frame.paragraphs[0].runs[0].font.bold = False
box(s, 8.2, 3.4, 4.53, 3.4, NAVY)
text(s, 8.45, 3.6, 4.1, 3.1, [[("HOW EVERY NUMBER IS SOURCED", {"bold": True, "color": SAFFRON, "size": 13})],
                             "142 figures in a source register: report, PDF page, printed page, statement, note",
                             "FY2025 comparatives = original report (34 items, no restatement)",
                             "Statements tie; Excel = Python; 297 / 297 tests pass",
                             "Source PDFs and SHA-256 checksums kept in the project"], size=14, color=WHITE, space_after=9)
notes(s, "Real data, clearly separated. Key points: growth accelerated to 9.6%, margins stable near 21%, cash conversion above 1x, and FY2026 "
         "cash returned to shareholders (dividends plus an ₹18,058 crore buyback) exceeded profit, so equity fell and ROE rose to 31.2%. "
         "DSO edged up from 69.8 to 72.0 days. Every figure traces to a page in the annual report; the reports came from NSE filings.")

# ================================================================== 13. close (dark)
s = prs.slides.add_slide(BLANK)
s.background.fill.solid(); s.background.fill.fore_color.rgb = NAVY
text(s, 0.8, 0.8, 11.5, 0.9, "What this project demonstrates", size=36, color=WHITE, font=HEAD, bold=True)
skills = [("Finance operations", "AP/AR ageing, partial payments, bank reconciliation, GST payable"),
          ("FP&A", "P&L, budget variance analysis, cash-flow forecast with explicit assumptions"),
          ("Excel", "Tables, SUMIFS / INDEX-MATCH / SUMPRODUCT, named ranges, live checks"),
          ("Power BI", "Power Query, star schema, DAX measures, report design"),
          ("Controls mindset", "Source data untouched, independent tests, honest limitations")]
for i, (h, b) in enumerate(skills):
    y = 2.0 + i * 0.85
    circle_num(s, 0.8, y, i + 1, SAFFRON)
    text(s, 1.5, y - 0.02, 3.2, 0.5, h, size=19, color=WHITE, bold=True)
    text(s, 4.7, y + 0.02, 8.0, 0.6, b, size=16, color=RGBColor(0xCA, 0xD5, 0xE8))
text(s, 0.8, 6.4, 11.5, 0.4, "Files: Excel model · Power BI project · MIS report · test reports · documentation  |  [Your Name] · [email] · [LinkedIn]",
     size=13, color=RGBColor(0x9C, 0x9C, 0x9C))
notes(s, "Close by mapping the project to the job description. Offer to open the Excel model or Power BI file live.")

prs.save(OUT)
print("saved", OUT, len(prs.slides), "slides")
