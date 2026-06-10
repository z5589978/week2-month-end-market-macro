"""Build the Australian macroeconomy assessment report (.docx)."""

from __future__ import annotations

import sys
from pathlib import Path

_anchor = Path(__file__).resolve() if "__file__" in dir() else Path.cwd().resolve()
REPO_ROOT = next(
    (p for p in [_anchor, *_anchor.parents] if (p / "fintools").is_dir()),
    Path.cwd(),
)
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import pandas as pd
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

SCRATCH    = Path(__file__).resolve().parent
DATA_DIR   = SCRATCH / "data"
FIG_DIR    = SCRATCH / "figures"
OUT_DOCX   = SCRATCH / "australia_macro_assessment.docx"

# ── load panels ───────────────────────────────────────────────────────────────
ref  = pd.read_parquet(DATA_DIR / "australia_macro_reference_panel.parquet")
feat = pd.read_parquet(DATA_DIR / "australia_macro_feature_panel.parquet")

# ── figure paths ──────────────────────────────────────────────────────────────
FIGS = {
    "core_multiples":   FIG_DIR / "week2_australia_macro_story_core_small_multiples.png",
    "tightening":       FIG_DIR / "week2_australia_macro_story_tightening_episode.png",
    "inflation":        FIG_DIR / "week2_australia_macro_story_inflation_transition.png",
    "labour":           FIG_DIR / "week2_australia_macro_story_labour_tightness.png",
    "dec_comparison":   FIG_DIR / "week2_australia_macro_story_dec2000_vs_dec2025.png",
    "wage_phillips":    FIG_DIR / "week2_australia_macro_story_wage_phillips_curve.png",
    "okun":             FIG_DIR / "week2_australia_macro_story_okuns_law.png",
    "beveridge":        FIG_DIR / "week2_australia_macro_story_beveridge_curve.png",
    "commodity_twi":    FIG_DIR / "week2_australia_macro_story_commodity_twi_scatter.png",
}

# ── colour palette ────────────────────────────────────────────────────────────
MAROON   = RGBColor(0x99, 0x0F, 0x3D)
CHARCOAL = RGBColor(0x26, 0x2A, 0x33)
MUTED    = RGBColor(0x6B, 0x62, 0x5C)
BLUE     = RGBColor(0x0F, 0x54, 0x99)

FULL = Inches(6.27)
FULL_TALL = Inches(6.27)

# ── document helpers ──────────────────────────────────────────────────────────
doc = Document()
for section in doc.sections:
    section.left_margin   = Inches(1.0)
    section.right_margin  = Inches(1.0)
    section.top_margin    = Inches(0.75)
    section.bottom_margin = Inches(0.75)


def h0(text):
    p = doc.add_heading(text, level=0)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for r in p.runs:
        r.font.color.rgb = CHARCOAL
        r.font.size = Pt(20)


def h1(text):
    p = doc.add_heading(text, level=1)
    for r in p.runs:
        r.font.color.rgb = MAROON
        r.font.size = Pt(13)


def h2(text):
    doc.add_heading(text, level=2)


def body(text):
    p = doc.add_paragraph(text, style="Normal")
    p.paragraph_format.space_after = Pt(6)


def caption(text):
    p = doc.add_paragraph(text, style="Normal")
    p.paragraph_format.left_indent = Inches(0.1)
    for r in p.runs:
        r.italic = True
        r.font.size = Pt(9)
        r.font.color.rgb = MUTED
    p.paragraph_format.space_after = Pt(10)


def figure(key, width, cap):
    path = FIGS[key]
    if path.exists():
        doc.add_picture(str(path), width=width)
    caption(cap)


def table(headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        c.text = h
        for r in c.paragraphs[0].runs:
            r.bold = True
            r.font.size = Pt(9)
    for rv in rows:
        row = t.add_row().cells
        for i, v in enumerate(rv):
            row[i].text = str(v)
            for r in row[i].paragraphs[0].runs:
                r.font.size = Pt(9)
    doc.add_paragraph()


def bullet(text, bold_prefix=""):
    p = doc.add_paragraph(style="List Bullet")
    if bold_prefix:
        rb = p.add_run(bold_prefix + " ")
        rb.bold = True
        rb.font.size = Pt(10)
    p.add_run(text).font.size = Pt(10)


# =============================================================================
# TITLE PAGE
# =============================================================================
h0("The Australian Macroeconomy")
p = doc.add_paragraph("An Assessment of Current Conditions", style="Normal")
p.runs[0].font.size = Pt(14)
p.runs[0].font.color.rgb = MAROON
doc.add_paragraph(
    "Source: Reserve Bank of Australia statistical tables  ·  "
    "Reference endpoint: December 2025  ·  FINS 2026",
    style="Normal",
).runs[0].font.color.rgb = MUTED
doc.add_paragraph()

# =============================================================================
# EXECUTIVE SUMMARY
# =============================================================================
h1("Executive Summary")
body(
    "Australia entered 2025 in a rare macro configuration: inflation falling but not yet "
    "anchored, labour markets still historically tight, and an easing cycle underway that "
    "began in February 2025 after the most aggressive tightening phase in a generation. "
    "By December 2025, the cash rate stood at 3.60%, headline CPI inflation had risen to "
    "3.6% year-ended after briefly touching the top of the RBA's 2–3% target band in mid-2025, "
    "and the unemployment rate remained contained at 4.1%. GDP growth recovered from a "
    "per-capita recession in 2023–2024 to 2.5% year-ended by December 2025. "
    "Wages growth at 3.4% year-ended is running ahead of its pre-pandemic norm but has "
    "moderated from its 2024 peak. The external sector shows a strengthening trade-weighted "
    "index and commodity prices that recovered in H2 2025 after a mid-year pullback."
)
body(
    "The central challenge for the RBA is that the last mile of disinflation has stalled. "
    "Trimmed mean inflation at 3.4% remains above the 2.5% midpoint target. The RBA must "
    "weigh the risk of re-acceleration against the cost of holding rates too long in an "
    "economy where per-capita output has only recently returned to trend."
)
doc.add_paragraph()

# =============================================================================
# FIGURE 1 — LONG-RUN OVERVIEW
# =============================================================================
h1("1  Long-Run Overview: 2000 to December 2025")
body(
    "Figure 1 places current conditions in a 25-year context. Across the eight core "
    "macro series, three structural shifts stand out. First, the pandemic-era shock and "
    "the subsequent tightening cycle are the most acute macro episode Australia has "
    "experienced since the early 1990s recession. Second, the unemployment rate in "
    "2025 is materially lower than at the turn of the century, reflecting structural "
    "improvements in labour-market matching and sustained demand growth. Third, the "
    "cash rate at 3.60% in December 2025 sits well below the double-digit rates of "
    "the 1990s but above the emergency near-zero settings of 2020–2021."
)
figure("core_multiples", FULL_TALL,
    "Figure 1. Australia: core macroeconomic indicators, 2000–2025. "
    "Each panel uses the unit that best answers its economic question: rates and ratios "
    "in per cent, output in year-ended growth, exchange rate as an index level. "
    "Source: Reserve Bank of Australia statistical tables.")
doc.add_paragraph()

# =============================================================================
# FIGURE 2 — DEC 2000 vs DEC 2025 ENDPOINT COMPARISON
# =============================================================================
h1("2  A Quarter-Century of Change: December 2000 Versus December 2025")
body(
    "Table 1 and Figure 2 compare the common December 2000 and December 2025 reference "
    "dates across eight key series. This comparison is deliberately frozen at a common "
    "endpoint to avoid the mixed-frequency artefacts that arise when different series "
    "are compared at their most recent individual observations."
)
table(
    ["Series", "Dec 2000", "Dec 2025", "Direction", "Units"],
    [
        ["Unemployment rate",         "6.4",  "4.1",   "↓ tighter",    "%"],
        ["Headline CPI inflation",    "5.8",  "3.6",   "↓ lower",      "%"],
        ["Wage Price Index growth",   "3.5",  "3.4",   "≈ unchanged",  "%"],
        ["Real GDP growth",           "3.3",  "2.5",   "↓ moderate",   "%"],
        ["Cash rate target",          "6.3",  "3.6",   "↓ lower",      "%"],
        ["10Y government bond yield", "5.6",  "4.7",   "↓ lower",      "% p.a."],
        ["Trade-weighted index",      "52.6", "62.2",  "↑ stronger",   "Index"],
        ["Commodity price index",     "52.3", "102.8", "↑ higher",     "Index 2024/25=100"],
    ],
)
body(
    "The most striking change is the labour market: unemployment has fallen from 6.4% "
    "to 4.1%, a structural tightening of 2.3 percentage points. The cash rate and "
    "long-term bond yields are both materially lower than in 2000, but they rose "
    "sharply through 2022–2025 before the current easing. Commodity prices have "
    "roughly doubled in real terms, reflecting the 2000s China commodity boom, the "
    "2022 energy shock, and ongoing demand from emerging-market industrialisation. "
    "The Australian dollar on a trade-weighted basis is about 18% stronger."
)
figure("dec_comparison", FULL_TALL,
    "Figure 2. December 2000 versus December 2025: eight core macro series. "
    "Each panel plots the common-endpoint pair for one series. Mixed-frequency series "
    "require a common reference date; arbitrary latest-available comparisons would "
    "misalign series at different release lags. "
    "Source: Reserve Bank of Australia statistical tables.")
doc.add_paragraph()

# =============================================================================
# SECTION 3 — MONETARY POLICY AND THE TIGHTENING CYCLE
# =============================================================================
h1("3  Monetary Policy: The Tightening Cycle and Its Aftermath")
body(
    "The RBA held the cash rate at a historic low of 0.10% from November 2020 until "
    "May 2022, when it began one of the fastest tightening cycles on record. Rates "
    "peaked at 4.35% in November 2023 and were held there for 14 months. The first cut "
    "came in February 2025 (to 4.25%), followed by further reductions to reach 3.60% "
    "by September 2025 — where it has since been held through December 2025."
)
body(
    "Figure 3 frames the tightening episode in its macro context. The shock is visible "
    "across all four panels: the cash rate rose 4.25 percentage points in under two "
    "years, inflation peaked above 7% year-ended in 2022 before the RBA's actions began "
    "to restrain demand, unemployment remained remarkably low throughout the cycle, "
    "and wage growth accelerated to its highest since the pre-GFC period. The "
    "co-movement of all four series in the 2022–2025 window is consistent with a "
    "demand-led inflation episode that was successfully contained without triggering "
    "a hard landing in the labour market."
)
figure("tightening", FULL,
    "Figure 3. The pandemic-to-tightening episode, January 2019 to December 2025. "
    "Cash rate target (%), unemployment rate (%), headline CPI inflation (%), and "
    "Wage Price Index year-ended growth (%). The tightening window of May 2022 to "
    "November 2023 is visible as the sharp cash-rate ascent. "
    "Source: Reserve Bank of Australia statistical tables.")
doc.add_paragraph()

# =============================================================================
# SECTION 4 — INFLATION
# =============================================================================
h1("4  Inflation: Progress Made, Last Mile Not Yet Complete")
body(
    "Headline CPI inflation peaked at approximately 7.8% year-ended in late 2022, "
    "fell to 2.4% by December 2024 — the first reading inside the RBA's 2–3% target "
    "band — before rebounding to 3.6% by December 2025. Trimmed mean inflation, "
    "the RBA's preferred underlying measure, peaked at 4.1% in early 2024 and has "
    "moderated to 3.4% by December 2025. Both measures remain above the 2.5% midpoint "
    "of the target band."
)
body(
    "The divergence between headline and underlying inflation in H2 2025 is partly "
    "a base effect: headline CPI was suppressed by energy rebates in 2024 that have "
    "since unwound, while trimmed mean has moved more gradually. The trimmed mean "
    "trajectory remains the more informative signal for the RBA's policy stance. "
    "At 3.4%, trimmed mean inflation is consistent with ongoing — but cautious — "
    "easing, provided the labour market does not tighten further."
)
table(
    ["Quarter", "Headline CPI (%)", "Trimmed Mean (%)"],
    [
        ["Mar-24", "3.6", "4.1"],
        ["Jun-24", "3.8", "4.1"],
        ["Sep-24", "2.9", "3.6"],
        ["Dec-24", "2.4", "3.3"],
        ["Mar-25", "2.4", "2.9"],
        ["Jun-25", "2.1", "2.7"],
        ["Sep-25", "3.2", "3.0"],
        ["Dec-25", "3.6", "3.4"],
    ],
)
figure("inflation", FULL,
    "Figure 4. Quarterly headline CPI and trimmed mean inflation, year-ended (%), 2000–2025. "
    "Trimmed mean is the RBA's preferred underlying measure. Both series are quarterly "
    "and reference-date aligned to avoid false precision in the comparison. "
    "Source: Reserve Bank of Australia statistical tables.")
doc.add_paragraph()

# =============================================================================
# SECTION 5 — LABOUR MARKET
# =============================================================================
h1("5  Labour Market: Historically Tight, Gradually Easing")
body(
    "The Australian labour market remains historically tight by the standards of the "
    "2000–2020 period. Unemployment at 4.1% in December 2025 is below most estimates "
    "of the NAIRU and represents a 2.3 percentage point improvement relative to "
    "December 2000. Participation sits at 66.7% — near record highs — and the "
    "employment-to-population ratio at 63.9% reflects sustained demand for labour "
    "across services, construction, and healthcare."
)
body(
    "The unemployment rate did rise from a trough of around 3.5% in 2023 to a "
    "temporary peak of 4.4% in September 2025 before returning to 4.1% by December "
    "2025. This modest rise is consistent with the supply-side normalisation the "
    "RBA targeted: labour supply grew faster than demand through 2024–2025, "
    "gradually releasing pressure without generating a disorderly rise in "
    "unemployment."
)
figure("labour", FULL,
    "Figure 5. Australian labour tightness panel, 2000–2025. "
    "Unemployment rate (%), participation rate (%), employment-to-population ratio (%), "
    "and job vacancies ('000, point-in-time quarterly). Note the mixed frequencies: "
    "the first three are monthly; vacancies are a quarterly point-in-time survey. "
    "Source: Reserve Bank of Australia statistical tables.")
doc.add_paragraph()

h2("5.1  The Wage Phillips Curve")
body(
    "Figure 6 plots year-ended Wage Price Index growth against the same-quarter "
    "unemployment rate. The downward slope is consistent with a Phillips curve "
    "relationship: lower unemployment is associated with higher wage growth. "
    "The 2022–2024 tightening episode sits in the upper-left quadrant — low unemployment "
    "and elevated wages growth — before the recent moderation returns observations "
    "toward the historical relationship. Wages growth of 3.4% at an unemployment "
    "rate of 4.1% is broadly consistent with the curve's pre-pandemic shape."
)
figure("wage_phillips", FULL,
    "Figure 6. Australian wage Phillips curve, 2000–2025. "
    "Year-ended Wage Price Index growth (%) against the unemployment rate (%). "
    "The pairing uses the same-quarter unemployment rate. "
    "Source: Reserve Bank of Australia statistical tables.")
doc.add_paragraph()

h2("5.2  The Beveridge Curve")
body(
    "Figure 7 shows the vacancies-to-labour-force ratio against the unemployment rate "
    "over the available sample. The post-pandemic period saw the curve shift outward: "
    "at any given unemployment rate, the vacancy rate was higher than in the pre-2020 "
    "period, suggesting a structural deterioration in matching efficiency. "
    "More recent observations show some inward shift as the labour market has cooled "
    "from its extreme tightness, though matching efficiency has not fully returned "
    "to pre-pandemic norms."
)
figure("beveridge", FULL,
    "Figure 7. Australian Beveridge curve. Vacancies-to-labour-force ratio (%) "
    "against the unemployment rate (%). Vacancies are point-in-time quarterly "
    "observations matched to the reference-date unemployment rate. "
    "Source: Reserve Bank of Australia statistical tables.")
doc.add_paragraph()

# =============================================================================
# SECTION 6 — ECONOMIC ACTIVITY
# =============================================================================
h1("6  Economic Activity: Recovery from the Per-Capita Recession")
body(
    "Australian real GDP growth year-ended slowed markedly through 2023–2024, "
    "reaching a trough of 0.8% year-ended in September 2024. Although aggregate "
    "GDP remained positive, GDP per capita contracted for several consecutive "
    "quarters as population growth — driven by net overseas migration — outpaced "
    "output expansion. This configuration depressed living standards even as "
    "headline employment figures held firm."
)
body(
    "From that trough, growth has recovered progressively: 1.3% in March 2025, "
    "2.0% in June, 2.1% in September, and 2.5% in December 2025. The recovery "
    "reflects the combined effect of interest rate cuts beginning in February 2025, "
    "stabilising real household incomes as inflation fell through 2024, and "
    "continued strength in services exports, government consumption, and the "
    "housing construction pipeline."
)
table(
    ["Quarter (year-ended)", "Real GDP growth (%)"],
    [
        ["Dec-23", "1.6"],
        ["Mar-24", "1.1"],
        ["Jun-24", "0.9"],
        ["Sep-24", "0.8"],
        ["Dec-24", "1.2"],
        ["Mar-25", "1.3"],
        ["Jun-25", "2.0"],
        ["Sep-25", "2.1"],
        ["Dec-25", "2.5"],
    ],
)

h2("6.1  Okun's Law")
body(
    "Figure 8 illustrates the Okun relationship between quarterly real GDP growth "
    "and changes in the quarterly average unemployment rate. The negative slope "
    "confirms the historical inverse relationship: stronger GDP growth quarters "
    "tend to coincide with falling unemployment. The 2022–2024 period contains "
    "notable outliers where high migration boosted labour supply faster than "
    "output, pushing the unemployment-growth trade-off temporarily rightward."
)
figure("okun", FULL,
    "Figure 8. Okun's Law in Australia, 2000–2025. "
    "Quarterly real GDP log growth (%) against the change in the quarterly average "
    "unemployment rate (pp). The quarterly unemployment average is computed from monthly "
    "observations; GDP growth uses the quarterly-frequency RBA series. "
    "Source: Reserve Bank of Australia statistical tables.")
doc.add_paragraph()

# =============================================================================
# SECTION 7 — WAGES
# =============================================================================
h1("7  Wages: Moderating but Above Target-Consistent Pace")
body(
    "Wage Price Index growth peaked at 4.1% year-ended in June 2024, the highest "
    "since the pre-GFC mining boom, before moderating to 3.4% by December 2025. "
    "Wages growth at 3.4% year-ended remains above the pace consistent with "
    "2.5% inflation and trend productivity growth of around 1%: a rough "
    "target-consistent wages pace would be approximately 3.5%, so the current "
    "reading is only marginally elevated."
)
body(
    "The moderation in wages growth since mid-2024 reflects the easing in labour "
    "market tightness, enterprise bargaining cycles rolling over from the "
    "higher-inflation environment, and the unwinding of pandemic-era "
    "labour-supply constraints. The quarterly growth rate of 0.8% in December 2025 "
    "is consistent with annual wages running at 3.2–3.6%, which, if sustained, "
    "would be broadly compatible with returning inflation to target over time."
)
doc.add_paragraph()

# =============================================================================
# SECTION 8 — EXTERNAL SECTOR
# =============================================================================
h1("8  External Sector: Stronger Dollar, Recovering Commodities")
body(
    "The Australian dollar trade-weighted index (TWI) has strengthened through 2025, "
    "rising from 59.5 in February to 62.2 in December. The appreciation reflects "
    "a combination of narrowing interest-rate differentials (as the Fed held rates "
    "while the RBA cut less aggressively), stronger commodity prices in H2 2025, "
    "and reduced global risk-off sentiment. A stronger AUD provides a natural "
    "disinflationary impulse through cheaper imports."
)
body(
    "The RBA commodity price index (A$) tracked a notable mid-year arc: prices "
    "fell from 105.1 in January 2025 to a trough of 96.1 in July before recovering "
    "to 102.8 by December. The July trough coincided with softer iron ore prices "
    "and subdued Chinese property sector activity. The recovery through H2 2025 "
    "was driven by firming metallurgical coal and LNG prices, supporting Australia's "
    "terms of trade."
)
body(
    "Figure 9 shows the monthly co-movement between commodity price changes and "
    "TWI changes. The positive slope confirms that Australia's exchange rate partially "
    "absorbs commodity price volatility — when commodity prices rise, "
    "the AUD typically strengthens, limiting the domestic currency pass-through "
    "of higher resource revenues."
)
figure("commodity_twi", FULL,
    "Figure 9. Monthly commodity-price and TWI log changes (%), 2000–2025. "
    "Both series are monthly. The positive slope reflects Australia's "
    "commodity-currency structure: commodity booms tend to appreciate the AUD. "
    "Source: Reserve Bank of Australia statistical tables.")
doc.add_paragraph()

# =============================================================================
# SECTION 9 — INTEREST RATES
# =============================================================================
h1("9  Interest Rates: A Steepening Curve")
body(
    "The 10-year Australian government bond yield finished December 2025 at 4.72%, "
    "up from 4.21% in June 2025 and the highest reading of the year. The rise in "
    "long-end yields in H2 2025 occurred even as the RBA was cutting the cash rate, "
    "producing a steepening of the yield curve. This pattern is consistent with "
    "markets pricing in a higher neutral rate than the pre-pandemic consensus, "
    "combined with elevated global term premia driven by fiscal concerns in the "
    "United States and Europe."
)
body(
    "The spread between the 10-year yield (4.72%) and the cash rate (3.60%) is "
    "approximately 112 basis points, broadly consistent with a normal upward-sloping "
    "yield curve and does not signal imminent recessionary risk in the way that an "
    "inverted curve would."
)
table(
    ["Date", "Cash rate (%)", "10Y yield (%)", "Spread (bp)"],
    [
        ["Jan-25", "4.35", "4.48",  "13"],
        ["Mar-25", "4.10", "4.42",  "32"],
        ["Jun-25", "3.85", "4.21",  "36"],
        ["Sep-25", "3.60", "4.30",  "70"],
        ["Dec-25", "3.60", "4.72", "112"],
    ],
)
doc.add_paragraph()

# =============================================================================
# SECTION 10 — OUTLOOK AND RISKS
# =============================================================================
h1("10  Outlook and Key Risks")
body(
    "The central scenario at December 2025 is a soft landing: growth recovering "
    "toward trend at 2.5%, unemployment holding around 4%, and inflation "
    "gradually returning to the 2.5% midpoint over 2026. The RBA has scope for "
    "further gradual easing if disinflation continues, but the stalling of "
    "trimmed mean at 3.4% in late 2025 argues against aggressive front-loading "
    "of rate cuts."
)
body("The main risks to this central scenario are:")
bullet(
    "Re-acceleration of inflation. The rebound in headline CPI to 3.6% in "
    "December 2025, partly driven by the unwinding of energy rebates, could "
    "spill into broader price-setting if inflation expectations de-anchor.",
    "Upside inflation risk:"
)
bullet(
    "Labour market softening. If the unemployment rate rises above 4.5%, "
    "the consumer confidence and household spending channels could amplify "
    "the growth slowdown, leaving the RBA behind the curve on easing.",
    "Labour market deterioration:"
)
bullet(
    "China demand slowdown. Australia's commodity-export dependency means "
    "that a sharper-than-expected deceleration in Chinese steel and energy "
    "demand would weigh on the terms of trade, the AUD, and mining investment.",
    "External commodity shock:"
)
bullet(
    "Global rate divergence. If global long-end yields continue to rise "
    "driven by U.S. fiscal dynamics, Australian long rates could follow, "
    "tightening financial conditions even as the RBA cuts the cash rate.",
    "Higher-for-longer global rates:"
)
bullet(
    "Housing sector. With rate cuts supporting household borrowing capacity, "
    "there is a risk that housing prices reignite, keeping the shelter "
    "component of CPI elevated and complicating the inflation return-to-target path.",
    "Housing price re-acceleration:"
)
doc.add_paragraph()

# =============================================================================
# DATA NOTES
# =============================================================================
h1("Data Notes")
body(
    "All data sourced from the Reserve Bank of Australia statistical tables, "
    "downloaded from official RBA publication endpoints. The classroom reference "
    "endpoint is December 2025 (2025-12-31). The common information set "
    "month-end — the date by which all series in this pack are observable — "
    "is March 2026 (2026-03-31), reflecting the three-month GDP release lag. "
    "Mixed-frequency series (daily cash rate, monthly unemployment, quarterly GDP) "
    "are aligned at their reference dates rather than their publication dates "
    "to avoid spurious timing artefacts."
)
body(
    "RBA tables used: F1.1 (cash rate), F2.1 (bond yields), F11 and F11HIST "
    "(trade-weighted index), G1 (quarterly CPI), G4 (monthly CPI), H1 (GDP), "
    "H4 (Wage Price Index), H5 (labour force), I2 (commodity prices)."
)

# ── save ──────────────────────────────────────────────────────────────────────
doc.save(OUT_DOCX)
print(f"Saved: {OUT_DOCX}")
