#!/usr/bin/env python3
"""
Generates the PowerPoint report for the Australia food distribution market
model. All figures are pulled live from build_model.py — regenerate with:
    python3 build_report.py
Output: output/AU_food_distribution_market_report.pptx
"""

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Inches, Pt

import build_model as m

OUT_DIR = Path(__file__).parent / "output"
IMG_DIR = OUT_DIR / "report_assets"
OUT_PPTX = OUT_DIR / "AU_food_distribution_market_report.pptx"

# ---- palette (dataviz reference instance, light mode) ----------------------
INK = "#0b0b0b"
INK2 = "#52514e"
MUTED = "#898781"
GRID = "#e1e0d9"
BASELINE = "#c3c2b7"
SURFACE = "#fcfcfb"
BLUE = "#2a78d6"       # categorical slot 1 / sequential hue
AQUA = "#1baf7a"       # slot 2
YELLOW = "#eda100"     # slot 3
GREEN = "#008300"      # slot 4
VIOLET = "#4a3aa7"     # slot 5
ORANGE = "#eb6834"     # slot 8 (McDonald's highlight)
SEG_COLORS = [BLUE, AQUA, YELLOW, GREEN, VIOLET]  # fixed order, validated

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "text.color": INK,
    "axes.edgecolor": BASELINE,
    "axes.labelcolor": INK2,
    "xtick.color": MUTED,
    "ytick.color": INK2,
    "figure.facecolor": SURFACE,
    "axes.facecolor": SURFACE,
    "svg.fonttype": "none",
})

BASE = "base"


# ---------------------------------------------------------------------------
# Model numbers
# ---------------------------------------------------------------------------
def model_numbers():
    ch_vals = m.demand_channels(BASE)
    rows, residual, ch_totals = m.market_share_matrix(BASE)
    n = {
        "channels": ch_vals,
        "demand_incl": m.demand_total(BASE, True),
        "demand_excl": m.demand_total(BASE, False),
        "supply_incl": m.supply_total(BASE, True),
        "supply_excl": m.supply_total(BASE, False),
        "mcd": ch_vals[m.MCD_CHANNEL_IDX],
        "addressable": m.addressable_total(BASE),
        "share_rows": rows,
        "share_residual": residual,
        "ch_totals": ch_totals,
    }
    n["mid_incl"] = (n["demand_incl"] + n["supply_incl"]) / 2
    n["mid_excl"] = (n["demand_excl"] + n["supply_excl"]) / 2
    for scen in ("low", "high"):
        n[f"mid_incl_{scen}"] = (m.demand_total(scen, True) + m.supply_total(scen, True)) / 2
        n[f"mid_excl_{scen}"] = (m.demand_total(scen, False) + m.supply_total(scen, False)) / 2
    return n


CH_SHORT = ["Restaurants & cafés", "Takeaway & QSR (ex-McDonald's)", "McDonald's (Martin Brower)",
            "Pubs & bars", "Licensed & sporting clubs", "Hotels & accommodation",
            "Catering, stadiums & events", "Institutional & government", "Petrol & convenience"]

# segment groups for the stacked chart (5 categorical slots)
SEG_GROUPS = [
    ("Restaurants & cafés", [0]),
    ("QSR incl. McDonald's", [1, 2]),
    ("Pubs, clubs & hotels", [3, 4, 5]),
    ("Catering & institutional", [6, 7]),
    ("Petrol & convenience", [8]),
]


# ---------------------------------------------------------------------------
# Charts (matplotlib -> PNG)
# ---------------------------------------------------------------------------
def style_axes(ax, xmax):
    for spine in ("top", "right", "left"):
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color(BASELINE)
    ax.xaxis.grid(True, color=GRID, linewidth=0.8)
    ax.set_axisbelow(True)
    ax.set_xlim(0, xmax)
    ax.tick_params(length=0)


def chart_channels(n):
    order = sorted(range(9), key=lambda i: n["channels"][i])
    vals = [n["channels"][i] for i in order]
    labels = [CH_SHORT[i] for i in order]
    colors = [ORANGE if order[i] == m.MCD_CHANNEL_IDX else BLUE for i in range(9)]
    fig, ax = plt.subplots(figsize=(7.6, 4.6), dpi=200)
    bars = ax.barh(labels, vals, height=0.62, color=colors)
    style_axes(ax, max(vals) * 1.18)
    for b, v in zip(bars, vals):
        ax.text(v + 0.09, b.get_y() + b.get_height() / 2, f"${v:.1f}bn",
                va="center", fontsize=9.5, color=INK)
    ax.set_xlabel("Distributor revenue, AUD bn (FY2026 base case)", fontsize=9.5)
    ax.tick_params(axis="y", labelsize=10)
    ax.tick_params(axis="x", labelsize=9)
    # legend: identity of the highlight (2 series -> legend required)
    ax.legend(handles=[plt.Rectangle((0, 0), 1, 1, color=BLUE, label="Open-market channels"),
                       plt.Rectangle((0, 0), 1, 1, color=ORANGE, label="McDonald's carve-out (dedicated)")],
              loc="lower right", frameon=False, fontsize=9)
    fig.tight_layout()
    p = IMG_DIR / "channels.png"
    fig.savefig(p, facecolor=SURFACE)
    plt.close(fig)
    return p


def chart_scenarios(n):
    rows = [("Including McDonald's", n["mid_incl_low"], n["mid_incl"], n["mid_incl_high"]),
            ("Excluding McDonald's", n["mid_excl_low"], n["mid_excl"], n["mid_excl_high"])]
    fig, ax = plt.subplots(figsize=(7.6, 2.9), dpi=200)
    ys = [1, 0]
    for y, (label, lo, base, hi) in zip(ys, rows):
        ax.hlines(y, lo, hi, color=BLUE, linewidth=5, alpha=0.35)
        ax.plot([lo, hi], [y, y], "|", color=BLUE, markersize=16, markeredgewidth=2)
        ax.plot([base], [y], "o", color=BLUE, markersize=11,
                markeredgecolor=SURFACE, markeredgewidth=2)
        ax.text(lo - 0.25, y, f"{lo:.1f}", ha="right", va="center", fontsize=9.5, color=INK2)
        ax.text(hi + 0.25, y, f"{hi:.1f}", ha="left", va="center", fontsize=9.5, color=INK2)
        ax.text(base, y + 0.28, f"${base:.1f}bn base", ha="center", fontsize=10.5,
                color=INK, fontweight="bold")
    ax.set_yticks(ys)
    ax.set_yticklabels([r[0] for r in rows], fontsize=10.5)
    ax.set_ylim(-0.55, 1.75)
    for spine in ("top", "right", "left"):
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color(BASELINE)
    ax.xaxis.grid(True, color=GRID, linewidth=0.8)
    ax.set_axisbelow(True)
    ax.set_xlim(17, 35)
    ax.tick_params(length=0, labelsize=9)
    ax.set_xlabel("Market size, AUD bn — bear / base / bull (midpoint of builds)", fontsize=9.5)
    fig.tight_layout()
    p = IMG_DIR / "scenarios.png"
    fig.savefig(p, facecolor=SURFACE)
    plt.close(fig)
    return p


def chart_shares(n):
    total = n["demand_incl"]
    entries = [(name, sum(vals)) for name, vals in n["share_rows"]]
    entries.append(("All other distributors", sum(n["share_residual"])))
    entries.sort(key=lambda e: e[1])
    labels = [e[0].replace(" member distributors", " members").replace(" member warehouses", " members")
              for e in entries]
    vals = [e[1] for e in entries]
    colors = [BASELINE if l.startswith("All other") else BLUE for l in labels]
    fig, ax = plt.subplots(figsize=(7.6, 4.4), dpi=200)
    bars = ax.barh(labels, vals, height=0.6, color=colors)
    style_axes(ax, max(vals) * 1.22)
    for b, v in zip(bars, vals):
        ax.text(v + 0.12, b.get_y() + b.get_height() / 2,
                f"${v:.1f}bn · {v / total:.0%}", va="center", fontsize=9.5, color=INK)
    ax.set_xlabel("Estimated FY2026 revenue, AUD bn (share of $%.1fbn demand-side build)" % total,
                  fontsize=9.5)
    ax.tick_params(axis="y", labelsize=10)
    ax.tick_params(axis="x", labelsize=9)
    fig.tight_layout()
    p = IMG_DIR / "shares.png"
    fig.savefig(p, facecolor=SURFACE)
    plt.close(fig)
    return p


def chart_segment_stack(n):
    dist = sorted(((name, vals) for name, vals in n["share_rows"]),
                  key=lambda r: sum(r[1]))
    labels = [d[0].replace(" member distributors", " members").replace(" member warehouses", " members")
              for d in dist]
    grouped = [[sum(vals[i] for i in idxs) for _, idxs in SEG_GROUPS] for _, vals in dist]
    fig, ax = plt.subplots(figsize=(7.9, 4.6), dpi=200)
    left = [0.0] * len(dist)
    for gi, (gname, _) in enumerate(SEG_GROUPS):
        seg = [g[gi] for g in grouped]
        bars = ax.barh(labels, seg, left=left, height=0.6, color=SEG_COLORS[gi],
                       label=gname, edgecolor=SURFACE, linewidth=1.5)
        for b, v in zip(bars, seg):
            if v >= 0.55:  # selective direct labels on large segments only
                ax.text(b.get_x() + v / 2, b.get_y() + b.get_height() / 2, f"{v:.1f}",
                        ha="center", va="center", fontsize=8.5, color=SURFACE
                        if SEG_COLORS[gi] in (BLUE, GREEN, VIOLET) else INK)
        left = [l + s for l, s in zip(left, seg)]
    for y, tot in enumerate(left):
        ax.text(tot + 0.09, y, f"${tot:.1f}bn", va="center", fontsize=9.5, color=INK)
    style_axes(ax, max(left) * 1.16)
    ax.tick_params(axis="y", labelsize=10)
    ax.tick_params(axis="x", labelsize=9)
    ax.set_xlabel("Estimated FY2026 revenue by segment group, AUD bn", fontsize=9.5)
    fig.legend(loc="upper center", frameon=False, fontsize=9, ncols=3,
               bbox_to_anchor=(0.54, 1.0))
    fig.tight_layout(rect=(0, 0, 1, 0.92))
    p = IMG_DIR / "segments.png"
    fig.savefig(p, facecolor=SURFACE)
    plt.close(fig)
    return p


# ---------------------------------------------------------------------------
# Deck assembly
# ---------------------------------------------------------------------------
SLIDE_W, SLIDE_H = Inches(13.333), Inches(7.5)


def rgb(hexstr):
    return RGBColor.from_string(hexstr.lstrip("#"))


def add_text(slide, x, y, w, h, text, size=12, color=INK, bold=False, align=PP_ALIGN.LEFT,
             line_spacing=1.0):
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    lines = text.split("\n")
    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.text = line
        para.alignment = align
        para.line_spacing = line_spacing
        for run in para.runs:
            run.font.size = Pt(size)
            run.font.color.rgb = rgb(color)
            run.font.bold = bold
    return box


def add_bullets(slide, x, y, w, h, items, size=12, color=INK2, gap=6):
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.text = "•  " + item
        para.space_after = Pt(gap)
        para.line_spacing = 1.05
        for run in para.runs:
            run.font.size = Pt(size)
            run.font.color.rgb = rgb(color)
    return box


def new_slide(prs, title=None, subtitle=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    bg = slide.shapes.add_shape(1, 0, 0, SLIDE_W, SLIDE_H)  # rect
    bg.fill.solid()
    bg.fill.fore_color.rgb = rgb(SURFACE)
    bg.line.fill.background()
    bg.shadow.inherit = False
    if title:
        add_text(slide, Inches(0.55), Inches(0.32), Inches(12.2), Inches(0.6),
                 title, size=24, bold=True)
        bar = slide.shapes.add_shape(1, Inches(0.57), Inches(0.95), Inches(0.9), Pt(3))
        bar.fill.solid()
        bar.fill.fore_color.rgb = rgb(BLUE)
        bar.line.fill.background()
        bar.shadow.inherit = False
    if subtitle:
        add_text(slide, Inches(0.55), Inches(1.05), Inches(12.2), Inches(0.4),
                 subtitle, size=12.5, color=INK2)
    return slide


def stat_tile(slide, x, y, w, value, label, note=None, accent=BLUE):
    tile = slide.shapes.add_shape(5, x, y, w, Inches(1.9))  # rounded rect
    tile.adjustments[0] = 0.08
    tile.fill.solid()
    tile.fill.fore_color.rgb = rgb("#f4f3f0")
    tile.line.color.rgb = rgb("#e1e0d9")
    tile.line.width = Pt(0.75)
    tile.shadow.inherit = False
    add_text(slide, x + Inches(0.22), y + Inches(0.18), w - Inches(0.4), Inches(0.75),
             value, size=30, bold=True, color=accent)
    add_text(slide, x + Inches(0.22), y + Inches(0.95), w - Inches(0.4), Inches(0.45),
             label, size=11.5, bold=True, color=INK)
    if note:
        add_text(slide, x + Inches(0.22), y + Inches(1.33), w - Inches(0.4), Inches(0.5),
                 note, size=9.5, color=MUTED)


def add_table(slide, x, y, w, h, header, rows, col_widths=None, size=10, header_size=10.5):
    shape = slide.shapes.add_table(len(rows) + 1, len(header), x, y, w, h)
    tbl = shape.table
    if col_widths:
        total = sum(col_widths)
        for i, cw in enumerate(col_widths):
            tbl.columns[i].width = Emu(int(w * cw / total))
    for j, txt in enumerate(header):
        cell = tbl.cell(0, j)
        cell.text = txt
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb("#1F3864")
        for para in cell.text_frame.paragraphs:
            for run in para.runs:
                run.font.size = Pt(header_size)
                run.font.bold = True
                run.font.color.rgb = rgb("#ffffff")
    for i, row in enumerate(rows, start=1):
        for j, txt in enumerate(row):
            cell = tbl.cell(i, j)
            cell.text = str(txt)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb("#f9f9f7" if i % 2 else "#efeeea")
            for para in cell.text_frame.paragraphs:
                if j > 0:
                    para.alignment = PP_ALIGN.RIGHT
                for run in para.runs:
                    run.font.size = Pt(size)
                    run.font.color.rgb = rgb(INK)
    return shape


def build_deck(n, charts):
    prs = Presentation()
    prs.slide_width, prs.slide_height = SLIDE_W, SLIDE_H

    # --- 1 title -------------------------------------------------------------
    s = new_slide(prs)
    add_text(s, Inches(0.9), Inches(2.3), Inches(11.5), Inches(1.0),
             "Australian Food Distribution Market", size=40, bold=True)
    add_text(s, Inches(0.9), Inches(3.35), Inches(11.5), Inches(0.6),
             "Market sizing ex-alcohol · foodservice distributors · FY2026 (year ended 30 June 2026)",
             size=17, color=INK2)
    bar = s.shapes.add_shape(1, Inches(0.93), Inches(3.15), Inches(2.2), Pt(4))
    bar.fill.solid(); bar.fill.fore_color.rgb = rgb(BLUE); bar.line.fill.background()
    bar.shadow.inherit = False
    add_text(s, Inches(0.9), Inches(6.4), Inches(11.5), Inches(0.7),
             "Scenarios including and excluding McDonald's  ·  bottom-up model, July 2026\n"
             "Peter Hinkins  ·  Market-Sizing repository", size=11.5, color=MUTED)

    # --- 2 executive summary ---------------------------------------------------
    s = new_slide(prs, "Executive summary",
                  "Wholesale revenue pool of foodservice distributors (PFD, Bidfood, Superior, Countrywide/NAFDA members, Martin Brower et al.)")
    tw = Inches(2.85)
    xs = [Inches(0.55 + i * 3.1) for i in range(4)]
    stat_tile(s, xs[0], Inches(1.6), tw, f"${n['mid_incl']:.1f}bn", "Market size incl. McDonald's",
              f"Range ${n['mid_incl_low']:.1f}–{n['mid_incl_high']:.1f}bn")
    stat_tile(s, xs[1], Inches(1.6), tw, f"${n['mid_excl']:.1f}bn", "Market size excl. McDonald's",
              f"Range ${n['mid_excl_low']:.1f}–{n['mid_excl_high']:.1f}bn")
    stat_tile(s, xs[2], Inches(1.6), tw, f"${n['mcd']:.1f}bn", "McDonald's carve-out",
              "= Martin Brower throughput", accent=ORANGE)
    resid_pct = sum(n["share_residual"]) / n["demand_incl"]
    stat_tile(s, xs[3], Inches(1.6), tw, f"~{resid_pct:.0%}", "Fragmented long tail",
              "600+ specialty & regional providers")
    add_bullets(s, Inches(0.55), Inches(3.9), Inches(12.2), Inches(3.3), [
        "Scope: distribution of food & non-alcoholic beverages to cafés, restaurants, takeaway/QSR (incl. McDonald's), pubs, clubs, hotels, petrol & convenience, catering/stadiums, hospitals, aged care, prisons, defence, schools and government. Excludes alcohol and supermarket retail supply (Coles/Woolworths shelves).",
        "Method: two independent builds — demand-side (channel spend × food COGS × % via distributors) and supply-side (distributor revenue roll-up); the headline is their midpoint.",
        f"PFD (${sum(n['share_rows'][2][1]):.1f}bn) is the largest single distributor, ahead of Bidfood (${sum(n['share_rows'][0][1]):.1f}bn AU-only, ex-NZ per Bidcorp investor day); the Countrywide network (${sum(n['share_rows'][1][1]):.1f}bn) is larger counted as a group. PFD's FY26 growth is QSR-led (Guzman y Gomez contract).",
        f"External validation: PFD's competitive-landscape deck puts the addressable B2B food market at $33.7bn (F25) with PFD ~9%, Bidfood ~8%, Superior ~4% — this model's pre-distributor-share pool is ${n['addressable']:.0f}bn FY26 (+4% on F25) with matching implied shares.",
        "Excluding McDonald's removes a single dedicated channel (Martin Brower) — market structure and shares among open-market distributors are unchanged.",
    ], size=12.5)

    # --- 3 scope & method ------------------------------------------------------
    s = new_slide(prs, "Scope and methodology", "FY2026 basis · AUD billions · GST-exclusive wholesale values")
    add_text(s, Inches(0.55), Inches(1.5), Inches(5.9), Inches(0.4), "In scope", size=14, bold=True, color=GREEN)
    add_bullets(s, Inches(0.55), Inches(1.95), Inches(5.9), Inches(2.6), [
        "Broadline & specialist foodservice distributors: Bidfood, PFD, Superior (Metcash), Countrywide & NAFDA members, The Distributors, Martin Brower",
        "All foodservice venues: cafés, restaurants, QSR incl. McDonald's, pubs, clubs, hotels, stadiums, caterers",
        "Institutional & government: hospitals, aged care, prisons, defence, education",
        "Petrol & convenience — food and non-alcoholic beverages only",
    ], size=11.5)
    add_text(s, Inches(6.85), Inches(1.5), Inches(5.9), Inches(0.4), "Out of scope", size=14, bold=True, color="#d03b3b")
    add_bullets(s, Inches(6.85), Inches(1.95), Inches(5.9), Inches(2.6), [
        "Alcohol distribution (ALM, Paramount Liquor et al.)",
        "Supermarket & grocery retail supply (Coles, Woolworths, IGA shelves)",
        "Fuel and tobacco in the convenience channel",
        "Vertically integrated self-supply (e.g. Domino's internal supply chain)",
    ], size=11.5)
    add_text(s, Inches(0.55), Inches(4.6), Inches(12.2), Inches(0.4),
             "Triangulation", size=14, bold=True)
    add_bullets(s, Inches(0.55), Inches(5.05), Inches(12.2), Inches(2.2), [
        "Demand side — nine channels: spend → strip GST & alcohol → food COGS % (28–38%) → % purchased via distributors (60–92% by channel; remainder is direct-from-manufacturer, markets, cash & carry).",
        "Supply side — distributor revenue roll-up: disclosed/estimated revenues plus the unaligned long tail, less an overlap adjustment.",
        f"Base case: demand ${n['demand_incl']:.1f}bn vs supply ${n['supply_incl']:.1f}bn (incl. McDonald's) — midpoint ${n['mid_incl']:.1f}bn. Bear/bull move every assumption together (coherent scenario bounds).",
    ], size=11.5)

    # --- 4 channels ------------------------------------------------------------
    s = new_slide(prs, "Market size by channel",
                  f"Demand-side build, base case — total ${n['demand_incl']:.1f}bn incl. McDonald's / ${n['demand_excl']:.1f}bn excl.")
    s.shapes.add_picture(str(charts["channels"]), Inches(0.45), Inches(1.5), height=Inches(5.3))
    add_bullets(s, Inches(8.55), Inches(1.7), Inches(4.3), Inches(5.2), [
        "Restaurants & cafés are the largest pool ($7.8bn) — and the most fragmented, shared across broadliners, buying-group members and fresh specialists.",
        "Takeaway/QSR ex-McDonald's ($4.2bn) is contract-driven: chains route volume via PFD, Superior and dedicated logistics.",
        "McDonald's ($2.2bn) is a closed channel — 100% via Martin Brower.",
        "Petrol & convenience ($3.5bn) is route-trade: The Distributors and Metcash C&I dominate.",
        "Institutional ($3.0bn) is tender-based; a stated strength of Bidfood and NAFDA members.",
    ], size=11)

    # --- 5 scenarios -------------------------------------------------------------
    s = new_slide(prs, "Market size scenarios",
                  "Midpoint of demand- and supply-side builds; bear/bull move all assumptions together")
    s.shapes.add_picture(str(charts["scenarios"]), Inches(0.55), Inches(1.6), width=Inches(8.2))
    add_table(s, Inches(0.55), Inches(5.05), Inches(8.2), Inches(1.7),
              ["AUD bn, FY2026", "Bear", "Base", "Bull"],
              [["Demand-side build (incl. McD)", f"{m.demand_total('low', True):.1f}", f"{n['demand_incl']:.1f}", f"{m.demand_total('high', True):.1f}"],
               ["Supply-side build (incl. McD)", f"{m.supply_total('low', True):.1f}", f"{n['supply_incl']:.1f}", f"{m.supply_total('high', True):.1f}"],
               ["Midpoint — incl. McDonald's", f"{n['mid_incl_low']:.1f}", f"{n['mid_incl']:.1f}", f"{n['mid_incl_high']:.1f}"],
               ["Midpoint — excl. McDonald's", f"{n['mid_excl_low']:.1f}", f"{n['mid_excl']:.1f}", f"{n['mid_excl_high']:.1f}"]],
              col_widths=[3, 1, 1, 1])
    add_bullets(s, Inches(9.05), Inches(1.8), Inches(3.8), Inches(5.0), [
        "The two builds bracket the answer; treat the midpoint as the headline and the bounds as scenario cases, not a confidence interval.",
        "Largest swing factors (sensitivity): restaurant food-cost %, % of purchases via distributors, and takeaway channel size.",
        "Removing McDonald's subtracts the Martin Brower channel from both builds.",
    ], size=11)

    # --- 6 shares ----------------------------------------------------------------
    s = new_slide(prs, "Estimated market shares",
                  "FY2026 base case · buying groups counted as one network each · no distributor publishes segment revenue")
    s.shapes.add_picture(str(charts["shares"]), Inches(0.45), Inches(1.5), height=Inches(5.2))
    add_bullets(s, Inches(8.55), Inches(1.7), Inches(4.3), Inches(5.2), [
        "As single companies: PFD #1 ($3.4bn, 53 branches), Bidfood #2 ($2.9bn AU-only, 40+ branches), then Martin Brower and Superior ($1.45bn, 32 branches).",
        "Counted as networks, Countrywide ($3.8bn across ~90 members) is the largest grouping.",
        "PFD at $3.4bn (owner intelligence, corroborated by PFD's $3.2bn F25 deck figure): FY26 growth QSR-led via the Guzman y Gomez contract.",
        "Bidfood runs margin-over-volume: 8.9% EBIT (F25) vs PFD 3.1% and Superior 2.7%.",
        "~38% of the market is a fragmented long tail — 600+ specialty & regional providers (e.g. Moco ~$174m, Foodlink ~$270m, Galipo ~$260m).",
    ], size=11)

    # --- 7 segment stack -----------------------------------------------------------
    s = new_slide(prs, "Distributor mix by segment",
                  "Estimated revenue by segment group, base case — full nine-channel matrix on the next slide")
    s.shapes.add_picture(str(charts["segments"]), Inches(0.45), Inches(1.5), height=Inches(5.3))
    add_bullets(s, Inches(8.75), Inches(1.7), Inches(4.1), Inches(5.2), [
        "Bidfood: broadest book — institutional/government contracts are the differentiator; exited chain QSR (Bid Corp reporting) to focus on free-trade/independent customers.",
        "PFD: QSR-weighted (26% of revenue) after the GYG win; seafood heritage in restaurants.",
        "Countrywide & NAFDA members: the independent café/restaurant backbone plus regional institutional.",
        "Martin Brower: single-customer (McDonald's).",
        "Superior: corporate catering & QSR skew (Metcash disclosure).",
        "The Distributors: ~72% petrol & convenience route trade.",
    ], size=11)

    # --- 8 matrix table --------------------------------------------------------------
    s = new_slide(prs, "Distributor × segment matrix",
                  "AUD bn, FY2026 base case — table view of the model's Market Shares sheet (segment mixes are editable assumptions)")
    hdr = ["Distributor", "Rest/cafés", "QSR ex-McD", "McD", "Pubs", "Clubs", "Hotels", "Catering", "Instit.", "P&C", "Total", "Share"]
    total = n["demand_incl"]
    rows = []
    for name, vals in n["share_rows"]:
        nm = name.replace(" member distributors", " members").replace(" member warehouses", " members")
        rows.append([nm] + [f"{v:.2f}" if v else "–" for v in vals] + [f"{sum(vals):.2f}", f"{sum(vals)/total:.0%}"])
    res = n["share_residual"]
    rows.append(["All other distributors"] + [f"{v:.2f}" for v in res] + [f"{sum(res):.2f}", f"{sum(res)/total:.0%}"])
    rows.append(["TOTAL MARKET"] + [f"{v:.2f}" for v in n["ch_totals"]] + [f"{total:.2f}", "100%"])
    add_table(s, Inches(0.45), Inches(1.6), Inches(12.45), Inches(4.6), hdr, rows,
              col_widths=[3.1] + [1] * 9 + [1.05, 0.95], size=9.5, header_size=9.5)
    add_text(s, Inches(0.45), Inches(6.55), Inches(12.4), Inches(0.6),
             "Segment mixes are estimates informed by each player's stated customer base; edit them on the workbook's Market Shares sheet and every figure recalculates.",
             size=10, color=MUTED)

    # --- 9 caveats & sources -----------------------------------------------------------
    s = new_slide(prs, "Caveats and sources", "Estimate model — the value is the transparent, tweakable assumption set")
    add_text(s, Inches(0.55), Inches(1.5), Inches(5.9), Inches(0.4), "Caveats", size=14, bold=True)
    add_bullets(s, Inches(0.55), Inches(1.95), Inches(5.9), Inches(4.8), [
        "FY26 ended 30 June 2026; full-year ABS and company accounts were not yet published — channel anchors are FY25 actuals rolled forward on partial-year growth data. Refresh when FY26 annuals publish (~Sep–Nov 2026).",
        "Distributor revenues triangulate owner market intelligence with PFD's F25 competitive-landscape deck (PFD $3.2bn, Bidfood AU $2.7bn ex-NZ, Superior $1.3bn), rolled ~6% to FY26.",
        "Buying-group member turnover risks double counting with specialist estimates; an explicit overlap deduction is included.",
        "Segment mixes are estimates — no Australian distributor publishes revenue by customer segment.",
        "Bear/bull are coherent scenario bounds, not statistical confidence intervals.",
    ], size=11)
    add_text(s, Inches(6.85), Inches(1.5), Inches(5.9), Inches(0.4), "Key sources", size=14, bold=True)
    add_bullets(s, Inches(6.85), Inches(1.95), Inches(5.9), Inches(4.8), [
        "ABS cafés/restaurants/takeaway turnover ($66.3bn FY25; +5.7% yoy Apr-26) via Restaurant & Catering Australia / QSR Media",
        "IBISWorld: company profiles (Bidfood, PFD, Countrywide, Martin Brower) and industry reports (pubs $21.3bn 2026; catering $12.7bn FY25)",
        "Metcash ASX announcements & FY26 results (Superior Food; FS&C +14% ex-tobacco)",
        "Bid Corp FY25 annual & HY Dec-25 interim reporting",
        "ACCC merger reviews (Woolworths/PFD 2021; Metcash/Superior 2024); IFDA ($5.5bn member turnover, 2020)",
        "PFD competitive-landscape deck 2026 ($33.7bn addressable market F25; player revenues, EBIT & branches; specialty tail)",
        "McDonald's SEC filings & Statista (AU store count); owner market intelligence (PFD/GYG, Bidfood QSR exit)",
        "Full source links: README.md · model: build_model.py · workbook: AU_food_distribution_market_model.xlsx",
    ], size=11)

    prs.save(OUT_PPTX)


if __name__ == "__main__":
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    n = model_numbers()
    charts = {
        "channels": chart_channels(n),
        "scenarios": chart_scenarios(n),
        "shares": chart_shares(n),
        "segments": chart_segment_stack(n),
    }
    build_deck(n, charts)
    print(f"Report written to {OUT_PPTX}")
