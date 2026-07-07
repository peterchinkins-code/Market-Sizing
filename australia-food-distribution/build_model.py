#!/usr/bin/env python3
"""
Australia Food (Foodservice) Distribution Market Model — ex-alcohol
===================================================================

Estimates the size of the Australian foodservice DISTRIBUTION market
(wholesale revenue of distributors such as PFD, Bidfood, Superior Food,
Countrywide/NAFDA members, Martin Brower, etc.), excluding:
  - alcohol sales,
  - retail supermarkets/grocery (Coles, Woolworths, IGA retail).

Includes supply to: cafes, restaurants, takeaway/QSR (incl. McDonald's),
pubs, clubs, hotels/accommodation, petrol & convenience (food/bev only),
catering/stadiums/events, hospitals, aged care, prisons, defence,
schools and other government/institutional food procurement.

Two headline outputs: market size INCLUDING and EXCLUDING McDonald's
(McDonald's is served by its dedicated distributor, Martin Brower).

Method
------
Triangulates two independent builds, all in AUD billions, FY2026 basis
(year ended 30 June 2026; rebased from FY2025 in July 2026):
  1. DEMAND side: channel-by-channel consumer/institutional spend
     -> strip GST and alcohol -> apply food COGS %
     -> apply "% purchased via distributors" (vs direct-from-manufacturer,
        cash & carry, retail top-up).
  2. SUPPLY side: sum of known distributor revenues + estimates for the
     unaligned long tail, less an overlap adjustment.

Running `python3 build_model.py` prints a summary and writes
output/AU_food_distribution_market_model.xlsx — a formula-driven workbook
(change any assumption on the Assumptions sheet and the model recalculates).
"""

import re
import shutil
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT_DIR = Path(__file__).parent / "output"
OUT_XLSX = OUT_DIR / "AU_food_distribution_market_model.xlsx"

SCENARIOS = ["low", "base", "high"]  # bear / base / bull
SCEN_COL = {"low": "D", "base": "E", "high": "F"}  # columns on Assumptions sheet


# ---------------------------------------------------------------------------
# Assumptions: (code, label, unit, low, base, high, source / rationale)
# ---------------------------------------------------------------------------
@dataclass
class Assumption:
    code: str
    label: str
    unit: str
    low: float
    base: float
    high: float
    source: str
    section: str

    def val(self, scenario: str) -> float:
        return getattr(self, scenario)


ASSUMPTIONS = [
    # --- Channel sales (AUD bn, FY2026 = year ended 30 June 2026) ----------
    Assumption("rest_cafe_sales", "Restaurants & cafés — annual turnover (incl. GST)", "AUD bn", 42.0, 44.0, 46.0,
               "ABS: cafés/restaurants/takeaway turnover $66.3bn FY25, rolled to ~$69.5-70bn FY26 (ABS spend +8.7% early 2026, +5.7% yoy Apr-26); restaurants+cafés share est. ~63%", "Channel sales"),
    Assumption("takeaway_sales", "Takeaway/QSR food services — annual turnover (incl. GST, incl. McDonald's)", "AUD bn", 24.5, 25.7, 27.5,
               "ABS FY26 total (~$69.5-70bn est.) less restaurants & cafés estimate; takeaway was the strongest-growing hospitality category in FY26", "Channel sales"),
    Assumption("mcd_system_sales", "McDonald's Australia system-wide sales (incl. GST)", "AUD bn", 6.9, 7.4, 7.9,
               "~1,000+ restaurants (Statista 2025) x ~AUD 7m+ average unit volume; McDonald's reported strong AU comparable sales (intl segment comps +5.3% 2025)", "Channel sales"),
    Assumption("pubs_revenue", "Pubs, bars & nightclubs — industry revenue (ex-GST)", "AUD bn", 20.3, 21.3, 22.3,
               "IBISWorld: $21.3bn in 2026 ($20.0bn in 2025)", "Channel sales"),
    Assumption("clubs_revenue", "Licensed/social clubs — industry revenue (ex-GST)", "AUD bn", 10.9, 11.9, 12.9,
               "IBISWorld Social Clubs industry (incl. gaming revenue; food share applied below), FY25 ~$11.5bn grown ~3%", "Channel sales"),
    Assumption("hotel_fnb_food_sales", "Hotels & accommodation — food + non-alc beverage sales", "AUD bn", 3.7, 4.7, 5.7,
               "Estimate: accommodation industry F&B departments (conference, restaurant, room service), ex-alcohol; FY25 est. +~4%", "Channel sales"),
    Assumption("catering_revenue", "Catering services (corporate, events, stadiums, airline, remote camps) — revenue", "AUD bn", 11.6, 13.3, 14.6,
               "IBISWorld Catering Services $12.7bn FY2024-25, grown ~5% (corporate catering demand called out in Metcash FY26 commentary)", "Channel sales"),
    Assumption("institutional_food_spend", "Institutional self-operated food procurement (hospitals, aged care, prisons, defence, education)", "AUD bn", 2.9, 3.55, 4.4,
               "Bottom-up est. (FY25 ~$3.4bn +~4% food inflation): hospitals ~$0.85bn; residential aged care ~$0.95bn (~190k beds); corrections ~$0.15bn; defence ~$0.35bn; schools/boarding/childcare ~$1.25bn. Outsourced portions counted under Catering.", "Channel sales"),
    Assumption("conv_food_retail_sales", "Petrol & convenience — food + non-alc beverage retail sales only (incl. GST; ex-fuel, ex-tobacco, ex-alcohol)", "AUD bn", 5.3, 6.3, 7.3,
               "AACS: convenience merchandise sales ~$11bn+ ex-fuel; food/drinks ~55-60% share ex-tobacco; fresh-food-to-go the growth segment", "Channel sales"),
    # --- Conversion factors -------------------------------------------------
    Assumption("gst_divisor", "GST divisor for GST-inclusive channel figures", "x", 1.1, 1.1, 1.1,
               "10% GST; ABS turnover and system sales quoted GST-inclusive; IBISWorld revenue treated ex-GST", "Conversion factors"),
    Assumption("rest_cafe_alcohol_share", "Alcohol share of restaurant & café sales (excluded)", "%", 0.14, 0.10, 0.08,
               "Licensed restaurants sell wine/beer; cafés minimal. Note low/base/high ordered so 'low' scenario = larger exclusion", "Conversion factors"),
    Assumption("pubs_food_share", "Food + non-alc beverage share of pub/bar revenue", "%", 0.27, 0.31, 0.35,
               "Pubs earn most revenue from liquor & gaming; dining is ~25-35% and rising (gastropub trend, IBISWorld)", "Conversion factors"),
    Assumption("clubs_food_share", "Food + non-alc beverage share of club revenue", "%", 0.26, 0.30, 0.34,
               "Clubs: gaming is the largest revenue line; bistro/function food ~25-35%", "Conversion factors"),
    Assumption("cogs_full_service", "Food COGS % of food sales — restaurants, cafés, hotels", "%", 0.28, 0.30, 0.33,
               "Industry benchmark food cost 28-33% of food revenue", "Conversion factors"),
    Assumption("cogs_qsr", "Food & packaging COGS % — takeaway/QSR (ex-McDonald's)", "%", 0.29, 0.31, 0.33,
               "QSR food + paper typically 29-33% of sales", "Conversion factors"),
    Assumption("mcd_food_paper_pct", "McDonald's food & paper % of system sales (= Martin Brower throughput)", "%", 0.30, 0.32, 0.34,
               "McDonald's company-operated food & paper globally ~30-33% of sales; all volume flows via Martin Brower", "Conversion factors"),
    Assumption("cogs_pubs_clubs", "Food COGS % of food sales — pubs & clubs", "%", 0.30, 0.32, 0.34,
               "Pub bistro food cost benchmark", "Conversion factors"),
    Assumption("cogs_catering", "Food COGS % of catering revenue", "%", 0.30, 0.34, 0.38,
               "Caterers: food input share of contract revenue higher than restaurants (less front-of-house)", "Conversion factors"),
    Assumption("conv_wholesale_pct", "Wholesale purchase cost % of convenience food/bev retail price", "%", 0.68, 0.72, 0.76,
               "P&C food/bev retail gross margin ~24-32%", "Conversion factors"),
    # --- % of purchases flowing via foodservice distributors ----------------
    Assumption("dist_share_full_service", "% via distributors — restaurants & cafés", "%", 0.65, 0.72, 0.80,
               "Remainder: direct from producers/manufacturers, markets, cash & carry, retail top-up shopping", "Distributor share of purchases"),
    Assumption("dist_share_qsr", "% via distributors — takeaway/QSR ex-McDonald's", "%", 0.75, 0.82, 0.88,
               "Chains route nearly all volume through contracted distributors; independents less", "Distributor share of purchases"),
    Assumption("dist_share_pubs_clubs", "% via distributors — pubs & clubs (food only)", "%", 0.70, 0.78, 0.85,
               "Broadline + fresh specialist coverage high in venues", "Distributor share of purchases"),
    Assumption("dist_share_hotels", "% via distributors — hotels & accommodation", "%", 0.65, 0.72, 0.80,
               "Group procurement contracts with broadliners common", "Distributor share of purchases"),
    Assumption("dist_share_catering", "% via distributors — catering", "%", 0.60, 0.68, 0.75,
               "Large caterers (Compass, Sodexo, ISS) buy part-direct from manufacturers", "Distributor share of purchases"),
    Assumption("dist_share_institutional", "% via distributors — institutional self-operated", "%", 0.78, 0.85, 0.90,
               "Government tenders typically awarded to distributors (state health contracts a stated PFD/Bidfood strength)", "Distributor share of purchases"),
    Assumption("dist_share_convenience", "% via distributors/wholesalers — petrol & convenience food/bev", "%", 0.78, 0.85, 0.92,
               "The Distributors, Metcash C&I/Campbells, PFD/Bidfood service this channel; some direct-store-delivery by manufacturers (drinks, bread, dairy)", "Distributor share of purchases"),
    # --- Supply side: distributor revenues (AUD bn, FY2026) ------------------
    Assumption("sup_bidfood", "Bidfood Australia revenue (AU-only, ex-NZ)", "AUD bn", 2.7, 2.9, 3.1,
               "PFD competitive-landscape deck (2026): Bidfood AU ~$2.7bn F25 calculated from Bidcorp 2025 investor day (Australasia less NZ); EBIT 8.9%, 40+ branches. Rolled ~6% to FY26. SUPERSEDES IBISWorld ~$3.9bn, which conflated Australasia (AU+NZ)", "Supply side — distributor revenue"),
    Assumption("sup_pfd", "PFD Food Services revenue (Woolworths-controlled since 2021, still foodservice-only)", "AUD bn", 3.3, 3.4, 3.5,
               "~$3.4bn FY26 (owner market intelligence; growth QSR-led via Guzman y Gomez contract). Corroborated by PFD competitive-landscape deck: $3.2bn foodservice revenue F25 (~9% share of $33.7bn addressable), EBIT 3.1%, 53 branches", "Supply side — distributor revenue"),
    Assumption("sup_superior", "Superior Food Group (Metcash) revenue", "AUD bn", 1.35, 1.45, 1.55,
               "PFD deck / Metcash H1 2025 investor day: $1.3bn foodservice revenue F25 (~4% share), EBIT 2.7%, 32 branches; Metcash FY26 FS&C +14% ex-tobacco includes convenience — Superior alone est. ~$1.45bn FY26", "Supply side — distributor revenue"),
    Assumption("sup_buying_groups", "Countrywide + NAFDA + The Distributors — member distributor combined sales", "AUD bn", 6.3, 7.0, 7.7,
               "IFDA: members of the three groups purchase & on-sell ~$5.5bn (2020), escalated ~4%/yr to FY26. Note: group entities themselves report only ~$0.3bn (Countrywide) as they book rebates/charges, not member turnover", "Supply side — distributor revenue"),
    Assumption("sup_other_qsr_logistics", "Other dedicated QSR contract distribution (KFC/Yum, Hungry Jack's, Subway et al. volume not via broadliners above)", "AUD bn", 0.95, 1.25, 1.55,
               "Estimate from other-QSR demand channel less share already inside PFD/Bidfood", "Supply side — distributor revenue"),
    Assumption("sup_conv_wholesale", "Convenience-channel wholesale not in buying groups (Metcash Campbells/C&I food-bev share etc.)", "AUD bn", 0.85, 1.05, 1.25,
               "Metcash Food ex-supermarkets convenience wholesale, food & non-alc share, est.; Metcash FS&C segment growing strongly", "Supply side — distributor revenue"),
    Assumption("sup_fresh_specialists", "Non-aligned fresh specialists (produce, meat, seafood, dairy, bakery distributors)", "AUD bn", 3.4, 4.0, 4.7,
               "PFD deck: 600+ specialised & regional providers hold ~75% of the segment; named specialty examples Moco ~$174m, Foodlink ~$270m, Galipo ~$260m, plus TasFoods, Global, Cadell, Red Funnel et al. — supports a larger tail than earlier estimate", "Supply side — distributor revenue"),
    Assumption("sup_unaligned_independents", "Unaligned independent & ethnic foodservice wholesalers", "AUD bn", 1.9, 2.5, 3.1,
               "Asian/Mediterranean restaurant supply chains largely outside IFDA groups; cash & carry hybrids — raised in line with PFD deck's 600+ provider count", "Supply side — distributor revenue"),
    Assumption("sup_overlap_adjustment", "Overlap adjustment (specialists that are also buying-group members, double-count risk)", "AUD bn", -0.8, -0.5, -0.3,
               "Some fresh specialists/independents are Countrywide or NAFDA members; negative = deduction", "Supply side — distributor revenue"),
    # --- Buying-group split (feeds Market Shares sheet only) ----------------
    Assumption("bg_split_countrywide", "Countrywide share of combined buying-group member sales", "%", 0.54, 0.54, 0.54,
               "Countrywide is the largest group (~90+ member distributors nationally); est. split of the combined IFDA figure", "Buying-group split (Market Shares sheet)"),
    Assumption("bg_split_nafda", "NAFDA share of combined buying-group member sales", "%", 0.31, 0.31, 0.31,
               "NAFDA represents 65 independently owned distributors (nafda.com.au)", "Buying-group split (Market Shares sheet)"),
    Assumption("bg_split_thedistributors", "The Distributors share of combined buying-group member sales", "%", 0.15, 0.15, 0.15,
               "The Distributors: ~30 member warehouses, route trade to convenience/petrol & independent retail", "Buying-group split (Market Shares sheet)"),
]

ASSUMPTION_ROW = {}  # code -> Assumptions sheet row (filled when writing)

# ---------------------------------------------------------------------------
# Named variants: run the SAME model with alternative assumption sets.
#   python3 build_model.py                      -> central version
#   python3 build_model.py --variant pfd-largest
# Each variant overrides (low, base, high) for selected assumptions and writes
# its own workbook (suffix = variant name). The central model is untouched.
# ---------------------------------------------------------------------------
VARIANTS = {
    "bidfood-ibisworld": {
        "title": "Counter-case: Bidfood AU really is ~$4.15bn (IBISWorld basis)",
        "narrative": (
            "The central model now uses Bidfood AU ~$2.9bn, from the PFD competitive-landscape deck's "
            "$2.7bn F25 (Bidcorp 2025 investor day, Australasia less NZ). This counter-case tests the "
            "prior view: if IBISWorld's ~$3.9bn 2025 figure for Bidfood Australia Limited was genuinely "
            "AU-only foodservice revenue, Bidfood (~$4.15bn FY26) remains the #1 distributor ahead of "
            "PFD, and the unattributed long tail shrinks accordingly."
        ),
        "overrides": {
            "sup_bidfood": (3.9, 4.15, 4.4,
                            "VARIANT: IBISWorld-basis Bidfood AU ~$3.9bn 2025 rolled to FY26 — the "
                            "pre-slide central estimate; central model now uses $2.9bn (PFD deck basis)"),
        },
    },
    "buying-groups-overstated": {
        "title": "IFDA buying-group member sales are overstated / shrinking",
        "narrative": (
            "The $5.5bn IFDA member-turnover figure is self-reported and dates from 2020; the central model "
            "escalates it blind to $7.0bn. Meanwhile Metcash/Superior has been acquiring independent "
            "distributors — some of them group members — so the networks may have shrunk, and overlap with "
            "the fresh-specialist estimate may be larger. This variant holds member sales near the original "
            "figure and deepens the overlap deduction."
        ),
        "overrides": {
            "sup_buying_groups": (5.2, 5.8, 6.4,
                                  "VARIANT: IFDA $5.5bn (2020) barely grown — member churn to Superior/Metcash "
                                  "offsets food inflation; central model uses $7.0bn"),
            "sup_overlap_adjustment": (-1.1, -0.8, -0.5,
                                       "VARIANT: deeper overlap deduction — more specialists assumed to be "
                                       "double-counted group members; central model uses -$0.5bn"),
        },
    },
    "disintermediation": {
        "title": "Chains and large caterers shift to direct-from-manufacturer supply",
        "narrative": (
            "Structural threat case: big QSR chains, contract caterers (Compass, Sodexo, ISS) and venue "
            "groups increasingly buy direct from manufacturers/producers, cutting distributors out. "
            "Distributor share of purchases drops 6-8 points in full service, QSR and catering. The demand "
            "build falls toward the supply build — if true, the central demand-side conversion assumptions "
            "are too generous."
        ),
        "overrides": {
            "dist_share_full_service": (0.58, 0.66, 0.73,
                                        "VARIANT: -6pts — more direct/markets/cash & carry purchasing; "
                                        "central model uses 72% base"),
            "dist_share_qsr": (0.68, 0.74, 0.80,
                               "VARIANT: -8pts — chains contract more volume direct to manufacturers; "
                               "central model uses 82% base"),
            "dist_share_catering": (0.52, 0.60, 0.68,
                                    "VARIANT: -8pts — large caterers expand direct procurement; "
                                    "central model uses 68% base"),
        },
    },
    "long-tail-larger": {
        "title": "The fragmented long tail is bigger than estimated",
        "narrative": (
            "The demand build sits ~$1.6bn above the supply build in the central case. This variant tests "
            "the explanation that the unattributed tail — especially Asian/ethnic foodservice wholesalers "
            "supplying independent restaurants (nearly invisible in public data) and fresh specialists — is "
            "larger than estimated. If the builds converge near the demand figure, the central midpoint is "
            "conservative."
        ),
        "overrides": {
            "sup_unaligned_independents": (2.7, 3.3, 3.9,
                                           "VARIANT: ethnic/independent wholesale channel materially larger; "
                                           "central model uses $2.5bn base"),
            "sup_fresh_specialists": (4.4, 5.0, 5.7,
                                      "VARIANT: produce/meat/seafood specialist tail larger; "
                                      "central model uses $4.0bn base"),
        },
    },
}


def apply_variant(name: str) -> dict:
    """Mutates ASSUMPTIONS with the variant's overrides. Returns the variant spec."""
    spec = VARIANTS[name]
    for code, (lo, base, hi, note) in spec["overrides"].items():
        a = next(x for x in ASSUMPTIONS if x.code == code)
        a.low, a.base, a.high = lo, base, hi
        a.source = f"{note}. [Central model: {a.source}]"
    return spec


# ---------------------------------------------------------------------------
# Demand-side channel definitions
# Each channel: label, note, python fn(get), excel formula fn(col)
# get(code) returns the scenario value; A(code, col) returns "Assumptions!$D$n"
# ---------------------------------------------------------------------------
def A(code: str, col: str) -> str:
    return f"Assumptions!${col}${ASSUMPTION_ROW[code]}"


CHANNELS = [
    ("Restaurants & cafés",
     "Turnover ex-GST, ex-alcohol x COGS x % via distributors",
     lambda g: g("rest_cafe_sales") / g("gst_divisor") * (1 - g("rest_cafe_alcohol_share")) * g("cogs_full_service") * g("dist_share_full_service"),
     lambda c: f"={A('rest_cafe_sales',c)}/{A('gst_divisor',c)}*(1-{A('rest_cafe_alcohol_share',c)})*{A('cogs_full_service',c)}*{A('dist_share_full_service',c)}"),
    ("Takeaway & QSR (ex-McDonald's)",
     "(Takeaway turnover - McDonald's) ex-GST x food & packaging COGS x % via distributors",
     lambda g: (g("takeaway_sales") - g("mcd_system_sales")) / g("gst_divisor") * g("cogs_qsr") * g("dist_share_qsr"),
     lambda c: f"=({A('takeaway_sales',c)}-{A('mcd_system_sales',c)})/{A('gst_divisor',c)}*{A('cogs_qsr',c)}*{A('dist_share_qsr',c)}"),
    ("McDonald's (via Martin Brower)",
     "System sales ex-GST x food & paper %; 100% via dedicated distributor",
     lambda g: g("mcd_system_sales") / g("gst_divisor") * g("mcd_food_paper_pct"),
     lambda c: f"={A('mcd_system_sales',c)}/{A('gst_divisor',c)}*{A('mcd_food_paper_pct',c)}"),
    ("Pubs & bars (food + non-alc bev)",
     "Industry revenue x food share x COGS x % via distributors",
     lambda g: g("pubs_revenue") * g("pubs_food_share") * g("cogs_pubs_clubs") * g("dist_share_pubs_clubs"),
     lambda c: f"={A('pubs_revenue',c)}*{A('pubs_food_share',c)}*{A('cogs_pubs_clubs',c)}*{A('dist_share_pubs_clubs',c)}"),
    ("Licensed & sporting clubs (food + non-alc bev)",
     "Industry revenue x food share x COGS x % via distributors",
     lambda g: g("clubs_revenue") * g("clubs_food_share") * g("cogs_pubs_clubs") * g("dist_share_pubs_clubs"),
     lambda c: f"={A('clubs_revenue',c)}*{A('clubs_food_share',c)}*{A('cogs_pubs_clubs',c)}*{A('dist_share_pubs_clubs',c)}"),
    ("Hotels & accommodation F&B",
     "Food sales x COGS x % via distributors",
     lambda g: g("hotel_fnb_food_sales") * g("cogs_full_service") * g("dist_share_hotels"),
     lambda c: f"={A('hotel_fnb_food_sales',c)}*{A('cogs_full_service',c)}*{A('dist_share_hotels',c)}"),
    ("Catering, stadiums, events, airline, remote camps",
     "Catering revenue x food COGS x % via distributors",
     lambda g: g("catering_revenue") * g("cogs_catering") * g("dist_share_catering"),
     lambda c: f"={A('catering_revenue',c)}*{A('cogs_catering',c)}*{A('dist_share_catering',c)}"),
    ("Institutional self-operated (hospitals, aged care, prisons, defence, education, other gov't)",
     "Food procurement spend x % via distributors (spend already at wholesale prices)",
     lambda g: g("institutional_food_spend") * g("dist_share_institutional"),
     lambda c: f"={A('institutional_food_spend',c)}*{A('dist_share_institutional',c)}"),
    ("Petrol & convenience (food + non-alc bev only)",
     "Retail sales ex-GST x wholesale cost % x % via distributors/wholesalers",
     lambda g: g("conv_food_retail_sales") / g("gst_divisor") * g("conv_wholesale_pct") * g("dist_share_convenience"),
     lambda c: f"={A('conv_food_retail_sales',c)}/{A('gst_divisor',c)}*{A('conv_wholesale_pct',c)}*{A('dist_share_convenience',c)}"),
]
MCD_CHANNEL_IDX = 2  # index of the McDonald's row in CHANNELS

SUPPLY_ROWS = [  # (assumption code or None for Martin Brower link, label)
    ("sup_bidfood", "Bidfood Australia"),
    ("sup_pfd", "PFD Food Services"),
    ("sup_superior", "Superior Food Group (Metcash)"),
    ("sup_buying_groups", "Countrywide + NAFDA + The Distributors (member sales)"),
    (None, "Martin Brower Australia (McDonald's dedicated — linked to demand build)"),
    ("sup_other_qsr_logistics", "Other dedicated QSR contract distribution"),
    ("sup_conv_wholesale", "Convenience wholesale outside buying groups (Metcash C&I etc.)"),
    ("sup_fresh_specialists", "Non-aligned fresh specialists (produce/meat/seafood/dairy)"),
    ("sup_unaligned_independents", "Unaligned independent & ethnic wholesalers"),
    ("sup_overlap_adjustment", "Less: overlap adjustment"),
]


# ---------------------------------------------------------------------------
# Distributor x segment mix (feeds the Market Shares sheet)
# Channel indices follow CHANNELS order:
# 0 restaurants/cafés, 1 takeaway/QSR ex-McD, 2 McDonald's, 3 pubs, 4 clubs,
# 5 hotels, 6 catering, 7 institutional, 8 petrol & convenience
# Mixes are estimates from each player's stated customer base (see notes);
# each must sum to 100%.
# ---------------------------------------------------------------------------
DISTRIBUTORS = [
    # (name, revenue kind, mix {channel_idx: share}, note)
    ("Bidfood Australia", ("assumption", "sup_bidfood"),
     {0: .33, 3: .11, 4: .06, 5: .08, 6: .16, 7: .24, 8: .02},
     "Has EXITED chain QSR (per Bid Corp reporting — margin-over-volume strategy: 8.9% EBIT F25, the highest of the majors); strongest in institutional/government contracts (health, aged care, defence), pubs/clubs and independent restaurants; 40+ branches"),
    ("Countrywide member distributors", ("bg_split", "bg_split_countrywide"),
     {0: .35, 1: .10, 3: .10, 4: .05, 5: .04, 6: .12, 7: .19, 8: .05},
     "~90+ independent members; skew to independent cafés/restaurants, regional pubs/clubs and regional institutional"),
    ("PFD Food Services", ("assumption", "sup_pfd"),
     {0: .30, 1: .26, 3: .07, 4: .04, 5: .04, 6: .08, 7: .14, 8: .07},
     "Seafood heritage, national branch network; strongest in chain QSR supply — recent growth driven by the Guzman y Gomez contract — plus petrol & convenience foodservice"),
    ("NAFDA member distributors", ("bg_split", "bg_split_nafda"),
     {0: .33, 1: .10, 3: .08, 4: .05, 5: .04, 6: .12, 7: .22, 8: .06},
     "65 independent members; procurement group strength in institutional (health, education, corrections) and independent venues"),
    ("Martin Brower Australia", ("mcd_link", None),
     {2: 1.0},
     "McDonald's dedicated supply chain — 100% of revenue is the McDonald's channel"),
    ("Superior Food Group (Metcash)", ("assumption", "sup_superior"),
     {0: .30, 1: .20, 3: .05, 4: .03, 5: .05, 6: .25, 7: .10, 8: .02},
     "Metcash disclosure: ~20,000 customers incl. QSR, corporate caterers, cafés, restaurants, hotels — hence QSR/catering skew"),
    ("The Distributors member warehouses", ("bg_split", "bg_split_thedistributors"),
     {0: .15, 1: .05, 3: .05, 4: .03, 8: .72},
     "Route-trade group: petrol & convenience, corner stores, kiosks; small foodservice share"),
]

for _name, _, _mix, _ in DISTRIBUTORS:
    assert abs(sum(_mix.values()) - 1.0) < 1e-9, f"mix for {_name} != 100%"


def distributor_revenue(scenario: str, kind_code) -> float:
    kind, code = kind_code
    g = getter(scenario)
    if kind == "assumption":
        return g(code)
    if kind == "bg_split":
        return g("sup_buying_groups") * g(code)
    return CHANNELS[MCD_CHANNEL_IDX][2](g)  # mcd_link


def market_share_matrix(scenario: str):
    """Returns (rows, residual, channel_totals): named-distributor AUD bn by
    channel, plus per-channel residual for all other distributors."""
    ch_totals = demand_channels(scenario)
    rows = []
    for name, kind_code, mix, _ in DISTRIBUTORS:
        rev = distributor_revenue(scenario, kind_code)
        rows.append((name, [rev * mix.get(i, 0.0) for i in range(len(CHANNELS))]))
    residual = [ch_totals[i] - sum(r[1][i] for r in rows) for i in range(len(CHANNELS))]
    return rows, residual, ch_totals


# ---------------------------------------------------------------------------
# Python-side computation (mirrors the Excel formulas)
# ---------------------------------------------------------------------------
def getter(scenario: str, overrides: dict | None = None):
    lookup = {a.code: a.val(scenario) for a in ASSUMPTIONS}
    if overrides:
        lookup.update(overrides)
    return lambda code: lookup[code]


def demand_channels(scenario: str, overrides: dict | None = None) -> list[float]:
    g = getter(scenario, overrides)
    return [fn(g) for _, _, fn, _ in CHANNELS]


def demand_total(scenario: str, include_mcd: bool = True, overrides: dict | None = None) -> float:
    vals = demand_channels(scenario, overrides)
    if not include_mcd:
        vals[MCD_CHANNEL_IDX] = 0.0
    return sum(vals)


# distributor-share assumption applied to each channel (None = closed channel, share 1.0)
CHANNEL_DIST_SHARE = ["dist_share_full_service", "dist_share_qsr", None,
                      "dist_share_pubs_clubs", "dist_share_pubs_clubs", "dist_share_hotels",
                      "dist_share_catering", "dist_share_institutional", "dist_share_convenience"]


def addressable_total(scenario: str) -> float:
    """Total addressable B2B food & non-alc purchases pool — channel purchases
    BEFORE applying '% via distributors'. Comparable to the ~$33.7bn (F25)
    'addressable B2B food market' in PFD's competitive-landscape deck."""
    g = getter(scenario)
    vals = demand_channels(scenario)
    return sum(v / (g(code) if code else 1.0) for v, code in zip(vals, CHANNEL_DIST_SHARE))


def supply_total(scenario: str, include_mcd: bool = True, overrides: dict | None = None) -> float:
    g = getter(scenario, overrides)
    total = sum(g(code) for code, _ in SUPPLY_ROWS if code is not None)
    if include_mcd:
        total += CHANNELS[MCD_CHANNEL_IDX][2](g)  # Martin Brower = McD demand value
    return total


# ---------------------------------------------------------------------------
# Excel workbook
# ---------------------------------------------------------------------------
H_FILL = PatternFill("solid", fgColor="1F3864")
H_FONT = Font(color="FFFFFF", bold=True)
SEC_FILL = PatternFill("solid", fgColor="D6E4F0")
SEC_FONT = Font(bold=True)
TOT_FILL = PatternFill("solid", fgColor="FFF2CC")
TOT_FONT = Font(bold=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUM = "0.00"
PCT = "0.0%"


def style_header(ws, row, cols):
    for col in cols:
        cell = ws[f"{col}{row}"]
        cell.fill = H_FILL
        cell.font = H_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=True)


VARIANT_NOTE = None  # set when running a named variant


def write_readme(wb):
    ws = wb.active
    ws.title = "Read Me"
    ws.column_dimensions["A"].width = 118
    lines = [
        ("Australia Food Distribution Market Model — ex-alcohol, ex-supermarket retail (FY2026, AUD billions)", True),
    ]
    if VARIANT_NOTE:
        lines += [("", False), (f"*** VARIANT RUN: {VARIANT_NOTE} ***", True), ("", False)]
    lines += [
        ("", False),
        ("WHAT THIS SIZES: the wholesale revenue pool of foodservice distributors — companies like Bidfood, PFD,", False),
        ("Superior Food (Metcash), Countrywide & NAFDA member distributors, The Distributors, and Martin Brower —", False),
        ("supplying cafés, restaurants, takeaway/QSR (incl. McDonald's), pubs, clubs, hotels, petrol & convenience", False),
        ("(food/bev only), catering, stadiums, hospitals, aged care, prisons, defence, schools and government.", False),
        ("Excludes: alcohol distribution, supermarket/grocery retail supply, and fuel/tobacco in the P&C channel.", False),
        ("", False),
        ("METHOD: two independent builds, triangulated.", False),
        ("  1. Demand side (sheet 'Demand Build'): channel spend -> strip GST & alcohol -> food COGS % -> % via distributors.", False),
        ("  2. Supply side (sheet 'Supply Build'): sum of distributor revenues + long-tail estimates - overlap.", False),
        ("The 'Summary' sheet shows both, including and excluding McDonald's (McDonald's volume = Martin Brower).", False),
        ("", False),
        ("HOW TO USE: change any Low/Base/High value on the 'Assumptions' sheet — every calculation sheet is", False),
        ("formula-linked and recalculates. Low/High columns are coherent bear/bull scenarios (all assumptions moved", False),
        ("together), so treat them as bounds, not a confidence interval.", False),
        ("", False),
        ("KEY SOURCES: ABS cafés/restaurants/takeaway turnover ($66.3bn FY25 rolled to ~$70bn FY26); IBISWorld company", False),
        ("profiles (Bidfood ~$3.9bn, PFD ~$3.0bn, 2025) and industry reports (Pubs $20.0bn 2025, Catering $12.7bn);", False),
        ("Metcash ASX announcement Feb-2024 (Superior Food $1.3bn LTM revenue, 'third-largest'); IFDA (Countrywide +", False),
        ("NAFDA + The Distributors members on-sell ~$5.5bn, 2020); Statista (McDonald's AU ~980+ restaurants).", False),
        ("See README.md in the repository for full source list and links.", False),
        ("", False),
        ("This is an estimate model: single-point 'right answers' do not exist publicly for this market; the value is", False),
        ("in the transparent assumption set. Generated by build_model.py — regenerate with: python3 build_model.py", False),
    ]
    for i, (text, bold) in enumerate(lines, start=1):
        ws[f"A{i}"] = text
        if bold:
            ws[f"A{i}"].font = Font(bold=True, size=13)


def write_assumptions(wb):
    ws = wb.create_sheet("Assumptions")
    widths = {"A": 26, "B": 72, "C": 9, "D": 9, "E": 9, "F": 9, "G": 95}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.append(["Code", "Assumption", "Unit", "Low (bear)", "Base", "High (bull)", "Source / rationale"])
    style_header(ws, 1, "ABCDEFG")
    row = 2
    section = None
    for a in ASSUMPTIONS:
        if a.section != section:
            section = a.section
            ws[f"A{row}"] = section
            for col in "ABCDEFG":
                ws[f"{col}{row}"].fill = SEC_FILL
            ws[f"A{row}"].font = SEC_FONT
            row += 1
        ws[f"A{row}"] = a.code
        ws[f"B{row}"] = a.label
        ws[f"C{row}"] = a.unit
        for col, scen in (("D", "low"), ("E", "base"), ("F", "high")):
            c = ws[f"{col}{row}"]
            c.value = a.val(scen)
            c.number_format = PCT if a.unit == "%" else NUM
            c.border = BORDER
        ws[f"G{row}"] = a.source
        ws[f"B{row}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws[f"G{row}"].alignment = Alignment(wrap_text=True, vertical="top")
        ASSUMPTION_ROW[a.code] = row
        row += 1
    ws.freeze_panes = "A2"


def write_demand(wb):
    ws = wb.create_sheet("Demand Build")
    widths = {"A": 58, "B": 78, "C": 12, "D": 12, "E": 12}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.append(["Channel", "Calculation", "Low (bear)", "Base", "High (bull)"])
    style_header(ws, 1, "ABCDE")
    row = 2
    for label, note, _, xfn in CHANNELS:
        ws[f"A{row}"] = label
        ws[f"B{row}"] = note
        for col, scen in (("C", "low"), ("D", "base"), ("E", "high")):
            c = ws[f"{col}{row}"]
            c.value = xfn(SCEN_COL[scen])
            c.number_format = NUM
            c.border = BORDER
        ws[f"A{row}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws[f"B{row}"].alignment = Alignment(wrap_text=True, vertical="top")
        row += 1
    first, last = 2, row - 1
    mcd_row = first + MCD_CHANNEL_IDX
    for label, formula in [
        ("TOTAL demand-side — INCLUDING McDonald's", "=SUM({c}{f}:{c}{l})"),
        ("TOTAL demand-side — EXCLUDING McDonald's", "=SUM({c}{f}:{c}{l})-{c}{m}"),
    ]:
        ws[f"A{row}"] = label
        for col in "CDE":
            c = ws[f"{col}{row}"]
            c.value = formula.format(c=col, f=first, l=last, m=mcd_row)
            c.number_format = NUM
            c.fill = TOT_FILL
            c.font = TOT_FONT
        ws[f"A{row}"].font = TOT_FONT
        ws[f"A{row}"].fill = TOT_FILL
        row += 1
    ws[f"A{row + 1}"] = "All figures AUD billions, FY2026 basis (year ended 30 June 2026; some anchors extrapolated from FY25/CY25 data). Distributor revenue = venues' purchase cost of food & non-alcoholic beverages bought through distributors."
    return {"mcd_row": mcd_row, "total_incl_row": last + 1, "total_excl_row": last + 2}


def write_supply(wb, demand_refs):
    ws = wb.create_sheet("Supply Build")
    widths = {"A": 62, "B": 12, "C": 12, "D": 12, "E": 90}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.append(["Distributor / segment", "Low (bear)", "Base", "High (bull)", "Source / note"])
    style_header(ws, 1, "ABCDE")
    row = 2
    mcd_row = demand_refs["mcd_row"]
    mb_row = None
    for code, label in SUPPLY_ROWS:
        ws[f"A{row}"] = label
        if code is None:  # Martin Brower — linked to McDonald's demand value
            mb_row = row
            for col, dcol in (("B", "C"), ("C", "D"), ("D", "E")):
                c = ws[f"{col}{row}"]
                c.value = f"='Demand Build'!{dcol}{mcd_row}"
                c.number_format = NUM
                c.border = BORDER
            ws[f"E{row}"] = "Equals McDonald's system sales ex-GST x food & paper % (Demand Build row); Martin Brower is McDonald's sole AU distributor"
        else:
            a = next(x for x in ASSUMPTIONS if x.code == code)
            for col, scen in (("B", "low"), ("C", "base"), ("D", "high")):
                c = ws[f"{col}{row}"]
                c.value = f"={A(code, SCEN_COL[scen])}"
                c.number_format = NUM
                c.border = BORDER
            ws[f"E{row}"] = a.source
        ws[f"A{row}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws[f"E{row}"].alignment = Alignment(wrap_text=True, vertical="top")
        row += 1
    first, last = 2, row - 1
    for label, formula in [
        ("TOTAL supply-side — INCLUDING McDonald's", "=SUM({c}{f}:{c}{l})"),
        ("TOTAL supply-side — EXCLUDING McDonald's", "=SUM({c}{f}:{c}{l})-{c}{m}"),
    ]:
        ws[f"A{row}"] = label
        for col in "BCD":
            c = ws[f"{col}{row}"]
            c.value = formula.format(c=col, f=first, l=last, m=mb_row)
            c.number_format = NUM
            c.fill = TOT_FILL
            c.font = TOT_FONT
        ws[f"A{row}"].font = TOT_FONT
        ws[f"A{row}"].fill = TOT_FILL
        row += 1
    return {"total_incl_row": last + 1, "total_excl_row": last + 2}


def write_summary(wb, d, s):
    ws = wb.create_sheet("Summary", 1)  # right after Read Me
    widths = {"A": 66, "B": 13, "C": 13, "D": 13}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws["A1"] = "Australian foodservice distribution market, ex-alcohol (AUD bn, FY2026)"
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([])
    ws.append(["", "Low (bear)", "Base", "High (bull)"])
    style_header(ws, 3, "ABCD")
    rows = [
        ("Demand-side build — incl. McDonald's", "='Demand Build'!{c}%d" % d["total_incl_row"], "CDE"),
        ("Supply-side build — incl. McDonald's", "='Supply Build'!{c}%d" % s["total_incl_row"], "BCD"),
        ("MARKET SIZE (midpoint of builds) — INCLUDING McDonald's", None, None),
        ("Demand-side build — excl. McDonald's", "='Demand Build'!{c}%d" % d["total_excl_row"], "CDE"),
        ("Supply-side build — excl. McDonald's", "='Supply Build'!{c}%d" % s["total_excl_row"], "BCD"),
        ("MARKET SIZE (midpoint of builds) — EXCLUDING McDonald's", None, None),
        ("Memo: McDonald's carve-out (Martin Brower throughput)", "='Demand Build'!{c}%d" % d["mcd_row"], "CDE"),
        ("Memo: addressable B2B food purchases pool, before % via distributors (PFD deck basis: $33.7bn F25)", "ADDRESSABLE", "CDE"),
    ]
    r = 4
    for label, template, srccols in rows:
        ws[f"A{r}"] = label
        if template == "ADDRESSABLE":
            for col, dcol, acol in zip("BCD", "CDE", "DEF"):
                terms = []
                for i, code in enumerate(CHANNEL_DIST_SHARE):
                    cell = f"'Demand Build'!{dcol}{2 + i}"
                    terms.append(f"{cell}/{A(code, acol)}" if code else cell)
                c = ws[f"{col}{r}"]
                c.value = "=" + "+".join(terms)
                c.number_format = NUM
                c.border = BORDER
            ws[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
            r += 1
            continue
        if template is None:  # midpoint = average of the two rows above
            for col in "BCD":
                c = ws[f"{col}{r}"]
                c.value = f"=AVERAGE({col}{r-2}:{col}{r-1})"
                c.number_format = NUM
                c.fill = TOT_FILL
                c.font = TOT_FONT
            ws[f"A{r}"].font = TOT_FONT
            ws[f"A{r}"].fill = TOT_FILL
        else:
            for col, src in zip("BCD", srccols):
                c = ws[f"{col}{r}"]
                c.value = template.format(c=src)
                c.number_format = NUM
                c.border = BORDER
        ws[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    ws[f"A{r+1}"] = ("Read as a range: the demand and supply builds bracket the answer; the midpoint is the headline. "
                     "'Low/High' move every assumption together (coherent bear/bull cases).")
    ws[f"A{r+1}"].alignment = Alignment(wrap_text=True)
    return {"summary_rows": (4, r - 1)}


def write_market_shares(wb, demand_refs):
    """Distributor x segment matrix. Block A: editable segment-mix %.
    Block B: implied AUD bn by segment (formula = revenue x mix), residual
    'all others' per channel, and market share per distributor."""
    ws = wb.create_sheet("Market Shares")
    n_ch = len(CHANNELS)
    ch_cols = [get_column_letter(3 + i) for i in range(n_ch)]     # C..K
    tot_col = get_column_letter(3 + n_ch)                          # L
    shr_col = get_column_letter(4 + n_ch)                          # M
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 12
    for c in ch_cols:
        ws.column_dimensions[c].width = 11.5
    ws.column_dimensions[tot_col].width = 11
    ws.column_dimensions[shr_col].width = 11
    short = ["Restaurants & cafés", "Takeaway/QSR ex-McD", "McDonald's", "Pubs & bars", "Clubs",
             "Hotels/accomm.", "Catering/events", "Institutional", "Petrol & convenience"]

    ws["A1"] = "Distributor x segment breakdown — BASE case, AUD bn (edit the mix % block; everything below recalculates)"
    ws["A1"].font = Font(bold=True, size=12)

    # ---- Block A: revenue + editable segment mix % -------------------------
    ws["A3"] = "Segment mix (% of each distributor's revenue) — estimates, editable"
    ws["A3"].font = SEC_FONT
    hdr = 4
    ws[f"A{hdr}"], ws[f"B{hdr}"] = "Distributor", "Revenue AUD bn"
    for i, c in enumerate(ch_cols):
        ws[f"{c}{hdr}"] = short[i]
    ws[f"{tot_col}{hdr}"] = "Mix total"
    style_header(ws, hdr, ["A", "B"] + ch_cols + [tot_col])
    mix_r0 = hdr + 1
    mcd_row = demand_refs["mcd_row"]
    for j, (name, (kind, code), mix, note) in enumerate(DISTRIBUTORS):
        r = mix_r0 + j
        ws[f"A{r}"] = name
        if kind == "assumption":
            ws[f"B{r}"] = f"={A(code, 'E')}"
        elif kind == "bg_split":
            ws[f"B{r}"] = f"={A('sup_buying_groups', 'E')}*{A(code, 'E')}"
        else:
            ws[f"B{r}"] = f"='Demand Build'!D{mcd_row}"
        ws[f"B{r}"].number_format = NUM
        for i, c in enumerate(ch_cols):
            cell = ws[f"{c}{r}"]
            cell.value = mix.get(i, 0.0)
            cell.number_format = "0%"
            cell.border = BORDER
        ws[f"{tot_col}{r}"] = f"=SUM(C{r}:{ch_cols[-1]}{r})"
        ws[f"{tot_col}{r}"].number_format = "0%"
        ws[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    mix_last = mix_r0 + len(DISTRIBUTORS) - 1

    # ---- Block B: implied AUD bn by segment --------------------------------
    b_hdr = mix_last + 2
    ws[f"A{b_hdr - 1}"] = "Implied distributor revenue by segment (AUD bn) and market share"
    ws[f"A{b_hdr - 1}"].font = SEC_FONT
    ws[f"A{b_hdr}"] = "Distributor"
    for i, c in enumerate(ch_cols):
        ws[f"{c}{b_hdr}"] = short[i]
    ws[f"{tot_col}{b_hdr}"] = "Total"
    ws[f"{shr_col}{b_hdr}"] = "Share"
    style_header(ws, b_hdr, ["A"] + ch_cols + [tot_col, shr_col])
    val_r0 = b_hdr + 1
    d_total_ref = f"'Demand Build'!D{demand_refs['total_incl_row']}"
    for j, (name, _, _, note) in enumerate(DISTRIBUTORS):
        r, mr = val_r0 + j, mix_r0 + j
        ws[f"A{r}"] = name
        for c in ch_cols:
            cell = ws[f"{c}{r}"]
            cell.value = f"=B{mr}*{c}{mr}"
            cell.number_format = NUM
            cell.border = BORDER
        ws[f"{tot_col}{r}"] = f"=SUM(C{r}:{ch_cols[-1]}{r})"
        ws[f"{tot_col}{r}"].number_format = NUM
        ws[f"{tot_col}{r}"].font = TOT_FONT
        ws[f"{shr_col}{r}"] = f"={tot_col}{r}/{d_total_ref}"
        ws[f"{shr_col}{r}"].number_format = PCT
        ws[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    val_last = val_r0 + len(DISTRIBUTORS) - 1

    # residual: all other distributors, per channel
    r = val_last + 1
    ws[f"A{r}"] = "All other distributors (fresh specialists, ethnic/independent wholesalers, other QSR logistics, convenience wholesale)"
    for i, c in enumerate(ch_cols):
        cell = ws[f"{c}{r}"]
        cell.value = f"='Demand Build'!D{2 + i}-SUM({c}{val_r0}:{c}{val_last})"
        cell.number_format = NUM
        cell.border = BORDER
    ws[f"{tot_col}{r}"] = f"=SUM(C{r}:{ch_cols[-1]}{r})"
    ws[f"{tot_col}{r}"].number_format = NUM
    ws[f"{shr_col}{r}"] = f"={tot_col}{r}/{d_total_ref}"
    ws[f"{shr_col}{r}"].number_format = PCT
    ws[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")

    r += 1
    ws[f"A{r}"] = "TOTAL MARKET (demand-side build, base)"
    for i, c in enumerate(ch_cols):
        cell = ws[f"{c}{r}"]
        cell.value = f"='Demand Build'!D{2 + i}"
        cell.number_format = NUM
        cell.fill = TOT_FILL
        cell.font = TOT_FONT
    ws[f"{tot_col}{r}"] = f"=SUM(C{r}:{ch_cols[-1]}{r})"
    ws[f"{tot_col}{r}"].number_format = NUM
    ws[f"{tot_col}{r}"].fill = TOT_FILL
    ws[f"{tot_col}{r}"].font = TOT_FONT
    ws[f"{shr_col}{r}"] = f"={tot_col}{r}/{d_total_ref}"
    ws[f"{shr_col}{r}"].number_format = PCT
    ws[f"A{r}"].font = TOT_FONT
    ws[f"A{r}"].fill = TOT_FILL

    # notes per distributor
    r += 2
    ws[f"A{r}"] = "Mix rationale (estimates — no distributor publishes segment revenue):"
    ws[f"A{r}"].font = SEC_FONT
    for name, _, _, note in DISTRIBUTORS:
        r += 1
        ws[f"A{r}"] = f"{name}: {note}"
        ws[f"A{r}"].alignment = Alignment(wrap_text=False)
    r += 2
    ws[f"A{r}"] = ("Shares are of the demand-side base build (incl. McDonald's). Buying groups (Countrywide, NAFDA, The Distributors) are networks of "
                   "independent distributors, not single companies — counted here as one entity each; their split of the combined IFDA figure is an assumption.")


def write_sensitivity(wb):
    """One-way sensitivity: swing each assumption low/high, others at base.
    Static values (computed in Python), on the base-case incl-McD demand build."""
    ws = wb.create_sheet("Sensitivity")
    widths = {"A": 72, "B": 14, "C": 14, "D": 14, "E": 14}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws["A1"] = "One-way sensitivity — demand-side total incl. McDonald's (AUD bn), all other assumptions at base"
    ws["A1"].font = Font(bold=True)
    ws.append([])
    ws.append(["Assumption", "At low", "At high", "Total swing", "Base total = %.1f" % demand_total("base")])
    style_header(ws, 3, "ABCD")
    base = demand_total("base")
    results = []
    for a in ASSUMPTIONS:
        if a.code.startswith("sup_") or a.low == a.high:
            continue
        lo = demand_total("base", overrides={a.code: a.low})
        hi = demand_total("base", overrides={a.code: a.high})
        results.append((a.label, lo, hi, abs(hi - lo)))
    results.sort(key=lambda x: -x[3])
    r = 4
    for label, lo, hi, swing in results:
        ws[f"A{r}"] = label
        for col, v in (("B", lo), ("C", hi), ("D", swing)):
            c = ws[f"{col}{r}"]
            c.value = round(v, 2)
            c.number_format = NUM
            c.border = BORDER
        ws[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    ws[f"A{r+1}"] = "Static table (regenerate via build_model.py). Base total: %.2f AUD bn." % base


# ---------------------------------------------------------------------------
# Cached-value injection
# openpyxl saves formulas WITHOUT their computed results. Desktop Excel
# recalculates on open, but preview-only viewers (Google Drive, claude.ai,
# Quick Look) show the stored cached values — i.e. zeros/blanks. So we
# evaluate every formula in Python and inject the result into the sheet XML.
# ---------------------------------------------------------------------------
class FormulaEvaluator:
    """Evaluates this workbook's formulas (assumption refs, SUM/AVERAGE
    ranges, cross-sheet and same-sheet cell refs, arithmetic)."""

    def __init__(self, wb):
        self.wb = wb
        self.cache = {}

    def cellval(self, sheet: str, addr: str):
        key = (sheet, addr)
        if key not in self.cache:
            v = self.wb[sheet][addr].value
            self.cache[key] = (
                self.evaluate(sheet, v) if isinstance(v, str) and v.startswith("=")
                else (v if v is not None else 0)
            )
        return self.cache[key]

    def evaluate(self, sheet: str, formula: str) -> float:
        f = formula.lstrip("=")
        xref = lambda mm: repr(self.cellval(mm.group(1), mm.group(2) + mm.group(3)))
        f = re.sub(r"'([^']+)'!\$?([A-Z])\$?(\d+)(?!\d)", xref, f)
        f = re.sub(r"(\w+)!\$?([A-Z])\$?(\d+)(?!\d)", xref, f)

        def rng(mm):
            fn, c1, r1, c2, r2 = mm.group(1), mm.group(2), int(mm.group(3)), mm.group(4), int(mm.group(5))
            out = [self.cellval(sheet, f"{get_column_letter(cc)}{rr}")
                   for cc in range(ord(c1) - 64, ord(c2) - 64 + 1)
                   for rr in range(r1, r2 + 1)]
            return repr(sum(out) if fn == "SUM" else sum(out) / len(out))

        f = re.sub(r"(SUM|AVERAGE)\(([A-Z])(\d+):([A-Z])(\d+)\)", rng, f)
        f = re.sub(r"(?<![A-Za-z0-9_.'!$])([A-Z])(\d+)(?!\d)",
                   lambda mm: repr(self.cellval(sheet, mm.group(1) + mm.group(2))), f)
        return eval(f)  # arithmetic on floats only at this point


XML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def inject_cached_values(path: Path) -> int:
    """Rewrite the xlsx, adding a cached <v> result to every formula cell."""
    wb = load_workbook(path)
    ev = FormulaEvaluator(wb)

    # map sheet name -> worksheet xml path inside the zip
    with zipfile.ZipFile(path) as z:
        book = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/xl/workbook.xml.rels".replace("xl/_rels/xl/", "xl/_rels/")))
        rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
        rid_target = {r.get("Id"): r.get("Target") for r in rels.iter(f"{{{rel_ns}}}Relationship")}
        doc_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        def target_path(t: str) -> str:  # rels targets may be absolute (/xl/...) or relative to xl/
            return t.lstrip("/") if t.startswith("/") else "xl/" + t

        sheet_file = {
            s.get("name"): target_path(rid_target[s.get(f"{{{doc_ns}}}id")])
            for s in book.iter(f"{{{XML_NS}}}sheet")
        }
        contents = {name: z.read(name) for name in z.namelist()}

    ET.register_namespace("", XML_NS)
    injected = 0
    for sheet_name, xml_path in sheet_file.items():
        root = ET.fromstring(contents[xml_path])
        changed = False
        for c in root.iter(f"{{{XML_NS}}}c"):
            if c.find(f"{{{XML_NS}}}f") is None:
                continue
            v = c.find(f"{{{XML_NS}}}v")  # openpyxl writes an EMPTY <v/> → previews show 0
            if v is None:
                v = ET.SubElement(c, f"{{{XML_NS}}}v")
            if not v.text:
                val = ev.cellval(sheet_name, c.get("r"))
                v.text = repr(round(float(val), 10))
                changed = True
                injected += 1
        if changed:
            contents[xml_path] = ET.tostring(root, xml_declaration=True, encoding="UTF-8")

    tmp = path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in contents.items():
            z.writestr(name, data)
    shutil.move(tmp, path)
    return injected


def self_check(path: Path) -> None:
    """Confirm the cached values a viewer will display match the Python model."""
    wb = load_workbook(path, data_only=True)
    checks = [
        ("Summary!C6", (demand_total("base", True) + supply_total("base", True)) / 2),
        ("Summary!C9", (demand_total("base", False) + supply_total("base", False)) / 2),
        ("Summary!C10", demand_channels("base")[MCD_CHANNEL_IDX]),
        ("Summary!C11", addressable_total("base")),
        ("Demand Build!D11", demand_total("base", True)),
        ("Supply Build!C12", supply_total("base", True)),
    ]
    for ref, expect in checks:
        sheet, addr = ref.split("!")
        got = wb[sheet][addr].value
        assert got is not None and abs(got - expect) < 1e-6, f"{ref}: {got} != {expect}"
    # Market Shares sheet: residual row non-negative, grand total ties to demand build
    rows, residual, _ = market_share_matrix("base")
    assert min(residual) > -1e-9, f"negative residual (named distributors exceed a channel): {residual}"
    ms = wb["Market Shares"]
    val_r0 = 4 + len(DISTRIBUTORS) + 3          # first value row in block B
    res_row = val_r0 + len(DISTRIBUTORS)
    tot_row = res_row + 1
    for i in range(len(CHANNELS)):
        col = get_column_letter(3 + i)
        assert abs(ms[f"{col}{res_row}"].value - residual[i]) < 1e-6, f"residual {col}"
    grand = ms[f"{get_column_letter(3 + len(CHANNELS))}{tot_row}"].value
    assert abs(grand - demand_total("base", True)) < 1e-6, "market-shares grand total != demand total"
    print(f"Self-check OK: cached values present and match model (e.g. Summary!C6 = {wb['Summary']['C6'].value:.2f}; market-share matrix ties out)")


def build_workbook() -> None:
    wb = Workbook()
    write_readme(wb)
    write_assumptions(wb)          # fills ASSUMPTION_ROW (needed by formulas)
    d = write_demand(wb)
    s = write_supply(wb, d)
    write_summary(wb, d, s)
    write_market_shares(wb, d)
    write_sensitivity(wb)
    wb.calculation.fullCalcOnLoad = True  # Excel recalcs on open after edits
    OUT_DIR.mkdir(exist_ok=True)
    wb.save(OUT_XLSX)
    n = inject_cached_values(OUT_XLSX)
    print(f"Injected cached values into {n} formula cells")
    self_check(OUT_XLSX)


def print_summary() -> None:
    print("Australian foodservice distribution market, ex-alcohol (AUD bn, FY2026)")
    print("=" * 74)
    hdr = f"{'':52s}{'Low':>7s}{'Base':>7s}{'High':>7s}"
    print(hdr)
    for incl, tag in [(True, "INCLUDING McDonald's"), (False, "EXCLUDING McDonald's")]:
        dvals = [demand_total(s, incl) for s in SCENARIOS]
        svals = [supply_total(s, incl) for s in SCENARIOS]
        mids = [(a + b) / 2 for a, b in zip(dvals, svals)]
        print(f"\n--- {tag} ---")
        print(f"{'Demand-side build':52s}" + "".join(f"{v:7.1f}" for v in dvals))
        print(f"{'Supply-side build':52s}" + "".join(f"{v:7.1f}" for v in svals))
        print(f"{'MARKET SIZE (midpoint)':52s}" + "".join(f"{v:7.1f}" for v in mids))
    mcd = [demand_channels(s)[MCD_CHANNEL_IDX] for s in SCENARIOS]
    print(f"\n{'Memo: McDonald''s carve-out (Martin Brower)':52s}" + "".join(f"{v:7.1f}" for v in mcd))
    addr = [addressable_total(s) for s in SCENARIOS]
    print(f"{'Memo: addressable B2B pool (pre-distributor-share)':52s}" + "".join(f"{v:7.1f}" for v in addr))
    print("\nChannel detail (base case, incl. McDonald's):")
    for (label, _, _, _), v in zip(CHANNELS, demand_channels("base")):
        print(f"  {label[:70]:72s}{v:6.2f}")
    print("\nEstimated market shares (base case, of demand-side build incl. McDonald's):")
    rows, residual, _ = market_share_matrix("base")
    total = demand_total("base", True)
    for name, vals in sorted(rows, key=lambda r: -sum(r[1])):
        rev = sum(vals)
        print(f"  {name:52s}{rev:6.2f} bn  {rev/total:6.1%}")
    print(f"  {'All other distributors':52s}{sum(residual):6.2f} bn  {sum(residual)/total:6.1%}")
    print(f"\nWorkbook written to: {OUT_XLSX}")


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="Build the AU food distribution market model workbook")
    ap.add_argument("--variant", choices=sorted(VARIANTS), default=None,
                    help="run a named alternative assumption set (central model if omitted)")
    args = ap.parse_args()
    if args.variant:
        spec = apply_variant(args.variant)
        VARIANT_NOTE = f"{args.variant} — {spec['title']}"
        OUT_XLSX = OUT_DIR / f"AU_food_distribution_market_model_{args.variant.replace('-', '_')}.xlsx"
        print(f"VARIANT: {args.variant} — {spec['title']}")
        print(spec["narrative"] + "\n")
    build_workbook()
    print_summary()
