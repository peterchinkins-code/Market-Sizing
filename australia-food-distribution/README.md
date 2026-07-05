# Australia Food Distribution Market Model (ex-alcohol)

Estimates the size of the Australian **foodservice distribution** market — the wholesale revenue pool of distributors such as **PFD Food Services, Bidfood, Superior Food (Metcash), Countrywide and NAFDA member distributors, The Distributors, and Martin Brower** — in **AUD billions, FY2025 basis**.

**In scope (demand channels):** cafés, restaurants, takeaway & QSR (including McDonald's), pubs, bars, licensed & sporting clubs, hotels/accommodation F&B, petrol & convenience (food and non-alcoholic beverages only), catering / stadiums / events / airline / remote camps, hospitals, aged care, prisons, defence, schools and other government food procurement.

**Out of scope:** alcohol distribution; supermarket/grocery retail supply (Coles, Woolworths, IGA retail); fuel and tobacco in the convenience channel.

## Headline results (base case, with bear/bull bounds)

| AUD bn, FY2025 | Bear | **Base** | Bull |
|---|---|---|---|
| Market size — **including McDonald's** | 20.2 | **25.0** | 30.8 |
| Market size — **excluding McDonald's** | 18.4 | **23.0** | 28.5 |
| Memo: McDonald's carve-out (≈ Martin Brower AU throughput) | 1.8 | **2.0** | 2.3 |

The headline is the midpoint of two independent builds that reconcile within ~8% in the base case:

| Build | Bear | Base | Bull |
|---|---|---|---|
| Demand-side (channel-by-channel), incl. McD | 19.6 | 26.0 | 34.0 |
| Supply-side (sum of distributors), incl. McD | 20.7 | 24.1 | 27.6 |

Channel detail, base case (AUD bn of distributor revenue): restaurants & cafés 7.4 · takeaway/QSR ex-McD 4.0 · McDonald's 2.0 · petrol & convenience 3.3 · catering/stadiums/events 2.9 · institutional (hospitals, aged care, prisons, defence, education) 2.9 · pubs & bars 1.6 · hotels 1.0 · clubs 0.9.

## Estimated market shares (base case)

Share of the demand-side build incl. McDonald's ($26.0bn). Buying groups (Countrywide, NAFDA, The Distributors) are networks of independent distributors counted as one entity each; no distributor publishes segment revenue, so the mixes are estimates (rationale on the Market Shares sheet).

| Distributor | Revenue AUD bn | Share | Largest segments |
|---|---|---|---|
| Bidfood Australia | 3.9 | ~15% | Restaurants/cafés, institutional, catering |
| Countrywide members | 3.6 | ~14% | Independent restaurants/cafés, regional institutional |
| PFD Food Services | 3.0 | ~12% | Restaurants/cafés, chain QSR, institutional |
| NAFDA members | 2.1 | ~8% | Restaurants/cafés, institutional |
| Martin Brower | 2.0 | ~8% | McDonald's (100%) |
| Superior Food (Metcash) | 1.45 | ~6% | Restaurants/cafés, catering, QSR |
| The Distributors members | 1.0 | ~4% | Petrol & convenience route trade |
| All others (fresh specialists, ethnic/independent wholesalers, other QSR logistics, convenience wholesale) | 8.9 | ~34% | — |

The full distributor × segment matrix (editable mix percentages) is on the **Market Shares** sheet of the workbook.

## Method

Two independent triangulated builds:

1. **Demand side** — for each channel: consumer/institutional spend → strip GST (where the source is GST-inclusive) and alcohol → apply food COGS % → apply "% of purchases flowing via distributors" (the remainder is bought direct from manufacturers/producers, at markets, cash & carry, or retail top-up).
2. **Supply side** — sum of known distributor revenues plus estimates for dedicated QSR logistics, non-aligned fresh specialists and unaligned independents, less an overlap adjustment.

McDonald's is isolated as its own channel (all volume flows through its dedicated distributor, Martin Brower), so the **excluding-McDonald's version is simply the total minus that channel** on both builds.

Bear/bull columns move *every* assumption together, so read them as coherent scenario bounds, not a statistical confidence interval.

## Files

- `build_model.py` — the whole model: every assumption (low/base/high + source note), both builds, sensitivity. Run `python3 build_model.py` to print the summary and regenerate the workbook.
- `output/AU_food_distribution_market_model.xlsx` — formula-driven workbook (sheets: Read Me, Summary, Assumptions, Demand Build, Supply Build, Sensitivity). Change any value on the Assumptions sheet and everything recalculates — no Python needed.
- `requirements.txt` — `openpyxl`.

## Key anchors and sources

**Supply side**
- Bidfood Australia revenue ≈ **$3.9bn** (2025) — [IBISWorld company profile](https://www.ibisworld.com/australia/company/bidfood-australia-limited/1619/); parent Bid Corp [reporting](https://www.bidcorp-reports.com/reports/integrated-report-2025/home.php)
- PFD Food Services revenue ≈ **$3.0bn** (2025) — [IBISWorld company profile](https://www.ibisworld.com/australia/company/pfd-food-services-pty-ltd/2474/)
- Superior Food Group revenue **$1.3bn** LTM Oct-2023, "Australia's third-largest food services distribution business" — [Metcash ASX announcement, Feb 2024](https://www.metcash.com/wp-content/uploads/2024/02/Metcash-announcement-Strategic-Acquisitions-and-Equity-Raise.pdf); [completion](https://www.c-store.com.au/metcash-completes-superior-foods-acquisition/); [ACCC clearance](https://www.accc.gov.au/media-release/metcashs-proposed-acquisition-of-superior-food-services-not-opposed)
- Countrywide + NAFDA + The Distributors members "purchase and on-sell around **$5.5bn**" (2020) — [IFDA](https://newsforthefoodlover.com/2020/10/10/introducing-independent-food-distributors-australia-ifda/); escalated ~4%/yr to FY25. Note the group entities book only fees/rebates (Countrywide entity revenue ≈ $0.3bn — [IBISWorld](https://www.ibisworld.com/australia/company/countrywide-australasia-limited/564589/)); member turnover is the market-relevant figure. [NAFDA](https://nafda.com.au/) represents 65 independent distributors.
- Martin Brower Australia is McDonald's dedicated AU distributor — [IBISWorld profile](https://www.ibisworld.com/australia/company/martin-brower-australia-holdings-pty-ltd/524462/); [Martin Brower AU](https://martinbrower.com.au/logistics). Modelled as McDonald's system sales × food & paper %, rather than an independent revenue estimate.

**Demand side**
- Cafés, restaurants & takeaway turnover **$66.3bn FY25** (+2.5% yoy), ~**89,000 businesses** — [ABS via Restaurant & Catering Australia](https://www.rca.asn.au/homepage-news-gallery/australians-still-dining-out-what-the-latest-abs-data-tells-us-about-hospitality-spend); [Tourism Research Australia](https://www.tra.gov.au/en/economic-analysis/tourism-businesses-in-australia)
- Pubs, bars & nightclubs revenue **$20.0bn** (2025), 6,935 businesses — [IBISWorld](https://www.ibisworld.com/australia/industry/pubs-bars-and-nightclubs/448/); clubs — [IBISWorld Social Clubs](https://www.ibisworld.com/australia/industry/social-clubs/452/)
- Catering services revenue **$12.7bn** FY2024-25 — [IBISWorld](https://www.ibisworld.com/australia/industry/catering-services/1815/)
- McDonald's Australia ~**980+ restaurants** — [Statista](https://www.statista.com/statistics/1371050/australia-number-of-mcdonalds-restaurants-by-state/); system sales estimated at ~$7bn (store count × ~$7m average unit volume); food & paper ~30–34% of sales (global McDonald's benchmark, [SEC filings](https://www.sec.gov/Archives/edgar/data/0000063908/000006390825000006/exhibit991-12312024.htm)). Note McDonald's Australia Holdings' *reported* revenue (~$2.2bn) is corporate revenue (franchise rents/royalties + company-store sales), not system sales.
- Total Australian foodservice consumer market ≈ **US$67bn (~A$100bn)** 2025 — [Mordor Intelligence](https://www.mordorintelligence.com/industry-reports/australia-foodservice-market), [Market Data Forecast](https://www.marketdataforecast.com/market-reports/australian-food-service-market) — used as a top-level sanity check only.

Conversion factors (COGS 28–38% by segment, distributor share of purchases 60–92% by channel, GST treatment, alcohol shares) are documented per-assumption on the Assumptions sheet with rationale.

## Caveats

- Most distributor revenues are private-company estimates (IBISWorld) or dated disclosures escalated to FY25; single-point accuracy is not achievable from public sources — the value of the model is the transparent, tweakable assumption set.
- Buying-group member turnover risks double counting with the fresh-specialist and independent estimates; an explicit overlap deduction is included but is itself an estimate.
- "Distribution" here means third-party foodservice distribution revenue. Vertically integrated self-supply (e.g. Domino's internal supply chain) is excluded; PFD is included despite Woolworths ownership because it trades as a foodservice distributor.
- Some contract-catering volume purchased direct from manufacturers is excluded by design (captured in the % via distributors assumption).
