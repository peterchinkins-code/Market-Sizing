# Australia Food Distribution Market Model (ex-alcohol)

Estimates the size of the Australian **foodservice distribution** market — the wholesale revenue pool of distributors such as **PFD Food Services, Bidfood, Superior Food (Metcash), Countrywide and NAFDA member distributors, The Distributors, and Martin Brower** — in **AUD billions, FY2026 basis (year ended 30 June 2026)**. Rebased from FY2025 in July 2026: FY26 full-year data was not yet published at rebase, so channel anchors are FY25 actuals rolled forward on observed FY26 growth (ABS monthly hospitality spend, Metcash FY26 and Bid Corp HY Dec-25 disclosures).

**In scope (demand channels):** cafés, restaurants, takeaway & QSR (including McDonald's), pubs, bars, licensed & sporting clubs, hotels/accommodation F&B, petrol & convenience (food and non-alcoholic beverages only), catering / stadiums / events / airline / remote camps, hospitals, aged care, prisons, defence, schools and other government food procurement.

**Out of scope:** alcohol distribution; supermarket/grocery retail supply (Coles, Woolworths, IGA retail); fuel and tobacco in the convenience channel.

## Headline results (base case, with bear/bull bounds)

| AUD bn, FY2026 | Bear | **Base** | Bull |
|---|---|---|---|
| Market size — **including McDonald's** | 21.2 | **26.3** | 32.1 |
| Market size — **excluding McDonald's** | 19.4 | **24.1** | 29.6 |
| Memo: McDonald's carve-out (≈ Martin Brower AU throughput) | 1.9 | **2.2** | 2.4 |
| Memo: addressable B2B food purchases pool (pre-distributor-share) | 28.9 | **35.0** | 42.0 |

External validation: PFD's competitive-landscape deck (2026) puts the addressable B2B food market at **$33.7bn (F25)** with PFD ~9%, Bidfood ~8%, Superior ~4% shares — this model's pre-distributor-share pool is $35.0bn FY26 (+4% on F25) and implies the same shares (9.7% / 8.3% / 4.1%).

The headline is the midpoint of two independent builds that reconcile within ~8% in the base case:

| Build | Bear | Base | Bull |
|---|---|---|---|
| Demand-side (channel-by-channel), incl. McD | 20.7 | 27.3 | 35.6 |
| Supply-side (sum of distributors), incl. McD | 21.8 | 25.2 | 28.6 |

Channel detail, base case (AUD bn of distributor revenue): restaurants & cafés 7.8 · takeaway/QSR ex-McD 4.2 · McDonald's 2.2 · petrol & convenience 3.5 · catering/stadiums/events 3.1 · institutional (hospitals, aged care, prisons, defence, education) 3.0 · pubs & bars 1.7 · hotels 1.0 · clubs 0.9.

## Estimated market shares (base case)

Share of the demand-side build incl. McDonald's ($27.3bn, FY2026). PFD is the largest single distributor; Bidfood's figure is AU-only (ex-NZ), per Bidcorp's 2025 investor day as cited in PFD's competitive-landscape deck. Buying groups (Countrywide, NAFDA, The Distributors) are networks of independent distributors counted as one entity each; no distributor publishes segment revenue, so the mixes are estimates (rationale on the Market Shares sheet).

| Distributor | Revenue AUD bn | Share | Largest segments |
|---|---|---|---|
| Countrywide members | 3.8 | ~14% | Independent restaurants/cafés, regional institutional |
| PFD Food Services | 3.4 | ~12% | Restaurants/cafés, chain QSR (incl. Guzman y Gomez), institutional |
| Bidfood Australia (AU-only) | 2.9 | ~11% | Restaurants/cafés, institutional, catering; exited chain QSR (8.9% EBIT — margin over volume) |
| NAFDA members | 2.2 | ~8% | Restaurants/cafés, institutional |
| Martin Brower | 2.15 | ~8% | McDonald's (100%) |
| Superior Food (Metcash) | 1.45 | ~5% | Restaurants/cafés, catering, QSR |
| The Distributors members | 1.05 | ~4% | Petrol & convenience route trade |
| All others — 600+ specialty & regional providers (e.g. Moco ~$174m, Foodlink ~$270m, Galipo ~$260m), ethnic/independent wholesalers, other QSR logistics, convenience wholesale | 10.4 | ~38% | — |

The full distributor × segment matrix (editable mix percentages) is on the **Market Shares** sheet of the workbook.

## Versions

`python3 build_model.py` builds the central model; `--variant <name>` runs an alternative assumption set to a separate workbook: `bidfood-ibisworld` (counter-case: Bidfood AU really is ~$4.15bn), `buying-groups-overstated`, `disintermediation`, `long-tail-larger`. The interactive dashboard (`build_dashboard.py`) embeds all versions with live switching.

## Method

Two independent triangulated builds:

1. **Demand side** — for each channel: consumer/institutional spend → strip GST (where the source is GST-inclusive) and alcohol → apply food COGS % → apply "% of purchases flowing via distributors" (the remainder is bought direct from manufacturers/producers, at markets, cash & carry, or retail top-up).
2. **Supply side** — sum of known distributor revenues plus estimates for dedicated QSR logistics, non-aligned fresh specialists and unaligned independents, less an overlap adjustment.

McDonald's is isolated as its own channel (all volume flows through its dedicated distributor, Martin Brower), so the **excluding-McDonald's version is simply the total minus that channel** on both builds.

Bear/bull columns move *every* assumption together, so read them as coherent scenario bounds, not a statistical confidence interval.

## Files

- `build_model.py` — the whole model: every assumption (low/base/high + source note), both builds, sensitivity. Run `python3 build_model.py` to print the summary and regenerate the workbook.
- `output/AU_food_distribution_market_model.xlsx` — formula-driven workbook (sheets: Read Me, Summary, Assumptions, Demand Build, Supply Build, Market Shares, Sensitivity). Change any value on the Assumptions sheet and everything recalculates — no Python needed.
- `requirements.txt` — `openpyxl`.

## Key anchors and sources

**Supply side**
- Bidfood Australia revenue ~**$2.7bn F25 (AU-only, ex-NZ)** per PFD's competitive-landscape deck citing the Bidcorp 2025 investor day; EBIT 8.9%, 40+ branches; rolled to ~$2.9bn FY26. This supersedes the earlier IBISWorld ~$3.9bn figure ([company profile](https://www.ibisworld.com/australia/company/bidfood-australia-limited/1619/)), which conflated Australasia (AU+NZ) — [Bid Corp reporting](https://www.bidcorp-reports.com/results/interim-results-2026/financials.php)
- PFD Food Services revenue ~**$3.4bn** FY26 (market intelligence provided by the model owner; growth driven by chain QSR, notably the Guzman y Gomez distribution contract). IBISWorld had ~$3.0bn 2025 — [company profile](https://www.ibisworld.com/australia/company/pfd-food-services-pty-ltd/2474/); ACCC (2021) put PFD at ~15% of wholesale food distribution — [ACCC](https://www.accc.gov.au/media-release/accc-will-not-oppose-woolworths-acquiring-65-share-of-pfd)
- Superior Food Group revenue **$1.3bn** LTM Oct-2023, "Australia's third-largest food services distribution business" — [Metcash ASX announcement, Feb 2024](https://www.metcash.com/wp-content/uploads/2024/02/Metcash-announcement-Strategic-Acquisitions-and-Equity-Raise.pdf); [completion](https://www.c-store.com.au/metcash-completes-superior-foods-acquisition/); [ACCC clearance](https://www.accc.gov.au/media-release/metcashs-proposed-acquisition-of-superior-food-services-not-opposed); $1.3bn foodservice revenue F25, EBIT 2.7%, 32 branches (PFD deck / Metcash H1 2025 investor day); est. ~$1.45bn FY26 — Metcash FY26 Foodservice & Convenience revenue **+14.0%** ex-tobacco includes convenience — [Retail World](https://retailworldmagazine.com.au/metcash-delivers-fy26-results-amid-tough-conditions/)
- Countrywide + NAFDA + The Distributors members "purchase and on-sell around **$5.5bn**" (2020) — [IFDA](https://newsforthefoodlover.com/2020/10/10/introducing-independent-food-distributors-australia-ifda/); escalated ~4%/yr to FY26. Note the group entities book only fees/rebates (Countrywide entity revenue ≈ $0.3bn — [IBISWorld](https://www.ibisworld.com/australia/company/countrywide-australasia-limited/564589/)); member turnover is the market-relevant figure. [NAFDA](https://nafda.com.au/) represents 65 independent distributors.
- PFD competitive-landscape deck (2026, provided by the model owner): **$33.7bn addressable B2B food market (F25)**; PFD $3.2bn / ~9% / 3.1% EBIT / 53 branches; Bidfood AU ~$2.7bn / ~8% / 8.9% EBIT; Superior $1.3bn / ~4% / 2.7% EBIT; top three ≈ 21% of the segment, ~75% held by 600+ smaller specialty/regional players (Moco ~$174m, Foodlink ~$270m, Galipo ~$260m et al.)
- Martin Brower Australia is McDonald's dedicated AU distributor — [IBISWorld profile](https://www.ibisworld.com/australia/company/martin-brower-australia-holdings-pty-ltd/524462/); [Martin Brower AU](https://martinbrower.com.au/logistics). Modelled as McDonald's system sales × food & paper %, rather than an independent revenue estimate.

**Demand side**
- Cafés, restaurants & takeaway turnover **$66.3bn FY25** (+2.5% yoy), ~**89,000 businesses** — [ABS via Restaurant & Catering Australia](https://www.rca.asn.au/homepage-news-gallery/australians-still-dining-out-what-the-latest-abs-data-tells-us-about-hospitality-spend); [Tourism Research Australia](https://www.tra.gov.au/en/economic-analysis/tourism-businesses-in-australia); rolled to ~$69.5-70bn FY26 on observed growth (+8.7% early 2026, +5.7% yoy April 2026) — [QSR Media](https://qsrmedia.com/news/australian-retail-spending-rises-51-in-april-despite-inflation-pressures)
- Pubs, bars & nightclubs revenue **$20.0bn** (2025), 6,935 businesses — [IBISWorld](https://www.ibisworld.com/australia/industry/pubs-bars-and-nightclubs/448/); clubs — [IBISWorld Social Clubs](https://www.ibisworld.com/australia/industry/social-clubs/452/)
- Catering services revenue **$12.7bn** FY2024-25 — [IBISWorld](https://www.ibisworld.com/australia/industry/catering-services/1815/)
- McDonald's Australia ~**980+ restaurants** — [Statista](https://www.statista.com/statistics/1371050/australia-number-of-mcdonalds-restaurants-by-state/); system sales estimated at ~$7bn (store count × ~$7m average unit volume); food & paper ~30–34% of sales (global McDonald's benchmark, [SEC filings](https://www.sec.gov/Archives/edgar/data/0000063908/000006390825000006/exhibit991-12312024.htm)). Note McDonald's Australia Holdings' *reported* revenue (~$2.2bn) is corporate revenue (franchise rents/royalties + company-store sales), not system sales.
- Total Australian foodservice consumer market ≈ **US$67bn (~A$100bn)** 2025 — [Mordor Intelligence](https://www.mordorintelligence.com/industry-reports/australia-foodservice-market), [Market Data Forecast](https://www.marketdataforecast.com/market-reports/australian-food-service-market) — used as a top-level sanity check only.

Conversion factors (COGS 28–38% by segment, distributor share of purchases 60–92% by channel, GST treatment, alcohol shares) are documented per-assumption on the Assumptions sheet with rationale.

## Caveats

- FY2026 ended 30 June 2026; at rebase (early July 2026) no full-year FY26 company accounts or ABS annual data existed, so FY26 figures are FY25 actuals rolled forward on partial-year data. Refresh the channel anchors when ABS FY26 annuals and FY26 company profiles publish.
- Most distributor revenues are private-company estimates (IBISWorld) or dated disclosures escalated to FY26; single-point accuracy is not achievable from public sources — the value of the model is the transparent, tweakable assumption set.
- Buying-group member turnover risks double counting with the fresh-specialist and independent estimates; an explicit overlap deduction is included but is itself an estimate.
- "Distribution" here means third-party foodservice distribution revenue. Vertically integrated self-supply (e.g. Domino's internal supply chain) is excluded; PFD is included despite Woolworths ownership because it trades as a foodservice distributor.
- Some contract-catering volume purchased direct from manufacturers is excluded by design (captured in the % via distributors assumption).
