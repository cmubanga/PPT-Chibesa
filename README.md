# What Makes Marriages Last? South Africa's Marriage Data

**Assignment:** Follow-up question — Successful Marriages
**Big Idea:** Although South Africa registers more than 105,000 marriages a year, the unions that endure are not a matter of luck — later marriage, higher education and full legal recognition consistently set lasting marriages apart, making a single, inclusive Marriage Act the most important step toward strengthening South African families.

This is the follow-up to an earlier report on divorce trends across South Africa's three
marriage types (civil marriages, civil unions, customary marriages). Where that report asked
why marriages *end*, this presentation asks the opposite question: **what makes them last?**

## How to rebuild the presentation

```bash
npm install pptxgenjs
node scripts/build.js
```

This writes `presentation.pptx` (8 slides) to the repository root.

## Data sources

<!-- pasted from data/sources.md -->

### Primary data source
1. Statistics South Africa, "Statistical Release P0307: Marriages and Divorces 2023," 2024 (released 25 March 2024). https://www.statssa.gov.za/?cat=21
2. Statistics South Africa, "Women Drive Divorce Filings as Marriages Continue to Decline in South Africa," 2024. https://www.statssa.gov.za/?p=19344
3. Statistics South Africa, "Marriages and Divorces 2023 — Metadata," 2024. https://isibaloweb.statssa.gov.za/metadata/MARDIV/2023/Marriages%20and%20Divorces%202023%20metadata.pdf

### Topic A — Defining and measuring marriage success
4. Glenn, N. D., Uecker, J. E., & Love, R. W. B., "Later First Marriage and Marital Success," *Social Science Research* (PMC3437253), 2010. https://pmc.ncbi.nlm.nih.gov/articles/PMC3437253/
5. "Factors for Successful Marriage — A Mixed Method Approach," *International Journal of Indian Psychology* 12(1), 2024. https://ijip.in/wp-content/uploads/2024/09/18.01.311.20231104.pdf
6. Abreu-Afonso, J., et al., "How a Couple's Relationship Lasts Over Time? A Model for Marital Satisfaction," *Psychological Reports*, 2022. https://journals.sagepub.com/doi/10.1177/00332941211000651

### Topic B / C — South African marriage and divorce trends
7. Statistics South Africa, "The Rise of Late Marriages: A New Era of Commitment," 2024. https://www.statssa.gov.za/?p=18313
8. Statistics South Africa, "Marriage Registrations in South Africa Declining," 2023. https://www.statssa.gov.za/?p=17162
9. Family Laws South Africa, "South Africa's Shrinking Marriage Rate: A Deep Dive into Marriages and Divorces (P0307) [2023]," 2024. https://familylaws.co.za/declining-marriage-rate-south-africa-2023-stats-analysis/
10. DivorceLaws.co.za, "Divorce Statistics in South Africa," 2024. https://www.divorcelaws.co.za/divorce-statistics.html

### Topic D — Factors that predict lasting marriages
11. Phaswana-Mafuya, N., et al., "Discrete Survival Time Constructions for Studying Marital Formation and Dissolution in Rural South Africa" (PMC7040195), 2020. https://www.ncbi.nlm.nih.gov/pmc/articles/PMC7040195/
12. "The Relationship between Marital Status and Socio-Economic Status: A Population Study of South Africa," *African Journal of Gender, Society and Development* 12(4), 2023. https://journals.co.za/doi/10.31920/2634-3622/2023/v12n4a9
13. Dunn, S., "DHS Working Paper No. 183," ICF / DHS Program, 2022. https://dhsprogram.com/pubs/pdf/WP183/WP183.pdf
14. "Dispensing with marriage: Marital and partnership trends in rural KwaZulu-Natal, South Africa 2000–2006" (PMC4340557), 2015. https://pmc.ncbi.nlm.nih.gov/articles/PMC4340557/

### Topic E — Policy and legal context
15. Recognition of Customary Marriages Act 120 of 1998. https://en.wikipedia.org/wiki/Recognition_of_Customary_Marriages_Act,_1998
16. Civil Union Act 17 of 2006. https://www.saflii.org/za/legis/consol_act/cua2006139/
17. Marriage Act 25 of 1961 (South Africa). https://en.wikipedia.org/wiki/Marriage_Act,_1961_(South_Africa)
18. Fasken, "New Marriage Bill: Changes to South Africa's Fragmented Marriage Legislation," 2025. https://www.fasken.com/en/knowledge/2025/09/new-marriage-bill-changes-to-south-africas-fragmented-marriage-legislation
19. Parliament of South Africa, "Committee on Home Affairs to Hold Public Hearings on Marriage Bill," 2025. https://www.parliament.gov.za/press-releases/media-alert-committee-home-affairs-hold-public-hearings-marriage-bill-north-west

*(Full annotated list, including data-gap notes, is in [`data/sources.md`](data/sources.md). Key statistics and how each maps to the deck are in [`data/research_summary.md`](data/research_summary.md).)*

## How successful marriages are measured in this presentation

The academic literature measures marriage success two ways: **marital survival** — whether a
union endures, captured by its duration and the absence of divorce — and **marital quality**
(self-reported satisfaction). Because national statistics observe survival directly, this
presentation defines a successful marriage as **one that lasts**, and reads South Africa's
Stats SA duration data through that lens. The deck does *not* claim a "lowest-dissolution"
marriage type, because Stats SA does not publish comparable dissolution rates by type
(customary-marriage divorces are heavily under-recorded) — that limitation is stated openly.

## Design decisions

The deck follows Cole Nussbaumer Knaflic's *Storytelling with Data*: every slide title is a
declarative finding, not a label, and a single gold accent (`#C8A96E`) highlights one data point
per chart while everything else stays muted grey. The palette is a deep forest green
(`#2C3E2D`) for the bookend title/Big-Idea/close slides and clean white for the content slides,
with Georgia headings and Calibri body text. Charts carry no gridlines or legends and use direct
data labels; layouts deliberately alternate (giant callout → three cards → chart → two columns →
icon rows → action cards) so no two consecutive slides repeat a structure.
