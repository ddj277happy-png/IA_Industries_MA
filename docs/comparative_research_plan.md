# Comparative Research Plan

## Project Title

**Politically Embedded Capital and Private Sector Space: Morocco's Al Mada, Egypt's Military Economy, and Gulf Sovereign Wealth Funds**

## Core Research Question

How do different types of politically embedded capital reshape private sector space, competitive neutrality, and industrial upgrading opportunities?

This project compares three institutional forms:

| Case | Capital Type | Representative Institution |
|---|---|---|
| Morocco | Royal-linked private investment group | Al Mada |
| Egypt | Military/state-security economic system | Military-affiliated and state-owned enterprises |
| Gulf states | State capital and sovereign development funds | Saudi PIF, Mubadala, ADQ, QIA |

The project does not assume that all three cases are examples of the same phenomenon. Instead, it treats them as different institutional forms of politically embedded capital.

---

## 1. Research Strategy

The project should begin as a descriptive quantitative and comparative political economy study. The goal is not to immediately prove a causal claim such as "political capital crowds out private firms." Instead, the first stage should establish:

1. where politically embedded capital is concentrated;
2. whether it overlaps with private sector activity;
3. whether it appears to create competitive neutrality risks;
4. whether it also creates industrial upgrading opportunities;
5. which industries have enough comparable data for later statistical modeling.

The main empirical unit should be:

```text
country-sector-year
```

This keeps the comparison feasible. Firm-level data can supplement the project, but the core comparative database should be built at the country-sector-year level.

---

## 2. Cases and Institutional Types

### 2.1 Morocco: Royal-Linked Private Investment Group

Representative institution:

- Al Mada

Working interpretation:

Al Mada is not a conventional state-owned enterprise and should not be mechanically treated as an oligarchic group. It is better understood as a royal-linked private investment group with a strong presence in strategic and capital-intensive sectors.

Relevant sectors:

- Banking and insurance
- Retail and distribution
- Mining and construction materials
- Energy and telecommunications
- Real estate and tourism
- Future industries such as battery materials, agrifood, venture capital, and green hydrogen

### 2.2 Egypt: Military/State-Security Economic System

Representative institutions:

- Military-affiliated enterprises
- National Service Projects Organization and related economic entities
- State-owned enterprises under Egypt's state ownership reform framework

Working interpretation:

Egypt is the strongest case for competitive neutrality concerns because military and state-linked entities can directly overlap with private firms in construction, food, retail, infrastructure, and manufacturing.

Relevant sectors:

- Construction and infrastructure
- Cement and construction materials
- Food and agrifood
- Retail and consumer goods
- Energy and logistics

### 2.3 Gulf States: State Capital and Sovereign Development Funds

Representative institutions:

- Saudi Public Investment Fund
- Mubadala
- ADQ
- Qatar Investment Authority

Working interpretation:

Gulf sovereign wealth funds are state capital vehicles, but they often frame their role as industrial transformation, diversification, and long-term development. They may crowd out private actors in some domestic sectors while also crowding in foreign investment, technology, suppliers, and new industries.

Relevant sectors:

- Construction, real estate, and giga-projects
- Energy transition and renewables
- Food security and agrifood
- Digital infrastructure and telecommunications
- Tourism and entertainment
- Advanced manufacturing

---

## 3. Sector Selection

The project should not compare every sector. It should focus on sectors where all or most cases have relevant political-capital activity and where private sector implications are observable.

### 3.1 Primary Sectors

| Sector | Why It Is Useful | Morocco | Egypt | Gulf States |
|---|---|---|---|---|
| Construction, materials, and real estate infrastructure | Political capital often enters through land, procurement, infrastructure, and large projects. | LafargeHolcim Maroc, Ametys, Atlas Hospitality | Military construction, cement, infrastructure enterprises | PIF giga-projects, ROSHN, Diriyah, NEOM-related entities |
| Food, retail, and agrifood | Closest to ordinary private firms, small retailers, and suppliers. | Marjane, Sotherma, Teralys | NSPO food, retail, agriculture-related enterprises | SALIC, ADQ/Agthia, food security investments |
| Energy and renewables | Central to state strategy and industrial upgrading. | Nareva | State/military-linked energy and infrastructure projects | PIF, Mubadala, Masdar, ACWA Power links |

### 3.2 Secondary Sector

| Sector | Why It Is Secondary |
|---|---|
| Telecommunications and digital infrastructure | Data are relatively strong, especially in Morocco, but Egypt's military comparison is weaker and the number of operators is small. It can be used as a supplementary case rather than the main statistical sector. |

### 3.3 Sectors to Treat Carefully

| Sector | Reason |
|---|---|
| Banking and insurance | Data quality is high, especially for Morocco, but the topic may overlap with earlier financial-sector work. |
| Future industries | Conceptually interesting but many projects are new, so time-series data are limited. |

---

## 4. Metric Design

The project should avoid a single vague "oligarchy index." Instead, it should build three sub-indices.

### 4.1 Private Sector Space Index

This index measures whether ordinary private firms have room to enter and operate in a sector.

Possible variables:

```text
private firm creation
private sector employment share
SME share
number of active firms
market concentration
share of sector activity controlled by politically embedded capital
public procurement intensity
licensing or concession dependence
```

Possible scoring logic:

```text
higher score = more private sector space
lower score = more restricted or politically dominated space
```

Potential data sources:

- National statistics offices
- Business registration data
- World Bank Enterprise Surveys
- Public procurement portals
- Sector regulators
- Annual reports and portfolio disclosures

### 4.2 Competitive Neutrality Risk Index

This index measures whether politically embedded firms appear to benefit from advantages that ordinary private firms do not receive.

Possible variables:

```text
tax or regulatory exemptions
preferential access to land
preferential access to public procurement
state guarantees or preferential finance
weak separation between owner and regulator
opaque beneficial ownership
direct competition with ordinary private firms
```

Suggested coding:

```text
0 = no evidence
1 = indirect evidence or sector-wide indication
2 = clear evidence from official or credible sources
3 = strong evidence, repeated evidence, or explicit institutional privilege
```

This index will likely be highest for Egypt, more mixed for Morocco, and sector-specific for Gulf cases.

### 4.3 Industrial Upgrading Opportunity Index

This index captures whether politically embedded capital creates development opportunities rather than only crowding out private firms.

Possible variables:

```text
entry into high-value sectors
foreign joint ventures
export growth
technology transfer
high-skilled job creation
renewables, digitalization, or advanced manufacturing investment
local supplier development
```

Suggested coding:

```text
0 = no clear upgrading role
1 = limited upgrading claim or isolated project
2 = clear sectoral upgrading project
3 = strong evidence of strategic upgrading with measurable outputs
```

This index is especially important for Gulf sovereign wealth funds, because their role cannot be reduced to crowding out private firms.

---

## 5. Data Architecture

### 5.1 Layer 1: Portfolio-Level Dataset

Each row should be a company or project.

Suggested variables:

```text
country
capital_type
institution
company_or_project
sector
subsector
ownership_status
listed_or_not
domestic_or_foreign_orientation
strategic_sector
private_competition_overlap
disclosure_quality
data_source
notes
```

Target sample size:

| Case | Target Rows |
|---|---:|
| Al Mada | 15-25 companies/projects |
| Egypt military/state-linked entities | 20-40 companies/projects |
| PIF/Mubadala/ADQ/QIA | 50-100 companies/projects |

This layer is useful for descriptive statistics:

- sector distribution;
- disclosure quality;
- strategic-sector concentration;
- domestic vs foreign orientation;
- overlap with private firms.

### 5.2 Layer 2: Country-Sector-Year Panel

Each row should be:

```text
country-sector-year
```

Suggested countries:

```text
Morocco
Egypt
Saudi Arabia
United Arab Emirates
```

Suggested sectors:

```text
construction/materials/real estate infrastructure
food/retail/agrifood
energy/renewables
telecom/digital infrastructure
tourism/real estate optional
```

Suggested years:

```text
2015-2025
```

Expected maximum structure:

```text
4 countries x 4 sectors x 11 years = 176 observations
```

This is enough for descriptive panel analysis, but it should not be oversold as strong causal identification.

Potential variables:

```text
sector value added
sector employment
private firm creation
exports
FDI
gross fixed capital formation
market concentration
politically embedded capital intensity
competitive neutrality risk score
industrial upgrading opportunity score
```

### 5.3 Layer 3: Firm-Level or Survey Data

World Bank Enterprise Surveys can be used where available.

Potential variables:

```text
perceived competition from informal or connected firms
access to finance
licenses and permits
corruption or informal payments
sales growth
employment growth
productivity
export participation
innovation
```

This layer should supplement the country-sector dataset. It may not be equally available for all Gulf cases, so it should not be the only empirical base.

---

## 6. Data Sufficiency Rules

To ensure the metrics are not built on weak or uneven evidence, a sector should enter the comparative model only if it satisfies minimum data requirements.

Minimum threshold:

```text
at least 3 comparable countries/cases
at least 8 years of sector-level time-series data
at least 2 private-sector outcome variables
at least 1 identifiable politically embedded capital actor
at least 1 credible source for competitive neutrality or policy treatment
```

Sector readiness assessment:

| Sector | Model Readiness | Reason |
|---|---|---|
| Construction/materials/real estate infrastructure | High | All three capital types are active; sector data and procurement relevance are strong. |
| Food/retail/agrifood | Medium-high | Direct private-sector overlap is strong, but firm and store data may require manual collection. |
| Energy/renewables | Medium-high | Upgrading indicators are strong, but private-sector crowding-out indicators may be weaker. |
| Telecom/digital infrastructure | Medium | Strong data in some countries, but fewer firms and weaker cross-case comparability. |
| Banking/insurance | High but not preferred | Data are strong, but the topic may overlap with prior finance work. |

If a sector fails the threshold, it should remain a qualitative or descriptive case rather than entering the quantitative index.

---

## 7. Possible Models

### 7.1 Descriptive Portfolio Analysis

First-stage analysis:

```text
sector share of portfolio
share of strategic industries
share of domestic-market activities
share of listed vs non-listed entities
disclosure quality by capital type
private-sector-overlap score by sector
```

Useful outputs:

- bar charts;
- heat maps;
- portfolio maps;
- disclosure score tables.

### 7.2 Country-Sector-Year Panel

If the panel is sufficiently complete:

```text
Outcome_cst =
beta * PoliticalEmbeddedCapitalIntensity_cst
+ country FE
+ sector FE
+ year FE
+ controls
+ error_cst
```

Potential outcomes:

```text
private firm creation
private sector employment
sector exports
FDI
sector value added
industrial upgrading score
competitive neutrality risk score
```

Important limitation:

This model should be presented as descriptive association rather than strong causal identification unless a credible shock or reform event is identified.

### 7.3 Event-Based Comparison

For selected events:

```text
pre/post comparison
before-after sector trends
case narrative with quantitative indicators
```

Potential events:

- Egypt state ownership policy reforms;
- IMF-related reform commitments;
- major PIF or Mubadala sector launches;
- Al Mada portfolio expansions or restructurings;
- privatization, listing, or asset sale events.

---

## 8. Expected Contribution

The project can make three contributions:

1. It avoids treating all politically connected capital as the same.
2. It compares whether political embeddedness restricts private sector space, creates development opportunities, or does both.
3. It builds a measurable framework that can be expanded from descriptive mapping to sector-level quantitative analysis.

The likely final argument may be:

> Egypt's military-linked model is most associated with competitive neutrality risk; Gulf sovereign fund models are most associated with state-led industrial upgrading; Morocco's Al Mada occupies a hybrid position between private conglomerate, royal-linked capital, and strategic-sector investment group.

This should remain a hypothesis until the dataset is built.

---

## 9. Immediate Next Steps

1. Build the portfolio-level dataset for Al Mada using official portfolio pages and listed-company disclosures.
2. Build a first comparison table for Egypt's military/state-linked economic actors using official reform documents, IMF/OECD sources, and sector reports.
3. Build a Gulf sovereign fund portfolio table starting with PIF and Mubadala, then optionally ADQ and QIA.
4. Score each company/project by sector, disclosure quality, and private-sector overlap.
5. Choose the 3 sectors that satisfy the data sufficiency rules.
6. Only after this step, decide whether to build a country-sector-year panel model.

