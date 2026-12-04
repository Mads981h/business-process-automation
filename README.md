# Purchase Order Automation — From Manual Work to a Data-Supported Workflow

**Business analysis · Process improvement · Excel · Power Query · VBA · SAP**

> **The challenge:** Creating purchase orders involved repeated lookups, manual entry and coordination of item lines across POs.  
> **My contribution:** I developed an Excel-based workflow that combined data-backed suggestions with sequential SAP order creation via VBA.  
> **The outcome:** A recurring process went from **several hours to approximately one hour** in practice. The tool met its purpose, though not every planned enhancement was completed.

**[Læs casen på dansk: Problem → Teknik → Resultat](docs/case-praesentation.md)** · [Full workflow notes](docs/original-workflow.md)

![Fictional purchase-order worksheet grouped into simulated PO IDs](figures/fictional-po-journey.svg)

*Illustration of the workflow, using fictional item numbers and no real SAP integration. The reported time saving comes from the original work, not from this simulation.*

## 1. The business problem

Coordinators needed to prepare purchase orders with variable numbers of item lines and different groupings. They repeatedly dealt with item, quantity, shipping and commercial information while still having to decide **which lines belonged on each PO**.

The opportunity was not to replace their judgment, but to remove repetitive steps and make the process easier to execute consistently.

**[See a four-line fictional example without opening Excel](docs/without-excel-preview.md)** — from data-backed proposals to grouped, simulated PO numbers.

## 2. The solution

The original tool combined an Excel input sheet with **14 fields**, supporting data and VBA automation:

- **Data-backed proposals:** historical data and logistics rules supported ETA, forwarding agent, Incoterms, container-size and freight-cost suggestions.
- **Human decisions:** coordinators entered exceptional details, chose PO groupings and checked status before running the macro.
- **Sequential PO creation:** VBA processed each PO group in SAP and replaced temporary group numbers with the actual SAP PO identifiers in Excel.
- **Manual final step:** coordinators sent the order emails.

### Technical architecture

```mermaid
flowchart TD
    A["SAP Datasphere<br/>Historical data"] --> B["R process through Azure<br/>Daily schedule"]
    B --> C["Background data"]
    L["Logistics department<br/>Lookup rules"] --> D["Power Query"]
    C --> D
    D --> E["Excel<br/>Refresh on workbook open"]
    E --> F["14-field PO worksheet<br/>Suggestions + coordinator review"]
    F --> G["VBA<br/>Sequential PO processing"]
    G --> H["SAP<br/>Purchase order creation"]
    H --> I["Actual PO IDs<br/>written back to Excel"]
```

The upstream scheduled R/Azure data processing was **part of the existing data foundation**. This case does not claim that I independently developed every part of that infrastructure. The exact data handoff between R and Power Query is not documented.

## 3. Outcome and lessons

**Observed outcome:** The recurring workload was reduced from **several hours to about one hour**. That is a practical experience-based result, not a benchmark produced by this repository.

**Limitation:** I wanted to validate proposed container sizes more reliably. However, the underlying units of measure (UoM) and actual item dimensions were not consistently reliable. Fixing those master data was a broader responsibility, so container size remained a **suggestion**, not guaranteed physical validation.

**What this illustrates:** Translating a business need into a usable workflow requires process understanding, data quality awareness, pragmatic technical decisions and ownership through implementation.

## 4. Independently authored fictional demo

The repository contains **new, entirely fictional example code** to illustrate the concepts without sharing employer systems or information:

| Component | Purpose |
|---|---|
| [14-field VBA prototype](src/FullPOWorkflowDemo.bas) | Generates synthetic lines, suggests values from local example lookups, validates input and simulates grouped PO creation |
| [Power Query M example](powerquery/EnrichedHistory.pq) | Illustrates joining fictional historical data to logistics lookup rules |
| [R script](scripts/generate_synthetic_extract.R) | Illustrates an offline synthetic data-generation step |
| [Synthetic CSV data](data/) | Made-up items, rates, ports and logistics parameters |
| [Demo instructions](docs/demo-guide.md) | How to inspect and run the code in desktop Excel |
| [Test plan](docs/test-plan-full.md) | Expected behaviour and checks still to perform |

**Status:** The code and supporting files have been created, but the VBA and Power Query examples **have not been runtime-tested in Microsoft Excel**. The components do not form a complete connected replication of the professional system: the VBA prototype reads local fictional tables; the Power Query and R examples are optional, separate illustrations. **No SAP, Azure, Datasphere or email connection exists.**

### Confidentiality

This public repository uses independently written fictional examples and contains no employer-owned macros, non-public business records, actual supplier information, credentials, internal screenshots or real system connections. All fictional rates, freight calculations and container-size suggestions are for illustration only.

---
*Portfolio project — business process improvement, data and automation.*


## The wider portfolio

**Process and systems:** identify a recurring operational problem and combine data, human review and automation into a practical workflow.

This is one of four complementary case studies spanning **business analysis, data analytics, process automation and quantitative modelling**.

[Mixed-frequency volatility forecasting](https://github.com/Mads981h/mixed-frequency-volatility-modeling) · [State-space pairs trading](https://github.com/Mads981h/state-space-pairs-trading) · [High-frequency price modelling](https://github.com/Mads981h/applied_time_series_econometrics_project)

All four portfolio cases are publicly available; see the linked projects above.
