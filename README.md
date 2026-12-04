# Purchase Order Workflow Automation
### Excel · Power Query · R · VBA · SAP process understanding

> A practical business-analysis portfolio project: turning historical data and logistics rules into useful suggestions, while keeping people in control of purchase-order decisions.

## Try the fictional demo

The repository now includes a **14-field, end-to-end simulation** of preparing PO lines, suggesting missing information, validating inputs, grouping item lines and assigning fictional PO numbers.

**Fast start with Microsoft Excel desktop:**

1. Open a blank workbook and save it as `.xlsm`.
2. Download [`src/FullPOWorkflowDemo.bas`](src/FullPOWorkflowDemo.bas).
3. In the Excel VBA editor (`Alt+F11`), choose **File → Import File** and import the `.bas` module.
4. Run `SetupFullDemo` and enter `20`, `60` or `100`.
5. Explore `PO_Input` (14 user fields + status/notes), `Historical` and `Logistics`.
6. Run `ValidateDemoInput`, then `SimulatePOCreation`.
7. See the revised PO numbers and the register of **fictional** created orders.

**No SAP, Datasphere, Azure, email or network access occurs. No real orders are created.**

➡️ [Full walkthrough](docs/demo-guide.md) · [Test plan](docs/test-plan-full.md) · [Source code](src/FullPOWorkflowDemo.bas)

## The 14 fields

| Input | Purpose |
|---|---|
| Varenr | Item number |
| Kvantitet | Quantity |
| ETD / ETA | Departure and arrival estimates |
| POL / POD | Port of loading / discharge |
| PO # | Coordinator's temporary PO grouping (replaced by fictional final number in the demo) |
| Purpose | Optional manual note |
| Forwarding Agent | Suggested based on reference data |
| Incoterms | Suggested based on reference data |
| Urgency Date | Optional manual field |
| Container Size | **Unverified estimate**, not a physical fit check |
| Discount | Optional manual field |
| Freight Cost | **Fictional estimate**, not a quotation |

The coordinator decides which item numbers belong on which PO. The model accepts **different numbers of lines**, and a single PO can have **more than five** item lines. The earlier five-item limit in a preliminary prototype was only an invented example; it is **not part of this full demo**.

## What inspired it?

At Salling Group, I built and maintained an Excel-based workflow that combined:

- **SAP Datasphere → R process scheduled daily through Azure:** the upstream data foundation;
- **Power Query:** refreshed relevant supporting data when the Excel file opened;
- **Historical data and fixed logistics rules:** supporting suggestions for ETA, forwarding agent, Incoterms, container size and freight cost;
- **Excel:** a familiar 14-field interface for coordinators to prepare orders, choose PO allocations and review statuses;
- **VBA:** automatically ran through PO groups, created them sequentially in SAP and returned the actual SAP PO identifiers to Excel;
- **Human review:** coordinators checked status before running and sent order emails afterward.

In the original work, a recurring order-related task was reduced from several hours to approximately one hour. The actual tool was useful but **not fully finished**. Container-size validation remained constrained by unreliable item dimensions and units of measure (UoM), a broader master-data issue outside my remit.

[Read the original workflow and its limitations](docs/original-workflow.md).

### Architecture at a glance

```text
Original professional context                  This independent demo
─────────────────────────────                  ────────────────────────────
SAP Datasphere                                 Entirely fictional data
  ↓                                            ├─ historical.csv
R process scheduled through Azure (daily)      └─ logistics.csv
  ↓                                            ↓
Power Query (refresh when workbook opens)      Optional Power Query M query
  ↓                                            ↓
Excel 14-field coordinator interface           Excel 14-field demo interface
  ↓                                            ↓
VBA processes PO groups sequentially           VBA simulates PO groups
  ↓                                            ↓
Actual SAP PO numbers returned                 Fictional SIM-PO numbers
```

**Important separation:** The runnable VBA demo currently uses its **local synthetic reference tables directly** for proposals, so it remains usable without Power Query installation. The separate [Power Query M example](powerquery/EnrichedHistory.pq) demonstrates combining those tables and can be configured to refresh on workbook open; it is **not yet wired as a required input** to the VBA macro. The [R simulation](scripts/generate_synthetic_extract.R) writes synthetic CSV exports locally; it does not connect to real services or automatically populate the workbook. The complete historical integration is **not** claimed as recreated.

## Included files

| Area | File | Purpose |
|---|---|---|
| **End-to-end Excel demo** | [`src/FullPOWorkflowDemo.bas`](src/FullPOWorkflowDemo.bas) | Generate 14-field input, suggest fields, validate and simulate grouped POs |
| **Power Query** | [`powerquery/EnrichedHistory.pq`](powerquery/EnrichedHistory.pq) | Optional M query joining fictional item and logistics lookups |
| **R** | [`scripts/generate_synthetic_extract.R`](scripts/generate_synthetic_extract.R) | Optional offline generation of fictional daily CSV extracts |
| **Synthetic data** | [`data/`](data/) | Made-up historical item and logistics reference data |
| **User guide** | [`docs/demo-guide.md`](docs/demo-guide.md) | Reproducible walkthrough |
| **Tests** | [`docs/test-plan-full.md`](docs/test-plan-full.md) | Planned Excel tests and expected behaviour |
| **Professional narrative** | [`docs/original-workflow.md`](docs/original-workflow.md) | Original scope, responsibilities and constraints |

## Status and limitations

- [x] Architecture and real-world narrative documented from the author's recollection.
- [x] New 14-column VBA simulation and made-up source data committed.
- [x] Optional Power Query M and R examples committed.
- [ ] Execute/test the VBA and PQ steps in desktop Excel (not available in this environment).
- [ ] Final review of wording and data provenance before making the repository public.
- [ ] Optional refinement: wire PQ results directly into the VBA suggestion step.

### Confidentiality

This is **independently authored portfolio material**. It contains no employer macros, internal data extracts, credentials, actual system connections, screenshots, proprietary formulas or real logistics rates. All demonstration calculations and volumes are illustrative and must not be used for operational decisions.

The repository should remain **private until the contents have been reviewed**.
