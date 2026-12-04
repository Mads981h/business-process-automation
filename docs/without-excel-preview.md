# Preview the workflow without Excel

This is a **fictional walkthrough** of the concept. It is not a screenshot of the original employer tool, and it does not claim that the VBA was executed in Excel for the example below.

## Before: manual preparation

A coordinator prepares the 14-field worksheet. Some fields come from available historical data and fixed logistics rules; the coordinator still controls line-to-PO allocation and exceptional instructions.

The examples below are **invented**:

| Varenr | Kvantitet | ETD | POL | POD | PO # |
|---|---:|---|---|---|---|
| SKU-001 | 5 | 2027-01-18 | Shanghai | Aarhus | TMP-001 |
| SKU-002 | 10 | 2027-01-18 | Shanghai | Aarhus | TMP-001 |
| SKU-003 | 15 | 2027-01-21 | Ningbo | Aarhus | TMP-002 |
| SKU-004 | 20 | 2027-01-21 | Ningbo | Aarhus | TMP-002 |

**Repeated temporary PO numbers are intentional:** one PO can contain multiple item lines. There is no maximum of five.

## During: proposed reference fields

In this fictional illustration, the lookup logic can suggest fields such as:

| Input | Suggested value | From which fictional reference? |
|---|---|---|
| ETD + POL = 18 Jan + Shanghai | ETA = **18 Feb 2027** | Fictional 31-day transit time |
| POL = Shanghai | Forwarding Agent = **Demo Forwarder A** | Fictional route table |
| SKU-001 + Shanghai | Incoterms = **EXW** | Fictional item/port lookup |
| SKU-001 + quantity 5 | Container Size = **20FT / ESTIMATE** | Invented volume multiplier and threshold |
| SKU-001 + quantity 5 | Freight Cost = **122.50 (fictional units)** | Invented `qty × rate + route surcharge` |

The container field is **an estimate, not a physical packing or capacity validation**. In the actual work, reliable UoM/item dimensions were a limiting master-data issue.

The coordinator can retain or overwrite suggested values and decides which lines go into each PO.

## After: simulated sequential PO processing

| Before: provisional PO | Fictional result in the register | Item lines |
|---|---|---:|
| TMP-001 | SIM-PO-0001 | 2 |
| TMP-002 | SIM-PO-0002 | 2 |

The demo is designed to replace every instance of a temporary group number with the **same generated fictional ID**. It records the group summary, blocks groups with validation errors and does not send order emails.

**There is no SAP integration or real order creation in the repository.** The original workplace workflow included actual sequential creation in SAP; that integration is intentionally omitted from the independent portfolio code.

## Why this matters

Rather than replacing the coordinator's business judgement, the workflow **removes repetitive data preparation and execution steps** while preserving review points and manual decisions.

**Historical outcome reported by the project author:** recurring work went from **several hours to approximately one hour**. This is an experience-based observation, **not** a performance measurement from these fictional rows.

### Technical honesty

- The [VBA demonstration](../src/FullPOWorkflowDemo.bas) and its [test plan](test-plan-full.md) exist, but **desktop Excel runtime testing is still outstanding**.
- The [Power Query example](../powerquery/EnrichedHistory.pq) and [R script](../scripts/generate_synthetic_extract.R) are independent educational components and are **not a connected live data pipeline**.
- No actual employer-owned code, real supplier rates, screenshots or internal data are used.
