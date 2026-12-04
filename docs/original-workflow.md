# Original workflow: Datasphere → R/Azure → Power Query → Excel/VBA (high-level)

> **Source:** The project author's account of a past Excel/VBA solution at Salling Group. This note describes the workflow at a high level; it does not contain company source code, actual records, internal technical specifications, screenshots or SAP access details.

## 1. Purpose

Help coordinators prepare purchase orders (POs) efficiently by combining a user-friendly Excel input sheet, **upstream Datasphere data preparation through a daily automated R job on Azure**, **Power Query refresh and supporting data for suggestions**, and **VBA automation** that created grouped purchase orders in SAP.

The workbook helped reduce repetitive manual steps while **preserving the coordinator's decision about how item lines should be allocated to POs**.

## 2. User-facing Excel sheet

The input worksheet contained these 14 columns, in the order recalled by the author:

| # | Field | Function |
|---:|---|---|
| 1 | Varenr | Item number |
| 2 | Kvantitet | Quantity |
| 3 | ETD | Estimated Time of Departure |
| 4 | ETA | Estimated Time of Arrival |
| 5 | POL | Port of Loading |
| 6 | POD | Port of Discharge |
| 7 | PO # | User-defined PO grouping identifier; replaced by final SAP PO number after creation |
| 8 | Purpose | Optional / user-entered when applicable |
| 9 | Forwarding Agent | Suggested from reference data |
| 10 | Incoterms | Suggested from reference data |
| 11 | Urgency Date | Optional / user-entered when applicable |
| 12 | Container Size | Suggested from other information |
| 13 | Discount | Optional / user-entered when applicable |
| 14 | Freight Cost | Suggested from other information |

The number of rows was **not a hardcoded limit**. E.g., 20, 40, 60 or 100 item lines should be treated as variable input volumes, not different algorithms.

## 3. Background data and suggestions

The original data pipeline had **two separate update events**:

1. **Once per day:** an **R process running automatically through Azure** processed background data from **SAP Datasphere**.
2. **When the Excel file was opened:** **Power Query (PQ) automatically refreshed** the workbook's supporting data, which enabled suggestions including **ETA and related fields**.

The supporting data drew on **historical order data as well as a lookup overview from the logistics department**. This combined past observations with defined lookup rules:

- **Varenr** was used to suggest **Incoterms**.
- **ETD** and **POL** contributed to suggestions for **ETA**, **Forwarding Agent**, and **Incoterms**.
- **POL, Varenr, and Kvantitet** were the required inputs for suggesting **Container Size** and **Freight Cost**.

These outputs were **suggestions**, not proof of correct container fit or freight pricing. The daily schedule of the R process and PQ's **refresh on workbook open** are author-confirmed. The exact storage/handoff between R and Power Query, R script, M queries, lookup precedence, and cell-level suggestion formulas are **not documented**. Do **not** claim that each Excel edit triggered a Power Query refresh; the workbook's suggested fields could use already-refreshed background data without another PQ execution.

## 4. Human decisions

Coordinators supplied **Purpose**, **Urgency Date**, or **Discount** when relevant, rather than having the workbook invent these values.

Crucially, coordinators themselves assigned item lines to the right **PO #** to control the size/composition of individual POs. A shared PO number across multiple rows was **intentional**, not necessarily a duplicate. The author's example of five item numbers on one PO illustrates possible grouping, **not a confirmed universal maximum**.

## 5. Processing, checks, and SAP feedback

The coordinator remained responsible for two review points:

- **Before running the code:** review the order status and check the prepared data.
- **After the code completed:** send the necessary order emails.

Between those checkpoints, the original tool ran automatically:

1. Excel identified the relevant populated item lines and grouped them by the coordinator-assigned **PO #**.
2. VBA went through the PO groups **automatically, creating one PO at a time in SAP**.
3. After each order was created, the temporary **PO #** in the workbook was replaced by the corresponding **actual SAP PO number**.
4. Processing continued through the remaining PO groups.

This is a user-controlled, batch-style workflow: the coordinator chose how to group items and checked status before running; the tool handled sequential creation and returned the real identifiers; the coordinator then handled order emails.

**Not yet documented:** the exact SAP automation interface, handling of failures or partially completed batches, and specific status rules. Do not reproduce an internal SAP integration or present an assumed error-recovery design as historical fact.

## 6. Outcome, constraints, and improvement opportunities

The author reports that the original automation reduced a recurring order-related workflow from **several hours to approximately one hour** in the context in which it was used. The tool met the practical need and was reasonably user-friendly, even though it was **not fully finished**.

A particularly important limitation involved **master data quality**: the author wanted to validate proposed container sizes more reliably and make the tool even less demanding for coordinators. However, **units of measure (UoM)** and actual item dimensions/sizes were not sufficiently reliable in the underlying records. Correcting those master data was a substantial task outside the author's remit.

**Implemented:** contextual proposals, user-controlled PO assignment, sequential SAP creation, and returning SAP PO identifiers.

**Not implemented / not established:** reliable automatic validation that the suggested container size was physically appropriate; cleanup of incorrect UoM and dimensions; or a fully autonomous decision about PO grouping. These must not be presented as completed features.

The account does **not** establish a fixed maximum number of order rows, a specific SAP API, a strict maximum of five item numbers per PO, or rules for how POL/POD consistency was enforced.

## 7. Relationship to the GitHub demo

The current primary demonstration, [`src/FullPOWorkflowDemo.bas`](../src/FullPOWorkflowDemo.bas), is an **independently authored 14-field Excel/VBA prototype with fictional data**:

- it generates **variable numbers of item lines** and lets users assign groups of different sizes;
- it creates local **Historical** and **Logistics** tables containing invented values;
- it proposes fields using lookups and provides a **pre-run validation/status review**;
- it simulates sequential PO creation and replaces temporary group identifiers with **fictional SIM-PO numbers**;
- it does **not** connect to SAP, Datasphere, Azure, email, or any real business system.

An optional [Power Query M example](../powerquery/EnrichedHistory.pq) demonstrates combining the local fictional reference tables, including the ability to configure **refresh when Excel opens**. A separate [synthetic R script](../scripts/generate_synthetic_extract.R) models an offline daily extract step. **The VBA demo does not currently consume PQ's output**, and the R script does not automatically feed the workbook. These are deliberately separated educational components, not a fully reproduced employer data pipeline.

A prior five-field module (`src/OrderWorkflowDemo.bas`) remains as an early, incomplete experiment and is **not the recommended demo**. It contained a five-distinct-items assumption that was purely illustrative and is not part of the full 14-field version.

All reference data, business-rule thresholds, rates and suggested container sizes in the new demo are fictional. Master-data quality prevents a claim of reliably validated physical container fit. Real SAP access and employer data will not be published. Model suggested container sizes as estimates, with unverified dimensions/UoM clearly flagged, not as guaranteed fit.

## 8. Why this is a business-analysis case

The value was in the **whole workflow**, not merely the VBA code: gathering useful input data in a familiar interface, using reference data to reduce repetitive work, leaving judgement calls to coordinators, coordinating multiple lines into the correct orders, and returning useful system feedback to the user.
