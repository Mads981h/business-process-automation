# Original workflow: business-process architecture (high-level)

> **Source:** The project author's account of a past Excel/VBA solution at Salling Group. This note describes the workflow at a high level; it does not contain company source code, actual records, internal technical specifications, screenshots or SAP access details.

## 1. Purpose

Help coordinators prepare purchase orders (POs) efficiently by combining a user-friendly Excel input sheet, reference-data-driven suggestions, and automated transfer of grouped item lines into SAP.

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

The workbook contained a separate background-data sheet that supported context-sensitive suggestions:

- Entering **Varenr** made it possible to suggest **Incoterms**.
- Entering **ETD** and **POL** contributed to suggestions for **ETA**, **Forwarding Agent**, and **Incoterms**.
- With further relevant information filled in, including **Kvantitet**, the workbook could suggest **Container Size** and **Freight Cost**.

**To clarify before faithfully reconstructing the formulas:** What precisely were the additional two fields required for the container/freight suggestions? Which fields had precedence when item-based and route-based Incoterms differed? What was the source and nature of the reference tables? This documentation makes no assumptions about those details.

## 4. Human decisions

Coordinators supplied **Purpose**, **Urgency Date**, or **Discount** when relevant, rather than having the workbook invent these values.

Crucially, coordinators themselves assigned item lines to the right **PO #** to control the size/composition of individual POs. A shared PO number across multiple rows was **intentional**, not necessarily a duplicate. The author's example of five item numbers on one PO illustrates possible grouping, **not a confirmed universal maximum**.

## 5. Processing and SAP feedback

After preparation:

1. Excel identified relevant populated item rows.
2. The workflow grouped the item lines using their assigned **PO #**.
3. VBA transferred the grouped order information to **SAP** to create the orders.
4. Once an order was created, the temporary **PO #** in Excel was replaced by the corresponding **actual SAP PO number**.

This made the final identifiers visible in the same workbook used to prepare the orders.

The exact SAP automation interface, error handling, transaction ordering and exception rules have **not** been documented. We must not reconstruct those as facts.

## 6. Outcome and limitations

The author reports that the original automation reduced an order-related recurring workflow from several hours to approximately one hour in the circumstances in which it was used. The tool was useful and reasonably user-friendly but was **not fully finished** and had potential for further improvement.

The account does **not** establish a fixed maximum number of order rows, an actual SAP API, a strict maximum of five item numbers per PO, or rules for how POL/POD consistency was enforced. The portfolio should avoid presenting those as facts.

## 7. Relationship to the GitHub demo

The current `src/OrderWorkflowDemo.bas` is an **independent, intentionally smaller prototype**:
- it reads 5 columns (Varenr, Kvantitet, POL, POD, PO_No);
- it supports variable row counts and PO grouping;
- it does **not** contain the complete 14-column form, background suggestions, or any SAP integration;
- it currently assumes at most five *distinct* items per PO **as an illustrative rule only**, which is not established by the original workflow.

**Planned reconstruction** (using fictional data only): 14-column input -> separate synthetic lookup tables -> suggestions with documented precedence -> manual grouping -> validation -> **simulated** PO creation and synthetic PO-number feedback. No genuine SAP integration or real business data will be published.

## 8. Why this is a business-analysis case

The value was in the **whole workflow**, not merely the VBA code: gathering useful input data in a familiar interface, using reference data to reduce repetitive work, leaving judgement calls to coordinators, coordinating multiple lines into the correct orders, and returning useful system feedback to the user.
