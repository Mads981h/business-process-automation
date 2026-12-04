# Business Process Automation | Dynamic PO grouping with Excel/VBA

> **From manually assembling purchase orders to controlled, flexible data processing.**

This portfolio case illustrates my approach to analysing and automating a repetitive business workflow. It focuses on **five inputs per item line** and on assigning a variable number of items to a purchase order (PO).

## Five inputs for each item line

| Input field | Meaning in this fictional demo |
|---|---|
| **Varenr** | Item number / SKU |
| **Kvantitet** | Quantity |
| **POL** | Port of Loading |
| **POD** | Port of Discharge |
| **PO_No** | Which PO the item should belong to |

**PO_No is a grouping field**, not a unique ID for every row. Multiple different items can be assigned to the same PO. The example uses **a configurable rule in the VBA source of up to five distinct item numbers per PO**; actual rules would be defined with the business user.

The total input size is **not fixed at 40 rows**. You can paste 20, 60, 100 or any other number of item lines in columns A:E. The macro determines the populated range dynamically, reads the values into an array, and validates every partially populated row rather than silently dropping incomplete records.

> A quantity of 0, a missing field or an Excel `#N/A` error is treated as an exception requiring review, **not** as a row to be skipped.

## Professional background and confidentiality

At Salling Group, I developed and maintained Excel/VBA automation for recurring order-related work. In a recurring workflow involving approximately 40 orders at the time, the process was reduced from several hours to approximately one hour.

**This repository is NOT the original company solution.** It is a newly written, educational demonstration using fictional data and no company files, code, credentials or SAP integration. The 40-order figure is historical context, **not** a limit of the algorithm or a performance result from this demo.

## What the demo does

1. Reads five Excel input columns, regardless of how many item lines are entered.
2. Skips only completely blank rows.
3. Flags missing Varenr, POL, POD or PO assignment; Excel errors; and invalid quantities.
4. Uses **PO_No** to group up to five different item numbers onto a PO (demo assumption).
5. Produces a **Validation** worksheet with each line's status and a **PO_Summary** with quantities and counts per PO.
6. **Never places an order** or connects to an external system.

A 20-line source sheet can contain POs with one, two, three, four or five items; their sizes are determined by the **PO_No values**, not by row positions.

## Run it (Windows desktop Excel)

1. Download [`src/OrderWorkflowDemo.bas`](src/OrderWorkflowDemo.bas).
2. Open a blank workbook and save it as `.xlsm`.
3. Open the VBA editor (`Alt+F11`), choose **File → Import File**, and import the `.bas` module.
4. Run `SetupDemoData`. Enter a number such as `20`, `60` or `100`; it generates fictional item lines, with example PO group sizes of 1, 3, 5, 2 and 4.
5. Adjust or replace the input in the **Orders** sheet if desired. Columns A:E must be `Varenr`, `Kvantitet`, `POL`, `POD`, `PO_No` (in that order). Keep item and PO codes formatted as text if leading zeroes matter.
6. Run `ValidateAndSummarise`.
7. Inspect **Validation** and **PO_Summary**.

**Important:** Enable macros only if you trust their source. The VBA uses Windows Excel's `Scripting.Dictionary` through late binding.

## Documentation

- [Case study: business process and design decisions](docs/case-study.md)
- [Test cases: variable sizes, missing data and PO grouping](docs/test-scenarios.md)
- [VBA source](src/OrderWorkflowDemo.bas)

## Important limitations

The demonstration assumes positive whole-number quantities and disallows repeating an item number within the same PO. It does **not** enforce POL/POD route consistency across a PO because that requirement has not been specified. The five-distinct-items limit is an illustrative business rule, not a verified description of the original company's rules. It does not create POs in SAP, and it has no production permissions, integration, or automated regression-test suite.

**Development status:** Source and documentation have been reviewed structurally, but the VBA has **not yet been executed in desktop Excel**. This private repository should remain private pending real execution tests and review for accuracy.
