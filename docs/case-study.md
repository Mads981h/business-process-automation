# Case study — Dynamic item assignment to purchase orders

## Business problem

A recurring purchase-order workflow can involve different volumes of input data. A spreadsheet might contain 20, 60 or 100 item lines on different occasions. Each line provides five required inputs:

1. **Varenr** — item number
2. **Kvantitet** — quantity
3. **POL** — Port of Loading
4. **POD** — Port of Discharge
5. **PO_No** — which purchase order the item belongs to

Several item numbers can belong to the same PO. The user determines the desired size of the POs through their PO assignments. In this **fictional demonstration**, an individual PO can contain up to five *different* item numbers.

## The critical modelling distinction

**Number of item lines is not number of POs.** A PO number may repeat across different item rows. Therefore, checking that every PO number is globally unique would be incorrect.

The true key in this demo is a PO grouping plus its distinct item numbers. The program counts and totals only records that pass its illustrative validation rules.

## Processing logic

1. Identify the last used row **across all five columns**, not just the first column.
2. Read the resulting rectangle into a VBA array (a two-dimensional vector of records).
3. Ignore completely blank rows only.
4. **Inspect incomplete records**: missing fields, quantities of zero or below, non-numeric quantities, and Excel errors (including `#N/A`) are reported as exceptions instead of being silently dropped.
5. On each valid record, use `PO_No` to select the PO group.
6. Check the illustrative limit of five **distinct** item numbers and flag a repeated item number assigned to the same PO.
7. Produce a line-level validation sheet and a grouped PO summary.

The data volume scales with the occupied range: there is no hardcoded loop from row 1 to 40.

## Why this matters

Processing only nonempty values might look convenient but can hide invalid orders. In particular:

- `Kvantitet = 0` is a record that requires review, not an absence of data.
- `#N/A` is an error to report, not a line to discard.
- A row with `PO_No` but no item number must remain visible for correction.
- Five items with the same PO number are **one PO group**, not five duplicate POs.

This separation of data extraction, data validation and PO grouping is transferable to other administrative processes.

## Professional context

At Salling Group, I independently built an Excel/VBA automation for recurring order-related work and reduced one recurring workflow from several hours to around an hour. About 40 orders was a past workload, **not an intrinsic volume limit**. This project is not based on original employer code, internal datasets or business-system integrations.

## Explicit assumptions and open questions

The demonstration currently assumes:
- Quantities must be positive whole numbers (not fractional).
- A repeated Varenr on the same PO needs review.
- Each PO can have at most five **distinct** Varenr.
- POL and POD must be populated on every row; no cross-line route consistency rule is enforced.

These are transparent **demo rules**, not claims about the real system. To make the model more faithful, confirm whether five items was a strict upper limit, whether the same item could appear twice within a PO, and what constraints applied to POL and POD across a PO.

## Not a production tool

This workbook does not contact SAP, place orders, authenticate users, or implement an audit trail. It is an independently developed case that illustrates process understanding and VBA logic. Execution and manual checks in Windows Excel remain outstanding before it can be described as tested code.
