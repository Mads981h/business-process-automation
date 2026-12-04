# Test plan — full 14-column workbook

**Status: planned manual Excel tests, not yet executed in desktop Excel.**

## 1. Flexible line count

- In a clean workbook, run `SetupFullDemo` with `20`, `60` and `100` on separate runs. Each run should populate the corresponding number of item rows, with **no hard-coded upper limit of 40**.
- Run `ValidateDemoInput` after each setup. All source rows should be marked `READY`, provided that the synthetic lookup examples generate their expected proposals.
- The generator deliberately makes some PO groups with **six** item lines, demonstrating that five is not a fixed PO-size cap.

## 2. Suggestions and user overrides

- For one row, clear **ETA**, **Forwarding Agent**, **Incoterms**, **Container Size** and **Freight Cost**. Run `RefreshDemoSuggestions`. The proposals should return using the fictional history and routing rules.
- Enter a custom nonblank Forwarding Agent; rerun suggestions. The macro should **not overwrite** that manual value.
- Change **POL** to an unknown location, clear the former proposals and rerun. Missing proposals should remain empty and relevant validation should mark `REVIEW`.
- Ensure the row with an `UNVERIFIED` item reference **never** claims a verified container fit.

## 3. Invalid source records

One change at a time; run `ValidateDemoInput`:
- Clear Varenr → `REVIEW`.
- Set Kvantitet to 0 → `REVIEW`.
- Set Kvantitet to `=NA()` → `REVIEW`.
- Clear ETD → `REVIEW`.
- Clear PO # → `REVIEW`; no order should be created for the unassigned line.
- Leave a completely blank row among valid rows → it should be ignored.
- Place another valid item row after a blank row → it should still be detected.

## 4. Group-level simulation

- Start from clean demo input, mark one line `REVIEW` by removing a mandatory value. Run `SimulatePOCreation`: the **entire temporary PO group containing that line** must be held back; other valid groups can still be simulated.
- Verify that all rows from a successfully simulated group receive the same fictional `SIM-PO-...` ID in **PO #**.
- Inspect `PO_Register`: exactly one new entry per successfully simulated PO group, showing line count and quantity.
- Rerun `SimulatePOCreation`: already simulated PO IDs must not be submitted twice.

## 5. Technical boundaries and data provenance

- Search VBA source for external connections, SAP objects, network calls and mail sending: none should exist.
- Verify synthetic item IDs and fictional forwarding agents; no company data should be present.
- The optional Power Query example should load from `tblHistorical` and `tblLogistics` and be configured for refresh on open in Excel.
- The optional R script must write only local fictive CSV data.

## Test evidence

Capture the date, Excel version and actual/expected results after executing in real Excel. Do not mark the macros as *tested* solely because the source files exist.
