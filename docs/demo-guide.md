# Hands-on demonstration guide

This is an **independent educational reconstruction** of a past business-process improvement project. Everything here is fictional: items, shipping ports, transit times, freight rates, volumes, PO numbers and forwarders.

## What you can demonstrate

1. **Flexible input volumes:** 20, 60 or 100 item lines, without rewriting the code.
2. **Fourteen user-facing input columns:** exactly the column roles described in the case study, plus two separate demo-status columns.
3. **Reference data:** fictional historical item/port rates and fictional logistics routing rules.
4. **Proposals:** VBA fills blank ETA, Forwarding Agent, Incoterms, Container Size and Freight Cost using available reference data.
5. **User-controlled grouping:** any number of lines can share one temporary PO number. There is NO five-item-per-PO limit in this version.
6. **Pre-run review:** incomplete or inconsistent rows are marked `REVIEW`.
7. **Sequential simulated processing:** valid PO groups receive fictional IDs `SIM-PO-0001`, `SIM-PO-0002`, etc.; the old temporary IDs are replaced in the input sheet and recorded in a PO register.
8. **Post-run action:** order emails stay a manual coordinator task.

The original Excel tool used Power Query for dynamic supporting data. The current workbook demo works without PQ by looking up its own fictional reference tables; the [optional M query](../powerquery/EnrichedHistory.pq) demonstrates how a PQ data-enrichment layer can be added.

## Fastest way to run

Prerequisites: **desktop Microsoft Excel with VBA support**; on Windows, the VBA module uses `Scripting.Dictionary` via late binding.

1. Open a **new blank Excel workbook**.
2. Save it as `PO_Workflow_Demo.xlsm`. Don't use employer data.
3. Open Visual Basic (`Alt+F11`), then **File → Import File**.
4. Import [`src/FullPOWorkflowDemo.bas`](../src/FullPOWorkflowDemo.bas).
5. Run **`SetupFullDemo`**, choose `20`. It creates `PO_Input`, `Historical`, `Logistics`, `PO_Register` and fills the 14-column input using fictional examples.
6. Inspect the input: some PO groups contain **more than five item lines**. The quantity, dates and freight rates are made up.
7. Run **`RefreshDemoSuggestions`** if you clear or change proposal cells. The macro preserves nonblank coordinator-entered cells; clear an old proposal before refreshing after you change its inputs.
8. Run **`ValidateDemoInput`** and check columns `Status` and `Notes`.
9. Run **`SimulatePOCreation`**. It first revalidates the input, processes valid PO groups separately, updates the temporary PO numbers to fictional `SIM-PO-...` values and records them on `PO_Register`.
10. Run `SimulatePOCreation` again: already simulated IDs should not be submitted a second time.

**Never run this demonstration inside an employer workbook.** It overwrites its own named demo sheets when you run setup.

## Optional Power Query extension

The setup macro creates two real Excel tables:

- `tblHistorical` in `Historical`
- `tblLogistics` in `Logistics`

Open **Data → Get Data → From Other Sources → Blank Query** (wording depends on Excel version). In **Advanced Editor**, paste the contents of [`powerquery/EnrichedHistory.pq`](../powerquery/EnrichedHistory.pq).

Choose **Close & Load To… → Table → New worksheet** to see how PQ joins item history with routing rules, resolves a proposed Incoterm and flags `UNVERIFIED` item dimensions. Open the query's connection properties and enable **Refresh data when opening the file**.

This query is an **optional demonstration**: the VBA macro's built-in lookup remains the fallback. The query output is not currently wired to the VBA input proposals. PQ refresh on file open is therefore not a claim that the macro responds to every cell edit.

## Optional upstream R simulation

Run:

```bash
Rscript scripts/generate_synthetic_extract.R data
```

This creates two CSV files with fictional history and logistics rules. It **does not** connect to Datasphere, Azure or SAP. It represents the design of a periodic data preparation step. The existing workbook source tables are stand-alone demo fixtures and are not automatically replaced by this R script.

## Illustrative example of grouping

| Varenr | Kvantitet | POL | PO # |
|---|---:|---|---|
| SKU-001 | 5 | Shanghai | TMP-001 |
| SKU-002 | 10 | Shanghai | TMP-001 |
| SKU-003 | 15 | Ningbo | TMP-002 |
| SKU-004 | 20 | Ningbo | TMP-002 |

After simulated creation, each of the first two lines would show the same `SIM-PO-0001` and each of the next two the same `SIM-PO-0002`; no actual SAP order is created.

## Known limitations

- The container size is a **rough, fictional line-level estimate** based on volume per unit and quantity. It does NOT validate the loadability of the complete PO or real containers.
- Some fictive UoM data are intentionally marked `UNVERIFIED`. Never describe the container estimate as a reliable real-world capacity check.
- Freight calculations use invented per-unit rates and route surcharges, not real quotations.
- The model assumes positive whole-number quantities and chosen required fields. These are demo validation rules, not verified historical company business rules.
- Original business rules, internal data handoffs, SAP transactions and failure recovery are **not replicated**.
- The VBA module has been reviewed as source text, but **has not been executed in desktop Excel here**. Run the tests below before sharing it as a working production-quality example.

See [test plan](test-plan-full.md).
