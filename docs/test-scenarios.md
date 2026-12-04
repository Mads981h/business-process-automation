# Manual test plan

**Execution status:** These are expected behaviours, not claims of successful Excel test execution.

## A. Dynamic input size

1. Run `SetupDemoData` and enter `20`, then `ValidateAndSummarise`. Expected: **20 READY**, **0 REVIEW**.
2. Repeat with `60`. Expected: **60 READY**, **0 REVIEW**.
3. Repeat with `100`. Expected: **100 READY**, **0 REVIEW**.
4. Add a valid extra row manually with a new Varenr, positive Kvantitet, POL, POD, and its own PO_No. It should be included automatically without code changes.
5. Leave a fully blank row between populated rows. It should be ignored. A partially populated row must be included and flagged.

## B. Input errors

Edit one generated input record at a time, then rerun `ValidateAndSummarise`:

| Change | Expected |
|---|---|
| Clear Varenr | REVIEW: missing/invalid Varenr |
| Set Kvantitet to 0 | REVIEW: quantity must be greater than zero |
| Set Kvantitet to `=NA()` | REVIEW: quantity contains an Excel error |
| Set Kvantitet to nonnumeric text | REVIEW: quantity is missing or not numeric |
| Clear POL | REVIEW: missing/invalid POL |
| Clear POD | REVIEW: missing/invalid POD |
| Clear PO_No | REVIEW: missing/invalid PO number |

## C. PO assignment and group sizes

- In the generated example, PO groups contain between **1 and 5 different item numbers**. The repeated PO number on separate rows is valid.
- Assign an additional *new* Varenr to a PO that already contains five distinct valid items; the additional line should be flagged for review.
- Repeat an existing Varenr on the same PO: flagged under the demo's explicit no-duplicate-item rule.
- Move an item to another PO that has capacity: the grouped count and summed quantity should change.
- The **PO_Summary** should aggregate *READY* lines only; any `REVIEW` records remain visible on **Validation**.

## D. Production boundaries

- No external transactions should be performed.
- No connection to SAP, company systems or network services should occur.
- Never use actual employer data to test this portfolio example.
