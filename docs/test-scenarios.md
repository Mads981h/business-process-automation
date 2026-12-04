# Test scenarios

Run `SetupDemoData`, then `ValidateAndSummarise`.

| Input case | Location | Expected status | Explanation |
|---|---|---|---|
| Normal record | Most rows | READY | Required fields supplied and quantity valid |
| Blank product | Excel row 8 | REVIEW | Missing product ID |
| Zero quantity | Excel row 16 | REVIEW | Quantity must be positive |
| Repeated order ID | Excel row 25 | REVIEW | Duplicate order ID |

**Expected totals:** 40 input rows; 37 `READY`, 3 `REVIEW`.

Additional manual tests to try (edit one cell in the `Orders` worksheet and rerun):
- Set quantity to `abc`: expect `REVIEW` / quantity must be numeric.
- Set quantity to `2.5`: expect `REVIEW` / quantity must be a whole number.
- Clear an order ID: expect `REVIEW` / missing order ID.
- Fix all three original problems: expect 40 `READY` after rerunning.

The procedure updates the `Validation` and `Summary` tabs in place. Rerunning `SetupDemoData` restores the original synthetic input.
