# Business Process Automation | Excel & VBA

> From repetitive manual work to a controlled, repeatable process.

A portfolio case that shows how I approach business process improvement: **understand the problem → define validation rules → build a solution → test → document → improve**.

## Professional background

At Salling Group, I independently developed and maintained an Excel/VBA automation associated with approximately **40 recurring orders**. In that actual project, a recurring workflow was reduced from **several hours to around one hour**.

**Important distinction:** This repository contains a **new, educational demonstration**, not the original employer solution. All example data are fictional. There are no SAP connections, internal templates, proprietary code, credentials or company files.

## The demonstration

The workbook demo simulates an administrative order-review workflow:

1. Generate **40 synthetic orders**.
2. Run checks for blank identifiers, duplicates and invalid quantities.
3. Flag exceptions for a human to review.
4. Summarise results on an Excel worksheet.

| Demo outcome | Expected |
|---|---:|
| Synthetic records | 40 |
| READY | 37 |
| REVIEW | 3 |
| External transactions | 0 |

The demo results are **not a processing-time benchmark**. The historical time improvement above refers solely to my professional experience, not this fictional example.

## Try it in Excel (desktop)

1. Download [`src/OrderWorkflowDemo.bas`](src/OrderWorkflowDemo.bas).
2. Open a blank Excel workbook and save it as `.xlsm`.
3. Open the VBA editor using `Alt+F11` (Windows). Choose **File → Import File** and select the `.bas` module.
4. Run `SetupDemoData`. This creates fictional data in an `Orders` worksheet.
5. Run `ValidateAndSummarise`.
6. Inspect the `Orders`, `Validation` and `Summary` sheets.

Enable macros only in files you trust. No real orders are placed.

## Read the case

- [Case study: business problem, approach and limitations](docs/case-study.md)
- [Validation scenarios and expected outcomes](docs/test-scenarios.md)
- [VBA demonstration module](src/OrderWorkflowDemo.bas)

## What this illustrates

- Business analysis and process mapping
- Excel/VBA implementation
- Data quality and exception handling
- Testing and operational documentation
- Translating technical details into business-relevant output

## Scope and next steps

The current example intentionally excludes SAP integration, credentials, real order placement, and production controls. Future iterations could add a configurable rules table, structured audit log, automated tests and reviewer sign-off.

**Privacy:** Keep this repository private until the content has been reviewed for publication. The example is not endorsed by, supplied by, or connected to Salling Group.
