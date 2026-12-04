# Business Process Automation | SAP Datasphere, R, Azure, Power Query & VBA

> A portfolio case about designing practical tools that connect **data, people, and business processes**.

## The real problem behind this project

During my time at Salling Group, I independently built and maintained an Excel-based workflow combining a **daily automated R data process run through Azure**, data sourced from **SAP Datasphere**, **Power Query (PQ)** for refreshing supporting data when the workbook was opened, and **VBA** for automated purchase-order creation in SAP. A recurring workflow that previously took several hours was reduced to around one hour in the context in which it was used. The tool was useful and relatively user-friendly, although not fully finished.

It went beyond filling out a spreadsheet. The workflow combined:

1. **14 user-facing columns** including Varenr, Kvantitet, ETD, ETA, POL, POD, PO #, Purpose, Forwarding Agent, Incoterms, Urgency Date, Container Size, Discount, and Freight Cost.
2. **Two-stage data updating:** a scheduled **R process on Azure ran once per day**, using data from **SAP Datasphere**; Power Query **refreshed the workbook data on opening the Excel file**, supporting historical-data- and logistics-rule-based suggestions. **POL + Varenr + Kvantitet** were needed for suggested container size and freight cost.
3. **Human oversight:** coordinators supplied optional details, assigned item lines to their POs, and checked order status **before** starting the automation.
4. **Automatic, sequential SAP PO creation:** the original tool processed each PO group in turn, then replaced the provisional identifier with its **actual SAP PO number**.
5. **Post-processing by coordinators:** order emails were sent after the macro had run.

The number of rows could vary, and multiple item numbers could be grouped into the same PO. **Opening the workbook refreshed PQ; it did not itself trigger the daily R process.** The exact handoff/storage between the R job and PQ is not documented. The example of five items on one PO is not a verified hard maximum.

**A genuine limitation:** I wanted to validate suggested container sizes more accurately, but underlying units of measure (UoM) and actual item dimensions were not sufficiently reliable. Correcting that master data was outside my remit. The tool made suggestions; it did **not** guarantee correct physical container sizing.

➡️ **[Read the original workflow at a high level](docs/original-workflow.md)**

## What is actually in this repository today?

**Important:** The current VBA module is a *small educational prototype*, not a recreation of the full system described above.

The existing [`src/OrderWorkflowDemo.bas`](src/OrderWorkflowDemo.bas) focuses on just **five fields**: Varenr, Kvantitet, POL, POD and PO_No. It demonstrates reading variable amounts of Excel input, validating data, and grouping item lines by PO number.

It does **not yet** implement the full 14-column experience, **daily R/Azure data preparation, Datasphere-sourced inputs, Power Query refresh or data-backed suggestions**, real or simulated SAP order creation, or return of the final system PO number. This five-field VBA demo is not representative of the original project's complete technical architecture.

The current module also uses an **illustrative maximum of five distinct items per PO**. That is a demo rule, **not** a confirmed constraint from the original solution. We will revisit it as we develop a more faithful synthetic reconstruction.

## Run the present five-field prototype

1. Download [`src/OrderWorkflowDemo.bas`](src/OrderWorkflowDemo.bas).
2. In Windows desktop Excel, open a blank workbook and save it as `.xlsm`.
3. Open the VBA editor (`Alt+F11`), choose **File → Import File**, and import the `.bas` file.
4. Run `SetupDemoData` and choose a synthetic item-line count, such as 20, 60 or 100.
5. Run `ValidateAndSummarise`.
6. Inspect the `Orders`, `Validation` and `PO_Summary` worksheets.

The current demonstration does not connect to SAP or create real orders. **It has not yet been executed and verified in desktop Excel.**

## Documentation

- [Original end-to-end workflow, as described by its author](docs/original-workflow.md)
- [Technical case study for the smaller demo](docs/case-study.md)
- [Manual test scenarios](docs/test-scenarios.md)
- [VBA demonstration module](src/OrderWorkflowDemo.bas)

## Roadmap

Recreate the workflow **independently, with synthetic data and new code**:

- 14-column Excel interface and **fictional** daily input extracts simulating the R/Azure/Datasphere upstream process, followed by **Power Query refresh-on-open**, synthetic historical data and fictional logistics lookups.
- Automatic suggestions from documented example rules, with manual review and override.
- User-controlled PO grouping, independent of total input volume.
- Pre-run status checks and a transparent exception review.
- **Simulated sequential** PO creation and return of **fictional** PO numbers, with no SAP access.
- Post-run reminder for manual order emails.
- Explicit warning where missing or unreliable UoM/dimensions prevent trustworthy container-size validation.
- Repeatable tests and a short demonstration for non-technical hiring managers.

## Privacy and provenance

No Salling Group source code, internal datasets, credentials, screenshots, SAP endpoints or technical integration details are included here. The documented workflow is a high-level description by the author. All code and generated examples are independent portfolio material.

**Keep this repository private until the description and implementation have been checked for accuracy and suitability for public sharing.**
