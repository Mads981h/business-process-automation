# Business Process Automation | Excel/VBA and PO workflows

> A portfolio case about designing practical tools that connect **data, people, and business processes**.

## The real problem behind this project

During my time at Salling Group, I independently built and maintained an Excel/VBA-based tool supporting purchase-order preparation and creation. A recurring workflow that previously took several hours was reduced to around one hour in the context in which it was used. The tool was useful and relatively user-friendly, although not fully finished.

It went beyond filling out a spreadsheet. The workflow combined:

1. **14 user-facing columns** including Varenr, Kvantitet, ETD, ETA, POL, POD, PO #, Purpose, Forwarding Agent, Incoterms, Urgency Date, Container Size, Discount, and Freight Cost.
2. **Background data** to suggest fields such as Incoterms, ETA, forwarding agent, container size and freight cost when sufficient inputs were provided.
3. **Human oversight:** coordinators entered optional details and decided which items should be grouped under each PO number.
4. **SAP-based PO creation** in the original workplace tool and feedback of the actual SAP PO number into the Excel sheet after successful creation.

The number of rows could vary, and multiple item numbers could be grouped into the same PO. The example of five items on one PO is not a verified hard maximum.

➡️ **[Read the original workflow at a high level](docs/original-workflow.md)**

## What is actually in this repository today?

**Important:** The current VBA module is a *small educational prototype*, not a recreation of the full system described above.

The existing [`src/OrderWorkflowDemo.bas`](src/OrderWorkflowDemo.bas) focuses on just **five fields**: Varenr, Kvantitet, POL, POD and PO_No. It demonstrates reading variable amounts of Excel input, validating data, and grouping item lines by PO number.

It does **not yet** implement the full 14-column experience, suggestions from background data, real or simulated SAP order creation, or return of the final system PO number.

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

- 14-column Excel interface and separate fictional reference-data sheets.
- Automatic suggestions with explicit business rules and a clear distinction between suggestions and manual overrides.
- User-controlled PO grouping with variable numbers of item lines.
- Validation and a transparent exception review.
- **Simulated** SAP submission and return of **fictional** PO numbers, with no external system access.
- Repeatable tests and a short demonstration for non-technical hiring managers.

## Privacy and provenance

No Salling Group source code, internal datasets, credentials, screenshots, SAP endpoints or technical integration details are included here. The documented workflow is a high-level description by the author. All code and generated examples are independent portfolio material.

**Keep this repository private until the description and implementation have been checked for accuracy and suitability for public sharing.**
