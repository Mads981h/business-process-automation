# Case study: a safer repetitive order workflow

## 1. Context and motivation

In business operations, recurring administrative work often combines repetitive data entry with judgment-based exceptions. The cost of the task is not only the time spent: rework and uncertainty about data quality can also matter.

**Professional context:** At Salling Group, I independently developed an Excel/VBA automation for a recurring order-related workflow involving approximately 40 orders. That experience motivates this demonstration. **This is a fictional reconstruction, not the employer's actual tool or process.**

## 2. Problem definition

Consider a team receiving 40 order lines in a spreadsheet. The team needs to check that each line is usable before further handling. In a fully manual process, checking, copying and reviewing each record risks inconsistent treatment.

### Goal

Build a small, transparent workflow that:
- performs repeatable checks consistently;
- flags records requiring a person's decision;
- gives the team a short summary;
- never silently sends a transaction to an external system.

## 3. Design decisions

**Data generator.** A VBA procedure generates 40 fictional order rows with controlled exceptions. A reader can inspect and rerun the same input without access to internal business systems.

**Validation rules.** We explicitly verify non-empty order and product identifiers, unique order IDs and positive whole-number quantities. Each result gets a status and a human-readable explanation.

**Human in the loop.** Invalid records are **flagged**, not corrected or submitted automatically. A colleague remains responsible for investigating them.

**Separation of concerns.** Input, validation results and a summary are kept in separate Excel worksheets. This makes the transformation straightforward to inspect.

## 4. Expected demonstration result

- Input: 40 fictional rows
- READY: 37 rows
- REVIEW: 3 rows
- Transaction submission: **none**

The example deliberately injects three independent issues. These expected numbers are logical test expectations for the provided code and sample data; they are **not a measured production benchmark**.

## 5. Business value

The main value illustrated here is *consistency and visibility*: a team can apply the same checks to every record and concentrate on exceptions instead of repeating basic checks manually.

In my real professional experience, I reduced a recurring order-processing task from several hours to approximately one hour through Excel/VBA automation. Those historical figures are separate from this demo and cannot be reproduced from its synthetic input alone.

## 6. Limitations

This small illustration is **not** a production application. It has no authentication, role management, SAP integration, transaction locking, audit-retention policy or data-access controls. The duplicate rule is simplified to a single order ID. It also assumes an Excel desktop environment capable of running macros.

## 7. Improvements worth exploring

1. Store checks in a configurable rules table rather than hard-coding them.
2. Add structured logging and a reviewer sign-off process.
3. Distinguish invalid source records from legitimate repeats.
4. Add automated regression tests and an error-rate dashboard.
5. Introduce secure integration only after mapping the real process and obtaining system-owner approval.

## 8. Skills demonstrated

Problem framing · Business rules · VBA implementation · Data validation · Exception handling · Clear documentation · Continuous improvement
