# Automation Controls & Safeguards

## 1. Purpose and scope

This document describes the controls demonstrated by the Intelligent Indirect Tax Reconciliation & Analytics proof of concept. Power Query handles upstream data preparation and reconciliation; Power Automate Desktop (PAD) reads the prepared results, calculates summary metrics and generates an Excel report. Power BI supports subsequent analysis. The solution uses synthetic data and is not a production tax compliance system.

## 2. Control matrix

| Control | Implementation | Risk addressed | Evidence / limitation |
|---|---|---|---|
| Invoice-level aggregation | Consolidate transaction lines by invoice before comparison | Inconsistent comparison granularity | Upstream Power Query logic; detailed M code to be documented separately |
| Reconciliation and classification | Compare ERP and Tax Engine invoice records and classify results | Unidentified discrepancies or missing records | Prepared `Tax_Reconciliation` worksheet; PAD actions 9–12 import results, rather than perform matching |
| Source protection | Open reconciliation workbook in read-only mode | Unintended source modification | Action 9 configuration verified; read-only settings for other workbooks not independently verified |
| Counter initialization | Set TotalInvoices, MatchedCount, ExceptionCount and MissingCount to zero | Carryover of prior counter values | Actions 19–22 |
| Status counting | Iterate over reconciliation rows; increment total and applicable status counters | Inconsistent summary reporting | Actions 23–34; assumes valid invoice-level rows and expected status values |
| Missing status detection | Case-insensitive starts-with comparison against `Missing` | Missed counts due to capitalization | Actions 31–33 |
| Zero-denominator safeguard | Initialize MatchRate to zero; calculate only when TotalInvoices > 0 | Division-by-zero error | Actions 35–38; zero invoices should be interpreted separately from a genuine 0% match rate |
| Standardized output | Write invoice-level results and headers, then run FormatTaxReport | Inconsistent report presentation | Actions 39–47; formatting is not a substitute for data validation |
| Summary reporting | Write totals, matched, exceptions, missing and match rate; run FormatReconciliationSummary | Limited visibility of reconciliation outcomes | Actions 48–61 |
| Output management | Save report and close Excel | Incomplete report handoff | Actions 62–63; successful save depends on valid paths and permissions |
| Exposure analysis | Use Power BI to quantify and prioritize discrepancies and missing records | Inefficient exception investigation | Downstream analytics; not a determination of legal tax liability |

## 3. Reconciliation metrics and validation

The following are expected results for the completed synthetic demonstration, not evidence of a live enterprise control operating effectively.

| Metric | Expected result |
|---|---:|
| ERP transaction lines | 1,000 |
| Tax Engine transaction lines | 992 |
| Combined synthetic transaction lines | 1,992 |
| Unique invoices reconciled | 600 |
| Matched invoices | 420 |
| Tax variance exceptions | 120 |
| Missing in ERP | 30 |
| Missing in Tax Engine | 30 |
| Total missing invoices | 60 |
| Total invoices requiring investigation | 180 |
| Match rate | 70% |

Expected control checks:

- Total invoices = matched + variance exceptions + missing = 420 + 120 + 60 = 600.
- Missing invoices = 30 + 30 = 60.
- Invoices requiring investigation = 120 + 60 = 180.
- Match rate = 420 / 600 × 100 = 70%.
- Confirm invoice IDs are unique in the prepared reconciliation output and that no blank or unrecognized status rows are counted.
- Compare results against the validation reference and downstream Power BI totals.

These checks are recommended review procedures; the visible PAD flow does not implement automated assertions for all of them. PAD's ExceptionCount represents rows with status `Exception`, not all 180 invoices requiring investigation.

## 4. Financial exposure interpretation

| Component | Amount |
|---|---:|
| Positive variance (ERP tax exceeds engine tax) | $3,106.44 |
| Negative variance magnitude | $3,103.86 |
| Absolute tax variance | $6,210.30 |
| Missing in ERP | $6,585.98 |
| Missing in Tax Engine | $8,266.47 |
| Gross potential exposure | $21,062.75 |

Gross potential exposure combines absolute tax variances and the tax amounts associated with missing invoices. It is an investigation metric, not confirmed liability, loss, recovery or realized savings. A matched invoice indicates agreement between the two sources under the reconciliation rules, not necessarily correct tax treatment. Variance direction alone does not establish overpayment or underpayment.

## 5. Execution dependencies and limitations

- The reviewed PAD flow reads existing worksheets. No explicit Power Query refresh action is visible; upstream data must be current before report generation.
- Local file paths, workbook names, worksheet names, Excel availability and macro permissions are execution dependencies. Published copies may require connection and path updates.
- The workflow uses a macro-enabled formatter and saves a separate report. The VBA implementation will be documented separately.
- Six legacy initialization actions (13–18) are disabled in the reviewed flow.
- Dedicated automated schema validation, unexpected-status handling, comprehensive error recovery, persistent run logging and audit-trail retention are not demonstrated in the reviewed actions.
- No production deployment, access-control framework, measured labor savings or live ERP/tax engine integration is claimed.
- Workflow screenshots must have personal paths removed before public sharing.

## 6. Recommended future enhancements (not implemented)

1. Parameterize input and output paths and explicitly orchestrate upstream refresh with completion checks.
2. Validate schemas, invoice uniqueness, mandatory fields and allowed statuses before generating reports.
3. Add automated control-total assertions and halt or flag runs with unexplained differences.
4. Implement structured error handling, run logs, timestamps and source version tracking.
5. Introduce exception ownership, review status, resolution evidence and approval workflows.
6. Apply appropriate access controls, retention policies and macro security for enterprise deployment.
7. Benchmark execution time and test with larger datasets before claiming performance gains.

## 7. Supporting evidence

See [Automation Workflow](automation_workflow.md) and the [workflow screenshots](workflow_screenshots/) for the reviewed PAD implementation. The data, Power Query, Excel and Power BI components provide additional evidence when published. The control descriptions are based on the reviewed flow and established demonstration results; they do not constitute an independent audit or production control certification.
