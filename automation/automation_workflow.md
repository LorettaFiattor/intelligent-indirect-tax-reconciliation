# Power Automate Desktop — Automation Workflow

## 1. Overview

This workflow forms the reporting automation layer of the Intelligent Indirect Tax Reconciliation & Analytics proof of concept. It imports prepared invoice-level data, calculates reconciliation summary metrics, and generates a formatted Excel report for downstream Power BI analysis.

The final Main flow contains 63 numbered actions, including six disabled legacy initialization actions. Invoice aggregation and upstream reconciliation are handled outside the active PAD matching logic using Excel and Power Query.

## 2. Workflow architecture

```mermaid
flowchart TD
    A[ERP transactions] --> C[Power Query aggregation and reconciliation]
    B[Tax engine results] --> C
    C --> D[Prepared Excel worksheets]
    D --> E[PAD data extraction]
    E --> F[Status counts and match rate]
    F --> G[Excel detail and summary report]
    G --> H[VBA formatting and save]
    H --> I[Power BI analytics]
```

This diagram represents logical data flow, not a fully unattended refresh pipeline.

## 3. Input workbooks and dependencies

| Component | Worksheet / function | Publication file |
|---|---|---|
| ERP transactions | `ERP_Aggregated` | `../data/erp_transactions.xlsx` |
| Tax engine results | `TaxEngine_Aggregated` | `../data/tax_engine_results.xlsx` |
| Upstream reconciliation | `Tax_Reconciliation` | `../power-query/invoice_reconciliation.xlsx` |
| Excel macro template | Report generation and formatting | Original working file: `Tax_Report_Formatter.xlsm` |
| Final report | Invoice details and reconciliation summary | `../excel/tax_reconciliation_report.xlsx` |

Publication filenames differ from the original working filenames. The macro template and workbook connections require separate review. These relative paths describe the repository layout, not configured PAD runtime paths.

## 4. Action-level implementation

| Actions | Stage | Implementation |
|---|---|---|
| 1–4 | ERP extraction | Open Excel, activate `ERP_Aggregated`, read worksheet into `ERPAggregated`, close Excel. |
| 5–8 | Tax engine extraction | Open Excel, activate `TaxEngine_Aggregated`, read into `EngineAggregated`, close Excel. |
| 9–12 | Reconciliation extraction | Open reconciliation workbook read-only, activate `Tax_Reconciliation`, read into `ReconciliationResults`, close Excel. |
| 13–18 | Legacy initialization | Disabled creation and initial-row deletion actions for three data tables. |
| 19–22 | Counter initialization | Set `TotalInvoices`, `MatchedCount`, `ExceptionCount`, and `MissingCount` to zero. |
| 23–34 | Status analysis | Iterate through `ReconciliationResults`; increment total and applicable status counters. |
| 35–38 | Match rate | Initialize to zero and calculate percentage only when total invoices exceeds zero. |
| 39–47 | Detail report | Open macro template, rename worksheet, write data beginning at A2, write five headers, run `FormatTaxReport`. |
| 48–60 | Summary report | Add and activate `Reconciliation Summary`; write title, labels and calculated metrics. |
| 61 | Summary formatting | Run `FormatReconciliationSummary`. |
| 62–63 | Output | Save final Excel report and close Excel. |

The active flow imports both aggregated source tables, but the visible summary and report logic operates on `ReconciliationResults`; it does not independently compare the two source tables.

## 5. Key workflow variables

| Variable | Purpose |
|---|---|
| `ERPExcel`, `TaxEngineExcel`, `ReconciliationExcel` | Source Excel instances |
| `ERPAggregated`, `EngineAggregated` | Imported aggregated source data tables |
| `ReconciliationResults` | Prepared invoice-level reconciliation data table |
| `CurrentSummaryRow` | Current record in the summary loop |
| `TotalInvoices` | Number of records processed |
| `MatchedCount` | Records with status `Matched` |
| `ExceptionCount` | Records with status `Exception` |
| `MissingCount` | Records whose status starts with `Missing` (case-insensitive) |
| `MatchRate` | Matched records as a percentage of total records |
| `ReportExcel` | Excel reporting instance |

## 6. Summary calculation logic

```text
TotalInvoices = 0
MatchedCount = 0
ExceptionCount = 0
MissingCount = 0

For each row in ReconciliationResults:
    TotalInvoices += 1
    If Status equals "Matched": MatchedCount += 1
    If Status equals "Exception": ExceptionCount += 1
    If Status starts with "Missing" (ignore case): MissingCount += 1

MatchRate = 0
If TotalInvoices > 0:
    MatchRate = MatchedCount / TotalInvoices * 100
```

This pseudocode describes the implemented PAD logic; it is not executable PAD source code. The total counter assumes the imported table contains one valid record per invoice. The match-rate safeguard prevents division by zero, but does not independently validate data completeness or uniqueness.

## 7. Excel report generation

The detailed report contains five columns: Invoice ID, ERP Tax, Engine Tax, Difference, and Status. PAD writes the imported data beginning in cell A2 and populates the headers in row 1. The `FormatTaxReport` macro formats the detail report.

The summary worksheet contains the following metrics:

| Metric | Value cell |
|---|---|
| Total Invoices | B3 |
| Matched Invoices | B4 |
| Tax Exceptions | B5 |
| Missing Invoices | B6 |
| Match Rate (%) | B7 |

The `FormatReconciliationSummary` macro formats the summary before PAD saves and closes the report.

## 8. Performance optimization

The earlier loop-based approach encountered performance difficulties when processing the larger synthetic dataset. The optimized design moves aggregation and upstream reconciliation into Excel/Power Query and uses PAD to import prepared results and generate reports. This reduces the need for repeated record-level matching within PAD. Six legacy initialization actions remain disabled in the final flow.

No controlled runtime benchmark or measured labor-savings estimate is claimed.

## 9. Workflow screenshots

### Source data extraction
![Actions 1–7](workflow_screenshots/01_source_data_extraction.png)

### Reconciliation data import
![Actions 8–14](workflow_screenshots/02_reconciliation_data_import.png)

### Invoice status analysis
![Actions 22–30](workflow_screenshots/03_invoice_status_analysis.png)

### Match rate calculation
![Actions 31–39](workflow_screenshots/04_match_rate_calculation.png)

### Report generation
![Actions 46–51](workflow_screenshots/05_report_generation.png)

### Summary and output
![Actions 58–63](workflow_screenshots/06_summary_and_output.png)

Personal file paths are redacted in the publication screenshots.

## 10. Execution requirements and limitations

- Windows, Power Automate Desktop and desktop Microsoft Excel with Power Query and permitted VBA execution are required to reproduce the workflow.
- The source worksheets and reconciliation results must be prepared and current before PAD execution. No explicit Power Query refresh action is present in the reviewed flow.
- Original PAD file paths are machine-specific and must be configured for another environment. Renaming or moving publication copies does not update internal connections.
- The report formatter must be available with the expected macros and worksheet structure. Use trusted macro code only.
- The screenshots and documentation describe the implemented workflow; they are not an importable PAD package. Independent deployment has not been tested.
- The workflow counts prepared statuses rather than independently verifying tax rates, legal tax liability or the correctness of upstream reconciliation.
- The dataset is synthetic. Results illustrate reconciliation and exception-management capabilities, not actual tax liabilities or realized savings.

## 11. Business application

The design illustrates how tax and finance teams can consolidate transaction-level tax data, monitor reconciliation outcomes, standardize exception reporting, and support investigation through downstream business intelligence. Production adoption would require additional refresh orchestration, validation, access controls, error handling and deployment testing.
