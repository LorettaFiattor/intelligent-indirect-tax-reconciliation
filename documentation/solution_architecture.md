# Solution Architecture

## Intelligent Indirect Tax Reconciliation & Analytics

This portfolio proof of concept combines synthetic Excel transaction data, Power Query, Power Automate Desktop (PAD), VBA and Power BI to support invoice-level indirect tax reconciliation and investigation.

## Logical architecture

```mermaid
flowchart TD
    E[ERP transactions] --> EA[Power Query: ERP aggregation]
    T[Tax Engine transactions] --> TA[Power Query: Tax Engine aggregation]
    EA --> R[Power Query reconciliation workbook]
    TA --> R
    R --> P[PAD: read prepared results and calculate summary metrics]
    P --> V[Excel and VBA: formatted operational report]
    V --> B[Power BI: executive and investigation dashboards]
    REF[Validation reference] -. Expected outcomes for testing .-> R
```

## Component responsibilities

| Component | Responsibility |
|---|---|
| Excel source workbooks | Store synthetic transaction lines and invoice-level aggregates. |
| Power Query | Aggregate tax by invoice ID, perform a full outer join, calculate differences and classify reconciliation outcomes. |
| Central reconciliation workbook | Store the prepared invoice-level results consumed by PAD for report generation. |
| PAD | Read source aggregates and prepared reconciliation results, calculate summary counts and match rate, and generate the Excel report. |
| VBA | Format reconciliation details and summary worksheets, highlight statuses and apply filters. |
| Excel reconciliation report | Store formatted reconciliation details and summary metrics; serve as the direct Power BI data source. |
| Power BI | Import the generated Excel report and analyze reconciliation performance, potential tax exposure and invoice-level details. |
| Validation reference | Provide expected outcomes for testing; not a production reconciliation input. |

## Data flow and dependencies

1. Synthetic ERP and Tax Engine transaction lines are aggregated separately by Invoice ID in their source workbooks.
2. The central workbook (`invoice_reconciliation.xlsx`, originally `Project2_Tax_Reconciliation.xlsx`) imports the aggregates and performs invoice-level reconciliation using Power Query. The demonstrated dataset contains 600 unique invoices.
3. PAD reads the prepared reconciliation results, calculates summary metrics and generates a formatted Excel report using the VBA template. The report includes Reconciliation Details and Reconciliation Summary worksheets.
4. Power BI connects directly to the PAD-generated Excel report (`tax_reconciliation_report.xlsx`, originally `Project2_Tax_Reconciliation_Report.xlsx`). Its three pages are Executive Overview, Exception Analysis, and Controls & Details.

## Refresh and operational boundaries

The reporting components form a sequential data flow. To process updated transactions:

1. Refresh and save the ERP and Tax Engine source aggregation workbooks.
2. Refresh and save the central reconciliation workbook.
3. Run PAD to regenerate the formatted Excel report at the configured output location. Ensure the regenerated report is available at the configured Power BI source path.
4. Refresh Power BI to import the updated report.

The current PAD workflow does not orchestrate upstream Power Query refreshes or trigger the downstream Power BI refresh. Automatic synchronization, unattended scheduling and enterprise deployment are outside the demonstrated scope.

The development filenames and local paths may differ from publication copies. The publication reconciliation workbook uses `C:\ProjectFolder\data\erp_transactions.xlsx` and `C:\ProjectFolder\data\tax_engine_results.xlsx` as its source paths. The publication Power BI dashboard uses `C:\ProjectFolder\excel\tax_reconciliation_report.xlsx`. These are neutral local paths, not automatically portable connections. Source connections and PAD input/output paths must be reviewed and configured for the local environment before attempting a refresh or workflow execution. Portability has not been independently verified.

## Design rationale

Separating reconciliation logic from reporting supports consistent business rules, operational investigation and management oversight. Moving the reconciliation logic from nested PAD loops to Power Query addressed a performance bottleneck encountered during development; no quantified production time savings are claimed.

## Scope and development approach

This is a functional proof of concept using synthetic data, not a live ERP or tax engine integration. Reconciliation identifies differences and missing records; it does not establish statutory tax correctness or confirmed tax liabilities. AI-assisted development supported formula development, scripting, troubleshooting and documentation. The solution was implemented and tested during the portfolio development process.
