# Intelligent Indirect Tax Reconciliation & Analytics

A tax technology and finance transformation proof of concept integrating Power Query, Power Automate Desktop (PAD), Excel, VBA and Power BI to reconcile invoice-level tax amounts, identify exceptions and support risk-based investigation.

## Key findings

| Metric | Result |
|---|---:|
| Unique invoices reconciled | 600 |
| Matched invoices | 420 (70%) |
| Tax discrepancies | 120 (20%) |
| Missing in ERP | 30 (5%) |
| Missing in Tax Engine | 30 (5%) |
| Invoices requiring investigation | 180 (30%) |
| Absolute tax variance | $6,210.30 |
| Combined potential tax exposure | $21,062.75 |

- **Net variance masks risk:** a net difference of just $2.58 conceals $6,210.30 in absolute discrepancies.
- **Completeness matters:** missing invoices account for $14,852.45, approximately 70.5% of combined potential exposure.
- **Prioritize investigation:** the ten largest tax discrepancies account for $1,858.75, or 29.93% of absolute variance.
- **Validation:** all 600 invoice-level outcomes agreed with the synthetic expected-results reference.

All amounts are USD. Results are based on synthetic data; potential exposure is not a confirmed liability, loss or saving. A matched invoice does not establish statutory tax accuracy.

## Dashboard preview

### Executive Overview

![Executive Overview](screenshots/01_executive_overview.png)

Monitor reconciliation performance, match rate, exceptions and potential exposure.

### Exception Analysis

![Exception Analysis](screenshots/02_exception_analysis.png)

Analyze positive and negative discrepancies, missing-invoice exposure and the ten largest exceptions.

### Controls & Details

![Controls and Details](screenshots/03_controls_and_details.png)

Investigate individual invoices using status, invoice ID and tax impact filters.

## Business problem and objectives

Differences between ERP and tax engine records can obscure transaction completeness issues and tax discrepancies. Multi-line invoices and offsetting variances make simple row-level comparisons or net totals insufficient.

The solution demonstrates invoice-level reconciliation, identification of missing records in both directions, consistent exception classification, automated operational reporting and management analytics from a common dataset.

## Solution architecture

```mermaid
flowchart TD
    E[ERP transactions] --> EA[Power Query aggregation]
    T[Tax Engine results] --> TA[Power Query aggregation]
    EA --> R[Central Power Query reconciliation workbook]
    TA --> R
    R --> P[PAD: read results and calculate metrics]
    P --> V[Excel and VBA operational report]
    V --> B[Power BI analytics]
    REF[Expected results] -. Validation .-> R
```

Power BI connects to the PAD-generated Excel reconciliation report (`excel/tax_reconciliation_report.xlsx`), which contains the prepared invoice-level results and summary metrics. See [solution architecture](documentation/solution_architecture.md) for component responsibilities and refresh dependencies.

## Technical implementation

| Technology | Application |
|---|---|
| Excel | Synthetic source data, invoice aggregates and operational reports |
| Power Query (M) | Data typing, invoice aggregation, full outer join, rounded variance and status classification |
| Power Automate Desktop | Read prepared results, calculate summary metrics and generate reports |
| VBA | Format detail and summary worksheets, apply filters and highlight exceptions |
| Power BI / DAX | Consume the generated Excel report for KPI calculations, exposure analysis and interactive invoice investigation |

The initial nested-loop PAD reconciliation encountered a performance bottleneck during testing. Reconciliation logic was moved to Power Query, with PAD retained for reporting orchestration. Subsequent workflow runs completed successfully; no quantified production time savings are claimed.

## Reconciliation logic and controls

Source tax amounts are aggregated by invoice ID before a full outer join. Difference equals ERP tax minus Tax Engine tax, rounded to two decimals when both amounts exist. Missing amounts remain null rather than being assumed to be zero.

| Status | Rule |
|---|---|
| Matched | Both invoice IDs present and rounded difference equals zero |
| Exception | Both IDs present and difference is nonzero or unavailable |
| Missing in ERP | Invoice ID absent from ERP |
| Missing in Tax Engine | Invoice ID absent from Tax Engine |

The gross potential exposure combines absolute tax variance ($6,210.30), tax associated with missing ERP invoices ($6,585.98) and tax associated with missing Tax Engine invoices ($8,266.47). The negative variance KPI displays magnitude; the directional chart displays the signed amount.

Controls include invoice-level aggregation, completeness checks, expected-results validation, status highlighting and invoice-level traceability. See [reconciliation methodology](documentation/reconciliation_methodology.md) and [controls and limitations](documentation/controls_and_limitations.md).

## Data and repository guide

The synthetic inputs contain 1,000 ERP transaction lines and 992 Tax Engine transaction lines, with 570 unique invoices in each source and 600 across both. The validation reference contains 600 expected invoice-level outcomes.

| Folder | Contents |
|---|---|
| [data/](data/) | Synthetic inputs, expected results and [data dictionary](data/data_dictionary.md) |
| [automation/](automation/) | PAD workflow documentation, controls and screenshots |
| [power-query/](power-query/) | Reconciliation workbook and preserved M query files |
| [excel/](excel/) | Generated report and VBA formatting module |
| [power-bi/](power-bi/) | Power BI Desktop report with embedded DAX measures |
| [screenshots/](screenshots/) | Three dashboard previews |
| [documentation/](documentation/) | Architecture, methodology, controls and limitations |

## How to explore

1. Review the dashboard previews above for the business findings.
2. Explore the data dictionary and methodology to understand the inputs and calculations.
3. Download the PBIX from `power-bi/` and open in Power BI Desktop to explore the saved report.
4. Review the Power Query, PAD and VBA components for implementation details.

The saved PBIX can be explored without refreshing the source data. To refresh or reproduce the workflow locally, configure the source paths for your environment. The publication copies use these neutral Windows paths:

| Connection | Configured path |
|---|---|
| ERP source | `C:\ProjectFolder\data\erp_transactions.xlsx` |
| Tax Engine source | `C:\ProjectFolder\data\tax_engine_results.xlsx` |
| Power BI source | `C:\ProjectFolder\excel\tax_reconciliation_report.xlsx` |

To refresh Power BI using the supplied report, copy the report to the configured path or change the Power BI data source to its local location. For a full reconciliation rerun:

1. Refresh and save the ERP and Tax Engine aggregation workbooks.
2. Refresh and save the central reconciliation workbook (`power-query/invoice_reconciliation.xlsx`).
3. Run the locally configured PAD workflow to regenerate the formatted Excel report, ensuring the output is available at the Power BI source path.
4. Refresh Power BI from the updated report.

PAD does not currently automate upstream Power Query refreshes or the downstream Power BI refresh. The PAD workflow requires local configuration, and the VBA module requires the expected workbook and worksheet structure. Local execution requires compatible Excel, PAD and Power BI Desktop installations; portability has not been independently verified.

## Business applications and limitations

Potential applications include periodic indirect tax reconciliation, transaction completeness monitoring, exception triage, management reporting and supporting audit investigation. The project is a functional proof of concept, not a live enterprise integration or production deployment. Exception remediation remains manual; statutory tax accuracy, enterprise-scale performance and actual financial savings have not been established.

Future enhancements could include configurable tolerances, automated refresh sequencing, exception ownership, audit logging and direct enterprise system integration.

## Development approach

AI-assisted development was used to support formula development, scripting, troubleshooting and technical documentation. The solution was implemented, tested and validated against defined business requirements and expected reconciliation outcomes.

## Author

**Loretta Fiattor** — Tax Technology & Transformation | Finance Transformation | Data Analytics & Automation | Notre Dame MBA ’26

[LinkedIn](https://www.linkedin.com/in/loretta-fiattor/) · [GitHub](https://github.com/LorettaFiattor)
