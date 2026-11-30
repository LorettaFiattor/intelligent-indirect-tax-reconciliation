# Reconciliation Methodology

## Purpose and scope

This proof of concept compares synthetic ERP and Tax Engine invoice tax amounts to identify discrepancies and missing records. It is a reconciliation control, not an independent statutory tax calculation or determination of tax liability.

## Data preparation and reconciliation

1. Load the ERP and Tax Engine transaction tables into Power Query and assign appropriate data types.
2. Aggregate each source by Invoice ID, summing its tax amounts across transaction lines. Exclude the ERP Total row from the invoice population.
3. Read the aggregated source worksheets into the central reconciliation workbook (`invoice_reconciliation.xlsx`).
4. Perform a full outer join on Invoice ID to retain invoices appearing in either source. Use the ERP invoice identifier where available, otherwise the Tax Engine identifier.
5. Where both tax amounts exist, calculate Difference = ERP Tax − Engine Tax, rounded to two decimal places using Power Query's default rounding behavior. Preserve null differences where either amount is missing.
6. Classify each invoice using the rules below.

| Status | Rule |
| --- | --- |
| Missing in ERP | ERP invoice identifier is absent |
| Missing in Tax Engine | Tax Engine invoice identifier is absent |
| Matched | Both identifiers exist and rounded difference equals zero |
| Exception | Both identifiers exist and the difference does not equal zero (including an unavailable difference) |

The classification checks missing identifiers before comparing tax amounts. A missing amount is not treated as zero. The comparison assumes invoice identifiers are consistent across sources and that upstream aggregation produces one record per invoice per source.

## Reporting and KPI definitions

Power Automate Desktop reads prepared reconciliation results, counts statuses, calculates match rate and generates an Excel report formatted using VBA. Power BI reads the generated Excel report (`tax_reconciliation_report.xlsx`) to support executive reporting and invoice-level investigation. Upstream query refresh is not automated by the current desktop flow. The Excel report must be regenerated before refreshing Power BI to reflect updated reconciliation results.

| Metric | Definition | Baseline result |
| --- | --- | ---: |
| Total invoices | Distinct consolidated invoice IDs | 600 |
| Matched | Invoices classified Matched | 420 |
| Exceptions | Invoices classified Exception | 120 |
| Missing in ERP | Invoices absent from ERP | 30 |
| Missing in Tax Engine | Invoices absent from Tax Engine | 30 |
| Missing invoices | Both missing categories combined | 60 |
| Match rate | Matched / total invoices | 70% |
| Investigation population | Exceptions plus missing invoices | 180 |
| Investigation rate | Investigation population / total invoices | 30% |

## Financial exposure methodology

All amounts below refer to the baseline synthetic dataset and are expressed in USD.

| Metric | Definition | Baseline result |
| --- | --- | ---: |
| Positive tax variance | Sum of positive invoice differences | $3,106.44 |
| Negative tax variance | Absolute magnitude of negative invoice differences | $3,103.86 |
| Net tax variance | Positive variance minus negative magnitude | $2.58 |
| Absolute tax variance | Sum of absolute differences for invoices with comparable amounts | $6,210.30 |
| Missing in ERP exposure | Tax Engine tax for invoices absent from ERP | $6,585.98 |
| Missing in Tax Engine exposure | ERP tax for invoices absent from Tax Engine | $8,266.47 |
| Combined potential tax exposure | Absolute variance plus both missing-invoice exposure amounts | $21,062.75 |

Positive differences indicate ERP tax exceeds Tax Engine tax; negative differences indicate the reverse. Neither direction alone establishes overpayment or underpayment. The negative variance KPI displays magnitude while the direction chart displays a signed negative amount. Missing-invoice exposure uses the available source tax, not an assumed difference against zero. The combined exposure is a gross investigation indicator, not a confirmed liability, loss, recovery or saving.

## Investigation prioritization

- Rank comparable tax exceptions by absolute invoice variance to identify the largest discrepancies.
- The ten largest exceptions account for $1,858.75 (29.93% of absolute variance), with the largest individual discrepancy of $243.85.
- Missing invoices account for $14,852.45 (approximately 70.51% of combined potential exposure).
- Use status, invoice ID and tax impact filters to investigate individual records in Power BI.

Net variance alone can obscure discrepancies: $2.58 net variance coexists with $6,210.30 absolute variance. Both directions should be investigated rather than presumed to offset for tax purposes.

## Validation and limitations

The project uses a synthetic validation reference to compare expected invoice-level outcomes with reconciliation results. The baseline results were reviewed during development. Agreement with a synthetic reference does not establish statutory tax accuracy. The process does not independently verify tax rates, jurisdiction, taxability, exemptions, or filing obligations. Matching at invoice level can conceal offsetting line-level discrepancies. The baseline uses a two-decimal comparison rather than a configurable materiality threshold. Production use would require additional data-quality controls, refresh orchestration, access controls and testing.

AI-assisted development supported formula and script development, troubleshooting and documentation. The solution was implemented and tested during project development; it is not presented as independently authored advanced DAX or VBA expertise.
