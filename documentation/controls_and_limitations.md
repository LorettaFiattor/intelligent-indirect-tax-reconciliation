# Controls, Validation and Limitations

Part of the Intelligent Indirect Tax Reconciliation & Analytics portfolio project.

## 1. Purpose and scope

This functional proof of concept compares synthetic ERP and Tax Engine records to identify invoice-level discrepancies and missing records. It supports operational review and management decision-making; it is not a statutory tax determination or a production control system.

## 2. Implemented controls

| Control | Implementation | Purpose |
|---|---|---|
| Invoice aggregation | Power Query groups transaction lines by Invoice ID and sums tax amounts. | Compare invoices at a consistent grain. |
| Completeness | Full outer join of aggregated ERP and Tax Engine records. | Retain invoices present in either system. |
| Variance | ERP tax less Tax Engine tax, rounded to two decimal places. | Identify differences at invoice level. |
| Classification | Matched, Exception, Missing in ERP, Missing in Tax Engine. | Separate discrepancy and completeness issues. |
| Missing values | Preserve null tax amounts and differences for missing invoices. | Distinguish absent records from zero tax. |
| Reference validation | Compare results with synthetic expected outcomes. | Test reconciliation logic against the test scenario. |
| Operational reporting | PAD generates detail and summary worksheets; VBA formats statuses and adds filters. | Support review and exception identification. |
| Exposure analysis | Power BI reports absolute variance and tax associated with missing invoices. | Avoid masking discrepancies through netting. |
| Traceability | Invoice ID, status and tax impact filters and invoice search. | Support investigation of individual invoices. |

These are implemented analytical and reporting controls, not evidence of an independently audited control environment.

## 3. Validation results

The established synthetic test results are 600 unique invoices: 420 matched, 120 exceptions, 30 missing in ERP and 30 missing in Tax Engine. The match rate is 70%; 180 invoices (30%) require investigation. The prior dataset review reported agreement with the expected invoice-level outcomes in the validation reference. This is test-scenario agreement, not statutory tax accuracy.

Positive variance totals $3,106.44 and negative variance has a magnitude of $3,103.86. Absolute variance is $6,210.30, compared with a net variance of $2.58. Missing ERP and missing Tax Engine tax amounts are $6,585.98 and $8,266.47 respectively. Combined potential exposure is $21,062.75. These amounts are indicators for investigation, not confirmed liabilities, losses or savings.

## 4. Assumptions and limitations

- Synthetic Excel inputs stand in for enterprise systems; no live ERP or tax engine integration is implemented.
- Invoice ID is assumed to be a consistent matching key across systems. Aggregation can conceal offsetting differences within an invoice; line-level reconciliation is outside scope.
- The match rule uses zero difference after rounding to two decimals. No configurable materiality threshold or statutory rounding policy is implemented.
- A match does not establish correct tax rates, jurisdiction, exemptions, taxability or filing treatment.
- PAD reads prepared reconciliation results. Upstream Power Query refreshes are not automated by the current PAD flow. Power BI reads the PAD-generated Excel report (`tax_reconciliation_report.xlsx`). To reflect updated transactions, refresh and save the source aggregation workbooks, refresh and save the central reconciliation workbook, regenerate the Excel report using the configured PAD workflow, and then refresh Power BI.
- The VBA macros assume the expected worksheet names and layout; the detail macro uses the active sheet. The summary match rate is stored on a 0–100 scale.
- Publication source connections use neutral paths under `C:\ProjectFolder`. Local source paths and macro settings require configuration for another environment. Portability has not been independently verified. Source connections were reviewed and updated during publication preparation, and the refreshed Power BI dashboard was visually validated. These checks do not constitute an exhaustive forensic security audit; compressed PBIX model contents have not been fully inspected.
- The variance direction and exposure category visuals use disconnected supporting tables; selections on those visuals do not filter the other visuals as ordinary connected dimensions would.
- Exception ownership, approval, remediation, audit logging, access controls and production scheduling are not implemented as enterprise workflows.
- Enterprise-scale performance and actual labor savings have not been measured. No production deployment or independent audit is claimed.

## 5. Potential future enhancements

- Parameterized source paths, automated refresh sequencing and refresh failure handling.
- Input schema, key uniqueness and null checks with explicit failure reporting.
- Configurable tolerance rules, line-level reconciliation and jurisdiction-level tax validation.
- Exception ownership, aging, approval and remediation tracking.
- Secure enterprise connectors, access management, audit logs and performance testing.

These are proposed enhancements, not current capabilities.

## 6. AI-assisted development

AI-assisted development was used to support formula development, scripting, troubleshooting and technical documentation. The solution was implemented, tested and validated against defined business requirements and expected reconciliation outcomes. This disclosure applies to Power Query, VBA and DAX; it does not imply independent authorship of every formula or advanced proficiency in every technology.

## Related documentation

- [Solution architecture](solution_architecture.md)
- [Reconciliation methodology](reconciliation_methodology.md)
- [Data dictionary](../data/data_dictionary.md)
