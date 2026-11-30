# Data Dictionary

## Intelligent Indirect Tax Reconciliation & Analytics

### Dataset overview

All transaction records are synthetic and intended for a portfolio proof of concept. They do not represent actual customer transactions, statutory tax determinations or confirmed liabilities. The source transaction dates span January 1–September 30, 2026. Monetary amounts are presented in USD for this project.

| Workbook | Worksheet | Grain | Records |
|---|---|---|---:|
| `erp_transactions.xlsx` | ERP Transactions | Invoice line | 1,000 |
| `erp_transactions.xlsx` | ERP_Aggregated | Invoice | 570 |
| `tax_engine_results.xlsx` | Tax Engine Results | Invoice line | 992 |
| `tax_engine_results.xlsx` | TaxEngine_Aggregated | Invoice | 570 |
| `validation_reference.xlsx` | Expected Results | Invoice | 600 |

The ERP source also contains a Total row excluded by Power Query. Record counts exclude headers and that row.

## 1. ERP Transactions

Excel table: `tblERPTransactions`.

| Field | Logical type | Definition |
|---|---|---|
| Invoice ID | Text | Synthetic invoice identifier; reconciliation key after aggregation. |
| Taxable Amount | Decimal | Taxable monetary amount for the transaction line. |
| ERP Tax | Decimal | Tax recorded by the ERP for the line. |
| Transaction Date | Date | Synthetic transaction date. |
| State | Text | Two-letter US state abbreviation. |
| Line Number | Integer | Line identifier within an invoice. |

## 2. Tax Engine Results

Excel table: `tblTaxEngineTransactions`.

| Field | Logical type | Definition |
|---|---|---|
| Invoice ID | Text | Synthetic invoice identifier; reconciliation key after aggregation. |
| Tax Engine Tax | Decimal | Tax recorded by the tax engine for the line. |
| Transaction Date | Date | Synthetic transaction date. |
| State | Text | Two-letter US state abbreviation. |
| Taxable Amount | Decimal | Taxable monetary amount for the transaction line. |
| Line Number | Integer | Line identifier within an invoice. |

## 3. Aggregated worksheets

| Worksheet / table | Field | Logical type | Definition |
|---|---|---|---|
| ERP_Aggregated | Invoice ID | Text | Unique invoice identifier. |
| ERP_Aggregated | ERP Tax | Decimal | Sum of ERP tax across invoice lines. |
| TaxEngine_Aggregated | Invoice ID | Text | Unique invoice identifier. |
| TaxEngine_Aggregated | Tax Engine Tax | Decimal | Sum of tax engine tax across invoice lines. |

Both queries read internal workbook tables. Refresh the source aggregations before refreshing downstream reconciliation when inputs change.

## 4. Validation reference

Worksheet: `Expected Results`. Excel table: `ExpectedResults`. This is the synthetic test oracle, not an operational tax system input.

| Field | Logical type | Definition |
|---|---|---|
| Invoice ID | Text | Unique invoice identifier in the combined population. |
| Test Scenario | Text | Expected scenario: Matched, Overstated ERP Tax, Understated ERP Tax, Missing in ERP or Missing in Tax Engine. |
| State | Text | Reference US state abbreviation. |
| Transaction Date | Date | Reference transaction date. |
| Expected ERP Tax | Nullable decimal | Expected invoice-level ERP tax; blank if absent from ERP. |
| Expected Engine Tax | Nullable decimal | Expected invoice-level engine tax; blank if absent from engine. |
| Expected Difference | Nullable decimal | Expected ERP tax minus engine tax; blank when either invoice is absent. |
| Expected Status | Text | Expected reconciliation classification. |
| Risk Level | Text | Synthetic reference risk label: Low, Medium or High. Assignment thresholds are not specified in the workbook; not a production risk score. |

## 5. Reconciliation business rules

- Aggregate each source by Invoice ID, then perform a full outer join to retain invoices present in either source.
- Difference = ERP Tax − Tax Engine Tax, rounded to two decimal places when both values exist.
- Matched: both invoices exist and rounded difference is zero.
- Exception: both invoices exist and rounded difference is nonzero (the implemented logic also falls through to Exception if both IDs exist but a tax value is null).
- Missing in ERP: invoice exists only in the tax engine.
- Missing in Tax Engine: invoice exists only in ERP.
- Preserve missing amounts as null rather than treating absence as zero tax.
- Positive and negative differences indicate relative system discrepancies, not proven overpayment or underpayment.
- Invoice ID + Line Number is unique within each supplied transaction dataset; Invoice ID alone is not unique at line grain.

## 6. Validation results

Independent recalculation from the supplied transaction lines agrees with all 600 reference invoices for expected tax amounts, differences and statuses.

| Status | Invoices | Share |
|---|---:|---:|
| Matched | 420 | 70% |
| Exception | 120 | 20% |
| Missing in ERP | 30 | 5% |
| Missing in Tax Engine | 30 | 5% |
| Total | 600 | 100% |

The 120 exceptions comprise 60 positive and 60 negative ERP variances. There are 180 invoices requiring investigation. No actual transaction rows contain blank fields or duplicate rows or duplicate invoice-line keys. The reference has 30 blank ERP amounts, 30 blank engine amounts and 60 blank differences, consistent with missing-invoice scenarios.

| Metric | Amount |
|---|---:|
| Positive variance | $3,106.44 |
| Negative variance (absolute magnitude) | $3,103.86 |
| Absolute variance | $6,210.30 |
| Net variance | $2.58 |
| Missing in ERP (engine tax) | $6,585.98 |
| Missing in Tax Engine (ERP tax) | $8,266.47 |
| Combined potential exposure | $21,062.75 |

Combined potential exposure is absolute variance plus the tax amounts associated with missing invoices. It is an investigation indicator, not a confirmed liability, loss or savings estimate. A matched invoice does not establish statutory tax correctness.

### Scope and limitations

Validation was performed on supplied workbook values using independent decimal aggregation. The embedded source aggregation formulas were inspected, not refreshed in Excel. Floating-point representation can introduce negligible sub-cent differences in stored aggregate values. The reconciliation is invoice-level and does not establish line-level tax correctness, jurisdictional tax compliance or production readiness. AI assistance supported technical development and documentation.
