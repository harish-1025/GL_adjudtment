# GL Adjustment

A Spring Boot console application that creates Excel pivot tables for GL balance
and Entries Interest data, then prepares the reconciliation working sheet.

## Run

Place the input CSV files in `input/`. The application reads
`input/GL_Balance.csv` and `input/Entries_Interest.csv`, then writes
`output/gl_balance_pivot.xlsx`, `output/entries_interest_pivot.xlsx`, and
`output/WS_06Nov.xlsx`:

```sh
mvn spring-boot:run
```

The visible `GL Balance Pivot` sheet has `PN_NUMBER` as rows, `ASSET_TYPE` as
columns, and sums of `DEBIT_AMOUNT`, `CREDIT_AMOUNT`, and `OSBAL` as values.
The source records are kept in a hidden `GL Data` sheet so the Excel PivotTable
can be refreshed. Blank categories are grouped under `(blank)`, and trailing
SQL Server row-count/completion-time lines are ignored.

The `Entries Interest Pivot` sheet has `ALT_ACCT_ID` as rows,
`BALANCE_TYPE` as columns, and sums of `Debit`, `credit`, and `TOTAL` as
values. Negative totals populate `Debit`; positive totals populate `credit`;
zero totals populate neither.

The working sheet copies `workingsheet/WS_06Nov (template).xlsx`, loads the
generated pivot source data into `SOR` and `Entries`, and creates the `WS`
rows for the union of policy numbers. The workbook contains VLOOKUP formulas,
close-balance formulas, FDR debit/credit formulas, and difference formulas for
all six balance types.

Override the input and output paths with Spring command-line properties:

```sh
mvn spring-boot:run -Dspring-boot.run.arguments="--gl.input=input/GL_Balance.csv --entries-interest.input=input/Entries_Interest.csv --pivot.output-dir=output --working-sheet.template=workingsheet/WS_06Nov (template).xlsx"
```

Run tests with `mvn test`.
