# GL Adjustment

A Spring Boot console application that creates one Excel GL balance PivotTable.

## Run

Place the input CSV files in `input/`. The application reads
`input/GL_Balance.csv` and writes `output/gl_balance_pivot.xlsx`:

```sh
mvn spring-boot:run
```

The visible `GL Balance Pivot` sheet has `PN_NUMBER` as rows, `ASSET_TYPE` as
columns, and sums of `DEBIT_AMOUNT`, `CREDIT_AMOUNT`, and `OSBAL` as values.
The source records are kept in a hidden `GL Data` sheet so the Excel PivotTable
can be refreshed. Blank categories are grouped under `(blank)`, and trailing
SQL Server row-count/completion-time lines are ignored.

Override the input and output paths with Spring command-line properties:

```sh
mvn spring-boot:run -Dspring-boot.run.arguments="--gl.input=input/GL_Balance.csv --pivot.output-dir=output"
```

Run tests with `mvn test`.
