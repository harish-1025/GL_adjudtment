package com.harish.gladjustment;

import java.io.BufferedReader;
import java.io.IOException;
import java.math.BigDecimal;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

import org.apache.commons.csv.CSVFormat;
import org.apache.commons.csv.CSVParser;
import org.apache.commons.csv.CSVRecord;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.DataConsolidateFunction;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFPivotTable;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.stereotype.Service;

@Service
public class EntriesInterestPivotService {

    private static final Logger LOGGER = LoggerFactory.getLogger(EntriesInterestPivotService.class);
    private static final String BLANK_CATEGORY = "(blank)";

    public void createExcelPivot(Path inputFile, Path outputDirectory) throws IOException {
        List<EntriesInterestRow> rows = new ArrayList<>();
        boolean footerSeen = false;

        try (BufferedReader reader = Files.newBufferedReader(inputFile, StandardCharsets.UTF_8);
             CSVParser parser = CSVFormat.DEFAULT.builder()
                     .setHeader()
                     .setSkipHeaderRecord(true)
                     .setIgnoreEmptyLines(true)
                     .get()
                     .parse(stripUtf8Bom(reader))) {
            validateHeaders(parser);
            for (CSVRecord record : parser) {
                if (isExportFooter(record)) {
                    footerSeen = true;
                    continue;
                }
                if (footerSeen) {
                    throw new IllegalArgumentException(
                            "Unexpected CSV record after export footer at record " + record.getRecordNumber());
                }
                if (record.size() != parser.getHeaderMap().size()) {
                    throw new IllegalArgumentException(
                            "Invalid Entries Interest CSV record " + record.getRecordNumber() + ": expected "
                                    + parser.getHeaderMap().size() + " fields but found " + record.size());
                }

                String altAccountId = category(record.get("ALT_ACCT_ID"));
                String balanceType = category(record.get("BALANCE_TYPE"));
                BigDecimal total = parseAmount(record.get("TOTAL"), record.getRecordNumber());
                BigDecimal debit = total.signum() < 0 ? total : BigDecimal.ZERO;
                BigDecimal credit = total.signum() > 0 ? total : BigDecimal.ZERO;
                rows.add(new EntriesInterestRow(altAccountId, balanceType, debit, credit, total));
            }
        }

        Files.createDirectories(outputDirectory);
        Path outputFile = outputDirectory.resolve("entries_interest_pivot.xlsx");
        writePivotWorkbook(outputFile, rows);
        LOGGER.info("Created Entries Interest Excel pivot: {}", outputFile.toAbsolutePath());
    }

    private static BufferedReader stripUtf8Bom(BufferedReader reader) throws IOException {
        reader.mark(1);
        if (reader.read() != '\ufeff') {
            reader.reset();
        }
        return reader;
    }

    private static boolean isExportFooter(CSVRecord record) {
        if (record.size() != 1) {
            return false;
        }
        String value = record.get(0).trim();
        return value.matches("\\(\\d+ rows? affected\\)") || value.startsWith("Completion time:");
    }

    private static void validateHeaders(CSVParser parser) {
        if (parser.getHeaderMap() == null || parser.getHeaderMap().isEmpty()) {
            throw new IllegalArgumentException("Entries Interest input is missing a header row");
        }
        for (String required : List.of("ALT_ACCT_ID", "BALANCE_TYPE", "TOTAL")) {
            if (!parser.getHeaderMap().containsKey(required)) {
                throw new IllegalArgumentException("Entries Interest input is missing required column: " + required);
            }
        }
    }

    private static String category(String value) {
        return value == null || value.isBlank() ? BLANK_CATEGORY : value.trim();
    }

    private static BigDecimal parseAmount(String value, long recordNumber) {
        if (value == null || value.isBlank()) {
            return BigDecimal.ZERO;
        }
        try {
            return new BigDecimal(value.trim());
        } catch (NumberFormatException exception) {
            throw new IllegalArgumentException(
                    "Invalid TOTAL amount at CSV record " + recordNumber + ": " + value,
                    exception);
        }
    }

    private static void writePivotWorkbook(Path outputFile, List<EntriesInterestRow> rows) throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet pivotSheet = workbook.createSheet("Entries Interest Pivot");
            Sheet sourceSheet = workbook.createSheet("Entries Interest Data");
            writeSourceData(sourceSheet, rows);

            AreaReference sourceArea = new AreaReference(
                    new CellReference(0, 0),
                    new CellReference(rows.size(), 4),
                    SpreadsheetVersion.EXCEL2007);
            XSSFPivotTable pivotTable = ((XSSFSheet) pivotSheet).createPivotTable(
                    sourceArea,
                    new CellReference("A1"),
                    sourceSheet);
            pivotTable.addRowLabel(0);
            pivotTable.addColLabel(1);
            pivotTable.addColumnLabel(DataConsolidateFunction.SUM, 2, "Sum of Debit", "#,##0.00");
            pivotTable.addColumnLabel(DataConsolidateFunction.SUM, 3, "Sum of credit", "#,##0.00");
            pivotTable.addColumnLabel(DataConsolidateFunction.SUM, 4, "Sum of TOTAL", "#,##0.00");
            pivotTable.getPivotCacheDefinition().getCTPivotCacheDefinition().setRefreshOnLoad(true);
            workbook.setSheetHidden(workbook.getSheetIndex(sourceSheet), true);

            try (var output = Files.newOutputStream(outputFile)) {
                workbook.write(output);
            }
        }
    }

    private static void writeSourceData(Sheet sheet, List<EntriesInterestRow> rows) {
        Row header = sheet.createRow(0);
        header.createCell(0).setCellValue("ALT_ACCT_ID");
        header.createCell(1).setCellValue("BALANCE_TYPE");
        header.createCell(2).setCellValue("Debit");
        header.createCell(3).setCellValue("credit");
        header.createCell(4).setCellValue("TOTAL");

        for (int index = 0; index < rows.size(); index++) {
            EntriesInterestRow source = rows.get(index);
            Row row = sheet.createRow(index + 1);
            row.createCell(0).setCellValue(source.altAccountId());
            row.createCell(1).setCellValue(source.balanceType());
            row.createCell(2).setCellValue(source.debit().doubleValue());
            row.createCell(3).setCellValue(source.credit().doubleValue());
            row.createCell(4).setCellValue(source.total().doubleValue());
        }
    }

    private record EntriesInterestRow(
            String altAccountId,
            String balanceType,
            BigDecimal debit,
            BigDecimal credit,
            BigDecimal total) {
    }
}
