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
public class GlBalancePivotService {

    private static final Logger LOGGER = LoggerFactory.getLogger(GlBalancePivotService.class);
    private static final String BLANK_CATEGORY = "(blank)";

    public void createExcelPivot(Path inputFile, Path outputDirectory) throws IOException {
        List<GlBalanceRow> rows = new ArrayList<>();
        boolean footerSeen = false;

        try (BufferedReader reader = Files.newBufferedReader(inputFile, StandardCharsets.UTF_8);
             CSVParser parser = CSVFormat.DEFAULT.builder()
                     .setHeader()
                     .setSkipHeaderRecord(true)
                     .setIgnoreEmptyLines(true)
                     .get()
                     .parse(reader)) {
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
                            "Invalid GL CSV record " + record.getRecordNumber() + ": expected "
                                    + parser.getHeaderMap().size() + " fields but found " + record.size());
                }

                String policyNumber = category(record.get("PN_NUMBER"));
                String assetType = category(record.get("ASSET_TYPE"));
                BigDecimal debit = parseAmount(record.get("DEBIT_AMOUNT"), "DEBIT_AMOUNT", record.getRecordNumber());
                BigDecimal credit = parseAmount(record.get("CREDIT_AMOUNT"), "CREDIT_AMOUNT", record.getRecordNumber());
                BigDecimal osbal = parseAmount(record.get("OSBAL"), "OSBAL", record.getRecordNumber());
                rows.add(new GlBalanceRow(policyNumber, assetType, debit, credit, osbal));
            }
        }

        Files.createDirectories(outputDirectory);
        Path outputFile = outputDirectory.resolve("gl_balance_pivot.xlsx");
        writePivotWorkbook(outputFile, rows);
        LOGGER.info("Created GL balance Excel pivot: {}", outputFile.toAbsolutePath());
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
            throw new IllegalArgumentException("GL input is missing a header row");
        }
        for (String required : List.of("PN_NUMBER", "ASSET_TYPE", "DEBIT_AMOUNT", "CREDIT_AMOUNT", "OSBAL")) {
            if (!parser.getHeaderMap().containsKey(required)) {
                throw new IllegalArgumentException("GL input is missing required column: " + required);
            }
        }
    }

    private static String category(String value) {
        return value == null || value.isBlank() ? BLANK_CATEGORY : value.trim();
    }

    private static BigDecimal parseAmount(String value, String column, long recordNumber) {
        if (value == null || value.isBlank()) {
            return BigDecimal.ZERO;
        }
        try {
            return new BigDecimal(value.trim());
        } catch (NumberFormatException exception) {
            throw new IllegalArgumentException(
                    "Invalid " + column + " amount at CSV record " + recordNumber + ": " + value,
                    exception);
        }
    }

    private static void writePivotWorkbook(Path outputFile, List<GlBalanceRow> rows) throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet pivotSheet = workbook.createSheet("GL Balance Pivot");
            Sheet sourceSheet = workbook.createSheet("GL Data");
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
            pivotTable.addColumnLabel(DataConsolidateFunction.SUM, 2, "Sum of DEBIT_AMOUNT", "#,##0.00");
            pivotTable.addColumnLabel(DataConsolidateFunction.SUM, 3, "Sum of CREDIT_AMOUNT", "#,##0.00");
            pivotTable.addColumnLabel(DataConsolidateFunction.SUM, 4, "Sum of OSBAL", "#,##0.00");
            pivotTable.getPivotCacheDefinition().getCTPivotCacheDefinition().setRefreshOnLoad(true);
            workbook.setSheetHidden(workbook.getSheetIndex(sourceSheet), true);

            try (var output = Files.newOutputStream(outputFile)) {
                workbook.write(output);
            }
        }
    }

    private static void writeSourceData(Sheet sheet, List<GlBalanceRow> rows) {
        Row header = sheet.createRow(0);
        header.createCell(0).setCellValue("PN_NUMBER");
        header.createCell(1).setCellValue("ASSET_TYPE");
        header.createCell(2).setCellValue("DEBIT_AMOUNT");
        header.createCell(3).setCellValue("CREDIT_AMOUNT");
        header.createCell(4).setCellValue("OSBAL");

        for (int index = 0; index < rows.size(); index++) {
            GlBalanceRow source = rows.get(index);
            Row row = sheet.createRow(index + 1);
            row.createCell(0).setCellValue(source.policyNumber());
            row.createCell(1).setCellValue(source.assetType());
            row.createCell(2).setCellValue(source.debit().doubleValue());
            row.createCell(3).setCellValue(source.credit().doubleValue());
            row.createCell(4).setCellValue(source.osbal().doubleValue());
        }
    }

    private record GlBalanceRow(String policyNumber, String assetType, BigDecimal debit, BigDecimal credit, BigDecimal osbal) {
    }
}
