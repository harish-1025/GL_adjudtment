package com.harish.gladjustment;

import java.io.IOException;
import java.lang.reflect.Field;
import java.math.BigDecimal;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.SortedMap;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.stereotype.Service;

@Service
public class WorkingSheetService {

    private static final Logger LOGGER = LoggerFactory.getLogger(WorkingSheetService.class);
    private static final List<String> BALANCE_TYPES = List.of(
            "ACCPRINCIPALINT",
            "ACCPRINCIPALINTSP",
            "DUEPRINCIPALINT",
            "DUEPRINCIPALINTSP",
            "PDLPRINCIPALINT",
            "PDLPRINCIPALINTSP");
    private static final int FIRST_DATA_ROW = 4;
    private static final int WORKING_SHEET_LAST_COLUMN = 62;

    public void createWorkingSheet(
            Path glBalancePivotFile,
            Path entriesInterestPivotFile,
            Path templateFile,
            Path outputDirectory) throws IOException {
        Map<String, Map<String, Amounts>> glBalances = readGlBalances(glBalancePivotFile);
        Map<String, Map<String, Amounts>> entriesInterest = readEntriesInterest(entriesInterestPivotFile);
        List<String> policyNumbers = orderedKeys(glBalances, entriesInterest);

        Files.createDirectories(outputDirectory);
        Path outputFile = outputDirectory.resolve("WS_06Nov.xlsx");

        try (XSSFWorkbook workbook = (XSSFWorkbook) WorkbookFactory.create(templateFile.toFile())) {
            validateSheets(workbook);
            populateSor(workbook.getSheet("SOR"), glBalances, policyNumbers);
            populateEntries(workbook.getSheet("Entries"), entriesInterest, policyNumbers);
            populateWorkingSheet(workbook.getSheet("WS"), policyNumbers);
            workbook.setForceFormulaRecalculation(true);

            try (var output = Files.newOutputStream(outputFile)) {
                workbook.write(output);
            }
        }

        LOGGER.info("Created working sheet: {}", outputFile.toAbsolutePath());
    }

    private static void validateSheets(XSSFWorkbook workbook) {
        for (String sheetName : List.of("SOR", "Entries", "WS", "WS_FEEDER")) {
            if (workbook.getSheet(sheetName) == null) {
                throw new IllegalArgumentException("Working-sheet template is missing required sheet: " + sheetName);
            }
        }
    }

    private static Map<String, Map<String, Amounts>> readGlBalances(Path pivotFile) throws IOException {
        double previousInflateRatio = ZipSecureFile.getMinInflateRatio();
        try {
            ZipSecureFile.setMinInflateRatio(0.001);
            try (XSSFWorkbook workbook = (XSSFWorkbook) WorkbookFactory.create(pivotFile.toFile())) {
                Sheet source = workbook.getSheet("GL Data");
                if (source == null) {
                    throw new IllegalArgumentException("GL pivot workbook is missing sheet: GL Data");
                }
                validateHeaders(source, List.of("PN_NUMBER", "ASSET_TYPE", "DEBIT_AMOUNT", "CREDIT_AMOUNT", "OSBAL"));

                Map<String, Map<String, Amounts>> result = new LinkedHashMap<>();
                for (int rowIndex = 1; rowIndex <= source.getLastRowNum(); rowIndex++) {
                    Row row = source.getRow(rowIndex);
                    if (row == null) {
                        continue;
                    }
                    String policyNumber = text(row.getCell(0), "PN_NUMBER", rowIndex + 1);
                    String balanceType = text(row.getCell(1), "ASSET_TYPE", rowIndex + 1);
                    BigDecimal debit = number(row.getCell(2), "DEBIT_AMOUNT", rowIndex + 1);
                    BigDecimal credit = number(row.getCell(3), "CREDIT_AMOUNT", rowIndex + 1);
                    BigDecimal osbal = number(row.getCell(4), "OSBAL", rowIndex + 1);
                    merge(result, policyNumber, balanceType, debit, credit, osbal);
                }
                return result;
            }
        } finally {
            ZipSecureFile.setMinInflateRatio(previousInflateRatio);
        }
    }

    private static Map<String, Map<String, Amounts>> readEntriesInterest(Path pivotFile) throws IOException {
        double previousInflateRatio = ZipSecureFile.getMinInflateRatio();
        try {
            ZipSecureFile.setMinInflateRatio(0.001);
            try (XSSFWorkbook workbook = (XSSFWorkbook) WorkbookFactory.create(pivotFile.toFile())) {
                Sheet source = workbook.getSheet("Entries Interest Data");
                if (source == null) {
                    throw new IllegalArgumentException(
                            "Entries Interest pivot workbook is missing sheet: Entries Interest Data");
                }
                validateHeaders(source, List.of("ALT_ACCT_ID", "BALANCE_TYPE", "Debit", "credit", "TOTAL"));

                Map<String, Map<String, Amounts>> result = new LinkedHashMap<>();
                for (int rowIndex = 1; rowIndex <= source.getLastRowNum(); rowIndex++) {
                    Row row = source.getRow(rowIndex);
                    if (row == null) {
                        continue;
                    }
                    String policyNumber = text(row.getCell(0), "ALT_ACCT_ID", rowIndex + 1);
                    String balanceType = text(row.getCell(1), "BALANCE_TYPE", rowIndex + 1);
                    BigDecimal debit = number(row.getCell(2), "Debit", rowIndex + 1);
                    BigDecimal credit = number(row.getCell(3), "credit", rowIndex + 1);
                    BigDecimal total = number(row.getCell(4), "TOTAL", rowIndex + 1);
                    merge(result, policyNumber, balanceType, debit, credit, total);
                }
                return result;
            }
        } finally {
            ZipSecureFile.setMinInflateRatio(previousInflateRatio);
        }
    }

    private static void validateHeaders(Sheet sheet, List<String> requiredHeaders) {
        Row header = sheet.getRow(0);
        if (header == null) {
            throw new IllegalArgumentException(sheet.getSheetName() + " source sheet is missing a header row");
        }
        for (int index = 0; index < requiredHeaders.size(); index++) {
            String actual = text(header.getCell(index), "header", 1);
            if (!requiredHeaders.get(index).equals(actual)) {
                throw new IllegalArgumentException(
                        "Unexpected " + sheet.getSheetName() + " column " + (index + 1)
                                + ": expected " + requiredHeaders.get(index) + " but found " + actual);
            }
        }
    }

    private static void merge(
            Map<String, Map<String, Amounts>> data,
            String policyNumber,
            String balanceType,
            BigDecimal first,
            BigDecimal second,
            BigDecimal third) {
        Map<String, Amounts> policyData = data.computeIfAbsent(policyNumber, ignored -> new LinkedHashMap<>());
        Amounts existing = policyData.getOrDefault(balanceType, Amounts.ZERO);
        policyData.put(balanceType, new Amounts(
                existing.first().add(first),
                existing.second().add(second),
                existing.third().add(third)));
    }

    private static List<String> orderedKeys(
            Map<String, Map<String, Amounts>> glBalances,
            Map<String, Map<String, Amounts>> entriesInterest) {
        Set<String> keys = new LinkedHashSet<>();
        keys.addAll(glBalances.keySet());
        keys.addAll(entriesInterest.keySet());
        return new ArrayList<>(keys);
    }

    private static void populateSor(
            Sheet sheet,
            Map<String, Map<String, Amounts>> data,
            List<String> policyNumbers) {
        List<RowSnapshot> headers = snapshotRows(sheet, 3, 22);
            RowStyleSnapshot styles = snapshotRowStyle(sheet.getRow(FIRST_DATA_ROW - 1), 22);
        resetSheetData(sheet, headers);
        writePivotHeaders(sheet, "Sum of DEBIT_AMOUNT", "Sum of CREDIT_AMOUNT", "Sum of OSBAL");
        for (int index = 0; index < policyNumbers.size(); index++) {
            String policyNumber = policyNumbers.get(index);
            Row row = sheet.createRow(FIRST_DATA_ROW - 1 + index);
            applyRowStyle(row, styles);
            row.createCell(0).setCellValue(policyNumber);

            Map<String, Amounts> policyData = data.getOrDefault(policyNumber, Map.of());
            writePivotValues(row, policyData, 1);
        }
        setDimension(sheet, "A1:V" + (policyNumbers.size() + FIRST_DATA_ROW - 1));
    }

    private static void populateEntries(
            Sheet sheet,
            Map<String, Map<String, Amounts>> data,
            List<String> policyNumbers) {
        List<RowSnapshot> headers = snapshotRows(sheet, 3, 22);
            RowStyleSnapshot styles = snapshotRowStyle(sheet.getRow(FIRST_DATA_ROW - 1), 22);
        resetSheetData(sheet, headers);
        writePivotHeaders(sheet, "Sum of Debit", "Sum of credit", "Sum of TOTAL");
        for (int index = 0; index < policyNumbers.size(); index++) {
            String policyNumber = policyNumbers.get(index);
            Row row = sheet.createRow(FIRST_DATA_ROW - 1 + index);
            applyRowStyle(row, styles);
            row.createCell(0).setCellValue(policyNumber);

            Map<String, Amounts> policyData = data.getOrDefault(policyNumber, Map.of());
            writePivotValues(row, policyData, 1);
        }
        setDimension(sheet, "A1:V" + (policyNumbers.size() + FIRST_DATA_ROW - 1));
    }

    private static void writePivotHeaders(
            Sheet sheet,
            String firstValueHeader,
            String secondValueHeader,
            String thirdValueHeader) {
        Row productRow = sheet.getRow(1);
        Row valueRow = sheet.getRow(2);
        for (int index = 0; index < BALANCE_TYPES.size(); index++) {
            int column = 1 + index * 3;
            cell(productRow, column).setCellValue(BALANCE_TYPES.get(index));
            cell(valueRow, column).setCellValue(firstValueHeader);
            cell(valueRow, column + 1).setCellValue(secondValueHeader);
            cell(valueRow, column + 2).setCellValue(thirdValueHeader);
        }
        cell(valueRow, 19).setCellValue("Total " + firstValueHeader);
        cell(valueRow, 20).setCellValue("Total " + secondValueHeader);
        cell(valueRow, 21).setCellValue("Total " + thirdValueHeader);
    }

    private static void writePivotValues(Row row, Map<String, Amounts> policyData, int firstColumn) {
        BigDecimal totalFirst = BigDecimal.ZERO;
        BigDecimal totalSecond = BigDecimal.ZERO;
        BigDecimal totalThird = BigDecimal.ZERO;

        for (int index = 0; index < BALANCE_TYPES.size(); index++) {
            Amounts amounts = policyData.getOrDefault(BALANCE_TYPES.get(index), Amounts.ZERO);
            int column = firstColumn + index * 3;
            row.createCell(column).setCellValue(amounts.first().doubleValue());
            row.createCell(column + 1).setCellValue(amounts.second().doubleValue());
            row.createCell(column + 2).setCellValue(amounts.third().doubleValue());
            totalFirst = totalFirst.add(amounts.first());
            totalSecond = totalSecond.add(amounts.second());
            totalThird = totalThird.add(amounts.third());
        }

        row.createCell(19).setCellValue(totalFirst.doubleValue());
        row.createCell(20).setCellValue(totalSecond.doubleValue());
        row.createCell(21).setCellValue(totalThird.doubleValue());
    }

    private static void populateWorkingSheet(
            Sheet sheet,
            List<String> policyNumbers) {
        List<RowSnapshot> headers = snapshotRows(sheet, 3, WORKING_SHEET_LAST_COLUMN);
            RowStyleSnapshot styles = snapshotRowStyle(
                    sheet.getRow(FIRST_DATA_ROW - 1), WORKING_SHEET_LAST_COLUMN);
        resetSheetData(sheet, headers);
        for (int index = 0; index < policyNumbers.size(); index++) {
            int rowIndex = FIRST_DATA_ROW - 1 + index;
            Row row = sheet.createRow(rowIndex);
            applyRowStyle(row, styles);
            row.createCell(0).setCellValue(policyNumbers.get(index));

            for (int block = 0; block < BALANCE_TYPES.size(); block++) {
                int sorStart = 1 + block * 10;
                int entriesStart = sorStart + 4;
                int firstSorColumn = 1 + block * 3;
                int firstEntriesColumn = 1 + block * 3;

                setFormula(row, sorStart, lookupFormula("SOR", rowIndex + 1, firstSorColumn + 1));
                setFormula(row, sorStart + 1, lookupFormula("SOR", rowIndex + 1, firstSorColumn + 2));
                setFormula(row, sorStart + 2, lookupFormula("SOR", rowIndex + 1, firstSorColumn + 3));
                setNumeric(row, sorStart + 3, BigDecimal.ZERO);
                setFormula(row, entriesStart, lookupFormula("Entries", rowIndex + 1, firstEntriesColumn + 1));
                setFormula(row, entriesStart + 1, lookupFormula("Entries", rowIndex + 1, firstEntriesColumn + 2));
                setFormula(row, entriesStart + 2, closeBalanceFormula(rowIndex + 1, sorStart));
                setFormula(row, sorStart + 7, fdrDebitFormula(rowIndex + 1, sorStart));
                setFormula(row, sorStart + 8, fdrCreditFormula(rowIndex + 1, sorStart));
                setFormula(row, sorStart + 9, diffFormula(rowIndex + 1, sorStart));
            }
        }
        setDimension(sheet, "A1:BJ" + (policyNumbers.size() + FIRST_DATA_ROW - 1));
    }

    private static String lookupFormula(String sheetName, int rowNumber, int sourceColumn) {
        String sourceRange = "SOR".equals(sheetName) ? "$A:$S" : "$A:$V";
        return "IFERROR(VLOOKUP($A" + rowNumber + "," + sheetName + "!"+ sourceRange
                + "," + sourceColumn + ",FALSE),0)";
    }

    private static String closeBalanceFormula(int rowNumber, int blockStart) {
        String openBalance = cellReference(blockStart + 3, rowNumber);
        String debit = cellReference(blockStart + 4, rowNumber);
        String credit = cellReference(blockStart + 5, rowNumber);
        return openBalance + "+" + debit + "+" + credit;
    }

    private static String fdrDebitFormula(int rowNumber, int blockStart) {
        return cellReference(blockStart, rowNumber) + "-" + cellReference(blockStart + 4, rowNumber);
    }

    private static String fdrCreditFormula(int rowNumber, int blockStart) {
        return cellReference(blockStart + 5, rowNumber) + "-" + cellReference(blockStart + 1, rowNumber);
    }

    private static String diffFormula(int rowNumber, int blockStart) {
        return cellReference(blockStart + 2, rowNumber) + "-" + cellReference(blockStart + 6, rowNumber);
    }

    private static String cellReference(int columnIndex, int rowNumber) {
        return org.apache.poi.ss.util.CellReference.convertNumToColString(columnIndex) + rowNumber;
    }

    private static void setFormula(Row row, int columnIndex, String formula) {
        row.createCell(columnIndex).setCellFormula(formula);
    }

    private static void setNumeric(Row row, int columnIndex, BigDecimal value) {
        row.createCell(columnIndex).setCellValue(value.doubleValue());
    }

    private static Cell cell(Row row, int columnIndex) {
        Cell cell = row.getCell(columnIndex);
        return cell == null ? row.createCell(columnIndex) : cell;
    }

    private static void resetSheetData(Sheet sheet, List<RowSnapshot> headers) {
        if (!(sheet instanceof org.apache.poi.xssf.usermodel.XSSFSheet xssfSheet)) {
            throw new IllegalArgumentException("Working-sheet template must use XLSX format");
        }
        xssfSheet.getCTWorksheet().getSheetData().getRowList().clear();
        clearRowCache(xssfSheet);
        for (int index = 0; index < headers.size(); index++) {
            restoreRow(xssfSheet.createRow(index), headers.get(index));
        }
    }

    private static void clearRowCache(org.apache.poi.xssf.usermodel.XSSFSheet sheet) {
        try {
            Field rowsField = org.apache.poi.xssf.usermodel.XSSFSheet.class.getDeclaredField("_rows");
            rowsField.setAccessible(true);
            @SuppressWarnings("unchecked")
            SortedMap<Integer, org.apache.poi.xssf.usermodel.XSSFRow> rows =
                    (SortedMap<Integer, org.apache.poi.xssf.usermodel.XSSFRow>) rowsField.get(sheet);
            rows.clear();
        } catch (ReflectiveOperationException exception) {
            throw new IllegalStateException("Unable to reset worksheet row cache", exception);
        }
    }

    private static void setDimension(Sheet sheet, String reference) {
        if (!(sheet instanceof org.apache.poi.xssf.usermodel.XSSFSheet xssfSheet)) {
            throw new IllegalArgumentException("Working-sheet template must use XLSX format");
        }
        if (xssfSheet.getCTWorksheet().getDimension() == null) {
            xssfSheet.getCTWorksheet().addNewDimension();
        }
        xssfSheet.getCTWorksheet().getDimension().setRef(reference);
    }

    private static List<RowSnapshot> snapshotRows(Sheet sheet, int rowCount, int columnCount) {
        List<RowSnapshot> snapshots = new ArrayList<>(rowCount);
        for (int rowIndex = 0; rowIndex < rowCount; rowIndex++) {
            Row row = sheet.getRow(rowIndex);
            if (row == null) {
                snapshots.add(new RowSnapshot((short) 0, List.of()));
                continue;
            }
            List<CellSnapshot> cells = new ArrayList<>(columnCount);
            for (int column = 0; column < columnCount; column++) {
                Cell cell = row.getCell(column);
                cells.add(cell == null ? null : snapshotCell(cell));
            }
            snapshots.add(new RowSnapshot(row.getHeight(), cells));
        }
        return snapshots;
    }

    private static CellSnapshot snapshotCell(Cell cell) {
        return switch (cell.getCellType()) {
            case STRING -> new CellSnapshot(
                    CellType.STRING, cell.getStringCellValue(), 0, false, null, cell.getCellStyle());
            case NUMERIC -> new CellSnapshot(
                    CellType.NUMERIC, null, cell.getNumericCellValue(), false, null, cell.getCellStyle());
            case BOOLEAN -> new CellSnapshot(
                    CellType.BOOLEAN, Boolean.toString(cell.getBooleanCellValue()), 0, false, null,
                    cell.getCellStyle());
            case FORMULA -> new CellSnapshot(
                    CellType.FORMULA, null, 0, true, cell.getCellFormula(), cell.getCellStyle());
            case ERROR -> new CellSnapshot(
                    CellType.ERROR, Byte.toString(cell.getErrorCellValue()), 0, false, null,
                    cell.getCellStyle());
            case BLANK -> new CellSnapshot(CellType.BLANK, null, 0, false, null, cell.getCellStyle());
            case _NONE -> new CellSnapshot(CellType._NONE, null, 0, false, null, cell.getCellStyle());
        };
    }

    private static void restoreRow(Row row, RowSnapshot snapshot) {
        if (snapshot.height() > 0) {
            row.setHeight(snapshot.height());
        }
        for (int column = 0; column < snapshot.cells().size(); column++) {
            CellSnapshot cellSnapshot = snapshot.cells().get(column);
            if (cellSnapshot == null) {
                continue;
            }
            Cell cell = row.createCell(column);
            if (cellSnapshot.style() != null) {
                cell.setCellStyle(cellSnapshot.style());
            }
            if (cellSnapshot.formula()) {
                cell.setCellFormula(cellSnapshot.formulaText());
            } else {
                switch (cellSnapshot.type()) {
                    case STRING -> cell.setCellValue(cellSnapshot.stringValue());
                    case NUMERIC -> cell.setCellValue(cellSnapshot.numericValue());
                    case BOOLEAN -> cell.setCellValue(Boolean.parseBoolean(cellSnapshot.stringValue()));
                    case ERROR -> cell.setCellErrorValue(Byte.parseByte(cellSnapshot.stringValue()));
                    case BLANK, FORMULA -> {
                    }
                }
            }
        }
    }

    private static RowStyleSnapshot snapshotRowStyle(Row source, int columnCount) {
        if (source == null) {
            return new RowStyleSnapshot((short) 0, List.of());
        }
        List<CellStyle> styles = new ArrayList<>(columnCount);
        for (int column = 0; column < columnCount; column++) {
            Cell cell = source.getCell(column);
            styles.add(cell == null ? null : cell.getCellStyle());
        }
        return new RowStyleSnapshot(source.getHeight(), styles);
    }

    private static void applyRowStyle(Row destination, RowStyleSnapshot snapshot) {
        if (snapshot.height() > 0) {
            destination.setHeight(snapshot.height());
        }
        for (int column = 0; column < snapshot.styles().size(); column++) {
            CellStyle style = snapshot.styles().get(column);
            if (style != null) {
                cell(destination, column).setCellStyle(style);
            }
        }
    }

    private static String text(Cell cell, String columnName, long rowNumber) {
        if (cell == null || cell.getCellType() == CellType.BLANK) {
            return "";
        }
        String value = new DataFormatter().formatCellValue(cell).trim();
        if (value.isEmpty()) {
            return "";
        }
        return value;
    }

    private static BigDecimal number(Cell cell, String columnName, long rowNumber) {
        if (cell == null || cell.getCellType() == CellType.BLANK) {
            return BigDecimal.ZERO;
        }
        try {
            if (cell.getCellType() == CellType.NUMERIC) {
                return BigDecimal.valueOf(cell.getNumericCellValue());
            }
            String value = new DataFormatter().formatCellValue(cell).trim();
            return value.isEmpty() ? BigDecimal.ZERO : new BigDecimal(value);
        } catch (NumberFormatException exception) {
            throw new IllegalArgumentException(
                    "Invalid " + columnName + " value at workbook row " + rowNumber + ": "
                            + new DataFormatter().formatCellValue(cell),
                    exception);
        }
    }

    private record Amounts(BigDecimal first, BigDecimal second, BigDecimal third) {
        private static final Amounts ZERO = new Amounts(BigDecimal.ZERO, BigDecimal.ZERO, BigDecimal.ZERO);
    }

    private record RowStyleSnapshot(short height, List<CellStyle> styles) {
    }

    private record RowSnapshot(short height, List<CellSnapshot> cells) {
    }

    private record CellSnapshot(
            CellType type,
            String stringValue,
            double numericValue,
            boolean formula,
            String formulaText,
            CellStyle style) {
    }
}
