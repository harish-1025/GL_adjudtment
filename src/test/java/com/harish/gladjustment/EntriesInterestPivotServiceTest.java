package com.harish.gladjustment;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Locale;

import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFPivotTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

class EntriesInterestPivotServiceTest {

    @TempDir
    Path temporaryDirectory;

    private final EntriesInterestPivotService service = new EntriesInterestPivotService();

    @Test
    void createsPivotAndSplitsTotalsIntoDebitAndCredit() throws Exception {
        Path input = temporaryDirectory.resolve("interest.csv");
        Files.writeString(input, """
                ALT_ACCT_ID,ACCOUNT_NUMBER,BALANCE_TYPE,TOTAL
                1001,2001,ACCPRINCIPALINT,-25.50
                1001,2001,ACCPRINCIPALINT,10.25
                1001,2001,DUEPRINCIPALINT,0
                1002,2002,ACCPRINCIPALINT,-4.75
                (4 rows affected)

                Completion time: 2026-11-05T21:03:03.5686398+00:00
                """);

        Path outputDirectory = temporaryDirectory.resolve("output");
        service.createExcelPivot(input, outputDirectory);

        try (XSSFWorkbook workbook = (XSSFWorkbook) WorkbookFactory.create(
                outputDirectory.resolve("entries_interest_pivot.xlsx").toFile())) {
            assertThat(workbook.getNumberOfSheets()).isEqualTo(2);
            assertThat(workbook.getSheetAt(0).getSheetName()).isEqualTo("Entries Interest Pivot");
            assertThat(workbook.isSheetHidden(1)).isTrue();

            XSSFPivotTable pivotTable = workbook.getSheetAt(0).getPivotTables().get(0);
            assertThat(pivotTable.getRowLabelColumns()).containsExactly(0);
            assertThat(pivotTable.getColLabelColumns()).containsExactly(1, -2);
            var dataFields = pivotTable.getCTPivotTableDefinition().getDataFields().getDataFieldArray();
            assertThat(dataFields).hasSize(3);
            assertThat(dataFields[0].getName()).isEqualTo("Sum of Debit");
            assertThat(dataFields[1].getName()).isEqualTo("Sum of credit");
            assertThat(dataFields[2].getName()).isEqualTo("Sum of TOTAL");
            for (var dataField : dataFields) {
                assertThat(dataField.getSubtotal().toString().toLowerCase(Locale.ROOT)).isEqualTo("sum");
            }

            var sourceSheet = workbook.getSheet("Entries Interest Data");
            assertThat(sourceSheet.getLastRowNum()).isEqualTo(4);
            assertThat(sourceSheet.getRow(1).getCell(0).getStringCellValue()).isEqualTo("1001");
            assertThat(sourceSheet.getRow(1).getCell(2).getNumericCellValue()).isEqualTo(-25.50);
            assertThat(sourceSheet.getRow(1).getCell(3).getNumericCellValue()).isZero();
            assertThat(sourceSheet.getRow(1).getCell(4).getNumericCellValue()).isEqualTo(-25.50);
            assertThat(sourceSheet.getRow(2).getCell(2).getNumericCellValue()).isZero();
            assertThat(sourceSheet.getRow(2).getCell(3).getNumericCellValue()).isEqualTo(10.25);
        }
    }

    @Test
    void handlesBomBlankCategoriesAndInvalidTotals() throws Exception {
        Path input = temporaryDirectory.resolve("bom.csv");
        Files.writeString(input, "\ufeffALT_ACCT_ID,ACCOUNT_NUMBER,BALANCE_TYPE,TOTAL\n"
                + ",,,-\n");

        assertThatThrownBy(() -> service.createExcelPivot(input, temporaryDirectory.resolve("output")))
                .isInstanceOf(IllegalArgumentException.class)
                .hasMessageContaining("Invalid TOTAL amount at CSV record 1");
    }

    @Test
    void groupsBlankCategoriesAndTreatsBlankTotalsAsZero() throws Exception {
        Path input = temporaryDirectory.resolve("blank.csv");
        Files.writeString(input, """
                ALT_ACCT_ID,ACCOUNT_NUMBER,BALANCE_TYPE,TOTAL
                ,,,
                """);

        Path outputDirectory = temporaryDirectory.resolve("output");
        service.createExcelPivot(input, outputDirectory);

        try (XSSFWorkbook workbook = (XSSFWorkbook) WorkbookFactory.create(
                outputDirectory.resolve("entries_interest_pivot.xlsx").toFile())) {
            var sourceRow = workbook.getSheet("Entries Interest Data").getRow(1);
            assertThat(sourceRow.getCell(0).getStringCellValue()).isEqualTo("(blank)");
            assertThat(sourceRow.getCell(1).getStringCellValue()).isEqualTo("(blank)");
            assertThat(sourceRow.getCell(2).getNumericCellValue()).isZero();
            assertThat(sourceRow.getCell(3).getNumericCellValue()).isZero();
            assertThat(sourceRow.getCell(4).getNumericCellValue()).isZero();
        }
    }
}
