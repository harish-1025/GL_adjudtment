package com.harish.gladjustment;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Locale;

import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFPivotTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

class GlBalancePivotServiceTest {

    @TempDir
    Path temporaryDirectory;

    private final GlBalancePivotService service = new GlBalancePivotService();

    @Test
    void createsOneExcelPivotWithPolicyRowsAssetColumnsAndThreeSumValues() throws Exception {
        Path input = temporaryDirectory.resolve("gl.csv");
        Files.writeString(input, """
                PN_NUMBER,ASSET_TYPE,DEBIT_AMOUNT,CREDIT_AMOUNT,OSBAL
                PN2,LOAN,-2.25,1.00,-1.25
                PN1,LOAN,-3.00,2.50,-0.50
                PN2,LOAN,-0.75,0.50,-0.25
                PN1,DEPOSIT,1.00,0.00,1.00
                (4 rows affected)

                Completion time: 2026-11-05T20:51:40.9279988+00:00
                """);

        Path outputDirectory = temporaryDirectory.resolve("output");
        service.createExcelPivot(input, outputDirectory);

        try (XSSFWorkbook workbook = (XSSFWorkbook) WorkbookFactory.create(
                outputDirectory.resolve("gl_balance_pivot.xlsx").toFile())) {
            assertThat(workbook.getNumberOfSheets()).isEqualTo(2);
            assertThat(workbook.getSheetAt(0).getSheetName()).isEqualTo("GL Balance Pivot");
            assertThat(workbook.isSheetHidden(1)).isTrue();

            XSSFPivotTable pivotTable = workbook.getSheetAt(0).getPivotTables().get(0);
            assertThat(pivotTable.getRowLabelColumns()).containsExactly(0);
            assertThat(pivotTable.getColLabelColumns()).containsExactly(1, -2);
            var dataFields = pivotTable.getCTPivotTableDefinition().getDataFields().getDataFieldArray();
            assertThat(dataFields).hasSize(3);
            assertThat(dataFields[0].getName()).isEqualTo("Sum of DEBIT_AMOUNT");
            assertThat(dataFields[1].getName()).isEqualTo("Sum of CREDIT_AMOUNT");
            assertThat(dataFields[2].getName()).isEqualTo("Sum of OSBAL");
            for (var dataField : dataFields) {
                assertThat(dataField.getSubtotal().toString().toLowerCase(Locale.ROOT)).isEqualTo("sum");
            }

            var sourceSheet = workbook.getSheet("GL Data");
            assertThat(sourceSheet.getLastRowNum()).isEqualTo(4);
            assertThat(sourceSheet.getRow(1).getCell(0).getStringCellValue()).isEqualTo("PN2");
            assertThat(sourceSheet.getRow(1).getCell(2).getNumericCellValue()).isEqualTo(-2.25);
        }
    }

    @Test
    void groupsBlankCategoriesAndTreatsBlankAmountsAsZero() throws Exception {
        Path input = temporaryDirectory.resolve("blank.csv");
        Files.writeString(input, """
                PN_NUMBER,ASSET_TYPE,DEBIT_AMOUNT,CREDIT_AMOUNT,OSBAL
                ,,1,,0
                """);

        Path outputDirectory = temporaryDirectory.resolve("output");
        service.createExcelPivot(input, outputDirectory);

        try (XSSFWorkbook workbook = (XSSFWorkbook) WorkbookFactory.create(
                outputDirectory.resolve("gl_balance_pivot.xlsx").toFile())) {
            var sourceRow = workbook.getSheet("GL Data").getRow(1);
            assertThat(sourceRow.getCell(0).getStringCellValue()).isEqualTo("(blank)");
            assertThat(sourceRow.getCell(1).getStringCellValue()).isEqualTo("(blank)");
            assertThat(sourceRow.getCell(2).getNumericCellValue()).isEqualTo(1);
            assertThat(sourceRow.getCell(3).getNumericCellValue()).isZero();
        }
    }

    @Test
    void rejectsInvalidAmounts() throws Exception {
        Path input = temporaryDirectory.resolve("invalid.csv");
        Files.writeString(input, """
                PN_NUMBER,ASSET_TYPE,DEBIT_AMOUNT,CREDIT_AMOUNT,OSBAL
                ,,-,0,0
                """);

        assertThatThrownBy(() -> service.createExcelPivot(input, temporaryDirectory.resolve("output")))
                .isInstanceOf(IllegalArgumentException.class)
                .hasMessageContaining("Invalid DEBIT_AMOUNT amount at CSV record 1");
    }

}
