package com.harish.gladjustment;

import static org.assertj.core.api.Assertions.assertThat;

import java.nio.file.Files;
import java.nio.file.Path;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

class WorkingSheetServiceTest {

    @TempDir
    Path temporaryDirectory;

    private final GlBalancePivotService glBalancePivotService = new GlBalancePivotService();
    private final EntriesInterestPivotService entriesInterestPivotService = new EntriesInterestPivotService();
    private final WorkingSheetService workingSheetService = new WorkingSheetService();

    @Test
    void createsWorkingSheetFromPivotSources() throws Exception {
        Path glInput = temporaryDirectory.resolve("gl.csv");
        Files.writeString(glInput, """
                PN_NUMBER,ASSET_TYPE,DEBIT_AMOUNT,CREDIT_AMOUNT,OSBAL
                PN1,ACCPRINCIPALINT,-10,12,2
                PN1,DUEPRINCIPALINT,-4,3,-1
                PN2,PDLPRINCIPALINT,-7,9,2
                """);
        Path entriesInput = temporaryDirectory.resolve("entries.csv");
        Files.writeString(entriesInput, """
                ALT_ACCT_ID,ACCOUNT_NUMBER,BALANCE_TYPE,TOTAL
                PN1,ACCOUNT1,ACCPRINCIPALINT,-8
                PN1,ACCOUNT1,ACCPRINCIPALINT,5
                PN1,ACCOUNT1,DUEPRINCIPALINT,2
                PN3,ACCOUNT3,ACCPRINCIPALINTSP,-3
                """);
        Path pivotDirectory = temporaryDirectory.resolve("pivots");
        glBalancePivotService.createExcelPivot(glInput, pivotDirectory);
        entriesInterestPivotService.createExcelPivot(entriesInput, pivotDirectory);

        Path template = temporaryDirectory.resolve("template.xlsx");
        createTemplate(template);
        Path outputDirectory = temporaryDirectory.resolve("output");

        workingSheetService.createWorkingSheet(
                pivotDirectory.resolve("gl_balance_pivot.xlsx"),
                pivotDirectory.resolve("entries_interest_pivot.xlsx"),
                template,
                outputDirectory);

        try (XSSFWorkbook workbook = new XSSFWorkbook(outputDirectory.resolve("WS_06Nov.xlsx").toFile())) {
            assertThat(workbook.getSheet("SOR").getRow(3).getCell(0).getStringCellValue()).isEqualTo("PN1");
            assertThat(workbook.getSheet("SOR").getRow(3).getCell(1).getNumericCellValue()).isEqualTo(-10);
            assertThat(workbook.getSheet("SOR").getRow(3).getCell(7).getNumericCellValue()).isEqualTo(-4);
            assertThat(workbook.getSheet("SOR").getCTWorksheet().getDimension().getRef()).isEqualTo("A1:V6");
            assertThat(workbook.getSheet("Entries").getRow(3).getCell(1).getNumericCellValue()).isEqualTo(-8);
            assertThat(workbook.getSheet("Entries").getRow(3).getCell(2).getNumericCellValue()).isEqualTo(5);
            assertThat(workbook.getSheet("Entries").getCTWorksheet().getDimension().getRef()).isEqualTo("A1:V6");

            Sheet ws = workbook.getSheet("WS");
            assertThat(((org.apache.poi.xssf.usermodel.XSSFSheet) ws)
                    .getCTWorksheet().getDimension().getRef()).isEqualTo("A1:BJ6");
            assertThat(ws.getRow(3).getCell(0).getStringCellValue()).isEqualTo("PN1");
            assertThat(ws.getRow(4).getCell(0).getStringCellValue()).isEqualTo("PN2");
            assertThat(ws.getRow(5).getCell(0).getStringCellValue()).isEqualTo("PN3");
            assertThat(ws.getRow(3).getCell(1).getCellFormula())
                    .isEqualTo("IFERROR(VLOOKUP($A4,SOR!$A:$S,2,FALSE),0)");
            assertThat(ws.getRow(3).getCell(5).getCellFormula())
                    .isEqualTo("IFERROR(VLOOKUP($A4,Entries!$A:$V,2,FALSE),0)");
            assertThat(ws.getRow(3).getCell(7).getCellFormula()).isEqualTo("E4+F4+G4");
            assertThat(ws.getRow(3).getCell(8).getCellFormula()).isEqualTo("B4-F4");
            assertThat(ws.getRow(3).getCell(9).getCellFormula()).isEqualTo("G4-C4");
            assertThat(ws.getRow(3).getCell(10).getCellFormula()).isEqualTo("D4-H4");
            assertThat(workbook.getForceFormulaRecalculation()).isTrue();
        }
    }

    private static void createTemplate(Path template) throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            for (String sheetName : new String[]{"SOR", "Entries", "WS", "WS_FEEDER"}) {
                workbook.createSheet(sheetName);
            }
            createPivotHeaders(workbook.getSheet("SOR"));
            createPivotHeaders(workbook.getSheet("Entries"));
            Sheet ws = workbook.getSheet("WS");
            Row header = ws.createRow(2);
            for (int column = 0; column < 62; column++) {
                header.createCell(column).setCellValue("Column " + column);
            }
            Row styleRow = ws.createRow(3);
            for (int column = 0; column < 62; column++) {
                styleRow.createCell(column).setCellValue(0);
            }
            try (var output = Files.newOutputStream(template)) {
                workbook.write(output);
            }
        }
    }

    private static void createPivotHeaders(Sheet sheet) {
        sheet.createRow(0).createCell(1).setCellValue("Column Labels");
        sheet.createRow(1).createCell(1).setCellValue("ACCPRINCIPALINT");
        Row values = sheet.createRow(2);
        values.createCell(0).setCellValue("Row Labels");
        values.createCell(1).setCellValue("Sum");
    }
}
