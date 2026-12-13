package com.harish.gladjustment;

import java.nio.file.Path;

import org.springframework.beans.factory.annotation.Value;
import org.springframework.boot.CommandLineRunner;
import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.context.annotation.Bean;

@SpringBootApplication
public class GlAdjustmentApplication {

    public static void main(String[] args) {
        SpringApplication.run(GlAdjustmentApplication.class, args);
    }

    @Bean
    CommandLineRunner createGlPivots(
            GlBalancePivotService pivotService,
            EntriesInterestPivotService entriesInterestPivotService,
            WorkingSheetService workingSheetService,
            @Value("${gl.input:input/GL_Balance.csv}") String input,
            @Value("${entries-interest.input:input/Entries_Interest.csv}") String entriesInterestInput,
            @Value("${pivot.output-dir:output}") String outputDirectory,
            @Value("${working-sheet.template:workingsheet/WS_06Nov (template).xlsx}") String templateFile) {
        return args -> {
            pivotService.createExcelPivot(Path.of(input), Path.of(outputDirectory));
            entriesInterestPivotService.createExcelPivot(
                    Path.of(entriesInterestInput),
                    Path.of(outputDirectory));
            workingSheetService.createWorkingSheet(
                    Path.of(outputDirectory).resolve("gl_balance_pivot.xlsx"),
                    Path.of(outputDirectory).resolve("entries_interest_pivot.xlsx"),
                    Path.of(templateFile),
                    Path.of(outputDirectory));
        };
    }
}
