package ru.coursework;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;

public class ExcelGradeReader {

    public AnalysisResult readAndAnalyze(Path inputXlsx, int maxGrade) throws Exception {
        AnalysisResult result = new AnalysisResult(maxGrade);

        try (InputStream in = Files.newInputStream(inputXlsx);
             Workbook wb = new XSSFWorkbook(in)) {

            Sheet sheet = wb.getNumberOfSheets() > 0 ? wb.getSheetAt(0) : null;
            if (sheet == null) {
                throw new IllegalArgumentException("Input file has no sheets");
            }

            DataFormatter formatter = new DataFormatter();
            boolean headerSkipped = false;

            for (Row row : sheet) {
                if (row == null) continue;

                String fio = formatter.formatCellValue(row.getCell(0)).trim();
                String gradeRaw = formatter.formatCellValue(row.getCell(1)).trim();

                if (!headerSkipped) {
                    String fioLower = fio.toLowerCase();
                    String gradeLower = gradeRaw.toLowerCase();
                    if (fioLower.contains("фио") || gradeLower.contains("оцен")) {
                        headerSkipped = true;
                        continue;
                    }
                    headerSkipped = true;
                }

                if (fio.isEmpty() && gradeRaw.isEmpty()) continue;

                if (fio.isEmpty()) {
                    result.warnings.add("Row " + (row.getRowNum() + 1) + ": empty FIO");
                    continue;
                }

                Integer grade = parseGrade(gradeRaw, maxGrade);
                AnalysisResult.Person p = splitFio(fio);

                if (grade == null) {
                    result.countNd++;
                    result.nd.add(p);
                    continue;
                }

                if (grade == 5) {
                    result.count5++;
                    result.fives.add(p);
                } else if (grade == 4) {
                    result.count4++;
                    result.fours.add(p);
                } else if (grade == 3) {
                    result.count3++;
                    result.threes.add(p);
                } else {
                    result.warnings.add("Row " + (row.getRowNum() + 1) + ": unsupported grade '" + grade + "' (FIO: " + fio + ")");
                }
            }
        }

        int total345 = result.count5 + result.count4 + result.count3;
        if (total345 > 0) {
            double sum = result.count5 * 5.0 + result.count4 * 4.0 + result.count3 * 3.0;
            result.avg345 = sum / total345;
        } else {
            result.avg345 = 0.0;
        }

        return result;
    }

    private Integer parseGrade(String raw, int maxGrade) {
        if (raw == null) return null;
        String s = raw.trim();
        if (s.isEmpty()) return null;

        String lower = s.toLowerCase();
        if (lower.equals("нд") || lower.equals("н/д") || lower.contains("не доп") || lower.equals("-")) {
            return null;
        }

        try {
            if (s.contains(",")) s = s.replace(',', '.');
            double d = Double.parseDouble(s);
            int g = (int) Math.round(d);
            if (g <= 0) return null;
            if (g > maxGrade) return maxGrade;
            return g;
        } catch (Exception ignored) {
        }

        String digits = s.replaceAll("[^0-9]", "");
        if (digits.isEmpty()) return null;

        try {
            int g = Integer.parseInt(digits);
            if (g <= 0) return null;
            if (g > maxGrade) return maxGrade;
            return g;
        } catch (Exception e) {
            return null;
        }
    }

    private AnalysisResult.Person splitFio(String fio) {
        String clean = fio.trim().replaceAll("\\s+", " ");
        String[] parts = clean.split(" ");
        String sur = parts.length >= 1 ? parts[0] : "";
        String name = parts.length >= 2 ? parts[1] : "";
        String pat = parts.length >= 3 ? parts[2] : "";
        return new AnalysisResult.Person(sur, name, pat, clean);
    }
}
