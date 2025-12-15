package ru.coursework;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.ByteArrayOutputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;

public class ExcelReportWriter {

    public void write(Path outputXlsx, AnalysisResult r) throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            Styles st = new Styles(wb);

            Sheet sheet = wb.createSheet("Результаты");

            // 4 блока по 3 колонки + разделители
            sheet.setColumnWidth(0, 18 * 256);
            sheet.setColumnWidth(1, 14 * 256);
            sheet.setColumnWidth(2, 18 * 256);
            sheet.setColumnWidth(3, 3 * 256);

            sheet.setColumnWidth(4, 18 * 256);
            sheet.setColumnWidth(5, 14 * 256);
            sheet.setColumnWidth(6, 18 * 256);
            sheet.setColumnWidth(7, 3 * 256);

            sheet.setColumnWidth(8, 18 * 256);
            sheet.setColumnWidth(9, 14 * 256);
            sheet.setColumnWidth(10, 18 * 256);
            sheet.setColumnWidth(11, 3 * 256);

            sheet.setColumnWidth(12, 18 * 256);
            sheet.setColumnWidth(13, 14 * 256);
            sheet.setColumnWidth(14, 18 * 256);

            int row = 0;

            // Заголовок
            Row titleRow = sheet.createRow(row++);
            titleRow.setHeightInPoints(22);
            createCell(titleRow, 0, "Анализ успеваемости группы по отчётной ведомости", st.title);
            sheet.addMergedRegion(new CellRangeAddress(0, 0, 0, 14));
            for (int c = 1; c <= 14; c++) createCell(titleRow, c, "", st.title);

            row++;

            // Таблица показателей
            Row hdr = sheet.createRow(row++);
            createCell(hdr, 0, "Показатель", st.header);
            createCell(hdr, 1, "Значение", st.header);

            writeStatRow(sheet.createRow(row++), "Количество отличников (5)", String.valueOf(r.count5), st);
            writeStatRow(sheet.createRow(row++), "Количество хорошистов (4)", String.valueOf(r.count4), st);
            writeStatRow(sheet.createRow(row++), "Количество троечников (3)", String.valueOf(r.count3), st);
            writeStatRow(sheet.createRow(row++), "Не допущены (НД)", String.valueOf(r.countNd), st);
            writeStatRow(sheet.createRow(row++), "Средний балл (по 3/4/5)", formatDouble(r.avg345), st);

            row++;

            // 4 блока списков
            int blocksTopRow = row;
            int colA = 0;
            int colB = 4;
            int colC = 8;
            int colD = 12;

            writePeopleBlock(sheet, blocksTopRow, colA, "Оценка 5 (отличники)", r.fives, st);
            writePeopleBlock(sheet, blocksTopRow, colB, "Оценка 4 (хорошисты)", r.fours, st);
            writePeopleBlock(sheet, blocksTopRow, colC, "Оценка 3 (троечники)", r.threes, st);
            writePeopleBlock(sheet, blocksTopRow, colD, "Не допущены (НД)", r.nd, st);

            int maxPeople = r.maxListSize();
            int blocksHeight = 2 + 1 + Math.max(1, maxPeople);
            int afterBlocksRow = blocksTopRow + blocksHeight + 2;

            // Заголовок диаграммы
            Row chartTitleRow = sheet.createRow(afterBlocksRow++);
            createCell(chartTitleRow, 0, "Диаграмма распределения оценок (по статистике группы)", st.subTitle);
            sheet.addMergedRegion(new CellRangeAddress(chartTitleRow.getRowNum(), chartTitleRow.getRowNum(), 0, 14));
            for (int c = 1; c <= 14; c++) createCell(chartTitleRow, c, "", st.subTitle);

            // Вставка диаграммы как картинки (без XDDF)
            addChartImage(wb, sheet, afterBlocksRow, r);

            int warnRow = afterBlocksRow + 16;
            Row warnHdr = sheet.createRow(warnRow++);
            createCell(warnHdr, 0, "Ошибки/предупреждения:", st.subTitle);
            sheet.addMergedRegion(new CellRangeAddress(warnHdr.getRowNum(), warnHdr.getRowNum(), 0, 14));
            for (int c = 1; c <= 14; c++) createCell(warnHdr, c, "", st.subTitle);

            if (r.warnings.isEmpty()) {
                Row rr = sheet.createRow(warnRow);
                createCell(rr, 0, "Ошибок нет", st.cell);
                sheet.addMergedRegion(new CellRangeAddress(rr.getRowNum(), rr.getRowNum(), 0, 14));
                for (int c = 1; c <= 14; c++) createCell(rr, c, "", st.cell);
            } else {
                for (String w : r.warnings) {
                    Row rr = sheet.createRow(warnRow++);
                    createCell(rr, 0, w, st.cell);
                    sheet.addMergedRegion(new CellRangeAddress(rr.getRowNum(), rr.getRowNum(), 0, 14));
                    for (int c = 1; c <= 14; c++) createCell(rr, c, "", st.cell);
                }
            }

            sheet.createFreezePane(0, 2);

            if (outputXlsx.getParent() != null) Files.createDirectories(outputXlsx.getParent());
            try (OutputStream out = Files.newOutputStream(outputXlsx)) {
                wb.write(out);
            }
        }
    }

    private void writeStatRow(Row row, String label, String value, Styles st) {
        createCell(row, 0, label, st.cell);
        createCell(row, 1, value, st.cellCenter);
    }

    private void writePeopleBlock(Sheet sheet, int topRow, int startCol, String title,
                                  java.util.List<AnalysisResult.Person> people, Styles st) {
        Row r0 = getOrCreateRow(sheet, topRow);
        for (int c = startCol; c <= startCol + 2; c++) createCell(r0, c, "", st.blockTitle);
        createCell(r0, startCol, title, st.blockTitle);
        sheet.addMergedRegion(new CellRangeAddress(topRow, topRow, startCol, startCol + 2));

        Row r1 = getOrCreateRow(sheet, topRow + 1);
        createCell(r1, startCol, "Фамилия", st.header);
        createCell(r1, startCol + 1, "Имя", st.header);
        createCell(r1, startCol + 2, "Отчество", st.header);

        int dataStart = topRow + 2;
        int rows = Math.max(1, people.size());

        for (int i = 0; i < rows; i++) {
            Row rr = getOrCreateRow(sheet, dataStart + i);
            String sur = "";
            String name = "";
            String pat = "";

            if (i < people.size()) {
                AnalysisResult.Person p = people.get(i);
                sur = p.surname;
                name = p.name;
                pat = p.patronymic;
            }

            createCell(rr, startCol, sur, st.cell);
            createCell(rr, startCol + 1, name, st.cell);
            createCell(rr, startCol + 2, pat, st.cell);
        }
    }

    private void addChartImage(Workbook wb, Sheet sheet, int topRow, AnalysisResult r) throws Exception {
        byte[] png = buildBarChartPng(r.count5, r.count4, r.count3, r.countNd);

        int picIdx = wb.addPicture(png, Workbook.PICTURE_TYPE_PNG);
        Drawing<?> drawing = sheet.createDrawingPatriarch();

        CreationHelper helper = wb.getCreationHelper();
        ClientAnchor anchor = helper.createClientAnchor();
        anchor.setCol1(0);
        anchor.setRow1(topRow);
        anchor.setCol2(11);
        anchor.setRow2(topRow + 14);

        Picture pict = drawing.createPicture(anchor, picIdx);
        pict.resize(1.0);
    }

    private byte[] buildBarChartPng(int c5, int c4, int c3, int cnd) throws Exception {
        int w = 720;
        int h = 360;

        java.awt.image.BufferedImage img = new java.awt.image.BufferedImage(w, h, java.awt.image.BufferedImage.TYPE_INT_RGB);
        java.awt.Graphics2D g = img.createGraphics();
        g.setRenderingHint(java.awt.RenderingHints.KEY_ANTIALIASING, java.awt.RenderingHints.VALUE_ANTIALIAS_ON);

        g.setColor(java.awt.Color.WHITE);
        g.fillRect(0, 0, w, h);

        g.setColor(java.awt.Color.BLACK);
        g.setFont(new java.awt.Font("Arial", java.awt.Font.BOLD, 18));
        g.drawString("Распределение оценок", 20, 30);

        int left = 60;
        int top = 60;
        int chartW = w - 90;
        int chartH = h - 120;

        g.setFont(new java.awt.Font("Arial", java.awt.Font.PLAIN, 12));
        g.drawRect(left, top, chartW, chartH);

        int max = Math.max(Math.max(c5, c4), Math.max(c3, cnd));
        if (max <= 0) max = 1;

        String[] labels = {"5", "4", "3", "НД"};
        int[] vals = {c5, c4, c3, cnd};

        int barCount = 4;
        int gap = 24;
        int barW = (chartW - gap * (barCount + 1)) / barCount;

        for (int i = 0; i < barCount; i++) {
            int v = vals[i];
            int barH = (int) Math.round((v * 1.0 / max) * (chartH - 20));
            int x = left + gap + i * (barW + gap);
            int y = top + chartH - barH;

            g.setColor(new java.awt.Color(70, 70, 70));
            g.fillRect(x, y, barW, barH);

            g.setColor(java.awt.Color.BLACK);
            g.drawRect(x, y, barW, barH);

            g.drawString(String.valueOf(v), x + barW / 2 - 4, y - 6);
            g.drawString(labels[i], x + barW / 2 - 6, top + chartH + 18);
        }

        g.dispose();

        try (ByteArrayOutputStream bos = new ByteArrayOutputStream()) {
            javax.imageio.ImageIO.write(img, "png", bos);
            return bos.toByteArray();
        }
    }

    private Row getOrCreateRow(Sheet sheet, int idx) {
        Row r = sheet.getRow(idx);
        return (r != null) ? r : sheet.createRow(idx);
    }

    private Cell createCell(Row row, int col, String value, CellStyle style) {
        Cell c = row.getCell(col);
        if (c == null) c = row.createCell(col);
        c.setCellValue(value == null ? "" : value);
        if (style != null) c.setCellStyle(style);
        return c;
    }

    private String formatDouble(double v) {
        return String.format(java.util.Locale.US, "%.2f", v).replace('.', ',');
    }

    private static final class Styles {
        final CellStyle title;
        final CellStyle subTitle;
        final CellStyle header;
        final CellStyle cell;
        final CellStyle cellCenter;
        final CellStyle blockTitle;

        Styles(Workbook wb) {
            Font titleFont = wb.createFont();
            titleFont.setBold(true);
            titleFont.setFontHeightInPoints((short) 14);

            Font subTitleFont = wb.createFont();
            subTitleFont.setBold(true);
            subTitleFont.setFontHeightInPoints((short) 12);

            Font headerFont = wb.createFont();
            headerFont.setBold(true);

            title = wb.createCellStyle();
            title.setFont(titleFont);
            title.setAlignment(HorizontalAlignment.CENTER);
            title.setVerticalAlignment(VerticalAlignment.CENTER);

            subTitle = wb.createCellStyle();
            subTitle.setFont(subTitleFont);
            subTitle.setAlignment(HorizontalAlignment.CENTER);
            subTitle.setVerticalAlignment(VerticalAlignment.CENTER);

            header = wb.createCellStyle();
            header.setFont(headerFont);
            header.setAlignment(HorizontalAlignment.CENTER);
            header.setVerticalAlignment(VerticalAlignment.CENTER);
            setBorders(header);

            cell = wb.createCellStyle();
            cell.setAlignment(HorizontalAlignment.LEFT);
            cell.setVerticalAlignment(VerticalAlignment.CENTER);
            setBorders(cell);

            cellCenter = wb.createCellStyle();
            cellCenter.setAlignment(HorizontalAlignment.CENTER);
            cellCenter.setVerticalAlignment(VerticalAlignment.CENTER);
            setBorders(cellCenter);

            blockTitle = wb.createCellStyle();
            blockTitle.setFont(subTitleFont);
            blockTitle.setAlignment(HorizontalAlignment.CENTER);
            blockTitle.setVerticalAlignment(VerticalAlignment.CENTER);
            setBorders(blockTitle);
        }

        private void setBorders(CellStyle st) {
            st.setBorderTop(BorderStyle.THIN);
            st.setBorderBottom(BorderStyle.THIN);
            st.setBorderLeft(BorderStyle.THIN);
            st.setBorderRight(BorderStyle.THIN);
        }
    }
}
