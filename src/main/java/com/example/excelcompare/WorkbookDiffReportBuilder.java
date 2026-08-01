package com.example.excelcompare;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.*;
import org.springframework.stereotype.Component;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;

/**
 * Builds an annotated result workbook from a {@link WorkbookComparisonResult}.
 *
 * <p>The result workbook is a clone of the base (first) workbook with:
 * <ul>
 *   <li>a thick red border on every differing cell (original background preserved)</li>
 *   <li>a cell comment listing all differences for that cell</li>
 *   <li>a "Diff Summary" sheet prepended with a structured overview of every difference</li>
 * </ul>
 *
 * <p>The caller is responsible for closing the returned {@link XSSFWorkbook}.
 */
@Component
public class WorkbookDiffReportBuilder {

    private static final byte[] DIFF_COLOR_RGB = {(byte) 0xFF, 0x00, 0x00};

    /**
     * Build a report workbook using the file at {@code baseFile} as the base.
     */
    public XSSFWorkbook build(Path baseFile, WorkbookComparisonResult result) throws IOException {
        try (InputStream is = Files.newInputStream(baseFile)) {
            return build(is, result);
        }
    }

    /**
     * Build a report workbook using {@code baseBytes} as the base (e.g. a response body that
     * was already read into memory).
     */
    public XSSFWorkbook build(byte[] baseBytes, WorkbookComparisonResult result) throws IOException {
        try (InputStream is = new ByteArrayInputStream(baseBytes)) {
            return build(is, result);
        }
    }

    /**
     * Build a report workbook reading the base from {@code baseStream}.
     */
    public XSSFWorkbook build(InputStream baseStream, WorkbookComparisonResult result)
            throws IOException {
        XSSFWorkbook wb = new XSSFWorkbook(baseStream);
        annotateDiffs(wb, result);
        addDiffSummarySheet(wb, result);
        return wb;
    }

    // Cell annotation

    private void annotateDiffs(XSSFWorkbook wb, WorkbookComparisonResult result) {
        for (CellDifference diff : result.getCellDifferences()) {
            Sheet sheet = wb.getSheetAt(diff.getSheetIndex());
            Row row = sheet.getRow(diff.getRowIndex());
            if (row == null) row = sheet.createRow(diff.getRowIndex());
            annotateCell(row, diff.getColIndex(), wb, diff);
        }
    }

    private void annotateCell(Row row, int colIndex, XSSFWorkbook wb, CellDifference diff) {
        Cell cell = row.getCell(colIndex);
        if (cell == null) cell = row.createCell(colIndex);

        // Thick red border on all four sides — preserves the original background so
        // background-colour differences remain visible.
        XSSFCellStyle newStyle = wb.createCellStyle();
        CellStyle existing = cell.getCellStyle();
        if (existing != null) newStyle.cloneStyleFrom(existing);

        XSSFColor red = new XSSFColor(DIFF_COLOR_RGB, null);
        newStyle.setBorderTop(BorderStyle.THICK);
        newStyle.setBorderBottom(BorderStyle.THICK);
        newStyle.setBorderLeft(BorderStyle.THICK);
        newStyle.setBorderRight(BorderStyle.THICK);
        newStyle.setTopBorderColor(red);
        newStyle.setBottomBorderColor(red);
        newStyle.setLeftBorderColor(red);
        newStyle.setRightBorderColor(red);
        cell.setCellStyle(newStyle);

        // Cell comment listing every individual difference
        XSSFDrawing drawing = (XSSFDrawing) row.getSheet().createDrawingPatriarch();
        XSSFCreationHelper helper = (XSSFCreationHelper) wb.getCreationHelper();
        ClientAnchor anchor = helper.createClientAnchor();
        int r = row.getRowNum();
        anchor.setCol1(colIndex + 1);
        anchor.setRow1(r);
        anchor.setCol2(colIndex + 4);
        anchor.setRow2(r + Math.max(2, diff.getDifferences().size() + 1));
        XSSFComment comment = drawing.createCellComment(anchor);
        comment.setString(helper.createRichTextString(String.join("\n", diff.getDifferences())));
        cell.setCellComment(comment);
    }

    // Diff Summary sheet

    private void addDiffSummarySheet(XSSFWorkbook wb, WorkbookComparisonResult result) {
        XSSFSheet summary = wb.createSheet("Diff Summary");
        wb.setSheetOrder("Diff Summary", 0);

        XSSFCellStyle headerStyle = wb.createCellStyle();
        XSSFFont bold = (XSSFFont) wb.createFont();
        bold.setBold(true);
        headerStyle.setFont(bold);
        headerStyle.setFillForegroundColor(
                new XSSFColor(new byte[]{(byte) 0xDD, (byte) 0xEA, (byte) 0xFF}, null));
        headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        Row header = summary.createRow(0);
        String[] cols = {"Sheet", "Cell", "Difference"};
        for (int i = 0; i < cols.length; i++) {
            Cell c = header.createCell(i);
            c.setCellValue(cols[i]);
            c.setCellStyle(headerStyle);
        }

        int rowIdx = 1;

        for (String s : result.getStructuralDifferences()) {
            Row row = summary.createRow(rowIdx++);
            row.createCell(0).setCellValue("(structural)");
            row.createCell(1).setCellValue("-");
            row.createCell(2).setCellValue(s);
        }

        for (CellDifference diff : result.getCellDifferences()) {
            String cellRef = new CellReference(diff.getRowIndex(), diff.getColIndex())
                    .formatAsString();
            for (String d : diff.getDifferences()) {
                Row row = summary.createRow(rowIdx++);
                row.createCell(0).setCellValue(diff.getSheetName());
                row.createCell(1).setCellValue(cellRef);
                row.createCell(2).setCellValue(d);
            }
        }

        for (int i = 0; i < cols.length; i++) {
            summary.autoSizeColumn(i);
        }
    }
}
