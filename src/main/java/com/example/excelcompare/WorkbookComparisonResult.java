package com.example.excelcompare;

import lombok.Getter;
import lombok.ToString;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.*;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.Closeable;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;

/**
 * Holds the outcome of comparing two workbooks and owns the annotated diff workbook built on
 * top of the first (base) workbook.
 *
 * <ul>
 *   <li>whether the workbooks are identical</li>
 *   <li>all cell-level differences</li>
 *   <li>all structural differences (sheet count, sheet names, etc.)</li>
 * </ul>
 *
 * <p>The diff workbook is a clone of the base workbook with:
 * <ul>
 *   <li>a thick red border on every differing cell (original background preserved)</li>
 *   <li>a cell comment listing all differences for that cell</li>
 *   <li>a "Diff Summary" sheet prepended with a structured overview of every difference</li>
 * </ul>
 *
 * <p>Implements {@link Closeable}; always close it (or use try-with-resources) when done to
 * release the underlying POI workbook resources.
 */
@Getter
@ToString
public class WorkbookComparisonResult implements Closeable {

    private static final byte[] DIFF_COLOR_RGB = {(byte) 0xFF, 0x00, 0x00};

    /** True only when every sheet, cell value, and formatting attribute is identical. */
    private final boolean identical;

    /** Per-cell differences (value + formatting). */
    private final List<CellDifference> cellDifferences;

    /**
     * Higher-level structural differences: missing sheets, differing sheet counts,
     * different sheet names, etc.
     */
    private final List<String> structuralDifferences;

    @ToString.Exclude
    private final XSSFWorkbook reportWorkbook;

    WorkbookComparisonResult(boolean identical, List<CellDifference> cellDifferences,
                             List<String> structuralDifferences, byte[] baseBytes) throws IOException {
        this.identical = identical;
        this.cellDifferences = cellDifferences;
        this.structuralDifferences = structuralDifferences;
        this.reportWorkbook = buildReportWorkbook(baseBytes);
    }

    /**
     * Writes the annotated diff workbook to the given path.
     */
    public void saveToFile(Path path) throws IOException {
        try (OutputStream os = Files.newOutputStream(path)) {
            reportWorkbook.write(os);
        }
    }

    /**
     * Returns the annotated diff workbook serialised to a byte array, suitable for attaching
     * to an Allure report or returning as an HTTP response body.
     */
    public byte[] toByteArray() throws IOException {
        ByteArrayOutputStream bos = new ByteArrayOutputStream();
        reportWorkbook.write(bos);
        return bos.toByteArray();
    }

    @Override
    public void close() throws IOException {
        reportWorkbook.close();
    }

    // Report building

    private XSSFWorkbook buildReportWorkbook(byte[] baseBytes) throws IOException {
        try (InputStream is = new ByteArrayInputStream(baseBytes)) {
            XSSFWorkbook wb = new XSSFWorkbook(is);
            annotateDiffs(wb);
            addDiffSummarySheet(wb);
            return wb;
        }
    }

    private void annotateDiffs(XSSFWorkbook wb) {
        for (CellDifference diff : cellDifferences) {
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

    private void addDiffSummarySheet(XSSFWorkbook wb) {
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

        for (String s : structuralDifferences) {
            Row row = summary.createRow(rowIdx++);
            row.createCell(0).setCellValue("(structural)");
            row.createCell(1).setCellValue("-");
            row.createCell(2).setCellValue(s);
        }

        for (CellDifference diff : cellDifferences) {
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
