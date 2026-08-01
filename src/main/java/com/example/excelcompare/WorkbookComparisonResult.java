package com.example.excelcompare;

import lombok.Builder;
import lombok.Getter;
import lombok.ToString;

import java.util.List;

/**
 * Holds the outcome of comparing two workbooks:
 * <ul>
 *   <li>whether they are identical</li>
 *   <li>all cell-level differences</li>
 *   <li>all structural differences (sheet count, sheet names, etc.)</li>
 * </ul>
 *
 * <p>To produce an annotated result workbook, pass this to
 * {@link WorkbookDiffReportBuilder}.
 */
@Getter
@Builder
@ToString
public class WorkbookComparisonResult {

    /** True only when every sheet, cell value, and formatting attribute is identical. */
    private final boolean identical;

    /** Per-cell differences (value + formatting). */
    private final List<CellDifference> cellDifferences;

    /**
     * Higher-level structural differences: missing sheets, differing sheet counts,
     * different sheet names, etc.
     */
    private final List<String> structuralDifferences;
}
