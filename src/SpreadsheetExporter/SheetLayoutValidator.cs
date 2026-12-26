using System;
using System.Collections.Generic;
using System.Drawing;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter;

internal static class SheetLayoutValidator {
    private const int MaxSheetNameLength = 31;
    private const int MaxManualPageBreaks = 1024;
    private static readonly char[] InvalidSheetNameChars = ['[', ']', ':', '*', '?', '/', '\\'];

    internal static IReadOnlyList<LayoutDiagnostic> GetDiagnostics(IReadOnlyList<SheetDefinition> sheets) {
        return GetDiagnostics(sheets, null);
    }

    /// <summary>
    /// Gets layout diagnostics, reusing precomputed template layouts when provided.
    /// </summary>
    /// <param name="sheets">The sheets to validate.</param>
    /// <param name="templateLayouts">
    /// The template layouts of each sheet in template order, or <see langword="null"/> to compute them.
    /// </param>
    internal static IReadOnlyList<LayoutDiagnostic> GetDiagnostics(
        IReadOnlyList<SheetDefinition> sheets, IReadOnlyList<IReadOnlyList<TemplateLayout>>? templateLayouts
    ) {
        List<LayoutDiagnostic> diagnostics = [];
        Dictionary<string, int> sheetNameIndexes = new(StringComparer.OrdinalIgnoreCase);

        // 活頁簿內連結的目標可能是尚未處理的後續工作表，因此先收集全部工作表名稱
        HashSet<string> allSheetNames = new(StringComparer.OrdinalIgnoreCase);
        foreach (SheetDefinition sheet in sheets) {
            if (!string.IsNullOrEmpty(sheet.SheetName)) {
                allSheetNames.Add(sheet.SheetName);
            }
        }

        for (int sheetIndex = 0; sheetIndex < sheets.Count; sheetIndex++) {
            AppendSheetDiagnostics(
                diagnostics, sheetNameIndexes, allSheetNames, sheets[sheetIndex], sheetIndex, templateLayouts?[sheetIndex]
            );
        }

        return diagnostics.AsReadOnly();
    }

    private static void AppendSheetDiagnostics(
        List<LayoutDiagnostic> diagnostics,
        Dictionary<string, int> sheetNameIndexes,
        HashSet<string> allSheetNames,
        SheetDefinition sheet,
        int sheetIndex,
        IReadOnlyList<TemplateLayout>? templateLayouts
    ) {
        Dictionary<Point, OccupiedCell> occupiedPoints = [];
        HashSet<string> reportedTargets = new(StringComparer.OrdinalIgnoreCase);
        List<TemplateLayout> resolvedLayouts = [];
        int rowOffset = 0;

        AppendSheetNameDiagnostics(diagnostics, sheetNameIndexes, sheet, sheetIndex);
        AppendColumnWidthDiagnostics(diagnostics, sheet, sheetIndex);
        AppendAutoFilterDiagnostics(diagnostics, sheet, sheetIndex);
        AppendPrintAreaDiagnostics(diagnostics, sheet, sheetIndex);
        AppendRepeatHeaderRowsDiagnostics(diagnostics, sheet, sheetIndex);

        for (int templateIndex = 0; templateIndex < sheet.Templates.Count; templateIndex++) {
            ISheetTemplate template = sheet.Templates[templateIndex];
            TemplateLayout layout = templateLayouts?[templateIndex] ?? template.GetLayout();
            resolvedLayouts.Add(layout);
            CellSource source = CreateSource(sheet, sheetIndex, templateIndex, template);

            AppendRowHeightDiagnostics(diagnostics, layout, rowOffset, source);
            AppendCellDiagnostics(
                diagnostics, occupiedPoints, allSheetNames, reportedTargets, layout, rowOffset, source
            );

            rowOffset += layout.RowSpan;
        }

        AppendPageBreakDiagnostics(diagnostics, sheet, sheetIndex, resolvedLayouts);
    }

    private static void AppendPageBreakDiagnostics(
        List<LayoutDiagnostic> diagnostics,
        SheetDefinition sheet,
        int sheetIndex,
        IReadOnlyList<TemplateLayout> templateLayouts
    ) {
        int pageBreakCount = SheetLayout.GetPageBreakRows(sheet, templateLayouts).Count;
        LayoutDiagnostic? diagnostic = CreateTooManyPageBreaksDiagnostic(sheet, sheetIndex, pageBreakCount);
        if (diagnostic is not null) {
            diagnostics.Add(diagnostic);
        }
    }

    /// <summary>
    /// Creates the diagnostic reported when a sheet has more manual page breaks than a worksheet can hold.
    /// </summary>
    /// <param name="sheet">The sheet that owns the page breaks.</param>
    /// <param name="sheetIndex">The zero-based index of the sheet in the document.</param>
    /// <param name="pageBreakCount">The number of manual page breaks of the sheet.</param>
    /// <returns>The diagnostic, or <see langword="null"/> when the count does not exceed the limit.</returns>
    internal static LayoutDiagnostic? CreateTooManyPageBreaksDiagnostic(
        SheetDefinition sheet, int sheetIndex, int pageBreakCount
    ) {
        if (pageBreakCount <= MaxManualPageBreaks) {
            return null;
        }

        return new LayoutDiagnostic(
            LayoutDiagnosticCodes.TooManyPageBreaks,
            $"Sheet '{sheet.SheetName}' has {pageBreakCount} manual page breaks, "
            + $"which exceeds the limit of {MaxManualPageBreaks}.",
            null,
            new CellSource(
                sheetIndex, sheet.SheetName, -1, nameof(SheetDefinition), $"Sheets[{sheetIndex}].Templates"
            )
        );
    }

    private static void AppendSheetNameDiagnostics(
        List<LayoutDiagnostic> diagnostics,
        Dictionary<string, int> sheetNameIndexes,
        SheetDefinition sheet,
        int sheetIndex
    ) {
        string? sheetName = sheet.SheetName;
        CellSource source = new(
            sheetIndex, sheetName ?? "", -1, nameof(SheetDefinition), $"Sheets[{sheetIndex}].SheetName"
        );

        string? invalidReason = GetInvalidSheetNameReason(sheetName);
        if (invalidReason is not null) {
            diagnostics.Add(new LayoutDiagnostic(
                LayoutDiagnosticCodes.InvalidSheetName,
                $"Sheet name '{sheetName}' at index {sheetIndex} is invalid: {invalidReason}",
                null,
                source
            ));
        }

        if (string.IsNullOrEmpty(sheetName)) {
            return;
        }

        if (sheetNameIndexes.TryGetValue(sheetName, out int existingIndex)) {
            diagnostics.Add(new LayoutDiagnostic(
                LayoutDiagnosticCodes.DuplicateSheetName,
                $"Sheet name '{sheetName}' at index {sheetIndex} duplicates the sheet name at index {existingIndex}. "
                + "Sheet names are compared case-insensitively.",
                null,
                source
            ));
            return;
        }

        sheetNameIndexes.Add(sheetName, sheetIndex);
    }

    private static string? GetInvalidSheetNameReason(string? sheetName) {
        if (string.IsNullOrWhiteSpace(sheetName)) {
            return "it must not be empty or whitespace.";
        }

        if (sheetName.Length > MaxSheetNameLength) {
            return $"it has {sheetName.Length} characters, but the maximum is {MaxSheetNameLength}.";
        }

        int invalidCharIndex = sheetName.IndexOfAny(InvalidSheetNameChars);
        if (invalidCharIndex >= 0) {
            return $"it contains the invalid character '{sheetName[invalidCharIndex]}' at position {invalidCharIndex}.";
        }

        if (sheetName.StartsWith('\'') || sheetName.EndsWith('\'')) {
            return "it must not begin or end with an apostrophe (').";
        }

        return null;
    }

    private static void AppendAutoFilterDiagnostics(
        List<LayoutDiagnostic> diagnostics, SheetDefinition sheet, int sheetIndex
    ) {
        if (sheet.AutoFilterRange is not CellRange range || range.IsValid) {
            return;
        }

        diagnostics.Add(new LayoutDiagnostic(
            LayoutDiagnosticCodes.InvalidCellRange,
            $"Auto filter range ({range.Column}, {range.Row}, {range.ColumnSpan}, {range.RowSpan}) is invalid.",
            range,
            new CellSource(sheetIndex, sheet.SheetName, -1, nameof(SheetDefinition), $"Sheets[{sheetIndex}].AutoFilterRange")
        ));
    }

    private static void AppendPrintAreaDiagnostics(
        List<LayoutDiagnostic> diagnostics, SheetDefinition sheet, int sheetIndex
    ) {
        if (sheet.PrintArea is not CellRange range || range.IsValid) {
            return;
        }

        diagnostics.Add(new LayoutDiagnostic(
            LayoutDiagnosticCodes.InvalidCellRange,
            $"Print area ({range.Column}, {range.Row}, {range.ColumnSpan}, {range.RowSpan}) is invalid.",
            range,
            new CellSource(sheetIndex, sheet.SheetName, -1, nameof(SheetDefinition), $"Sheets[{sheetIndex}].PrintArea")
        ));
    }

    private static void AppendRepeatHeaderRowsDiagnostics(
        List<LayoutDiagnostic> diagnostics, SheetDefinition sheet, int sheetIndex
    ) {
        if (sheet.RepeatHeaderRows is not RowRange rows || rows.IsValid) {
            return;
        }

        diagnostics.Add(new LayoutDiagnostic(
            LayoutDiagnosticCodes.InvalidCellRange,
            $"Repeat header rows ({rows.Row}, {rows.RowSpan}) are invalid.",
            null,
            new CellSource(
                sheetIndex, sheet.SheetName, -1, nameof(SheetDefinition), $"Sheets[{sheetIndex}].RepeatHeaderRows"
            )
        ));
    }

    private static void AppendColumnWidthDiagnostics(
        List<LayoutDiagnostic> diagnostics, SheetDefinition sheet, int sheetIndex
    ) {
        CellSource source = new(sheetIndex, sheet.SheetName, -1, nameof(SheetDefinition), "ColumnWidths");

        foreach (KeyValuePair<int, double> pair in sheet.ColumnWidths) {
            if (pair.Key < 0 || !IsAllowedColumnWidth(pair.Value)) {
                diagnostics.Add(new LayoutDiagnostic(
                    LayoutDiagnosticCodes.InvalidDimension,
                    $"Column width at index {pair.Key} has invalid value {pair.Value}.",
                    null,
                    source
                ));
            }
        }
    }

    private static void AppendRowHeightDiagnostics(
        List<LayoutDiagnostic> diagnostics, TemplateLayout layout, int rowOffset, CellSource source
    ) {
        foreach (KeyValuePair<int, double?> pair in layout.RowHeights) {
            int rowIndex = rowOffset + pair.Key;

            if (pair.Key < 0 || !IsAllowedRowHeight(pair.Value)) {
                diagnostics.Add(new LayoutDiagnostic(
                    LayoutDiagnosticCodes.InvalidDimension,
                    $"Row height at index {rowIndex} has invalid value {pair.Value}.",
                    null,
                    source
                ));
            }
        }
    }

    private static void AppendCellDiagnostics(
        List<LayoutDiagnostic> diagnostics,
        Dictionary<Point, OccupiedCell> occupiedPoints,
        HashSet<string> allSheetNames,
        HashSet<string> reportedTargets,
        TemplateLayout layout,
        int rowOffset,
        CellSource source
    ) {
        foreach (Cell cell in layout.Cells) {
            CellRange range = new(cell.Point.X, cell.Point.Y + rowOffset, cell.Size.Width, cell.Size.Height);
            AppendCellValueFormulaDiagnostics(diagnostics, cell, range, source);
            AppendCellHyperlinkDiagnostics(diagnostics, allSheetNames, reportedTargets, cell, range, source);

            if (!range.IsValid) {
                diagnostics.Add(new LayoutDiagnostic(
                    LayoutDiagnosticCodes.InvalidCellRange,
                    $"Cell range ({range.Column}, {range.Row}, {range.ColumnSpan}, {range.RowSpan}) is invalid.",
                    range,
                    source
                ));
                continue;
            }

            OccupiedCell current = new(range, source);
            OccupiedCell? existing = FindOverlappingCell(occupiedPoints, range);
            if (existing is not null) {
                diagnostics.Add(new LayoutDiagnostic(
                    LayoutDiagnosticCodes.OverlappingCellRange,
                    $"Cell range ({range.Column}, {range.Row})-({range.LastColumn}, {range.LastRow}) overlaps " +
                    $"with range ({existing.Range.Column}, {existing.Range.Row})-" +
                    $"({existing.Range.LastColumn}, {existing.Range.LastRow}).",
                    range,
                    source
                ));
            }

            AddOccupiedPoints(occupiedPoints, current);
        }
    }

    private static void AppendCellValueFormulaDiagnostics(
        List<LayoutDiagnostic> diagnostics, Cell cell, CellRange range, CellSource source
    ) {
        if (cell.ValueGenerator is not null && cell.FormulaGenerator is not null) {
            diagnostics.Add(new LayoutDiagnostic(
                LayoutDiagnosticCodes.ValueAndFormulaConflict,
                "Cell defines both a value and a formula. Existing renderers keep formula output unchanged.",
                range,
                source
            ));
        }
    }

    private static void AppendCellHyperlinkDiagnostics(
        List<LayoutDiagnostic> diagnostics,
        HashSet<string> allSheetNames,
        HashSet<string> reportedTargets,
        Cell cell,
        CellRange range,
        CellSource source
    ) {
        if (cell.HyperlinkGenerator is null) {
            return;
        }

        // 以絕對座標呼叫 generator，與 render 時 TemplateLayout 平移後的座標一致，不使用 cell.GetHyperlink()
        if (cell.HyperlinkGenerator(range.Column, range.Row) is not WorkbookHyperlink hyperlink
            || allSheetNames.Contains(hyperlink.SheetName)
            || !reportedTargets.Add(hyperlink.SheetName)
        ) {
            return;
        }

        diagnostics.Add(new LayoutDiagnostic(
            LayoutDiagnosticCodes.HyperlinkTargetSheetNotFound,
            $"Hyperlink target sheet '{hyperlink.SheetName}' referenced from sheet '{source.SheetName}' "
            + "does not exist in the document. Sheet names are compared case-insensitively.",
            range,
            source
        ));
    }

    private static OccupiedCell? FindOverlappingCell(
        Dictionary<Point, OccupiedCell> occupiedPoints, CellRange range
    ) {
        for (int column = range.Column; column <= range.LastColumn; column++) {
            for (int row = range.Row; row <= range.LastRow; row++) {
                Point point = new(column, row);
                if (occupiedPoints.TryGetValue(point, out OccupiedCell? occupiedCell)) {
                    return occupiedCell;
                }
            }
        }

        return null;
    }

    private static void AddOccupiedPoints(Dictionary<Point, OccupiedCell> occupiedPoints, OccupiedCell cell) {
        for (int column = cell.Range.Column; column <= cell.Range.LastColumn; column++) {
            for (int row = cell.Range.Row; row <= cell.Range.LastRow; row++) {
                occupiedPoints[new Point(column, row)] = cell;
            }
        }
    }

    private static CellSource CreateSource(
        SheetDefinition sheet, int sheetIndex, int templateIndex, ISheetTemplate template
    ) {
        Type templateType = template.GetType();
        string templateTypeName = templateType.FullName ?? templateType.Name;

        return new CellSource(
            sheetIndex,
            sheet.SheetName,
            templateIndex,
            templateTypeName,
            $"Sheets[{sheetIndex}].Templates[{templateIndex}]"
        );
    }

    private static bool IsAllowedColumnWidth(double width) {
        return width > 0
            || width == Constants.HiddenColumn
            || width == Constants.AutoFitColumnWidth;
    }

    private static bool IsAllowedRowHeight(double? height) {
        return !height.HasValue
            || height.Value > 0
            || height.Value == Constants.HiddenRow
            || height.Value == Constants.AutoFitRowHeight;
    }

    private sealed record OccupiedCell(CellRange Range, CellSource Source);
}
