using System.Collections.Generic;
using System.Drawing;
using CloudyWing.SpreadsheetExporter.Util;

namespace CloudyWing.SpreadsheetExporter;

// 錨點位置要等所有工作表的版面排定後才知道，且目標可能在後面的工作表，因此在核心以整份文件解析，
// renderer 只需處理 WorkbookHyperlink
internal static class AnchorResolver {
    /// <summary>
    /// Replaces every <see cref="AnchorHyperlink"/> in <paramref name="layouts"/> with a
    /// <see cref="WorkbookHyperlink"/> and reports missing, invalidly located, and duplicate anchors.
    /// </summary>
    internal static void Resolve(IReadOnlyList<SheetLayout> layouts, List<LayoutDiagnostic> diagnostics) {
        bool[] hasLinks = new bool[layouts.Count];
        Dictionary<string, AnchorTarget> targets = CollectTargets(layouts, hasLinks, diagnostics);

        for (int sheetIndex = 0; sheetIndex < layouts.Count; sheetIndex++) {
            if (hasLinks[sheetIndex]) {
                ResolveSheet(layouts, sheetIndex, targets, diagnostics);
            }
        }
    }

    private static Dictionary<string, AnchorTarget> CollectTargets(
        IReadOnlyList<SheetLayout> layouts, bool[] hasLinks, List<LayoutDiagnostic> diagnostics
    ) {
        Dictionary<string, AnchorTarget> targets = new(System.StringComparer.Ordinal);

        for (int sheetIndex = 0; sheetIndex < layouts.Count; sheetIndex++) {
            SheetLayout layout = layouts[sheetIndex];
            int cellIndex = -1;
            // 自訂模板的儲存格清單可能在每次列舉時重新產生，只逐一列舉，不使用 Count 與索引子
            foreach (Cell cell in layout.Cells) {
                cellIndex++;
                hasLinks[sheetIndex] |= cell.HyperlinkGenerator is not null;
                string? name = cell.AnchorName;
                if (string.IsNullOrWhiteSpace(name)) {
                    continue;
                }

                AnchorTarget target = new(sheetIndex, cell.Point);
                if (targets.TryAdd(name, target)) {
                    continue;
                }

                AnchorTarget first = targets[name];
                diagnostics.Add(new LayoutDiagnostic(
                    LayoutDiagnosticCodes.DuplicateAnchor,
                    $"Anchor '{name}' is declared more than once. It is first declared at "
                    + $"{ToAddress(first.Point)} of sheet '{layouts[first.SheetIndex].SheetName}' "
                    + $"and declared again at "
                    + $"{ToAddress(cell.Point)} of sheet '{layout.SheetName}'.",
                    CreateRange(cell),
                    CreateSource(layout, sheetIndex, cellIndex)
                ));
            }
        }

        return targets;
    }

    private static void ResolveSheet(
        IReadOnlyList<SheetLayout> layouts,
        int sheetIndex,
        Dictionary<string, AnchorTarget> targets,
        List<LayoutDiagnostic> diagnostics
    ) {
        SheetLayout layout = layouts[sheetIndex];
        List<Cell> cells = [];
        int cellIndex = -1;
        foreach (Cell cell in layout.Cells) {
            cellIndex++;
            if (cell.HyperlinkGenerator is null) {
                cells.Add(cell);
                continue;
            }

            CellHyperlink? hyperlink = cell.GetHyperlink();
            if (hyperlink is AnchorHyperlink anchor) {
                string? problem;
                if (targets.TryGetValue(anchor.AnchorName, out AnchorTarget target)) {
                    string targetSheetName = layouts[target.SheetIndex].SheetName;
                    problem = GetInvalidLocationProblem(target, targetSheetName);
                    if (problem is null) {
                        hyperlink = new WorkbookHyperlink(targetSheetName, ToAddress(target.Point), anchor.Tooltip);
                    }
                } else {
                    problem = "does not exist.";
                }

                if (problem is not null) {
                    diagnostics.Add(new LayoutDiagnostic(
                        LayoutDiagnosticCodes.AnchorNotFound,
                        $"Anchor '{anchor.AnchorName}' linked from {ToAddress(cell.Point)} of sheet "
                        + $"'{layout.SheetName}' {problem}",
                        CreateRange(cell),
                        CreateSource(layout, sheetIndex, cellIndex)
                    ));
                }
            }

            // 版面的儲存格可能是模板持有的實例，以副本承接已求值的結果
            CellHyperlink? resolved = hyperlink;
            Cell copy = cell.ShallowCopy();
            copy.HyperlinkGenerator = (_, _) => resolved;
            cells.Add(copy);
        }

        layout.ReplaceCells(cells.AsReadOnly());
    }

    /// <summary>
    /// Returns why a workbook link cannot point to the target, or <see langword="null"/> when it can.
    /// </summary>
    private static string? GetInvalidLocationProblem(AnchorTarget target, string sheetName) {
        if (string.IsNullOrWhiteSpace(sheetName)) {
            return "exists but its location is invalid: the sheet name is blank "
                + $"(sheet index {target.SheetIndex}, zero-based).";
        }

        Point point = target.Point;
        bool isValidPoint = point.X >= 0 && point.X < ExcelWorksheetLimits.MaxColumnCount
            && point.Y >= 0 && point.Y < ExcelWorksheetLimits.MaxRowCount;

        // 超出範圍的座標無法表示為 A1 位址，因此訊息列出原始的欄與列
        return isValidPoint
            ? null
            : $"exists but its location is invalid: column {point.X}, row {point.Y} (zero-based) of sheet "
                + $"'{sheetName}' is outside the worksheet.";
    }

    private static string ToAddress(Point point) {
        return CellAddressUtils.ToA1(point.X, point.Y);
    }

    private static CellRange CreateRange(Cell cell) {
        return new CellRange(cell.Point.X, cell.Point.Y, cell.Size.Width, cell.Size.Height);
    }

    private static CellSource CreateSource(SheetLayout layout, int sheetIndex, int cellIndex) {
        return new CellSource(
            sheetIndex, layout.SheetName, -1, nameof(Cell), $"Sheets[{sheetIndex}].Cells[{cellIndex}]"
        );
    }

    private readonly record struct AnchorTarget(int SheetIndex, Point Point);
}
