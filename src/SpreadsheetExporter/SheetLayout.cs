using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Drawing;
using System.Linq;
using CloudyWing.SpreadsheetExporter.Util;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents the resolved rendering layout for a single sheet,
/// containing pre-calculated cells, dimensions, and settings.
/// </summary>
public class SheetLayout {
    /// <summary>
    /// Initializes a new instance of the <see cref="SheetLayout"/> class.
    /// </summary>
    /// <param name="sheet">The sheet definition to resolve.</param>
    /// <param name="defaultFont">
    /// The workbook default font (the Normal style), which also affects how column widths are converted to pixels.
    /// </param>
    public SheetLayout(SheetDefinition sheet, CellFont? defaultFont = null)
        : this(sheet, defaultFont, GetTemplateLayouts(sheet)) {
    }

    internal SheetLayout(SheetDefinition sheet, CellFont? defaultFont, IReadOnlyList<TemplateLayout> templateLayouts) {
        ArgumentNullException.ThrowIfNull(sheet);

        SheetName = sheet.SheetName;
        DefaultRowHeight = sheet.DefaultRowHeight;
        TemplateLayout templateLayout = TemplateLayout.Combine(templateLayouts);
        Cells = templateLayout.Cells;
        RowHeights = templateLayout.RowHeights.AsReadOnly();
        RowOutlineLevels = templateLayout.RowOutlineLevels;
        OutlineSummaryPosition = sheet.OutlineSummaryPosition;
        ColumnWidths = GetColumnWidths(sheet);
        Password = sheet.Password;
        PageSettings = sheet.PageSettings;
        FreezePanes = sheet.FreezePanes;
        IsAutoFilterEnabled = sheet.IsAutoFilterEnabled;
        AutoFilterRange = sheet.AutoFilterRange ?? GetDefaultAutoFilterRange(sheet.Templates, templateLayouts);
        RepeatHeaderRows = GetRepeatHeaderRows(sheet, templateLayouts);
        PageBreakRows = GetPageBreakRows(sheet, templateLayouts);
        PrintArea = sheet.PrintArea;
        Metadata = sheet.Metadata;
        DefaultFont = defaultFont;
    }

    /// <summary>
    /// Gets the name of the sheet.
    /// </summary>
    public string SheetName { get; }

    /// <summary>
    /// Gets the default row height, or <see langword="null"/> to use the renderer default.
    /// </summary>
    public double? DefaultRowHeight { get; }

    /// <summary>
    /// Gets the pre-calculated cells for this sheet.
    /// </summary>
    public IReadOnlyList<Cell> Cells { get; private set; }

    /// <summary>
    /// Gets the column widths indexed by zero-based column index.
    /// </summary>
    public IReadOnlyDictionary<int, double> ColumnWidths { get; }

    /// <summary>
    /// Gets the row heights indexed by zero-based row index.
    /// </summary>
    public IReadOnlyDictionary<int, double?> RowHeights { get; }

    /// <summary>
    /// Gets the worksheet protection password.
    /// </summary>
    public string? Password { get; }

    /// <summary>
    /// Gets a value indicating whether this sheet is protected.
    /// </summary>
    public bool IsProtected => !string.IsNullOrEmpty(Password);

    /// <summary>
    /// Gets the page settings for this sheet.
    /// </summary>
    public PageSettings PageSettings { get; }

    /// <summary>
    /// Gets the freeze panes position (zero-based). <see langword="null"/> means no freeze.
    /// </summary>
    public Point? FreezePanes { get; }

    /// <summary>
    /// Gets a value indicating whether auto filter is enabled for the data range.
    /// </summary>
    public bool IsAutoFilterEnabled { get; }

    /// <summary>
    /// Gets the zero-based range to apply the auto filter to.
    /// </summary>
    /// <value>
    /// <see cref="SheetDefinition.AutoFilterRange"/> when it is set. Otherwise, when the sheet contains more than one template,
    /// the full range of the first record set or data table template, so that rows such as a title above the table
    /// are excluded. <see langword="null"/> means the renderer uses the used range of the sheet.
    /// </value>
    public CellRange? AutoFilterRange { get; }

    /// <summary>
    /// Gets the zero-based rows to repeat at the top of every printed page.
    /// </summary>
    /// <value>
    /// <see langword="null"/> when repeating header rows is not enabled. Otherwise, <see cref="SheetDefinition.RepeatHeaderRows"/>
    /// when it is set, or the header rows of the first record set or data table template added directly to the sheet.
    /// <see langword="null"/> also when the sheet has no such template, or the template has no header rows.
    /// </value>
    public RowRange? RepeatHeaderRows { get; }

    /// <summary>
    /// Gets the zero-based range to print.
    /// </summary>
    /// <value>
    /// <see cref="SheetDefinition.PrintArea"/> as configured, or <see langword="null"/> to print the whole sheet.
    /// An invalid range is passed through, so check <see cref="CellRange.IsValid"/> before applying it.
    /// </value>
    public CellRange? PrintArea { get; }

    /// <summary>
    /// Gets the outline level of rows keyed by zero-based row index. Empty when no row is grouped.
    /// </summary>
    public IReadOnlyDictionary<int, int> RowOutlineLevels { get; }

    /// <summary>
    /// Gets where the summary row of a row group is located.
    /// </summary>
    public OutlineSummaryPosition OutlineSummaryPosition { get; }

    /// <summary>
    /// Gets the zero-based rows at which a new printed page starts.
    /// </summary>
    /// <value>
    /// The rows in ascending order without duplicates. Each value is greater than 0 and less than the total number of rows,
    /// so a page break is never placed above the first row or below the last row.
    /// Empty when no template starts on a new page.
    /// </value>
    public IReadOnlyList<int> PageBreakRows { get; }

    /// <summary>
    /// Gets the metadata dictionary from the sheet definition.
    /// </summary>
    public IDictionary<string, object?> Metadata { get; }

    /// <summary>
    /// Gets the workbook default font (the Normal style), or <see langword="null"/> to use the renderer default.
    /// </summary>
    /// <remarks>
    /// Excel converts column widths to pixels by using the Normal style font, so the same column width
    /// is displayed wider or narrower when the font name or size changes.
    /// </remarks>
    public CellFont? DefaultFont { get; }

    /// <summary>
    /// Gets the document properties.
    /// </summary>
    /// <value>
    /// The properties of the document that created this layout, or <see langword="null"/> when the layout is created
    /// without a document.
    /// </value>
    public DocumentProperties? DocumentProperties { get; internal init; }

    internal void ReplaceCells(IReadOnlyList<Cell> cells) {
        Cells = cells;
    }

    internal static IReadOnlyList<TemplateLayout> GetTemplateLayouts(SheetDefinition sheet) {
        ArgumentNullException.ThrowIfNull(sheet);
        return sheet.Templates
            .Select(template => template.GetLayout())
            .ToList();
    }

    internal static IReadOnlyList<int> GetPageBreakRows(
        SheetDefinition sheet, IReadOnlyList<TemplateLayout> templateLayouts
    ) {
        if (sheet.PageBreakTemplateIndexes.Count == 0) {
            return [];
        }

        int totalRows = templateLayouts.Sum(x => x.RowSpan);
        List<int> pageBreakRows = [];
        int rowOffset = 0;
        for (int i = 0; i < templateLayouts.Count; i++) {
            // 第一列之前與最後一列之後不需要分頁；列數為 0 的模板與相鄰標記會落在同一列，只保留一個
            if (sheet.PageBreakTemplateIndexes.Contains(i)
                && rowOffset > 0
                && rowOffset < totalRows
                && (pageBreakRows.Count == 0 || pageBreakRows[^1] != rowOffset)
            ) {
                pageBreakRows.Add(rowOffset);
            }

            rowOffset += templateLayouts[i].RowSpan;
        }

        return pageBreakRows.AsReadOnly();
    }

    private static IReadOnlyDictionary<int, double> GetColumnWidths(SheetDefinition sheet) {
        Dictionary<int, double>? templateWidths = null;
        foreach (ISheetTemplate template in sheet.Templates) {
            if (template is not IColumnWidthProvider provider) {
                continue;
            }

            foreach (KeyValuePair<int, double> pair in provider.GetColumnWidths()) {
                templateWidths ??= [];
                templateWidths.TryAdd(pair.Key, pair.Value);
            }
        }

        if (templateWidths is null) {
            return sheet.ColumnWidths.AsReadOnly();
        }

        // 工作表明確設定的欄寬優先於 template 欄寬
        foreach (KeyValuePair<int, double> pair in sheet.ColumnWidths) {
            templateWidths[pair.Key] = pair.Value;
        }

        return new ReadOnlyDictionary<int, double>(templateWidths);
    }

    private static RowRange? GetRepeatHeaderRows(
        SheetDefinition sheet, IReadOnlyList<TemplateLayout> templateLayouts
    ) {
        if (!sheet.IsRepeatHeaderRowsEnabled) {
            return null;
        }

        // 手動指定的範圍原樣傳遞，無效範圍由版面診斷回報、renderer 略過
        if (sheet.RepeatHeaderRows is RowRange rows) {
            return rows;
        }

        // 與自動篩選不同，單一模板時也推算第一個表格模板的標題列
        int rowOffset = 0;
        for (int i = 0; i < sheet.Templates.Count; i++) {
            if (sheet.Templates[i] is ITableTemplate table) {
                int headerRowSpan = table.ColumnSpan > 0 ? table.HeaderRowSpan : 0;
                return headerRowSpan > 0 ? new RowRange(rowOffset, headerRowSpan) : null;
            }

            rowOffset += templateLayouts[i].RowSpan;
        }

        return null;
    }

    private static CellRange? GetDefaultAutoFilterRange(
        IReadOnlyList<ISheetTemplate> templates, IReadOnlyList<TemplateLayout> templateLayouts
    ) {
        // 只有單一模板時沿用 renderer 的已使用範圍，維持既有輸出
        if (templates.Count <= 1) {
            return null;
        }

        int rowOffset = 0;
        for (int i = 0; i < templates.Count; i++) {
            TemplateLayout layout = templateLayouts[i];
            if (templates[i] is ITableTemplate table) {
                // 超出工作表上限的範圍原樣保留，由版面診斷回報，renderer 套用前自行檢查 IsValid
                return table.ColumnSpan > 0 && layout.RowSpan > 0
                    ? new CellRange(0, rowOffset, table.ColumnSpan, layout.RowSpan)
                    : null;
            }

            rowOffset += layout.RowSpan;
        }

        return null;
    }
}
