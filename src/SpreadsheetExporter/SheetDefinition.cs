using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Drawing;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents a single sheet definition within a spreadsheet document,
/// containing templates, column widths, and page settings.
/// </summary>
public class SheetDefinition {
    private readonly Dictionary<int, double> columnWidths = [];
    private readonly List<ISheetTemplate> templates = [];
    private readonly SortedSet<int> pageBreakTemplateIndexes = [];
    private ReadOnlyDictionary<int, double>? columnWidthsReadOnly;
    private ReadOnlyCollection<ISheetTemplate>? templatesReadOnly;

    internal SheetDefinition(string sheetName) {
        SheetName = sheetName;
    }

    /// <summary>
    /// Gets or sets the name of the sheet.
    /// </summary>
    /// <value>The sheet name.</value>
    /// <remarks>
    /// Changing the name does not check it against other sheets. Use
    /// <see cref="SpreadsheetDocument.GetLayoutDiagnostics"/> to detect invalid names
    /// (<see cref="LayoutDiagnosticCodes.InvalidSheetName"/>) and case-insensitive duplicates
    /// (<see cref="LayoutDiagnosticCodes.DuplicateSheetName"/>).
    /// </remarks>
    public string SheetName { get; set; }

    /// <summary>
    /// Gets or sets the default row height. <see langword="null"/> uses the renderer default.
    /// </summary>
    /// <value>The default row height in points, or <see langword="null"/>.</value>
    public double? DefaultRowHeight { get; set; }

    /// <summary>
    /// Gets or sets the worksheet protection password.
    /// </summary>
    /// <value>The password, or <see langword="null"/> for no protection.</value>
    public string? Password { get; set; }

    /// <summary>
    /// Gets the page settings for this sheet.
    /// </summary>
    /// <value>The page settings.</value>
    public PageSettings PageSettings { get; } = new PageSettings();

    /// <summary>
    /// Gets the column widths indexed by zero-based column index.
    /// </summary>
    /// <value>A read-only dictionary of column widths.</value>
    public IReadOnlyDictionary<int, double> ColumnWidths
        => columnWidthsReadOnly ??= new ReadOnlyDictionary<int, double>(columnWidths);

    /// <summary>
    /// Gets the templates added to this sheet.
    /// </summary>
    /// <value>A read-only list of sheet templates.</value>
    public IReadOnlyList<ISheetTemplate> Templates
        => templatesReadOnly ??= new ReadOnlyCollection<ISheetTemplate>(templates);

    /// <summary>
    /// Gets or sets the freeze panes position (zero-based column and row). The cell at this position becomes the first unfrozen cell.
    /// </summary>
    /// <value>The freeze panes position, or <see langword="null"/> for no freeze.</value>
    public Point? FreezePanes { get; set; }

    /// <summary>
    /// Gets or sets where the summary row of a row group is located. The setting applies to the whole sheet.
    /// </summary>
    /// <value>
    /// The summary row position. Default is <see cref="OutlineSummaryPosition.Below"/>.
    /// </value>
    public OutlineSummaryPosition OutlineSummaryPosition { get; set; }

    /// <summary>
    /// Gets or sets a value indicating whether auto filter is enabled for the data range.
    /// </summary>
    /// <value><see langword="true"/> to enable auto filter; otherwise, <see langword="false"/>. Default is <see langword="false"/>.</value>
    public bool IsAutoFilterEnabled { get; set; }

    /// <summary>
    /// Gets or sets the zero-based range to apply the auto filter to. The first row of the range is the filter header row.
    /// </summary>
    /// <value>
    /// The auto filter range, or <see langword="null"/> to let <see cref="SheetLayout.AutoFilterRange"/> determine it.
    /// The range is used only when <see cref="IsAutoFilterEnabled"/> is <see langword="true"/>.
    /// </value>
    public CellRange? AutoFilterRange { get; set; }

    /// <summary>
    /// Gets or sets a value indicating whether header rows are repeated at the top of every printed page.
    /// </summary>
    /// <value><see langword="true"/> to repeat header rows; otherwise, <see langword="false"/>. Default is <see langword="false"/>.</value>
    public bool IsRepeatHeaderRowsEnabled { get; set; }

    /// <summary>
    /// Gets or sets the zero-based rows to repeat at the top of every printed page.
    /// </summary>
    /// <value>
    /// The rows to repeat, or <see langword="null"/> to let <see cref="SheetLayout.RepeatHeaderRows"/> determine them.
    /// The rows are used only when <see cref="IsRepeatHeaderRowsEnabled"/> is <see langword="true"/>.
    /// </value>
    public RowRange? RepeatHeaderRows { get; set; }

    /// <summary>
    /// Gets or sets the zero-based range to print. The setting does not change what is shown on screen.
    /// </summary>
    /// <value>
    /// The print area, or <see langword="null"/> to print the whole sheet. Default is <see langword="null"/>.
    /// Repeat header rows above the range are still printed on every page. An invalid range is reported by
    /// the layout diagnostics (<see cref="LayoutDiagnosticCodes.InvalidCellRange"/>) and is not applied by the renderer.
    /// </value>
    public CellRange? PrintArea { get; set; }

    /// <summary>
    /// Gets a dictionary of arbitrary metadata for renderer-specific extensions.
    /// </summary>
    /// <value>The metadata dictionary.</value>
    public IDictionary<string, object?> Metadata { get; } = new Dictionary<string, object?>();

    /// <summary>
    /// Gets the named styles registered for this sheet.
    /// </summary>
    public SpreadsheetStyleRegistry Styles { get; private set; } = new();

    /// <summary>
    /// Gets the zero-based indexes in <see cref="Templates"/> of the templates that start on a new page.
    /// </summary>
    internal IReadOnlyCollection<int> PageBreakTemplateIndexes => pageBreakTemplateIndexes;

    /// <summary>
    /// Sets the name of the sheet.
    /// </summary>
    /// <param name="sheetName">The sheet name.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    /// <remarks>
    /// Uniqueness and naming rules are reported by <see cref="SpreadsheetDocument.GetLayoutDiagnostics"/>
    /// instead of being enforced here, so sheets can be renamed in any order.
    /// </remarks>
    public SheetDefinition SetSheetName(string sheetName) {
        SheetName = sheetName;
        return this;
    }

    /// <summary>
    /// Sets the default row height for this sheet.
    /// </summary>
    /// <param name="defaultRowHeight">The default row height in points, or <see langword="null"/> to use the renderer default.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition SetDefaultRowHeight(double? defaultRowHeight) {
        DefaultRowHeight = defaultRowHeight;
        return this;
    }

    /// <summary>
    /// Sets the worksheet protection password.
    /// </summary>
    /// <param name="password">The password, or <see langword="null"/> to remove protection.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition SetPassword(string? password) {
        Password = password;
        return this;
    }

    /// <summary>
    /// Sets the freeze panes position for this sheet.
    /// </summary>
    /// <param name="column">The zero-based column index of the first unfrozen column.</param>
    /// <param name="row">The zero-based row index of the first unfrozen row.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition SetFreezePanes(int column, int row) {
        FreezePanes = new Point(column, row);
        return this;
    }

    /// <summary>
    /// Sets where the summary row of a row group is located.
    /// </summary>
    /// <param name="position">The summary row position.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition SetOutlineSummaryPosition(OutlineSummaryPosition position) {
        OutlineSummaryPosition = position;
        return this;
    }

    /// <summary>
    /// Sets a value indicating whether auto filter is enabled for this sheet.
    /// </summary>
    /// <param name="enabled">Whether to enable auto filter.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition SetAutoFilterEnabled(bool enabled = true) {
        IsAutoFilterEnabled = enabled;
        return this;
    }

    /// <summary>
    /// Enables auto filter for this sheet and applies it to the specified range.
    /// </summary>
    /// <param name="range">The zero-based range. The first row of the range is the filter header row.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition SetAutoFilterRange(CellRange range) {
        AutoFilterRange = range;
        IsAutoFilterEnabled = true;
        return this;
    }

    /// <summary>
    /// Sets a value indicating whether header rows are repeated at the top of every printed page.
    /// </summary>
    /// <param name="enabled">Whether to repeat header rows.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition SetRepeatHeaderRowsEnabled(bool enabled = true) {
        IsRepeatHeaderRowsEnabled = enabled;
        return this;
    }

    /// <summary>
    /// Enables repeating header rows for this sheet and applies it to the specified rows.
    /// </summary>
    /// <param name="rows">The zero-based rows to repeat at the top of every printed page.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition SetRepeatHeaderRows(RowRange rows) {
        RepeatHeaderRows = rows;
        IsRepeatHeaderRowsEnabled = true;
        return this;
    }

    /// <summary>
    /// Sets the range to print for this sheet.
    /// </summary>
    /// <param name="range">The zero-based range to print.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition SetPrintArea(CellRange range) {
        PrintArea = range;
        return this;
    }

    /// <summary>
    /// Configures the page settings for this sheet.
    /// </summary>
    /// <param name="configure">An action that configures the <see cref="PageSettings"/>.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition ConfigurePageSettings(Action<PageSettings> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(PageSettings);
        return this;
    }

    /// <summary>
    /// Uses the specified named styles for this sheet.
    /// </summary>
    /// <param name="styles">The named styles.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="styles"/> is <see langword="null"/>.</exception>
    public SheetDefinition UseStyles(SpreadsheetStyleRegistry styles) {
        ArgumentNullException.ThrowIfNull(styles);
        Styles = styles;
        return this;
    }

    /// <summary>
    /// Sets the width of a column.
    /// </summary>
    /// <param name="index">The zero-based column index.</param>
    /// <param name="width">The width in character units. Use <see cref="Constants.HiddenColumn"/> to hide,
    /// or <see cref="Constants.AutoFitColumnWidth"/> to auto-fit.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition SetColumnWidth(int index, double width) {
        columnWidths[index] = width;
        return this;
    }

    /// <summary>
    /// Adds a template to this sheet.
    /// </summary>
    /// <param name="template">The template to add.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition AddTemplate(ISheetTemplate template) {
        templates.Add(template);
        return this;
    }

    /// <summary>
    /// Adds a template to this sheet and optionally starts it on a new printed page.
    /// </summary>
    /// <param name="template">The template to add.</param>
    /// <param name="startsOnNewPage">
    /// <see langword="true"/> to start the first row of the template on a new printed page; otherwise, <see langword="false"/>.
    /// The first template of a sheet is already at the top of the first page, so it does not add a page break.
    /// </param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition AddTemplate(ISheetTemplate template, bool startsOnNewPage) {
        if (startsOnNewPage) {
            pageBreakTemplateIndexes.Add(templates.Count);
        }

        return AddTemplate(template);
    }

    /// <summary>
    /// Adds multiple templates to this sheet.
    /// </summary>
    /// <param name="templates">The templates to add.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition AddTemplates(IEnumerable<ISheetTemplate> templates) {
        foreach (ISheetTemplate template in templates) {
            AddTemplate(template);
        }
        return this;
    }

    /// <summary>
    /// Adds multiple templates to this sheet.
    /// </summary>
    /// <param name="templates">The templates to add.</param>
    /// <returns>The current <see cref="SheetDefinition"/> instance.</returns>
    public SheetDefinition AddTemplates(params ISheetTemplate[] templates) {
        return AddTemplates(templates as IEnumerable<ISheetTemplate>);
    }
}
