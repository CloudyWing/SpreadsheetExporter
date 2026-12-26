namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents the target of a cell hyperlink. The hierarchy is closed: use <see cref="ExternalHyperlink"/> for an
/// external address, <see cref="WorkbookHyperlink"/> for a location inside the same workbook, or
/// <see cref="AnchorHyperlink"/> for a cell that declares an anchor name.
/// </summary>
/// <remarks>
/// Instances are immutable and can be shared by multiple cells.
/// </remarks>
public abstract class CellHyperlink {
    private protected CellHyperlink(string? tooltip) {
        Tooltip = string.IsNullOrEmpty(tooltip) ? null : tooltip;
    }

    /// <summary>
    /// Gets the tooltip shown when the pointer is over the cell.
    /// </summary>
    /// <value>
    /// The tooltip text, or <see langword="null"/> if no tooltip is specified. An empty string is treated as no tooltip.
    /// </value>
    public string? Tooltip { get; }
}
