namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents optional capabilities supported by a spreadsheet renderer.
/// </summary>
public sealed record RendererCapabilities {
    /// <summary>
    /// Gets a value indicating whether the renderer supports cell styles.
    /// </summary>
    public bool SupportsStyles { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports merged cells.
    /// </summary>
    public bool SupportsMergedCells { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports formulas.
    /// </summary>
    public bool SupportsFormulas { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports data validation.
    /// </summary>
    public bool SupportsDataValidation { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports cell hyperlinks.
    /// </summary>
    public bool SupportsHyperlinks { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports freeze panes.
    /// </summary>
    public bool SupportsFreezePanes { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports auto filter.
    /// </summary>
    public bool SupportsAutoFilter { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports multiple sheets.
    /// </summary>
    public bool SupportsMultipleSheets { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports worksheet protection.
    /// </summary>
    public bool SupportsWorksheetProtection { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports page settings.
    /// </summary>
    public bool SupportsPageSettings { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports per-side borders and border colors.
    /// </summary>
    public bool SupportsCellBorderSides { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports row outline grouping.
    /// </summary>
    public bool SupportsRowOutlines { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports cell images.
    /// </summary>
    public bool SupportsImages { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports page headers and footers.
    /// </summary>
    public bool SupportsHeaderFooter { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports page margins and horizontal centering.
    /// </summary>
    public bool SupportsPageMargins { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports document properties.
    /// </summary>
    public bool SupportsDocumentProperties { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports print areas.
    /// </summary>
    public bool SupportsPrintArea { get; init; }

    /// <summary>
    /// Gets a value indicating whether the renderer supports formula diagnostics.
    /// </summary>
    /// <remarks>
    /// A renderer that declares this capability also implements <see cref="ISpreadsheetFormulaDiagnosticsRenderer"/>.
    /// </remarks>
    public bool SupportsFormulaDiagnostics { get; init; }
}
