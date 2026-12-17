namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// Represents options that control how <see cref="ExcelRenderer"/> writes a workbook.
/// </summary>
public sealed record ExcelRendererOptions {
    /// <summary>
    /// Gets the default options, which leave formulas without cached values, matching <see cref="ExcelRenderer()"/>.
    /// </summary>
    public static ExcelRendererOptions Default { get; } = new();

    /// <summary>
    /// Gets a value indicating whether formulas are calculated before the workbook is saved.
    /// </summary>
    /// <value>
    /// <see langword="true"/> to write the calculated result of each formula as its cached value and make Excel
    /// recalculate the whole workbook when the file is opened; otherwise, <see langword="false"/>.
    /// Default is <see langword="false"/>.
    /// </value>
    /// <remarks>
    /// <para>
    /// Enable this option when the file is read by viewers that do not calculate formulas themselves, such as mobile
    /// previews and mail attachment previews. These viewers display only the cached values, so formula cells
    /// without cached values appear empty or as zero.
    /// </para>
    /// <para>
    /// Excel recalculates all formulas when it opens a file written with this option, so the values it shows come
    /// from Excel's own calculation.
    /// </para>
    /// <para>
    /// The calculation is performed by the ClosedXML calculation engine. A formula that uses a function the engine
    /// does not support is cached as the <c>#NAME?</c> error, which viewers that read only cached values display as is.
    /// A formula that fails to calculate does not stop the export; the other formulas are still calculated.
    /// See <see href="https://docs.closedxml.io/en/latest/features/functions.html"/> for the supported functions.
    /// </para>
    /// <para>
    /// The export takes longer as the number of formulas grows, because every formula is calculated while saving.
    /// </para>
    /// </remarks>
    public bool EvaluateFormulas { get; init; }
}
