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
    /// A formula that fails to calculate does not stop the export.
    /// See <see href="https://docs.closedxml.io/en/latest/features/functions.html"/> for the supported functions.
    /// </para>
    /// <para>
    /// A formula that cannot be parsed keeps its original text and gets no cached value, and neither do the formulas
    /// that reference it directly or indirectly. While such a formula exists, a <c>SUMIF</c> whose two ranges differ in
    /// size, or whose arguments are not plain ranges and simple criteria, gets no cached value either, and in a
    /// workbook with Excel tables neither does a formula that contains <c>[</c>. The same applies to a formula that
    /// references a defined name whose content is such a formula, directly or through other defined names. All
    /// remaining formulas are calculated as usual, except those described in the next paragraph.
    /// </para>
    /// <para>
    /// The rules of the previous paragraph also apply to a formula that passes a reference to <c>N</c>, because the
    /// engine reads the wrong cell for it, and to a formula whose text result contains characters that XML cannot
    /// store, such as the result of <c>CHAR(7)</c>. A formula whose own text contains such characters still stops the
    /// export.
    /// </para>
    /// <para>
    /// A circular reference, or an operation the engine does not implement, gets no cached value. The file stays valid,
    /// and every cached value that is written carries its type. The calculation engine has one limitation: when such a
    /// cell is referenced by another formula, the formulas calculated after it may also get no cached value.
    /// </para>
    /// <para>
    /// A template formula that ClosedXML rejects when it is assigned, because it cannot be parsed and its text contains
    /// the name of a newer function, keeps its original text and gets no cached value whether or not this option is
    /// enabled. The same applies to a formula that cannot be parsed inside an Excel table created by a subclass. In
    /// both cases the export completes.
    /// </para>
    /// <para>
    /// The export takes longer as the number of formulas grows, because every formula is calculated while saving.
    /// </para>
    /// </remarks>
    public bool EvaluateFormulas { get; init; }
}
