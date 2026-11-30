using System;

namespace CloudyWing.SpreadsheetExporter.Templates.RecordSet;

/// <summary>
/// Represents a record set column that uses generator delegates for value, formula, style, and validation.
/// </summary>
/// <typeparam name="T">The type of the record.</typeparam>
internal class GeneratorColumn<T> : RecordSetColumnBase<T> {
    /// <summary>
    /// Gets or sets the field value generator.
    /// </summary>
    /// <value>The field value generator.</value>
    public Func<RecordContext<T>, object?>? FieldValueGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field formula generator.
    /// </summary>
    /// <value>The field formula generator.</value>
    public Func<RecordContext<T>, string?>? FieldFormulaGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field style generator.
    /// </summary>
    /// <value>The field style generator.</value>
    public Func<RecordContext<T>, CellStyle>? FieldStyleGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field data validation generator.
    /// </summary>
    /// <value>The field data validation generator.</value>
    public Func<RecordContext<T>, DataValidation?>? FieldDataValidationGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field hyperlink generator.
    /// </summary>
    /// <value>The field hyperlink generator.</value>
    public Func<RecordContext<T>, CellHyperlink?>? FieldHyperlinkGenerator { get; set; }

    internal override bool HasFieldValue => FieldValueGenerator is not null;

    internal override bool HasFieldFormula => FieldFormulaGenerator is not null;

    internal override bool HasFieldDataValidation => FieldDataValidationGenerator is not null;

    internal override bool HasFieldHyperlink => FieldHyperlinkGenerator is not null;

    /// <inheritdoc/>
    public override object? GetFieldValue(RecordContext<T> context) {
        return GetInternal(FieldValueGenerator, null, context);
    }

    /// <inheritdoc/>
    public override string? GetFieldFormula(RecordContext<T> context) {
        return GetInternal(FieldFormulaGenerator, null, context);
    }

    /// <inheritdoc/>
    public override CellStyle GetFieldStyle(RecordContext<T> context) {
        return GetInternal(FieldStyleGenerator, SpreadsheetManager.DefaultCellStyles.FieldStyle, context);
    }

    /// <inheritdoc/>
    public override DataValidation? GetFieldDataValidation(RecordContext<T> context) {
        return GetInternal(FieldDataValidationGenerator, null, context);
    }

    internal override CellHyperlink? GetFieldHyperlink(RecordContext<T> context) {
        return GetInternal(FieldHyperlinkGenerator, null, context);
    }

    private static TResult? GetInternal<TResult>(
        Func<RecordContext<T>, TResult?>? functor, TResult? defaultValue, RecordContext<T> context
    ) {
        return functor is null ? defaultValue : functor(context);
    }
}
