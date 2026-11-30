using System;

namespace CloudyWing.SpreadsheetExporter.Templates.DataTable;

/// <summary>
/// The DataTable column.
/// </summary>
public class DataTableColumn {
    /// <summary>
    /// Gets or sets the name of the column in the DataTable.
    /// </summary>
    /// <value>
    /// The name of the column.
    /// </value>
    public string? ColumnName { get; set; }

    /// <summary>
    /// Gets or sets the header text.
    /// </summary>
    /// <value>
    /// The header text.
    /// </value>
    public string? HeaderText { get; set; }

    /// <summary>
    /// Gets or sets the header style.
    /// </summary>
    /// <value>
    /// The header style.
    /// </value>
    public CellStyle HeaderStyle { get; set; }

    /// <summary>
    /// Gets or sets the field value generator.
    /// </summary>
    /// <value>
    /// The field value generator.
    /// </value>
    public Func<object?, object?>? FieldValueGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field formula generator.
    /// </summary>
    /// <value>
    /// The field formula generator.
    /// </value>
    public Func<object?, string?>? FieldFormulaGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field style generator.
    /// </summary>
    /// <value>
    /// The field style generator.
    /// </value>
    public Func<object?, CellStyle>? FieldStyleGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field style generator that receives the data row context.
    /// </summary>
    /// <value>
    /// The field style generator. When set, it takes precedence over <see cref="FieldStyleGenerator"/>,
    /// so styles can depend on other columns of the same row.
    /// </value>
    public Func<DataRowContext, CellStyle>? FieldStyleContextGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field data validation generator.
    /// </summary>
    /// <value>
    /// The field data validation generator.
    /// </value>
    public Func<object?, DataValidation?>? FieldDataValidationGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field hyperlink generator that receives the data row context.
    /// </summary>
    /// <value>
    /// The field hyperlink generator, or <see langword="null"/> for no hyperlink. The context provides the cell value
    /// and the whole data row, so the target can depend on the value or on other columns of the same row.
    /// Return <see langword="null"/> for a row without a hyperlink. The generator may be invoked more than once
    /// for the same cell, so it must have no side effects and return a stable result.
    /// </value>
    public Func<DataRowContext, CellHyperlink?>? FieldHyperlinkGenerator { get; set; }
}
