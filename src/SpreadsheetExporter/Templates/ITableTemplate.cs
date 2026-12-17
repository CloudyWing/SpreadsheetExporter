namespace CloudyWing.SpreadsheetExporter.Templates;

/// <summary>
/// Marks a template that renders a header followed by data rows, such as a record set or a data table.
/// </summary>
internal interface ITableTemplate : ISheetTemplate {
    /// <summary>
    /// Gets the number of header rows at the top of the table.
    /// </summary>
    int HeaderRowSpan { get; }
}
