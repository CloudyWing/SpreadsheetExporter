namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Provides the size limits of an Excel worksheet.
/// </summary>
internal static class ExcelWorksheetLimits {
    /// <summary>
    /// The maximum number of columns in an Excel worksheet.
    /// </summary>
    internal const int MaxColumnCount = 16384;

    /// <summary>
    /// The maximum number of rows in an Excel worksheet.
    /// </summary>
    internal const int MaxRowCount = 1048576;
}
