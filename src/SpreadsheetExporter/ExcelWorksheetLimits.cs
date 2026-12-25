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

    /// <summary>
    /// The maximum row outline level. Excel cannot open a file that contains a higher level.
    /// </summary>
    internal const int MaxOutlineLevel = 7;

    /// <summary>
    /// The maximum length of the format code of a page header or footer.
    /// </summary>
    internal const int MaxHeaderFooterLength = 255;
}
