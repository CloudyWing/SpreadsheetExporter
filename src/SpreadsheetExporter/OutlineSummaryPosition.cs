namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Specifies where the summary row of a row group is located.
/// </summary>
public enum OutlineSummaryPosition {
    /// <summary>
    /// The summary row is below the rows it summarizes.
    /// </summary>
    Below,

    /// <summary>
    /// The summary row is above the rows it summarizes.
    /// </summary>
    Above
}
