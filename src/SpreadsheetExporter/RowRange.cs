namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents a zero-based range of whole rows.
/// </summary>
/// <param name="Row">The zero-based starting row.</param>
/// <param name="RowSpan">The number of rows in the range.</param>
public readonly record struct RowRange(int Row, int RowSpan) {
    private const int MaxRowCount = 1048576;

    /// <summary>
    /// Gets the zero-based ending row.
    /// </summary>
    public int LastRow => Row + RowSpan - 1;

    /// <summary>
    /// Gets a value indicating whether this range has a valid starting row and size
    /// and fits within the 1,048,576 rows of an Excel worksheet.
    /// </summary>
    public bool IsValid => Row >= 0
        && RowSpan > 0
        && (long)Row + RowSpan <= MaxRowCount;
}
