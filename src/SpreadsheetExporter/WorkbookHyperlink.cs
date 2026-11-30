using System;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text.RegularExpressions;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents a hyperlink to a cell or cell range on a worksheet of the same workbook.
/// </summary>
/// <remarks>
/// The worksheet name is quoted by the library, so pass the raw sheet name. The link target is not rewritten when the
/// sheet is renamed, for example when a duplicate name is changed to <c>name(1)</c>. Use the final sheet name.
/// </remarks>
public sealed class WorkbookHyperlink : CellHyperlink {
    private const int MaxColumn = 16384;
    private const int MaxRow = 1048576;

    private static readonly Regex AddressRegex = new(
        @"^\$?(?<c1>[A-Za-z]{1,3})\$?(?<r1>[0-9]{1,7})(:\$?(?<c2>[A-Za-z]{1,3})\$?(?<r2>[0-9]{1,7}))?\z",
        RegexOptions.CultureInvariant,
        TimeSpan.FromSeconds(1)
    );

    /// <summary>
    /// Initializes a new instance of the <see cref="WorkbookHyperlink"/> class.
    /// </summary>
    /// <param name="sheetName">The target worksheet name.</param>
    /// <param name="cellAddress">The target cell or cell range in A1 notation, for example <c>B2</c> or <c>A1:C3</c>.</param>
    /// <param name="tooltip">The tooltip text, or <see langword="null"/> for no tooltip.</param>
    /// <exception cref="ArgumentNullException"><paramref name="sheetName"/> or <paramref name="cellAddress"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">
    /// <paramref name="sheetName"/> is blank, or <paramref name="cellAddress"/> is not a valid cell or cell range.
    /// </exception>
    public WorkbookHyperlink(string sheetName, string cellAddress = "A1", string? tooltip = null)
        : base(tooltip) {
        ArgumentNullException.ThrowIfNull(sheetName);
        ArgumentNullException.ThrowIfNull(cellAddress);

        if (string.IsNullOrWhiteSpace(sheetName)) {
            throw new ArgumentException("The sheet name cannot be empty or whitespace.", nameof(sheetName));
        }

        if (!TryNormalizeAddress(cellAddress, out string? normalized, out string? error)) {
            throw new ArgumentException(error, nameof(cellAddress));
        }

        SheetName = sheetName;
        CellAddress = normalized;
        Reference = $"'{sheetName.Replace("'", "''")}'!{normalized}";
    }

    /// <summary>
    /// Gets the target worksheet name exactly as it was passed to the constructor.
    /// </summary>
    /// <value>
    /// The worksheet name.
    /// </value>
    public string SheetName { get; }

    /// <summary>
    /// Gets the target cell or cell range in upper case. A <c>$</c> sign in the input is kept.
    /// </summary>
    /// <value>
    /// The cell address, for example <c>B2</c> or <c>A1:C3</c>.
    /// </value>
    public string CellAddress { get; }

    /// <summary>
    /// Gets the target reference with the worksheet name quoted, for example <c>'dbo.Orders'!A1</c>.
    /// </summary>
    /// <value>
    /// The quoted reference. A single quote in the worksheet name is doubled.
    /// </value>
    public string Reference { get; }

    internal static bool TryValidate(string? sheetName, string? cellAddress, out string? error) {
        if (sheetName is null) {
            error = "The sheet name cannot be null.";
            return false;
        }

        if (string.IsNullOrWhiteSpace(sheetName)) {
            error = "The sheet name cannot be empty or whitespace.";
            return false;
        }

        if (cellAddress is null) {
            error = "The cell address cannot be null.";
            return false;
        }

        return TryNormalizeAddress(cellAddress, out _, out error);
    }

    private static bool TryNormalizeAddress(
        string cellAddress,
        [NotNullWhen(true)] out string? normalized,
        [NotNullWhen(false)] out string? error
    ) {
        normalized = null;
        Match match = AddressRegex.Match(cellAddress);

        if (!match.Success
            || !IsValidCoordinate(match.Groups["c1"].Value, match.Groups["r1"].Value)
            || (match.Groups["c2"].Success && !IsValidCoordinate(match.Groups["c2"].Value, match.Groups["r2"].Value))
        ) {
            error = $"The cell address '{cellAddress}' is not a valid cell or cell range such as 'B2' or 'A1:C3'.";
            return false;
        }

        normalized = cellAddress.ToUpperInvariant();
        error = null;
        return true;
    }

    private static bool IsValidCoordinate(string column, string row) {
        int columnNumber = 0;

        foreach (char c in column.ToUpperInvariant()) {
            columnNumber = (columnNumber * 26) + (c - 'A' + 1);
        }

        int rowNumber = int.Parse(row, NumberStyles.None, CultureInfo.InvariantCulture);
        return columnNumber <= MaxColumn && rowNumber >= 1 && rowNumber <= MaxRow;
    }
}
