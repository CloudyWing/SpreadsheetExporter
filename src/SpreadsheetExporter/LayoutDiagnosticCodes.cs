namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Defines layout diagnostic codes produced by spreadsheet validation.
/// </summary>
public static class LayoutDiagnosticCodes {
    /// <summary>
    /// Indicates that a cell range has invalid coordinates or size.
    /// </summary>
    public const string InvalidCellRange = "SE-LAYOUT-001";

    /// <summary>
    /// Indicates that two cell ranges overlap.
    /// </summary>
    public const string OverlappingCellRange = "SE-LAYOUT-002";

    /// <summary>
    /// Indicates that a cell defines both a value and a formula.
    /// </summary>
    public const string ValueAndFormulaConflict = "SE-LAYOUT-003";

    /// <summary>
    /// Indicates that a row height or column width value is invalid.
    /// </summary>
    public const string InvalidDimension = "SE-LAYOUT-004";

    /// <summary>
    /// Indicates that a sheet name violates the Excel naming rules: it is blank, longer than 31 characters,
    /// contains any of the characters <c>[ ] : * ? / \</c>, or begins or ends with an apostrophe.
    /// </summary>
    public const string InvalidSheetName = "SE-LAYOUT-005";

    /// <summary>
    /// Indicates that a sheet name duplicates another sheet name in the same document.
    /// Sheet names are compared case-insensitively.
    /// </summary>
    public const string DuplicateSheetName = "SE-LAYOUT-006";

    /// <summary>
    /// Indicates that a workbook hyperlink targets a sheet that does not exist in the same document.
    /// Sheet names are compared case-insensitively.
    /// </summary>
    public const string HyperlinkTargetSheetNotFound = "SE-LAYOUT-007";

    /// <summary>
    /// Indicates that a sheet has more manual page breaks than a worksheet can hold. The limit is 1024.
    /// Exporting a document that contains such a sheet throws <see cref="Exceptions.SpreadsheetLayoutException"/>.
    /// </summary>
    public const string TooManyPageBreaks = "SE-LAYOUT-008";

    /// <summary>
    /// Indicates that an anchor hyperlink cannot be resolved. Either no cell in the document declares the anchor,
    /// or the declaring cell is outside the worksheet or on a sheet with a blank name.
    /// Exporting such a document throws <see cref="Exceptions.SpreadsheetLayoutException"/>.
    /// </summary>
    public const string AnchorNotFound = "SE-LAYOUT-009";

    /// <summary>
    /// Indicates that an anchor name is declared more than once in the document. Anchor names are compared
    /// case-sensitively. Exporting such a document throws <see cref="Exceptions.SpreadsheetLayoutException"/>.
    /// </summary>
    public const string DuplicateAnchor = "SE-LAYOUT-010";

    /// <summary>
    /// Indicates that the format code of a page header or footer is longer than 255 characters.
    /// Exporting a document that contains such a sheet throws <see cref="Exceptions.SpreadsheetLayoutException"/>.
    /// </summary>
    public const string HeaderFooterTooLong = "SE-LAYOUT-011";

    /// <summary>
    /// Indicates that the renderer does not support a feature used by the document.
    /// </summary>
    public const string UnsupportedRendererCapability = "SE-RENDERER-001";
}
