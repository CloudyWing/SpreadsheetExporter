namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents a formula cell that has an error result or no result in the rendered spreadsheet.
/// </summary>
/// <param name="SheetName">The name of the worksheet that contains the cell.</param>
/// <param name="Column">The zero-based column index of the cell on the worksheet.</param>
/// <param name="Row">The zero-based row index of the cell on the worksheet.</param>
/// <param name="Status">The reason the cell is reported.</param>
/// <param name="ErrorValue">
/// The error value, one of <c>#DIV/0!</c>, <c>#N/A</c>, <c>#NAME?</c>, <c>#NULL!</c>, <c>#NUM!</c>, <c>#REF!</c>,
/// and <c>#VALUE!</c>, when <paramref name="Status"/> is <see cref="FormulaDiagnosticStatus.ErrorResult"/>;
/// otherwise, <see langword="null"/>.
/// </param>
/// <remarks>
/// A diagnostic contains neither the formula text nor any calculated value.
/// </remarks>
public sealed record FormulaDiagnostic(
    string SheetName,
    int Column,
    int Row,
    FormulaDiagnosticStatus Status,
    string? ErrorValue
);
