namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Specifies why a formula cell is reported by a <see cref="FormulaDiagnostic"/>.
/// </summary>
/// <remarks>
/// Later versions may add values at the end of this enumeration, so callers must be able to handle unknown values.
/// </remarks>
public enum FormulaDiagnosticStatus {
    /// <summary>
    /// The formula was calculated and its result is an error value.
    /// </summary>
    ErrorResult,

    /// <summary>
    /// The formula cannot be parsed by the calculation engine. The cell keeps the formula without a result.
    /// </summary>
    UnparsableFormula,

    /// <summary>
    /// The formula has no result, for example because it is part of a circular reference or depends on a formula
    /// that cannot be parsed.
    /// </summary>
    NotCalculated,

    /// <summary>
    /// The renderer does not calculate formulas, so no formula has a result.
    /// </summary>
    EvaluationDisabled
}
