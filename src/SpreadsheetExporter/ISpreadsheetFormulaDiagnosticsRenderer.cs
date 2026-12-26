using System;
using System.Collections.Generic;
using System.IO;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Defines an optional renderer contract that reports formula diagnostics while rendering.
/// </summary>
/// <remarks>
/// <para>
/// <see cref="SpreadsheetDocument"/> calls this contract instead of
/// <see cref="ISpreadsheetRenderer.Render(IEnumerable{SheetLayout})"/> or
/// <see cref="ISpreadsheetStreamRenderer"/> when <see cref="SpreadsheetDocument.IsFormulaDiagnosticsEnabled"/>
/// is <see langword="true"/>.
/// </para>
/// <para>
/// A renderer that derives from another renderer and re-implements
/// <see cref="ISpreadsheetRenderer.Render(IEnumerable{SheetLayout})"/> to process the output must re-implement
/// <see cref="RenderWithFormulaDiagnostics(IEnumerable{SheetLayout}, Stream)"/> as well.
/// </para>
/// </remarks>
public interface ISpreadsheetFormulaDiagnosticsRenderer : ISpreadsheetRenderer {
    /// <summary>
    /// Renders the specified sheet layouts, writes the result to the specified stream, and returns the formula
    /// diagnostics of the written spreadsheet.
    /// </summary>
    /// <param name="layouts">The collection of sheet layouts to render.</param>
    /// <param name="stream">
    /// The writable stream that receives the rendered spreadsheet. The stream is not closed and is not required to be
    /// readable or seekable.
    /// </param>
    /// <returns>
    /// A read-only list of the formula cells that have an error result or no result, ordered by worksheet, row, and
    /// column. The list is empty when there is no such cell.
    /// </returns>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="layouts"/> or <paramref name="stream"/> is <see langword="null"/>.
    /// </exception>
    /// <exception cref="ArgumentException"><paramref name="stream"/> is not writable.</exception>
    IReadOnlyList<FormulaDiagnostic> RenderWithFormulaDiagnostics(IEnumerable<SheetLayout> layouts, Stream stream);
}
