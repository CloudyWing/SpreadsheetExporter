using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using CloudyWing.SpreadsheetExporter.Util;

namespace CloudyWing.SpreadsheetExporter.Templates;

/// <summary>
/// Represents the computed cell layout produced by a template, ready for rendering.
/// </summary>
/// <param name="cells">The cells.</param>
/// <param name="rowSpan">The row span.</param>
/// <param name="rowHeights">The row heights.</param>
public class TemplateLayout(
    IEnumerable<Cell> cells, int rowSpan, IReadOnlyDictionary<int, double?> rowHeights
) {
    /// <summary>
    /// Gets the cells.
    /// </summary>
    /// <value>
    /// The cells.
    /// </value>
    public IReadOnlyList<Cell> Cells { get; } = cells.AsReadOnly();

    /// <summary>
    /// Gets the row span.
    /// </summary>
    /// <value>
    /// The row span.
    /// </value>
    public int RowSpan { get; } = rowSpan;

    /// <summary>
    /// Gets the height of rows.
    /// </summary>
    /// <value>
    /// The height of rows.
    /// </value>
    public IReadOnlyDictionary<int, double?> RowHeights { get; } = rowHeights.AsReadOnly();

    /// <summary>
    /// Gets the outline level of rows.
    /// </summary>
    /// <value>
    /// The outline levels keyed by zero-based row index. Each level is between 0 and 7,
    /// where 0 means the row is not grouped.
    /// Default is empty.
    /// </value>
    /// <exception cref="ArgumentNullException">The value is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentOutOfRangeException">
    /// A row index is negative, or a level is not between 0 and 7.
    /// </exception>
    public IReadOnlyDictionary<int, int> RowOutlineLevels {
        get;
        init => field = CopyRowOutlineLevels(value);
    } = ReadOnlyDictionary<int, int>.Empty;

    internal static TemplateLayout Create(IEnumerable<ISheetTemplate> templates) {
        List<ISheetTemplate> templatesList = templates.ToList();

        if (templatesList.Count == 1) {
            return templatesList.Single().GetLayout();
        }

        return CombineCore(templatesList.Select(x => x.GetLayout()));
    }

    /// <summary>
    /// Stacks the specified template layouts vertically. A single layout is returned as-is.
    /// </summary>
    internal static TemplateLayout Combine(IReadOnlyList<TemplateLayout> layouts) {
        return layouts.Count == 1 ? layouts[0] : CombineCore(layouts);
    }

    private static TemplateLayout CombineCore(IEnumerable<TemplateLayout> layouts) {
        List<Cell> cells = [];
        Dictionary<int, double?> rowHeights = [];
        Dictionary<int, int> rowOutlineLevels = [];
        int rowSpan = 0;
        int rowIndex = 0;

        foreach (TemplateLayout layout in layouts) {
            foreach (KeyValuePair<int, double?> pair in layout.RowHeights) {
                rowHeights[rowIndex + pair.Key] = pair.Value;
            }

            foreach (KeyValuePair<int, int> pair in layout.RowOutlineLevels) {
                rowOutlineLevels[rowIndex + pair.Key] = pair.Value;
            }

            foreach (Cell cell in layout.Cells) {
                Cell fixedCell = cell.ShallowCopy();
                fixedCell.Point = new Point {
                    X = cell.Point.X,
                    Y = cell.Point.Y + rowIndex
                };

                Debug.Assert(fixedCell.Point.Y == cell.Point.Y + rowIndex);

                cells.Add(fixedCell);
            }

            rowIndex += layout.RowSpan;
            rowSpan += layout.RowSpan;
        }

        return new TemplateLayout(cells, rowSpan, rowHeights) {
            RowOutlineLevels = rowOutlineLevels
        };
    }

    private static ReadOnlyDictionary<int, int> CopyRowOutlineLevels(IReadOnlyDictionary<int, int> levels) {
        ArgumentNullException.ThrowIfNull(levels, nameof(RowOutlineLevels));

        Dictionary<int, int> copy = [];
        foreach (KeyValuePair<int, int> pair in levels) {
            if (pair.Key < 0) {
                throw new ArgumentOutOfRangeException(
                    nameof(RowOutlineLevels), pair.Key, "Row index must not be negative."
                );
            }

            if (pair.Value is < 0 or > ExcelWorksheetLimits.MaxOutlineLevel) {
                throw new ArgumentOutOfRangeException(
                    nameof(RowOutlineLevels),
                    pair.Value,
                    $"Outline level of row {pair.Key} must be between 0 and {ExcelWorksheetLimits.MaxOutlineLevel}."
                );
            }

            copy[pair.Key] = pair.Value;
        }

        return new ReadOnlyDictionary<int, int>(copy);
    }
}
