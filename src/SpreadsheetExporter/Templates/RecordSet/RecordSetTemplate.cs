using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

namespace CloudyWing.SpreadsheetExporter.Templates.RecordSet;

/// <summary>
/// The recordset template. Create cell information using set data source and data column.
/// </summary>
/// <seealso cref="ISheetTemplate" />
/// <typeparam name="T">The type of the record.</typeparam>
public class RecordSetTemplate<T> : ISheetTemplate, ITableTemplate, IColumnWidthProvider {
    private IEnumerable<T> dataSourceField;

    /// <summary>
    /// Initializes a new instance of the <see cref="RecordSetTemplate{T}"/> class.
    /// </summary>
    /// <param name="dataSource">The data source.</param>
    /// <exception cref="ArgumentNullException"><paramref name="dataSource"/> is <see langword="null"/>.</exception>
    public RecordSetTemplate(IEnumerable<T> dataSource) {
        ArgumentNullException.ThrowIfNull(dataSource);
        dataSourceField = dataSource;
    }

    internal RecordSetTemplate() : this([]) {
    }

    /// <summary>
    /// Gets or sets the data source.
    /// </summary>
    /// <value>The data source.</value>
    public IEnumerable<T> DataSource {
        get => dataSourceField;
        set {
            dataSourceField = value;
            CachedDataSource = null;
        }
    }

    private IReadOnlyList<T>? CachedDataSource {
        get {
            field ??= DataSource is IReadOnlyList<T> readOnlyList
                    ? readOnlyList
                    : DataSource.ToList().AsReadOnly();

            return field;
        }
        set;
    }

    /// <summary>
    /// Gets the columns.
    /// </summary>
    /// <value>The columns.</value>
    public RecordSetColumnCollection<T> Columns { get; } = new RecordSetColumnCollection<T>(null);

    /// <summary>
    /// Gets or sets the height of the header.
    /// </summary>
    /// <value>The height of the header.</value>
    public double? HeaderHeight { get; set; }

    /// <summary>
    /// Gets or sets the height of the record.
    /// </summary>
    /// <value>The height of the record.</value>
    public double? RecordHeight { get; set; }

    /// <summary>
    /// Gets or sets the selector that returns the outline level of each record row.
    /// </summary>
    /// <value>
    /// A function that returns a level between 0 and 7, where 0 means the row is not grouped,
    /// or <see langword="null"/> to group no rows. Header rows are never grouped. Default is <see langword="null"/>.
    /// </value>
    public Func<T, int>? RecordOutlineLevelSelector { get; set; }

    /// <summary>
    /// Gets or sets the selector that returns the anchor name of each record row.
    /// </summary>
    /// <value>
    /// A function whose result is assigned to <see cref="Cell.AnchorName"/> of the first cell of the record row,
    /// or <see langword="null"/> to declare no anchors. Default is <see langword="null"/>.
    /// </value>
    public Func<T, string?>? RecordAnchorNameSelector { get; set; }

    /// <summary>
    /// Gets the column span.
    /// </summary>
    /// <value>The column span.</value>
    public int ColumnSpan => Columns.ColumnSpan;

    /// <summary>
    /// Gets the row span.
    /// </summary>
    /// <value>The row span.</value>
    public int RowSpan => CachedDataSource!.Count + Columns.RowSpan;

    int ITableTemplate.HeaderRowSpan => Columns.RowSpan;

    private static IEnumerable<Cell> GetHeaderCells(RecordSetColumnCollection<T> columns) {
        foreach (RecordSetColumnBase<T> column in columns) {
            yield return new Cell {
                ValueGenerator = (cellIndex, rowIndex) => column.HeaderText,
                CellStyleGenerator = (cellIndex, rowIndex) => column.HeaderStyle,
                Point = column.Point,
                Size = new Size(column.ColumnSpan, column.RowSpan)
            };

            foreach (Cell childCell in GetHeaderCells(column.ChildColumns)) {
                yield return childCell;
            }
        }
    }

    private IEnumerable<Cell> GetRecordCells() {
        Point point = new(0, Columns.RowSpan);
        foreach (T record in CachedDataSource!) {
            // 錨點只標在該筆資料的第一個儲存格
            string? anchorName = RecordAnchorNameSelector?.Invoke(record);
            foreach (RecordSetColumnBase<T> column in Columns.LeafColumns) {
                Cell cell = new() {
                    AnchorName = point.X == 0 ? anchorName : null,
                    CellStyleGenerator = (cellIndex, rowIndex) => column.GetFieldStyle(new RecordContext<T>(cellIndex, rowIndex, record)),
                    Point = point,
                    Size = new Size(column.ColumnSpan, 1)
                };

                if (column.HasFieldFormula) {
                    cell.FormulaGenerator = (cellIndex, rowIndex) =>
                        column.GetFieldFormula(new RecordContext<T>(cellIndex, rowIndex, record));
                } else if (column.HasFieldValue) {
                    cell.ValueGenerator = (cellIndex, rowIndex) =>
                        column.GetFieldValue(new RecordContext<T>(cellIndex, rowIndex, record));
                }

                if (column.HasFieldDataValidation) {
                    cell.DataValidationGenerator = (cellIndex, rowIndex) =>
                        column.GetFieldDataValidation(new RecordContext<T>(cellIndex, rowIndex, record));
                }

                if (column.HasFieldHyperlink) {
                    cell.HyperlinkGenerator = (cellIndex, rowIndex) =>
                        column.GetFieldHyperlink(new RecordContext<T>(cellIndex, rowIndex, record));
                }

                yield return cell;
                point.X += column.ColumnSpan;
            }
            point = new Point(0, point.Y + 1);
        }
    }

    /// <inheritdoc/>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <see cref="RecordOutlineLevelSelector"/> returns a level that is not between 0 and 7.
    /// </exception>
    public TemplateLayout GetLayout() {
        Columns.CalculatePoints(Point.Empty);
        Dictionary<int, int> rowOutlineLevels = GetRowOutlineLevels();
        return new TemplateLayout(GetCells(), RowSpan, GetRowHeights()) {
            RowOutlineLevels = rowOutlineLevels
        };
    }

    private Dictionary<int, int> GetRowOutlineLevels() {
        Dictionary<int, int> levels = [];
        if (RecordOutlineLevelSelector is null) {
            return levels;
        }

        int recordIndex = 0;
        foreach (T record in CachedDataSource!) {
            int level = RecordOutlineLevelSelector(record);
            if (level is < 0 or > ExcelWorksheetLimits.MaxOutlineLevel) {
                throw new ArgumentOutOfRangeException(
                    nameof(RecordOutlineLevelSelector),
                    level,
                    $"Outline level of record {recordIndex} must be between 0 and "
                    + $"{ExcelWorksheetLimits.MaxOutlineLevel}."
                );
            }

            if (level > 0) {
                levels[Columns.RowSpan + recordIndex] = level;
            }

            recordIndex++;
        }

        return levels;
    }

    private IEnumerable<Cell> GetCells() {
        return GetHeaderCells(Columns).Concat(GetRecordCells());
    }

    IReadOnlyDictionary<int, double> IColumnWidthProvider.GetColumnWidths() {
        Dictionary<int, double> widths = [];
        int columnIndex = 0;
        foreach (RecordSetColumnBase<T> column in Columns.LeafColumns) {
            if (column.Width.HasValue) {
                widths[columnIndex] = column.Width.Value;
            }

            columnIndex += column.ColumnSpan;
        }

        return widths;
    }

    private Dictionary<int, double?> GetRowHeights() {
        Dictionary<int, double?> dic = [];
        int i;
        for (i = 0; i < Columns.RowSpan; i++) {
            dic[i] = HeaderHeight;
        }
        foreach (T _ in CachedDataSource!) {
            dic[i++] = RecordHeight;
        }
        return dic;
    }

}
