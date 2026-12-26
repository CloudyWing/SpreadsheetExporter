using System.Drawing;
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.Grid;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererStyleReuseTests {
    private static readonly CellStyle BaseStyle = new(
        HorizontalAlignment.Left,
        VerticalAlignment.Middle,
        HasBorder: true,
        WrapText: false,
        Color.Yellow,
        new CellFont("Arial", 11, Color.Blue, FontStyles.Bold),
        "0.00",
        IsLocked: true
    );

    private static IEnumerable<TestCaseData> SinglePropertyDifferences() {
        yield return CreateDifference(
            nameof(CellStyle.HorizontalAlignment),
            BaseStyle with { HorizontalAlignment = HorizontalAlignment.Right },
            style => style.Alignment.Horizontal,
            XLAlignmentHorizontalValues.Left,
            XLAlignmentHorizontalValues.Right
        );
        yield return CreateDifference(
            nameof(CellStyle.VerticalAlignment),
            BaseStyle with { VerticalAlignment = VerticalAlignment.Bottom },
            style => style.Alignment.Vertical,
            XLAlignmentVerticalValues.Center,
            XLAlignmentVerticalValues.Bottom
        );
        yield return CreateDifference(
            nameof(CellStyle.WrapText),
            BaseStyle with { WrapText = true },
            style => style.Alignment.WrapText,
            false,
            true
        );
        yield return CreateDifference(
            nameof(CellStyle.IsLocked),
            BaseStyle with { IsLocked = false },
            style => style.Protection.Locked,
            true,
            false
        );
        yield return CreateDifference(
            nameof(CellStyle.BackgroundColor),
            BaseStyle with { BackgroundColor = Color.Red },
            style => style.Fill.BackgroundColor.Color.ToArgb(),
            Color.Yellow.ToArgb(),
            Color.Red.ToArgb()
        );
        yield return CreateDifference(
            nameof(CellStyle.DataFormat),
            BaseStyle with { DataFormat = "0.000" },
            style => style.NumberFormat.Format,
            "0.00",
            "0.000"
        );
        yield return CreateDifference(
            "FontName",
            BaseStyle with { Font = BaseStyle.Font with { Name = "Consolas" } },
            style => style.Font.FontName,
            "Arial",
            "Consolas"
        );
        yield return CreateDifference(
            "FontSize",
            BaseStyle with { Font = BaseStyle.Font with { Size = 14 } },
            style => style.Font.FontSize,
            11d,
            14d
        );
        yield return CreateDifference(
            "FontColor",
            BaseStyle with { Font = BaseStyle.Font with { Color = Color.Green } },
            style => style.Font.FontColor.Color.ToArgb(),
            Color.Blue.ToArgb(),
            Color.Green.ToArgb()
        );
        yield return CreateDifference(
            "FontStyle",
            BaseStyle with { Font = BaseStyle.Font with { Style = FontStyles.Italic } },
            style => (style.Font.Bold, style.Font.Italic),
            (true, false),
            (false, true)
        );
        yield return CreateDifference(
            nameof(CellStyle.HasBorder),
            BaseStyle with { HasBorder = false },
            style => GetBorderSides(style.Border),
            CreateSides(XLBorderStyleValues.Thin),
            CreateSides(XLBorderStyleValues.None)
        );
        yield return CreateDifference(
            nameof(CellStyle.BorderStyle),
            BaseStyle with { BorderStyle = BorderLineStyle.Double },
            style => GetBorderSides(style.Border),
            CreateSides(XLBorderStyleValues.Thin),
            CreateSides(XLBorderStyleValues.Double)
        );
        yield return CreateDifference(
            nameof(CellStyle.TopBorderStyle),
            BaseStyle with { TopBorderStyle = BorderLineStyle.Thick },
            style => GetBorderSides(style.Border),
            CreateSides(XLBorderStyleValues.Thin),
            CreateSides(XLBorderStyleValues.Thin) with { Top = XLBorderStyleValues.Thick }
        );
        yield return CreateDifference(
            nameof(CellStyle.BottomBorderStyle),
            BaseStyle with { BottomBorderStyle = BorderLineStyle.Thick },
            style => GetBorderSides(style.Border),
            CreateSides(XLBorderStyleValues.Thin),
            CreateSides(XLBorderStyleValues.Thin) with { Bottom = XLBorderStyleValues.Thick }
        );
        yield return CreateDifference(
            nameof(CellStyle.LeftBorderStyle),
            BaseStyle with { LeftBorderStyle = BorderLineStyle.None },
            style => GetBorderSides(style.Border),
            CreateSides(XLBorderStyleValues.Thin),
            CreateSides(XLBorderStyleValues.Thin) with { Left = XLBorderStyleValues.None }
        );
        yield return CreateDifference(
            nameof(CellStyle.RightBorderStyle),
            BaseStyle with { RightBorderStyle = BorderLineStyle.None },
            style => GetBorderSides(style.Border),
            CreateSides(XLBorderStyleValues.Thin),
            CreateSides(XLBorderStyleValues.Thin) with { Right = XLBorderStyleValues.None }
        );
        yield return CreateDifference(
            nameof(CellStyle.BorderColor),
            BaseStyle with { BorderColor = Color.Red },
            style => style.Border.TopBorderColor.ColorType == XLColorType.Color
                ? style.Border.TopBorderColor.Color.ToArgb()
                : 0,
            Color.Black.ToArgb(),
            Color.Red.ToArgb()
        );
    }

    [TestCaseSource(nameof(SinglePropertyDifferences))]
    public void Export_AdjacentCellsDifferInOneProperty_ShouldKeepEachStyle(
        CellStyle otherStyle, Func<IXLStyle, object> readValue, object expectedBase, object expectedOther
    ) {
        GridTemplate template = new GridTemplate()
            .CreateRow()
            .CreateCell(1, cellStyle: BaseStyle)
            .CreateCell(2, cellStyle: otherStyle)
            .CreateCell(3, cellStyle: BaseStyle)
            .CreateCell(4, cellStyle: otherStyle);

        using XLWorkbook workbook = Export(template);
        object[] actual = [.. Enumerable.Range(1, 4).Select(x => readValue(workbook.Worksheet(1).Cell(1, x).Style))];

        Assert.That(actual, Is.EqualTo(new[] { expectedBase, expectedOther, expectedBase, expectedOther }));
    }

    [Test]
    public void Export_SameStyleWithDifferentValueTypes_ShouldKeepAutomaticFormatOfEachValue() {
        CellStyle style = new(HasBorder: true);
        DateTime date = new(2026, 1, 2);
        DateTime dateTime = new(2026, 1, 2, 3, 4, 5);
        GridTemplate template = new GridTemplate()
            .CreateRow()
            .CreateCell("text", cellStyle: style)
            .CreateCell(date, cellStyle: style)
            .CreateCell(dateTime, cellStyle: style)
            .CreateRow()
            .CreateCell("text", cellStyle: style)
            .CreateCell(date, cellStyle: style)
            .CreateCell(dateTime, cellStyle: style);

        using XLWorkbook workbook = Export(template);
        IXLWorksheet worksheet = workbook.Worksheet(1);

        using (Assert.EnterMultipleScope()) {
            for (int row = 1; row <= 2; row++) {
                Assert.That(worksheet.Cell(row, 1).Style.NumberFormat.NumberFormatId, Is.Zero, $"text {row}");
                Assert.That(worksheet.Cell(row, 2).Style.NumberFormat.NumberFormatId, Is.EqualTo(14), $"date {row}");
                Assert.That(worksheet.Cell(row, 3).Style.NumberFormat.NumberFormatId, Is.EqualTo(22), $"time {row}");
                Assert.That(
                    GetBorderSides(worksheet.Cell(row, 2).Style.Border),
                    Is.EqualTo(CreateSides(XLBorderStyleValues.Thin)),
                    $"border {row}"
                );
            }
        }
    }

    [Test]
    public void Export_SameStyleAcrossSheets_ShouldApplyStyleOnEverySheet() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        CellStyle otherStyle = BaseStyle with { BackgroundColor = Color.Red };
        document.CreateSheet("First").AddTemplate(
            new GridTemplate().CreateRow().CreateCell(1, cellStyle: BaseStyle).CreateCell(2, cellStyle: otherStyle)
        );
        document.CreateSheet("Second").AddTemplate(
            new GridTemplate().CreateRow().CreateCell(1, cellStyle: otherStyle).CreateCell(2, cellStyle: BaseStyle)
        );

        using XLWorkbook workbook = new(new MemoryStream(document.Export()));
        IXLStyle first = workbook.Worksheet(1).Cell("A1").Style;
        IXLStyle second = workbook.Worksheet(2).Cell("B1").Style;

        using (Assert.EnterMultipleScope()) {
            Assert.That(second, Is.EqualTo(first));
            Assert.That(second.Fill.BackgroundColor.Color.ToArgb(), Is.EqualTo(Color.Yellow.ToArgb()));
            Assert.That(second.Font.FontName, Is.EqualTo("Arial"));
            Assert.That(GetBorderSides(second.Border), Is.EqualTo(CreateSides(XLBorderStyleValues.Thin)));
            Assert.That(
                workbook.Worksheet(2).Cell("A1").Style.Fill.BackgroundColor.Color.ToArgb(),
                Is.EqualTo(Color.Red.ToArgb())
            );
        }
    }

    [Test]
    public void Export_SingleAndMergedCellsShareSideBorder_ShouldDrawOnlyRequestedEdge() {
        CellStyle style = new() { BottomBorderStyle = BorderLineStyle.Medium };

        using XLWorkbook workbook = ExportSingleMergedSingle(style);

        BorderSides none = CreateSides(XLBorderStyleValues.None);
        BorderSides bottom = none with { Bottom = XLBorderStyleValues.Medium };
        AssertBorders(workbook.Worksheet(1), bottom, [none, none, bottom, bottom], bottom);
    }

    [Test]
    public void Export_SingleAndMergedCellsShareOutsideBorder_ShouldDrawEachOutline() {
        CellStyle style = new(HasBorder: true);

        using XLWorkbook workbook = ExportSingleMergedSingle(style);

        BorderSides none = CreateSides(XLBorderStyleValues.None);
        BorderSides all = CreateSides(XLBorderStyleValues.Thin);
        XLBorderStyleValues thin = XLBorderStyleValues.Thin;
        AssertBorders(
            workbook.Worksheet(1),
            all,
            [
                none with { Top = thin, Left = thin },
                none with { Top = thin, Right = thin },
                none with { Bottom = thin, Left = thin },
                none with { Bottom = thin, Right = thin }
            ],
            all
        );
    }

    [Test]
    public void Export_HyperlinkAndPlainCellsShareStyle_ShouldNotApplyLinkAppearance() {
        CellStyle style = new(HasBorder: true);
        GridTemplate template = new GridTemplate()
            .CreateRow()
            .CreateCell(
                cell => {
                    cell.ValueGenerator = (_, _) => "link";
                    cell.HyperlinkGenerator = (_, _) => new ExternalHyperlink("https://example.com/");
                },
                cellStyle: style
            )
            .CreateCell("plain", cellStyle: style);

        using XLWorkbook workbook = Export(template);
        IXLWorksheet worksheet = workbook.Worksheet(1);

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("A1").HasHyperlink, Is.True);
            Assert.That(worksheet.Cell("B1").HasHyperlink, Is.False);

            foreach (string address in new[] { "A1", "B1" }) {
                IXLStyle actual = worksheet.Cell(address).Style;
                Assert.That(actual.Font.Underline, Is.EqualTo(XLFontUnderlineValues.None), address);
                Assert.That(actual.Font.FontColor, Is.EqualTo(worksheet.Style.Font.FontColor), address);
                Assert.That(GetBorderSides(actual.Border), Is.EqualTo(CreateSides(XLBorderStyleValues.Thin)), address);
            }
        }
    }

    [Test]
    public void Export_SamePointIsWrittenTwice_ShouldNotLeakEarlierStyleToOtherCells() {
        CellStyle bold = new(Font: new CellFont(Style: FontStyles.Bold));
        CellStyle italic = new(Font: new CellFont(Style: FontStyles.Italic));
        CellsTemplate template = new([
            CreateCell(0, bold),
            CreateCell(0, italic),
            CreateCell(1, italic),
            CreateCell(2, bold)
        ]);

        using XLWorkbook workbook = Export(template);
        IXLWorksheet worksheet = workbook.Worksheet(1);
        (bool, bool)[] actual = [
            .. Enumerable.Range(1, 3)
                .Select(x => worksheet.Cell(1, x).Style.Font)
                .Select(x => (x.Bold, x.Italic))
        ];

        Assert.That(actual, Is.EqualTo(new[] { (true, true), (false, true), (true, false) }));
    }

    private static TestCaseData CreateDifference(
        string name,
        CellStyle otherStyle,
        Func<IXLStyle, object> readValue,
        object expectedBase,
        object expectedOther
    ) {
        return new TestCaseData(otherStyle, readValue, expectedBase, expectedOther).SetArgDisplayNames(name);
    }

    private static Cell CreateCell(int column, CellStyle style) {
        return new Cell {
            Point = new Point(column, 0),
            ValueGenerator = (_, _) => "x",
            CellStyleGenerator = (_, _) => style
        };
    }

    private static XLWorkbook ExportSingleMergedSingle(CellStyle style) {
        return Export(
            new GridTemplate()
                .CreateRow()
                .CreateCell("single", cellStyle: style)
                .CreateCell("merged", 2, 2, style)
                .CreateCell("single", cellStyle: style)
        );
    }

    private static XLWorkbook Export(ISheetTemplate template) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Styles").AddTemplate(template);
        return new XLWorkbook(new MemoryStream(document.Export()));
    }

    private static void AssertBorders(
        IXLWorksheet worksheet, BorderSides first, BorderSides[] merged, BorderSides last
    ) {
        BorderSides[] actualMerged = [
            .. new[] { "B1", "C1", "B2", "C2" }.Select(x => GetBorderSides(worksheet.Cell(x).Style.Border))
        ];

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetBorderSides(worksheet.Cell("A1").Style.Border), Is.EqualTo(first));
            Assert.That(actualMerged, Is.EqualTo(merged));
            Assert.That(GetBorderSides(worksheet.Cell("D1").Style.Border), Is.EqualTo(last));
        }
    }

    private static BorderSides GetBorderSides(IXLBorder border) {
        return new BorderSides(border.TopBorder, border.BottomBorder, border.LeftBorder, border.RightBorder);
    }

    private static BorderSides CreateSides(XLBorderStyleValues value) {
        return new BorderSides(value, value, value, value);
    }

    private sealed record BorderSides(
        XLBorderStyleValues Top, XLBorderStyleValues Bottom, XLBorderStyleValues Left, XLBorderStyleValues Right
    );

    private sealed class CellsTemplate : ISheetTemplate {
        private readonly IReadOnlyList<Cell> cells;

        public CellsTemplate(IReadOnlyList<Cell> cells) {
            this.cells = cells;
        }

        public int ColumnSpan => cells.Max(x => x.Point.X + x.Size.Width);

        public int RowSpan => cells.Max(x => x.Point.Y + x.Size.Height);

        public TemplateLayout GetLayout() {
            return new TemplateLayout(cells, RowSpan, new Dictionary<int, double?>());
        }
    }
}
