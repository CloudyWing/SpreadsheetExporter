using System.Drawing;
using System.IO.Compression;
using System.Xml.Linq;
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererFormulaEvaluationTests {
    private static readonly ExcelRendererOptions EvaluateOptions = new() { EvaluateFormulas = true };
    private static readonly Cell[] BasicCells = [
        CreateValueCell(0, 0, 10),
        CreateValueCell(0, 1, 20),
        CreateFormulaCell(0, 2, "=SUM(A1:A2)"),
        CreateFormulaCell(0, 3, "=A1*2")
    ];
    private static readonly Cell[] MixedCells = [
        CreateValueCell(0, 0, 10),
        CreateValueCell(0, 1, 20),
        CreateValueCell(1, 0, "x"),
        CreateFormulaCell(0, 2, "=SUM(A1:A2)"),
        CreateFormulaCell(0, 3, "=SUMIFS(A1:A2,A1:A2,\">5\")"),
        CreateFormulaCell(0, 4, "=AVERAGEIFS(A1:A2,A1:A2,\">5\")"),
        CreateFormulaCell(0, 5, "=INDIRECT(\"A1\")"),
        CreateFormulaCell(0, 6, "=1/0")
    ];

    [Test]
    public void Render_EvaluateFormulasEnabled_ShouldWriteCachedValues(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        byte[] bytes = Render(EvaluateOptions, useStream, rewriteNormalFont);

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadCachedValue(bytes, "A3"), Is.EqualTo("30"));
            Assert.That(ReadCachedValue(bytes, "A4"), Is.EqualTo("20"));
        }
    }

    [Test]
    public void Render_EvaluateFormulasEnabled_ShouldSetFullCalcOnLoad(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        byte[] bytes = Render(EvaluateOptions, useStream, rewriteNormalFont);

        Assert.That(IsFullCalcOnLoad(bytes), Is.True);
    }

    [Test]
    public void Render_EvaluateFormulasEnabledWithDefaultFont_ShouldKeepNormalFont([Values] bool useStream) {
        byte[] bytes = Render(EvaluateOptions, useStream, rewriteNormalFont: true);

        (string? name, double size) = ExcelRendererDefaultFontTests.ReadNormalFont(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(name, Is.EqualTo("Arial"));
            Assert.That(size, Is.EqualTo(14));
            Assert.That(ReadCachedValue(bytes, "A3"), Is.EqualTo("30"));
            Assert.That(ReadCachedValue(bytes, "A4"), Is.EqualTo("20"));
            Assert.That(IsFullCalcOnLoad(bytes), Is.True);
        }
    }

    [Test]
    public void Render_EvaluateFormulasDisabled_ShouldNotWriteCachedValues(
        [Values] bool useStream, [Values] bool rewriteNormalFont, [Values] bool useParameterlessConstructor
    ) {
        ExcelRenderer renderer = useParameterlessConstructor
            ? new ExcelRenderer()
            : new ExcelRenderer(new ExcelRendererOptions());

        byte[] bytes = Render(renderer, useStream, rewriteNormalFont);

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadFormula(bytes, "A3"), Is.EqualTo("SUM(A1:A2)"));
            Assert.That(ReadCachedValue(bytes, "A3"), Is.Null);
            Assert.That(ReadCachedValue(bytes, "A4"), Is.Null);
            Assert.That(ReadFullCalcOnLoadAttribute(bytes), Is.Null);
        }
    }

    [Test]
    public void Constructor_NullOptions_ShouldThrowArgumentNullException() {
        ArgumentNullException? exception = Assert.Throws<ArgumentNullException>(() => new ExcelRenderer(null!));

        Assert.That(exception!.ParamName, Is.EqualTo("options"));
    }

    [Test]
    public void ExcelRendererOptions_Default_ShouldDisableFormulaEvaluation() {
        Assert.That(ExcelRendererOptions.Default.EvaluateFormulas, Is.False);
    }

    [Test]
    public void Render_EvaluateFormulasEnabledWithUnsupportedFunctions_ShouldCompleteAndWriteSupportedValues(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        byte[] bytes = null!;

        Assert.DoesNotThrow(
            () => bytes = Render(new ExcelRenderer(EvaluateOptions), useStream, rewriteNormalFont, MixedCells)
        );

        using (Assert.EnterMultipleScope()) {
            Assert.DoesNotThrow(() => new XLWorkbook(new MemoryStream(bytes)).Dispose());
            Assert.That(ReadCachedValue(bytes, "A3"), Is.EqualTo("30"));
            Assert.That(ReadCachedValue(bytes, "A4"), Is.EqualTo("30"));
            Assert.That(ReadFormula(bytes, "A5"), Is.EqualTo("AVERAGEIFS(A1:A2,A1:A2,\">5\")"));
            Assert.That(ReadFormula(bytes, "A6"), Is.EqualTo("INDIRECT(\"A1\")"));
            Assert.That(ReadFormula(bytes, "A7"), Is.EqualTo("1/0"));
        }
    }

    [Test]
    public void Render_EvaluateFormulasEnabledWithUnsupportedFunctions_ShouldCacheErrorValues(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        byte[] bytes = Render(new ExcelRenderer(EvaluateOptions), useStream, rewriteNormalFont, MixedCells);

        // ClosedXML 0.105.1 不支援 AVERAGEIFS 與 INDIRECT，兩者都快取為 #NAME?；使用者文件依此描述，升級 ClosedXML 後須重新確認
        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadCellType(bytes, "A5"), Is.EqualTo("e"));
            Assert.That(ReadCachedValue(bytes, "A5"), Is.EqualTo("#NAME?"));
            Assert.That(ReadCellType(bytes, "A6"), Is.EqualTo("e"));
            Assert.That(ReadCachedValue(bytes, "A6"), Is.EqualTo("#NAME?"));
            Assert.That(ReadCellType(bytes, "A7"), Is.EqualTo("e"));
            Assert.That(ReadCachedValue(bytes, "A7"), Is.EqualTo("#DIV/0!"));
            Assert.That(IsFullCalcOnLoad(bytes), Is.True);
        }
    }

    private static byte[] Render(ExcelRendererOptions options, bool useStream, bool rewriteNormalFont) {
        return Render(new ExcelRenderer(options), useStream, rewriteNormalFont);
    }

    private static byte[] Render(
        ExcelRenderer renderer, bool useStream, bool rewriteNormalFont, IReadOnlyList<Cell>? cells = null
    ) {
        SpreadsheetDocument document = new(renderer) {
            DefaultFont = rewriteNormalFont ? new CellFont("Arial", 14) : null
        };

        SheetDefinition sheet = document.CreateSheet("Main");
        sheet.AddTemplate(new TestTemplate(cells ?? BasicCells));

        if (!useStream) {
            return document.Export();
        }

        using MemoryStream stream = new();
        document.Export(stream);
        return stream.ToArray();
    }

    private static Cell CreateValueCell(int column, int row, object value) {
        return new Cell {
            Point = new Point(column, row),
            ValueGenerator = (_, _) => value
        };
    }

    private static Cell CreateFormulaCell(int column, int row, string formula) {
        return new Cell {
            Point = new Point(column, row),
            FormulaGenerator = (_, _) => formula
        };
    }

    private static XDocument ReadEntry(byte[] bytes, string entryName) {
        using ZipArchive archive = new(new MemoryStream(bytes));
        using Stream stream = archive.GetEntry(entryName)!.Open();
        return XDocument.Load(stream);
    }

    private static XElement ReadCell(byte[] bytes, string address) {
        XElement worksheet = ReadEntry(bytes, "xl/worksheets/sheet1.xml").Root!;

        return worksheet.Descendants(worksheet.Name.Namespace + "c")
            .Single(x => (string?)x.Attribute("r") == address);
    }

    private static string? ReadCachedValue(byte[] bytes, string address) {
        XElement cell = ReadCell(bytes, address);

        return (string?)cell.Element(cell.Name.Namespace + "v");
    }

    private static string? ReadCellType(byte[] bytes, string address) {
        return (string?)ReadCell(bytes, address).Attribute("t");
    }

    private static string? ReadFormula(byte[] bytes, string address) {
        XElement cell = ReadCell(bytes, address);

        return (string?)cell.Element(cell.Name.Namespace + "f");
    }

    private static string? ReadFullCalcOnLoadAttribute(byte[] bytes) {
        XElement workbook = ReadEntry(bytes, "xl/workbook.xml").Root!;

        return (string?)workbook.Element(workbook.Name.Namespace + "calcPr")?.Attribute("fullCalcOnLoad");
    }

    private static bool IsFullCalcOnLoad(byte[] bytes) {
        return ReadFullCalcOnLoadAttribute(bytes) is "1" or "true";
    }

    private sealed class TestTemplate : ISheetTemplate {
        private readonly IReadOnlyList<Cell> cells;

        public TestTemplate(IReadOnlyList<Cell> cells) {
            this.cells = cells;
        }

        public int ColumnSpan => cells.Max(x => x.Point.X + x.Size.Width);

        public int RowSpan => cells.Max(x => x.Point.Y + x.Size.Height);

        public TemplateLayout GetLayout() {
            return new TemplateLayout([.. cells], RowSpan, new Dictionary<int, double?>());
        }
    }
}
