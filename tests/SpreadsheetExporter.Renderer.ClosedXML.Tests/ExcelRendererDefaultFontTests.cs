using System.Drawing;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererDefaultFontTests {
    private static readonly CellFont DefaultFont = new("Arial", 14);

    /// <summary>
    /// 除字型外，其餘樣式屬性與 ClosedXML 的原始預設樣式一致（垂直靠下、鎖定、無框線、無底色、無數字格式）。
    /// </summary>
    private static readonly CellStyle ClosedXmlDefaultLikeStyle = CellStyle.Empty with {
        VerticalAlignment = VerticalAlignment.Bottom,
        IsLocked = true
    };

    [Test]
    public void Render_DefaultFontSet_ShouldWriteDefaultFontToNormalStyle([Values] bool useStream) {
        byte[] bytes = Render(DefaultFont, useStream);

        (string? name, double size) = ReadNormalFont(bytes);
        (string? firstName, double firstSize) = ReadFirstFont(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(name, Is.EqualTo("Arial"));
            Assert.That(size, Is.EqualTo(14));
            Assert.That(firstName, Is.EqualTo("Arial"));
            Assert.That(firstSize, Is.EqualTo(14));
        }
    }

    [Test]
    public void Render_DefaultFontSet_ShouldOnlyChangeCellsWithoutExplicitFont([Values] bool useStream) {
        byte[] bytes = Render(DefaultFont, useStream);

        using XLWorkbook workbook = Load(bytes);
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("A1").Style.Font.FontName, Is.EqualTo("Calibri"));
            Assert.That(worksheet.Cell("A1").Style.Font.FontSize, Is.EqualTo(11));
            Assert.That(worksheet.Cell("B1").Style.Font.FontName, Is.EqualTo("Consolas"));
            Assert.That(worksheet.Cell("B1").Style.Font.FontSize, Is.EqualTo(9));
            Assert.That(worksheet.Cell("C1").Style.Font.FontName, Is.EqualTo("Arial"));
            Assert.That(worksheet.Cell("C1").Style.Font.FontSize, Is.EqualTo(14));
        }
    }

    [Test]
    public void Render_DefaultFontSetAndCalibriCellWithClosedXmlDefaultStyle_ShouldKeepCalibri11([Values] bool useStream) {
        byte[] bytes = Render(DefaultFont, useStream);

        using XLWorkbook workbook = Load(bytes);
        IXLCell cell = workbook.Worksheet("Main").Cell("D1");
        XElement cellFont = ReadCellFontElement(bytes, "D1");
        XNamespace ns = cellFont.Name.Namespace;

        using (Assert.EnterMultipleScope()) {
            Assert.That(cell.Style.Font.FontName, Is.EqualTo("Calibri"));
            Assert.That(cell.Style.Font.FontSize, Is.EqualTo(11));
            Assert.That(workbook.Worksheet("Main").Cell("C1").Style.Font.FontName, Is.EqualTo("Arial"));
            Assert.That((string?)cellFont.Element(ns + "name")?.Attribute("val"), Is.EqualTo("Calibri"));
            Assert.That(cellFont.Element(ns + "scheme"), Is.Null);
        }
    }

    [Test]
    public void Render_DefaultFontNotSet_ShouldKeepCalibriNormalStyle([Values] bool useStream) {
        byte[] bytes = Render(null, useStream);

        (string? name, double size) = ReadNormalFont(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(name, Is.EqualTo("Calibri"));
            Assert.That(size, Is.EqualTo(11));
        }
    }

    [Test]
    public void Render_DefaultFontCalibri11_ShouldKeepStylesSameAsNotSet([Values] bool useStream) {
        byte[] expected = Render(null, useStream);
        byte[] actual = Render(new CellFont("Calibri", 11), useStream);

        XDocument expectedStyles = ReadStyles(expected);
        XDocument actualStyles = ReadStyles(actual);
        XNamespace ns = actualStyles.Root!.Name.Namespace;

        using (Assert.EnterMultipleScope()) {
            Assert.That(XNode.DeepEquals(actualStyles, expectedStyles), Is.True);
            Assert.That(actualStyles.Root.Element(ns + "fonts")!.Elements(ns + "font").Count(),
                Is.EqualTo(expectedStyles.Root!.Element(ns + "fonts")!.Elements(ns + "font").Count())
            );
            Assert.That(ReadFirstFont(actual), Is.EqualTo(("Calibri", 11d)));
        }
    }

    [TestCase("Consolas", 0, "Consolas", 11d)]
    [TestCase(null, 16, "Calibri", 16d)]
    [TestCase("Calibri", 14, "Calibri", 14d)]
    [TestCase("calibri", 11, "Calibri", 11d)]
    public void Render_DefaultFontWithOnlyNameOrSize_ShouldRewriteOnlySpecifiedFields(
        string? name, short size, string expectedName, double expectedSize
    ) {
        foreach (bool useStream in new[] { false, true }) {
            byte[] bytes = Render(new CellFont(name, size), useStream);

            using (Assert.EnterMultipleScope()) {
                Assert.That(ReadFirstFont(bytes), Is.EqualTo((expectedName, expectedSize)), $"first font, useStream={useStream}");
                Assert.That(ReadNormalFont(bytes), Is.EqualTo((expectedName, expectedSize)), $"normal font, useStream={useStream}");
            }
        }
    }

    [Test]
    public void Render_DefaultFontEmpty_ShouldKeepCalibriNormalStyle([Values] bool useStream) {
        byte[] bytes = Render(CellFont.Empty, useStream);

        (string? name, double size) = ReadNormalFont(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(name, Is.EqualTo("Calibri"));
            Assert.That(size, Is.EqualTo(11));
        }
    }

    [Test]
    public void Render_DefaultFontWithStyle_ShouldKeepNormalFontNameAndSize([Values] bool useStream) {
        byte[] bytes = Render(new CellFont("Arial", 14, Color.Empty, FontStyles.Bold), useStream);

        (string? name, double size) = ReadNormalFont(bytes);
        using XLWorkbook workbook = Load(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(name, Is.EqualTo("Arial"));
            Assert.That(size, Is.EqualTo(14));
            Assert.That(workbook.Worksheet("Main").Cell("C1").Style.Font.Bold, Is.True);
        }
    }

    [Test]
    public void Render_DefaultFontSet_ShouldKeepExplicitColumnWidthAndDefaultRowHeight([Values] bool useStream) {
        byte[] expected = Render(null, useStream);
        byte[] actual = Render(DefaultFont, useStream);

        XElement expectedMain = ReadWorksheets(expected)[0];
        XElement actualMain = ReadWorksheets(actual)[0];

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadColumnWidth(actualMain, 1), Is.EqualTo(ReadColumnWidth(expectedMain, 1)));
            Assert.That(ReadDefaultRowHeights(actual), Is.EqualTo(ReadDefaultRowHeights(expected)));
        }
    }

    [Test]
    public void Render_DefaultFontSet_ShouldKeepFirstWorksheetAsSheet1([Values] bool useStream) {
        byte[] bytes = Render(DefaultFont, useStream);

        using ZipArchive archive = new(new MemoryStream(bytes));
        using Stream stream = archive.GetEntry("xl/workbook.xml")!.Open();
        XElement firstSheet = XDocument.Load(stream).Descendants()
            .First(x => x.Name.LocalName == "sheet");

        using (Assert.EnterMultipleScope()) {
            Assert.That(archive.GetEntry("xl/worksheets/sheet1.xml"), Is.Not.Null);
            Assert.That((string?)firstSheet.Attribute("sheetId"), Is.EqualTo("1"));
        }
    }

    [Test]
    public void Render_DefaultFontSetToWriteOnlyStream_ShouldWriteWorkbookAndKeepStreamOpen() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        SheetDefinition sheet = document.CreateSheet("Main");
        ExcelRenderer renderer = new();
        using WriteOnlyStream stream = new();

        renderer.Render([new SheetLayout(sheet, DefaultFont)], stream);

        (string? name, double size) = ReadNormalFont(stream.ToArray());
        using (Assert.EnterMultipleScope()) {
            Assert.That(stream.IsDisposed, Is.False);
            Assert.That(name, Is.EqualTo("Arial"));
            Assert.That(size, Is.EqualTo(14));
        }
    }

    private static byte[] Render(CellFont? defaultFont, bool useStream) {
        SpreadsheetDocument document = new(new ExcelRenderer()) {
            DefaultFont = defaultFont
        };

        SheetDefinition main = document.CreateSheet("Main");
        main.SetColumnWidth(0, 18);
        main.AddTemplate(new TestTemplate([
            CreateCell(0, 0, "Calibri", new CellFont("Calibri", 11)),
            CreateCell(1, 0, "Consolas", new CellFont("Consolas", 9)),
            CreateCell(2, 0, "Default", default),
            CreateCell(3, 0, "CalibriWithClosedXmlDefaultStyle", new CellFont("Calibri", 11), ClosedXmlDefaultLikeStyle)
        ]));
        SheetDefinition second = document.CreateSheet("Second");

        if (!useStream) {
            return document.Export();
        }

        ExcelRenderer renderer = new();
        using MemoryStream stream = new();
        renderer.Render([new SheetLayout(main, defaultFont), new SheetLayout(second, defaultFont)], stream);
        return stream.ToArray();
    }

    private static Cell CreateCell(int column, int row, object value, CellFont font, CellStyle? style = null) {
        return new Cell {
            Point = new Point(column, row),
            ValueGenerator = (_, _) => value,
            CellStyleGenerator = (_, _) => (style ?? CellStyle.Empty) with { Font = font }
        };
    }

    private static XLWorkbook Load(byte[] bytes) {
        return new XLWorkbook(new MemoryStream(bytes));
    }

    private static XDocument ReadStyles(byte[] bytes) {
        using ZipArchive archive = new(new MemoryStream(bytes));
        using Stream stream = archive.GetEntry("xl/styles.xml")!.Open();
        return XDocument.Load(stream);
    }

    private static (string? Name, double Size) ReadFontValues(XElement font) {
        XNamespace ns = font.Name.Namespace;

        return (
            (string?)font.Element(ns + "name")?.Attribute("val"),
            double.Parse((string)font.Element(ns + "sz")!.Attribute("val")!, CultureInfo.InvariantCulture)
        );
    }

    private static (string? Name, double Size) ReadFirstFont(byte[] bytes) {
        XDocument styles = ReadStyles(bytes);
        XNamespace ns = styles.Root!.Name.Namespace;

        return ReadFontValues(styles.Root.Element(ns + "fonts")!.Elements(ns + "font").First());
    }

    internal static (string? Name, double Size) ReadNormalFont(byte[] bytes) {
        XDocument styles = ReadStyles(bytes);
        XNamespace ns = styles.Root!.Name.Namespace;

        XElement normal = styles.Descendants(ns + "cellStyle").Single(x => (string?)x.Attribute("builtinId") == "0");
        int xfId = int.Parse((string)normal.Attribute("xfId")!, CultureInfo.InvariantCulture);
        XElement xf = styles.Root.Element(ns + "cellStyleXfs")!.Elements(ns + "xf").ElementAt(xfId);
        int fontId = int.Parse((string)xf.Attribute("fontId")!, CultureInfo.InvariantCulture);

        return ReadFontValues(styles.Root.Element(ns + "fonts")!.Elements(ns + "font").ElementAt(fontId));
    }

    private static XElement ReadCellFontElement(byte[] bytes, string address) {
        XDocument styles = ReadStyles(bytes);
        XNamespace ns = styles.Root!.Name.Namespace;
        XElement worksheet = ReadWorksheets(bytes)[0];
        XElement cell = worksheet.Descendants(worksheet.Name.Namespace + "c")
            .Single(x => (string?)x.Attribute("r") == address);
        int styleId = int.Parse((string?)cell.Attribute("s") ?? "0", CultureInfo.InvariantCulture);
        XElement xf = styles.Root.Element(ns + "cellXfs")!.Elements(ns + "xf").ElementAt(styleId);
        int fontId = int.Parse((string)xf.Attribute("fontId")!, CultureInfo.InvariantCulture);

        return styles.Root.Element(ns + "fonts")!.Elements(ns + "font").ElementAt(fontId);
    }

    private static IReadOnlyList<XElement> ReadWorksheets(byte[] bytes) {
        using ZipArchive archive = new(new MemoryStream(bytes));

        return [.. archive.Entries
            .Where(x => x.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal)
                && x.FullName.EndsWith(".xml", StringComparison.Ordinal)
            )
            .OrderBy(x => int.Parse(x.Name["sheet".Length..^".xml".Length], CultureInfo.InvariantCulture))
            .Select(x => {
                using Stream stream = x.Open();
                return XDocument.Load(stream).Root!;
            })];
    }

    private static string? ReadColumnWidth(XElement worksheet, int column) {
        XNamespace ns = worksheet.Name.Namespace;

        return worksheet.Element(ns + "cols")!
            .Elements(ns + "col")
            .Single(x => (string?)x.Attribute("min") == column.ToString(CultureInfo.InvariantCulture)
                && (string?)x.Attribute("max") == column.ToString(CultureInfo.InvariantCulture)
            )
            .Attribute("width")?.Value;
    }

    private static string?[] ReadDefaultRowHeights(byte[] bytes) {
        return [.. ReadWorksheets(bytes).Select(x => (string?)x
            .Element(x.Name.Namespace + "sheetFormatPr")?
            .Attribute("defaultRowHeight")
        )];
    }

    private sealed class WriteOnlyStream : Stream {
        private readonly MemoryStream inner = new();

        public bool IsDisposed { get; private set; }

        public override bool CanRead => false;

        public override bool CanSeek => false;

        public override bool CanWrite => !IsDisposed;

        public override long Length => throw new NotSupportedException();

        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public byte[] ToArray() {
            return inner.ToArray();
        }

        public override void Write(byte[] buffer, int offset, int count) {
            ObjectDisposedException.ThrowIf(IsDisposed, this);
            inner.Write(buffer, offset, count);
        }

        public override void Flush() { }

        public override int Read(byte[] buffer, int offset, int count) {
            throw new NotSupportedException();
        }

        public override long Seek(long offset, SeekOrigin origin) {
            throw new NotSupportedException();
        }

        public override void SetLength(long value) {
            throw new NotSupportedException();
        }

        protected override void Dispose(bool disposing) {
            IsDisposed = true;
            base.Dispose(disposing);
        }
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
