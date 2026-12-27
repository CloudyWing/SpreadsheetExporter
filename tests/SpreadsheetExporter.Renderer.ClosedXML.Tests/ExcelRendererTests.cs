using System.Drawing;
using System.Text.Json;
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.Grid;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererTests {
    private static readonly JsonSerializerOptions SnapshotJsonOptions = new() {
        WriteIndented = true
    };

    [Test]
    public void ExcelRenderer_ShouldExposeSpreadsheetRendererMetadata() {
        ISpreadsheetRenderer renderer = new ExcelRenderer();

        Assert.Multiple(() => {
            Assert.That(renderer, Is.InstanceOf<ExcelRenderer>());
            Assert.That(renderer.ContentType, Is.EqualTo("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"));
            Assert.That(renderer.FileNameExtension, Is.EqualTo(".xlsx"));
        });
    }

    [Test]
    public void Capabilities_ShouldExposeSupportedFeatures() {
        ISpreadsheetRendererWithCapabilities renderer = new ExcelRenderer();

        RendererCapabilities capabilities = renderer.Capabilities;

        using (Assert.EnterMultipleScope()) {
            Assert.That(capabilities.SupportsStyles, Is.True);
            Assert.That(capabilities.SupportsFormulaDiagnostics, Is.True);
            Assert.That(capabilities.SupportsMergedCells, Is.True);
            Assert.That(capabilities.SupportsFormulas, Is.True);
            Assert.That(capabilities.SupportsDataValidation, Is.True);
            Assert.That(capabilities.SupportsHyperlinks, Is.True);
            Assert.That(capabilities.SupportsFreezePanes, Is.True);
            Assert.That(capabilities.SupportsAutoFilter, Is.True);
            Assert.That(capabilities.SupportsMultipleSheets, Is.True);
            Assert.That(capabilities.SupportsWorksheetProtection, Is.True);
            Assert.That(capabilities.SupportsPageSettings, Is.True);
            Assert.That(capabilities.SupportsCellBorderSides, Is.True);
            Assert.That(capabilities.SupportsRowOutlines, Is.True);
            Assert.That(capabilities.SupportsImages, Is.True);
            Assert.That(capabilities.SupportsHeaderFooter, Is.True);
            Assert.That(capabilities.SupportsPageMargins, Is.True);
            Assert.That(capabilities.SupportsDocumentProperties, Is.True);
            Assert.That(capabilities.SupportsPrintArea, Is.True);
        }
    }

    [Test]
    public void Export_WithStyledSheet_ShouldGenerateExpectedWorkbook() {
        SpreadsheetDocument document = new(new ExcelRenderer()) {
            DefaultFont = new CellFont("Consolas", 11)
        };

        SheetDefinition sheet = document.CreateSheet("Report", 24);
        sheet.Password = "sheet-pass";
        sheet.SetColumnWidth(0, 18);
        sheet.SetColumnWidth(1, Constants.HiddenColumn);
        sheet.SetFreezePanes(1, 1);
        sheet.SetAutoFilterEnabled();
        sheet.PageSettings.PageOrientation = PageOrientation.Landscape;
        sheet.PageSettings.PaperSize = PaperSize.A4;
        sheet.AddTemplate(CreateFeatureTemplate());

        byte[] bytes = document.Export();

        Assert.That(bytes.Length, Is.GreaterThan(0));

        using MemoryStream stream = new(bytes);
        using XLWorkbook workbook = new(stream);
        IXLWorksheet worksheet = workbook.Worksheet("Report");

        Assert.Multiple(() => {
            Assert.That(worksheet.Cell("A1").GetString(), Is.EqualTo("Title"));
            Assert.That(worksheet.MergedRanges, Has.Count.EqualTo(1));
            Assert.That(worksheet.Range("A1:B1").IsMerged(), Is.True);
            Assert.That(worksheet.Cell("A1").Style.Alignment.Horizontal, Is.EqualTo(XLAlignmentHorizontalValues.Center));
            Assert.That(worksheet.Cell("A1").Style.Alignment.Vertical, Is.EqualTo(XLAlignmentVerticalValues.Center));
            Assert.That(
                worksheet.Cell("A1").Style.Fill.BackgroundColor.Color.ToArgb(),
                Is.EqualTo(Color.LightGoldenrodYellow.ToArgb())
            );
            Assert.That(worksheet.Cell("A1").Style.Border.TopBorder, Is.EqualTo(XLBorderStyleValues.Thin));
            Assert.That(worksheet.Cell("A1").Style.Font.Bold, Is.True);
            Assert.That(worksheet.Cell("A1").Style.Protection.Locked, Is.True);
            Assert.That(worksheet.Cell("C2").GetString(), Is.EqualTo("Green"));
            Assert.That(worksheet.Cell("B2").FormulaA1, Is.EqualTo("SUM(A2,1)"));
            Assert.That(worksheet.Column(1).Width, Is.EqualTo(18).Within(0.1));
            Assert.That(worksheet.Column(2).IsHidden, Is.True);
            Assert.That(worksheet.Row(1).Height, Is.EqualTo(32).Within(0.1));
            Assert.That(worksheet.Row(2).IsHidden, Is.True);
            Assert.That(worksheet.PageSetup.PageOrientation, Is.EqualTo(XLPageOrientation.Landscape));
            Assert.That(worksheet.PageSetup.PaperSize, Is.EqualTo(XLPaperSize.A4Paper));
            Assert.That(worksheet.SheetView.SplitColumn, Is.EqualTo(1));
            Assert.That(worksheet.SheetView.SplitRow, Is.EqualTo(1));
            Assert.That(worksheet.AutoFilter.IsEnabled, Is.True);
            Assert.That(worksheet.AutoFilter.Range.RangeAddress.ToStringFixed(), Is.EqualTo("$A$1:$C$2"));
        });

        Assert.That(GetWorksheetBooleanProperty(worksheet, "IsProtected"), Is.True);
    }

    [Test]
    public void Export_WithStyledSheet_ShouldMatchGoldenSnapshot() {
        SpreadsheetDocument document = new(new ExcelRenderer()) {
            DefaultFont = new CellFont("Consolas", 11)
        };

        SheetDefinition sheet = document.CreateSheet("Report", 24);
        sheet.Password = "sheet-pass";
        sheet.SetColumnWidth(0, 18);
        sheet.SetColumnWidth(1, Constants.HiddenColumn);
        sheet.SetFreezePanes(1, 1);
        sheet.SetAutoFilterEnabled();
        sheet.PageSettings.PageOrientation = PageOrientation.Landscape;
        sheet.PageSettings.PaperSize = PaperSize.A4;
        sheet.AddTemplate(CreateFeatureTemplate());

        byte[] bytes = document.Export();

        using MemoryStream stream = new(bytes);
        using XLWorkbook workbook = new(stream);
        string actual = NormalizeLineEndings(CreateWorkbookSnapshotJson(workbook));
        string expected = NormalizeLineEndings(ReadGoldenFile("styled-sheet.json", actual));
        (string? normalName, double normalSize) = ExcelRendererDefaultFontTests.ReadNormalFont(bytes);

        // 快照由 ClosedXML 讀回，其 DefaultFont 取自第一個儲存格格式（Calibri），因此另行直接檢查 Normal 字型
        using (Assert.EnterMultipleScope()) {
            Assert.That(actual, Is.EqualTo(expected));
            Assert.That(normalName, Is.EqualTo("Consolas"));
            Assert.That(normalSize, Is.EqualTo(11));
        }
    }

    [Test]
    public void Render_WithDataValidation_ShouldPersistValidationSettings() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        SheetDefinition sheet = document.CreateSheet("Validation");
        sheet.AddTemplate(CreateValidationTemplate());

        byte[] bytes = document.Export();

        using MemoryStream stream = new(bytes);
        using XLWorkbook workbook = new(stream);
        IXLCell cell = workbook.Worksheet("Validation").Cell("A1");
        IXLDataValidation validation = cell.GetDataValidation();

        Assert.Multiple(() => {
            Assert.That(cell.HasDataValidation, Is.True);
            Assert.That(validation.AllowedValues, Is.EqualTo(XLAllowedValues.List));
            Assert.That(validation.InCellDropdown, Is.False);
            Assert.That(validation.IgnoreBlanks, Is.False);
            Assert.That(validation.ShowErrorMessage, Is.True);
            Assert.That(validation.ErrorTitle, Is.EqualTo("Invalid option"));
            Assert.That(validation.ErrorMessage, Is.EqualTo("Choose a configured option."));
        });
    }

    [Test]
    public void Render_ListValidationItemsContainQuotes_ShouldEscapeQuotes() {
        IXLDataValidation validation = RenderSingleListValidation(["Say \"Hi\"", "Plain"]);

        Assert.That(validation.Value, Is.EqualTo("\"Say \"\"Hi\"\",Plain\""));
    }

    [TestCase(253)]
    public void Render_ListValidationAtLengthLimit_ShouldRender(int itemLength) {
        IXLDataValidation validation = RenderSingleListValidation([new string('a', itemLength)]);

        Assert.That(validation.Value, Has.Length.EqualTo(itemLength + 2));
    }

    [TestCase(254)]
    [TestCase(400)]
    public void Render_ListValidationExceedsLengthLimit_ShouldThrowArgumentOutOfRangeException(int itemLength) {
        Assert.That(
            () => RenderSingleListValidation([new string('a', itemLength)]),
            Throws.TypeOf<ArgumentOutOfRangeException>()
                .With.Message.Contains("exceeds the Excel limit of 255 characters")
        );
    }

    [Test]
    public void Render_TitleGridAboveRecordSetWithAutoFilter_ShouldFilterRecordSetHeaderRow() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Filter")
            .SetAutoFilterEnabled()
            .AddTemplate(new GridTemplate().CreateCell("Title", columnSpan: 2))
            .AddTemplate(CreateRecordSetTemplate());

        Assert.That(RenderAutoFilterAddress(document), Is.EqualTo("$A$2:$B$4"));
    }

    [Test]
    public void Render_SingleRecordSetWithAutoFilter_ShouldFilterUsedRange() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Filter")
            .SetAutoFilterEnabled()
            .AddTemplate(CreateRecordSetTemplate());

        Assert.That(RenderAutoFilterAddress(document), Is.EqualTo("$A$1:$B$3"));
    }

    [Test]
    public void Render_AutoFilterRangeIsSet_ShouldFilterConfiguredRange() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Filter")
            .SetAutoFilterRange(new CellRange(1, 0, 1, 3))
            .AddTemplate(CreateRecordSetTemplate());

        Assert.That(RenderAutoFilterAddress(document), Is.EqualTo("$B$1:$B$3"));
    }

    [TestCase(16383, 0, 2, 1)]
    [TestCase(0, 1048575, 1, 2)]
    [TestCase(-1, 0, 1, 1)]
    [TestCase(0, -1, 1, 1)]
    [TestCase(0, 0, 0, 1)]
    [TestCase(0, 0, 1, 0)]
    public void Render_AutoFilterRangeIsInvalid_ShouldSkipAutoFilter(int column, int row, int columnSpan, int rowSpan) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Filter")
            .SetAutoFilterRange(new CellRange(column, row, columnSpan, rowSpan))
            .AddTemplate(CreateRecordSetTemplate());

        using MemoryStream stream = new(document.Export());
        using XLWorkbook workbook = new(stream);

        Assert.That(workbook.Worksheet(1).AutoFilter.IsEnabled, Is.False);
    }

    [Test]
    public void RenderStream_ShouldWriteSameWorkbookAsByteArrayRender() {
        SpreadsheetDocument document = CreateRecordSetDocument();
        using MemoryStream stream = new();

        document.Export(stream);
        byte[] bytes = document.Export();

        Assert.That(ReadWorkbookValues(stream.ToArray()), Is.EqualTo(ReadWorkbookValues(bytes)));
    }

    [Test]
    public void RenderStream_NonSeekableStream_ShouldWriteReadableWorkbook() {
        SpreadsheetDocument document = CreateRecordSetDocument();
        using MemoryStream inner = new();
        using NonSeekableWriteStream stream = new(inner);

        document.Export(stream);

        Assert.That(ReadWorkbookValues(inner.ToArray()), Is.EqualTo(new[] { "Id", "Name", "1", "A", "2", "B" }));
    }

    [Test]
    public async Task ExportAsync_ShouldWriteReadableWorkbookAsync() {
        SpreadsheetDocument document = CreateRecordSetDocument();
        using MemoryStream stream = new();

        await document.ExportAsync(stream);

        Assert.That(ReadWorkbookValues(stream.ToArray()), Is.EqualTo(new[] { "Id", "Name", "1", "A", "2", "B" }));
    }

    [Test]
    public void Export_SameDocumentTwice_ShouldProduceSameWorkbookContent() {
        SpreadsheetDocument document = CreateRecordSetDocument();

        byte[] first = document.Export();
        byte[] second = document.Export();

        Assert.That(ReadWorkbookValues(second), Is.EqualTo(ReadWorkbookValues(first)));
    }

    [Test]
    public void Export_DocumentsInParallel_ShouldProduceIndependentWorkbooks() {
        string[][] results = new string[16][];

        Parallel.For(0, results.Length, i => {
            SpreadsheetDocument document = new(new ExcelRenderer());
            Templates.RecordSet.RecordSetTemplate<(int Id, string Name)> template = new([(i, $"N{i}")]);
            template.Columns
                .Add("Id", x => x.Id)
                .Add("Name", x => x.Name);
            document.CreateSheet($"Sheet{i}").AddTemplate(template);
            results[i] = ReadWorkbookValues(document.Export());
        });

        Assert.That(
            results,
            Is.EqualTo(Enumerable.Range(0, results.Length).Select(i => new[] { "Id", "Name", $"{i}", $"N{i}" }).ToArray())
        );
    }

    [TestCase(BorderLineStyle.Thin, XLBorderStyleValues.Thin)]
    [TestCase(BorderLineStyle.Medium, XLBorderStyleValues.Medium)]
    [TestCase(BorderLineStyle.Thick, XLBorderStyleValues.Thick)]
    [TestCase(BorderLineStyle.Dashed, XLBorderStyleValues.Dashed)]
    [TestCase(BorderLineStyle.Dotted, XLBorderStyleValues.Dotted)]
    [TestCase(BorderLineStyle.Double, XLBorderStyleValues.Double)]
    public void Render_CellStyleWithBorderStyle_ShouldApplyOutsideBorder(
        BorderLineStyle borderStyle, XLBorderStyleValues expected
    ) {
        IXLBorder border = RenderSingleCellBorder(CellStyle.Empty with { BorderStyle = borderStyle });

        Assert.Multiple(() => {
            Assert.That(border.TopBorder, Is.EqualTo(expected));
            Assert.That(border.BottomBorder, Is.EqualTo(expected));
            Assert.That(border.LeftBorder, Is.EqualTo(expected));
            Assert.That(border.RightBorder, Is.EqualTo(expected));
        });
    }

    [TestCase(true, XLBorderStyleValues.Thin)]
    [TestCase(false, XLBorderStyleValues.None)]
    public void Render_CellStyleWithoutBorderStyle_ShouldUseHasBorder(bool hasBorder, XLBorderStyleValues expected) {
        IXLBorder border = RenderSingleCellBorder(CellStyle.Empty with { HasBorder = hasBorder });

        Assert.That(border.TopBorder, Is.EqualTo(expected));
    }

    [Test]
    public void Render_BorderStyleAndHasBorderFalse_ShouldUseBorderStyle() {
        IXLBorder border = RenderSingleCellBorder(CellStyle.Empty with { HasBorder = false, BorderStyle = BorderLineStyle.Thick });

        Assert.That(border.TopBorder, Is.EqualTo(XLBorderStyleValues.Thick));
    }

    [Test]
    public void Render_RecordSetColumnWidth_ShouldSetSheetColumnWidth() {
        Templates.RecordSet.RecordSetTemplate<(int Id, string Name)> template = new([(1, "A")]);
        template.Columns
            .Add("Id", x => x.Id, 9)
            .Add("Name", x => x.Name, Constants.HiddenColumn);
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Width").AddTemplate(template);

        using MemoryStream stream = new(document.Export());
        using XLWorkbook workbook = new(stream);
        IXLWorksheet worksheet = workbook.Worksheet(1);

        Assert.Multiple(() => {
            Assert.That(worksheet.Column(1).Width, Is.EqualTo(9).Within(0.01));
            Assert.That(worksheet.Column(2).IsHidden, Is.True);
        });
    }

    private static IXLBorder RenderSingleCellBorder(CellStyle style) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Border").AddTemplate(new GridTemplate().CreateCell("A", cellStyle: style));

        using MemoryStream stream = new(document.Export());
        using XLWorkbook workbook = new(stream);
        return workbook.Worksheet(1).Cell("A1").Style.Border;
    }

    private static SpreadsheetDocument CreateRecordSetDocument() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Data").AddTemplate(CreateRecordSetTemplate());
        return document;
    }

    private static string[] ReadWorkbookValues(byte[] bytes) {
        using MemoryStream stream = new(bytes);
        using XLWorkbook workbook = new(stream);
        return workbook.Worksheet(1).CellsUsed().Select(cell => cell.GetString()).ToArray();
    }

    private static Templates.RecordSet.RecordSetTemplate<(int Id, string Name)> CreateRecordSetTemplate() {
        Templates.RecordSet.RecordSetTemplate<(int Id, string Name)> template = new([(1, "A"), (2, "B")]);
        template.Columns
            .Add("Id", x => x.Id)
            .Add("Name", x => x.Name);
        return template;
    }

    private static string RenderAutoFilterAddress(SpreadsheetDocument document) {
        using MemoryStream stream = new(document.Export());
        using XLWorkbook workbook = new(stream);
        return workbook.Worksheet(1).AutoFilter.Range.RangeAddress.ToStringFixed();
    }

    private static IXLDataValidation RenderSingleListValidation(IEnumerable<string> listItems) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        GridTemplate grid = new();
        grid.CreateCell(cell => cell.DataValidationGenerator = (_, _) => new DataValidation {
            ValidationType = DataValidationType.List,
            ListItems = listItems
        });
        document.CreateSheet("List").AddTemplate(grid);

        using MemoryStream stream = new(document.Export());
        using XLWorkbook workbook = new(stream);
        return workbook.Worksheet("List").Cell("A1").GetDataValidation();
    }

    private static string CreateWorkbookSnapshotJson(XLWorkbook workbook) {
        WorkbookSnapshot snapshot = new(
            CreateFontSnapshot(workbook.Style.Font),
            workbook.Worksheets.Select(CreateWorksheetSnapshot).ToArray()
        );

        return JsonSerializer.Serialize(snapshot, SnapshotJsonOptions);
    }

    private static WorksheetSnapshot CreateWorksheetSnapshot(IXLWorksheet worksheet) {
        IXLRange? usedRange = worksheet.RangeUsed();
        int lastRowNumber = usedRange?.RangeAddress.LastAddress.RowNumber ?? 0;
        int lastColumnNumber = usedRange?.RangeAddress.LastAddress.ColumnNumber ?? 0;

        return new WorksheetSnapshot(
            worksheet.Name,
            Round(worksheet.RowHeight),
            GetWorksheetBooleanProperty(worksheet, "IsProtected"),
            worksheet.PageSetup.PageOrientation.ToString(),
            worksheet.PageSetup.PaperSize.ToString(),
            new FreezePanesSnapshot(
                worksheet.SheetView.SplitRow,
                worksheet.SheetView.SplitColumn
            ),
            worksheet.AutoFilter.IsEnabled
                ? worksheet.AutoFilter.Range.RangeAddress.ToStringFixed()
                : null,
            Enumerable.Range(1, lastColumnNumber).Select(columnNumber => {
                IXLColumn column = worksheet.Column(columnNumber);
                return new ColumnSnapshot(columnNumber, Round(column.Width), column.IsHidden);
            }).ToArray(),
            Enumerable.Range(1, lastRowNumber).Select(rowNumber => {
                IXLRow row = worksheet.Row(rowNumber);
                return new RowSnapshot(rowNumber, Round(row.Height), row.IsHidden);
            }).ToArray(),
            worksheet.MergedRanges
                .Select(range => range.RangeAddress.ToStringFixed())
                .OrderBy(address => address, StringComparer.Ordinal)
                .ToArray(),
            CreateCellSnapshots(worksheet, lastRowNumber, lastColumnNumber)
        );
    }

    private static IReadOnlyList<CellSnapshot> CreateCellSnapshots(
        IXLWorksheet worksheet, int lastRowNumber, int lastColumnNumber
    ) {
        List<CellSnapshot> cells = [];

        for (int rowNumber = 1; rowNumber <= lastRowNumber; rowNumber++) {
            for (int columnNumber = 1; columnNumber <= lastColumnNumber; columnNumber++) {
                IXLCell cell = worksheet.Cell(rowNumber, columnNumber);
                if (cell.IsEmpty() && !cell.HasFormula && !cell.HasDataValidation && !cell.IsMerged()) {
                    continue;
                }

                cells.Add(CreateCellSnapshot(cell));
            }
        }

        return cells.AsReadOnly();
    }

    private static CellSnapshot CreateCellSnapshot(IXLCell cell) {
        return new CellSnapshot(
            cell.Address.ToStringFixed(),
            cell.HasFormula ? null : cell.GetString(),
            cell.HasFormula ? cell.FormulaA1 : null,
            cell.IsMerged()
                ? cell.MergedRange().RangeAddress.ToStringFixed()
                : null,
            CreateStyleSnapshot(cell.Style),
            cell.HasDataValidation
                ? CreateDataValidationSnapshot(cell.GetDataValidation())
                : null
        );
    }

    private static CellStyleSnapshot CreateStyleSnapshot(IXLStyle style) {
        return new CellStyleSnapshot(
            style.Alignment.Horizontal.ToString(),
            style.Alignment.Vertical.ToString(),
            style.Alignment.WrapText,
            style.Protection.Locked,
            ToArgb(style.Fill.BackgroundColor.Color),
            style.NumberFormat.Format,
            style.Border.TopBorder.ToString(),
            CreateFontSnapshot(style.Font)
        );
    }

    private static FontSnapshot CreateFontSnapshot(IXLFont font) {
        return new FontSnapshot(
            font.FontName,
            Round(font.FontSize),
            ToArgb(font.FontColor.Color),
            font.Bold,
            font.Italic,
            font.Underline.ToString(),
            font.Strikethrough
        );
    }

    private static DataValidationSnapshot CreateDataValidationSnapshot(IXLDataValidation validation) {
        return new DataValidationSnapshot(
            validation.AllowedValues.ToString(),
            validation.Operator.ToString(),
            validation.InCellDropdown,
            validation.IgnoreBlanks,
            validation.ShowErrorMessage,
            validation.ErrorTitle,
            validation.ErrorMessage,
            validation.ShowInputMessage,
            validation.InputTitle,
            validation.InputMessage
        );
    }

    private static string ReadGoldenFile(string fileName, string actual) {
        string path = Path.Combine(TestContext.CurrentContext.TestDirectory, "GoldenFiles", fileName);
        if (!File.Exists(path)) {
            Assert.Fail($"Golden snapshot file does not exist: {path}{Environment.NewLine}{actual}");
        }

        return File.ReadAllText(path);
    }

    private static string NormalizeLineEndings(string value) {
        return value.Replace("\r\n", "\n", StringComparison.Ordinal).TrimEnd('\n');
    }

    private static double Round(double value) {
        return Math.Round(value, 2, MidpointRounding.AwayFromZero);
    }

    private static string ToArgb(Color color) {
        return color.IsEmpty
            ? ""
            : $"#{color.ToArgb():X8}";
    }

    private static ISheetTemplate CreateFeatureTemplate() {
        List<Cell> cells = [
            CreateValueCell(
                0,
                0,
                "Title",
                new CellStyle(
                    HorizontalAlignment.Center,
                    VerticalAlignment.Middle,
                    true,
                    true,
                    Color.LightGoldenrodYellow,
                    new CellFont("Arial", 14, Color.DarkBlue, FontStyles.Bold),
                    null,
                    true
                ),
                columnSpan: 2
            ),
            CreateValueCell(
                0,
                1,
                10,
                new CellStyle(
                    HorizontalAlignment.Right,
                    VerticalAlignment.Bottom,
                    false,
                    false,
                    default,
                    default,
                    "0",
                    false
                )
            ),
            CreateFormulaCell(1, 1, "=SUM(A2,1)"),
            CreateValueCell(2, 1, "Green", dataValidation: CreateColorListValidation())
        ];

        TemplateLayout context = new(
            cells,
            2,
            new Dictionary<int, double?> {
                [0] = 32,
                [1] = Constants.HiddenRow
            }
        );

        return new TestTemplate(context);
    }

    private static ISheetTemplate CreateValidationTemplate() {
        TemplateLayout context = new(
            [
                CreateValueCell(0, 0, "Green", dataValidation: CreateColorListValidation())
            ],
            1,
            new Dictionary<int, double?>()
        );

        return new TestTemplate(context);
    }

    private static DataValidation CreateColorListValidation() {
        return new DataValidation {
            ValidationType = DataValidationType.List,
            ListItems = ["Red", "Green", "Blue"],
            IsDropdownShown = false,
            IsBlankAllowed = false,
            ErrorTitle = "Invalid option",
            ErrorMessage = "Choose a configured option.",
            IsErrorAlertShown = true
        };
    }

    private static Cell CreateValueCell(
        int column,
        int row,
        object value,
        CellStyle? style = null,
        int columnSpan = 1,
        int rowSpan = 1,
        DataValidation? dataValidation = null
    ) {
        return new Cell {
            Point = new Point(column, row),
            Size = new Size(columnSpan, rowSpan),
            ValueGenerator = (_, _) => value,
            CellStyleGenerator = (_, _) => style ?? CellStyle.Empty,
            DataValidationGenerator = dataValidation is null ? null : (_, _) => dataValidation
        };
    }

    private static Cell CreateFormulaCell(int column, int row, string formula, CellStyle? style = null) {
        return new Cell {
            Point = new Point(column, row),
            FormulaGenerator = (_, _) => formula,
            CellStyleGenerator = (_, _) => style ?? CellStyle.Empty
        };
    }

    private static bool GetWorksheetBooleanProperty(IXLWorksheet worksheet, string propertyName) {
        object? propertyValue = worksheet.GetType().GetProperty(propertyName)?.GetValue(worksheet);
        return propertyValue is bool value && value;
    }

    private sealed class TestTemplate : ISheetTemplate {
        private readonly TemplateLayout context;

        public TestTemplate(TemplateLayout context) {
            this.context = context;
        }

        public int ColumnSpan => context.Cells.Count == 0 ? 0 : context.Cells.Max(x => x.Point.X + x.Size.Width);

        public int RowSpan => context.RowSpan;

        public TemplateLayout GetLayout() {
            return context;
        }
    }

    private sealed record WorkbookSnapshot(
        FontSnapshot DefaultFont,
        IReadOnlyList<WorksheetSnapshot> Worksheets
    );

    private sealed record WorksheetSnapshot(
        string Name,
        double DefaultRowHeight,
        bool IsProtected,
        string PageOrientation,
        string PaperSize,
        FreezePanesSnapshot FreezePanes,
        string? AutoFilterRange,
        IReadOnlyList<ColumnSnapshot> Columns,
        IReadOnlyList<RowSnapshot> Rows,
        IReadOnlyList<string> MergedRanges,
        IReadOnlyList<CellSnapshot> Cells
    );

    private sealed record FreezePanesSnapshot(
        int Row,
        int Column
    );

    private sealed record ColumnSnapshot(
        int Index,
        double Width,
        bool IsHidden
    );

    private sealed record RowSnapshot(
        int Index,
        double Height,
        bool IsHidden
    );

    private sealed record CellSnapshot(
        string Address,
        string? Value,
        string? Formula,
        string? MergedRange,
        CellStyleSnapshot Style,
        DataValidationSnapshot? DataValidation
    );

    private sealed record CellStyleSnapshot(
        string HorizontalAlignment,
        string VerticalAlignment,
        bool WrapText,
        bool IsLocked,
        string FillArgb,
        string NumberFormat,
        string TopBorder,
        FontSnapshot Font
    );

    private sealed record FontSnapshot(
        string Name,
        double Size,
        string ColorArgb,
        bool Bold,
        bool Italic,
        string Underline,
        bool Strikeout
    );

    private sealed record DataValidationSnapshot(
        string AllowedValues,
        string Operator,
        bool InCellDropdown,
        bool IgnoreBlanks,
        bool ShowErrorMessage,
        string ErrorTitle,
        string ErrorMessage,
        bool ShowInputMessage,
        string InputTitle,
        string InputMessage
    );

    [TestCase(1, 1)]
    [TestCase(3, 2)]
    public void Export_WithBottomBorderOnly_ShouldDrawOnlyTheBottomEdge(int columnSpan, int rowSpan) {
        CellStyle style = new() { BottomBorderStyle = BorderLineStyle.Medium };

        using XLWorkbook workbook = ExportSingleCell(style, columnSpan, rowSpan);
        IXLWorksheet worksheet = workbook.Worksheet(1);

        using (Assert.EnterMultipleScope()) {
            for (int row = 1; row <= rowSpan; row++) {
                for (int column = 1; column <= columnSpan; column++) {
                    IXLBorder border = worksheet.Cell(row, column).Style.Border;
                    XLBorderStyleValues expectedBottom = row == rowSpan
                        ? XLBorderStyleValues.Medium
                        : XLBorderStyleValues.None;
                    Assert.That(border.BottomBorder, Is.EqualTo(expectedBottom), $"bottom {row},{column}");
                    Assert.That(border.TopBorder, Is.EqualTo(XLBorderStyleValues.None), $"top {row},{column}");
                    Assert.That(border.LeftBorder, Is.EqualTo(XLBorderStyleValues.None), $"left {row},{column}");
                    Assert.That(border.RightBorder, Is.EqualTo(XLBorderStyleValues.None), $"right {row},{column}");
                }
            }
        }
    }

    [TestCase(1, 1)]
    [TestCase(3, 2)]
    public void Export_WithHasBorderAndTopNone_ShouldKeepThinOnTheOtherThreeEdges(int columnSpan, int rowSpan) {
        CellStyle style = new(HasBorder: true) { TopBorderStyle = BorderLineStyle.None };

        using XLWorkbook workbook = ExportSingleCell(style, columnSpan, rowSpan);
        IXLWorksheet worksheet = workbook.Worksheet(1);

        using (Assert.EnterMultipleScope()) {
            for (int row = 1; row <= rowSpan; row++) {
                for (int column = 1; column <= columnSpan; column++) {
                    IXLBorder border = worksheet.Cell(row, column).Style.Border;
                    Assert.That(border.TopBorder, Is.EqualTo(XLBorderStyleValues.None), $"top {row},{column}");
                    Assert.That(
                        border.BottomBorder,
                        Is.EqualTo(row == rowSpan ? XLBorderStyleValues.Thin : XLBorderStyleValues.None),
                        $"bottom {row},{column}"
                    );
                    Assert.That(
                        border.LeftBorder,
                        Is.EqualTo(column == 1 ? XLBorderStyleValues.Thin : XLBorderStyleValues.None),
                        $"left {row},{column}"
                    );
                    Assert.That(
                        border.RightBorder,
                        Is.EqualTo(column == columnSpan ? XLBorderStyleValues.Thin : XLBorderStyleValues.None),
                        $"right {row},{column}"
                    );
                }
            }
        }
    }

    [TestCase(1, 1)]
    [TestCase(3, 2)]
    public void Export_WithBorderColor_ShouldColorEveryDrawnEdge(int columnSpan, int rowSpan) {
        CellStyle style = new(HasBorder: true) {
            TopBorderStyle = BorderLineStyle.Double,
            BorderColor = Color.Red
        };

        using XLWorkbook workbook = ExportSingleCell(style, columnSpan, rowSpan);
        IXLWorksheet worksheet = workbook.Worksheet(1);
        IXLBorder first = worksheet.Cell(1, 1).Style.Border;
        IXLBorder last = worksheet.Cell(rowSpan, columnSpan).Style.Border;

        using (Assert.EnterMultipleScope()) {
            Assert.That(first.TopBorder, Is.EqualTo(XLBorderStyleValues.Double));
            Assert.That(first.TopBorderColor.Color.ToArgb(), Is.EqualTo(Color.Red.ToArgb()));
            Assert.That(first.LeftBorderColor.Color.ToArgb(), Is.EqualTo(Color.Red.ToArgb()));
            Assert.That(last.BottomBorderColor.Color.ToArgb(), Is.EqualTo(Color.Red.ToArgb()));
            Assert.That(last.RightBorderColor.Color.ToArgb(), Is.EqualTo(Color.Red.ToArgb()));
        }
    }

    [Test]
    public void Export_WithBorderColorOnly_ShouldNotDrawAnyEdge() {
        using XLWorkbook workbook = ExportSingleCell(new CellStyle { BorderColor = Color.Red }, 1, 1);

        IXLBorder border = workbook.Worksheet(1).Cell(1, 1).Style.Border;

        using (Assert.EnterMultipleScope()) {
            Assert.That(border.TopBorder, Is.EqualTo(XLBorderStyleValues.None));
            Assert.That(border.BottomBorder, Is.EqualTo(XLBorderStyleValues.None));
            Assert.That(border.LeftBorder, Is.EqualTo(XLBorderStyleValues.None));
            Assert.That(border.RightBorder, Is.EqualTo(XLBorderStyleValues.None));
        }
    }

    [Test]
    public void Export_WithBorderSidesFromJson_ShouldMatchCodeConfiguration() {
        SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());
        CellStyle style = new() {
            TopBorderStyle = BorderLineStyle.Thick,
            BottomBorderStyle = BorderLineStyle.Dashed,
            LeftBorderStyle = BorderLineStyle.Dotted,
            RightBorderStyle = BorderLineStyle.Double,
            BorderColor = Color.FromArgb(31, 78, 121)
        };
        SpreadsheetDocument fromJson = SpreadsheetDocument.FromJson("""
            [
              {
                "Templates": [
                  {
                    "Type": "Grid",
                    "Rows": [
                      {
                        "Cells": [
                          {
                            "Value": "x",
                            "Style": {
                              "TopBorderStyle": "Thick",
                              "BottomBorderStyle": "Dashed",
                              "LeftBorderStyle": "Dotted",
                              "RightBorderStyle": "Double",
                              "BorderColor": "#1F4E79"
                            }
                          }
                        ]
                      }
                    ]
                  }
                ]
              }
            ]
            """);

        using MemoryStream stream = new(fromJson.Export());
        using XLWorkbook jsonWorkbook = new(stream);
        using XLWorkbook codeWorkbook = ExportSingleCell(style, 1, 1);
        IXLBorder expected = codeWorkbook.Worksheet(1).Cell(1, 1).Style.Border;
        IXLBorder actual = jsonWorkbook.Worksheet(1).Cell(1, 1).Style.Border;

        using (Assert.EnterMultipleScope()) {
            Assert.That(actual.TopBorder, Is.EqualTo(expected.TopBorder));
            Assert.That(actual.BottomBorder, Is.EqualTo(expected.BottomBorder));
            Assert.That(actual.LeftBorder, Is.EqualTo(expected.LeftBorder));
            Assert.That(actual.RightBorder, Is.EqualTo(expected.RightBorder));
            Assert.That(actual.TopBorderColor.Color.ToArgb(), Is.EqualTo(expected.TopBorderColor.Color.ToArgb()));
            Assert.That(actual.RightBorderColor.Color.ToArgb(), Is.EqualTo(expected.RightBorderColor.Color.ToArgb()));
        }
    }

    private static XLWorkbook ExportSingleCell(CellStyle style, int columnSpan, int rowSpan) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Borders")
            .AddTemplate(new GridTemplate().CreateRow().CreateCell("x", columnSpan, rowSpan, style));

        return new XLWorkbook(new MemoryStream(document.Export()));
    }

    private sealed class NonSeekableWriteStream(Stream inner) : Stream {
        public override bool CanRead => false;

        public override bool CanSeek => false;

        public override bool CanWrite => true;

        public override long Length => throw new NotSupportedException();

        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Flush() {
            inner.Flush();
        }

        public override int Read(byte[] buffer, int offset, int count) {
            throw new NotSupportedException();
        }

        public override long Seek(long offset, SeekOrigin origin) {
            throw new NotSupportedException();
        }

        public override void SetLength(long value) {
            throw new NotSupportedException();
        }

        public override void Write(byte[] buffer, int offset, int count) {
            inner.Write(buffer, offset, count);
        }
    }
}
