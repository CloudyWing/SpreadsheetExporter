using System.Collections;
using System.Collections.ObjectModel;
using CloudyWing.SpreadsheetExporter.Exceptions;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.Grid;
using CloudyWing.SpreadsheetExporter.Templates.RecordSet;

namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class AnchorHyperlinkTests {
    [Test]
    public void Constructor_NullName_ShouldThrowArgumentNullException() {
        Assert.That(() => new AnchorHyperlink(null!), Throws.TypeOf<ArgumentNullException>());
    }

    [TestCase("")]
    [TestCase("  ")]
    public void Constructor_BlankName_ShouldThrowArgumentException(string name) {
        Assert.That(() => new AnchorHyperlink(name), Throws.TypeOf<ArgumentException>());
    }

    [TestCase(0)]
    [TestCase(3)]
    public void Export_LinkToRecordAnchor_ShouldPointToTheRecordRow(int titleRows) {
        RecordingRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        SheetDefinition main = sut.CreateSheet("Main");
        main.AddTemplate(CreateLinks("item:2"));
        SheetDefinition detail = sut.CreateSheet("Detail");
        for (int i = 0; i < titleRows; i++) {
            detail.AddTemplate(new GridTemplate().CreateRow().CreateCell("title"));
        }

        detail.AddTemplate(CreateAnchoredRecords());

        sut.Export();

        WorkbookHyperlink link = (WorkbookHyperlink)renderer.Layouts[0].Cells[0].GetHyperlink()!;
        using (Assert.EnterMultipleScope()) {
            Assert.That(link.SheetName, Is.EqualTo("Detail"));
            // 欄位標題列之後的第 2 筆資料
            Assert.That(link.CellAddress, Is.EqualTo($"A{titleRows + 3}"));
        }
    }

    [Test]
    public void Export_LinkToAnchorOnEarlierSheet_ShouldResolveTheTopLeftOfTheMergedCell() {
        RecordingRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        sut.CreateSheet("Target").AddTemplate(
            new GridTemplate()
                .CreateRow()
                .CreateCell("x")
                .CreateCell(cell => cell.AnchorName = "merged", 3, 2)
        );
        sut.CreateSheet("Source").AddTemplate(CreateLinks("merged"));

        sut.Export();

        WorkbookHyperlink link = (WorkbookHyperlink)renderer.Layouts[1].Cells[0].GetHyperlink()!;
        using (Assert.EnterMultipleScope()) {
            Assert.That(link.SheetName, Is.EqualTo("Target"));
            Assert.That(link.CellAddress, Is.EqualTo("B1"));
        }
    }

    [Test]
    public void Export_Tooltip_ShouldBeKept() {
        RecordingRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        sut.CreateSheet("Main").AddTemplate(
            new GridTemplate()
                .CreateRow()
                .CreateCell(cell => cell.AnchorName = "a")
                .CreateCell(cell => cell.HyperlinkGenerator = (_, _) => new AnchorHyperlink("a", "go"))
        );

        sut.Export();

        Assert.That(renderer.Layouts[0].Cells[1].GetHyperlink()!.Tooltip, Is.EqualTo("go"));
    }

    [Test]
    public void Export_Twice_ShouldKeepTheTemplateCellUnchanged() {
        RecordingRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        GridTemplate template = CreateLinks("a").CreateRow().CreateCell(cell => cell.AnchorName = "a");
        sut.CreateSheet("Main").AddTemplate(template);

        sut.Export();
        string first = ((WorkbookHyperlink)renderer.Layouts[0].Cells[0].GetHyperlink()!).Reference;
        sut.Export();
        string second = ((WorkbookHyperlink)renderer.Layouts[0].Cells[0].GetHyperlink()!).Reference;

        using (Assert.EnterMultipleScope()) {
            Assert.That(second, Is.EqualTo(first));
            Assert.That(template.GetLayout().Cells[0].GetHyperlink(), Is.TypeOf<AnchorHyperlink>());
        }
    }

    [TestCase("Total")]
    [TestCase("total ")]
    public void Export_AnchorNameDifferingInCaseOrSpace_ShouldNotMatch(string declared) {
        SpreadsheetDocument sut = new(new RecordingRenderer());
        sut.CreateSheet("Main").AddTemplate(
            CreateLinks("total").CreateRow().CreateCell(cell => cell.AnchorName = declared)
        );

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(() => sut.Export());

        Assert.That(exception!.Diagnostics.Single().Code, Is.EqualTo(LayoutDiagnosticCodes.AnchorNotFound));
    }

    [TestCase(null)]
    [TestCase("")]
    [TestCase("  ")]
    public void Export_BlankAnchorNameDeclaredTwice_ShouldNotReport(string? name) {
        SpreadsheetDocument sut = new(new RecordingRenderer());
        sut.CreateSheet("Main").AddTemplate(
            new GridTemplate()
                .CreateRow()
                .CreateCell(cell => cell.AnchorName = name)
                .CreateCell(cell => cell.AnchorName = name)
        );

        Assert.That(() => sut.Export(), Throws.Nothing);
    }

    [Test]
    public void GetLayoutDiagnostics_MissingAnchor_ShouldReportEveryLinkingCell() {
        SpreadsheetDocument sut = new(new RecordingRenderer());
        sut.CreateSheet("Main").AddTemplate(
            CreateLinks("none").CreateRow().CreateCell(cell => cell.HyperlinkGenerator = (_, _) => new AnchorHyperlink("none"))
        );

        LayoutDiagnostic[] diagnostics = [.. sut.GetLayoutDiagnostics()];

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Length.EqualTo(2));
            Assert.That(diagnostics[1].Code, Is.EqualTo(LayoutDiagnosticCodes.AnchorNotFound));
            Assert.That(diagnostics[1].Message, Does.Contain("'none'").And.Contain("'Main'").And.Contain("A2"));
            Assert.That(diagnostics[1].Range, Is.EqualTo(new CellRange(0, 1, 1, 1)));
            Assert.That(diagnostics[1].Source!.Path, Is.EqualTo("Sheets[0].Cells[1]"));
            Assert.That(diagnostics[1].Source!.TemplateIndex, Is.EqualTo(-1));
            Assert.That(diagnostics[1].Source!.TemplateType, Is.EqualTo(nameof(Cell)));
        }
    }

    [Test]
    public void GetLayoutDiagnostics_DuplicateAnchor_ShouldDescribeBothDeclarations() {
        SpreadsheetDocument sut = new(new RecordingRenderer());
        sut.CreateSheet("First").AddTemplate(
            new GridTemplate().CreateRow().CreateCell(cell => cell.AnchorName = "a")
        );
        sut.CreateSheet("Second").AddTemplate(
            new GridTemplate().CreateRow().CreateCell("x").CreateCell(cell => cell.AnchorName = "a")
        );

        LayoutDiagnostic diagnostic = sut.GetLayoutDiagnostics().Single();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostic.Code, Is.EqualTo(LayoutDiagnosticCodes.DuplicateAnchor));
            Assert.That(
                diagnostic.Message,
                Does.Contain("'a'").And.Contain("A1 of sheet 'First'").And.Contain("B1 of sheet 'Second'")
            );
            Assert.That(diagnostic.Source!.SheetIndex, Is.EqualTo(1));
            Assert.That(diagnostic.Range, Is.EqualTo(new CellRange(1, 0, 1, 1)));
        }
    }

    internal static IEnumerable<TestCaseData> ExportMethods() {
        yield return Case("Export", (document, _, _) => Task.FromResult(document.Export()));
        foreach (bool layout in new[] { false, true }) {
            foreach (bool capabilities in new[] { false, true }) {
                yield return Case(
                    $"ExportOptions_{layout}_{capabilities}",
                    (document, _, _) => Task.FromResult(document.Export(new ExportOptions {
                        ValidateLayout = layout,
                        ValidateCapabilities = capabilities
                    }))
                );
            }
        }

        yield return Case("ExportStream", (document, stream, _) => {
            document.Export(stream);
            return Task.CompletedTask;
        });
        yield return Case("ExportAsync", (document, stream, _) => document.ExportAsync(stream));
        yield return Case("ExportFile", (document, _, path) => {
            document.ExportFile(path);
            return Task.CompletedTask;
        });
        yield return Case("ExportFileAsync", (document, _, path) => document.ExportFileAsync(path));

        static TestCaseData Case(string name, Func<SpreadsheetDocument, Stream, string, Task> export) {
            return new TestCaseData(export).SetArgDisplayNames(name);
        }
    }

    [TestCaseSource(nameof(ExportMethods))]
    public async Task Export_InvalidAnchors_ShouldThrowBeforeRenderingAsync(
        Func<SpreadsheetDocument, Stream, string, Task> export
    ) {
        RecordingRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        sut.CreateSheet("Main").AddTemplate(
            CreateLinks("none")
                .CreateRow()
                .CreateCell(cell => cell.AnchorName = "a")
                .CreateCell(cell => cell.AnchorName = "a")
        );
        using MemoryStream stream = new();
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.test");

        SpreadsheetLayoutException? exception = await Assert.ThrowsAsync<SpreadsheetLayoutException>(
            async () => await export(sut, stream, path)
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                exception!.Diagnostics.Select(x => x.Code),
                Is.EquivalentTo(new[] { LayoutDiagnosticCodes.AnchorNotFound, LayoutDiagnosticCodes.DuplicateAnchor })
            );
            Assert.That(renderer.RenderCount, Is.Zero);
            Assert.That(stream.Length, Is.Zero);
            Assert.That(File.Exists(path), Is.False);
        }
    }

    [TestCase(false, 1)]
    [TestCase(true, 2)]
    public void Export_HyperlinkGenerator_ShouldBeInvokedOncePerStage(bool validateLayout, int expected) {
        int count = 0;
        SpreadsheetDocument sut = new(new RecordingRenderer());
        sut.CreateSheet("Main").AddTemplate(
            new GridTemplate().CreateRow().CreateCell(cell => cell.HyperlinkGenerator = (_, _) => {
                count++;
                return null;
            })
        );

        sut.Export(new ExportOptions { ValidateLayout = validateLayout });

        Assert.That(count, Is.EqualTo(expected));
    }

    [Test]
    public void GetLayoutDiagnostics_HyperlinkGenerator_ShouldBeInvokedTwice() {
        int count = 0;
        SpreadsheetDocument sut = new(new RecordingRenderer());
        sut.CreateSheet("Main").AddTemplate(
            new GridTemplate().CreateRow().CreateCell(cell => cell.HyperlinkGenerator = (_, _) => {
                count++;
                return null;
            })
        );

        sut.GetLayoutDiagnostics();

        Assert.That(count, Is.EqualTo(2));
    }

    [Test]
    public void Export_AnchorOnBlankSheetName_ShouldReportTheSheetNameBeforeRendering() {
        RecordingRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        sut.CreateSheet("Main").AddTemplate(CreateLinks("target"));
        sut.CreateSheet("Target")
            .SetSheetName(" ")
            .AddTemplate(new GridTemplate().CreateRow().CreateCell(cell => cell.AnchorName = "target"));

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(() => sut.Export());

        LayoutDiagnostic diagnostic = exception!.Diagnostics.Single();
        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostic.Code, Is.EqualTo(LayoutDiagnosticCodes.AnchorNotFound));
            Assert.That(
                diagnostic.Message,
                Does.Contain("'target'").And.Contain("'Main'").And.Contain("A1").And.Contain("sheet name is blank")
            );
            Assert.That(renderer.RenderCount, Is.Zero);
        }
    }

    [TestCase(-1, 0)]
    [TestCase(16384, 0)]
    [TestCase(0, -1)]
    [TestCase(0, 1048576)]
    public void Export_AnchorOutsideTheWorksheet_ShouldReportTheCoordinatesBeforeRendering(int column, int row) {
        RecordingRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        sut.CreateSheet("Main").AddTemplate(CreateLinks("target"));
        Cell target = new() { AnchorName = "target", Point = new System.Drawing.Point(column, row) };
        sut.CreateSheet("Target").AddTemplate(new FixedTemplate([target]));

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(() => sut.Export());

        LayoutDiagnostic diagnostic = exception!.Diagnostics.Single();
        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostic.Code, Is.EqualTo(LayoutDiagnosticCodes.AnchorNotFound));
            Assert.That(
                diagnostic.Message,
                Does.Contain("'target'").And.Contain("'Main'").And.Contain("A1")
                    .And.Contain($"column {column}, row {row}").And.Contain("outside the worksheet")
            );
            Assert.That(renderer.RenderCount, Is.Zero);
        }
    }

    [Test]
    public void Export_SameAnchoredTemplateOnTwoSheets_ShouldReportDuplicateAnchor() {
        SpreadsheetDocument sut = new(new RecordingRenderer());
        GridTemplate template = new GridTemplate().CreateRow().CreateCell(cell => cell.AnchorName = "a");
        sut.CreateSheet("First").AddTemplate(template);
        sut.CreateSheet("Second").AddTemplate(template);

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(() => sut.Export());

        Assert.That(exception!.Diagnostics.Single().Code, Is.EqualTo(LayoutDiagnosticCodes.DuplicateAnchor));
    }

    [TestCase(false, 1)]
    [TestCase(true, 2)]
    public void Export_DeferredCells_ShouldOnlyBeEnumeratedBeforeRendering(bool hasLink, int expected) {
        RecordingRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        Cell cell = new() { AnchorName = "a" };
        if (hasLink) {
            cell.HyperlinkGenerator = (_, _) => new AnchorHyperlink("a");
        }

        CountingCellList cells = new([cell]);
        sut.CreateSheet("Main").AddTemplate(new FixedTemplate(new ReadOnlyCollection<Cell>(cells)));

        sut.Export();

        Assert.That(cells.EnumerationCount, Is.EqualTo(expected));
    }

    private static GridTemplate CreateLinks(string anchorName) {
        return new GridTemplate()
            .CreateRow()
            .CreateCell(cell => cell.HyperlinkGenerator = (_, _) => new AnchorHyperlink(anchorName));
    }

    private static RecordSetTemplate<Tuple<int>> CreateAnchoredRecords() {
        RecordSetTemplate<Tuple<int>> records = new([Tuple.Create(1), Tuple.Create(2)]) {
            RecordAnchorNameSelector = x => $"item:{x.Item1}"
        };
        records.Columns.Add("Id", x => x.Item1);
        return records;
    }

    internal sealed class RecordingRenderer : ISpreadsheetRenderer {
        public string ContentType => "application/test";

        public string FileNameExtension => ".test";

        public IReadOnlyList<SheetLayout> Layouts { get; private set; } = [];

        public int RenderCount { get; private set; }

        public byte[] Render(IEnumerable<SheetLayout> layouts) {
            RenderCount++;
            Layouts = [.. layouts];
            return [1];
        }
    }

    private sealed class FixedTemplate(IEnumerable<Cell> cells) : ISheetTemplate {
        public int ColumnSpan => 1;

        public int RowSpan => 1;

        public TemplateLayout GetLayout() {
            return new TemplateLayout(cells, RowSpan, new Dictionary<int, double?>());
        }
    }

    // 模擬每次列舉都重新產生儲存格的清單，索引子與 CopyTo 直接失敗，只允許逐一列舉
    private sealed class CountingCellList(List<Cell> cells) : IList<Cell> {
        public int EnumerationCount { get; private set; }

        public int Count => cells.Count;

        public bool IsReadOnly => true;

        public Cell this[int index] {
            get => throw new NotSupportedException("The indexer must not be used.");
            set => throw new NotSupportedException();
        }

        public IEnumerator<Cell> GetEnumerator() {
            EnumerationCount++;
            return cells.GetEnumerator();
        }

        IEnumerator IEnumerable.GetEnumerator() {
            return GetEnumerator();
        }

        public void Add(Cell item) {
            throw new NotSupportedException();
        }

        public void Clear() {
            throw new NotSupportedException();
        }

        public bool Contains(Cell item) {
            return cells.Contains(item);
        }

        public void CopyTo(Cell[] array, int arrayIndex) {
            throw new NotSupportedException("CopyTo must not be used.");
        }

        public int IndexOf(Cell item) {
            return cells.IndexOf(item);
        }

        public void Insert(int index, Cell item) {
            throw new NotSupportedException();
        }

        public bool Remove(Cell item) {
            throw new NotSupportedException();
        }

        public void RemoveAt(int index) {
            throw new NotSupportedException();
        }
    }
}
