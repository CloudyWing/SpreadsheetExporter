using System.Drawing;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.DataTable;
using CloudyWing.SpreadsheetExporter.Templates.Grid;
using CloudyWing.SpreadsheetExporter.Templates.RecordSet;

namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class SheetLayoutTests {
    [Test]
    public void Constructor_ShouldProjectSheetDefinitionState() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sheet = document.CreateSheet("Sheet1", 22d);
        sheet.Password = "sheet-password";
        sheet.PageSettings.PaperSize = PaperSize.A4;
        sheet.Metadata["source"] = "test";
        sheet.SetColumnWidth(1, 50d);
        sheet.SetColumnWidth(2, 75d);
        sheet.FreezePanes = new Point(1, 2);
        sheet.IsAutoFilterEnabled = true;

        TemplateLayout templateLayout = new(
            [new Cell {
                Point = new Point(0, 0),
                Size = new Size(1, 1),
                ValueGenerator = (_, _) => "header"
            }],
            2,
            new Dictionary<int, double?> { [0] = 10d, [1] = 12d }
        );

        sheet.AddTemplate(new StubSheetTemplate(templateLayout));
        CellFont defaultFont = new("Calibri", 11);

        SheetLayout sut = new(sheet, defaultFont);

        Assert.Multiple(() => {
            Assert.That(sut.SheetName, Is.EqualTo(sheet.SheetName));
            Assert.That(sut.DefaultRowHeight, Is.EqualTo(22d));
            Assert.That(sut.Cells, Has.Count.EqualTo(1));
            Assert.That(sut.ColumnWidths[1], Is.EqualTo(50d));
            Assert.That(sut.ColumnWidths[2], Is.EqualTo(75d));
            Assert.That(sut.RowHeights[0], Is.EqualTo(10d));
            Assert.That(sut.Password, Is.EqualTo("sheet-password"));
            Assert.That(sut.IsProtected, Is.True);
            Assert.That(sut.PageSettings, Is.SameAs(sheet.PageSettings));
            Assert.That(sut.FreezePanes, Is.EqualTo(new Point(1, 2)));
            Assert.That(sut.IsAutoFilterEnabled, Is.True);
            Assert.That(sut.Metadata, Is.SameAs(sheet.Metadata));
            Assert.That(sut.Metadata["source"], Is.EqualTo("test"));
            Assert.That(sut.DefaultFont, Is.EqualTo(defaultFont));
        });
    }

    [Test]
    public void Constructor_WhenOptionalValuesOmitted_ShouldExposeDefaults() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sheet = document.CreateSheet("Sheet1");
        sheet.AddTemplate(new StubSheetTemplate(new TemplateLayout([], 0, new Dictionary<int, double?>())));

        SheetLayout sut = new(sheet);

        Assert.Multiple(() => {
            Assert.That(sut.DefaultFont, Is.Null);
            Assert.That(sut.FreezePanes, Is.Null);
            Assert.That(sut.IsAutoFilterEnabled, Is.False);
        });
    }

    [TestCase(1, 2, 3, 4)]
    [TestCase(-1, 0, 1, 0)]
    public void Constructor_PrintAreaIsSet_ShouldPassRangeUnchanged(int column, int row, int columnSpan, int rowSpan) {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateTitleGrid()).SetPrintArea(new CellRange(column, row, columnSpan, rowSpan));

        SheetLayout sut = new(sheet);

        Assert.That(sut.PrintArea, Is.EqualTo(new CellRange(column, row, columnSpan, rowSpan)));
    }

    [Test]
    public void Constructor_PrintAreaNotSet_ShouldBeNull() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateTitleGrid()).AddTemplate(CreateRecordSet());

        SheetLayout sut = new(sheet);

        Assert.That(sut.PrintArea, Is.Null);
    }

    [Test]
    public void Constructor_AutoFilterRangeIsSet_ShouldUseConfiguredRange() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateTitleGrid()).AddTemplate(CreateRecordSet());
        sheet.SetAutoFilterRange(new CellRange(1, 2, 1, 3));

        SheetLayout sut = new(sheet);

        Assert.Multiple(() => {
            Assert.That(sut.IsAutoFilterEnabled, Is.True);
            Assert.That(sut.AutoFilterRange, Is.EqualTo(new CellRange(1, 2, 1, 3)));
        });
    }

    [Test]
    public void Constructor_TitleGridAboveRecordSet_ShouldDefaultAutoFilterRangeToRecordSet() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateTitleGrid()).AddTemplate(CreateRecordSet()).AddTemplate(CreateTitleGrid());

        SheetLayout sut = new(sheet);

        Assert.That(sut.AutoFilterRange, Is.EqualTo(new CellRange(0, 1, 2, 3)));
    }

    [Test]
    public void Constructor_TitleGridAboveDataTable_ShouldDefaultAutoFilterRangeToDataTable() {
        System.Data.DataTable dataTable = new();
        dataTable.Columns.Add("Id", typeof(int));
        dataTable.Rows.Add(1);
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateTitleGrid()).AddTemplate(new DataTableTemplate(dataTable));

        SheetLayout sut = new(sheet);

        Assert.That(sut.AutoFilterRange, Is.EqualTo(new CellRange(0, 1, 1, 2)));
    }

    [Test]
    public void Constructor_TitleGridAboveDataTableBeyondColumnLimit_ShouldKeepDefaultAutoFilterRange() {
        System.Data.DataTable dataTable = new();
        for (int i = 0; i < 16385; i++) {
            dataTable.Columns.Add($"C{i}", typeof(int));
        }
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateTitleGrid()).AddTemplate(new DataTableTemplate(dataTable));

        SheetLayout sut = new(sheet);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.AutoFilterRange, Is.EqualTo(new CellRange(0, 1, 16385, 1)));
            Assert.That(sut.AutoFilterRange?.IsValid, Is.False);
        }
    }

    [Test]
    public void Constructor_SingleRecordSet_ShouldLeaveAutoFilterRangeToRenderer() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRecordSet());

        SheetLayout sut = new(sheet);

        Assert.That(sut.AutoFilterRange, Is.Null);
    }

    [Test]
    public void Constructor_MultipleTemplatesWithoutTable_ShouldLeaveAutoFilterRangeToRenderer() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateTitleGrid()).AddTemplate(CreateTitleGrid());

        SheetLayout sut = new(sheet);

        Assert.That(sut.AutoFilterRange, Is.Null);
    }

    [Test]
    public void Constructor_RecordSetColumnsHaveWidth_ShouldMergeWidthsWithSheetWidthsTakingPrecedence() {
        RecordSetTemplate<(int Id, string Name, int Age)> template = new([(1, "A", 20)]);
        template.Columns
            .Add("Id", x => x.Id, 8)
            .Add("Name", x => x.Name, 30)
            .Add("Age", x => x.Age);
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.SetColumnWidth(1, 40).SetColumnWidth(5, 10);
        sheet.AddTemplate(template);

        SheetLayout sut = new(sheet);

        Assert.That(
            sut.ColumnWidths,
            Is.EquivalentTo(new Dictionary<int, double> { [0] = 8, [1] = 40, [5] = 10 })
        );
    }

    [Test]
    public void Constructor_NoTemplateWidths_ShouldExposeSheetWidths() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.SetColumnWidth(0, 15);
        sheet.AddTemplate(CreateRecordSet());

        SheetLayout sut = new(sheet);

        Assert.That(sut.ColumnWidths, Is.EquivalentTo(new Dictionary<int, double> { [0] = 15 }));
    }

    [Test]
    public void Constructor_RepeatHeaderRowsNotEnabled_ShouldBeNull() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRecordSet());
        sheet.RepeatHeaderRows = new RowRange(0, 1);

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.Null);
    }

    [Test]
    public void Constructor_RepeatHeaderRowsEnabledWithTitleGridAboveTwoLevelRecordSet_ShouldUseHeaderRowsAfterGrid() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateGrid(2)).AddTemplate(CreateTwoLevelRecordSet()).SetRepeatHeaderRowsEnabled();

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.EqualTo(new RowRange(2, 2)));
    }

    [Test]
    public void Constructor_RepeatHeaderRowsEnabledWithSingleRecordSet_ShouldUseItsHeaderRows() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRecordSet()).SetRepeatHeaderRowsEnabled();

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.EqualTo(new RowRange(0, 1)));
    }

    [Test]
    public void Constructor_RepeatHeaderRowsEnabledWithSingleDataTable_ShouldUseHeaderRow() {
        System.Data.DataTable dataTable = new();
        dataTable.Columns.Add("Id", typeof(int));
        dataTable.Rows.Add(1);
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(new DataTableTemplate(dataTable)).SetRepeatHeaderRowsEnabled();

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.EqualTo(new RowRange(0, 1)));
    }

    [Test]
    public void Constructor_RepeatHeaderRowsEnabledWithMultipleTables_ShouldUseFirstTable() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRecordSet()).AddTemplate(CreateTwoLevelRecordSet()).SetRepeatHeaderRowsEnabled();

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.EqualTo(new RowRange(0, 1)));
    }

    [Test]
    public void Constructor_RepeatHeaderRowsSpecified_ShouldReturnSpecifiedRowsAsIs() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateGrid(2)).AddTemplate(CreateRecordSet()).SetRepeatHeaderRows(new RowRange(1, 1));

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.EqualTo(new RowRange(1, 1)));
    }

    [Test]
    public void Constructor_RepeatHeaderRowsSpecifiedInvalid_ShouldPassThroughForDiagnostics() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRecordSet()).SetRepeatHeaderRows(new RowRange(-1, 0));

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.EqualTo(new RowRange(-1, 0)));
    }

    [Test]
    public void Constructor_RepeatHeaderRowsEnabledWithoutTable_ShouldBeNull() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateTitleGrid()).SetRepeatHeaderRowsEnabled();

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.Null);
    }

    [Test]
    public void Constructor_RepeatHeaderRowsEnabledWithTableInsideMergedTemplate_ShouldBeNull() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(new MergedTemplate([CreateRecordSet()])).SetRepeatHeaderRowsEnabled();

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.Null);
    }

    [Test]
    public void Constructor_RepeatHeaderRowsEnabledWithRecordSetWithoutColumns_ShouldBeNullAndSkipOtherTables() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(new RecordSetTemplate<(int Id, string Name)>([(1, "A")]))
            .AddTemplate(CreateRecordSet())
            .SetRepeatHeaderRowsEnabled();

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.Null);
    }

    [Test]
    public void Constructor_RepeatHeaderRowsEnabledWithDataTableWithoutColumns_ShouldBeNull() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(new DataTableTemplate(new System.Data.DataTable())).SetRepeatHeaderRowsEnabled();

        SheetLayout sut = new(sheet);

        Assert.That(sut.RepeatHeaderRows, Is.Null);
    }

    [Test]
    public void Constructor_TemplatesStartOnNewPage_ShouldUseRowOffsetsOfMarkedTemplates() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRows(2)).AddTemplate(CreateRows(5), true).AddTemplate(CreateRows(4), true);

        SheetLayout sut = new(sheet);

        Assert.That(sut.PageBreakRows, Is.EqualTo(new[] { 2, 7 }));
    }

    [Test]
    public void Constructor_RecordSetsStartOnNewPage_ShouldUseExpandedFirstRowOfEachRecordSet() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateGrid(2))
            .AddTemplate(CreateRecordSet(), true)
            .AddTemplate(CreateTwoLevelRecordSet(), true);

        SheetLayout sut = new(sheet);

        // 標題 Grid 2 列，第一個 RecordSet 為 1 列標題加 2 列資料
        Assert.That(sut.PageBreakRows, Is.EqualTo(new[] { 2, 5 }));
    }

    [Test]
    public void Constructor_NoTemplateStartsOnNewPage_ShouldHaveEmptyPageBreakRows() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRows(2)).AddTemplate(CreateRows(3));

        SheetLayout sut = new(sheet);

        Assert.That(sut.PageBreakRows, Is.Empty);
    }

    [Test]
    public void Constructor_FirstTemplateStartsOnNewPage_ShouldNotCreatePageBreak() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRows(2), true).AddTemplate(CreateRows(3));

        SheetLayout sut = new(sheet);

        Assert.That(sut.PageBreakRows, Is.Empty);
    }

    [Test]
    public void Constructor_EmptyTemplateAtTheEndStartsOnNewPage_ShouldNotCreatePageBreakAfterLastRow() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRows(2)).AddTemplate(CreateRows(3)).AddTemplate(CreateRows(0), true);

        SheetLayout sut = new(sheet);

        Assert.That(sut.PageBreakRows, Is.Empty);
    }

    [Test]
    public void Constructor_EmptyTemplateStartsOnNewPageBeforeAnotherTemplate_ShouldBreakAtNextTemplate() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRows(2)).AddTemplate(CreateRows(0), true).AddTemplate(CreateRows(3));

        SheetLayout sut = new(sheet);

        Assert.That(sut.PageBreakRows, Is.EqualTo(new[] { 2 }));
    }

    [Test]
    public void Constructor_AdjacentMarkedTemplatesOnSameRow_ShouldCreateSinglePageBreak() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRows(2)).AddTemplate(CreateRows(0), true).AddTemplate(CreateRows(3), true);

        SheetLayout sut = new(sheet);

        Assert.That(sut.PageBreakRows, Is.EqualTo(new[] { 2 }));
    }

    [Test]
    public void Constructor_PageBreakTemplateInsideMergedTemplate_ShouldUseMergedTemplateRowsAsOneTemplate() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        sheet.AddTemplate(CreateRows(2))
            .AddTemplate(new MergedTemplate([CreateRows(1), CreateRows(2)]), true)
            .AddTemplate(CreateRows(1), true);

        SheetLayout sut = new(sheet);

        Assert.That(sut.PageBreakRows, Is.EqualTo(new[] { 2, 5 }));
    }

    private static StubSheetTemplate CreateRows(int rowCount) {
        return new StubSheetTemplate(new TemplateLayout([], rowCount, new Dictionary<int, double?>()));
    }

    private static GridTemplate CreateGrid(int rowCount) {
        return new GridTemplate().CreateCell("Title", columnSpan: 2, rowSpan: rowCount);
    }

    private static RecordSetTemplate<(int Id, string Name)> CreateTwoLevelRecordSet() {
        RecordSetTemplate<(int Id, string Name)> template = new([(1, "A"), (2, "B")]);
        template.Columns.Add("Group");
        template.Columns.GetLastColumn().ChildColumns
            .Add("Id", x => x.Id)
            .Add("Name", x => x.Name);
        return template;
    }

    private static GridTemplate CreateTitleGrid() {
        return new GridTemplate().CreateCell("Title", columnSpan: 2);
    }

    private static RecordSetTemplate<(int Id, string Name)> CreateRecordSet() {
        RecordSetTemplate<(int Id, string Name)> template = new([(1, "A"), (2, "B")]);
        template.Columns
            .Add("Id", x => x.Id)
            .Add("Name", x => x.Name);
        return template;
    }

    private sealed class StubSheetTemplate(TemplateLayout layout) : ISheetTemplate {
        public int ColumnSpan => 0;

        public int RowSpan => layout.RowSpan;

        public TemplateLayout GetLayout() => layout;
    }

    private sealed class NullRenderer : ISpreadsheetRenderer {
        public string ContentType => "application/test";

        public string FileNameExtension => ".test";

        public byte[] Render(IEnumerable<SheetLayout> layouts) => [];
    }

    [Test]
    public void Constructor_WithOutlineAfterAnotherTemplate_ShouldShiftRowsAndKeepSummaryPosition() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet();
        sheet.SetOutlineSummaryPosition(OutlineSummaryPosition.Above);
        sheet.AddTemplate(new GridTemplate().CreateRow().CreateCell("title"));
        RecordSetTemplate<Tuple<int>> records = new([Tuple.Create(0), Tuple.Create(1)]) {
            RecordOutlineLevelSelector = x => x.Item1
        };
        records.Columns.Add("Value", x => x.Item1);
        sheet.AddTemplate(records);

        SheetLayout layout = new(sheet);

        using (Assert.EnterMultipleScope()) {
            Assert.That(layout.RowOutlineLevels, Is.EquivalentTo(new Dictionary<int, int> { [3] = 1 }));
            Assert.That(layout.OutlineSummaryPosition, Is.EqualTo(OutlineSummaryPosition.Above));
        }
    }
}
