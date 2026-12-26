using System.Drawing;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class SheetDefinitionTests {
    [Test]
    public void CreateSheet_ShouldInitializeDefaultState() {
        SpreadsheetDocument document = new(new NullRenderer());

        SheetDefinition sut = document.CreateSheet("Sheet1");

        Assert.Multiple(() => {
            Assert.That(sut.SheetName, Is.EqualTo("Sheet1"));
            Assert.That(sut.Password, Is.Null);
            Assert.That(sut.FreezePanes, Is.Null);
            Assert.That(sut.IsAutoFilterEnabled, Is.False);
            Assert.That(sut.IsRepeatHeaderRowsEnabled, Is.False);
            Assert.That(sut.RepeatHeaderRows, Is.Null);
            Assert.That(sut.PageSettings, Is.Not.Null);
            Assert.That(sut.PageSettings.FitToPagesWide, Is.Null);
            Assert.That(sut.ColumnWidths, Is.Empty);
            Assert.That(sut.Templates, Is.Empty);
            Assert.That(sut.Metadata, Is.Empty);
        });
    }

    [Test]
    public void SetFreezePanes_ShouldStoreColumnAndRow() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");

        sut.SetFreezePanes(0, 2);

        Assert.That(sut.FreezePanes, Is.EqualTo(new Point(0, 2)));
    }

    [Test]
    public void SetAutoFilterEnabled_ShouldStoreTrue() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");

        sut.SetAutoFilterEnabled();

        Assert.That(sut.IsAutoFilterEnabled, Is.True);
    }

    [Test]
    public void SetAutoFilterEnabled_WhenFalse_ShouldStoreFalse() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");
        sut.SetAutoFilterEnabled();

        sut.SetAutoFilterEnabled(false);

        Assert.That(sut.IsAutoFilterEnabled, Is.False);
    }

    [Test]
    public void SetPrintArea_ShouldStoreRangeAndReturnSameSheet() {
        SheetDefinition sut = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");

        SheetDefinition result = sut.SetPrintArea(new CellRange(0, 1, 4, 10));

        using (Assert.EnterMultipleScope()) {
            Assert.That(result, Is.SameAs(sut));
            Assert.That(sut.PrintArea, Is.EqualTo(new CellRange(0, 1, 4, 10)));
        }
    }

    [Test]
    public void SetPrintArea_InvalidRange_ShouldStoreWithoutThrowing() {
        SheetDefinition sut = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");

        sut.SetPrintArea(new CellRange(-1, 0, 1, 0));

        Assert.That(sut.PrintArea, Is.EqualTo(new CellRange(-1, 0, 1, 0)));
    }

    [Test]
    public void PrintArea_ShouldDefaultToNullAndBeClearedByNull() {
        SheetDefinition sut = new SpreadsheetDocument(new NullRenderer()).CreateSheet("Sheet1");
        CellRange? initial = sut.PrintArea;
        sut.SetPrintArea(new CellRange(0, 0, 1, 1));

        sut.PrintArea = null;

        using (Assert.EnterMultipleScope()) {
            Assert.That(initial, Is.Null);
            Assert.That(sut.PrintArea, Is.Null);
        }
    }

    [Test]
    public void SetRepeatHeaderRows_ShouldStoreRowsAndEnable() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");

        SheetDefinition result = sut.SetRepeatHeaderRows(new RowRange(0, 2));

        using (Assert.EnterMultipleScope()) {
            Assert.That(result, Is.SameAs(sut));
            Assert.That(sut.IsRepeatHeaderRowsEnabled, Is.True);
            Assert.That(sut.RepeatHeaderRows, Is.EqualTo(new RowRange(0, 2)));
        }
    }

    [Test]
    public void SetRepeatHeaderRowsEnabled_ShouldStoreTrueAndKeepRowsUnset() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");

        sut.SetRepeatHeaderRowsEnabled();

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.IsRepeatHeaderRowsEnabled, Is.True);
            Assert.That(sut.RepeatHeaderRows, Is.Null);
        }
    }

    [Test]
    public void SetRepeatHeaderRowsEnabled_WhenFalse_ShouldStoreFalse() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");
        sut.SetRepeatHeaderRowsEnabled();

        sut.SetRepeatHeaderRowsEnabled(false);

        Assert.That(sut.IsRepeatHeaderRowsEnabled, Is.False);
    }

    [Test]
    public void AddTemplate_WithStartsOnNewPage_ShouldRecordTemplateIndexes() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");

        sut.AddTemplate(new StubTemplate())
            .AddTemplate(new StubTemplate(), true)
            .AddTemplate(new StubTemplate(), true);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.Templates, Has.Count.EqualTo(3));
            Assert.That(sut.PageBreakTemplateIndexes, Is.EqualTo(new[] { 1, 2 }));
        }
    }

    [Test]
    public void AddTemplate_WithStartsOnNewPageFalse_ShouldBehaveLikeAddTemplate() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");

        sut.AddTemplate(new StubTemplate(), false);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.Templates, Has.Count.EqualTo(1));
            Assert.That(sut.PageBreakTemplateIndexes, Is.Empty);
        }
    }

    [Test]
    public void AddTemplate_WithoutStartsOnNewPage_ShouldNotRecordPageBreaks() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");

        sut.AddTemplate(new StubTemplate()).AddTemplates(new StubTemplate(), new StubTemplate());

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.Templates, Has.Count.EqualTo(3));
            Assert.That(sut.PageBreakTemplateIndexes, Is.Empty);
        }
    }

    [Test]
    public void AddTemplate_FirstTemplateStartsOnNewPage_ShouldRecordIndexZero() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");

        sut.AddTemplate(new StubTemplate(), true);

        Assert.That(sut.PageBreakTemplateIndexes, Is.EqualTo(new[] { 0 }));
    }

    [Test]
    public void SetColumnWidth_ShouldStoreConfiguredWidth() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");

        sut.SetColumnWidth(1, 24d);

        Assert.That(sut.ColumnWidths[1], Is.EqualTo(24d));
    }

    [Test]
    public void AddTemplateAndAddTemplates_ShouldAppendTemplatesInOrder() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");
        ISheetTemplate first = Substitute.For<ISheetTemplate>();
        ISheetTemplate second = Substitute.For<ISheetTemplate>();
        ISheetTemplate third = Substitute.For<ISheetTemplate>();

        sut.AddTemplate(first);
        sut.AddTemplates(second, third);

        Assert.That(sut.Templates, Is.EqualTo(new[] { first, second, third }));
    }

    [Test]
    public void Metadata_ShouldBeMutableDictionary() {
        SpreadsheetDocument document = new(new NullRenderer());
        SheetDefinition sut = document.CreateSheet("Sheet1");

        sut.Metadata["key"] = "value";

        Assert.That(sut.Metadata["key"], Is.EqualTo("value"));
    }

    private sealed class StubTemplate : ISheetTemplate {
        public int ColumnSpan => 0;

        public int RowSpan => 0;

        public TemplateLayout GetLayout() => new([], 0, new Dictionary<int, double?>());
    }

    private sealed class NullRenderer : ISpreadsheetRenderer {
        public string ContentType => "application/test";

        public string FileNameExtension => ".test";

        public byte[] Render(IEnumerable<SheetLayout> contexts) => [];
    }

    [Test]
    public void SetOutlineSummaryPosition_ShouldSetPositionAndReturnSameSheet() {
        SheetDefinition sheet = new SpreadsheetDocument(new NullRenderer()).CreateSheet();
        OutlineSummaryPosition initial = sheet.OutlineSummaryPosition;

        SheetDefinition result = sheet.SetOutlineSummaryPosition(OutlineSummaryPosition.Above);

        using (Assert.EnterMultipleScope()) {
            Assert.That(initial, Is.EqualTo(OutlineSummaryPosition.Below));
            Assert.That(sheet.OutlineSummaryPosition, Is.EqualTo(OutlineSummaryPosition.Above));
            Assert.That(result, Is.SameAs(sheet));
        }
    }
}
