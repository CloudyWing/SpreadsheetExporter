using System.Drawing;
using CloudyWing.SpreadsheetExporter.Exceptions;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.Json;
using CloudyWing.SpreadsheetExporter.Templates.RecordSet;

namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class SpreadsheetDocumentTests {
    private const int PageBreakLimit = 1024;
    private static readonly byte[] ExportedBytes = [0x48, 0x65, 0x6C, 0x6C, 0x6F];

    [Test]
    public void Constructor_RendererIsNull_ShouldThrowArgumentNullException() {
        Assert.That(
            () => new SpreadsheetDocument(null!),
            Throws.TypeOf<ArgumentNullException>().And.Property(nameof(ArgumentNullException.ParamName)).EqualTo("renderer")
        );
    }

    [Test]
    public void ContentMetadata_ShouldExposeRendererValues() {
        SpreadsheetDocument sut = new(new FakeRenderer());

        Assert.Multiple(() => {
            Assert.That(sut.ContentType, Is.EqualTo(FakeRenderer.ExpectedContentType));
            Assert.That(sut.FileNameExtension, Is.EqualTo(FakeRenderer.ExpectedFileNameExtension));
        });
    }

    [Test]
    public void LastSheet_WhenNoSheetsExist_ShouldCreateDefaultSheet() {
        SpreadsheetDocument sut = new(new FakeRenderer());

        SheetDefinition sheet = sut.LastSheet;

        Assert.Multiple(() => {
            Assert.That(sheet, Is.SameAs(sut.GetSheet(0)));
            Assert.That(sheet.SheetName, Is.EqualTo("工作表1"));
        });
    }

    [Test]
    public void CreateSheet_WhenDuplicateNameProvided_ShouldGenerateUniqueName() {
        SpreadsheetDocument sut = new(new FakeRenderer());

        SheetDefinition firstSheet = sut.CreateSheet("Sales");
        SheetDefinition secondSheet = sut.CreateSheet("Sales");

        Assert.Multiple(() => {
            Assert.That(firstSheet.SheetName, Is.EqualTo("Sales"));
            Assert.That(secondSheet.SheetName, Is.EqualTo("Sales(1)"));
        });
    }

    [Test]
    public void CreateSheet_WhenNameDiffersOnlyByCase_ShouldGenerateUniqueName() {
        SpreadsheetDocument sut = new(new FakeRenderer());

        sut.CreateSheet("Sales");
        SheetDefinition secondSheet = sut.CreateSheet("SALES");

        Assert.That(secondSheet.SheetName, Is.EqualTo("SALES(1)"));
    }

    [Test]
    public void GetSheet_WhenIndexIsOutOfRange_ShouldThrowArgumentOutOfRangeException() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        sut.CreateSheet("Sheet1");

        ArgumentOutOfRangeException? exception = Assert.Throws<ArgumentOutOfRangeException>(() => sut.GetSheet(1));

        Assert.Multiple(() => {
            Assert.That(exception!.ParamName, Is.EqualTo("index"));
            Assert.That(exception!.ActualValue, Is.EqualTo(1));
            Assert.That(exception!.Message, Does.Contain("Index must be between 0 and 0."));
        });
    }

    [Test]
    public void TryGetSheet_WhenIndexIsValid_ShouldReturnTrueAndSheet() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        SheetDefinition expected = sut.CreateSheet("Sheet1");

        bool result = sut.TryGetSheet(0, out SheetDefinition? actual);

        Assert.Multiple(() => {
            Assert.That(result, Is.True);
            Assert.That(actual, Is.SameAs(expected));
        });
    }

    [Test]
    public void TryGetSheet_WhenReturnsTrue_ShouldExposeNonNullSheet() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        sut.CreateSheet("Sheet1");

        string? sheetName = sut.TryGetSheet(0, out SheetDefinition? sheet) ? sheet.SheetName : null;

        Assert.That(sheetName, Is.EqualTo("Sheet1"));
    }

    [Test]
    public void TryGetSheet_WhenIndexIsInvalid_ShouldReturnFalseAndNull() {
        SpreadsheetDocument sut = new(new FakeRenderer());

        bool result = sut.TryGetSheet(0, out SheetDefinition? actual);

        Assert.Multiple(() => {
            Assert.That(result, Is.False);
            Assert.That(actual, Is.Null);
        });
    }

    [Test]
    public void Export_WhenNoSheetsExist_ShouldThrowSheetDefinitionNotFoundException() {
        SpreadsheetDocument sut = new(new FakeRenderer());

        Assert.That(() => sut.Export(), Throws.TypeOf<SheetDefinitionNotFoundException>());
    }

    [Test]
    public void Export_ShouldPassResolvedLayoutsToRenderer() {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer) {
            DefaultFont = new CellFont("Calibri", 11)
        };

        SheetDefinition sheet = sut.CreateSheet("Orders", 18);
        sheet.Password = "sheet-password";
        sheet.Metadata["source"] = "unit-test";
        sheet.SetColumnWidth(0, 24d);
        sheet.FreezePanes = new Point(0, 1);
        sheet.IsAutoFilterEnabled = true;
        sheet.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [new Cell {
                Point = new Point(1, 2),
                Size = new Size(1, 1),
                ValueGenerator = (_, _) => "value"
            }],
            3,
            new Dictionary<int, double?> { [0] = 12d, [1] = null, [2] = 16d }
        )));

        byte[] result = sut.Export();
        SheetLayout layout = renderer.RenderedLayouts!.Single();

        Assert.Multiple(() => {
            Assert.That(result, Is.EqualTo(ExportedBytes));
            Assert.That(layout.SheetName, Is.EqualTo("Orders"));
            Assert.That(layout.DefaultRowHeight, Is.EqualTo(18d));
            Assert.That(layout.Password, Is.EqualTo("sheet-password"));
            Assert.That(layout.IsProtected, Is.True);
            Assert.That(layout.DefaultFont, Is.EqualTo(sut.DefaultFont));
            Assert.That(layout.ColumnWidths[0], Is.EqualTo(24d));
            Assert.That(layout.RowHeights[0], Is.EqualTo(12d));
            Assert.That(layout.Cells, Has.Count.EqualTo(1));
            Assert.That(layout.FreezePanes, Is.EqualTo(new Point(0, 1)));
            Assert.That(layout.IsAutoFilterEnabled, Is.True);
            Assert.That(layout.Metadata, Is.SameAs(sheet.Metadata));
            Assert.That(layout.Metadata["source"], Is.EqualTo("unit-test"));
        });
    }

    [Test]
    public void GetLayoutDiagnostics_WithOverlappingCells_ShouldReturnDiagnostic() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        SheetDefinition sheet = sut.CreateSheet("Diagnostics");
        sheet.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(0, 0),
                    Size = new Size(2, 1),
                    ValueGenerator = (_, _) => "A"
                },
                new Cell {
                    Point = new Point(1, 0),
                    Size = new Size(1, 1),
                    ValueGenerator = (_, _) => "B"
                }
            ],
            1,
            new Dictionary<int, double?>()
        )));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.OverlappingCellRange));
            Assert.That(diagnostics[0].Range, Is.EqualTo(new CellRange(1, 0, 1, 1)));
            Assert.That(diagnostics[0].Source?.SheetName, Is.EqualTo("Diagnostics"));
        }
    }

    [Test]
    public void GetLayoutDiagnostics_WithInvalidRangeAndDimension_ShouldReturnDiagnostics() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        SheetDefinition sheet = sut.CreateSheet("Diagnostics");
        sheet.SetColumnWidth(-1, 12d);
        sheet.SetColumnWidth(1, -5d);
        sheet.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(-1, 0),
                    Size = new Size(1, 1),
                    ValueGenerator = (_, _) => "A"
                }
            ],
            1,
            new Dictionary<int, double?> {
                [0] = -5d
            }
        )));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics.Select(x => x.Code), Does.Contain(LayoutDiagnosticCodes.InvalidCellRange));
            Assert.That(diagnostics.Select(x => x.Code).Count(x => x == LayoutDiagnosticCodes.InvalidDimension), Is.EqualTo(3));
        }
    }

    [Test]
    public void GetLayoutDiagnostics_WithValueAndFormula_ShouldReturnDiagnostic() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        SheetDefinition sheet = sut.CreateSheet("Diagnostics");
        sheet.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(0, 0),
                    Size = new Size(1, 1),
                    ValueGenerator = (_, _) => "A",
                    FormulaGenerator = (_, _) => "SUM(A1:A2)"
                }
            ],
            1,
            new Dictionary<int, double?>()
        )));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.ValueAndFormulaConflict));
            Assert.That(diagnostics[0].Range, Is.EqualTo(new CellRange(0, 0, 1, 1)));
        }
    }

    [Test]
    public void GetLayoutDiagnostics_WithValueAndFormula_ShouldNotInvokeGenerators() {
        bool valueGeneratorInvoked = false;
        bool formulaGeneratorInvoked = false;
        SpreadsheetDocument sut = new(new FakeRenderer());
        SheetDefinition sheet = sut.CreateSheet("Diagnostics");
        sheet.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(0, 0),
                    Size = new Size(1, 1),
                    ValueGenerator = (_, _) => {
                        valueGeneratorInvoked = true;
                        return "A";
                    },
                    FormulaGenerator = (_, _) => {
                        formulaGeneratorInvoked = true;
                        return "SUM(A1:A2)";
                    }
                }
            ],
            1,
            new Dictionary<int, double?>()
        )));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(valueGeneratorInvoked, Is.False);
            Assert.That(formulaGeneratorInvoked, Is.False);
        }
    }

    [Test]
    public void ValidateLayout_WithDiagnostics_ShouldThrowSpreadsheetLayoutException() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        SheetDefinition sheet = sut.CreateSheet("Diagnostics");
        sheet.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(0, 0),
                    Size = new Size(0, 1),
                    ValueGenerator = (_, _) => "A"
                }
            ],
            1,
            new Dictionary<int, double?>()
        )));

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(() => sut.ValidateLayout());

        using (Assert.EnterMultipleScope()) {
            Assert.That(exception, Is.Not.Null);
            Assert.That(exception!.Diagnostics, Has.Count.EqualTo(1));
            Assert.That(exception.Diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.InvalidCellRange));
        }
    }

    [TestCase("")]
    [TestCase("   ")]
    [TestCase("1234567890123456789012345678901X")]
    [TestCase("Q1[Sales]")]
    [TestCase("A:B")]
    [TestCase("A*B")]
    [TestCase("A?B")]
    [TestCase("A/B")]
    [TestCase("A\\B")]
    [TestCase("'Quoted")]
    [TestCase("Quoted'")]
    public void GetLayoutDiagnostics_WithInvalidSheetName_ShouldReturnInvalidSheetNameDiagnostic(string sheetName) {
        SpreadsheetDocument sut = new(new FakeRenderer());
        sut.CreateSheet("Valid").SetSheetName(sheetName);

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.InvalidSheetName));
            Assert.That(diagnostics[0].Source!.Path, Is.EqualTo("Sheets[0].SheetName"));
        }
    }

    [TestCase("Sales")]
    [TestCase("1234567890123456789012345678901")]
    [TestCase("It's fine")]
    public void GetLayoutDiagnostics_WithValidSheetName_ShouldReturnEmpty(string sheetName) {
        SpreadsheetDocument sut = new(new FakeRenderer());
        sut.CreateSheet(sheetName);

        Assert.That(sut.GetLayoutDiagnostics(), Is.Empty);
    }

    [Test]
    public void GetLayoutDiagnostics_WithSheetRenamedToCaseInsensitiveDuplicate_ShouldReturnDuplicateSheetNameDiagnostic() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        sut.CreateSheet("Sales");
        sut.CreateSheet("Orders").SetSheetName("sales");

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.DuplicateSheetName));
            Assert.That(diagnostics[0].Source!.SheetIndex, Is.EqualTo(1));
            Assert.That(diagnostics[0].Message, Does.Contain("index 0"));
        }
    }

    [Test]
    public void GetLayoutDiagnostics_WithInvalidAutoFilterRange_ShouldReturnInvalidCellRangeDiagnostic() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        sut.CreateSheet("Filter").SetAutoFilterRange(new CellRange(0, -1, 2, 2));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.InvalidCellRange));
            Assert.That(diagnostics[0].Source!.Path, Is.EqualTo("Sheets[0].AutoFilterRange"));
        }
    }

    [Test]
    public void Export_WithLayoutDiagnostics_ShouldNotRunValidation() {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        SheetDefinition sheet = sut.CreateSheet("Diagnostics");
        sheet.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(0, 0),
                    Size = new Size(0, 1),
                    ValueGenerator = (_, _) => "A"
                }
            ],
            1,
            new Dictionary<int, double?>()
        )));

        byte[] result = sut.Export();

        using (Assert.EnterMultipleScope()) {
            Assert.That(result, Is.EqualTo(ExportedBytes));
            Assert.That(renderer.RenderedLayouts, Has.Count.EqualTo(1));
        }
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WhenRendererDoesNotExposeCapabilities_ShouldReturnEmpty() {
        SpreadsheetDocument sut = CreateDocumentUsingAllCapabilities(new FakeRenderer());

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        Assert.That(diagnostics, Is.Empty);
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithUnsupportedUsedCapabilities_ShouldReturnDiagnostics() {
        SpreadsheetDocument sut = CreateDocumentUsingAllCapabilities(
            new CapabilityRenderer(new RendererCapabilities())
        ).SetFormulaDiagnosticsEnabled();

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();
        string[] messages = diagnostics.Select(x => x.Message).ToArray();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(18));
            Assert.That(
                diagnostics.Select(x => x.Code),
                Is.All.EqualTo(LayoutDiagnosticCodes.UnsupportedRendererCapability)
            );
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsMultipleSheets)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsStyles)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsMergedCells)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsFormulas)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsDataValidation)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsHyperlinks)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsFreezePanes)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsAutoFilter)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsWorksheetProtection)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsPageSettings)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsCellBorderSides)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsRowOutlines)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsImages)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsHeaderFooter)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsPageMargins)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsDocumentProperties)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsPrintArea)));
            Assert.That(messages, Has.Some.Contains(nameof(RendererCapabilities.SupportsFormulaDiagnostics)));
        }
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithoutBorderSidesAndNoSupport_ShouldNotReportBorderSides() {
        SpreadsheetDocument sut = new(new CapabilityRenderer(new RendererCapabilities { SupportsStyles = true }));
        sut.CreateSheet().AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [new Cell { Point = new Point(0, 0), CellStyleGenerator = (_, _) => new CellStyle(HasBorder: true) }],
            1,
            new Dictionary<int, double?>()
        )));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        Assert.That(diagnostics, Is.Empty);
    }

    [Test]
    public void FromJson_WithBorderSidesOnNamedStyle_ShouldKeepClearOrOverrideEachSide() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson("""
            [
              {
                "Styles": {
                  "boxed": { "TopBorderStyle": "Thick", "BottomBorderStyle": "Thick", "LeftBorderStyle": "Thick" }
                },
                "Templates": [
                  {
                    "Type": "Grid",
                    "Rows": [
                      {
                        "Cells": [
                          {
                            "StyleName": "boxed",
                            "Style": { "BottomBorderStyle": null, "LeftBorderStyle": "None", "RightBorderStyle": 1 }
                          }
                        ]
                      }
                    ]
                  }
                ]
              }
            ]
            """);

        CellStyle style = sut.GetSheet(0).Templates.Single().GetLayout().Cells.Single().GetCellStyle();
        using (Assert.EnterMultipleScope()) {
            Assert.That(style.TopBorderStyle, Is.EqualTo(BorderLineStyle.Thick));
            Assert.That(style.BottomBorderStyle, Is.Null);
            Assert.That(style.LeftBorderStyle, Is.EqualTo(BorderLineStyle.None));
            Assert.That(style.RightBorderStyle, Is.EqualTo(BorderLineStyle.Thin));
        }
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithSupportedUsedCapabilities_ShouldReturnEmpty() {
        RendererCapabilities capabilities = new() {
            SupportsStyles = true,
            SupportsMergedCells = true,
            SupportsFormulas = true,
            SupportsDataValidation = true,
            SupportsHyperlinks = true,
            SupportsFreezePanes = true,
            SupportsAutoFilter = true,
            SupportsMultipleSheets = true,
            SupportsWorksheetProtection = true,
            SupportsPageSettings = true,
            SupportsCellBorderSides = true,
            SupportsRowOutlines = true,
            SupportsImages = true,
            SupportsHeaderFooter = true,
            SupportsPageMargins = true,
            SupportsDocumentProperties = true,
            SupportsPrintArea = true,
            SupportsFormulaDiagnostics = true
        };
        SpreadsheetDocument sut = CreateDocumentUsingAllCapabilities(new CapabilityRenderer(capabilities))
            .SetFormulaDiagnosticsEnabled();

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        Assert.That(diagnostics, Is.Empty);
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithManyHyperlinksAndNoSupport_ShouldReportOnce() {
        SpreadsheetDocument sut = new(new CapabilityRenderer(new RendererCapabilities()));
        AddHyperlinkSheet(sut, "Main", [.. Enumerable.Repeat<CellHyperlink?>(new ExternalHyperlink("https://example.com"), 100)]);

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.UnsupportedRendererCapability));
            Assert.That(diagnostics[0].Message, Does.Contain(nameof(RendererCapabilities.SupportsHyperlinks)));
        }
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithoutHyperlinks_ShouldNotReportHyperlinkCapability() {
        SpreadsheetDocument sut = new(new CapabilityRenderer(new RendererCapabilities()));
        sut.CreateSheet("Main").AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [new Cell { Point = new Point(0, 0), ValueGenerator = (_, _) => "A" }],
            1,
            new Dictionary<int, double?>()
        )));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        Assert.That(diagnostics, Is.Empty);
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithGeneratorReturningNull_ShouldStillReportHyperlinkCapability() {
        SpreadsheetDocument sut = new(new CapabilityRenderer(new RendererCapabilities()));
        AddHyperlinkSheet(sut, "Main", [null]);

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        Assert.That(diagnostics.Select(x => x.Message), Has.One.Contains(nameof(RendererCapabilities.SupportsHyperlinks)));
    }

    [Test]
    public void GetLayoutDiagnostics_WithMissingHyperlinkTarget_ShouldReportOnePerSourceSheetAndTarget() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        AddHyperlinkSheet(
            sut, "Main",
            new WorkbookHyperlink("dbo.Orderz"), new WorkbookHyperlink("dbo.Orderz"), new WorkbookHyperlink("dbo.Orderz")
        );
        AddHyperlinkSheet(sut, "dbo.Orders");

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.HyperlinkTargetSheetNotFound));
            Assert.That(diagnostics[0].Code, Is.EqualTo("SE-LAYOUT-007"));
            Assert.That(diagnostics[0].Source!.SheetName, Is.EqualTo("Main"));
            Assert.That(diagnostics[0].Message, Does.Contain("dbo.Orderz"));
            Assert.That(diagnostics[0].Range, Is.EqualTo(new CellRange(0, 0, 1, 1)));
        }
    }

    [Test]
    public void GetLayoutDiagnostics_WithDifferentMissingTargets_ShouldReportEachTarget() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        AddHyperlinkSheet(sut, "Main", new WorkbookHyperlink("Missing1"), new WorkbookHyperlink("Missing2"));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        Assert.That(diagnostics.Select(x => x.Code), Is.EqualTo(new[] {
            LayoutDiagnosticCodes.HyperlinkTargetSheetNotFound,
            LayoutDiagnosticCodes.HyperlinkTargetSheetNotFound
        }));
    }

    [Test]
    public void GetLayoutDiagnostics_WithMissingTargetInTwoSourceSheets_ShouldReportEachSourceSheet() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        AddHyperlinkSheet(sut, "First", new WorkbookHyperlink("Missing"));
        AddHyperlinkSheet(sut, "Second", new WorkbookHyperlink("Missing"));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        Assert.That(diagnostics.Select(x => x.Source!.SheetName), Is.EqualTo(new[] { "First", "Second" }));
    }

    [Test]
    public void ValidateLayout_WithMissingHyperlinkTarget_ShouldThrowWithDiagnostic() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        AddHyperlinkSheet(sut, "Main", new WorkbookHyperlink("dbo.Orderz"));
        AddHyperlinkSheet(sut, "dbo.Orders");

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(() => sut.ValidateLayout());

        Assert.That(
            exception!.Diagnostics.Select(x => x.Code),
            Has.Member(LayoutDiagnosticCodes.HyperlinkTargetSheetNotFound)
        );
    }

    [Test]
    public void Export_WithMissingHyperlinkTarget_ShouldNotValidateByDefault() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        AddHyperlinkSheet(sut, "Main", new WorkbookHyperlink("dbo.Orderz"));

        byte[] result = sut.Export();

        Assert.That(result, Is.EqualTo(ExportedBytes));
    }

    [Test]
    public void GetLayoutDiagnostics_WithGeneratorBranchingOnRowIndex_ShouldUseSameRowIndexAsRender() {
        List<(int Column, int Row)> calls = [];
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        SheetDefinition main = sut.CreateSheet("Main");
        main.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [new Cell { Point = new Point(0, 0), ValueGenerator = (_, _) => "A" }],
            3,
            new Dictionary<int, double?>()
        )));
        main.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(0, 0),
                    HyperlinkGenerator = (column, row) => {
                        calls.Add((column, row));
                        return row == 3 ? new WorkbookHyperlink("Missing") : null;
                    }
                }
            ],
            1,
            new Dictionary<int, double?>()
        )));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();
        (int Column, int Row)[] validationCalls = [.. calls];
        calls.Clear();
        sut.Export();
        Cell renderedCell = renderer.RenderedLayouts.Single().Cells.Single(x => x.HyperlinkGenerator is not null);
        CellHyperlink? rendered = renderedCell.GetHyperlink();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            // 版面診斷的目標檢查與錨點解析各呼叫一次；匯出時的結果已在 renderer 之前求值
            Assert.That(validationCalls, Is.EqualTo(new[] { (0, 3), (0, 3) }));
            Assert.That(calls, Is.EqualTo(new[] { (0, 3) }));
            Assert.That(rendered, Is.TypeOf<WorkbookHyperlink>());
        }
    }

    [TestCase("dbo.Orders")]
    [TestCase("DBO.ORDERS")]
    [TestCase("dbo.orders")]
    public void GetLayoutDiagnostics_WithExistingTargetIgnoringCase_ShouldNotReportDiagnostic(string target) {
        SpreadsheetDocument sut = new(new FakeRenderer());
        AddHyperlinkSheet(sut, "Main", new WorkbookHyperlink(target));
        AddHyperlinkSheet(sut, "dbo.Orders");

        Assert.That(sut.GetLayoutDiagnostics(), Is.Empty);
    }

    [Test]
    public void GetLayoutDiagnostics_WithExternalOrNullHyperlink_ShouldNotReportDiagnostic() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        AddHyperlinkSheet(sut, "Main", new ExternalHyperlink("https://example.com"), null);

        Assert.That(sut.GetLayoutDiagnostics(), Is.Empty);
    }

    [Test]
    public void GetLayoutDiagnostics_WithTargetOnLaterSheet_ShouldNotReportDiagnostic() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        AddHyperlinkSheet(sut, "Main", new WorkbookHyperlink("Later"));
        AddHyperlinkSheet(sut, "Later");

        Assert.That(sut.GetLayoutDiagnostics(), Is.Empty);
    }

    [Test]
    public void GetLayoutDiagnostics_WhenHyperlinkGeneratorThrows_ShouldPropagateException() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        sut.CreateSheet("Main").AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(0, 0),
                    HyperlinkGenerator = (_, _) => throw new InvalidOperationException("boom")
                }
            ],
            1,
            new Dictionary<int, double?>()
        )));

        Assert.Throws<InvalidOperationException>(() => sut.GetLayoutDiagnostics());
    }

    [Test]
    public void FromJson_WithFreezePanesAndAutoFilter_ShouldPopulateSheetDefinition() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "FreezePanes": { "Row": 2, "Column": 0 },
                "IsAutoFilterEnabled": true,
                "Templates": []
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);
        SheetDefinition sheet = sut.GetSheet(0);

        Assert.Multiple(() => {
            Assert.That(sheet.FreezePanes, Is.EqualTo(new Point(0, 2)));
            Assert.That(sheet.IsAutoFilterEnabled, Is.True);
        });
    }

    [Test]
    public void FromJson_WithoutFreezePanesAndAutoFilter_ShouldUseDefaults() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": []
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);
        SheetDefinition sheet = sut.GetSheet(0);

        Assert.Multiple(() => {
            Assert.That(sheet.FreezePanes, Is.Null);
            Assert.That(sheet.IsAutoFilterEnabled, Is.False);
        });
    }

    [TestCase("2", 2)]
    [TestCase("\"3\"", 3)]
    [TestCase("null", null)]
    public void FromJson_WithFitToPagesWide_ShouldPopulatePageSettings(string valueJson, int? expected) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""[ { "SheetName": "Data", "PageSettings": { "FitToPagesWide": {{valueJson}} }, "Templates": [] } ]""";

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);

        Assert.That(sut.GetSheet(0).PageSettings.FitToPagesWide, Is.EqualTo(expected));
    }

    [Test]
    public void FromJson_WithoutFitToPagesWide_ShouldLeaveItNull() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """[ { "SheetName": "Data", "PageSettings": { "PageOrientation": "Landscape" }, "Templates": [] } ]""";

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);

        Assert.That(sut.GetSheet(0).PageSettings.FitToPagesWide, Is.Null);
    }

    [TestCase("0", JsonDiagnosticCodes.InvalidValue)]
    [TestCase("-1", JsonDiagnosticCodes.InvalidValue)]
    [TestCase("true", JsonDiagnosticCodes.InvalidType)]
    [TestCase("1.5", JsonDiagnosticCodes.InvalidType)]
    public void FromJson_WithInvalidFitToPagesWide_ShouldThrowPathDiagnostic(string valueJson, string expectedCode) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""[ { "SheetName": "Data", "PageSettings": { "FitToPagesWide": {{valueJson}} }, "Templates": [] } ]""";

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(exception!.Message, Does.StartWith($"{expectedCode}: $[0].PageSettings.FitToPagesWide"));
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithOnlyFitToPagesWide_ShouldReportPageSettingsOnce() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new CapabilityRenderer(new RendererCapabilities()));
        sut.GetSheet(0).ConfigurePageSettings(x => x.FitToPagesWide = 1);

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.UnsupportedRendererCapability));
            Assert.That(diagnostics[0].Message, Does.Contain(nameof(RendererCapabilities.SupportsPageSettings)));
        }
    }

    [Test]
    public void FromJson_WithIsRepeatHeaderRowsEnabled_ShouldPopulateSheetDefinition() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """[ { "SheetName": "Data", "IsRepeatHeaderRowsEnabled": true, "Templates": [] } ]""";

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sheet.IsRepeatHeaderRowsEnabled, Is.True);
            Assert.That(sheet.RepeatHeaderRows, Is.Null);
        }
    }

    [Test]
    public void FromJson_WithRepeatHeaderRowsOnly_ShouldEnableRepeatHeaderRows() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """[ { "SheetName": "Data", "RepeatHeaderRows": { "Row": 1, "RowSpan": 2 }, "Templates": [] } ]""";

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sheet.RepeatHeaderRows, Is.EqualTo(new RowRange(1, 2)));
            Assert.That(sheet.IsRepeatHeaderRowsEnabled, Is.True);
        }
    }

    [Test]
    public void FromJson_WithRepeatHeaderRowsAndExplicitDisabled_ShouldKeepDisabled() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """
            [ { "SheetName": "Data", "IsRepeatHeaderRowsEnabled": false, "RepeatHeaderRows": { "Row": 1, "RowSpan": 2 }, "Templates": [] } ]
            """;

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sheet.RepeatHeaderRows, Is.EqualTo(new RowRange(1, 2)));
            Assert.That(sheet.IsRepeatHeaderRowsEnabled, Is.False);
        }
    }

    [Test]
    public void FromJson_WithNullRepeatHeaderRows_ShouldTreatAsUnset() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """[ { "SheetName": "Data", "RepeatHeaderRows": null, "Templates": [] } ]""";

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sheet.RepeatHeaderRows, Is.Null);
            Assert.That(sheet.IsRepeatHeaderRowsEnabled, Is.False);
        }
    }

    [TestCase("true", JsonDiagnosticCodes.InvalidType, "$[0].RepeatHeaderRows")]
    [TestCase("""{ "RowSpan": 1 }""", JsonDiagnosticCodes.MissingRequiredProperty, "$[0].RepeatHeaderRows.Row")]
    [TestCase("""{ "Row": 1 }""", JsonDiagnosticCodes.MissingRequiredProperty, "$[0].RepeatHeaderRows.RowSpan")]
    [TestCase("""{ "Row": -1, "RowSpan": 1 }""", JsonDiagnosticCodes.InvalidValue, "$[0].RepeatHeaderRows.Row")]
    [TestCase("""{ "Row": 0, "RowSpan": 0 }""", JsonDiagnosticCodes.InvalidValue, "$[0].RepeatHeaderRows.RowSpan")]
    [TestCase("""{ "Row": "x", "RowSpan": 1 }""", JsonDiagnosticCodes.InvalidType, "$[0].RepeatHeaderRows.Row")]
    public void FromJson_WithInvalidRepeatHeaderRows_ShouldThrowPathDiagnostic(
        string valueJson, string expectedCode, string expectedPath
    ) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""[ { "SheetName": "Data", "RepeatHeaderRows": {{valueJson}}, "Templates": [] } ]""";

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(exception!.Message, Does.StartWith($"{expectedCode}: {expectedPath}"));
    }

    [Test]
    public void FromJson_WithInvalidIsRepeatHeaderRowsEnabled_ShouldThrowPathDiagnostic() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """[ { "SheetName": "Data", "IsRepeatHeaderRowsEnabled": 5, "Templates": [] } ]""";

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(
            exception!.Message,
            Does.StartWith($"{JsonDiagnosticCodes.InvalidType}: $[0].IsRepeatHeaderRowsEnabled")
        );
    }

    [TestCase(-1, 1)]
    [TestCase(0, 0)]
    [TestCase(1, -2)]
    public void GetLayoutDiagnostics_WithInvalidRepeatHeaderRows_ShouldReportInvalidCellRange(int row, int rowSpan) {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeRenderer());
        sut.GetSheet(0).SetRepeatHeaderRows(new RowRange(row, rowSpan));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.InvalidCellRange));
            Assert.That(diagnostics[0].Source?.Path, Is.EqualTo("Sheets[0].RepeatHeaderRows"));
            Assert.That(diagnostics[0].Message, Does.Contain($"({row}, {rowSpan})"));
        }
    }

    [TestCase(1048575, 2)]
    [TestCase(int.MaxValue, 2)]
    public void GetLayoutDiagnostics_WithRepeatHeaderRowsBeyondWorksheetLimit_ShouldReportInvalidCellRange(
        int row, int rowSpan
    ) {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeRenderer());
        sut.GetSheet(0).SetRepeatHeaderRows(new RowRange(row, rowSpan));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.InvalidCellRange));
            Assert.That(diagnostics[0].Source?.Path, Is.EqualTo("Sheets[0].RepeatHeaderRows"));
        }
    }

    [Test]
    public void GetLayoutDiagnostics_WithRepeatHeaderRowsAtWorksheetLimit_ShouldReportNothing() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeRenderer());
        sut.GetSheet(0).SetRepeatHeaderRows(new RowRange(1048575, 1));

        Assert.That(sut.GetLayoutDiagnostics(), Is.Empty);
    }

    [Test]
    public void GetLayoutDiagnostics_WithCellBeyondWorksheetRowLimit_ShouldReturnInvalidCellRangeDiagnostic() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        SheetDefinition sheet = sut.CreateSheet("Diagnostics");
        sheet.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(0, 1048575),
                    Size = new Size(1, 2),
                    ValueGenerator = (_, _) => "A"
                }
            ],
            1048577,
            new Dictionary<int, double?>()
        )));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.InvalidCellRange));
            Assert.That(diagnostics[0].Range, Is.EqualTo(new CellRange(0, 1048575, 1, 2)));
        }
    }

    [Test]
    public void GetLayoutDiagnostics_WithAutoFilterRangeBeyondWorksheetLimit_ShouldReturnInvalidCellRangeDiagnostic() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        sut.CreateSheet("Filter").SetAutoFilterRange(new CellRange(16383, 0, 2, 1));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.InvalidCellRange));
            Assert.That(diagnostics[0].Source!.Path, Is.EqualTo("Sheets[0].AutoFilterRange"));
        }
    }

    [TestCase(16383, 0, 2, 1)]
    [TestCase(0, 1048575, 1, 2)]
    [TestCase(-1, 0, 1, 1)]
    [TestCase(0, -1, 1, 1)]
    [TestCase(0, 0, 0, 1)]
    [TestCase(0, 0, 1, 0)]
    public void GetLayoutDiagnostics_WithInvalidPrintArea_ShouldReportInvalidCellRange(
        int column, int row, int columnSpan, int rowSpan
    ) {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeRenderer());
        sut.GetSheet(0).SetPrintArea(new CellRange(column, row, columnSpan, rowSpan));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.InvalidCellRange));
            Assert.That(diagnostics[0].Range, Is.EqualTo(new CellRange(column, row, columnSpan, rowSpan)));
            Assert.That(diagnostics[0].Source?.Path, Is.EqualTo("Sheets[0].PrintArea"));
            Assert.That(
                diagnostics[0].Message,
                Is.EqualTo($"Print area ({column}, {row}, {columnSpan}, {rowSpan}) is invalid.")
            );
            Assert.That(
                () => sut.Export(new ExportOptions { ValidateLayout = true }),
                Throws.TypeOf<SpreadsheetLayoutException>()
            );
        }
    }

    [Test]
    public void GetDiagnostics_WithoutPrintArea_ShouldReportNothing() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new CapabilityRenderer(new RendererCapabilities()));

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.GetLayoutDiagnostics(), Is.Empty);
            Assert.That(sut.GetRendererCapabilityDiagnostics(), Is.Empty);
        }
    }

    [TestCase(1, 1)]
    [TestCase(0, 1)]
    public void GetRendererCapabilityDiagnostics_WithPrintAreaAndOnlyPageSettingsSupport_ShouldReportPrintArea(
        int columnSpan, int rowSpan
    ) {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(
            new CapabilityRenderer(new RendererCapabilities { SupportsPageSettings = true })
        );
        sut.GetSheet(0).SetPrintArea(new CellRange(0, 0, columnSpan, rowSpan));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Code, Is.EqualTo(LayoutDiagnosticCodes.UnsupportedRendererCapability));
            Assert.That(diagnostics[0].Message, Does.Contain(nameof(RendererCapabilities.SupportsPrintArea)));
            Assert.That(diagnostics[0].Range, Is.Null);
        }
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithPrintAreaAndNoPageSettingsSupport_ShouldReportNothing() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(
            new CapabilityRenderer(new RendererCapabilities { SupportsPrintArea = true })
        );
        sut.GetSheet(0).SetPrintArea(new CellRange(0, 0, 1, 1));

        Assert.That(sut.GetRendererCapabilityDiagnostics(), Is.Empty);
    }

    [TestCase("""{ "Row": 1, "Column": 2, "RowSpan": 3, "ColumnSpan": 4 }""")]
    [TestCase("""{ "Row": "1", "Column": "2", "RowSpan": "3", "ColumnSpan": "4" }""")]
    [TestCase("""{ "row": 1, "COLUMN": 2, "rowSpan": 3, "columnspan": 4, "Extra": true }""")]
    public void FromJson_WithPrintArea_ShouldPopulateSheetDefinition(string valueJson) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""[ { "SheetName": "Data", "PrintArea": {{valueJson}}, "Templates": [] } ]""";

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        Assert.That(sheet.PrintArea, Is.EqualTo(new CellRange(2, 1, 4, 3)));
    }

    [TestCase("""[ { "SheetName": "Data", "Templates": [] } ]""")]
    [TestCase("""[ { "SheetName": "Data", "PrintArea": null, "Templates": [] } ]""")]
    public void FromJson_WithoutPrintArea_ShouldTreatAsUnset(string json) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.GetSheet(0).PrintArea, Is.Null);
            Assert.That(sut.GetLayoutDiagnostics(), Is.Empty);
        }
    }

    [TestCase("true", JsonDiagnosticCodes.InvalidType, "$[0].PrintArea")]
    [TestCase("[]", JsonDiagnosticCodes.InvalidType, "$[0].PrintArea")]
    [TestCase(
        """{ "Column": 0, "RowSpan": 1, "ColumnSpan": 1 }""",
        JsonDiagnosticCodes.MissingRequiredProperty, "$[0].PrintArea.Row"
    )]
    [TestCase(
        """{ "Row": 0, "RowSpan": 1, "ColumnSpan": 1 }""",
        JsonDiagnosticCodes.MissingRequiredProperty, "$[0].PrintArea.Column"
    )]
    [TestCase(
        """{ "Row": 0, "Column": 0, "ColumnSpan": 1 }""",
        JsonDiagnosticCodes.MissingRequiredProperty, "$[0].PrintArea.RowSpan"
    )]
    [TestCase(
        """{ "Row": 0, "Column": 0, "RowSpan": 1 }""",
        JsonDiagnosticCodes.MissingRequiredProperty, "$[0].PrintArea.ColumnSpan"
    )]
    [TestCase("{}", JsonDiagnosticCodes.MissingRequiredProperty, "$[0].PrintArea.Row")]
    [TestCase("""{ "Row": "x" }""", JsonDiagnosticCodes.MissingRequiredProperty, "$[0].PrintArea.Column")]
    [TestCase("""{ "Row": 0, "Column": "x" }""", JsonDiagnosticCodes.MissingRequiredProperty, "$[0].PrintArea.RowSpan")]
    [TestCase(
        """{ "Row": "x", "Column": 0, "RowSpan": 1, "ColumnSpan": 1 }""",
        JsonDiagnosticCodes.InvalidType, "$[0].PrintArea.Row"
    )]
    [TestCase(
        """{ "Row": 0, "Column": true, "RowSpan": 1, "ColumnSpan": 1 }""",
        JsonDiagnosticCodes.InvalidType, "$[0].PrintArea.Column"
    )]
    [TestCase(
        """{ "Row": 0, "Column": 0, "RowSpan": 1.5, "ColumnSpan": 1 }""",
        JsonDiagnosticCodes.InvalidType, "$[0].PrintArea.RowSpan"
    )]
    [TestCase(
        """{ "Row": 0, "Column": 0, "RowSpan": 1, "ColumnSpan": 2147483648 }""",
        JsonDiagnosticCodes.InvalidType, "$[0].PrintArea.ColumnSpan"
    )]
    [TestCase(
        """{ "Row": "x", "Column": "x", "RowSpan": 1, "ColumnSpan": 1 }""",
        JsonDiagnosticCodes.InvalidType, "$[0].PrintArea.Row"
    )]
    [TestCase(
        """{ "Row": 0, "Column": "x", "RowSpan": "x", "ColumnSpan": 1 }""",
        JsonDiagnosticCodes.InvalidType, "$[0].PrintArea.Column"
    )]
    [TestCase(
        """{ "Row": 0, "Column": 0, "RowSpan": "x", "ColumnSpan": "x" }""",
        JsonDiagnosticCodes.InvalidType, "$[0].PrintArea.RowSpan"
    )]
    public void FromJson_WithInvalidPrintArea_ShouldThrowPathDiagnostic(
        string valueJson, string expectedCode, string expectedPath
    ) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""[ { "SheetName": "Data", "PrintArea": {{valueJson}}, "Templates": [] } ]""";

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(exception!.Message, Does.StartWith($"{expectedCode}: {expectedPath} "));
    }

    [TestCase(-1, 0, 1, 1, "Row", 0)]
    [TestCase(0, -1, 1, 1, "Column", 0)]
    [TestCase(0, 0, 0, 1, "RowSpan", 1)]
    [TestCase(0, 0, 1, 0, "ColumnSpan", 1)]
    public void FromJson_WithPrintAreaValueBelowMinimum_ShouldThrowInvalidValue(
        int row, int column, int rowSpan, int columnSpan, string property, int minimum
    ) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""
            [ { "PrintArea": { "Row": {{row}}, "Column": {{column}}, "RowSpan": {{rowSpan}}, "ColumnSpan": {{columnSpan}} } } ]
            """;

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                exception!.Message,
                Does.StartWith($"{JsonDiagnosticCodes.InvalidValue}: $[0].PrintArea.{property} ")
            );
            Assert.That(exception.Message, Does.Contain($"must be greater than or equal to {minimum}."));
        }
    }

    [Test]
    public void FromJson_WithPrintAreaBeyondWorksheetLimit_ShouldReportLayoutDiagnostic() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """
            [ { "SheetName": "Data", "PrintArea": { "Row": 0, "Column": 16383, "RowSpan": 1, "ColumnSpan": 2 } } ]
            """;

        IReadOnlyList<LayoutDiagnostic> diagnostics = SpreadsheetDocument.FromJson(json).GetLayoutDiagnostics();

        Assert.That(diagnostics.Select(x => x.Code), Is.EqualTo(new[] { LayoutDiagnosticCodes.InvalidCellRange }));
    }

    [Test]
    public void GetLayoutDiagnostics_WithValidRepeatHeaderRows_ShouldReportNothing() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeRenderer());
        sut.GetSheet(0).SetRepeatHeaderRows(new RowRange(0, 2));

        Assert.That(sut.GetLayoutDiagnostics(), Is.Empty);
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithRepeatHeaderRowsInferredFromTable_ShouldReportPageSettingsOnce() {
        SpreadsheetDocument sut = new(new CapabilityRenderer(new RendererCapabilities()));
        SheetDefinition sheet = sut.CreateSheet("Sheet1").SetRepeatHeaderRowsEnabled();
        RecordSetTemplate<(int Id, string Name)> template = new([(1, "A")]);
        template.Columns.Add("Id", x => x.Id).Add("Name", x => x.Name);
        sheet.AddTemplate(template);

        LayoutDiagnostic[] pageSettingsDiagnostics = sut.GetRendererCapabilityDiagnostics()
            .Where(x => x.Message.Contains(nameof(RendererCapabilities.SupportsPageSettings)))
            .ToArray();

        Assert.That(pageSettingsDiagnostics, Has.Length.EqualTo(1));
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithRepeatHeaderRowsEnabledButNoTable_ShouldNotReportPageSettings() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new CapabilityRenderer(new RendererCapabilities()));
        sut.GetSheet(0).SetRepeatHeaderRowsEnabled();

        Assert.That(sut.GetRendererCapabilityDiagnostics(), Is.Empty);
    }

    [Test]
    public void FromJson_WithStartsOnNewPage_ShouldRecordMarkedTemplateIndexes() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """
            [ { "SheetName": "Data", "Templates": [
              { "Type": "Grid", "Rows": [ { "Cells": [ { "Value": "A" } ] } ] },
              { "Type": "Grid", "StartsOnNewPage": true, "Rows": [ { "Cells": [ { "Value": "B" } ] } ] },
              { "Type": "Grid", "StartsOnNewPage": "false", "Rows": [ { "Cells": [ { "Value": "C" } ] } ] },
              { "Type": "Grid", "StartsOnNewPage": null, "Rows": [ { "Cells": [ { "Value": "D" } ] } ] },
              { "Type": "Grid", "startsonnewpage": "true", "Rows": [ { "Cells": [ { "Value": "E" } ] } ] }
            ] } ]
            """;

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sheet.Templates, Has.Count.EqualTo(5));
            Assert.That(sheet.PageBreakTemplateIndexes, Is.EqualTo(new[] { 1, 4 }));
            Assert.That(new SheetLayout(sheet).PageBreakRows, Is.EqualTo(new[] { 1, 4 }));
        }
    }

    [Test]
    public void FromJson_WithStartsOnNewPageOnCustomParserTemplate_ShouldRecordMarkedTemplateIndexes() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        JsonTemplateRegistry.Register(new CustomRowsParser());
        string json = """
            [ { "SheetName": "Data", "Templates": [
              { "Type": "CustomRows" },
              { "Type": "CustomRows", "StartsOnNewPage": true }
            ] } ]
            """;

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        Assert.That(sheet.PageBreakTemplateIndexes, Is.EqualTo(new[] { 1 }));
    }

    [Test]
    public void FromJson_WithoutStartsOnNewPage_ShouldNotRecordPageBreaks() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """
            [ { "SheetName": "Data", "Templates": [
              { "Type": "Grid", "Rows": [ { "Cells": [ { "Value": "A" } ] } ] },
              { "Type": "Grid", "Rows": [ { "Cells": [ { "Value": "B" } ] } ] }
            ] } ]
            """;

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        Assert.That(sheet.PageBreakTemplateIndexes, Is.Empty);
    }

    [TestCase("\"yes\"")]
    [TestCase("1")]
    public void FromJson_WithInvalidStartsOnNewPage_ShouldThrowPathDiagnostic(string valueJson) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""
            [ { "SheetName": "Data", "Templates": [
              { "Type": "Grid", "StartsOnNewPage": {{valueJson}}, "Rows": [ { "Cells": [ { "Value": "A" } ] } ] }
            ] } ]
            """;

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(
            exception!.Message,
            Does.StartWith($"{JsonDiagnosticCodes.InvalidType}: $[0].Templates[0].StartsOnNewPage")
        );
    }

    [TestCase("true")]
    [TestCase("false")]
    [TestCase("\"x\"")]
    public void FromJson_WithStartsOnNewPageOnMergedChildTemplate_ShouldThrowInvalidValue(string valueJson) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""
            [ { "SheetName": "Data", "Templates": [
              { "Type": "Merged", "Templates": [
                { "Type": "Grid", "StartsOnNewPage": {{valueJson}}, "Rows": [ { "Cells": [ { "Value": "A" } ] } ] }
              ] }
            ] } ]
            """;

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(
            exception!.Message,
            Does.StartWith($"{JsonDiagnosticCodes.InvalidValue}: $[0].Templates[0].Templates[0].StartsOnNewPage")
        );
    }

    [Test]
    public void FromJson_WithNullStartsOnNewPageOnMergedChildTemplate_ShouldNotThrow() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """
            [ { "SheetName": "Data", "Templates": [
              { "Type": "Merged", "StartsOnNewPage": true, "Templates": [
                { "Type": "Grid", "StartsOnNewPage": null, "Rows": [ { "Cells": [ { "Value": "A" } ] } ] }
              ] }
            ] } ]
            """;

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        Assert.That(sheet.PageBreakTemplateIndexes, Is.EqualTo(new[] { 0 }));
    }

    [TestCase(1026, true)]
    [TestCase(1025, false)]
    public void GetLayoutDiagnostics_WithManyPageBreaks_ShouldReportOnlyWhenOverLimit(int templateCount, bool expected) {
        SpreadsheetDocument sut = new(new FakeRenderer());
        SheetDefinition sheet = sut.CreateSheet("Main");
        for (int i = 0; i < templateCount; i++) {
            sheet.AddTemplate(
                new StubSheetTemplate(new TemplateLayout([], 1, new Dictionary<int, double?>())),
                i > 0
            );
        }

        LayoutDiagnostic[] diagnostics = sut.GetLayoutDiagnostics()
            .Where(x => x.Code == LayoutDiagnosticCodes.TooManyPageBreaks)
            .ToArray();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Length.EqualTo(expected ? 1 : 0));
            if (expected) {
                Assert.That(diagnostics[0].Source?.Path, Is.EqualTo("Sheets[0].Templates"));
                Assert.That(diagnostics[0].Message, Does.Contain("1025").And.Contain("1024"));
            }
        }
    }

    [Test]
    public void GetLayoutDiagnostics_WithPageBreaks_ShouldCallGetLayoutOncePerTemplate() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        CountingSheetTemplate template = new();
        sut.CreateSheet("Main").AddTemplate(template).AddTemplate(template, true);

        sut.GetLayoutDiagnostics();

        Assert.That(template.GetLayoutCount, Is.EqualTo(2));
    }

    [Test]
    public void Export_WithPageBreaksOverLimit_ShouldThrowWithoutRendering() {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit + 1);

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(() => sut.Export());

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                exception!.Diagnostics.Select(x => x.Code),
                Is.EqualTo(new[] { LayoutDiagnosticCodes.TooManyPageBreaks })
            );
            Assert.That(exception.Diagnostics[0].Source?.Path, Is.EqualTo("Sheets[0].Templates"));
            Assert.That(exception.Diagnostics[0].Message, Does.Contain("1025").And.Contain("1024"));
            Assert.That(renderer.RenderedLayouts, Is.Empty);
        }
    }

    [Test]
    public void Export_WithPageBreaksAtLimit_ShouldExport() {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit);

        byte[] result = sut.Export();

        using (Assert.EnterMultipleScope()) {
            Assert.That(result, Is.EqualTo(ExportedBytes));
            Assert.That(renderer.RenderedLayouts.Single().PageBreakRows, Has.Count.EqualTo(PageBreakLimit));
        }
    }

    [Test]
    public void Export_WithPageBreaksOverLimitOnSeveralSheets_ShouldReportEachOffendingSheet() {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        AddSheetWithPageBreaks(sut, "First", PageBreakLimit + 1);
        AddSheetWithPageBreaks(sut, "Second", PageBreakLimit);
        AddSheetWithPageBreaks(sut, "Third", PageBreakLimit + 2);

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(() => sut.Export());

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                exception!.Diagnostics.Select(x => x.Code),
                Is.All.EqualTo(LayoutDiagnosticCodes.TooManyPageBreaks)
            );
            Assert.That(
                exception.Diagnostics.Select(x => x.Source?.Path),
                Is.EqualTo(new[] { "Sheets[0].Templates", "Sheets[2].Templates" })
            );
            Assert.That(renderer.RenderedLayouts, Is.Empty);
        }
    }

    [TestCase(false, false)]
    [TestCase(true, false)]
    [TestCase(false, true)]
    [TestCase(true, true)]
    public void ExportWithOptions_WithPageBreaksOverLimit_ShouldThrowOnceWithoutRendering(
        bool validateLayout, bool validateCapabilities
    ) {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit + 1);

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(
            () => sut.Export(new ExportOptions { ValidateLayout = validateLayout, ValidateCapabilities = validateCapabilities })
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                exception!.Diagnostics.Select(x => x.Code),
                Is.EqualTo(new[] { LayoutDiagnosticCodes.TooManyPageBreaks })
            );
            Assert.That(renderer.RenderedLayouts, Is.Empty);
        }
    }

    [TestCase(false, false)]
    [TestCase(true, false)]
    [TestCase(false, true)]
    [TestCase(true, true)]
    public void ExportWithOptions_WithPageBreaksAtLimit_ShouldExport(bool validateLayout, bool validateCapabilities) {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit);

        byte[] result = sut.Export(
            new ExportOptions { ValidateLayout = validateLayout, ValidateCapabilities = validateCapabilities }
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(result, Is.EqualTo(ExportedBytes));
            Assert.That(renderer.RenderedLayouts, Has.Count.EqualTo(1));
        }
    }

    [Test]
    public void ExportWithOptions_ValidateCapabilitiesOnlyWithPageBreaksOverLimit_ShouldThrowWithPageBreakDiagnostic() {
        CapabilityRenderer renderer = new(new RendererCapabilities());
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit + 1);

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(
            () => sut.Export(new ExportOptions { ValidateCapabilities = true })
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                exception!.Diagnostics.Count(x => x.Code == LayoutDiagnosticCodes.TooManyPageBreaks),
                Is.EqualTo(1)
            );
            Assert.That(
                exception.Diagnostics.Select(x => x.Code),
                Does.Contain(LayoutDiagnosticCodes.UnsupportedRendererCapability)
            );
            Assert.That(renderer.RenderCount, Is.Zero);
        }
    }

    [Test]
    public void ExportWithOptions_ValidateAllWithPageBreaksOverLimit_ShouldReportPageBreakDiagnosticOnce() {
        CapabilityRenderer renderer = new(new RendererCapabilities());
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit + 1);

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(
            () => sut.Export(new ExportOptions { ValidateLayout = true, ValidateCapabilities = true })
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                exception!.Diagnostics.Count(x => x.Code == LayoutDiagnosticCodes.TooManyPageBreaks),
                Is.EqualTo(1)
            );
            Assert.That(renderer.RenderCount, Is.Zero);
        }
    }

    [TestCase(false, false)]
    [TestCase(true, false)]
    [TestCase(false, true)]
    [TestCase(true, true)]
    public void ExportWithOptions_WithPageBreaks_ShouldComputeEachTemplateLayoutOnce(
        bool validateLayout, bool validateCapabilities
    ) {
        SpreadsheetDocument sut = new(new FakeRenderer());
        CountingSheetTemplate template = new();
        sut.CreateSheet("Main").AddTemplate(template).AddTemplate(template, true);

        sut.Export(new ExportOptions { ValidateLayout = validateLayout, ValidateCapabilities = validateCapabilities });

        Assert.That(template.GetLayoutCount, Is.EqualTo(2));
    }

    [Test]
    public void ExportStream_WithPageBreaksOverLimit_ShouldThrowAndLeaveStreamEmpty() {
        FakeStreamRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit + 1);
        using MemoryStream stream = new();

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(() => sut.Export(stream));

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                exception!.Diagnostics.Select(x => x.Code),
                Is.EqualTo(new[] { LayoutDiagnosticCodes.TooManyPageBreaks })
            );
            Assert.That(stream.Length, Is.Zero);
            Assert.That(renderer.RenderedLayouts, Is.Empty);
            Assert.That(renderer.ByteArrayRenderCount, Is.Zero);
        }
    }

    [Test]
    public void ExportStream_WithPageBreaksOverLimitAndNonStreamRenderer_ShouldThrowAndLeaveStreamEmpty() {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit + 1);
        using MemoryStream stream = new();

        Assert.That(() => sut.Export(stream), Throws.TypeOf<SpreadsheetLayoutException>());

        using (Assert.EnterMultipleScope()) {
            Assert.That(stream.Length, Is.Zero);
            Assert.That(renderer.RenderedLayouts, Is.Empty);
        }
    }

    [Test]
    public void ExportStream_WithPageBreaksAtLimit_ShouldWriteRenderedStream() {
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(new FakeStreamRenderer(), PageBreakLimit);
        using MemoryStream stream = new();

        sut.Export(stream);

        Assert.That(stream.ToArray(), Is.EqualTo(FakeStreamRenderer.StreamBytes));
    }

    [Test]
    public async Task ExportAsync_WithPageBreaksOverLimit_ShouldThrowAndLeaveStreamEmptyAsync() {
        FakeStreamRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit + 1);
        using MemoryStream stream = new();

        SpreadsheetLayoutException? exception = await Assert.ThrowsAsync<SpreadsheetLayoutException>(
            async () => await sut.ExportAsync(stream)
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                exception!.Diagnostics.Select(x => x.Code),
                Is.EqualTo(new[] { LayoutDiagnosticCodes.TooManyPageBreaks })
            );
            Assert.That(stream.Length, Is.Zero);
            Assert.That(renderer.RenderedLayouts, Is.Empty);
            Assert.That(renderer.ByteArrayRenderCount, Is.Zero);
        }
    }

    [Test]
    public async Task ExportAsync_WithPageBreaksAtLimit_ShouldWriteRenderedStreamAsync() {
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(new FakeStreamRenderer(), PageBreakLimit);
        using MemoryStream stream = new();

        await sut.ExportAsync(stream);

        Assert.That(stream.ToArray(), Is.EqualTo(FakeStreamRenderer.StreamBytes));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void ExportFile_WithPageBreaksOverLimit_ShouldThrowAndNotTouchFile(bool fileExists) {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit + 1);
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.bin");

        try {
            if (fileExists) {
                File.WriteAllBytes(path, [0x01]);
            }

            Assert.That(() => sut.ExportFile(path), Throws.TypeOf<SpreadsheetLayoutException>());

            using (Assert.EnterMultipleScope()) {
                Assert.That(File.Exists(path), Is.EqualTo(fileExists));
                if (fileExists) {
                    Assert.That(File.ReadAllBytes(path), Is.EqualTo(new byte[] { 0x01 }));
                }

                Assert.That(renderer.RenderedLayouts, Is.Empty);
            }
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Test]
    public void ExportFile_WithPageBreaksAtLimit_ShouldWriteExportedBytes() {
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(new FakeRenderer(), PageBreakLimit);
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.bin");

        try {
            sut.ExportFile(path);

            Assert.That(File.ReadAllBytes(path), Is.EqualTo(ExportedBytes));
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [TestCase(false)]
    [TestCase(true)]
    public async Task ExportFileAsync_WithPageBreaksOverLimit_ShouldThrowAndNotTouchFileAsync(bool fileExists) {
        FakeStreamRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(renderer, PageBreakLimit + 1);
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.bin");

        try {
            if (fileExists) {
                await File.WriteAllBytesAsync(path, [0x01]);
            }

            await Assert.ThrowsAsync<SpreadsheetLayoutException>(async () => await sut.ExportFileAsync(path));

            using (Assert.EnterMultipleScope()) {
                Assert.That(File.Exists(path), Is.EqualTo(fileExists));
                if (fileExists) {
                    Assert.That(await File.ReadAllBytesAsync(path), Is.EqualTo(new byte[] { 0x01 }));
                }

                Assert.That(renderer.RenderedLayouts, Is.Empty);
            }
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Test]
    public async Task ExportFileAsync_WithPageBreaksAtLimit_ShouldWriteExportedBytesAsync() {
        SpreadsheetDocument sut = CreateDocumentWithPageBreaks(new FakeStreamRenderer(), PageBreakLimit);
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.bin");

        try {
            await sut.ExportFileAsync(path);

            Assert.That(await File.ReadAllBytesAsync(path), Is.EqualTo(FakeStreamRenderer.StreamBytes));
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithOnlyPageBreak_ShouldReportPageSettingsOnce() {
        SpreadsheetDocument sut = new(new CapabilityRenderer(new RendererCapabilities()));
        sut.CreateSheet("Main")
            .AddTemplate(new StubSheetTemplate(new TemplateLayout([], 2, new Dictionary<int, double?>())))
            .AddTemplate(new StubSheetTemplate(new TemplateLayout([], 2, new Dictionary<int, double?>())), true);

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(1));
            Assert.That(diagnostics[0].Message, Does.Contain(nameof(RendererCapabilities.SupportsPageSettings)));
        }
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithOnlyFirstTemplateMarked_ShouldNotReportPageSettings() {
        SpreadsheetDocument sut = new(new CapabilityRenderer(new RendererCapabilities()));
        sut.CreateSheet("Main")
            .AddTemplate(new StubSheetTemplate(new TemplateLayout([], 2, new Dictionary<int, double?>())), true);

        Assert.That(sut.GetRendererCapabilityDiagnostics(), Is.Empty);
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_WithoutPageSettings_ShouldNotReportPageSettingsCapability() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new CapabilityRenderer(new RendererCapabilities()));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        Assert.That(diagnostics, Is.Empty);
    }

    [Test]
    public void FromJson_WithInvalidFreezePanesType_ShouldThrowPathDiagnostic() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "FreezePanes": true,
                "Templates": []
              }
            ]
            """;

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        using (Assert.EnterMultipleScope()) {
            Assert.That(exception!.Message, Does.Contain(JsonDiagnosticCodes.InvalidType));
            Assert.That(exception.Message, Does.Contain("$[0].FreezePanes"));
        }
    }

    [Test]
    public void FromJson_WithMissingTemplateType_ShouldThrowPathDiagnostic() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Rows": []
                  }
                ]
              }
            ]
            """;

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        using (Assert.EnterMultipleScope()) {
            Assert.That(exception!.Message, Does.Contain(JsonDiagnosticCodes.MissingRequiredProperty));
            Assert.That(exception.Message, Does.Contain("$[0].Templates[0].Type"));
        }
    }

    [Test]
    public void FromJson_WithInvalidNestedGridCellType_ShouldThrowPathDiagnostic() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "Grid",
                    "Rows": [
                      {
                        "Cells": [
                          { "Value": "A", "ColumnSpan": "abc" }
                        ]
                      }
                    ]
                  }
                ]
              }
            ]
            """;

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        using (Assert.EnterMultipleScope()) {
            Assert.That(exception!.Message, Does.Contain(JsonDiagnosticCodes.InvalidType));
            Assert.That(exception.Message, Does.Contain("$[0].Templates[0].Rows[0].Cells[0].ColumnSpan"));
        }
    }

    [Test]
    public void FromJson_WithGridCellValueAndFormula_ShouldThrowPathDiagnostic() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "Grid",
                    "Rows": [
                      {
                        "Cells": [
                          { "Value": "A", "Formula": "SUM(A1:A2)" }
                        ]
                      }
                    ]
                  }
                ]
              }
            ]
            """;

        InvalidOperationException? exception = Assert.Throws<InvalidOperationException>(
            () => SpreadsheetDocument.FromJson(json)
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(exception!.Message, Does.Contain(JsonDiagnosticCodes.InvalidValue));
            Assert.That(exception.Message, Does.Contain("$[0].Templates[0].Rows[0].Cells[0]"));
        }
    }

    [Test]
    public void FromJson_WithNamedStyles_ShouldApplyStyleNameAndInlineOverrides() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        SpreadsheetStyleRegistry documentStyles = new();
        documentStyles.Set(
            "DocumentHeader",
            new CellStyle(
                HasBorder: true,
                Font: new CellFont("Document Font", 12, Style: FontStyles.Bold)
            )
        );

        string json = """
            [
              {
                "SheetName": "Data",
                "Styles": {
                  "SheetAmount": {
                    "Font": {
                      "Name": "Sheet Font",
                      "Size": 14
                    },
                    "DataFormat": "#,##0.00"
                  }
                },
                "Templates": [
                  {
                    "Type": "Grid",
                    "Rows": [
                      {
                        "Cells": [
                          {
                            "Value": "Header",
                            "StyleName": "DocumentHeader",
                            "Style": {
                              "Font": { "Style": "Italic" },
                              "WrapText": true
                            }
                          },
                          {
                            "Value": 1250.40,
                            "StyleName": "SheetAmount"
                          }
                        ]
                      }
                    ]
                  }
                ]
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json, documentStyles);
        SheetLayout layout = new(sut.GetSheet(0));
        Cell headerCell = layout.Cells.Single(x => x.Point == new Point(0, 0));
        Cell amountCell = layout.Cells.Single(x => x.Point == new Point(1, 0));
        CellStyle headerStyle = headerCell.GetCellStyle();
        CellStyle amountStyle = amountCell.GetCellStyle();

        using (Assert.EnterMultipleScope()) {
            Assert.That(headerStyle.HasBorder, Is.True);
            Assert.That(headerStyle.WrapText, Is.True);
            Assert.That(headerStyle.Font.Name, Is.EqualTo("Document Font"));
            Assert.That(headerStyle.Font.Size, Is.EqualTo(12));
            Assert.That(headerStyle.Font.Style, Is.EqualTo(FontStyles.Italic));
            Assert.That(amountStyle.Font.Name, Is.EqualTo("Sheet Font"));
            Assert.That(amountStyle.Font.Size, Is.EqualTo(14));
            Assert.That(amountStyle.DataFormat, Is.EqualTo("#,##0.00"));
        }
    }

    [Test]
    public void FromJson_WithNamedStyleAndNullFont_ShouldClearInheritedFont() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        SpreadsheetStyleRegistry documentStyles = new();
        documentStyles.Set("Header", new CellStyle(Font: new CellFont("Document Font", 12, Style: FontStyles.Bold)));

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "Grid",
                    "Rows": [
                      {
                        "Cells": [
                          {
                            "Value": "Header",
                            "StyleName": "Header",
                            "Style": {
                              "Font": null
                            }
                          }
                        ]
                      }
                    ]
                  }
                ]
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json, documentStyles);
        SheetLayout layout = new(sut.GetSheet(0));
        CellStyle actual = layout.Cells.Single(x => x.Point == new Point(0, 0)).GetCellStyle();

        Assert.That(actual.Font, Is.EqualTo(CellFont.Empty));
    }

    [Test]
    public void FromJson_WithUnknownStyleName_ShouldThrowPathDiagnostic() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "Grid",
                    "Rows": [
                      {
                        "Cells": [
                          {
                            "Value": "Header",
                            "StyleName": "Missing"
                          }
                        ]
                      }
                    ]
                  }
                ]
              }
            ]
            """;

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        using (Assert.EnterMultipleScope()) {
            Assert.That(exception!.Message, Does.Contain(JsonDiagnosticCodes.InvalidValue));
            Assert.That(exception.Message, Does.Contain("$[0].Templates[0].Rows[0].Cells[0].StyleName"));
        }
    }

    [Test]
    public void FromJson_WithGridDataValidation_ShouldPopulateCellValidation() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "Grid",
                    "Rows": [
                      {
                        "Cells": [
                          {
                            "Value": "Status",
                            "DataValidation": {
                              "ValidationType": "List",
                              "ListItems": ["Pending", "Paid"],
                              "IsBlankAllowed": false,
                              "ErrorTitle": "Invalid status",
                              "ErrorMessage": "Choose a listed status.",
                              "IsInputPromptShown": true,
                              "PromptTitle": "Status",
                              "PromptMessage": "Choose a listed status."
                            }
                          }
                        ]
                      }
                    ]
                  }
                ]
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);
        SheetLayout layout = new(sut.GetSheet(0));
        DataValidation? validation = layout.Cells.Single().GetDataValidation();

        using (Assert.EnterMultipleScope()) {
            Assert.That(validation, Is.Not.Null);
            Assert.That(validation!.ValidationType, Is.EqualTo(DataValidationType.List));
            Assert.That(validation.ListItems, Is.EqualTo(new[] { "Pending", "Paid" }));
            Assert.That(validation.IsBlankAllowed, Is.False);
            Assert.That(validation.ErrorTitle, Is.EqualTo("Invalid status"));
            Assert.That(validation.ErrorMessage, Is.EqualTo("Choose a listed status."));
            Assert.That(validation.IsInputPromptShown, Is.True);
            Assert.That(validation.PromptTitle, Is.EqualTo("Status"));
            Assert.That(validation.PromptMessage, Is.EqualTo("Choose a listed status."));
        }
    }

    [Test]
    public void FromJson_WithRecordSetDataValidation_ShouldPopulateFieldValidation() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "RecordSet",
                    "Columns": [
                      {
                        "HeaderText": "Quantity",
                        "FieldKey": "Quantity",
                        "DataValidation": {
                          "ValidationType": "Integer",
                          "Operator": "Between",
                          "Value1": 1,
                          "Value2": 10
                        }
                      }
                    ],
                    "Records": [
                      { "Quantity": 2 }
                    ]
                  }
                ]
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);
        SheetLayout layout = new(sut.GetSheet(0));
        Cell fieldCell = layout.Cells.Single(x => x.Point == new Point(0, 1));
        DataValidation? validation = fieldCell.GetDataValidation();

        using (Assert.EnterMultipleScope()) {
            Assert.That(validation, Is.Not.Null);
            Assert.That(validation!.ValidationType, Is.EqualTo(DataValidationType.Integer));
            Assert.That(validation.Operator, Is.EqualTo(DataValidationOperator.Between));
            Assert.That(validation.Value1, Is.EqualTo(1));
            Assert.That(validation.Value2, Is.EqualTo(10));
        }
    }

    [Test]
    public void FromJson_WithDataTableTemplate_ShouldPopulateTemplateLayout() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "DataTable",
                    "HeaderHeight": 22,
                    "RecordHeight": 18,
                    "Columns": [
                      {
                        "ColumnName": "OrderId",
                        "HeaderText": "Order ID",
                        "HeaderStyle": {
                          "Font": { "Style": "Bold" }
                        }
                      },
                      {
                        "ColumnName": "Amount",
                        "FieldStyle": {
                          "DataFormat": "#,##0.00"
                        }
                      }
                    ],
                    "Records": [
                      { "OrderId": 1001, "Amount": 1250.40 },
                      { "OrderId": 1002 }
                    ]
                  }
                ]
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);
        SheetLayout layout = new(sut.GetSheet(0));
        Cell orderIdHeaderCell = layout.Cells.Single(x => x.Point == new Point(0, 0));
        Cell amountHeaderCell = layout.Cells.Single(x => x.Point == new Point(1, 0));
        Cell amountCell = layout.Cells.Single(x => x.Point == new Point(1, 1));
        Cell missingAmountCell = layout.Cells.Single(x => x.Point == new Point(1, 2));

        using (Assert.EnterMultipleScope()) {
            Assert.That(layout.Cells, Has.Count.EqualTo(6));
            Assert.That(layout.RowHeights[0], Is.EqualTo(22));
            Assert.That(layout.RowHeights[1], Is.EqualTo(18));
            Assert.That(orderIdHeaderCell.GetValue(), Is.EqualTo("Order ID"));
            Assert.That(orderIdHeaderCell.GetCellStyle().Font.Style, Is.EqualTo(FontStyles.Bold));
            Assert.That(amountHeaderCell.GetValue(), Is.EqualTo("Amount"));
            Assert.That(amountCell.GetValue(), Is.EqualTo(1250.40m));
            Assert.That(amountCell.GetCellStyle().DataFormat, Is.EqualTo("#,##0.00"));
            Assert.That(missingAmountCell.GetValue(), Is.Null);
        }
    }

    [Test]
    public void FromJson_WithDataTableColumnValue_ShouldUseFixedValue() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "DataTable",
                    "Columns": [
                      { "ColumnName": "Status", "Value": "Active" }
                    ],
                    "Records": [
                      { "Status": "Ignored" }
                    ]
                  }
                ]
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);
        SheetLayout layout = new(sut.GetSheet(0));
        Cell statusCell = layout.Cells.Single(x => x.Point == new Point(0, 1));

        Assert.That(statusCell.GetValue(), Is.EqualTo("Active"));
    }

    [Test]
    public void FromJson_WithDataTableColumnValueAndFormula_ShouldThrowPathDiagnostic() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "DataTable",
                    "Columns": [
                      {
                        "ColumnName": "Status",
                        "Value": "Active",
                        "Formula": "A2"
                      }
                    ],
                    "Records": [
                      { "Status": "Ignored" }
                    ]
                  }
                ]
              }
            ]
            """;

        InvalidOperationException? exception = Assert.Throws<InvalidOperationException>(
            () => SpreadsheetDocument.FromJson(json)
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(exception!.Message, Does.Contain(JsonDiagnosticCodes.InvalidValue));
            Assert.That(exception.Message, Does.Contain("$[0].Templates[0].Columns[0]"));
        }
    }

    [Test]
    public void FromJson_WithDataTableColumnDataValidation_ShouldPopulateCellValidation() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "DataTable",
                    "Columns": [
                      {
                        "ColumnName": "Quantity",
                        "DataValidation": {
                          "ValidationType": "Integer",
                          "Operator": "Between",
                          "Value1": 1,
                          "Value2": 10
                        }
                      }
                    ],
                    "Records": [
                      { "Quantity": 2 }
                    ]
                  }
                ]
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);
        SheetLayout layout = new(sut.GetSheet(0));
        Cell quantityCell = layout.Cells.Single(x => x.Point == new Point(0, 1));
        DataValidation? validation = quantityCell.GetDataValidation();

        using (Assert.EnterMultipleScope()) {
            Assert.That(validation, Is.Not.Null);
            Assert.That(validation!.ValidationType, Is.EqualTo(DataValidationType.Integer));
            Assert.That(validation.Operator, Is.EqualTo(DataValidationOperator.Between));
            Assert.That(validation.Value1, Is.EqualTo(1));
            Assert.That(validation.Value2, Is.EqualTo(10));
        }
    }

    [Test]
    public void FromJson_WithDataTableTemplateAndNoColumns_ShouldInferColumnsFromRecords() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "DataTable",
                    "Records": [
                      { "Id": 1, "Name": "Alice" },
                      { "Name": "Bob", "Amount": 20 }
                    ]
                  }
                ]
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);
        SheetLayout layout = new(sut.GetSheet(0));
        List<Cell> headerCells = layout.Cells
            .Where(x => x.Point.Y == 0)
            .OrderBy(x => x.Point.X)
            .ToList();
        Cell missingIdCell = layout.Cells.Single(x => x.Point == new Point(0, 2));
        Cell amountCell = layout.Cells.Single(x => x.Point == new Point(2, 2));

        using (Assert.EnterMultipleScope()) {
            Assert.That(headerCells.Select(x => x.GetValue()), Is.EqualTo(new[] { "Id", "Name", "Amount" }));
            Assert.That(missingIdCell.GetValue(), Is.Null);
            Assert.That(amountCell.GetValue(), Is.EqualTo(20));
        }
    }

    [Test]
    public void FromJson_WithMergedTemplate_ShouldStackChildTemplates() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());

        string json = """
            [
              {
                "SheetName": "Data",
                "Templates": [
                  {
                    "Type": "Merged",
                    "Templates": [
                      {
                        "Type": "Grid",
                        "Rows": [
                          {
                            "Cells": [
                              { "Value": "Summary" }
                            ]
                          }
                        ]
                      },
                      {
                        "Type": "DataTable",
                        "Columns": [
                          { "ColumnName": "Name" }
                        ],
                        "Records": [
                          { "Name": "Alice" }
                        ]
                      }
                    ]
                  }
                ]
              }
            ]
            """;

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson(json);
        SheetLayout layout = new(sut.GetSheet(0));
        Cell summaryCell = layout.Cells.Single(x => x.Point == new Point(0, 0));
        Cell nameHeaderCell = layout.Cells.Single(x => x.Point == new Point(0, 1));
        Cell nameCell = layout.Cells.Single(x => x.Point == new Point(0, 2));

        using (Assert.EnterMultipleScope()) {
            Assert.That(layout.Cells, Has.Count.EqualTo(3));
            Assert.That(summaryCell.GetValue(), Is.EqualTo("Summary"));
            Assert.That(nameHeaderCell.GetValue(), Is.EqualTo("Name"));
            Assert.That(nameCell.GetValue(), Is.EqualTo("Alice"));
        }
    }

    [Test]
    public void ExportFile_ShouldWriteExportedBytes() {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        sut.CreateSheet("Sheet1").AddTemplate(new StubSheetTemplate(new TemplateLayout([], 0, new Dictionary<int, double?>())));

        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.bin");

        try {
            sut.ExportFile(path);

            Assert.That(File.ReadAllBytes(path), Is.EqualTo(ExportedBytes));
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Test]
    public void ExportFile_WhenCreateNewAndFileExists_ShouldThrowIOException() {
        SpreadsheetDocument sut = new(new FakeRenderer());
        sut.CreateSheet("Sheet1").AddTemplate(new StubSheetTemplate(new TemplateLayout([], 0, new Dictionary<int, double?>())));

        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.bin");

        try {
            File.WriteAllBytes(path, [0x01]);

            Assert.That(
                () => sut.ExportFile(path, SpreadsheetFileMode.CreateNew),
                Throws.TypeOf<IOException>()
            );
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Test]
    public void ExportStream_RendererSupportsStream_ShouldRenderDirectlyToStream() {
        FakeStreamRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer);
        using MemoryStream stream = new();

        sut.Export(stream);

        using (Assert.EnterMultipleScope()) {
            Assert.That(stream.ToArray(), Is.EqualTo(FakeStreamRenderer.StreamBytes));
            Assert.That(renderer.ByteArrayRenderCount, Is.Zero);
            Assert.That(renderer.RenderedLayouts.Single().SheetName, Is.EqualTo("Sheet1"));
        }
    }

    [Test]
    public void ExportStream_RendererDoesNotSupportStream_ShouldWriteRenderedBytes() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeRenderer());
        using MemoryStream stream = new();

        sut.Export(stream);

        Assert.That(stream.ToArray(), Is.EqualTo(ExportedBytes));
    }

    [Test]
    public void ExportStream_StreamIsNull_ShouldThrowArgumentNullException() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeRenderer());

        Assert.That(() => sut.Export((Stream)null!), Throws.ArgumentNullException);
    }

    [Test]
    public void ExportStream_StreamIsReadOnly_ShouldThrowArgumentException() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeRenderer());
        using MemoryStream stream = new([], writable: false);

        Assert.That(() => sut.Export(stream), Throws.ArgumentException);
    }

    [Test]
    public void ExportStream_WhenNoSheetsExist_ShouldThrowSheetDefinitionNotFoundException() {
        SpreadsheetDocument sut = new(new FakeStreamRenderer());
        using MemoryStream stream = new();

        Assert.That(() => sut.Export(stream), Throws.TypeOf<SheetDefinitionNotFoundException>());
    }

    [Test]
    public async Task ExportAsync_RendererSupportsStream_ShouldWriteRenderedStreamAsync() {
        FakeStreamRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer);
        using MemoryStream stream = new();

        await sut.ExportAsync(stream);

        using (Assert.EnterMultipleScope()) {
            Assert.That(stream.ToArray(), Is.EqualTo(FakeStreamRenderer.StreamBytes));
            Assert.That(renderer.ByteArrayRenderCount, Is.Zero);
        }
    }

    [Test]
    public async Task ExportAsync_RendererDoesNotSupportStream_ShouldWriteRenderedBytesAsync() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeRenderer());
        using MemoryStream stream = new();

        await sut.ExportAsync(stream);

        Assert.That(stream.ToArray(), Is.EqualTo(ExportedBytes));
    }

    [Test]
    public async Task ExportAsync_TokenIsCanceled_ShouldThrowOperationCanceledExceptionWithoutRenderingAsync() {
        FakeStreamRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer);
        using MemoryStream stream = new();
        using CancellationTokenSource cancellation = new();
        cancellation.Cancel();

        await Assert.ThrowsAsync<OperationCanceledException>(async () => await sut.ExportAsync(stream, cancellation.Token));
        Assert.That(renderer.RenderedLayouts, Is.Empty);
    }

    [Test]
    public async Task ExportAsync_RenderFails_ShouldNotWritePartialOutputAsync() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeStreamRenderer { ShouldFailAfterWrite = true });
        using MemoryStream stream = new();

        await Assert.ThrowsAsync<InvalidOperationException>(async () => await sut.ExportAsync(stream));
        Assert.That(stream.Length, Is.Zero);
    }

    [Test]
    public async Task ExportFileAsync_ShouldWriteExportedBytesAsync() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeStreamRenderer());
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.bin");

        try {
            await sut.ExportFileAsync(path);

            Assert.That(await File.ReadAllBytesAsync(path), Is.EqualTo(FakeStreamRenderer.StreamBytes));
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Test]
    public async Task ExportFileAsync_WhenCreateNewAndFileExists_ShouldThrowIOExceptionAndKeepFileAsync() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeStreamRenderer());
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.bin");

        try {
            await File.WriteAllBytesAsync(path, [0x01]);

            await Assert.ThrowsAsync<IOException>(async () => await sut.ExportFileAsync(path, SpreadsheetFileMode.CreateNew));
            Assert.That(await File.ReadAllBytesAsync(path), Is.EqualTo(new byte[] { 0x01 }));
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Test]
    public async Task ExportFileAsync_RenderFails_ShouldNotCreateFileAsync() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeStreamRenderer { ShouldFailAfterWrite = true });
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.bin");

        await Assert.ThrowsAsync<InvalidOperationException>(async () => await sut.ExportFileAsync(path));
        Assert.That(File.Exists(path), Is.False);
    }

    [Test]
    public void ExportWithOptions_DefaultOptions_ShouldExportWithoutValidation() {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        sut.CreateSheet("Diagnostics").AddTemplate(CreateInvalidRangeTemplate());

        byte[] result = sut.Export(ExportOptions.Default);

        using (Assert.EnterMultipleScope()) {
            Assert.That(result, Is.EqualTo(ExportedBytes));
            Assert.That(renderer.RenderedLayouts, Has.Count.EqualTo(1));
        }
    }

    [Test]
    public void ExportWithOptions_ValidateLayoutWithDiagnostics_ShouldThrowWithoutRendering() {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        sut.CreateSheet("Diagnostics").AddTemplate(CreateInvalidRangeTemplate());

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(
            () => sut.Export(new ExportOptions { ValidateLayout = true })
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(exception!.Diagnostics.Select(x => x.Code), Is.EqualTo(new[] { LayoutDiagnosticCodes.InvalidCellRange }));
            Assert.That(renderer.RenderedLayouts, Is.Empty);
        }
    }

    [Test]
    public void ExportWithOptions_ValidateCapabilitiesWithUnsupportedFeatures_ShouldThrow() {
        SpreadsheetDocument sut = CreateDocumentUsingAllCapabilities(new CapabilityRenderer(new RendererCapabilities()));

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(
            () => sut.Export(new ExportOptions { ValidateCapabilities = true })
        );

        Assert.That(
            exception!.Diagnostics.Select(x => x.Code),
            Is.All.EqualTo(LayoutDiagnosticCodes.UnsupportedRendererCapability)
        );
    }

    [Test]
    public void ExportWithOptions_ValidateLayoutOnly_ShouldIgnoreCapabilityDiagnostics() {
        SpreadsheetDocument sut = CreateDocumentUsingAllCapabilities(new CapabilityRenderer(new RendererCapabilities()));

        byte[] result = sut.Export(new ExportOptions { ValidateLayout = true });

        Assert.That(result, Is.EqualTo(ExportedBytes));
    }

    [Test]
    public void ExportWithOptions_ValidateAll_ShouldComputeEachTemplateLayoutOnce() {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        CountingSheetTemplate first = new();
        CountingSheetTemplate second = new();
        sut.CreateSheet("Counting").AddTemplates(first, second);

        sut.Export(new ExportOptions { ValidateLayout = true, ValidateCapabilities = true });

        using (Assert.EnterMultipleScope()) {
            Assert.That(first.GetLayoutCount, Is.EqualTo(1));
            Assert.That(second.GetLayoutCount, Is.EqualTo(1));
            Assert.That(renderer.RenderedLayouts.Single().Cells, Has.Count.EqualTo(2));
        }
    }

    [Test]
    public void ExportWithOptions_OptionsIsNull_ShouldThrowArgumentNullException() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeRenderer());

        Assert.That(() => sut.Export((ExportOptions)null!), Throws.ArgumentNullException);
    }

    [Test]
    public void ExportWithOptions_WhenNoSheetsExist_ShouldThrowSheetDefinitionNotFoundException() {
        SpreadsheetDocument sut = new(new FakeRenderer());

        Assert.That(
            () => sut.Export(new ExportOptions { ValidateLayout = true }),
            Throws.TypeOf<SheetDefinitionNotFoundException>()
        );
    }

    private static StubSheetTemplate CreateInvalidRangeTemplate() {
        return new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(0, 0),
                    Size = new Size(0, 1),
                    ValueGenerator = (_, _) => "A"
                }
            ],
            1,
            new Dictionary<int, double?>()
        ));
    }

    private sealed class CustomRowsParser : ITemplateJsonParser {
        public string TypeName => "CustomRows";

        public ISheetTemplate Parse(System.Text.Json.JsonElement element) {
            return new StubSheetTemplate(new TemplateLayout([], 2, new Dictionary<int, double?>()));
        }
    }

    private sealed class CountingSheetTemplate : ISheetTemplate {
        public int GetLayoutCount { get; private set; }

        public int ColumnSpan => 1;

        public int RowSpan => 1;

        public TemplateLayout GetLayout() {
            GetLayoutCount++;
            return new TemplateLayout(
                [new Cell { Point = new Point(0, 0), ValueGenerator = (_, _) => GetLayoutCount }],
                1,
                new Dictionary<int, double?>()
            );
        }
    }

    [TestCase("\"Medium\"", BorderLineStyle.Medium)]
    [TestCase("\"double\"", BorderLineStyle.Double)]
    [TestCase("3", BorderLineStyle.Thick)]
    public void FromJson_WithBorderStyle_ShouldPopulateCellStyle(string borderStyleJson, BorderLineStyle expected) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""
            [
              {
                "Templates": [
                  {
                    "Type": "Grid",
                    "Rows": [ { "Cells": [ { "Value": "A", "Style": { "BorderStyle": {{borderStyleJson}} } } ] } ]
                  }
                ]
              }
            ]
            """;

        SpreadsheetDocument document = SpreadsheetDocument.FromJson(json);
        Cell cell = document.GetSheet(0).Templates[0].GetLayout().Cells[0];

        Assert.That(cell.GetCellStyle().BorderStyle, Is.EqualTo(expected));
    }

    [Test]
    public void FromJson_GridCellWithWorkbookHyperlink_ShouldCreateWorkbookHyperlink() {
        Cell cell = ParseGridCell("""{ "SheetName": "dbo.Orders", "Cell": "B2", "Tooltip": "t" }""");

        WorkbookHyperlink? hyperlink = cell.GetHyperlink() as WorkbookHyperlink;

        using (Assert.EnterMultipleScope()) {
            Assert.That(hyperlink, Is.Not.Null);
            Assert.That(hyperlink!.Reference, Is.EqualTo("'dbo.Orders'!B2"));
            Assert.That(hyperlink.Tooltip, Is.EqualTo("t"));
        }
    }

    [Test]
    public void FromJson_GridCellWithExternalHyperlink_ShouldCreateExternalHyperlink() {
        Cell cell = ParseGridCell("""{ "Url": "https://example.com", "Tooltip": null }""");

        ExternalHyperlink? hyperlink = cell.GetHyperlink() as ExternalHyperlink;

        using (Assert.EnterMultipleScope()) {
            Assert.That(hyperlink, Is.Not.Null);
            Assert.That(hyperlink!.Url, Is.EqualTo("https://example.com"));
            Assert.That(hyperlink.Tooltip, Is.Null);
        }
    }

    [Test]
    public void FromJson_GridCellWithoutCell_ShouldDefaultToA1() {
        Cell cell = ParseGridCell("""{ "SheetName": "Main" }""");

        Assert.That(((WorkbookHyperlink)cell.GetHyperlink()!).Reference, Is.EqualTo("'Main'!A1"));
    }

    [Test]
    public void FromJson_GridCellWithDifferentPropertyCase_ShouldParse() {
        Cell cell = ParseGridCell("""{ "sheetname": "Main", "CELL": "c3", "tooltip": "t" }""");

        WorkbookHyperlink hyperlink = (WorkbookHyperlink)cell.GetHyperlink()!;

        using (Assert.EnterMultipleScope()) {
            Assert.That(hyperlink.Reference, Is.EqualTo("'Main'!C3"));
            Assert.That(hyperlink.Tooltip, Is.EqualTo("t"));
        }
    }

    [Test]
    public void FromJson_GridCellWithLowerCaseHyperlinkKey_ShouldParse() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """
            [ { "Templates": [ { "Type": "Grid", "Rows": [ { "Cells": [
              { "Value": "A", "hyperlink": { "url": "https://example.com", "tooltip": "t" } }
            ] } ] } ] } ]
            """;

        Cell cell = SpreadsheetDocument.FromJson(json).GetSheet(0).Templates[0].GetLayout().Cells[0];
        ExternalHyperlink? hyperlink = cell.GetHyperlink() as ExternalHyperlink;

        using (Assert.EnterMultipleScope()) {
            Assert.That(hyperlink, Is.Not.Null);
            Assert.That(hyperlink!.Url, Is.EqualTo("https://example.com"));
            Assert.That(hyperlink.Tooltip, Is.EqualTo("t"));
        }
    }

    [Test]
    public void FromJson_GridCellWithNullHyperlink_ShouldNotSetGenerator() {
        Cell cell = ParseGridCell("null");

        Assert.That(cell.HyperlinkGenerator, Is.Null);
    }

    [Test]
    public void FromJson_GridCellWithoutHyperlinkProperty_ShouldNotSetGenerator() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """[ { "Templates": [ { "Type": "Grid", "Rows": [ { "Cells": [ { "Value": "A" } ] } ] } ] } ]""";

        Cell cell = SpreadsheetDocument.FromJson(json).GetSheet(0).Templates[0].GetLayout().Cells[0];

        Assert.That(cell.HyperlinkGenerator, Is.Null);
    }

    [TestCase("""{ "Url": "javascript:alert(1)" }""", typeof(FormatException), "SE-JSON-003: $[0].Templates[0].Rows[0].Cells[0].Hyperlink.Url")]
    [TestCase("""{ "Url": "https://a.com", "SheetName": "x" }""", typeof(InvalidOperationException), "SE-JSON-003:")]
    [TestCase("{}", typeof(InvalidOperationException), "SE-JSON-003:")]
    [TestCase("""{ "Url": "https://a.com", "Cell": "A1" }""", typeof(InvalidOperationException), "SE-JSON-003:")]
    [TestCase("5", typeof(FormatException), "SE-JSON-001:")]
    [TestCase("""{ "SheetName": "x", "Cell": "A0" }""", typeof(FormatException), "SE-JSON-003: $[0].Templates[0].Rows[0].Cells[0].Hyperlink.Cell")]
    [TestCase("""{ "SheetName": "" }""", typeof(FormatException), "SE-JSON-003: $[0].Templates[0].Rows[0].Cells[0].Hyperlink.SheetName")]
    [TestCase("""{ "Url": 1 }""", typeof(FormatException), "SE-JSON-001:")]
    [TestCase("""{ "SheetName": "x", "Tooltip": 1 }""", typeof(FormatException), "SE-JSON-001:")]
    public void FromJson_GridCellWithInvalidHyperlink_ShouldThrowWithDiagnosticCode(
        string hyperlinkJson, Type expectedExceptionType, string expectedPrefix
    ) {
        Exception? exception = Assert.Catch(() => ParseGridCell(hyperlinkJson));

        using (Assert.EnterMultipleScope()) {
            Assert.That(exception!.GetType(), Is.EqualTo(expectedExceptionType));
            Assert.That(exception.Message, Does.StartWith(expectedPrefix));
        }
    }

    [Test]
    public void FromJson_RecordSetColumnWithHyperlink_ShouldSetFixedHyperlinkOnRecordCells() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """
            [ { "Templates": [ {
              "Type": "RecordSet",
              "Columns": [
                { "HeaderText": "Name", "FieldKey": "Name", "Hyperlink": { "SheetName": "dbo.Orders", "Cell": "B2" } },
                { "HeaderText": "Plain", "FieldKey": "Name" },
                { "HeaderText": "Null", "FieldKey": "Name", "Hyperlink": null }
              ],
              "Records": [ { "Name": "a" }, { "Name": "b" } ]
            } ] } ]
            """;

        IReadOnlyList<Cell> cells = SpreadsheetDocument.FromJson(json).GetSheet(0).Templates[0].GetLayout().Cells;
        Cell[] linked = cells.Where(x => x.Point.X == 0 && x.Point.Y > 0).ToArray();

        using (Assert.EnterMultipleScope()) {
            Assert.That(linked, Has.Length.EqualTo(2));
            Assert.That(linked.Select(x => ((WorkbookHyperlink)x.GetHyperlink()!).Reference), Is.All.EqualTo("'dbo.Orders'!B2"));
            Assert.That(cells.Where(x => x.Point.X > 0).Select(x => x.HyperlinkGenerator), Is.All.Null);
        }
    }

    [Test]
    public void FromJson_DataTableColumnWithHyperlink_ShouldSetFixedHyperlinkOnRecordCells() {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = """
            [ { "Templates": [ {
              "Type": "DataTable",
              "Columns": [
                { "ColumnName": "Name", "Hyperlink": { "Url": "https://example.com", "Tooltip": "t" } },
                { "ColumnName": "Other" }
              ],
              "Records": [ { "Name": "a", "Other": 1 }, { "Name": "b", "Other": 2 } ]
            } ] } ]
            """;

        IReadOnlyList<Cell> cells = SpreadsheetDocument.FromJson(json).GetSheet(0).Templates[0].GetLayout().Cells;
        Cell[] linked = cells.Where(x => x.Point.X == 0 && x.Point.Y > 0).ToArray();

        using (Assert.EnterMultipleScope()) {
            Assert.That(linked, Has.Length.EqualTo(2));
            Assert.That(linked.Select(x => ((ExternalHyperlink)x.GetHyperlink()!).Url), Is.All.EqualTo("https://example.com"));
            Assert.That(cells.Where(x => x.Point.X == 1).Select(x => x.HyperlinkGenerator), Is.All.Null);
        }
    }

    [TestCase("RecordSet", """{ "HeaderText": "H", "FieldKey": "Name", "Hyperlink": { "Url": "javascript:alert(1)" } }""", "$[0].Templates[0].Columns[0].Hyperlink.Url")]
    [TestCase("DataTable", """{ "ColumnName": "Name", "Hyperlink": { "Url": "javascript:alert(1)" } }""", "$[0].Templates[0].Columns[0].Hyperlink.Url")]
    public void FromJson_ColumnWithDisallowedScheme_ShouldThrowFormatException(
        string templateType, string columnJson, string expectedPath
    ) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""[ { "Templates": [ { "Type": "{{templateType}}", "Columns": [ {{columnJson}} ], "Records": [] } ] } ]""";

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(exception!.Message, Does.StartWith($"SE-JSON-003: {expectedPath}"));
    }

    private static Cell ParseGridCell(string hyperlinkJson) {
        SpreadsheetManager.SetRenderer(() => new FakeRenderer());
        string json = $$"""
            [ { "Templates": [ { "Type": "Grid", "Rows": [ { "Cells": [
              { "Value": "A", "Hyperlink": {{hyperlinkJson}} }
            ] } ] } ] } ]
            """;

        return SpreadsheetDocument.FromJson(json).GetSheet(0).Templates[0].GetLayout().Cells[0];
    }

    private static void AddHyperlinkSheet(SpreadsheetDocument document, string sheetName, params CellHyperlink?[] hyperlinks) {
        List<Cell> cells = [];

        for (int i = 0; i < hyperlinks.Length; i++) {
            CellHyperlink? hyperlink = hyperlinks[i];
            cells.Add(new Cell {
                Point = new Point(0, i),
                ValueGenerator = (_, _) => "link",
                HyperlinkGenerator = (_, _) => hyperlink
            });
        }

        document.CreateSheet(sheetName).AddTemplate(new StubSheetTemplate(
            new TemplateLayout(cells, hyperlinks.Length, new Dictionary<int, double?>())
        ));
    }

    private static SpreadsheetDocument CreateDocumentWithPageBreaks(ISpreadsheetRenderer renderer, int pageBreakCount) {
        SpreadsheetDocument document = new(renderer);
        AddSheetWithPageBreaks(document, "Main", pageBreakCount);
        return document;
    }

    private static void AddSheetWithPageBreaks(SpreadsheetDocument document, string sheetName, int pageBreakCount) {
        SheetDefinition sheet = document.CreateSheet(sheetName);
        for (int i = 0; i <= pageBreakCount; i++) {
            sheet.AddTemplate(
                new StubSheetTemplate(new TemplateLayout([], 1, new Dictionary<int, double?>())),
                i > 0
            );
        }
    }

    [Test]
    public void Export_DiagnosticsDisabledByDefault_ShouldNotUseDiagnosticsRenderer() {
        FakeDiagnosticsRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer);

        sut.Export();

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.IsFormulaDiagnosticsEnabled, Is.False);
            Assert.That(sut.FormulaDiagnostics, Is.Null);
            Assert.That(renderer.DiagnosticsRenderCount, Is.Zero);
            Assert.That(renderer.RenderCount, Is.EqualTo(1));
            Assert.That(
                sut.GetRendererCapabilityDiagnostics().Select(x => x.Message),
                Has.None.Contains(nameof(RendererCapabilities.SupportsFormulaDiagnostics))
            );
        }
    }

    [Test]
    public void Export_DiagnosticsEnabled_ShouldKeepDiagnosticsReturnedByRenderer() {
        FakeDiagnosticsRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer);

        SpreadsheetDocument returned = sut.SetFormulaDiagnosticsEnabled();
        byte[] bytes = sut.Export();

        using (Assert.EnterMultipleScope()) {
            Assert.That(returned, Is.SameAs(sut));
            Assert.That(renderer.DiagnosticsRenderCount, Is.EqualTo(1));
            Assert.That(renderer.RenderCount, Is.Zero);
            Assert.That(sut.FormulaDiagnostics, Is.SameAs(renderer.Diagnostics));
            Assert.That(bytes, Is.EqualTo(ExportedBytes));
        }
    }

    [Test]
    public async Task Export_DiagnosticsEnabledWithUnsupportedRenderer_ShouldThrowWithoutWritingAsync(
        [Values] bool useStreamRenderer
    ) {
        ISpreadsheetRenderer renderer = useStreamRenderer ? new FakeStreamRenderer() : new FakeRenderer();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer).SetFormulaDiagnosticsEnabled();
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.xlsx");
        using MemoryStream stream = new();
        string expectedMessage = $"Formula diagnostics are enabled, but renderer '{renderer.GetType().FullName}' "
            + "does not implement ISpreadsheetFormulaDiagnosticsRenderer.";

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                () => sut.Export(), Throws.TypeOf<NotSupportedException>().With.Message.EqualTo(expectedMessage)
            );
            Assert.That(
                () => sut.Export(new ExportOptions { ValidateLayout = true }), Throws.TypeOf<NotSupportedException>()
            );
            Assert.That(() => sut.ExportFile(path), Throws.TypeOf<NotSupportedException>());
            Assert.That(() => sut.Export(stream), Throws.TypeOf<NotSupportedException>());
            await Assert.ThrowsAsync<NotSupportedException>(async () => await sut.ExportAsync(stream));
            await Assert.ThrowsAsync<NotSupportedException>(async () => await sut.ExportFileAsync(path));
            Assert.That(stream.Length, Is.Zero);
            Assert.That(File.Exists(path), Is.False);
            Assert.That(sut.FormulaDiagnostics, Is.Null);
        }
    }

    [Test]
    public void Export_AfterFailedExport_ShouldClearDiagnostics() {
        FakeDiagnosticsRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer).SetFormulaDiagnosticsEnabled();
        sut.Export();

        renderer.ShouldFail = true;

        using (Assert.EnterMultipleScope()) {
            Assert.That(() => sut.Export(), Throws.InvalidOperationException);
            Assert.That(sut.FormulaDiagnostics, Is.Null);
        }
    }

    [Test]
    public void Export_AfterDisablingDiagnostics_ShouldClearDiagnostics() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeDiagnosticsRenderer())
            .SetFormulaDiagnosticsEnabled();
        sut.Export();

        sut.SetFormulaDiagnosticsEnabled(false).Export();

        Assert.That(sut.FormulaDiagnostics, Is.Null);
    }

    [Test]
    public void ExportFile_WhenWritingFails_ShouldKeepDiagnostics() {
        FakeDiagnosticsRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer).SetFormulaDiagnosticsEnabled();
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}", "missing.xlsx");

        using (Assert.EnterMultipleScope()) {
            Assert.That(() => sut.ExportFile(path), Throws.TypeOf<DirectoryNotFoundException>());
            Assert.That(sut.FormulaDiagnostics, Is.SameAs(renderer.Diagnostics));
        }
    }

    [Test]
    public async Task Export_DiagnosticsDisabled_ShouldNotUseDiagnosticsRendererInAnyMethodAsync() {
        FakeDiagnosticsRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer);
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.xlsx");
        using MemoryStream stream = new();

        try {
            sut.Export();
            sut.Export(new ExportOptions { ValidateLayout = true });
            sut.ExportFile(path);
            sut.Export(stream);
            await sut.ExportAsync(stream);
            await sut.ExportFileAsync(path);
        } finally {
            File.Delete(path);
        }

        using (Assert.EnterMultipleScope()) {
            Assert.That(renderer.DiagnosticsRenderCount, Is.Zero);
            Assert.That(renderer.RenderCount, Is.EqualTo(6));
            Assert.That(sut.FormulaDiagnostics, Is.Null);
        }
    }

    [Test]
    public async Task Export_RejectedBeforeStarting_ShouldKeepPreviousDiagnosticsAsync() {
        FakeDiagnosticsRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer).SetFormulaDiagnosticsEnabled();
        sut.Export();
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.xlsx");
        using MemoryStream readOnly = new([], writable: false);
        using MemoryStream stream = new();
        CancellationToken canceled = new(canceled: true);

        using (Assert.EnterMultipleScope()) {
            Assert.That(() => sut.Export((Stream)null!), Throws.ArgumentNullException);
            Assert.That(() => sut.Export(readOnly), Throws.ArgumentException);
            await Assert.ThrowsAsync<ArgumentNullException>(async () => await sut.ExportAsync(null!));
            await Assert.ThrowsAsync<ArgumentException>(async () => await sut.ExportAsync(readOnly));
            await Assert.ThrowsAsync<ArgumentNullException>(async () => await sut.ExportFileAsync(null!));
            Assert.That(
                async () => await sut.ExportAsync(stream, canceled), Throws.InstanceOf<OperationCanceledException>()
            );
            Assert.That(
                async () => await sut.ExportFileAsync(path, cancellationToken: canceled),
                Throws.InstanceOf<OperationCanceledException>()
            );
            Assert.That(sut.FormulaDiagnostics, Is.SameAs(renderer.Diagnostics));
            Assert.That(renderer.DiagnosticsRenderCount, Is.EqualTo(1));
        }
    }

    [TestCase("")]
    [TestCase(null)]
    public void ExportFile_InvalidPath_ShouldReplaceDiagnosticsBeforeThrowing(string? path) {
        FakeDiagnosticsRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer).SetFormulaDiagnosticsEnabled();
        sut.Export();
        IReadOnlyList<FormulaDiagnostic> second = [
            new FormulaDiagnostic("Sheet1", 3, 4, FormulaDiagnosticStatus.EvaluationDisabled, null)
        ];
        renderer.Diagnostics = second;

        using (Assert.EnterMultipleScope()) {
            Assert.That(() => sut.ExportFile(path!), Throws.InstanceOf<ArgumentException>());
            Assert.That(sut.FormulaDiagnostics, Is.SameAs(second));
        }
    }

    [Test]
    public async Task ExportFileAsync_EmptyPath_ShouldReplaceDiagnosticsBeforeThrowingAsync() {
        FakeDiagnosticsRenderer renderer = new();
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(renderer).SetFormulaDiagnosticsEnabled();
        sut.Export();
        IReadOnlyList<FormulaDiagnostic> second = [
            new FormulaDiagnostic("Sheet1", 3, 4, FormulaDiagnosticStatus.EvaluationDisabled, null)
        ];
        renderer.Diagnostics = second;

        using (Assert.EnterMultipleScope()) {
            await Assert.ThrowsAsync<ArgumentException>(async () => await sut.ExportFileAsync(""));
            Assert.That(sut.FormulaDiagnostics, Is.SameAs(second));
        }
    }

    [Test]
    public void Export_StreamWriteFails_ShouldClearDiagnostics() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new FakeDiagnosticsRenderer())
            .SetFormulaDiagnosticsEnabled();
        sut.Export();
        // 固定容量小於輸出內容，寫入時拋出例外
        using MemoryStream stream = new(new byte[1]);

        using (Assert.EnterMultipleScope()) {
            Assert.That(() => sut.Export(stream), Throws.TypeOf<NotSupportedException>());
            Assert.That(sut.FormulaDiagnostics, Is.Null);
        }
    }

    [Test]
    public void GetRendererCapabilityDiagnostics_DiagnosticsEnabledWithoutCapability_ShouldReportDiagnostic() {
        SpreadsheetDocument sut = CreateDocumentWithEmptySheet(new CapabilityRenderer(new RendererCapabilities()))
            .SetFormulaDiagnosticsEnabled();

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetRendererCapabilityDiagnostics();

        LayoutDiagnostic diagnostic = diagnostics.Single(
            x => x.Message.Contains(nameof(RendererCapabilities.SupportsFormulaDiagnostics))
        );
        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostic.Code, Is.EqualTo("SE-RENDERER-001"));
            Assert.That(
                diagnostic.Message,
                Is.EqualTo(
                    "Renderer capability 'SupportsFormulaDiagnostics' is disabled, "
                    + "but formula diagnostics are enabled."
                )
            );
            Assert.That(diagnostic.Range, Is.Null);
            Assert.That(diagnostic.Source, Is.Null);
            Assert.That(
                () => sut.Export(new ExportOptions { ValidateCapabilities = true }),
                Throws.TypeOf<SpreadsheetLayoutException>()
            );
        }
    }

    private static SpreadsheetDocument CreateDocumentWithEmptySheet(ISpreadsheetRenderer renderer) {
        SpreadsheetDocument document = new(renderer);
        document.CreateSheet("Sheet1").AddTemplate(new StubSheetTemplate(new TemplateLayout([], 0, new Dictionary<int, double?>())));
        return document;
    }

    private sealed class FakeStreamRenderer : ISpreadsheetStreamRenderer {
        public static readonly byte[] StreamBytes = [0x53, 0x54, 0x52];

        public string ContentType => FakeRenderer.ExpectedContentType;

        public string FileNameExtension => FakeRenderer.ExpectedFileNameExtension;

        public bool ShouldFailAfterWrite { get; init; }

        public int ByteArrayRenderCount { get; private set; }

        public IReadOnlyList<SheetLayout> RenderedLayouts { get; private set; } = [];

        public byte[] Render(IEnumerable<SheetLayout> layouts) {
            ByteArrayRenderCount++;
            RenderedLayouts = layouts.ToList();
            return ExportedBytes;
        }

        public void Render(IEnumerable<SheetLayout> layouts, Stream stream) {
            RenderedLayouts = layouts.ToList();
            stream.Write(StreamBytes, 0, StreamBytes.Length);
            if (ShouldFailAfterWrite) {
                throw new InvalidOperationException("Render failed.");
            }
        }
    }

    private sealed class FakeRenderer : ISpreadsheetRenderer {
        public const string ExpectedContentType = "application/test";
        public const string ExpectedFileNameExtension = ".test";

        public string ContentType => ExpectedContentType;

        public string FileNameExtension => ExpectedFileNameExtension;

        public IReadOnlyList<SheetLayout> RenderedLayouts { get; private set; } = [];

        public int RenderCount { get; private set; }

        public byte[] Render(IEnumerable<SheetLayout> layouts) {
            RenderCount++;
            RenderedLayouts = layouts.ToList();
            return ExportedBytes;
        }
    }

    private sealed class FakeDiagnosticsRenderer : ISpreadsheetFormulaDiagnosticsRenderer {
        public string ContentType => FakeRenderer.ExpectedContentType;

        public string FileNameExtension => FakeRenderer.ExpectedFileNameExtension;

        public IReadOnlyList<FormulaDiagnostic> Diagnostics { get; set; } = [
            new FormulaDiagnostic("Sheet1", 1, 2, FormulaDiagnosticStatus.NotCalculated, null)
        ];

        public bool ShouldFail { get; set; }

        public int RenderCount { get; private set; }

        public int DiagnosticsRenderCount { get; private set; }

        public byte[] Render(IEnumerable<SheetLayout> layouts) {
            RenderCount++;
            return ExportedBytes;
        }

        public IReadOnlyList<FormulaDiagnostic> RenderWithFormulaDiagnostics(
            IEnumerable<SheetLayout> layouts, Stream stream
        ) {
            DiagnosticsRenderCount++;
            if (ShouldFail) {
                throw new InvalidOperationException("Render failed.");
            }

            stream.Write(ExportedBytes, 0, ExportedBytes.Length);
            return Diagnostics;
        }
    }

    private sealed class CapabilityRenderer : ISpreadsheetRendererWithCapabilities {
        public CapabilityRenderer(RendererCapabilities capabilities) {
            Capabilities = capabilities;
        }

        public string ContentType => FakeRenderer.ExpectedContentType;

        public string FileNameExtension => FakeRenderer.ExpectedFileNameExtension;

        public RendererCapabilities Capabilities { get; }

        public int RenderCount { get; private set; }

        public byte[] Render(IEnumerable<SheetLayout> layouts) {
            RenderCount++;
            return ExportedBytes;
        }
    }

    private sealed class StubSheetTemplate(TemplateLayout layout) : ISheetTemplate {
        public int ColumnSpan => layout.Cells.Count == 0 ? 0 : layout.Cells.Max(x => x.Point.X + x.Size.Width);

        public int RowSpan => layout.RowSpan;

        public TemplateLayout GetLayout() => layout;
    }

    private static SpreadsheetDocument CreateDocumentUsingAllCapabilities(ISpreadsheetRenderer renderer) {
        SpreadsheetDocument document = new(renderer) {
            DefaultFont = new CellFont("Calibri", 11)
        };
        document.Properties.Title = "Capabilities";

        SheetDefinition sheet = document.CreateSheet("Capabilities");
        sheet.SetFreezePanes(1, 1);
        sheet.SetAutoFilterEnabled();
        sheet.SetPassword("password");
        sheet.SetPrintArea(new CellRange(0, 0, 2, 1));
        sheet.ConfigurePageSettings(settings => {
            settings.PageOrientation = PageOrientation.Landscape;
            settings.Header.Left.AddText("Header");
            settings.TopMargin = 1;
        });
        sheet.AddTemplate(new StubSheetTemplate(new TemplateLayout(
            [
                new Cell {
                    Point = new Point(0, 0),
                    Size = new Size(2, 1),
                    FormulaGenerator = (_, _) => "SUM(A1:A2)",
                    DataValidationGenerator = (_, _) => new DataValidation(),
                    HyperlinkGenerator = (_, _) => new WorkbookHyperlink("Second"),
                    CellStyleGenerator = (_, _) => new CellStyle { BottomBorderStyle = BorderLineStyle.Thin },
                    ImageGenerator = (_, _) => new CellImage(TestImages.Png)
                }
            ],
            1,
            new Dictionary<int, double?>()
        ) {
            RowOutlineLevels = new Dictionary<int, int> { [0] = 1 }
        }));
        document.CreateSheet("Second");

        return document;
    }

    [TestCase(-1)]
    [TestCase(8)]
    public void Export_RecordSetOutlineLevelOutOfRange_ShouldThrowWithoutRendering(int level) {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        RecordSetTemplate<Tuple<int>> records = new([Tuple.Create(1)]) { RecordOutlineLevelSelector = _ => level };
        records.Columns.Add("Value", x => x.Item1);
        sut.CreateSheet().AddTemplate(records);

        using (Assert.EnterMultipleScope()) {
            Assert.That(() => sut.Export(), Throws.TypeOf<ArgumentOutOfRangeException>());
            Assert.That(renderer.RenderCount, Is.Zero);
        }
    }

    [TestCase(-1)]
    [TestCase(8)]
    public void Export_CustomTemplateOutlineLevelOutOfRange_ShouldThrowWithoutRendering(int level) {
        FakeRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        sut.CreateSheet().AddTemplate(new InvalidOutlineTemplate(level));

        using (Assert.EnterMultipleScope()) {
            Assert.That(() => sut.Export(), Throws.TypeOf<ArgumentOutOfRangeException>());
            Assert.That(renderer.RenderCount, Is.Zero);
        }
    }

    private sealed class InvalidOutlineTemplate(int level) : ISheetTemplate {
        public int ColumnSpan => 1;

        public int RowSpan => 1;

        public TemplateLayout GetLayout() {
            return new TemplateLayout([], 1, new Dictionary<int, double?>()) {
                RowOutlineLevels = new Dictionary<int, int> { [0] = level }
            };
        }
    }
}
