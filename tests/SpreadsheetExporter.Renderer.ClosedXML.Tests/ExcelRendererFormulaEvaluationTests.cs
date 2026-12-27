using System.Drawing;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererFormulaEvaluationTests {
    private const string ShiftedSumIf = "SUMIF(Main!$A$1:$A$3,\">0\",Main!$B$1)";
    private static readonly XNamespace SpreadsheetNamespace =
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace RelationshipNamespace =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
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
    private static readonly Cell[] ShiftedSumIfCells = [
        CreateValueCell(0, 0, 1),
        CreateValueCell(0, 1, 1),
        CreateValueCell(0, 2, 1),
        CreateValueCell(1, 0, 10),
        CreateFormulaCell(1, 1, "SUM(1，2)"),
        CreateValueCell(1, 2, 30),
        CreateFormulaCell(2, 0, "1+2")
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

    [Test]
    public void Render_WithUnparsableFormulas_ShouldCalculateOtherFormulas(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), useStream, rewriteNormalFont,
            ("Main", [
                CreateValueCell(0, 0, 10),
                CreateValueCell(0, 1, 20),
                CreateFormulaCell(0, 2, "A1*2"),
                CreateFormulaCell(0, 3, "SUM(A1:A2)"),
                CreateFormulaCell(0, 4, "SUM(1，2)"),
                CreateFormulaCell(0, 5, "'[Book.xlsx]S'!A1"),
                CreateFormulaCell(0, 6, "ABS(1,2)"),
                CreateFormulaCell(0, 7, "Other!A1+1")
            ]),
            ("Other", [CreateValueCell(0, 0, 7), CreateFormulaCell(0, 1, "Main!A2+A1")])
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadResult(bytes, "Main", "A3"), Is.EqualTo(((string?)null, "20")));
            Assert.That(ReadResult(bytes, "Main", "A4"), Is.EqualTo(((string?)null, "30")));
            Assert.That(ReadResult(bytes, "Main", "A8"), Is.EqualTo(((string?)null, "8")));
            Assert.That(ReadResult(bytes, "Other", "A2"), Is.EqualTo(((string?)null, "27")));
            Assert.That(ReadFormula(bytes, "Main", "A5"), Is.EqualTo("SUM(1，2)"));
            Assert.That(ReadFormula(bytes, "Main", "A6"), Is.EqualTo("'[Book.xlsx]S'!A1"));
            Assert.That(ReadFormula(bytes, "Main", "A7"), Is.EqualTo("ABS(1,2)"));
            AssertNoResult(bytes, "Main", "A5", "A6", "A7");
            Assert.That(ReadAllFormulas(bytes), Has.None.EqualTo("NA()"));
        }
    }

    [Test]
    public void Render_UnparsableFormulaWithSpecialCharacters_ShouldKeepFormulaText(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        const string formula = "SUM(\"<a&b>\nc\"，1)";

        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), useStream, rewriteNormalFont,
            ("Main", [CreateFormulaCell(0, 0, formula)])
        );

        using XLWorkbook workbook = new(new MemoryStream(bytes));
        Assert.That(workbook.Worksheet("Main").Cell("A1").FormulaA1, Is.EqualTo(formula));
    }

    [Test]
    public void Render_UnparsableFormulasAddedOnSheetCreated_ShouldKeepFormulaAndArrayReference(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Cell("B1").FormulaA1 = "SUM(1，2)";
            worksheet.Range("C1:C2").FormulaArrayA1 = "SUM(2，3)";
        });

        byte[] bytes = RenderSheets(
            renderer, useStream, rewriteNormalFont, ("Main", [CreateFormulaCell(0, 0, "1+2")])
        );

        XElement arrayFormula = ReadCell(bytes, "Main", "C1").Element(SpreadsheetNamespace + "f")!;
        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadFormula(bytes, "Main", "B1"), Is.EqualTo("SUM(1，2)"));
            Assert.That(arrayFormula.Value, Is.EqualTo("SUM(2，3)"));
            Assert.That((string?)arrayFormula.Attribute("t"), Is.EqualTo("array"));
            Assert.That((string?)arrayFormula.Attribute("ref"), Is.EqualTo("C1:C2"));
            AssertNoResult(bytes, "Main", "B1", "C1", "C2");
            Assert.That(ReadCachedValue(bytes, "A1"), Is.EqualTo("3"));
        }
    }

    [Test]
    public void Render_MoreThan250DistinctFormulas_ShouldKeepEveryUnparsableFormula(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        const int count = 600;
        int[] unparsableRows = [0, 249, 250, count - 1];
        Cell[] cells = [
            .. Enumerable.Range(0, count).Select(row => CreateFormulaCell(
                0, row, unparsableRows.Contains(row) ? $"SUM({row}，1)" : $"{row}+0"
            ))
        ];

        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), useStream, rewriteNormalFont, ("Main", cells)
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadFormula(bytes, "Main", "A1"), Is.EqualTo("SUM(0，1)"));
            Assert.That(ReadFormula(bytes, "Main", "A250"), Is.EqualTo("SUM(249，1)"));
            Assert.That(ReadFormula(bytes, "Main", "A251"), Is.EqualTo("SUM(250，1)"));
            Assert.That(ReadFormula(bytes, "Main", "A600"), Is.EqualTo("SUM(599，1)"));
            AssertNoResult(bytes, "Main", "A1", "A250", "A251", "A600");
            Assert.That(ReadCachedValue(bytes, "A2"), Is.EqualTo("1"));
            Assert.That(ReadCachedValue(bytes, "A249"), Is.EqualTo("248"));
            Assert.That(ReadCachedValue(bytes, "A252"), Is.EqualTo("251"));
            Assert.That(ReadCachedValue(bytes, "A599"), Is.EqualTo("598"));
        }
    }

    [Test]
    public void Render_UnparsableFormulaToWriteOnlyStream_ShouldWriteLoadableWorkbook(
        [Values] bool rewriteNormalFont
    ) {
        SpreadsheetDocument document = CreateDocument(
            new ExcelRenderer(EvaluateOptions), rewriteNormalFont,
            ("Main", [CreateFormulaCell(0, 0, "SUM(1，2)"), CreateFormulaCell(0, 1, "1+2")])
        );
        using MemoryStream target = new();
        using RecordingStream stream = new(target, canReadAndSeek: false);

        document.Export(stream);

        using XLWorkbook workbook = new(new MemoryStream(target.ToArray()));
        Assert.That(workbook.Worksheet("Main").Cell("A1").FormulaA1, Is.EqualTo("SUM(1，2)"));
    }

    [Test]
    public void Render_FormulasReferencingUnparsableFormula_ShouldNotWriteCachedValues(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            if (worksheet.Name != "Main") {
                return;
            }

            worksheet.Workbook.DefinedNames.Add("Broken", worksheet.Range("A1"));
            worksheet.Range("C1:C2").FormulaArrayA1 = "SUM(2，3)";
            worksheet.Cell("D1").FormulaA1 = "COUNT(C2)";
            worksheet.Cell("F1").Value = "Col";
            worksheet.Cell("F2").FormulaA1 = "SUM(3，4)";
            worksheet.Cell("F3").Value = 3;
            worksheet.Range("F1:F3").CreateTable("T");
            worksheet.Cell("H1").FormulaA1 = "COUNT(T[Col])";
            worksheet.Cell("H2").FormulaA1 = "SUM(T[Col])";
        });
        string[] referrers = [
            "IFERROR(A1,0)", "COUNT(A1:A1)", "ISERROR(A1)", "SUMIF(A1:A1,\">1\")", "SUM(A1:A1)",
            "COUNT(A:A)", "COUNT(Broken)", "A1+1", "IFERROR(B1,9)"
        ];

        byte[] bytes = RenderSheets(
            renderer, useStream, rewriteNormalFont,
            ("Main", [
                CreateFormulaCell(0, 0, "SUM(1，2)"),
                .. referrers.Select((x, i) => CreateFormulaCell(1, i, x))
            ]),
            ("Other", [CreateFormulaCell(0, 0, "COUNT(Main!A1)"), CreateFormulaCell(0, 1, "A1*2")])
        );

        using (Assert.EnterMultipleScope()) {
            AssertNoResult(bytes, "Main", "B1", "B2", "B3", "B4", "B5", "B6", "B7", "B8", "B9");
            AssertNoResult(bytes, "Main", "D1", "H1", "H2");
            AssertNoResult(bytes, "Other", "A1", "A2");
        }
    }

    [Test]
    public void Render_IndirectAndOffset_ShouldNotDependOnWhetherTargetCanBeParsed([Values] bool useStream) {
        (string?, string?)[] parsable = RenderWithTarget("1+1");
        (string?, string?)[] unparsable = RenderWithTarget("SUM(1，2)");

        Assert.That(unparsable, Is.EqualTo(parsable));

        (string?, string?)[] RenderWithTarget(string target) {
            byte[] bytes = RenderSheets(
                new ExcelRenderer(EvaluateOptions), useStream, false,
                ("Main", [
                    CreateFormulaCell(0, 0, target),
                    CreateFormulaCell(1, 0, "COUNT(INDIRECT(\"A1\"))"),
                    CreateFormulaCell(1, 1, "COUNT(OFFSET(A2,-1,0))")
                ])
            );
            return [ReadResult(bytes, "Main", "B1"), ReadResult(bytes, "Main", "B2")];
        }
    }

    [Test]
    public void Render_FormulasNotReferencingUnparsableFormula_ShouldKeepResults(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), useStream, rewriteNormalFont,
            ("Main", [
                CreateFormulaCell(0, 0, "SUM(1，2)"),
                CreateFormulaCell(0, 1, "NA()"),
                CreateFormulaCell(0, 2, "IFERROR(A2,5)"),
                CreateFormulaCell(0, 3, "1/0")
            ])
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadResult(bytes, "Main", "A2"), Is.EqualTo(("e", "#N/A")));
            Assert.That(ReadResult(bytes, "Main", "A3"), Is.EqualTo(((string?)null, "5")));
            Assert.That(ReadResult(bytes, "Main", "A4"), Is.EqualTo(("e", "#DIV/0!")));
        }
    }

    [Test]
    public void Render_EvaluateFormulasDisabledWithUnparsableFormula_ShouldNotWriteAnyCachedValue(
        [Values] bool useStream, [Values] bool rewriteNormalFont
    ) {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(), useStream, rewriteNormalFont,
            ("Main", [
                CreateFormulaCell(0, 0, "SUM(1，2)"),
                CreateFormulaCell(0, 1, "1+2"),
                CreateFormulaCell(0, 2, "NA()")
            ])
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadFormula(bytes, "Main", "A1"), Is.EqualTo("SUM(1，2)"));
            AssertNoResult(bytes, "Main", "A1", "A2", "A3");
        }
    }

    [TestCase("1+2", true, true)]
    [TestCase("1/0", true, true)]
    [TestCase("SUM(1，2)", false, true)]
    [TestCase("SUM(1，2)", true, false)]
    [TestCase("A1", true, false)]
    [TestCase("CONCATENATE(1，2)", true, false)]
    [TestCase("CONCATENATE(1，2)", false, false)]
    public void Render_ToStream_ShouldBufferOnlyWhenPackageMustBeRewritten(
        string formula, bool evaluateFormulas, bool writesDirectly
    ) {
        // 直接寫出時由 SaveAs 分多次寫入；緩衝時只把整份內容寫出一次
        SpreadsheetDocument document = CreateDocument(
            new ExcelRenderer(new ExcelRendererOptions { EvaluateFormulas = evaluateFormulas }), false,
            ("Main", [CreateFormulaCell(0, 0, formula)])
        );
        using MemoryStream target = new();
        using RecordingStream stream = new(target, canReadAndSeek: true);

        document.Export(stream);

        Assert.That(stream.WriteCount, writesDirectly ? Is.GreaterThan(1) : Is.EqualTo(1));
    }

    [TestCase("\"ab\"&\"cd\"", "str", "abcd")]
    [TestCase("\"1\"&\"2\"", "str", "12")]
    [TestCase("1/0", "e", "#DIV/0!")]
    [TestCase("1=1", "b", "1")]
    public void Render_FirstCalculatedFormulaBeforeUncalculableFormula_ShouldWriteResultType(
        string first, string type, string value
    ) {
        foreach (string uncalculable in new[] { "B2", "@A1" }) {
            foreach (bool referenced in new[] { true, false }) {
                foreach (bool useStream in new[] { true, false }) {
                    List<Cell> cells = [
                        CreateValueCell(0, 0, 1),
                        CreateFormulaCell(1, 0, first),
                        CreateFormulaCell(1, 1, uncalculable)
                    ];
                    if (referenced) {
                        cells.Add(CreateFormulaCell(1, 2, "B2+1"));
                    }

                    byte[] bytes = RenderSheets(new ExcelRenderer(EvaluateOptions), useStream, false, ("Main", cells));

                    string context = $"{uncalculable}, referenced: {referenced}, stream: {useStream}";
                    Assert.That(ReadResult(bytes, "Main", "B1"), Is.EqualTo((type, value)), context);
                    AssertEveryNonNumericResultHasType(bytes);
                    Assert.DoesNotThrow(() => new XLWorkbook(new MemoryStream(bytes)).Dispose(), context);
                }
            }
        }
    }

    [Test]
    public void Render_FormulasRejectedOnAssignment_ShouldExportAndKeepFormulaText(
        [Values] bool useStream, [Values] bool rewriteNormalFont, [Values] bool evaluateFormulas
    ) {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(new ExcelRendererOptions { EvaluateFormulas = evaluateFormulas }),
            useStream, rewriteNormalFont,
            ("Main", [
                CreateValueCell(0, 0, 1),
                CreateValueCell(0, 1, 2),
                CreateValueCell(0, 2, 3),
                CreateFormulaCell(1, 0, "'[Book.xlsx]Sheet1'!A1"),
                CreateFormulaCell(1, 1, "SUM('[Book.xlsx]Sheet1'!A1:A3)"),
                CreateFormulaCell(1, 2, "CONCATENATE(1，2)"),
                CreateFormulaCell(1, 3, "CONCAT(1，2)"),
                CreateFormulaCell(1, 4, "=CONCATENATE(1，2)"),
                CreateFormulaCell(1, 5, "SUMIFS(A1:A3，A1:A3，1)"),
                CreateFormulaCell(1, 6, "A1*2")
            ])
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadFormula(bytes, "B1"), Is.EqualTo("'[Book.xlsx]Sheet1'!A1"));
            Assert.That(ReadFormula(bytes, "B2"), Is.EqualTo("SUM('[Book.xlsx]Sheet1'!A1:A3)"));
            Assert.That(ReadFormula(bytes, "B3"), Is.EqualTo("CONCATENATE(1，2)"));
            Assert.That(ReadFormula(bytes, "B4"), Is.EqualTo("CONCAT(1，2)"));
            Assert.That(ReadFormula(bytes, "B5"), Is.EqualTo("CONCATENATE(1，2)"));
            Assert.That(ReadFormula(bytes, "B6"), Is.EqualTo("SUMIFS(A1:A3，A1:A3，1)"));
            AssertNoResult(bytes, "Main", "B1", "B2", "B3", "B4", "B5", "B6");
            Assert.That(ReadCachedValue(bytes, "B7"), evaluateFormulas ? Is.EqualTo("2") : Is.Null);
            AssertNoPlaceholder(bytes);
        }
    }

    [Test]
    public void Render_FormulaRejectedOnAssignment_ShouldKeepCellSettings(
        [Values] bool useStream, [Values] bool evaluateFormulas
    ) {
        byte[] expected = RenderDecorated("1+2");
        byte[] actual = RenderDecorated("CONCATENATE(1，2)");

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadHyperlinkDisplay(actual), Is.Empty);
            // 改寫套件會調整根元素屬性的順序，因此只比較子元素
            Assert.That(
                ReadWorksheetWithoutFormulas(actual).Elements().Select(x => x.ToString()),
                Is.EqualTo(ReadWorksheetWithoutFormulas(expected).Elements().Select(x => x.ToString()))
            );
            Assert.That(
                ReadEntry(actual, "xl/styles.xml").ToString(),
                Is.EqualTo(ReadEntry(expected, "xl/styles.xml").ToString())
            );
        }

        byte[] RenderDecorated(string formula) {
            Cell cell = new() {
                Point = new Point(0, 0),
                Size = new Size(2, 1),
                FormulaGenerator = (_, _) => formula,
                HyperlinkGenerator = (_, _) => new WorkbookHyperlink("Main!A3"),
                DataValidationGenerator = (_, _) => new DataValidation(),
                CellStyleGenerator = (_, _) => new CellStyle {
                    DataFormat = "#,##0.00",
                    BottomBorderStyle = BorderLineStyle.Thin
                }
            };

            return RenderSheets(
                new ExcelRenderer(new ExcelRendererOptions { EvaluateFormulas = evaluateFormulas }), useStream, false,
                ("Main", [cell])
            );
        }
    }

    [TestCase("SUM(1，2)", true)]
    [TestCase("CONCATENATE(1，2)", true)]
    [TestCase("CONCATENATE(1，2)", false)]
    public void Render_HyperlinkOnFormulaWithoutResult_ShouldNotWritePlaceholderResult(
        string formula, bool evaluateFormulas
    ) {
        Cell cell = new() {
            Point = new Point(0, 0),
            FormulaGenerator = (_, _) => formula,
            HyperlinkGenerator = (_, _) => new WorkbookHyperlink("Main!A3")
        };

        byte[] bytes = RenderSheets(
            new ExcelRenderer(new ExcelRendererOptions { EvaluateFormulas = evaluateFormulas }), false, false,
            ("Main", [cell])
        );

        Assert.That(ReadHyperlinkDisplay(bytes), Is.Empty);
    }

    [Test]
    public void Render_CellsMovedOnSheetCreated_ShouldKeepRejectedFormulaAtNewLocation(
        [Values] bool useStream, [Values] bool evaluateFormulas
    ) {
        SheetCustomizingRenderer renderer = new(
            worksheet => {
                worksheet.Row(1).InsertRowsAbove(1);
                worksheet.Cell("B2").CopyTo(worksheet.Cell("D5"));
                worksheet.Cell("B3").FormulaA1 = "1+1";
                worksheet.Name = "Renamed";
            },
            new ExcelRendererOptions { EvaluateFormulas = evaluateFormulas }
        );

        byte[] bytes = RenderSheets(
            renderer, useStream, false,
            ("Main", [CreateFormulaCell(1, 0, "CONCATENATE(1，2)"), CreateFormulaCell(1, 1, "CONCATENATE(3，4)")])
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadFormula(bytes, "Renamed", "B2"), Is.EqualTo("CONCATENATE(1，2)"));
            Assert.That(ReadFormula(bytes, "Renamed", "D5"), Is.EqualTo("CONCATENATE(1，2)"));
            Assert.That(ReadFormula(bytes, "Renamed", "B3"), Is.EqualTo("1+1"));
            Assert.That(
                ReadResult(bytes, "Renamed", "B3").CachedValue, evaluateFormulas ? Is.EqualTo("2") : Is.Null
            );
            AssertNoPlaceholder(bytes);
        }
    }

    [Test]
    public void Render_ResultReadOnSheetCreated_ShouldKeepFormulasOfLaterSheets([Values] bool useStream) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            if (worksheet.Name == "First") {
                _ = worksheet.Cell("A1").Value;
            }
        });

        byte[] bytes = RenderSheets(
            renderer, useStream, false,
            ("First", [CreateFormulaCell(0, 0, "1+2")]),
            ("Second", [CreateFormulaCell(0, 0, "SUM(1，2)"), CreateFormulaCell(0, 1, "'[Book.xlsx]Sheet1'!A1")])
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadFormula(bytes, "Second", "A1"), Is.EqualTo("SUM(1，2)"));
            Assert.That(ReadFormula(bytes, "Second", "A2"), Is.EqualTo("'[Book.xlsx]Sheet1'!A1"));
            AssertNoResult(bytes, "Second", "A1", "A2");
            AssertNoPlaceholder(bytes);
        }
    }

    [Test]
    public void Render_FormulaEqualToTemporaryFormula_ShouldKeepFormula() {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), false, false,
            ("Main", [
                CreateFormulaCell(0, 0, "CONCATENATE(1，2)"), CreateFormulaCell(1, 0, "NA()&\"unparsable-formula-1\"")
            ])
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadFormula(bytes, "A1"), Is.EqualTo("CONCATENATE(1，2)"));
            Assert.That(ReadFormula(bytes, "B1"), Is.EqualTo("NA()&\"unparsable-formula-1\""));
        }
    }

    [TestCase("SUM(1，2)", "D1:E1", "D1:E1", false)]
    [TestCase("SUM(1，2)", "D1:E1", "E1:F1", false)]
    [TestCase("SUM(1，2)", "D1:D1", "D1:E1", false)]
    [TestCase("SUM(1，2)", "D2:D2", "D1:D2", true)]
    [TestCase("SUM(1，2)", "D2:E3", "D1:E3", true)]
    [TestCase("N(A2:A3)", "D1:E1", "D1:E1", false)]
    [TestCase("N(A2:A3)", "D2:E3", "D1:E3", true)]
    [TestCase("CHAR(7)", "D1:E1", "D1:E1", false)]
    [TestCase("CHAR(7)", "D2:E3", "D1:E3", true)]
    public void Render_ArrayFormulaWithoutResultInMergedRangeOrTable_ShouldKeepArrayFormula(
        string formula, string arrayRange, string otherRange, bool isTable
    ) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Range(arrayRange).FormulaArrayA1 = formula;
            if (isTable) {
                worksheet.Cell("D1").Value = "X";
                worksheet.Cell("E1").Value = "Y";
                worksheet.Range(otherRange).CreateTable("Data");
            } else {
                worksheet.Range(otherRange).Merge();
            }

            string first = arrayRange.Split(':')[0];
            worksheet.Cell("A5").FormulaA1 = $"IFERROR({first},9)";
            worksheet.Cell("B5").FormulaA1 = "1+1";
        });

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(renderer, useStream, false, ("Main", [CreateValueCell(0, 1, 5)]));
            XElement cellFormula = ReadEntry(bytes, "xl/worksheets/sheet1.xml")
                .Descendants(SpreadsheetNamespace + "f")
                .Single(x => x.Attribute("t") is not null);

            using (Assert.EnterMultipleScope()) {
                Assert.That(cellFormula.Value, Is.EqualTo(formula));
                Assert.That(cellFormula.Attribute("t")!.Value, Is.EqualTo("array"));
                Assert.That(cellFormula.Attribute("ref")!.Value, Is.EqualTo(arrayRange));
                AssertNoResult(bytes, "Main", arrayRange.Split(':')[0], "A5");
                Assert.That(ReadCachedValue(bytes, "B5"), Is.EqualTo("2"));
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [TestCase("SUM(1，2)", false)]
    [TestCase("N(A2)", false)]
    [TestCase("N(A2)", true)]
    [TestCase("N(Missing!A1)", true)]
    [TestCase("IFERROR(Missing!A1,CHAR(7))", false)]
    public void Render_FormulasReferencingMissingSheet_ShouldExport(string formula, bool readsResult) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Cell("A1").Value = "Col";
            worksheet.Range("A1:A3").CreateTable("Amounts");
            worksheet.Cell("D1").FormulaA1 = "SUM(Amounts[Col])+Missing!A1";
            worksheet.Cell("E1").FormulaA1 = "Missing!A1+A2";
            worksheet.Cell("F1").FormulaA1 = "A2*2";
            worksheet.Cell("G1").FormulaA1 = formula;
            if (readsResult) {
                // 讀取結果使 ClosedXML 先建立相依關係
                _ = worksheet.Cell("F1").Value;
            }
        });

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(renderer, useStream, false, ("Main", [CreateValueCell(0, 1, 5)]));

            using (Assert.EnterMultipleScope()) {
                AssertNoResult(bytes, "Main", "D1", "G1");
                Assert.That(ReadCachedValue(bytes, "E1"), Is.EqualTo("#REF!"));
                Assert.That(ReadCachedValue(bytes, "F1"), Is.EqualTo("10"));
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [Test]
    public void Render_UnparsableArrayFormulaStartingOutsideTableWithEvaluationDisabled_ShouldExport() {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Range("D2:E2").FormulaArrayA1 = "SUM(1，2)";
            worksheet.Cell("E1").Value = "X";
            worksheet.Range("E1:E2").CreateTable("Data");
        }, new ExcelRendererOptions { EvaluateFormulas = false });

        byte[] bytes = RenderSheets(renderer, true, false, ("Main", [CreateValueCell(0, 1, 5)]));
        XElement cellFormula = ReadEntry(bytes, "xl/worksheets/sheet1.xml")
            .Descendants(SpreadsheetNamespace + "f")
            .Single();

        using (Assert.EnterMultipleScope()) {
            Assert.That(cellFormula.Value, Is.EqualTo("SUM(1，2)"));
            Assert.That(cellFormula.Attribute("ref")!.Value, Is.EqualTo("D2:E2"));
            AssertNoPlaceholder(bytes);
        }
    }

    [TestCase(true)]
    [TestCase(false)]
    public void Render_ArrayFormulaDependingOnIsolatedFormula_ShouldRemoveResultsInWholeRange(bool isMerged) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Cell("C1").FormulaA1 = "SUM(1，2)";
            worksheet.Range("D1:E1").FormulaArrayA1 = "IFERROR(C1,9)";
            if (isMerged) {
                worksheet.Range("D1:E1").Merge();
            } else {
                worksheet.Cell("E1").Value = Blank.Value;
            }
        });

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(renderer, useStream, false, ("Main", [CreateValueCell(0, 1, 5)]));
            XElement? overwrittenCell = ReadEntry(bytes, "xl/worksheets/sheet1.xml")
                .Descendants(SpreadsheetNamespace + "c")
                .SingleOrDefault(x => x.Attribute("r")?.Value == "E1");

            using (Assert.EnterMultipleScope()) {
                AssertNoResult(bytes, "Main", "C1", "D1");
                Assert.That(overwrittenCell?.Element(SpreadsheetNamespace + "v"), Is.Null);
            }
        }
    }

    [Test]
    public void Render_ArrayResultWithControlCharacterWrittenToOtherFormula_ShouldExport() {
        SheetCustomizingRenderer renderer = new(worksheet => {
            // 陣列公式的結果會寫入整個範圍，包含後來改放其他公式的 D1
            worksheet.Range("D1:E1").FormulaArrayA1 = "CHAR(7)";
            worksheet.Cell("D1").FormulaA1 = "SUM(1，2)";
            worksheet.Cell("F1").FormulaA1 = "A2*2";
        });

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(renderer, useStream, false, ("Main", [CreateValueCell(0, 1, 5)]));

            using (Assert.EnterMultipleScope()) {
                AssertNoResult(bytes, "Main", "D1");
                Assert.That(ReadCachedValue(bytes, "F1"), Is.EqualTo("10"));
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [TestCase("SUM(1，2)", false)]
    [TestCase("SUM(1，2)", true)]
    [TestCase("N(A2)", false)]
    [TestCase("N(A2)", true)]
    [TestCase("CHAR(7)", false)]
    [TestCase("CHAR(7)", true)]
    public void Render_FormulaReferencingEmptyCellInIsolatedArrayRange_ShouldNotWriteResult(
        string formula, bool isMerged
    ) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Range("D1:E1").FormulaArrayA1 = formula;
            if (isMerged) {
                worksheet.Range("D1:E1").Merge();
            } else {
                worksheet.Cell("E1").Value = Blank.Value;
            }

            worksheet.Cell("F1").FormulaA1 = "E1+1";
            worksheet.Cell("G1").FormulaA1 = "A2*2";
        });

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(renderer, useStream, false, ("Main", [CreateValueCell(0, 1, 5)]));
            XDocument worksheet = ReadEntry(bytes, "xl/worksheets/sheet1.xml");
            XElement? emptyCell = worksheet
                .Descendants(SpreadsheetNamespace + "c")
                .SingleOrDefault(x => x.Attribute("r")?.Value == "E1");
            string?[] mergedRanges = [
                .. worksheet.Descendants(SpreadsheetNamespace + "mergeCell").Select(x => x.Attribute("ref")?.Value)
            ];

            using (Assert.EnterMultipleScope()) {
                AssertNoResult(bytes, "Main", "D1", "F1");
                Assert.That(emptyCell?.HasElements, Is.Not.True);
                Assert.That(ReadCachedValue(bytes, "G1"), Is.EqualTo("10"));
                Assert.That(mergedRanges, Is.EqualTo(isMerged ? new[] { "D1:E1" } : []));
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [Test]
    public void Render_ArrayFormulaWithReplacedFirstCellAndNoPrecedingFormula_ShouldKeepReplacedValue() {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Range("D1:E1").FormulaArrayA1 = "A2*2";
            worksheet.Cell("D1").Value = 7;
        });

        byte[] bytes = RenderSheets(renderer, true, false, ("Main", [CreateValueCell(0, 1, 5)]));

        Assert.That(ReadCachedValue(bytes, "D1"), Is.EqualTo("7"));
    }

    [Test]
    public void Render_ArrayFormulaWithReplacedFirstCellDependingOnIsolatedFormula_ShouldRemoveResults() {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Cell("C1").FormulaA1 = "SUM(1，2)";
            worksheet.Range("D1:E1").FormulaArrayA1 = "IFERROR(C1,9)";
            worksheet.Cell("D1").Value = 7;
            worksheet.Cell("F1").FormulaA1 = "E1+1";
        });

        byte[] bytes = RenderSheets(renderer, true, false, ("Main", [CreateValueCell(0, 1, 5)]));
        XElement arrayCell = ReadEntry(bytes, "xl/worksheets/sheet1.xml")
            .Descendants(SpreadsheetNamespace + "c")
            .Single(x => x.Attribute("r")?.Value == "E1");

        using (Assert.EnterMultipleScope()) {
            AssertNoResult(bytes, "Main", "C1", "F1");
            Assert.That(ReadCachedValue(bytes, "D1"), Is.EqualTo("7"));
            Assert.That(arrayCell.HasElements, Is.False);
            AssertNoPlaceholder(bytes);
        }
    }

    [Test]
    public void Render_ControlCharacterResultInHiddenMergedCell_ShouldExport() {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Cell("E1").FormulaA1 = "CHAR(7)";
            // 不清除被合併的儲存格，E1 仍保留公式
            worksheet.Range("D1:E1").Merge(false);
            worksheet.Cell("F1").FormulaA1 = "A2*2";
        });

        byte[] bytes = RenderSheets(renderer, true, false, ("Main", [CreateValueCell(0, 1, 5)]));

        using (Assert.EnterMultipleScope()) {
            AssertNoResult(bytes, "Main", "E1");
            Assert.That(ReadCachedValue(bytes, "F1"), Is.EqualTo("10"));
            AssertNoPlaceholder(bytes);
        }
    }

    [Test]
    public void Render_FormulaAssignedOnSheetCreatedIsRejected_ShouldThrowParsingException() {
        SheetCustomizingRenderer renderer = new(
            worksheet => worksheet.Cell("B1").FormulaA1 = "CONCATENATE(1，2)"
        );

        Assert.That(
            () => RenderSheets(renderer, false, false, ("Main", [CreateFormulaCell(0, 0, "1+2")])),
            Throws.TypeOf<global::ClosedXML.Parser.ParsingException>()
        );
    }

    [Test]
    public void Render_SumIfWithEqualSizedRangesBesideUnparsableFormula_ShouldKeepResults([Values] bool useStream) {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), useStream, false,
            ("Main", [
                CreateValueCell(0, 0, 1),
                CreateValueCell(0, 1, 2),
                CreateValueCell(0, 2, 3),
                CreateFormulaCell(1, 1, "SUM(1，2)"),
                CreateValueCell(6, 0, 10),
                CreateValueCell(6, 1, 20),
                CreateValueCell(6, 2, 30),
                CreateFormulaCell(3, 0, "SUMIF(A1:A3,\">0\",G1:G3)"),
                CreateFormulaCell(3, 1, "SUMIF(A1:A3,\">0\")"),
                CreateFormulaCell(3, 2, "SUMIF(A:A,\">0\",G:G)")
            ])
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadCachedValue(bytes, "D1"), Is.EqualTo("60"));
            Assert.That(ReadCachedValue(bytes, "D2"), Is.EqualTo("6"));
            Assert.That(ReadCachedValue(bytes, "D3"), Is.EqualTo("60"));
        }
    }

    [Test]
    public void Render_ShiftedSumIfWithoutUnparsableFormula_ShouldKeepResult([Values] bool useStream) {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), useStream, false,
            ("Main", [
                CreateValueCell(0, 0, 1),
                CreateValueCell(0, 1, 2),
                CreateValueCell(0, 2, 3),
                CreateValueCell(1, 0, 10),
                CreateValueCell(1, 1, 20),
                CreateValueCell(1, 2, 30),
                CreateFormulaCell(3, 0, "SUMIF(A1:A3,\">0\",B1)")
            ])
        );

        Assert.That(ReadCachedValue(bytes, "D1"), Is.EqualTo("60"));
    }

    [Test]
    public void Render_SumIfThatMayReadOutsideItsRanges_ShouldNotWriteCachedValues([Values] bool useStream) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            if (worksheet.Name == "Main") {
                worksheet.Range("E1:E2").FormulaArrayA1 = "SUMIF(A1:A3,\">0\",B1)";
                worksheet.Workbook.DefinedNames.Add("Amounts", "Main!$A$1:$A$3");
                worksheet.Cell("D7").FormulaA1 = "SUMIF(Amounts,\">0\",Amounts)";
            }
        });

        byte[] bytes = RenderSheets(
            renderer, useStream, false,
            ("Main", [
                CreateValueCell(0, 0, 1),
                CreateValueCell(0, 1, 2),
                CreateValueCell(0, 2, 3),
                CreateValueCell(1, 0, 10),
                CreateFormulaCell(1, 1, "SUM(1，2)"),
                CreateValueCell(1, 2, 30),
                CreateFormulaCell(3, 0, "SUMIF(A1:A3,\">0\",B1)"),
                CreateFormulaCell(3, 1, "D1+1"),
                CreateFormulaCell(3, 2, "SUMIF(A1:A3,MAX(1,0),G1:G3)"),
                CreateFormulaCell(3, 3, "SUMIF(A:A,\">0\",B1)"),
                CreateFormulaCell(3, 4, "SUMIF(A:B,\">0\",B1:C1)"),
                CreateFormulaCell(3, 5, "sumif(a1:a3,\">0\",b1)")
            ]),
            ("Other", [
                CreateFormulaCell(0, 0, "SUMIF(Main!1:3,\">0\",Main!B1:B3)"),
                CreateFormulaCell(1, 1, "SUMIF(Main!A1:A3,\">0\",Main!B1)")
            ])
        );

        using (Assert.EnterMultipleScope()) {
            AssertNoResult(bytes, "Main", "B2", "D1", "D2", "D3", "D4", "D5", "D6", "D7", "E1", "E2");
            AssertNoResult(bytes, "Other", "A1", "B2");
            Assert.That(ReadFormula(bytes, "D1"), Is.EqualTo("SUMIF(A1:A3,\">0\",B1)"));
            AssertNoPlaceholder(bytes);
        }
    }

    [Test]
    public void Render_SumIfWithVariousCriteriaBesideUnparsableFormula_ShouldNotWriteWrongResult() {
        string[] sheetNames = ["Data", "a b", "1) Data", "a(b", "a,b", "it's)", "x),1,C1)", "SUMIF(A", "{1}", "資料，1)"];
        string[] criteria = [
            "1", "\">0\"", "\"),C1:C3)\"", "\">0\"\"),\"", "\"'\"", "\"\"&1", "\">\"&0", "(1)", "{1}",
            "A1", "$A$1", "TRUE", "-1", "1%", "MAX(1,0)",
            .. sheetNames.Select(x => $"'{x.Replace("'", "''")}'!B1")
                .SelectMany(x => new[] { x, $"{x}&\"\"", $"\">\"&{x}", $"{x}+0", $"{x}&{x}" })
        ];
        string[] formulas = [
            .. criteria.SelectMany(
                x => new[] { "C1", "C$1", "Main!C1", "'Main'!C1", " C1 ", "C1:C3" }.Select(y => $"SUMIF(A1:A3,{x},{y})")
            )
        ];

        // 等值的 1+2 可以解析，算出的結果就是正確答案
        Dictionary<string, string?> expected = RenderFormulas("1+2");
        Dictionary<string, string?> actual = RenderFormulas("SUM(1，2)");

        using (Assert.EnterMultipleScope()) {
            Assert.That(expected.Values, Has.None.Null);
            Assert.That(
                actual.Where(x => x.Value is not null && x.Value != expected[x.Key]).Select(x => x.Key), Is.Empty
            );
        }

        Dictionary<string, string?> RenderFormulas(string referencedFormula) {
            byte[] bytes = RenderSheets(
                new ExcelRenderer(EvaluateOptions), false, false,
                [
                    ("Main", [
                        CreateValueCell(0, 0, 1),
                        CreateValueCell(0, 1, 1),
                        CreateValueCell(0, 2, 1),
                        CreateValueCell(2, 0, 10),
                        CreateFormulaCell(2, 1, referencedFormula),
                        CreateValueCell(2, 2, 30),
                        .. formulas.Select((x, i) => CreateFormulaCell(3, i, x))
                    ]),
                    .. sheetNames.Select(x => (x, new[] { CreateValueCell(1, 0, 1) }))
                ]
            );
            XElement worksheet = ReadWorksheet(bytes, "Main");

            return worksheet.Descendants(SpreadsheetNamespace + "c")
                .Where(x => x.Attribute("r")!.Value.StartsWith('D'))
                .ToDictionary(
                    x => x.Element(SpreadsheetNamespace + "f")!.Value,
                    x => x.Element(SpreadsheetNamespace + "v")?.Value
                );
        }
    }

    [TestCase("Data")]
    [TestCase("1) Data")]
    [TestCase("a, (b")]
    [TestCase("it's")]
    public void Render_SumIfWithQuotedSheetInCriteriaBesideUnparsableFormula_ShouldKeepResult(string sheetName) {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), false, false,
            ("Main", [
                CreateValueCell(0, 0, 1),
                CreateValueCell(0, 1, 2),
                CreateValueCell(0, 2, 1),
                CreateValueCell(2, 0, 10),
                CreateValueCell(2, 1, 20),
                CreateValueCell(2, 2, 30),
                CreateFormulaCell(3, 0, $"SUMIF(A1:A3,'{sheetName.Replace("'", "''")}'!B1,C1:C3)"),
                CreateFormulaCell(4, 0, "SUM(1，2)")
            ]),
            (sheetName, [CreateValueCell(1, 0, 1)])
        );

        Assert.That(ReadCachedValue(bytes, "D1"), Is.EqualTo("40"));
    }

    [TestCase("SUMIF(YTD2024,\">0\",YTD2025)")]
    [TestCase("SUMIF(YTD2024,\">0\")")]
    [TestCase("SUMIF(TAX2000000,\">0\",TAX3000000)")]
    [TestCase("SUMIF(XFD1:XFE1,\">0\",XFD2:XFE2)")]
    [TestCase("SUMIF(A0,\">0\",A0)")]
    [TestCase("SUMIF(\u212A1,\">0\",\u212A2)")]
    public void Render_SumIfWithNameThatLooksLikeAddressBesideUnparsableFormula_ShouldNotWriteResult(string formula) {
        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(
                new ExcelRenderer(EvaluateOptions), useStream, false,
                ("Main", [
                    CreateFormulaCell(0, 0, "SUM(1，2)"),
                    CreateFormulaCell(0, 1, formula),
                    CreateFormulaCell(0, 2, "1+2")
                ])
            );

            using (Assert.EnterMultipleScope()) {
                Assert.That(ReadFormula(bytes, "A2"), Is.EqualTo(formula));
                AssertNoResult(bytes, "Main", "A1", "A2");
                Assert.That(ReadCachedValue(bytes, "A3"), Is.EqualTo("3"));
            }
        }
    }

    [Test]
    public void Render_SumIfInsideTextOrSheetNameBesideUnparsableFormula_ShouldKeepResult([Values] bool useStream) {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), useStream, false,
            ("Main", [
                CreateFormulaCell(0, 0, "SUM(1，2)"),
                CreateFormulaCell(0, 1, "\"SUMIF(A1:A3,\"\">0\"\",B1:B1)\""),
                CreateFormulaCell(0, 2, "'SUMIF(A1)'!A1+1"),
                // 文字之後的 SUMIF 仍須檢查
                CreateFormulaCell(0, 3, "\"x\"&SUMIF(C1:C3,\">0\",D1)")
            ]),
            ("SUMIF(A1)", [CreateValueCell(0, 0, 4)])
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadCachedValue(bytes, "A2"), Is.EqualTo("SUMIF(A1:A3,\">0\",B1:B1)"));
            Assert.That(ReadCachedValue(bytes, "A3"), Is.EqualTo("5"));
            AssertNoResult(bytes, "Main", "A1", "A4");
        }
    }

    [Test]
    public void Render_SumIfWithLastRowAndColumnBesideUnparsableFormula_ShouldKeepResult() {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), false, false,
            ("Main", [
                CreateFormulaCell(0, 0, "SUM(1，2)"),
                CreateFormulaCell(0, 1, "SUMIF(XFD1048576,\">0\",XFC1048576)")
            ])
        );

        Assert.That(ReadCachedValue(bytes, "A2"), Is.EqualTo("0"));
    }

    [Test]
    public void Render_SumIfWithManyQuotesBesideUnparsableFormula_ShouldCompleteInTime() {
        string formula = $"SUMIF(B1:B3,\"{new string('"', 200)}\",MAX(1,0))";

        Task<byte[]> render = Task.Run(() => RenderSheets(
            new ExcelRenderer(EvaluateOptions), false, false,
            ("Main", [CreateFormulaCell(0, 0, "SUM(1，2)"), CreateFormulaCell(0, 1, formula)])
        ));

        Assert.That(render.Wait(TimeSpan.FromSeconds(5)), Is.True);
        AssertNoResult(render.Result, "Main", "A1", "A2");
    }

    [Test]
    public void Render_SumIfReferencingMissingSheetBesideUnparsableFormula_ShouldComplete([Values] bool useStream) {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), useStream, false,
            ("Main", [
                CreateFormulaCell(0, 0, "SUM(1，2)"),
                CreateFormulaCell(0, 1, "SUMIF(Missing!A1:A3,1,Missing!B1)")
            ])
        );

        AssertNoResult(bytes, "Main", "A1", "A2");
    }

    [TestCase("SUM(1，2)", "SUM(1，2)", true)]
    [TestCase("SUM(1，2)", null, true)]
    [TestCase("SUM(1，2)", "1+1", true)]
    [TestCase("SUM(1，2)", "SUM(1，2)", false)]
    [TestCase("SUM(1，2)", null, false)]
    [TestCase("SUM(1，2)", "1+1", false)]
    [TestCase("CONCATENATE(1，2)", null, true)]
    [TestCase("CONCATENATE(1，2)", null, false)]
    public void Render_TableColumnWithUnparsableFormula_ShouldKeepCellFormulasWithoutPlaceholder(
        string first, string? second, bool evaluateFormulas
    ) {
        SheetCustomizingRenderer renderer = new(
            worksheet => AddTable(worksheet, second is null ? 2 : 3),
            new ExcelRendererOptions { EvaluateFormulas = evaluateFormulas }
        );
        List<Cell> cells = [CreateFormulaCell(0, 1, first)];
        if (second is not null) {
            cells.Add(CreateFormulaCell(0, 2, second));
        }

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(renderer, useStream, false, ("Main", cells));

            using (Assert.EnterMultipleScope()) {
                Assert.That(ReadFormula(bytes, "A2"), Is.EqualTo(first));
                if (second is not null) {
                    Assert.That(ReadFormula(bytes, "A3"), Is.EqualTo(second));
                }

                Assert.That(ReadTable(bytes).Descendants(SpreadsheetNamespace + "calculatedColumnFormula"), Is.Empty);
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [Test]
    public void Render_ResultReadBeforeSavingWithoutEvaluation_ShouldNotWriteResult([Values] bool useStream) {
        SheetCustomizingRenderer renderer = new(
            worksheet => Assert.That(worksheet.Cell("A1").Value.GetNumber(), Is.EqualTo(3)),
            new ExcelRendererOptions { EvaluateFormulas = false }
        );

        byte[] bytes = RenderSheets(
            renderer, useStream, false,
            ("Main", [CreateFormulaCell(0, 0, "1+2"), CreateFormulaCell(0, 1, "CONCATENATE(1，2)")])
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(ReadFormula(bytes, "A2"), Is.EqualTo("CONCATENATE(1，2)"));
            AssertNoResult(bytes, "Main", "A1", "A2");
        }
    }

    [Test]
    public void Render_TableColumnBesideUnparsableFormula_ShouldKeepColumnFormula(
        [Values("1+1", "NA()")] string formula, [Values] bool useStream
    ) {
        SheetCustomizingRenderer renderer = new(worksheet => AddTable(worksheet, 3));

        byte[] bytes = RenderSheets(
            renderer, useStream, false,
            ("Main", [
                CreateFormulaCell(0, 1, formula),
                CreateFormulaCell(0, 2, formula),
                CreateFormulaCell(2, 0, "SUM(1，2)")
            ])
        );

        XElement columnFormula = ReadTable(bytes)
            .Descendants(SpreadsheetNamespace + "calculatedColumnFormula")
            .Single();
        Assert.That(columnFormula.Value, Is.EqualTo(formula));
    }

    [TestCase("Data", "A1:B3")]
    [TestCase("Sales-2026", "A1:B3")]
    [TestCase("Data", "$A$1:$B$3")]
    public void Render_TablesRenamedWhileSaving_ShouldKeepColumnFormulas(string tableName, string range) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Cell("A1").Value = "Col";
            worksheet.Cell("B1").Value = "Result";
            worksheet.Range(range).CreateTable(tableName);
            worksheet.Cell("B2").FormulaA1 = "N(A2)";
            worksheet.Cell("B3").FormulaA1 = "N(A3)";
        });

        byte[] bytes = RenderSheets(
            renderer, false, false,
            ("First", [CreateValueCell(0, 1, 1), CreateValueCell(0, 2, 2)]),
            ("Second", [CreateValueCell(0, 1, 3), CreateValueCell(0, 2, 4)])
        );

        Assert.That(
            ReadTables(bytes)
                .SelectMany(x => x.Descendants(SpreadsheetNamespace + "calculatedColumnFormula"))
                .Select(x => x.Value),
            Is.EqualTo(new[] { "N(A2)", "N(A2)" })
        );
    }

    [TestCase("SUM(1，2)", true)]
    [TestCase("SUM(1，2)", false)]
    [TestCase("SUMIF($D$1:$D$3,\">0\",$E$1)", true)]
    [TestCase("Total", true)]
    public void Render_CustomTotalsRowFormulaWithoutResult_ShouldKeepFormulaInTableDefinition(
        string formula, bool evaluateFormulas
    ) {
        SheetCustomizingRenderer renderer = new(
            worksheet => {
                AddTable(worksheet, 3);
                IXLTable table = worksheet.Table("Amounts");
                table.ShowTotalsRow = true;
                table.Field(0).TotalsRowFormulaA1 = formula;
                // 開啟總計列會插入一列，ClosedXML 因此改寫既有名稱的內容，名稱須在之後加入
                worksheet.Workbook.DefinedNames.Add("Total", ShiftedSumIf);
            },
            new ExcelRendererOptions { EvaluateFormulas = evaluateFormulas }
        );

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(
                renderer, useStream, false,
                ("Main", [
                    CreateFormulaCell(0, 1, "1+1"),
                    CreateFormulaCell(0, 2, "1+1"),
                    CreateFormulaCell(6, 0, "SUM(3，4)")
                ])
            );

            XElement table = ReadTable(bytes);
            using (Assert.EnterMultipleScope()) {
                Assert.That(
                    table.Descendants(SpreadsheetNamespace + "totalsRowFormula").Select(x => x.Value),
                    Is.EqualTo(new[] { formula })
                );
                Assert.That(
                    table.Descendants(SpreadsheetNamespace + "calculatedColumnFormula").Select(x => x.Value),
                    Is.EqualTo(new[] { "1+1" })
                );
                Assert.That(ReadFormula(bytes, "A4"), Is.EqualTo(formula));
                AssertNoResult(bytes, "Main", "A4", "G1");
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [TestCase("Total")]
    [TestCase("total*2")]
    [TestCase("IF(A1=1,Total,0)")]
    [TestCase("\"Total\"&'Total'!A1&Total")]
    [TestCase("Outer+1")]
    [TestCase("Outermost")]
    [TestCase("Local")]
    [TestCase("Main!Local")]
    [TestCase("COUNT(Items)")]
    [TestCase("ItemCount")]
    [TestCase("\\Rate.2024")]
    [TestCase("合計，稅")]
    [TestCase("QuotedCriteria")]
    [TestCase("_xlfn.SUMIF(A1:A3,\">0\",B1)")]
    [TestCase("COUNT(Amounts[Col])")]
    public void Render_FormulaReadingUntrackedCellsBesideUnparsableFormula_ShouldNotWriteResult(string formula) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            if (worksheet.Name != "Main") {
                return;
            }

            AddUntrackedNames(worksheet);
            worksheet.Cell("D1").FormulaA1 = formula;
            worksheet.Cell("D2").FormulaA1 = "D1+1";
            worksheet.Range("E1:E2").FormulaArrayA1 = formula;
            worksheet.Cell("F1").FormulaA1 = "COUNT(E2)";
        });

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(
                renderer, useStream, false, ("Main", ShiftedSumIfCells), ("Total", [CreateValueCell(0, 0, 4)])
            );

            using (Assert.EnterMultipleScope()) {
                Assert.That(ReadFormula(bytes, "D1"), Is.EqualTo(formula));
                Assert.That(ReadFormula(bytes, "E1"), Is.EqualTo(formula));
                AssertNoResult(bytes, "Main", "D1", "D2", "E1", "E2", "F1");
                Assert.That(ReadCachedValue(bytes, "C1"), Is.EqualTo("3"));
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [TestCase("IFERROR(Missing[a'#],0)+SUMIF(A1:A3,\">0\",B1)+'Main'!A1")]
    [TestCase("IFERROR(Missing[a'#],0)+Total+'Main'!A1")]
    public void Render_UntrackedCellsReadAfterEscapedApostrophe_ShouldNotWriteResult(string formula) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Workbook.DefinedNames.Add("Total", ShiftedSumIf);
            worksheet.Cell("D1").FormulaA1 = formula;
        });

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(renderer, useStream, false, ("Main", ShiftedSumIfCells));

            using (Assert.EnterMultipleScope()) {
                Assert.That(ReadFormula(bytes, "D1"), Is.EqualTo(formula));
                AssertNoResult(bytes, "Main", "D1");
            }
        }
    }

    [TestCase("Same", "3")]
    [TestCase("_xlfn.SUMIF(A1:A3,\">0\",A1:A3)", "3")]
    [TestCase("\"Total\"", "Total")]
    [TestCase("Totals+1", "11")]
    [TestCase("Total!A1", "4")]
    [TestCase("'Total'!A1", "4")]
    [TestCase("SUM(A1:A3)", "3")]
    public void Render_FormulaNotReadingUntrackedCellsBesideUnparsableFormula_ShouldKeepResult(
        string formula, string value
    ) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            if (worksheet.Name == "Main") {
                AddUntrackedNames(worksheet);
                worksheet.Workbook.DefinedNames.Add("Same", "SUMIF(Main!$A$1:$A$3,\">0\",Main!$A$1:$A$3)");
                worksheet.Workbook.DefinedNames.Add("Totals", "Main!$B$1");
                worksheet.Workbook.DefinedNames.Add("Sum", ShiftedSumIf);
            } else {
                worksheet.Workbook.Worksheet("Main").Cell("D1").FormulaA1 = formula;
            }
        });

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(
                renderer, useStream, false, ("Main", ShiftedSumIfCells), ("Total", [CreateValueCell(0, 0, 4)])
            );

            Assert.That(ReadCachedValue(bytes, "D1"), Is.EqualTo(value));
        }
    }

    [TestCase("SUM(Amounts[Col])")]
    [TestCase("SUM(Amounts[Col])+Total")]
    public void Render_TableColumnWithStructuredReferenceBesideUnparsableFormula_ShouldKeepColumnFormula(
        string formula
    ) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Workbook.DefinedNames.Add("Total", ShiftedSumIf);
            worksheet.Cell("A1").Value = "Col";
            worksheet.Cell("B1").Value = "Sum";
            worksheet.Range("A1:B3").CreateTable("Amounts");
            worksheet.Cell("B2").FormulaA1 = formula;
            worksheet.Cell("B3").FormulaA1 = formula;
        });

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(
                renderer, useStream, false,
                ("Main", [
                    CreateValueCell(0, 1, 1), CreateValueCell(0, 2, 2), CreateFormulaCell(4, 0, "SUM(1，2)")
                ])
            );

            using (Assert.EnterMultipleScope()) {
                Assert.That(
                    ReadTable(bytes).Descendants(SpreadsheetNamespace + "calculatedColumnFormula")
                        .Select(x => x.Value),
                    Is.EqualTo(new[] { formula })
                );
                AssertNoResult(bytes, "Main", "B2", "B3");
            }
        }
    }

    [TestCase("N(A2)")]
    [TestCase("N($A$2)")]
    [TestCase("N(Main!A2)")]
    [TestCase("N('My Sheet'!A2)")]
    [TestCase("N(A2:A3)")]
    [TestCase("N(+A2)")]
    [TestCase("N((A2))")]
    [TestCase("N(+(+A2))")]
    [TestCase("N((A2,A3))")]
    [TestCase("N(A2:A3 A2:B2)")]
    [TestCase("N(IF(TRUE,A2))")]
    [TestCase("N(IF(A2>0,1,A3))")]
    [TestCase("N(INDEX(A1:B3,2,1))")]
    [TestCase("N(A2:INDEX(A1:B3,3,1))")]
    [TestCase("_xlfn.N(A2)")]
    [TestCase("n(A2)")]
    [TestCase("IFERROR(N(A2),-1)")]
    [TestCase("SUM(1,N(A2))")]
    [TestCase("N(SUM(N(A2)))")]
    [TestCase("\"N(\"&N( A2 )")]
    public void Render_ReferencePassedToN_ShouldNotWriteResultOfItOrItsDependents(string formula) {
        List<Cell> cells = [
            CreateValueCell(0, 1, 5), CreateValueCell(0, 2, 6), CreateFormulaCell(3, 0, formula),
            CreateFormulaCell(4, 0, "D1+1"), CreateFormulaCell(5, 0, "IFERROR(E1,9)"), CreateFormulaCell(6, 0, "A2*2")
        ];

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(
                new ExcelRenderer(EvaluateOptions), useStream, false, ("Main", cells), ("My Sheet", [.. cells.Take(2)])
            );

            using (Assert.EnterMultipleScope()) {
                Assert.That(ReadFormula(bytes, "D1"), Is.EqualTo(formula));
                AssertNoResult(bytes, "Main", "D1", "E1", "F1");
                Assert.That(ReadCachedValue(bytes, "G1"), Is.EqualTo("10"));
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [TestCase("N(\"note\")", "0")]
    [TestCase("N(\"a(b,A2\")", "0")]
    [TestCase("N(5)", "5")]
    [TestCase("N(1E+1)", "10")]
    [TestCase("N(TRUE)", "1")]
    [TestCase("N(A2>1)", "1")]
    [TestCase("N(-A2)", "-5")]
    [TestCase("N(A2%)", "0.05")]
    [TestCase("N(A2*2)", "10")]
    [TestCase("N(SUM(A1:A2))", "6")]
    [TestCase("N(IF(A2>1,3,4))", "3")]
    [TestCase("N(INDEX({1,2},2))", "2")]
    [TestCase("SUMPRODUCT(N(A1:A2>1))", "1")]
    [TestCase("MIN(A1,A2)", "1")]
    [TestCase("LEN(\"N(A2)\")", "5")]
    public void Render_ValuePassedToNOrNotCallingN_ShouldKeepResult(string formula, string expected) {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), false, false,
            ("Main", [CreateValueCell(0, 0, 1), CreateValueCell(0, 1, 5), CreateFormulaCell(3, 0, formula)])
        );

        Assert.That(ReadCachedValue(bytes, "D1"), Is.EqualTo(expected));
    }

    [Test]
    public void Render_FormulaPassingItsOwnRowToN_ShouldNotAffectUnrelatedFormulas() {
        byte[] bytes = RenderSheets(
            new ExcelRenderer(EvaluateOptions), false, false,
            ("Main", [
                CreateValueCell(0, 1, 5), CreateFormulaCell(1, 1, "N(A2)"), CreateFormulaCell(2, 1, "1+1"),
                CreateFormulaCell(0, 2, "A2*2"), CreateFormulaCell(1, 2, "B2+1"), CreateFormulaCell(2, 2, "SUM(A1:A2)")
            ])
        );

        using (Assert.EnterMultipleScope()) {
            AssertNoResult(bytes, "Main", "B2", "B3");
            Assert.That(ReadCachedValue(bytes, "C2"), Is.EqualTo("2"));
            Assert.That(ReadCachedValue(bytes, "A3"), Is.EqualTo("10"));
            Assert.That(ReadCachedValue(bytes, "C3"), Is.EqualTo("5"));
        }
    }

    [Test]
    public void Render_ReferencePassedToNInArrayFormulaOrDefinedName_ShouldNotWriteResult([Values] bool useStream) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            IXLDefinedNames names = worksheet.Workbook.DefinedNames;
            names.Add("Outer", "Inner+1");
            names.Add("Inner", "N(Main!$A$2)");
            names.Add("Plain", "N(5)");
            worksheet.Cell("B1").FormulaA1 = "Inner";
            worksheet.Cell("C1").FormulaA1 = "Outer";
            worksheet.Range("D1:E1").FormulaArrayA1 = "N(A2:A3)";
            worksheet.Cell("F1").FormulaA1 = "D1+1";
            worksheet.Cell("G1").FormulaA1 = "Plain";
        });

        byte[] bytes = RenderSheets(renderer, useStream, false, ("Main", [CreateValueCell(0, 1, 5)]));

        using (Assert.EnterMultipleScope()) {
            AssertNoResult(bytes, "Main", "B1", "C1", "D1", "E1", "F1");
            Assert.That(ReadCachedValue(bytes, "G1"), Is.EqualTo("5"));
            Assert.That(ReadFormula(bytes, "D1"), Is.EqualTo("N(A2:A3)"));
            AssertNoPlaceholder(bytes);
        }
    }

    [TestCase('"')]
    [TestCase('\'')]
    [TestCase('(')]
    [TestCase('[')]
    public void Render_LongFormulaWithN_ShouldCompleteInTime(char repeated) {
        string formula = repeated == '('
            ? $"N({new string('(', 60)}1{new string(')', 60)})"
            : $"N(\"{new string(repeated == '"' ? ' ' : repeated, 100)}{new string('"', 200)}\")";

        Task<byte[]> render = Task.Run(() => RenderSheets(
            new ExcelRenderer(EvaluateOptions), false, false, ("Main", [CreateFormulaCell(0, 0, formula)])
        ));

        Assert.That(render.Wait(TimeSpan.FromSeconds(5)), Is.True);
        Assert.That(ReadCachedValue(render.Result, "A1"), Is.Not.Null);
    }

    [TestCase("CHAR(7)")]
    [TestCase("\"a\"&CHAR(1)")]
    [TestCase("A1")]
    [TestCase("A1&\"-x\"")]
    [TestCase("B1")]
    public void Render_TextResultThatXmlCannotStore_ShouldNotWriteResult(string formula) {
        List<Cell> cells = [
            CreateValueCell(0, 0, "a\u0002b"), CreateValueCell(1, 0, "x\uD800"), CreateFormulaCell(2, 0, formula),
            CreateFormulaCell(3, 0, "C1&\"z\""), CreateFormulaCell(4, 0, "LEN(A1)"),
            CreateFormulaCell(5, 0, "\"a\"&CHAR(9)"), CreateValueCell(6, 0, "\U0001F600"),
            CreateFormulaCell(7, 0, "G1&\"\"")
        ];

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(new ExcelRenderer(EvaluateOptions), useStream, false, ("Main", cells));

            using (Assert.EnterMultipleScope()) {
                Assert.That(ReadFormula(bytes, "C1"), Is.EqualTo(formula));
                AssertNoResult(bytes, "Main", "C1", "D1");
                Assert.That(ReadCachedValue(bytes, "E1"), Is.EqualTo("3"));
                Assert.That(ReadCachedValue(bytes, "F1"), Is.EqualTo("a\t"));
                Assert.That(ReadCachedValue(bytes, "H1"), Is.EqualTo("\U0001F600"));
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [TestCase("IFERROR(A1,CHAR(8))", "CHAR(7)")]
    [TestCase("A1", "CHAR(7)&C1")]
    [TestCase("SUM(1，2)", "CHAR(7)")]
    [TestCase("1+1", "IFERROR(N(A1),CHAR(7))")]
    public void Render_UnstorableResultCombinedWithOtherFailures_ShouldExport(string other, string formula) {
        List<Cell> cells = [
            CreateFormulaCell(0, 0, formula), CreateFormulaCell(1, 0, other),
            CreateFormulaCell(0, 1, "B2"), CreateFormulaCell(1, 1, "A2"), CreateFormulaCell(2, 0, "2+3")
        ];

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(new ExcelRenderer(EvaluateOptions), useStream, false, ("Main", cells));

            using (Assert.EnterMultipleScope()) {
                AssertNoResult(bytes, "Main", "A1", "A2", "B2");
                Assert.That(ReadCachedValue(bytes, "C1"), Is.EqualTo("5"));
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [TestCase("IFERROR(LEN(C1),CHAR(8))", "B1", "CHAR(7)")]
    [TestCase("IFERROR(LEN(C1),CHAR(8))", "B1+1", "CHAR(7)")]
    [TestCase("IFERROR(LEN(E1),CHAR(8))", "1+1", "C1", "D1", "CHAR(7)")]
    public void Render_UnstorableResultDependingOnLaterCell_ShouldExport(params string[] formulas) {
        List<Cell> cells = [.. formulas.Select((x, i) => CreateFormulaCell(i, 0, x))];

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(new ExcelRenderer(EvaluateOptions), useStream, false, ("Main", cells));

            using (Assert.EnterMultipleScope()) {
                AssertNoResult(bytes, "Main", "A1", $"{(char)('A' + formulas.Length - 1)}1");
                AssertNoPlaceholder(bytes);
            }
        }
    }

    [Test]
    public void Render_UnstorableResultInArrayFormulaBesideShiftedSumIf_ShouldExport([Values] bool useStream) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Range("A1:B1").FormulaArrayA1 = "CHAR(7)";
            worksheet.Cell("C1").FormulaA1 = "IFERROR(B1,CHAR(8))";
            worksheet.Cell("D1").FormulaA1 = ShiftedSumIf;
            worksheet.Cell("E1").FormulaA1 = "1+1";
        });

        byte[] bytes = RenderSheets(renderer, useStream, false, ("Main", [CreateValueCell(0, 1, 5)]));

        using (Assert.EnterMultipleScope()) {
            AssertNoResult(bytes, "Main", "A1", "B1", "C1", "D1");
            Assert.That(ReadCachedValue(bytes, "E1"), Is.EqualTo("2"));
            Assert.That(ReadFormula(bytes, "D1"), Is.EqualTo(ShiftedSumIf));
            AssertNoPlaceholder(bytes);
        }
    }

    [Test]
    public void Render_FormulaTextThatXmlCannotStore_ShouldThrowArgumentException() {
        ExcelRenderer renderer = new(EvaluateOptions);

        Assert.That(
            () => RenderSheets(renderer, false, false, ("Main", [CreateFormulaCell(0, 0, "\"a\u0001\"")])),
            Throws.ArgumentException
        );
    }

    [TestCase("N([@Col])")]
    [TestCase("N(A2)")]
    [TestCase("SUMIF($A$1:$A$3,Amounts[@Col],$C$1:$C$3)")]
    [TestCase("CHAR(7)")]
    [TestCase("IF((A2)=1,CHAR(7),\"ok\")")]
    public void Render_TableColumnOfFormulasWithoutResult_ShouldKeepColumnFormula(string formula) {
        SheetCustomizingRenderer renderer = new(worksheet => {
            worksheet.Cell("A1").Value = "Col";
            worksheet.Cell("B1").Value = "Result";
            worksheet.Range("A1:B3").CreateTable("Amounts");
            worksheet.Cell("B2").FormulaA1 = formula;
            // 相對參照逐列位移，整欄的 R1C1 公式才會相同
            worksheet.Cell("B3").FormulaA1 = formula.Replace("(A2)", "(A3)", StringComparison.Ordinal);
        });

        foreach (bool useStream in new[] { true, false }) {
            byte[] bytes = RenderSheets(
                renderer, useStream, false,
                ("Main", [
                    CreateValueCell(0, 1, 1), CreateValueCell(0, 2, 2), CreateFormulaCell(4, 0, "SUM(1，2)")
                ])
            );

            using (Assert.EnterMultipleScope()) {
                Assert.That(
                    ReadTable(bytes).Descendants(SpreadsheetNamespace + "calculatedColumnFormula")
                        .Select(x => x.Value).ToArray(),
                    Is.EqualTo(new[] { formula })
                );
                AssertNoResult(bytes, "Main", "B2");
                if (!formula.StartsWith("IF(", StringComparison.Ordinal)) {
                    AssertNoResult(bytes, "Main", "B3");
                }

                AssertNoPlaceholder(bytes);
            }
        }
    }

    private static byte[] Render(ExcelRendererOptions options, bool useStream, bool rewriteNormalFont) {
        return Render(new ExcelRenderer(options), useStream, rewriteNormalFont);
    }

    private static byte[] Render(
        ExcelRenderer renderer, bool useStream, bool rewriteNormalFont, IReadOnlyList<Cell>? cells = null
    ) {
        return RenderSheets(renderer, useStream, rewriteNormalFont, ("Main", cells ?? BasicCells));
    }

    private static SpreadsheetDocument CreateDocument(
        ExcelRenderer renderer, bool rewriteNormalFont, params (string Name, IReadOnlyList<Cell> Cells)[] sheets
    ) {
        SpreadsheetDocument document = new(renderer) {
            DefaultFont = rewriteNormalFont ? new CellFont("Arial", 14) : null
        };

        foreach ((string name, IReadOnlyList<Cell> cells) in sheets) {
            document.CreateSheet(name).AddTemplate(new TestTemplate(cells));
        }

        return document;
    }

    private static byte[] RenderSheets(
        ExcelRenderer renderer, bool useStream, bool rewriteNormalFont,
        params (string Name, IReadOnlyList<Cell> Cells)[] sheets
    ) {
        SpreadsheetDocument document = CreateDocument(renderer, rewriteNormalFont, sheets);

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

    private static XElement ReadWorksheet(byte[] bytes, string sheetName) {
        XElement workbook = ReadEntry(bytes, "xl/workbook.xml").Root!;
        string relationshipId = (string)workbook.Descendants(SpreadsheetNamespace + "sheet")
            .Single(x => (string?)x.Attribute("name") == sheetName)
            .Attribute(RelationshipNamespace + "id")!;
        string target = (string)ReadEntry(bytes, "xl/_rels/workbook.xml.rels").Root!.Elements()
            .Single(x => (string?)x.Attribute("Id") == relationshipId)
            .Attribute("Target")!;
        string entryName = target.StartsWith('/') ? target.TrimStart('/') : $"xl/{target}";

        return ReadEntry(bytes, entryName).Root!;
    }

    private static XElement ReadCell(byte[] bytes, string sheetName, string address) {
        return ReadWorksheet(bytes, sheetName).Descendants(SpreadsheetNamespace + "c")
            .Single(x => (string?)x.Attribute("r") == address);
    }

    private static (string? Type, string? CachedValue) ReadResult(byte[] bytes, string sheetName, string address) {
        XElement cell = ReadCell(bytes, sheetName, address);

        return ((string?)cell.Attribute("t"), (string?)cell.Element(SpreadsheetNamespace + "v"));
    }

    private static void AssertNoResult(byte[] bytes, string sheetName, params string[] addresses) {
        foreach (string address in addresses) {
            Assert.That(
                ReadResult(bytes, sheetName, address), Is.EqualTo(((string?)null, (string?)null)),
                $"{sheetName}!{address}"
            );
        }
    }

    private static string? ReadCachedValue(byte[] bytes, string address) {
        return ReadResult(bytes, "Main", address).CachedValue;
    }

    private static string? ReadCellType(byte[] bytes, string address) {
        return ReadResult(bytes, "Main", address).Type;
    }

    private static string? ReadFormula(byte[] bytes, string address) {
        return ReadFormula(bytes, "Main", address);
    }

    private static string? ReadFormula(byte[] bytes, string sheetName, string address) {
        return (string?)ReadCell(bytes, sheetName, address).Element(SpreadsheetNamespace + "f");
    }

    private static string[] ReadAllFormulas(byte[] bytes) {
        using XLWorkbook workbook = new(new MemoryStream(bytes));

        return [
            .. workbook.Worksheets
                .SelectMany(x => ReadWorksheet(bytes, x.Name).Descendants(SpreadsheetNamespace + "f"))
                .Select(x => x.Value)
        ];
    }

    private static string? ReadFullCalcOnLoadAttribute(byte[] bytes) {
        XElement workbook = ReadEntry(bytes, "xl/workbook.xml").Root!;

        return (string?)workbook.Element(workbook.Name.Namespace + "calcPr")?.Attribute("fullCalcOnLoad");
    }

    private static bool IsFullCalcOnLoad(byte[] bytes) {
        return ReadFullCalcOnLoadAttribute(bytes) is "1" or "true";
    }

    private static void AddTable(IXLWorksheet worksheet, int lastRow) {
        worksheet.Cell("A1").Value = "Col";
        worksheet.Range($"A1:A{lastRow}").CreateTable("Amounts");
    }

    private static void AddUntrackedNames(IXLWorksheet worksheet) {
        worksheet.Cell("J1").Value = "Col";
        worksheet.Cell("J2").FormulaA1 = "SUM(3，4)";
        worksheet.Cell("J3").Value = 5;
        worksheet.Range("J1:J3").CreateTable("Amounts");

        // 引用其他名稱的名稱先加入，判斷結果不得依賴加入的順序
        IXLDefinedNames names = worksheet.Workbook.DefinedNames;
        names.Add("Outermost", "Outer+1");
        names.Add("Outer", "TOTAL*2");
        names.Add("Total", ShiftedSumIf);
        names.Add("Items", "Amounts[Col]");
        names.Add("ItemCount", "COUNT(Amounts[Col])");
        names.Add("\\Rate.2024", ShiftedSumIf);
        names.Add("合計，稅", ShiftedSumIf);
        names.Add("QuotedCriteria", "SUMIF(Main!$A$1:$A$3,'1) Data'!$B$1,Main!$B$1)");
        worksheet.DefinedNames.Add("Local", ShiftedSumIf);
    }

    private static XElement ReadTable(byte[] bytes) {
        return ReadTables(bytes).Single();
    }

    private static IReadOnlyList<XElement> ReadTables(byte[] bytes) {
        using ZipArchive archive = new(new MemoryStream(bytes));
        List<XElement> tables = [];
        foreach (ZipArchiveEntry entry in archive.Entries
            .Where(x => x.FullName.Contains("tables/", StringComparison.Ordinal))
        ) {
            using Stream stream = entry.Open();
            tables.Add(XDocument.Load(stream).Root!);
        }

        return tables;
    }

    private static string? ReadHyperlinkDisplay(byte[] bytes) {
        return ReadEntry(bytes, "xl/worksheets/sheet1.xml")
            .Descendants(SpreadsheetNamespace + "hyperlink")
            .Single()
            .Attribute("display")
            ?.Value;
    }

    private static void AssertNoPlaceholder(byte[] bytes) {
        using ZipArchive archive = new(new MemoryStream(bytes));
        foreach (ZipArchiveEntry entry in archive.Entries) {
            using StreamReader reader = new(entry.Open());
            Assert.That(reader.ReadToEnd(), Does.Not.Contain("unparsable-formula-"), entry.FullName);
        }
    }

    private static void AssertEveryNonNumericResultHasType(byte[] bytes) {
        foreach (XElement cell in ReadWorksheet(bytes, "Main").Descendants(SpreadsheetNamespace + "c")) {
            string? value = (string?)cell.Element(SpreadsheetNamespace + "v");
            if (cell.Element(SpreadsheetNamespace + "f") is null || value is null || cell.Attribute("t") is not null) {
                continue;
            }

            Assert.That(
                double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out _), Is.True,
                $"{(string?)cell.Attribute("r")}: {value}"
            );
        }
    }

    private static XElement ReadWorksheetWithoutFormulas(byte[] bytes) {
        XElement worksheet = ReadWorksheet(bytes, "Main");
        foreach (XElement cell in worksheet.Descendants(SpreadsheetNamespace + "c").ToArray()) {
            if (cell.Element(SpreadsheetNamespace + "f") is not null) {
                cell.Attribute("t")?.Remove();
                cell.RemoveNodes();
            }
        }

        // ClosedXML 以儲存格的計算結果填入超連結的 display，屬於結果的一部分
        foreach (XElement hyperlink in worksheet.Descendants(SpreadsheetNamespace + "hyperlink")) {
            hyperlink.Attribute("display")?.Remove();
        }

        return worksheet;
    }

    private sealed class SheetCustomizingRenderer : ExcelRenderer {
        private readonly Action<IXLWorksheet> customize;

        public SheetCustomizingRenderer(Action<IXLWorksheet> customize) : this(customize, EvaluateOptions) { }

        public SheetCustomizingRenderer(Action<IXLWorksheet> customize, ExcelRendererOptions options) : base(options) {
            this.customize = customize;
        }

        protected override void OnSheetCreated(IXLWorksheet worksheet, SheetLayout context) {
            customize(worksheet);
        }
    }

    private sealed class RecordingStream : Stream {
        private readonly Stream target;
        private readonly bool canReadAndSeek;

        public RecordingStream(Stream target, bool canReadAndSeek) {
            this.target = target;
            this.canReadAndSeek = canReadAndSeek;
        }

        public int WriteCount { get; private set; }

        public override bool CanRead => canReadAndSeek;

        public override bool CanSeek => canReadAndSeek;

        public override bool CanWrite => true;

        public override long Length => canReadAndSeek ? target.Length : throw new NotSupportedException();

        public override long Position {
            get => canReadAndSeek ? target.Position : throw new NotSupportedException();
            set => target.Position = canReadAndSeek ? value : throw new NotSupportedException();
        }

        public override void Flush() {
            target.Flush();
        }

        public override int Read(byte[] buffer, int offset, int count) {
            return canReadAndSeek ? target.Read(buffer, offset, count) : throw new NotSupportedException();
        }

        public override long Seek(long offset, SeekOrigin origin) {
            return canReadAndSeek ? target.Seek(offset, origin) : throw new NotSupportedException();
        }

        public override void SetLength(long value) {
            if (!canReadAndSeek) {
                throw new NotSupportedException();
            }

            target.SetLength(value);
        }

        public override void Write(byte[] buffer, int offset, int count) {
            WriteCount++;
            target.Write(buffer, offset, count);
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
