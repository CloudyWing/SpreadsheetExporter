using System.Drawing;
using System.IO.Compression;
using System.Reflection;
using System.Xml.Linq;
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererFormulaDiagnosticsTests {
    private static readonly XNamespace SpreadsheetNamespace =
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace RelationshipNamespace =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly ExcelRendererOptions EvaluateOptions = new() { EvaluateFormulas = true };
    // 公式依序放在 B 欄第 1 列起，欄列索引不同，欄列對調時測試會失敗
    private static readonly string[] StatusFormulas = [
        "1+2", "0", "\"\"", "1=1", "Other!A1+1",
        "1/0", "INDIRECT(\"A1\")", "NOSUCH(1)", "NA()", "SQRT(-1)", "\"a\"+1", "Missing!A1",
        "B13", "SUM(1，2)", "'[Book.xlsx]S'!A1", "IFERROR(B14,0)", "COUNT(B15)"
    ];

    [Test]
    public async Task Export_EvaluateFormulasEnabled_ShouldReportStatusOfEachFormulaAsync(
        [Values] bool rewriteNormalFont
    ) {
        SpreadsheetDocument document = CreateStatusDocument(EvaluateOptions, rewriteNormalFont);

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        FormulaDiagnostic[] expected = [
            Error(1, 5, "#DIV/0!"),
            Error(1, 6, "#NAME?"),
            Error(1, 7, "#NAME?"),
            Error(1, 8, "#N/A"),
            Error(1, 9, "#NUM!"),
            Error(1, 10, "#VALUE!"),
            Error(1, 11, "#REF!"),
            NoError(1, 12, FormulaDiagnosticStatus.NotCalculated),
            NoError(1, 13, FormulaDiagnosticStatus.UnparsableFormula),
            NoError(1, 14, FormulaDiagnosticStatus.UnparsableFormula),
            NoError(1, 15, FormulaDiagnosticStatus.NotCalculated),
            NoError(1, 16, FormulaDiagnosticStatus.NotCalculated)
        ];
        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Is.EqualTo(expected));
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [Test]
    public async Task Export_EvaluateFormulasDisabled_ShouldReportEveryFormulaAsync([Values] bool rewriteNormalFont) {
        SpreadsheetDocument document = CreateStatusDocument(new ExcelRendererOptions(), rewriteNormalFont);

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        FormulaDiagnostic[] expected = [
            .. Enumerable.Range(0, 17).Select(row => NoError(1, row, FormulaDiagnosticStatus.EvaluationDisabled))
        ];
        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Is.EqualTo(expected));
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [TestCase("IFS(1", FormulaDiagnosticStatus.UnparsableFormula, null)]
    [TestCase("LET(x，1，x)", FormulaDiagnosticStatus.ErrorResult, "#NAME?")]
    public async Task Export_IncompleteNewerFunction_ShouldReportCellAsync(
        string formula, FormulaDiagnosticStatus status, string? errorValue
    ) {
        SpreadsheetDocument document = CreateDocument(
            new ExcelRenderer(EvaluateOptions), false, ("Main", [CreateFormulaCell(0, 0, formula)])
        );

        (byte[] _, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        Assert.That(diagnostics, Is.EqualTo(new[] { new FormulaDiagnostic("Main", 0, 0, status, errorValue) }));
    }

    [Test]
    public async Task Export_FormulaAfterReferencedCircularReference_ShouldReportNotCalculatedAsync() {
        SpreadsheetDocument document = CreateDocument(
            new ExcelRenderer(EvaluateOptions), false,
            ("Main", [
                CreateFormulaCell(0, 0, "A1"),
                CreateFormulaCell(0, 1, "A1+1"),
                CreateFormulaCell(0, 2, "1+4")
            ])
        );

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Does.Contain(NoError(0, 2, FormulaDiagnosticStatus.NotCalculated)));
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [TestCase("\"ab\"&\"cd\"", null)]
    [TestCase("1/0", "#DIV/0!")]
    [TestCase("1=1", null)]
    public async Task Export_UncalculableFormulaAfterTypedResult_ShouldMatchFileAsync(string first, string? error) {
        foreach (string uncalculable in new[] { "B2", "@A1" }) {
            SpreadsheetDocument document = CreateDocument(
                new ExcelRenderer(EvaluateOptions), false,
                ("Main", [
                    CreateFormulaCell(1, 0, first),
                    CreateFormulaCell(1, 1, uncalculable),
                    CreateFormulaCell(1, 2, "B2+1")
                ])
            );

            (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) =
                await ExportAsync(document, ExportMethod.Bytes);

            FormulaDiagnostic[] expected = [
                .. error is null ? Array.Empty<FormulaDiagnostic>() : [Error(1, 0, error)],
                NoError(1, 1, FormulaDiagnosticStatus.NotCalculated),
                NoError(1, 2, FormulaDiagnosticStatus.NotCalculated)
            ];
            Assert.That(diagnostics, Is.EqualTo(expected), uncalculable);
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [Test]
    public async Task Export_FormulasRejectedOnAssignment_ShouldReportEveryCellAsync([Values] bool evaluateFormulas) {
        SpreadsheetDocument document = CreateDocument(
            new ExcelRenderer(new ExcelRendererOptions { EvaluateFormulas = evaluateFormulas }), false,
            ("Main", [
                CreateFormulaCell(2, 0, "'[Book.xlsx]Sheet1'!A1"),
                CreateFormulaCell(1, 3, "CONCATENATE(1，2)")
            ])
        );

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        FormulaDiagnosticStatus status = evaluateFormulas
            ? FormulaDiagnosticStatus.UnparsableFormula
            : FormulaDiagnosticStatus.EvaluationDisabled;
        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Is.EqualTo(new[] { NoError(2, 0, status), NoError(1, 3, status) }));
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [Test]
    public async Task Export_ShiftedSumIfBesideUnparsableFormula_ShouldReportNotCalculatedAsync() {
        SpreadsheetDocument document = CreateDocument(
            new ExcelRenderer(EvaluateOptions), false,
            ("Main", [
                CreateFormulaCell(1, 1, "SUM(1，2)"),
                CreateFormulaCell(3, 0, "SUMIF(A1:A3,\">0\",B1)")
            ])
        );

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                diagnostics,
                Is.EqualTo(new[] {
                    NoError(3, 0, FormulaDiagnosticStatus.NotCalculated),
                    NoError(1, 1, FormulaDiagnosticStatus.UnparsableFormula)
                })
            );
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [Test]
    public async Task Export_NamesReadingUntrackedCellsBesideUnparsableFormula_ShouldReportNotCalculatedAsync() {
        SheetCustomizingRenderer renderer = new(EvaluateOptions, worksheet => {
            worksheet.Cell("F1").Value = "Col";
            worksheet.Cell("F2").FormulaA1 = "SUM(3，4)";
            worksheet.Range("F1:F2").CreateTable("T");
            worksheet.Workbook.DefinedNames.Add("Total", "SUMIF(Main!$A$1:$A$3,\">0\",Main!$B$1)");
            worksheet.Cell("D1").FormulaA1 = "Total";
            worksheet.Range("H1:H2").FormulaArrayA1 = "Total";
            worksheet.Range("I1:I2").FormulaArrayA1 = "COUNT(T[Col])";
        });
        SpreadsheetDocument document = CreateDocument(renderer, false, ("Main", [CreateFormulaCell(0, 0, "1+2")]));

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                diagnostics,
                Is.EqualTo(new[] {
                    NoError(3, 0, FormulaDiagnosticStatus.NotCalculated),
                    NoError(7, 0, FormulaDiagnosticStatus.NotCalculated),
                    NoError(8, 0, FormulaDiagnosticStatus.NotCalculated),
                    NoError(5, 1, FormulaDiagnosticStatus.UnparsableFormula),
                    NoError(7, 1, FormulaDiagnosticStatus.NotCalculated),
                    NoError(8, 1, FormulaDiagnosticStatus.NotCalculated)
                })
            );
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [Test]
    public async Task Export_FormulasChangedAfterReadingResult_ShouldMatchFileAsync() {
        SheetCustomizingRenderer renderer = new(EvaluateOptions, worksheet => {
            worksheet.Cell("B2").FormulaA1 = "B2";
            worksheet.Cell("B3").FormulaA1 = "\"a\"&\"b\"";
            worksheet.Cell("B4").FormulaA1 = "1=1";
            worksheet.Cell("B6").FormulaA1 = "B6";
            Assert.That(() => worksheet.Cell("B4").Value, Throws.InvalidOperationException);
            worksheet.Cell("B2").FormulaA1 = "C1+1";
            _ = worksheet.Cell("B2").Value;
            worksheet.Cell("C2").FormulaA1 = "B2";
        });
        SpreadsheetDocument document = CreateDocument(renderer, false, ("Main", [CreateFormulaCell(0, 0, "1+2")]));

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Does.Contain(NoError(1, 5, FormulaDiagnosticStatus.NotCalculated)));
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [TestCase("\"a\"&\"b\"", "str", "ab")]
    [TestCase("1=1", "b", "1")]
    [TestCase("0.1+0.2", null, "0.3")]
    [TestCase("1/3", null, "0.333333333333333")]
    [TestCase("10^20", null, "1E+20")]
    public async Task Export_ArrayFormulaAddedAfterReadingResult_ShouldWriteResultOfEveryCellAsync(
        string formula, string? type, string value
    ) {
        SheetCustomizingRenderer renderer = new(EvaluateOptions, worksheet => {
            worksheet.Cell("B2").FormulaA1 = "C3";
            worksheet.Cell("B3").FormulaA1 = "B3";
            worksheet.Range("E5:E7").FormulaArrayA1 = "@A1";
            Assert.That(() => worksheet.Cell("B2").Value, Throws.Exception);
            worksheet.Range("E2:E4").FormulaArrayA1 = formula;
        });
        SpreadsheetDocument document = CreateDocument(renderer, false, ("Main", [CreateFormulaCell(0, 0, "1+2")]));

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        using ZipArchive archive = new(new MemoryStream(bytes));
        using Stream sheet = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        Dictionary<string, XElement> cells = XDocument.Load(sheet)
            .Descendants(SpreadsheetNamespace + "c")
            .ToDictionary(x => (string)x.Attribute("r")!);
        using (Assert.EnterMultipleScope()) {
            foreach (string address in new[] { "E2", "E3", "E4" }) {
                Assert.That((string?)cells[address].Element(SpreadsheetNamespace + "v"), Is.EqualTo(value), address);
                Assert.That((string?)cells[address].Attribute("t"), Is.EqualTo(type), address);
            }

            Assert.That(diagnostics.Where(x => x.Column == 4).Select(x => x.Row), Is.EqualTo(new[] { 4, 5, 6 }));
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [Test]
    public async Task Export_WithArrayFormulasAndTables_ShouldReportEveryAffectedCellAsync(
        [Values] bool evaluateFormulas, [Values] bool rewriteNormalFont
    ) {
        SheetCustomizingRenderer renderer = new(new ExcelRendererOptions { EvaluateFormulas = evaluateFormulas },
            worksheet => {
                worksheet.Range("C1:C2").FormulaArrayA1 = "SUM(2，3)";
                worksheet.Range("E1:E2").FormulaArrayA1 = "1/0";
                worksheet.Cell("F1").Value = "Col";
                worksheet.Cell("F2").FormulaA1 = "SUM(3，4)";
                worksheet.Range("F1:F2").CreateTable("T");
                worksheet.Cell("H1").FormulaA1 = "COUNT(T[Col])";
            }
        );
        SpreadsheetDocument document = CreateDocument(
            renderer, rewriteNormalFont, ("Main", [CreateFormulaCell(0, 0, "1+2")])
        );

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        FormulaDiagnostic[] expected = evaluateFormulas
            ? [
                NoError(2, 0, FormulaDiagnosticStatus.UnparsableFormula),
                Error(4, 0, "#DIV/0!"),
                NoError(7, 0, FormulaDiagnosticStatus.NotCalculated),
                NoError(2, 1, FormulaDiagnosticStatus.UnparsableFormula),
                Error(4, 1, "#DIV/0!"),
                NoError(5, 1, FormulaDiagnosticStatus.UnparsableFormula)
            ]
            : [
                .. new (int Column, int Row)[] { (0, 0), (2, 0), (4, 0), (7, 0), (2, 1), (4, 1), (5, 1) }
                    .Select(x => NoError(x.Column, x.Row, FormulaDiagnosticStatus.EvaluationDisabled))
            ];
        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Is.EqualTo(expected));
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [Test]
    public async Task Export_WithMultipleSheets_ShouldOrderBySheetRowAndColumnAsync() {
        SpreadsheetDocument document = CreateDocument(
            new ExcelRenderer(EvaluateOptions), false,
            ("Second", [CreateFormulaCell(0, 1, "1/0"), CreateFormulaCell(2, 0, "1/0")]),
            ("First", [CreateFormulaCell(1, 0, "1/0")])
        );

        (byte[] _, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        Assert.That(
            diagnostics.Select(x => (x.SheetName, x.Column, x.Row)),
            Is.EqualTo(new[] { ("Second", 2, 0), ("Second", 0, 1), ("First", 1, 0) })
        );
    }

    [Test]
    public async Task Export_WithoutProblematicFormulas_ShouldReportEmptyListAsync() {
        SpreadsheetDocument document = CreateDocument(
            new ExcelRenderer(EvaluateOptions), false, ("Main", [CreateFormulaCell(0, 0, "1+2")])
        );

        (byte[] _, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, ExportMethod.Bytes);

        Assert.That(diagnostics, Is.Empty);
    }

    [Test]
    public async Task Export_WithEveryMethod_ShouldReportSameDiagnosticsAsync(
        [Values] ExportMethod method, [Values] bool rewriteNormalFont
    ) {
        (byte[] _, IReadOnlyList<FormulaDiagnostic> expected) = await ExportAsync(
            CreateStatusDocument(EvaluateOptions, rewriteNormalFont: false), ExportMethod.Bytes
        );

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(
            CreateStatusDocument(EvaluateOptions, rewriteNormalFont), method
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(diagnostics, Has.Count.EqualTo(12));
            Assert.That(diagnostics, Is.EqualTo(expected));
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    [Test]
    public void RenderWithFormulaDiagnostics_NullOrReadOnlyArguments_ShouldThrow() {
        ExcelRenderer renderer = new();

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                () => renderer.RenderWithFormulaDiagnostics(null!, new MemoryStream()),
                Throws.ArgumentNullException.With.Property(nameof(ArgumentException.ParamName)).EqualTo("layouts")
            );
            Assert.That(
                () => renderer.RenderWithFormulaDiagnostics([], null!),
                Throws.ArgumentNullException.With.Property(nameof(ArgumentException.ParamName)).EqualTo("stream")
            );
            Assert.That(
                () => renderer.RenderWithFormulaDiagnostics([], new MemoryStream([], writable: false)),
                Throws.ArgumentException.With.Property(nameof(ArgumentException.ParamName)).EqualTo("stream")
            );
        }
    }

    [Test]
    public void Export_SharedRendererInParallel_ShouldKeepDiagnosticsOfEachDocument() {
        ExcelRenderer renderer = new(EvaluateOptions);
        IReadOnlyList<FormulaDiagnostic>?[] results = new IReadOnlyList<FormulaDiagnostic>?[16];

        Parallel.For(0, results.Length, i => {
            SpreadsheetDocument document = CreateDocument(
                renderer, false, ("Main", [CreateFormulaCell(0, i, "1/0"), CreateFormulaCell(1, i, "SUM(1，2)")])
            );
            document.SetFormulaDiagnosticsEnabled();
            document.Export();
            results[i] = document.FormulaDiagnostics;
        });

        using (Assert.EnterMultipleScope()) {
            for (int i = 0; i < results.Length; i++) {
                Assert.That(
                    results[i],
                    Is.EqualTo(new[] {
                        Error(0, i, "#DIV/0!"),
                        NoError(1, i, FormulaDiagnosticStatus.UnparsableFormula)
                    }),
                    $"document {i}"
                );
            }
        }
    }

    [Test]
    public void FormulaDiagnostic_PublicContent_ShouldNotContainFormulaOrValue() {
        SpreadsheetDocument document = CreateDocument(
            new ExcelRenderer(EvaluateOptions), false,
            ("Main", [
                CreateFormulaCell(0, 0, "\"SecretText\"&(987654/0)"),
                CreateFormulaCell(0, 1, "SUM(987654，1)")
            ])
        );
        document.SetFormulaDiagnosticsEnabled();

        document.Export();

        string[] propertyNames = [
            .. typeof(FormulaDiagnostic).GetProperties(BindingFlags.Public | BindingFlags.Instance).Select(x => x.Name)
        ];
        using (Assert.EnterMultipleScope()) {
            Assert.That(
                propertyNames, Is.EquivalentTo(new[] { "SheetName", "Column", "Row", "Status", "ErrorValue" })
            );
            Assert.That(document.FormulaDiagnostics, Has.Count.EqualTo(2));
            foreach (FormulaDiagnostic diagnostic in document.FormulaDiagnostics!) {
                Assert.That(diagnostic.ToString(), Does.Not.Contain("SecretText").And.Not.Contain("987654"));
            }
        }
    }

    [Test]
    public void Export_WithDiagnosticsEnabled_ShouldWriteSameWorksheets([Values] bool evaluateFormulas) {
        ExcelRendererOptions options = new() { EvaluateFormulas = evaluateFormulas };
        SpreadsheetDocument disabled = CreateStatusDocument(options, rewriteNormalFont: false);
        SpreadsheetDocument enabled = CreateStatusDocument(options, rewriteNormalFont: false);
        enabled.SetFormulaDiagnosticsEnabled();

        byte[] expected = disabled.Export();
        byte[] actual = enabled.Export();

        using (Assert.EnterMultipleScope()) {
            foreach (string sheetName in new[] { "Main", "Other" }) {
                Assert.That(
                    ReadWorksheet(actual, sheetName).ToString(),
                    Is.EqualTo(ReadWorksheet(expected, sheetName).ToString())
                );
            }
        }
    }

    [Test]
    public async Task Export_FormulasThatCannotBeCalculatedCorrectly_ShouldMatchFileAsync(
        [Values] ExportMethod method, [Values] bool rewriteNormalFont
    ) {
        SpreadsheetDocument document = CreateDocument(
            new ExcelRenderer(EvaluateOptions), rewriteNormalFont,
            ("Main", [
                CreateFormulaCell(0, 0, "N(A2)"), CreateFormulaCell(1, 0, "CHAR(7)"),
                CreateFormulaCell(2, 0, "IFERROR(B1,CHAR(8))"), CreateFormulaCell(3, 0, "1+1")
            ])
        );

        (byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) = await ExportAsync(document, method);

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                diagnostics,
                Is.EqualTo(new[] {
                    NoError(0, 0, FormulaDiagnosticStatus.NotCalculated),
                    NoError(1, 0, FormulaDiagnosticStatus.NotCalculated),
                    NoError(2, 0, FormulaDiagnosticStatus.NotCalculated)
                })
            );
            AssertMatchesFile(bytes, diagnostics);
        }
    }

    private static FormulaDiagnostic Error(int column, int row, string errorValue) {
        return new FormulaDiagnostic("Main", column, row, FormulaDiagnosticStatus.ErrorResult, errorValue);
    }

    private static FormulaDiagnostic NoError(int column, int row, FormulaDiagnosticStatus status) {
        return new FormulaDiagnostic("Main", column, row, status, null);
    }

    private static SpreadsheetDocument CreateStatusDocument(ExcelRendererOptions options, bool rewriteNormalFont) {
        return CreateDocument(
            new ExcelRenderer(options), rewriteNormalFont,
            ("Main", [.. StatusFormulas.Select((x, row) => CreateFormulaCell(1, row, x))]),
            ("Other", [new Cell { Point = new Point(0, 0), ValueGenerator = (_, _) => 1 }])
        );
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

    private static Cell CreateFormulaCell(int column, int row, string formula) {
        return new Cell {
            Point = new Point(column, row),
            FormulaGenerator = (_, _) => formula
        };
    }

    private static async Task<(byte[] Bytes, IReadOnlyList<FormulaDiagnostic> Diagnostics)> ExportAsync(
        SpreadsheetDocument document, ExportMethod method
    ) {
        document.SetFormulaDiagnosticsEnabled();
        byte[] bytes = method switch {
            ExportMethod.Bytes => document.Export(),
            ExportMethod.BytesWithOptions => document.Export(
                new ExportOptions { ValidateLayout = true, ValidateCapabilities = true }
            ),
            ExportMethod.File => await ExportToFileAsync(document, useAsync: false),
            ExportMethod.FileAsync => await ExportToFileAsync(document, useAsync: true),
            _ => await ExportToWriteOnlyStreamAsync(document, method == ExportMethod.Async)
        };

        Assert.That(document.FormulaDiagnostics, Is.Not.Null);
        return (bytes, document.FormulaDiagnostics!);
    }

    private static async Task<byte[]> ExportToFileAsync(SpreadsheetDocument document, bool useAsync) {
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.xlsx");
        try {
            if (useAsync) {
                await document.ExportFileAsync(path);
            } else {
                document.ExportFile(path);
            }

            return await File.ReadAllBytesAsync(path);
        } finally {
            File.Delete(path);
        }
    }

    private static async Task<byte[]> ExportToWriteOnlyStreamAsync(SpreadsheetDocument document, bool useAsync) {
        using MemoryStream target = new();
        using WriteOnlyStream stream = new(target);
        if (useAsync) {
            await document.ExportAsync(stream);
        } else {
            document.Export(stream);
        }

        return target.ToArray();
    }

    private static void AssertMatchesFile(byte[] bytes, IReadOnlyList<FormulaDiagnostic> diagnostics) {
        // 只讀取輸出檔本身，不使用診斷相關的程式
        List<(string Sheet, string Address, string? Error)> fromFile = [];
        XElement workbook = ReadEntry(bytes, "xl/workbook.xml").Root!;
        foreach (XElement sheet in workbook.Descendants(SpreadsheetNamespace + "sheet")) {
            string name = (string)sheet.Attribute("name")!;
            XElement worksheet = ReadWorksheet(bytes, name);
            XElement[] cells = [.. worksheet.Descendants(SpreadsheetNamespace + "c")];
            HashSet<string> formulaAddresses = [];
            foreach (XElement cell in cells) {
                XElement? formula = cell.Element(SpreadsheetNamespace + "f");
                if (formula is null) {
                    continue;
                }

                formulaAddresses.Add((string)cell.Attribute("r")!);
                if ((string?)formula.Attribute("t") == "array") {
                    using XLWorkbook scratch = new();
                    IXLRange range = scratch.AddWorksheet("Range").Range((string)formula.Attribute("ref")!);
                    formulaAddresses.UnionWith(range.Cells().Select(x => x.Address.ToStringRelative()));
                }
            }

            foreach (XElement cell in cells) {
                string address = (string)cell.Attribute("r")!;
                if (!formulaAddresses.Contains(address)) {
                    continue;
                }

                string? value = (string?)cell.Element(SpreadsheetNamespace + "v");
                if (value is null) {
                    fromFile.Add((name, address, null));
                } else if ((string?)cell.Attribute("t") == "e") {
                    fromFile.Add((name, address, value));
                }
            }
        }

        IEnumerable<(string, string, string?)> fromDiagnostics = diagnostics.Select(
            x => (x.SheetName, $"{(char)('A' + x.Column)}{x.Row + 1}", x.ErrorValue)
        );
        Assert.That(fromDiagnostics, Is.EquivalentTo(fromFile));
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

    public enum ExportMethod {
        Bytes,
        BytesWithOptions,
        File,
        Stream,
        Async,
        FileAsync
    }

    private sealed class SheetCustomizingRenderer : ExcelRenderer {
        private readonly Action<IXLWorksheet> customize;

        public SheetCustomizingRenderer(ExcelRendererOptions options, Action<IXLWorksheet> customize) : base(options) {
            this.customize = customize;
        }

        protected override void OnSheetCreated(IXLWorksheet worksheet, SheetLayout context) {
            customize(worksheet);
        }
    }

    private sealed class WriteOnlyStream : Stream {
        private readonly Stream target;

        public WriteOnlyStream(Stream target) {
            this.target = target;
        }

        public override bool CanRead => false;

        public override bool CanSeek => false;

        public override bool CanWrite => true;

        public override long Length => throw new NotSupportedException();

        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Flush() {
            target.Flush();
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
