using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Drawings;
using OpenXmlPackaging = DocumentFormat.OpenXml.Packaging;
using OpenXmlSpreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// Renders spreadsheet data to Excel (.xlsx) format using ClosedXML.
/// </summary>
public class ExcelRenderer
    : ISpreadsheetRendererWithCapabilities, ISpreadsheetStreamRenderer, ISpreadsheetFormulaDiagnosticsRenderer {
    private const int MaxListFormulaLength = 255;
    private const string ClosedXmlDefaultFontName = "Calibri";
    private const int ClosedXmlDefaultFontSize = 11;
    private const int MaxHeaderFooterLength = 255;
    // 單位為英吋，容納一行文字
    private const double HeaderFooterDistance = 0.3;
    private static readonly RendererCapabilities excelCapabilities = new() {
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
    private readonly ExcelRendererOptions options;

    /// <summary>
    /// Initializes a new instance of the <see cref="ExcelRenderer"/> class
    /// with <see cref="ExcelRendererOptions.Default"/>.
    /// </summary>
    public ExcelRenderer() : this(ExcelRendererOptions.Default) { }

    /// <summary>
    /// Initializes a new instance of the <see cref="ExcelRenderer"/> class with the specified options.
    /// </summary>
    /// <param name="options">The options that control how the workbook is written.</param>
    /// <exception cref="ArgumentNullException"><paramref name="options"/> is <see langword="null"/>.</exception>
    public ExcelRenderer(ExcelRendererOptions options) {
        ArgumentNullException.ThrowIfNull(options);

        this.options = options;
    }

    /// <inheritdoc/>
    public string ContentType => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    /// <inheritdoc/>
    public string FileNameExtension => ".xlsx";

    /// <inheritdoc/>
    public RendererCapabilities Capabilities => excelCapabilities;

    /// <inheritdoc/>
    public byte[] Render(IEnumerable<SheetLayout> contexts) {
        ArgumentNullException.ThrowIfNull(contexts);

        SheetLayout[] layouts = [.. contexts];

        RejectedFormulas rejected = new();
        using XLWorkbook workbook = CreateWorkbook(layouts, rejected);
        (UnparsableFormulaIsolation? isolation, bool rewritesFormulas) = PrepareFormulas(workbook, rejected);
        using MemoryStream stream = new();
        SaveWorkbook(workbook, stream);
        RewritePackage(workbook, stream, isolation, rewritesFormulas, GetNormalFontToRewrite(layouts));

        return stream.ToArray();
    }

    /// <summary>
    /// Renders the specified sheet layouts and writes the workbook directly to the specified stream.
    /// </summary>
    /// <param name="layouts">The collection of sheet layouts to render.</param>
    /// <param name="stream">The writable stream that receives the workbook. The stream is not closed.</param>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="layouts"/> or <paramref name="stream"/> is <see langword="null"/>.
    /// </exception>
    /// <exception cref="ArgumentException"><paramref name="stream"/> is not writable.</exception>
    /// <remarks>
    /// <para>
    /// The complete workbook is first built in memory and then written to <paramref name="stream"/> in these cases:
    /// a default font is set whose name or size differs from Calibri 11; a formula has to be replaced during saving
    /// because it cannot be parsed; or <see cref="ExcelRendererOptions.EvaluateFormulas"/> is <see langword="true"/>
    /// and some formulas are not calculated, for example because of a circular reference, a reference passed to
    /// <c>N</c>, or a text result that XML cannot store. In these cases the peak memory usage is similar to
    /// <see cref="Render(IEnumerable{SheetLayout})"/>.
    /// </para>
    /// <para>
    /// The stream does not need to be readable or seekable.
    /// </para>
    /// </remarks>
    public void Render(IEnumerable<SheetLayout> layouts, Stream stream) {
        ValidateStreamRenderArguments(layouts, stream);

        SheetLayout[] contexts = [.. layouts];

        RejectedFormulas rejected = new();
        using XLWorkbook workbook = CreateWorkbook(contexts, rejected);
        WriteWorkbook(workbook, contexts, stream, rejected);
    }

    /// <inheritdoc/>
    public IReadOnlyList<FormulaDiagnostic> RenderWithFormulaDiagnostics(
        IEnumerable<SheetLayout> layouts, Stream stream
    ) {
        ValidateStreamRenderArguments(layouts, stream);

        SheetLayout[] contexts = [.. layouts];

        RejectedFormulas rejected = new();
        using XLWorkbook workbook = CreateWorkbook(contexts, rejected);
        UnparsableFormulaIsolation? isolation = WriteWorkbook(workbook, contexts, stream, rejected);
        return FormulaDiagnosticReader.Read(workbook, options.EvaluateFormulas, isolation);
    }

    private static void ValidateStreamRenderArguments(IEnumerable<SheetLayout> layouts, Stream stream) {
        ArgumentNullException.ThrowIfNull(layouts);
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) {
            throw new ArgumentException("Stream must be writable.", nameof(stream));
        }
    }

    private UnparsableFormulaIsolation? WriteWorkbook(
        XLWorkbook workbook, SheetLayout[] contexts, Stream stream, RejectedFormulas rejected
    ) {
        CellFont? normalFont = GetNormalFontToRewrite(contexts);
        (UnparsableFormulaIsolation? isolation, bool rewritesFormulas) = PrepareFormulas(workbook, rejected);
        if (normalFont is null && !rewritesFormulas) {
            SaveWorkbook(workbook, stream);
            return isolation;
        }

        // 改寫套件需要可讀寫、可定位的串流，呼叫端的串流不保證具備，因此先存到記憶體再整份寫出
        using MemoryStream buffer = new();
        SaveWorkbook(workbook, buffer);
        RewritePackage(workbook, buffer, isolation, rewritesFormulas, normalFont);
        buffer.WriteTo(stream);
        return isolation;
    }

    private (UnparsableFormulaIsolation? Isolation, bool RewritesFormulas) PrepareFormulas(
        XLWorkbook workbook, RejectedFormulas rejected
    ) {
        UnparsableFormulaIsolation? isolation = UnparsableFormulaIsolation.Isolate(
            workbook, options.EvaluateFormulas, rejected
        );
        if (!options.EvaluateFormulas) {
            return (isolation, isolation is not null);
        }

        if (isolation is null && workbook.Worksheets
            .SelectMany(UnparsableFormulaIsolation.GetFormulaCells)
            .Any(UnparsableFormulaIsolation.IsFirstCellReplaced)
        ) {
            // 陣列公式的結果會寫入整個範圍，先計算會蓋掉第一格後來改放的內容，因此只由 SaveAs 逐格計算
            return (null, true);
        }

        // 存檔前先算一次，才能在寫出任何內容前得知是否需要改寫；全部算完時 SaveAs 不再重複計算
        while (true) {
            (bool isIncomplete, IReadOnlyList<IXLCell> unwritableCells) = WorkbookCalculator.Calculate(workbook);
            if (unwritableCells.Count == 0) {
                return (isolation, isolation is not null || isIncomplete);
            }

            // 暫代公式的 #N/A 可能使引用端算出新的無法存檔結果，因此重新計算後再檢查
            int isolatedCount = isolation?.Formulas.Count ?? 0;
            isolation = UnparsableFormulaIsolation.IsolateResults(
                workbook, isolation, unwritableCells, rejected
            );
            if (isolation.Formulas.Count == isolatedCount) {
                // 沒有可隔離的公式時不再重算，由存檔拋出例外
                return (isolation, true);
            }
        }
    }

    private void RewritePackage(
        XLWorkbook workbook, MemoryStream package, UnparsableFormulaIsolation? isolation, bool rewritesFormulas,
        CellFont? normalFont
    ) {
        if (rewritesFormulas) {
            FormulaPackageRewriter.Rewrite(workbook, package, isolation, options.EvaluateFormulas);
        }

        if (normalFont is CellFont font) {
            ApplyNormalFont(package, font);
        }
    }

    private void SaveWorkbook(XLWorkbook workbook, Stream stream) {
        if (!options.EvaluateFormulas) {
            workbook.SaveAs(stream);
            return;
        }

        workbook.FullCalculationOnLoad = true;
        workbook.SaveAs(stream, new SaveOptions {
            EvaluateFormulasBeforeSaving = true
        });
    }

    private XLWorkbook CreateWorkbook(SheetLayout[] contextArray, RejectedFormulas rejected) {
        XLWorkbook workbook = new();
        try {
            if (GetDefaultFont(contextArray) is CellFont defaultFont) {
                SetDefaultFont(workbook, defaultFont);
            }

            // 屬性屬於整份文件，沿用第一個 layout 的設定
            if (contextArray.FirstOrDefault()?.DocumentProperties is DocumentProperties properties) {
                SetDocumentProperties(workbook, properties);
            }

            foreach (SheetLayout context in contextArray) {
                ArgumentNullException.ThrowIfNull(context);

                IXLWorksheet worksheet = workbook.Worksheets.Add(context.SheetName);
                ConfigureWorksheet(worksheet, context, rejected);
                OnSheetCreated(worksheet, context);
            }

            return workbook;
        } catch {
            workbook.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Called after a worksheet is created and configured.
    /// Override this method to perform additional customization using the ClosedXML API.
    /// </summary>
    /// <param name="worksheet">The ClosedXML worksheet.</param>
    /// <param name="context">The sheet context.</param>
    /// <remarks>
    /// <para>
    /// A template formula that ClosedXML rejects when it is assigned, for example <c>CONCATENATE(1，2)</c> with a
    /// full-width comma, is replaced by a temporary formula until the workbook is saved. Reading such a cell here
    /// returns the temporary formula, and its value is <c>#N/A</c>. The original formula is written to the file unless
    /// this method changes the formula or the value of the cell. A formula that is built from the temporary formula is
    /// not restored.
    /// </para>
    /// <para>
    /// An exception thrown while this method assigns a formula of its own is not handled by the renderer.
    /// </para>
    /// </remarks>
    protected virtual void OnSheetCreated(IXLWorksheet worksheet, SheetLayout context) { }

    private static void ConfigureWorksheet(
        IXLWorksheet worksheet, SheetLayout context, RejectedFormulas rejected
    ) {
        SetDefaultRowHeight(worksheet, context);
        SetSheetCells(worksheet, context.Cells, rejected);
        SetColumnWidths(worksheet, context.ColumnWidths);
        SetRowHeights(worksheet, context.RowHeights);
        SetRowOutlines(worksheet, context);
        SetPageSettings(worksheet, context.PageSettings);
        SetPrintArea(worksheet, context);
        SetRepeatHeaderRows(worksheet, context);
        SetPageBreaks(worksheet, context);
        SetFreezePanes(worksheet, context.FreezePanes);
        SetAutoFilter(worksheet, context);
        SetProtection(worksheet, context);
    }

    private static void SetRowOutlines(IXLWorksheet worksheet, SheetLayout layout) {
        if (!layout.RowOutlineLevels.Values.Any(x => x > 0)) {
            return;
        }

        foreach (KeyValuePair<int, int> pair in layout.RowOutlineLevels) {
            if (pair.Value > 0) {
                worksheet.Row(pair.Key + 1).OutlineLevel = pair.Value;
            }
        }

        worksheet.Outline.SummaryVLocation = layout.OutlineSummaryPosition == OutlineSummaryPosition.Above
            ? XLOutlineSummaryVLocation.Top
            : XLOutlineSummaryVLocation.Bottom;
    }

    private static CellFont? GetDefaultFont(SheetLayout[] contexts) {
        // 活頁簿只有一個預設字型，沿用第一個 layout 的設定
        return contexts.FirstOrDefault()?.DefaultFont;
    }

    private static CellFont? GetNormalFontToRewrite(SheetLayout[] contexts) {
        return GetDefaultFont(contexts) is CellFont defaultFont && ShouldRewriteNormalFont(defaultFont)
            ? defaultFont
            : null;
    }

    private static bool ShouldRewriteNormalFont(CellFont defaultFont) {
        // 名稱與字級都沒有指定，或解析後仍是 ClosedXML 的預設字型（Calibri 11）時，Normal 字型已符合，不需改寫
        return (!string.IsNullOrWhiteSpace(defaultFont.Name)
                && !string.Equals(defaultFont.Name, ClosedXmlDefaultFontName, StringComparison.OrdinalIgnoreCase)
            )
            || (defaultFont.Size > 0 && defaultFont.Size != ClosedXmlDefaultFontSize);
    }

    private static void ApplyNormalFont(MemoryStream stream, CellFont defaultFont) {
        // ClosedXML 沒有設定 Normal 樣式字型的公開 API，存檔時 fonts 第一筆與 Normal 固定為 Calibri 11。
        // 這裡把第一筆字型改為預設字型的名稱與字級，原本的第一筆字型移到 fonts 末端，
        // 其他樣式對第一筆字型的參照一併改指向移動後的位置，因此明確指定 Calibri 11 的儲存格字型不變。
        // 只有 Normal 所指的 cellStyleXfs 項目保留指向第一筆。
        using OpenXmlPackaging.SpreadsheetDocument document = OpenXmlPackaging.SpreadsheetDocument.Open(stream, true);

        OpenXmlSpreadsheet.Stylesheet stylesheet = document.WorkbookPart?.WorkbookStylesPart?.Stylesheet
            ?? throw new InvalidOperationException("The workbook does not contain a stylesheet.");
        OpenXmlSpreadsheet.Fonts fonts = stylesheet.Fonts
            ?? throw new InvalidOperationException("The workbook stylesheet does not contain fonts.");
        OpenXmlSpreadsheet.Font normalFont = fonts.Elements<OpenXmlSpreadsheet.Font>().FirstOrDefault()
            ?? throw new InvalidOperationException("The workbook stylesheet does not contain a base font.");
        uint normalFormatId = stylesheet.CellStyles?
            .Elements<OpenXmlSpreadsheet.CellStyle>()
            .FirstOrDefault(x => x.BuiltinId?.Value == 0)?
            .FormatId?.Value
            ?? throw new InvalidOperationException("The workbook stylesheet does not contain the Normal style.");

        uint movedFontId = (uint)fonts.Elements<OpenXmlSpreadsheet.Font>().Count();
        fonts.Append(normalFont.CloneNode(true));
        fonts.Count = movedFontId + 1;

        if (!string.IsNullOrWhiteSpace(defaultFont.Name)) {
            normalFont.FontName = new OpenXmlSpreadsheet.FontName { Val = defaultFont.Name };
        }

        if (defaultFont.Size > 0) {
            normalFont.FontSize = new OpenXmlSpreadsheet.FontSize { Val = defaultFont.Size };
        }

        uint formatIndex = 0;
        foreach (OpenXmlSpreadsheet.CellFormat format in stylesheet.CellStyleFormats?
            .Elements<OpenXmlSpreadsheet.CellFormat>() ?? []
        ) {
            if (formatIndex++ != normalFormatId && (format.FontId?.Value ?? 0) == 0) {
                format.FontId = movedFontId;
            }
        }

        foreach (OpenXmlSpreadsheet.CellFormat format in stylesheet.CellFormats?
            .Elements<OpenXmlSpreadsheet.CellFormat>() ?? []
        ) {
            if ((format.FontId?.Value ?? 0) == 0) {
                format.FontId = movedFontId;
            }
        }

        stylesheet.Save();
    }

    private static void SetDocumentProperties(XLWorkbook workbook, DocumentProperties properties) {
        if (!string.IsNullOrEmpty(properties.Title)) {
            workbook.Properties.Title = properties.Title;
        }

        if (!string.IsNullOrEmpty(properties.Author)) {
            workbook.Properties.Author = properties.Author;
        }

        if (!string.IsNullOrEmpty(properties.Company)) {
            workbook.Properties.Company = properties.Company;
        }

        if (!string.IsNullOrEmpty(properties.Subject)) {
            workbook.Properties.Subject = properties.Subject;
        }
    }

    private static void SetDefaultFont(XLWorkbook workbook, CellFont font) {
        SetFont(workbook.Style.Font, font);
    }

    private static void SetDefaultRowHeight(IXLWorksheet worksheet, SheetLayout context) {
        if (context.DefaultRowHeight.HasValue && context.DefaultRowHeight.Value > 0) {
            worksheet.RowHeight = context.DefaultRowHeight.Value;
        }
    }

    private static void SetSheetCells(
        IXLWorksheet worksheet, IReadOnlyList<Cell> cells, RejectedFormulas rejected
    ) {
        Dictionary<(IXLStyle Initial, CellStyle Requested), IXLStyle> appliedStyles = [];

        foreach (Cell cell in cells) {
            int firstRow = cell.Point.Y + 1;
            int firstColumn = cell.Point.X + 1;

            IXLCell xlCell = worksheet.Cell(firstRow, firstColumn);

            string? formula = cell.GetFormula();
            if (!string.IsNullOrWhiteSpace(formula)) {
                rejected.SetFormula(xlCell, formula);
            } else {
                SetCellValue(xlCell, cell.GetValue());
            }

            // 必須在 SetCellStyle 之前呼叫，ApplyHyperlink 會還原 ClosedXML 自動套用的連結字型
            if (cell.GetHyperlink() is CellHyperlink hyperlink) {
                ApplyHyperlink(worksheet, xlCell, hyperlink);
            }

            // 圖片以左上角儲存格為錨點，合併範圍也相同
            if (cell.GetImage() is CellImage image) {
                AddImage(worksheet, xlCell, image);
            }

            // 單一儲存格直接操作 cell，避免每格都建立並追蹤一個 IXLRange
            if (cell.Size.Width == 1 && cell.Size.Height == 1) {
                SetSingleCellStyle(xlCell, cell.GetCellStyle(), appliedStyles);

                if (cell.GetDataValidation() is DataValidation cellValidation) {
                    SetDataValidation(xlCell.CreateDataValidation(), cellValidation);
                }

                continue;
            }

            int lastRow = firstRow + cell.Size.Height - 1;
            int lastColumn = firstColumn + cell.Size.Width - 1;
            IXLRange range = worksheet.Range(firstRow, firstColumn, lastRow, lastColumn);
            range.Merge();

            CellStyle rangeStyle = cell.GetCellStyle();
            SetCellStyle(range.Style, rangeStyle);
            if (HasCustomBorder(rangeStyle)) {
                // 框線設在 range.Style 會讓範圍內每一列與每一欄都畫線，因此只設在最外側的列與欄
                SetBorderSides(
                    range.FirstRow().Style,
                    range.LastRow().Style,
                    range.FirstColumn().Style,
                    range.LastColumn().Style,
                    rangeStyle
                );
            } else {
                SetOutsideBorder(range.Style, rangeStyle);
            }

            if (cell.GetDataValidation() is DataValidation rangeValidation) {
                SetDataValidation(range.CreateDataValidation(), rangeValidation);
            }
        }
    }

    private static void ApplyHyperlink(IXLWorksheet worksheet, IXLCell xlCell, CellHyperlink hyperlink) {
        XLHyperlink xlHyperlink = hyperlink switch {
            ExternalHyperlink external => new XLHyperlink(external.Uri, external.Tooltip ?? ""),
            WorkbookHyperlink workbook => new XLHyperlink(workbook.Reference, workbook.Tooltip ?? ""),
            AnchorHyperlink anchor => throw new NotSupportedException(
                $"Anchor link '{anchor.AnchorName}' is not resolved. "
                + "Export documents that use anchor links through SpreadsheetDocument."
            ),
            _ => throw new NotSupportedException($"Hyperlink type '{hyperlink.GetType().FullName}' is not supported.")
        };

        xlCell.SetHyperlink(xlHyperlink);

        // ClosedXML 設定連結後會把儲存格字色改為佈景主題的超連結色並加上底線，
        // 連結外觀應完全由 CellStyle 決定，因此還原為工作表預設，後續 SetCellStyle 再套用指定的字色與底線。
        // 只還原這兩項，整體重設樣式會丟失 ClosedXML 依值型別自動設定的數字格式。
        xlCell.Style.Font.SetFontColor(worksheet.Style.Font.FontColor);
        xlCell.Style.Font.SetUnderline(worksheet.Style.Font.Underline);
    }

    private static void AddImage(IXLWorksheet worksheet, IXLCell xlCell, CellImage image) {
        using MemoryStream stream = CreatePictureStream(image);
        // 缺少位置或大小時，Excel 會把圖片壓縮在第一個儲存格內
        worksheet.AddPicture(stream)
            .MoveTo(xlCell, image.OffsetX, image.OffsetY)
            .WithSize(image.RenderedWidth, image.RenderedHeight)
            .WithPlacement(XLPicturePlacement.Move);
    }

    private static MemoryStream CreatePictureStream(CellImage image) {
        ReadOnlySpan<byte> content = image.Content.Span;
        if (image.Format != CellImageFormat.Jpeg || StartsWithKnownJpegSegment(content)) {
            return new MemoryStream(content.ToArray(), writable: false);
        }

        // ClosedXML 無法辨識部分合法的 JPEG，第一段不是 JFIF 或 Exif 時，在 SOI 之後補上沒有任何標籤的 Exif 段。
        // 不補 JFIF 段，因為 JFIF 宣告像素為 YCbCr，以 RGB 儲存的 JPEG 會因此顯示成錯誤的顏色
        ReadOnlySpan<byte> exifSegment = [
            0xFF, 0xE1, 0x00, 0x16, 0x45, 0x78, 0x69, 0x66, 0x00, 0x00, 0x49, 0x49,
            0x2A, 0x00, 0x08, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00
        ];
        MemoryStream stream = new(content.Length + exifSegment.Length);
        stream.Write(content[..2]);
        stream.Write(exifSegment);
        stream.Write(content[2..]);
        stream.Position = 0;
        return stream;
    }

    private static bool StartsWithKnownJpegSegment(ReadOnlySpan<byte> content) {
        // 前 6 位元組為 SOI、APPn 標記與段落長度，之後是識別字串
        if (content.Length < 11 || content[2] != 0xFF) {
            return false;
        }

        ReadOnlySpan<byte> identifier = content[6..];
        return (content[3] == 0xE0 && identifier.StartsWith("JFIF\0"u8))
            || (content[3] == 0xE1 && identifier.StartsWith("Exif\0\0"u8));
    }

    private static void SetSingleCellStyle(
        IXLCell xlCell,
        CellStyle style,
        Dictionary<(IXLStyle Initial, CellStyle Requested), IXLStyle> appliedStyles
    ) {
        // ClosedXML 每設定一項樣式都要重新查找整組樣式，因此相同的結果只計算一次。
        // ClosedXML 會依值自動設定日期格式等樣式，套用前的樣式不同時結果也不同，因此一併作為鍵
        (IXLStyle Initial, CellStyle Requested) key = (xlCell.Style, style);
        if (appliedStyles.TryGetValue(key, out IXLStyle? appliedStyle)) {
            xlCell.Style = appliedStyle;
            return;
        }

        // 每次讀取 xlCell.Style 都會取得新的物件，這裡的修改不會影響 key 內的樣式
        IXLStyle xlStyle = xlCell.Style;
        SetCellStyle(xlStyle, style);
        // SetOutsideBorder 會為每個儲存格建立並追蹤 IXLRange，單一儲存格改為逐邊設定
        SetBorderSides(xlStyle, xlStyle, xlStyle, xlStyle, style);
        appliedStyles.Add(key, xlCell.Style);
    }

    private static void SetCellStyle(IXLStyle xlStyle, CellStyle style) {
        xlStyle.Alignment.SetHorizontal(ToHorizontalAlignment(style.HorizontalAlignment));
        xlStyle.Alignment.SetVertical(ToVerticalAlignment(style.VerticalAlignment));
        xlStyle.Alignment.SetWrapText(style.WrapText);
        xlStyle.Protection.SetLocked(style.IsLocked);

        if (HasColor(style.BackgroundColor)) {
            xlStyle.Fill.SetBackgroundColor(XLColor.FromColor(style.BackgroundColor));
        }

        if (!string.IsNullOrWhiteSpace(style.DataFormat)) {
            xlStyle.NumberFormat.Format = style.DataFormat;
        }

        SetFont(xlStyle.Font, style.Font);
    }

    private static bool HasCustomBorder(CellStyle style) {
        return style.TopBorderStyle.HasValue
            || style.BottomBorderStyle.HasValue
            || style.LeftBorderStyle.HasValue
            || style.RightBorderStyle.HasValue
            || HasColor(style.BorderColor);
    }

    private static void SetOutsideBorder(IXLStyle xlStyle, CellStyle style) {
        if (style.BorderStyle != BorderLineStyle.None) {
            xlStyle.Border.SetOutsideBorder(ToBorderStyle(style.BorderStyle));
        } else if (style.HasBorder) {
            xlStyle.Border.SetOutsideBorder(XLBorderStyleValues.Thin);
        }
    }

    private static void SetBorderSides(IXLStyle top, IXLStyle bottom, IXLStyle left, IXLStyle right, CellStyle style) {
        BorderLineStyle fallback = style.BorderStyle != BorderLineStyle.None
            ? style.BorderStyle
            : style.HasBorder ? BorderLineStyle.Thin : BorderLineStyle.None;

        if (ToBorderStyle(style.TopBorderStyle ?? fallback) is var topStyle && topStyle != XLBorderStyleValues.None) {
            top.Border.TopBorder = topStyle;
            if (HasColor(style.BorderColor)) {
                top.Border.TopBorderColor = XLColor.FromColor(style.BorderColor);
            }
        }

        if (ToBorderStyle(style.BottomBorderStyle ?? fallback) is var bottomStyle
            && bottomStyle != XLBorderStyleValues.None
        ) {
            bottom.Border.BottomBorder = bottomStyle;
            if (HasColor(style.BorderColor)) {
                bottom.Border.BottomBorderColor = XLColor.FromColor(style.BorderColor);
            }
        }

        if (ToBorderStyle(style.LeftBorderStyle ?? fallback) is var leftStyle
            && leftStyle != XLBorderStyleValues.None
        ) {
            left.Border.LeftBorder = leftStyle;
            if (HasColor(style.BorderColor)) {
                left.Border.LeftBorderColor = XLColor.FromColor(style.BorderColor);
            }
        }

        if (ToBorderStyle(style.RightBorderStyle ?? fallback) is var rightStyle
            && rightStyle != XLBorderStyleValues.None
        ) {
            right.Border.RightBorder = rightStyle;
            if (HasColor(style.BorderColor)) {
                right.Border.RightBorderColor = XLColor.FromColor(style.BorderColor);
            }
        }
    }

    private static void SetFont(IXLFont xlFont, CellFont font) {
        if (!string.IsNullOrWhiteSpace(font.Name)) {
            xlFont.SetFontName(font.Name);
        }

        if (font.Size > 0) {
            xlFont.SetFontSize(font.Size);
        }

        if (HasColor(font.Color)) {
            xlFont.SetFontColor(XLColor.FromColor(font.Color));
        }

        if (font.Style.HasFlag(FontStyles.Bold)) {
            xlFont.SetBold();
        }

        if (font.Style.HasFlag(FontStyles.Italic)) {
            xlFont.SetItalic();
        }

        if (font.Style.HasFlag(FontStyles.Underline)) {
            xlFont.SetUnderline(XLFontUnderlineValues.Single);
        }

        if (font.Style.HasFlag(FontStyles.Strikeout)) {
            xlFont.SetStrikethrough();
        }
    }

    private static void SetColumnWidths(IXLWorksheet worksheet, IReadOnlyDictionary<int, double> widths) {
        foreach (KeyValuePair<int, double> pair in widths) {
            IXLColumn column = worksheet.Column(pair.Key + 1);

            if (pair.Value == Constants.HiddenColumn) {
                column.Hide();
            } else if (pair.Value == Constants.AutoFitColumnWidth) {
                column.AdjustToContents();
            } else if (pair.Value > 0) {
                column.Width = pair.Value;
            }
        }
    }

    private static void SetRowHeights(IXLWorksheet worksheet, IReadOnlyDictionary<int, double?> heights) {
        foreach (KeyValuePair<int, double?> pair in heights) {
            if (!pair.Value.HasValue) {
                continue;
            }

            IXLRow row = worksheet.Row(pair.Key + 1);

            if (pair.Value == Constants.HiddenRow) {
                row.Hide();
            } else if (pair.Value == Constants.AutoFitRowHeight) {
                row.AdjustToContents();
            } else if (pair.Value > 0) {
                row.Height = pair.Value.Value;
            }
        }
    }

    private static void SetPageSettings(IXLWorksheet worksheet, PageSettings settings) {
        ArgumentNullException.ThrowIfNull(settings);

        worksheet.PageSetup.PageOrientation = settings.PageOrientation == PageOrientation.Landscape
            ? XLPageOrientation.Landscape
            : XLPageOrientation.Portrait;
        worksheet.PageSetup.PaperSize = (XLPaperSize)settings.PaperSize.Value;

        if (settings.FitToPagesWide is int pagesWide) {
            worksheet.PageSetup.FitToPages(pagesWide, 0);
        }

        SetPageMargins(worksheet, settings);
        SetHeaderFooter(worksheet, settings);
    }

    private static void SetPageMargins(IXLWorksheet worksheet, PageSettings settings) {
        IXLMargins margins = worksheet.PageSetup.Margins;
        if (settings.TopMargin is double top) {
            margins.Top = top;
        }

        if (settings.BottomMargin is double bottom) {
            margins.Bottom = bottom;
        }

        if (settings.LeftMargin is double left) {
            margins.Left = left;
        }

        if (settings.RightMargin is double right) {
            margins.Right = right;
        }

        if (settings.IsHorizontallyCentered) {
            worksheet.PageSetup.CenterHorizontally = true;
        }
    }

    private static void SetHeaderFooter(IXLWorksheet worksheet, PageSettings settings) {
        IXLMargins margins = worksheet.PageSetup.Margins;

        // ClosedXML 預設的頁尾距離大於下邊界，頁尾會蓋住最後幾列資料，因此一併調整
        if (AddHeaderFooter(worksheet.PageSetup.Header, settings.Header, nameof(PageSettings.Header))) {
            margins.Header = Math.Min(HeaderFooterDistance, margins.Top);
        }

        if (AddHeaderFooter(worksheet.PageSetup.Footer, settings.Footer, nameof(PageSettings.Footer))) {
            margins.Footer = Math.Min(HeaderFooterDistance, margins.Bottom);
        }
    }

    private static bool AddHeaderFooter(IXLHeaderFooter target, PageHeaderFooter source, string name) {
        int length = source.FormatCode.Length;
        if (length == 0) {
            return false;
        }

        // 經 SpreadsheetDocument 匯出時已由版面診斷擋下，只有直接呼叫 renderer 時會發生
        if (length > MaxHeaderFooterLength) {
            throw new InvalidOperationException(
                $"The page {name.ToLowerInvariant()} is {length} characters long, "
                + $"which exceeds the limit of {MaxHeaderFooterLength}."
            );
        }

        AddSection(target.Left, source.Left);
        AddSection(target.Center, source.Center);
        AddSection(target.Right, source.Right);
        return true;
    }

    private static void AddSection(IXLHFItem target, HeaderFooterSection source) {
        string formatCode = source.FormatCode;
        if (formatCode.Length > 0) {
            target.AddText(formatCode);
        }
    }

    private static void SetPrintArea(IXLWorksheet worksheet, SheetLayout context) {
        // 無效範圍已由版面診斷回報，這裡略過不寫
        if (context.PrintArea is CellRange range && range.IsValid) {
            worksheet.PageSetup.PrintAreas.Add(
                range.Row + 1, range.Column + 1, range.LastRow + 1, range.LastColumn + 1
            );
        }
    }

    private static void SetRepeatHeaderRows(IXLWorksheet worksheet, SheetLayout context) {
        // 無效範圍已由版面診斷回報，這裡略過不寫
        if (context.RepeatHeaderRows is RowRange rows && rows.IsValid) {
            worksheet.PageSetup.SetRowsToRepeatAtTop(rows.Row + 1, rows.LastRow + 1);
        }
    }

    private static void SetPageBreaks(IXLWorksheet worksheet, SheetLayout context) {
        foreach (int row in context.PageBreakRows) {
            // ClosedXML 的列號為一基「第 row 列之後換頁」，等於零基第 row 列之前換頁。
            // 零基列 0 之前不能換頁，ClosedXML 不擋 0 而會寫出 id="0"，因此在這裡再檢查一次
            if (row > 0) {
                worksheet.PageSetup.AddHorizontalPageBreak(row);
            }
        }
    }

    private static void SetFreezePanes(IXLWorksheet worksheet, Point? freezePanes) {
        if (!freezePanes.HasValue) {
            return;
        }

        if (freezePanes.Value.Y > 0) {
            worksheet.SheetView.FreezeRows(freezePanes.Value.Y);
        }

        if (freezePanes.Value.X > 0) {
            worksheet.SheetView.FreezeColumns(freezePanes.Value.X);
        }
    }

    private static void SetAutoFilter(IXLWorksheet worksheet, SheetLayout context) {
        if (!context.IsAutoFilterEnabled) {
            return;
        }

        if (context.AutoFilterRange is CellRange range) {
            // 無效範圍已由版面診斷回報，這裡略過不寫，也不退回已使用範圍
            if (range.IsValid) {
                worksheet
                    .Range(range.Row + 1, range.Column + 1, range.LastRow + 1, range.LastColumn + 1)
                    .SetAutoFilter();
            }
        } else if (worksheet.RangeUsed() is IXLRange usedRange) {
            usedRange.SetAutoFilter();
        }
    }

    private static void SetProtection(IXLWorksheet worksheet, SheetLayout context) {
        if (!context.IsProtected) {
            return;
        }

        worksheet.Protect(context.Password, XLProtectionAlgorithm.Algorithm.SHA512);
    }

    private static void SetDataValidation(IXLDataValidation xlValidation, DataValidation validation) {

        switch (validation.ValidationType) {
            case DataValidationType.List:
                xlValidation.List(CreateListFormula(validation.ListItems), validation.IsDropdownShown);
                break;
            case DataValidationType.Integer:
                SetWholeNumberValidation(xlValidation, validation);
                break;
            case DataValidationType.Decimal:
                SetDecimalValidation(xlValidation, validation);
                break;
            case DataValidationType.Date:
                SetDateValidation(xlValidation, validation);
                break;
            case DataValidationType.Time:
                SetTimeValidation(xlValidation, validation);
                break;
            case DataValidationType.TextLength:
                SetTextLengthValidation(xlValidation, validation);
                break;
            case DataValidationType.Custom:
                xlValidation.Custom(NormalizeCustomFormula(validation.Formula));
                break;
            default:
                throw new NotSupportedException(
                    $"Unsupported data validation type: {validation.ValidationType}."
                );
        }

        xlValidation.IgnoreBlanks = validation.IsBlankAllowed;
        xlValidation.InCellDropdown = validation.IsDropdownShown;
        xlValidation.ShowErrorMessage = validation.IsErrorAlertShown;
        xlValidation.ShowInputMessage = validation.IsInputPromptShown;

        if (!string.IsNullOrWhiteSpace(validation.ErrorTitle)) {
            xlValidation.ErrorTitle = validation.ErrorTitle;
        }

        if (!string.IsNullOrWhiteSpace(validation.ErrorMessage)) {
            xlValidation.ErrorMessage = validation.ErrorMessage;
        }

        if (!string.IsNullOrWhiteSpace(validation.PromptTitle)) {
            xlValidation.InputTitle = validation.PromptTitle;
        }

        if (!string.IsNullOrWhiteSpace(validation.PromptMessage)) {
            xlValidation.InputMessage = validation.PromptMessage;
        }
    }

    private static string CreateListFormula(IEnumerable<string>? listItems) {
        // Excel 清單來源以逗號分隔項目且無法跳脫逗號；雙引號需重複一次才能放進字串常值
        string listString = string.Join(",", (listItems ?? []).Select(item => item?.Replace("\"", "\"\"")));
        string formula = $"\"{listString}\"";

        if (formula.Length > MaxListFormulaLength) {
            throw new ArgumentOutOfRangeException(
                nameof(listItems),
                $"The data validation list source is {formula.Length} characters including the surrounding quotes, "
                + $"which exceeds the Excel limit of {MaxListFormulaLength} characters. "
                + "Reduce the number or length of list items."
            );
        }

        return formula;
    }

    private static void SetWholeNumberValidation(IXLDataValidation xlValidation, DataValidation validation) {
        if (!string.IsNullOrWhiteSpace(validation.Formula)) {
            SetFormulaValidation(xlValidation, validation, XLAllowedValues.WholeNumber);
            return;
        }

        switch (validation.Operator ?? DataValidationOperator.Equal) {
            case DataValidationOperator.Between:
                xlValidation.WholeNumber.Between(ToInt32(validation.Value1), ToInt32(validation.Value2));
                break;
            case DataValidationOperator.NotBetween:
                xlValidation.WholeNumber.NotBetween(ToInt32(validation.Value1), ToInt32(validation.Value2));
                break;
            case DataValidationOperator.Equal:
                xlValidation.WholeNumber.EqualTo(ToInt32(validation.Value1));
                break;
            case DataValidationOperator.NotEqual:
                xlValidation.WholeNumber.NotEqualTo(ToInt32(validation.Value1));
                break;
            case DataValidationOperator.GreaterThan:
                xlValidation.WholeNumber.GreaterThan(ToInt32(validation.Value1));
                break;
            case DataValidationOperator.LessThan:
                xlValidation.WholeNumber.LessThan(ToInt32(validation.Value1));
                break;
            case DataValidationOperator.GreaterThanOrEqual:
                xlValidation.WholeNumber.EqualOrGreaterThan(ToInt32(validation.Value1));
                break;
            case DataValidationOperator.LessThanOrEqual:
                xlValidation.WholeNumber.EqualOrLessThan(ToInt32(validation.Value1));
                break;
            default:
                throw new NotSupportedException(
                    $"Unsupported data validation operator: {validation.Operator}."
                );
        }
    }

    private static void SetDecimalValidation(IXLDataValidation xlValidation, DataValidation validation) {
        if (!string.IsNullOrWhiteSpace(validation.Formula)) {
            SetFormulaValidation(xlValidation, validation, XLAllowedValues.Decimal);
            return;
        }

        switch (validation.Operator ?? DataValidationOperator.Equal) {
            case DataValidationOperator.Between:
                xlValidation.Decimal.Between(ToDouble(validation.Value1), ToDouble(validation.Value2));
                break;
            case DataValidationOperator.NotBetween:
                xlValidation.Decimal.NotBetween(ToDouble(validation.Value1), ToDouble(validation.Value2));
                break;
            case DataValidationOperator.Equal:
                xlValidation.Decimal.EqualTo(ToDouble(validation.Value1));
                break;
            case DataValidationOperator.NotEqual:
                xlValidation.Decimal.NotEqualTo(ToDouble(validation.Value1));
                break;
            case DataValidationOperator.GreaterThan:
                xlValidation.Decimal.GreaterThan(ToDouble(validation.Value1));
                break;
            case DataValidationOperator.LessThan:
                xlValidation.Decimal.LessThan(ToDouble(validation.Value1));
                break;
            case DataValidationOperator.GreaterThanOrEqual:
                xlValidation.Decimal.EqualOrGreaterThan(ToDouble(validation.Value1));
                break;
            case DataValidationOperator.LessThanOrEqual:
                xlValidation.Decimal.EqualOrLessThan(ToDouble(validation.Value1));
                break;
            default:
                throw new NotSupportedException(
                    $"Unsupported data validation operator: {validation.Operator}."
                );
        }
    }

    private static void SetDateValidation(IXLDataValidation xlValidation, DataValidation validation) {
        if (!string.IsNullOrWhiteSpace(validation.Formula)) {
            SetFormulaValidation(xlValidation, validation, XLAllowedValues.Date);
            return;
        }

        switch (validation.Operator ?? DataValidationOperator.Equal) {
            case DataValidationOperator.Between:
                xlValidation.Date.Between(ToDateTime(validation.Value1), ToDateTime(validation.Value2));
                break;
            case DataValidationOperator.NotBetween:
                xlValidation.Date.NotBetween(ToDateTime(validation.Value1), ToDateTime(validation.Value2));
                break;
            case DataValidationOperator.Equal:
                xlValidation.Date.EqualTo(ToDateTime(validation.Value1));
                break;
            case DataValidationOperator.NotEqual:
                xlValidation.Date.NotEqualTo(ToDateTime(validation.Value1));
                break;
            case DataValidationOperator.GreaterThan:
                xlValidation.Date.GreaterThan(ToDateTime(validation.Value1));
                break;
            case DataValidationOperator.LessThan:
                xlValidation.Date.LessThan(ToDateTime(validation.Value1));
                break;
            case DataValidationOperator.GreaterThanOrEqual:
                xlValidation.Date.EqualOrGreaterThan(ToDateTime(validation.Value1));
                break;
            case DataValidationOperator.LessThanOrEqual:
                xlValidation.Date.EqualOrLessThan(ToDateTime(validation.Value1));
                break;
            default:
                throw new NotSupportedException(
                    $"Unsupported data validation operator: {validation.Operator}."
                );
        }
    }

    private static void SetTimeValidation(IXLDataValidation xlValidation, DataValidation validation) {
        if (!string.IsNullOrWhiteSpace(validation.Formula)) {
            SetFormulaValidation(xlValidation, validation, XLAllowedValues.Time);
            return;
        }

        switch (validation.Operator ?? DataValidationOperator.Equal) {
            case DataValidationOperator.Between:
                xlValidation.Time.Between(ToTimeSpan(validation.Value1), ToTimeSpan(validation.Value2));
                break;
            case DataValidationOperator.NotBetween:
                xlValidation.Time.NotBetween(ToTimeSpan(validation.Value1), ToTimeSpan(validation.Value2));
                break;
            case DataValidationOperator.Equal:
                xlValidation.Time.EqualTo(ToTimeSpan(validation.Value1));
                break;
            case DataValidationOperator.NotEqual:
                xlValidation.Time.NotEqualTo(ToTimeSpan(validation.Value1));
                break;
            case DataValidationOperator.GreaterThan:
                xlValidation.Time.GreaterThan(ToTimeSpan(validation.Value1));
                break;
            case DataValidationOperator.LessThan:
                xlValidation.Time.LessThan(ToTimeSpan(validation.Value1));
                break;
            case DataValidationOperator.GreaterThanOrEqual:
                xlValidation.Time.EqualOrGreaterThan(ToTimeSpan(validation.Value1));
                break;
            case DataValidationOperator.LessThanOrEqual:
                xlValidation.Time.EqualOrLessThan(ToTimeSpan(validation.Value1));
                break;
            default:
                throw new NotSupportedException(
                    $"Unsupported data validation operator: {validation.Operator}."
                );
        }
    }

    private static void SetTextLengthValidation(IXLDataValidation xlValidation, DataValidation validation) {
        if (!string.IsNullOrWhiteSpace(validation.Formula)) {
            SetFormulaValidation(xlValidation, validation, XLAllowedValues.TextLength);
            return;
        }

        switch (validation.Operator ?? DataValidationOperator.Equal) {
            case DataValidationOperator.Between:
                xlValidation.TextLength.Between(ToInt32(validation.Value1), ToInt32(validation.Value2));
                break;
            case DataValidationOperator.NotBetween:
                xlValidation.TextLength.NotBetween(ToInt32(validation.Value1), ToInt32(validation.Value2));
                break;
            case DataValidationOperator.Equal:
                xlValidation.TextLength.EqualTo(ToInt32(validation.Value1));
                break;
            case DataValidationOperator.NotEqual:
                xlValidation.TextLength.NotEqualTo(ToInt32(validation.Value1));
                break;
            case DataValidationOperator.GreaterThan:
                xlValidation.TextLength.GreaterThan(ToInt32(validation.Value1));
                break;
            case DataValidationOperator.LessThan:
                xlValidation.TextLength.LessThan(ToInt32(validation.Value1));
                break;
            case DataValidationOperator.GreaterThanOrEqual:
                xlValidation.TextLength.EqualOrGreaterThan(ToInt32(validation.Value1));
                break;
            case DataValidationOperator.LessThanOrEqual:
                xlValidation.TextLength.EqualOrLessThan(ToInt32(validation.Value1));
                break;
            default:
                throw new NotSupportedException(
                    $"Unsupported data validation operator: {validation.Operator}."
                );
        }
    }

    private static void SetFormulaValidation(
        IXLDataValidation xlValidation, DataValidation validation, XLAllowedValues allowedValues
    ) {
        xlValidation.AllowedValues = allowedValues;
        xlValidation.Operator = ToValidationOperator(validation.Operator ?? DataValidationOperator.Equal);

        string? formula = EnsureFormulaPrefix(validation.Formula);
        switch (validation.Operator ?? DataValidationOperator.Equal) {
            case DataValidationOperator.Between:
            case DataValidationOperator.NotBetween:
                xlValidation.MinValue = formula;
                xlValidation.MaxValue = EnsureFormulaPrefix(ToInvariantString(validation.Value2));
                break;
            default:
                xlValidation.Value = formula;
                break;
        }
    }

    private static void SetCellValue(IXLCell cell, object? value) {
        cell.Value = value is null
            ? Blank.Value
            : XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
    }

    private static XLAlignmentHorizontalValues ToHorizontalAlignment(HorizontalAlignment alignment) {
        return alignment switch {
            HorizontalAlignment.Left => XLAlignmentHorizontalValues.Left,
            HorizontalAlignment.Center => XLAlignmentHorizontalValues.Center,
            HorizontalAlignment.Right => XLAlignmentHorizontalValues.Right,
            HorizontalAlignment.Justify => XLAlignmentHorizontalValues.Justify,
            _ => XLAlignmentHorizontalValues.General
        };
    }

    private static XLAlignmentVerticalValues ToVerticalAlignment(VerticalAlignment alignment) {
        return alignment switch {
            VerticalAlignment.Middle => XLAlignmentVerticalValues.Center,
            VerticalAlignment.Bottom => XLAlignmentVerticalValues.Bottom,
            _ => XLAlignmentVerticalValues.Top
        };
    }

    private static XLBorderStyleValues ToBorderStyle(BorderLineStyle borderStyle) {
        return borderStyle switch {
            BorderLineStyle.Thin => XLBorderStyleValues.Thin,
            BorderLineStyle.Medium => XLBorderStyleValues.Medium,
            BorderLineStyle.Thick => XLBorderStyleValues.Thick,
            BorderLineStyle.Dashed => XLBorderStyleValues.Dashed,
            BorderLineStyle.Dotted => XLBorderStyleValues.Dotted,
            BorderLineStyle.Double => XLBorderStyleValues.Double,
            _ => XLBorderStyleValues.None
        };
    }

    private static XLOperator ToValidationOperator(DataValidationOperator validationOperator) {
        return validationOperator switch {
            DataValidationOperator.Between => XLOperator.Between,
            DataValidationOperator.NotBetween => XLOperator.NotBetween,
            DataValidationOperator.Equal => XLOperator.EqualTo,
            DataValidationOperator.NotEqual => XLOperator.NotEqualTo,
            DataValidationOperator.GreaterThan => XLOperator.GreaterThan,
            DataValidationOperator.LessThan => XLOperator.LessThan,
            DataValidationOperator.GreaterThanOrEqual => XLOperator.EqualOrGreaterThan,
            DataValidationOperator.LessThanOrEqual => XLOperator.EqualOrLessThan,
            _ => throw new NotSupportedException(
                $"Unsupported data validation operator: {validationOperator}."
            )
        };
    }

    private static int ToInt32(object? value) {
        return Convert.ToInt32(value, CultureInfo.InvariantCulture);
    }

    private static double ToDouble(object? value) {
        return Convert.ToDouble(value, CultureInfo.InvariantCulture);
    }

    private static DateTime ToDateTime(object? value) {
        return value switch {
            DateTime dateTime => dateTime,
            string text => DateTime.Parse(text, CultureInfo.InvariantCulture),
            _ => Convert.ToDateTime(value, CultureInfo.InvariantCulture)
        };
    }

    private static TimeSpan ToTimeSpan(object? value) {
        return value switch {
            TimeSpan timeSpan => timeSpan,
            string text => TimeSpan.Parse(text, CultureInfo.InvariantCulture),
            _ => TimeSpan.FromTicks(Convert.ToInt64(value, CultureInfo.InvariantCulture))
        };
    }

    private static string NormalizeCustomFormula(string? formula) {
        if (string.IsNullOrWhiteSpace(formula)) {
            throw new ArgumentException("Custom validation formula cannot be null or whitespace.", nameof(formula));
        }

        return formula.Trim().TrimStart('=');
    }

    private static string? EnsureFormulaPrefix(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return value;
        }

        string normalized = value.Trim();
        return normalized.StartsWith('=')
            ? normalized
            : $"={normalized}";
    }

    private static string? ToInvariantString(object? value) {
        return value switch {
            null => null,
            IFormattable formattable => formattable.ToString(null, CultureInfo.InvariantCulture),
            _ => value.ToString()
        };
    }

    private static bool HasColor(Color color) {
        return !color.IsEmpty;
    }
}
