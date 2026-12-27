using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using CloudyWing.SpreadsheetExporter.Exceptions;
using CloudyWing.SpreadsheetExporter.Util;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.Json;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents a spreadsheet document that manages sheet definitions and coordinates rendering.
/// </summary>
public sealed class SpreadsheetDocument {
    private const int FileStreamBufferSize = 81920;
    private static readonly Lazy<Dictionary<string, PaperSize>> KnownPaperSizes = new(CreateKnownPaperSizes);
    private readonly ISpreadsheetRenderer renderer;
    private readonly List<SheetDefinition> sheets = [];

    /// <summary>
    /// Initializes a new instance of the <see cref="SpreadsheetDocument"/> class.
    /// </summary>
    /// <param name="renderer">The renderer used to produce the output binary.</param>
    /// <exception cref="ArgumentNullException"><paramref name="renderer"/> is <see langword="null"/>.</exception>
    public SpreadsheetDocument(ISpreadsheetRenderer renderer) {
        ArgumentNullException.ThrowIfNull(renderer);
        this.renderer = renderer;
    }

    /// <summary>
    /// Gets the MIME content-type from the associated renderer.
    /// </summary>
    public string ContentType => renderer.ContentType;

    /// <summary>
    /// Gets the file name extension from the associated renderer.
    /// </summary>
    public string FileNameExtension => renderer.FileNameExtension;

    /// <summary>
    /// Gets or sets the default sheet name prefix used when creating sheets without an explicit name.
    /// </summary>
    /// <value>The default sheet name prefix. Default is "工作表".</value>
    public string DefaultSheetName { get; set; } = "工作表";

    /// <summary>
    /// Gets or sets the workbook default font (the Normal style), applied to all cells unless overridden
    /// at the sheet or cell level.
    /// </summary>
    /// <value>The default font, or <see langword="null"/> to use the renderer default.</value>
    /// <remarks>
    /// Excel converts column widths to pixels by using the Normal style font, so the same column width
    /// is displayed wider or narrower when the font name or size changes.
    /// </remarks>
    public CellFont? DefaultFont { get; set; }

    /// <summary>
    /// Gets the document properties, such as the title and author.
    /// </summary>
    public DocumentProperties Properties { get; } = new();

    /// <summary>
    /// Gets the named styles registered for this document.
    /// </summary>
    public SpreadsheetStyleRegistry Styles { get; private set; } = new();

    /// <summary>
    /// Gets or sets a value indicating whether exports collect formula diagnostics.
    /// </summary>
    /// <value>
    /// <see langword="true"/> to collect formula diagnostics; otherwise, <see langword="false"/>.
    /// Default is <see langword="false"/>.
    /// </value>
    public bool IsFormulaDiagnosticsEnabled { get; set; }

    /// <summary>
    /// Gets the formula diagnostics of the most recent export.
    /// </summary>
    /// <value>
    /// The formula diagnostics, or an empty collection when the export found no problem.
    /// <see langword="null"/> when no diagnostics are available because the document has not been exported,
    /// <see cref="IsFormulaDiagnosticsEnabled"/> was <see langword="false"/> during the most recent export, or that
    /// export failed before rendering completed.
    /// </value>
    /// <remarks>
    /// <para>
    /// <see cref="ExportFile(string, SpreadsheetFileMode)"/>,
    /// <see cref="ExportFileAsync(string, SpreadsheetFileMode, CancellationToken)"/>, and
    /// <see cref="ExportAsync(Stream, CancellationToken)"/> write the target after rendering completes, so the
    /// diagnostics are kept when that write fails. <see cref="Export(Stream)"/> writes while rendering, so the value is
    /// <see langword="null"/> when a write fails.
    /// </para>
    /// <para>
    /// An export that is rejected before it starts leaves the value unchanged: the options passed to
    /// <see cref="Export(ExportOptions)"/> are <see langword="null"/>, the stream is <see langword="null"/> or not
    /// writable, the path passed to <see cref="ExportFileAsync(string, SpreadsheetFileMode, CancellationToken)"/>
    /// is <see langword="null"/>, or the token is already canceled.
    /// <see cref="ExportFile(string, SpreadsheetFileMode)"/> checks its path, and
    /// <see cref="ExportFileAsync(string, SpreadsheetFileMode, CancellationToken)"/> checks an empty path, only after
    /// rendering completes, so the value already belongs to that export when such a path throws.
    /// </para>
    /// </remarks>
    public IReadOnlyList<FormulaDiagnostic>? FormulaDiagnostics { get; private set; }

    /// <summary>
    /// Sets a value indicating whether exports collect formula diagnostics.
    /// </summary>
    /// <param name="enabled">
    /// <see langword="true"/> to collect formula diagnostics; otherwise, <see langword="false"/>.
    /// </param>
    /// <returns>The current <see cref="SpreadsheetDocument"/> instance.</returns>
    public SpreadsheetDocument SetFormulaDiagnosticsEnabled(bool enabled = true) {
        IsFormulaDiagnosticsEnabled = enabled;
        return this;
    }

    /// <summary>
    /// Sets the default sheet name prefix used when creating sheets without an explicit name.
    /// </summary>
    /// <param name="defaultSheetName">The default sheet name prefix.</param>
    /// <returns>The current <see cref="SpreadsheetDocument"/> instance.</returns>
    public SpreadsheetDocument SetDefaultSheetName(string defaultSheetName) {
        DefaultSheetName = defaultSheetName;
        return this;
    }

    /// <summary>
    /// Sets the workbook default font (the Normal style), applied to all cells unless overridden
    /// at the sheet or cell level.
    /// </summary>
    /// <param name="defaultFont">The default font, or <see langword="null"/> to use the renderer default.</param>
    /// <returns>The current <see cref="SpreadsheetDocument"/> instance.</returns>
    /// <remarks>
    /// Excel converts column widths to pixels by using the Normal style font, so the same column width
    /// is displayed wider or narrower when the font name or size changes.
    /// </remarks>
    public SpreadsheetDocument SetDefaultFont(CellFont? defaultFont) {
        DefaultFont = defaultFont;
        return this;
    }

    /// <summary>
    /// Configures the document properties.
    /// </summary>
    /// <param name="configure">The action that sets the properties.</param>
    /// <returns>The current <see cref="SpreadsheetDocument"/> instance.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="configure"/> is <see langword="null"/>.</exception>
    public SpreadsheetDocument ConfigureProperties(Action<DocumentProperties> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(Properties);
        return this;
    }

    /// <summary>
    /// Uses the specified named styles for this document.
    /// </summary>
    /// <param name="styles">The named styles.</param>
    /// <returns>The current <see cref="SpreadsheetDocument"/> instance.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="styles"/> is <see langword="null"/>.</exception>
    public SpreadsheetDocument UseStyles(SpreadsheetStyleRegistry styles) {
        ArgumentNullException.ThrowIfNull(styles);
        Styles = styles;
        return this;
    }

    /// <summary>
    /// Gets the last sheet definition. Creates a new sheet if none exist.
    /// </summary>
    public SheetDefinition LastSheet => sheets.Count > 0 ? sheets[^1] : CreateSheet();

    /// <summary>
    /// Creates a new sheet definition and adds it to this document.
    /// </summary>
    /// <param name="sheetName">
    /// The sheet name. If <see langword="null"/> or whitespace, a default name is generated.
    /// If another sheet already uses the name (compared case-insensitively), a numeric suffix such as <c>(1)</c> is appended.
    /// </param>
    /// <param name="defaultRowHeight">The default row height for the sheet.</param>
    /// <returns>The created sheet definition.</returns>
    public SheetDefinition CreateSheet(string? sheetName = null, double? defaultRowHeight = null) {
        sheetName = GetUniqueSheetName(sheetName);
        SheetDefinition sheet = new(sheetName) {
            DefaultRowHeight = defaultRowHeight
        };
        sheets.Add(sheet);
        return sheet;
    }

    /// <summary>
    /// Gets the sheet definition at the specified zero-based index.
    /// </summary>
    /// <param name="index">The zero-based index.</param>
    /// <returns>The sheet definition.</returns>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <paramref name="index"/> is less than 0 or greater than or equal to the number of sheets.
    /// </exception>
    public SheetDefinition GetSheet(int index) {
        if (index < 0 || index >= sheets.Count) {
            throw new ArgumentOutOfRangeException(
                nameof(index), index,
                $"Index must be between 0 and {sheets.Count - 1}."
            );
        }
        return sheets[index];
    }

    /// <summary>
    /// Tries to get the sheet definition at the specified index.
    /// </summary>
    /// <param name="index">The zero-based index.</param>
    /// <param name="sheet">The sheet definition if found; otherwise, <see langword="null"/>.</param>
    /// <returns><see langword="true"/> if the index is valid; otherwise, <see langword="false"/>.</returns>
    public bool TryGetSheet(int index, [NotNullWhen(true)] out SheetDefinition? sheet) {
        if (index >= 0 && index < sheets.Count) {
            sheet = sheets[index];
            return true;
        }
        sheet = null;
        return false;
    }

    /// <summary>
    /// Gets layout diagnostics for the current document without rendering it.
    /// </summary>
    /// <returns>The layout diagnostics.</returns>
    /// <remarks>
    /// Diagnostics include invalid or overlapping cell ranges, value and formula conflicts, invalid dimensions,
    /// sheet names that violate the Excel naming rules, case-insensitive duplicate sheet names, anchor hyperlinks
    /// without a target, duplicate anchor names, and page headers or footers that are too long.
    /// Hyperlink generators are invoked twice for each cell.
    /// </remarks>
    public IReadOnlyList<LayoutDiagnostic> GetLayoutDiagnostics() {
        List<IReadOnlyList<TemplateLayout>> templateLayouts = GetTemplateLayouts();
        List<LayoutDiagnostic> diagnostics = [
            .. SheetLayoutValidator.GetDiagnostics(sheets, templateLayouts),
            .. ResolveLayouts(BuildLayouts(templateLayouts))
        ];

        return diagnostics.AsReadOnly();
    }

    /// <summary>
    /// Gets renderer capability diagnostics for the current document without rendering it.
    /// </summary>
    /// <returns>
    /// The renderer capability diagnostics, or an empty collection when the renderer does not expose capabilities.
    /// </returns>
    public IReadOnlyList<LayoutDiagnostic> GetRendererCapabilityDiagnostics() {
        return renderer is ISpreadsheetRendererWithCapabilities capableRenderer
            ? RendererCapabilityValidator.GetDiagnostics(
                BuildLayouts(GetTemplateLayouts()),
                DefaultFont,
                IsFormulaDiagnosticsEnabled,
                capableRenderer.Capabilities
            )
            : [];
    }

    /// <summary>
    /// Validates the current document layout and throws when diagnostics are found.
    /// </summary>
    /// <exception cref="SpreadsheetLayoutException">Layout diagnostics are found.</exception>
    public void ValidateLayout() {
        IReadOnlyList<LayoutDiagnostic> diagnostics = GetLayoutDiagnostics();
        if (diagnostics.Count > 0) {
            throw new SpreadsheetLayoutException(diagnostics);
        }
    }

    /// <summary>
    /// Exports this document as a byte array using the associated renderer.
    /// </summary>
    /// <returns>The rendered spreadsheet bytes.</returns>
    /// <exception cref="SheetDefinitionNotFoundException">No sheets have been created.</exception>
    /// <exception cref="SpreadsheetLayoutException">
    /// A sheet has more than 1024 manual page breaks, an anchor hyperlink has no valid target, an anchor name is
    /// declared more than once, or a page header or footer is longer than 255 characters.
    /// </exception>
    /// <exception cref="NotSupportedException">
    /// <see cref="IsFormulaDiagnosticsEnabled"/> is <see langword="true"/> and the renderer does not implement
    /// <see cref="ISpreadsheetFormulaDiagnosticsRenderer"/>.
    /// </exception>
    public byte[] Export() {
        FormulaDiagnostics = null;

        return RenderToArray(CreateLayouts());
    }

    /// <summary>
    /// Exports this document as a byte array, optionally validating it before rendering.
    /// </summary>
    /// <param name="options">The export options.</param>
    /// <returns>The rendered spreadsheet bytes.</returns>
    /// <remarks>
    /// When validation is enabled, each template layout is computed once and shared by validation and rendering.
    /// Layout and renderer capability diagnostics are combined into a single <see cref="SpreadsheetLayoutException"/>.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="options"/> is <see langword="null"/>.</exception>
    /// <exception cref="SheetDefinitionNotFoundException">No sheets have been created.</exception>
    /// <exception cref="SpreadsheetLayoutException">
    /// Validation is enabled and diagnostics are found, a sheet has more than 1024 manual page breaks,
    /// an anchor hyperlink has no valid target, an anchor name is declared more than once, or a page header or footer
    /// is longer than 255 characters.
    /// </exception>
    /// <exception cref="NotSupportedException">
    /// <see cref="IsFormulaDiagnosticsEnabled"/> is <see langword="true"/> and the renderer does not implement
    /// <see cref="ISpreadsheetFormulaDiagnosticsRenderer"/>.
    /// </exception>
    public byte[] Export(ExportOptions options) {
        ArgumentNullException.ThrowIfNull(options);

        if (!options.ValidateLayout && !options.ValidateCapabilities) {
            return Export();
        }

        FormulaDiagnostics = null;

        if (sheets.Count == 0) {
            throw new SheetDefinitionNotFoundException();
        }

        List<IReadOnlyList<TemplateLayout>> templateLayouts = GetTemplateLayouts();
        List<SheetLayout> layouts = BuildLayouts(templateLayouts);
        List<LayoutDiagnostic> diagnostics = [];

        if (options.ValidateLayout) {
            // 版面診斷已包含手動分頁數量的檢查
            diagnostics.AddRange(SheetLayoutValidator.GetDiagnostics(sheets, templateLayouts));
        } else {
            diagnostics.AddRange(GetPageBreakDiagnostics(layouts));
        }

        diagnostics.AddRange(ResolveLayouts(layouts));

        if (options.ValidateCapabilities && renderer is ISpreadsheetRendererWithCapabilities capableRenderer) {
            diagnostics.AddRange(
                RendererCapabilityValidator.GetDiagnostics(
                    layouts, DefaultFont, IsFormulaDiagnosticsEnabled, capableRenderer.Capabilities
                )
            );
        }

        if (diagnostics.Count > 0) {
            throw new SpreadsheetLayoutException(diagnostics);
        }

        return RenderToArray(layouts);
    }

    /// <summary>
    /// Exports this document to a file at the specified path.
    /// </summary>
    /// <param name="path">The output file path.</param>
    /// <param name="fileMode">The file creation mode.</param>
    /// <exception cref="SpreadsheetLayoutException">
    /// A sheet has more than 1024 manual page breaks, an anchor hyperlink has no valid target, an anchor name is
    /// declared more than once, or a page header or footer is longer than 255 characters.
    /// </exception>
    /// <exception cref="NotSupportedException">
    /// <see cref="IsFormulaDiagnosticsEnabled"/> is <see langword="true"/> and the renderer does not implement
    /// <see cref="ISpreadsheetFormulaDiagnosticsRenderer"/>.
    /// </exception>
    public void ExportFile(string path, SpreadsheetFileMode fileMode = SpreadsheetFileMode.Create) {
        byte[] bytes = Export();

        using FileStream stream = new(path, ToFileMode(fileMode), FileAccess.Write);
        stream.Write(bytes, 0, bytes.Length);
    }

    /// <summary>
    /// Exports this document to the specified stream using the associated renderer.
    /// </summary>
    /// <param name="stream">The writable stream that receives the rendered spreadsheet. The stream is not closed.</param>
    /// <remarks>
    /// Renderers that implement <see cref="ISpreadsheetStreamRenderer"/> write directly to <paramref name="stream"/>;
    /// if rendering fails, the stream may already contain partial output. Other renderers produce a byte array that is
    /// then written to <paramref name="stream"/>.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="stream"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException"><paramref name="stream"/> is not writable.</exception>
    /// <exception cref="SheetDefinitionNotFoundException">No sheets have been created.</exception>
    /// <exception cref="SpreadsheetLayoutException">
    /// A sheet has more than 1024 manual page breaks, an anchor hyperlink has no valid target, an anchor name is
    /// declared more than once, or a page header or footer is longer than 255 characters.
    /// </exception>
    /// <exception cref="NotSupportedException">
    /// <see cref="IsFormulaDiagnosticsEnabled"/> is <see langword="true"/> and the renderer does not implement
    /// <see cref="ISpreadsheetFormulaDiagnosticsRenderer"/>.
    /// </exception>
    public void Export(Stream stream) {
        ValidateWritableStream(stream);
        FormulaDiagnostics = null;
        List<SheetLayout> layouts = CreateLayouts();

        if (IsFormulaDiagnosticsEnabled) {
            RenderWithFormulaDiagnostics(layouts, stream);
            return;
        }

        if (renderer is ISpreadsheetStreamRenderer streamRenderer) {
            streamRenderer.Render(layouts, stream);
            return;
        }

        byte[] bytes = renderer.Render(layouts);
        stream.Write(bytes, 0, bytes.Length);
    }

    /// <summary>
    /// Exports this document and asynchronously writes the result to the specified stream.
    /// </summary>
    /// <param name="stream">The writable stream that receives the rendered spreadsheet. The stream is not closed.</param>
    /// <param name="cancellationToken">The token to monitor for cancellation requests.</param>
    /// <returns>A task that represents the asynchronous export operation.</returns>
    /// <remarks>
    /// Rendering runs synchronously on the calling thread into an in-memory buffer, so <paramref name="stream"/> receives
    /// no partial output when rendering fails. Only writing the buffer to <paramref name="stream"/> is asynchronous.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="stream"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException"><paramref name="stream"/> is not writable.</exception>
    /// <exception cref="SheetDefinitionNotFoundException">No sheets have been created.</exception>
    /// <exception cref="SpreadsheetLayoutException">
    /// A sheet has more than 1024 manual page breaks, an anchor hyperlink has no valid target, an anchor name is
    /// declared more than once, or a page header or footer is longer than 255 characters.
    /// </exception>
    /// <exception cref="OperationCanceledException"><paramref name="cancellationToken"/> is canceled.</exception>
    /// <exception cref="NotSupportedException">
    /// <see cref="IsFormulaDiagnosticsEnabled"/> is <see langword="true"/> and the renderer does not implement
    /// <see cref="ISpreadsheetFormulaDiagnosticsRenderer"/>.
    /// </exception>
    public async Task ExportAsync(Stream stream, CancellationToken cancellationToken = default) {
        ValidateWritableStream(stream);
        cancellationToken.ThrowIfCancellationRequested();
        FormulaDiagnostics = null;

        using MemoryStream buffer = RenderToBuffer();
        await buffer.CopyToAsync(stream, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Exports this document and asynchronously writes the result to a file at the specified path.
    /// </summary>
    /// <param name="path">The output file path.</param>
    /// <param name="fileMode">The file creation mode.</param>
    /// <param name="cancellationToken">The token to monitor for cancellation requests.</param>
    /// <returns>A task that represents the asynchronous export operation.</returns>
    /// <remarks>
    /// The document is rendered before the file is opened, so the file is not created or overwritten when rendering fails.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is <see langword="null"/>.</exception>
    /// <exception cref="SheetDefinitionNotFoundException">No sheets have been created.</exception>
    /// <exception cref="SpreadsheetLayoutException">
    /// A sheet has more than 1024 manual page breaks, an anchor hyperlink has no valid target, an anchor name is
    /// declared more than once, or a page header or footer is longer than 255 characters.
    /// </exception>
    /// <exception cref="IOException">
    /// <paramref name="fileMode"/> is <see cref="SpreadsheetFileMode.CreateNew"/> and the file already exists.
    /// </exception>
    /// <exception cref="OperationCanceledException"><paramref name="cancellationToken"/> is canceled.</exception>
    /// <exception cref="NotSupportedException">
    /// <see cref="IsFormulaDiagnosticsEnabled"/> is <see langword="true"/> and the renderer does not implement
    /// <see cref="ISpreadsheetFormulaDiagnosticsRenderer"/>.
    /// </exception>
    public async Task ExportFileAsync(
        string path,
        SpreadsheetFileMode fileMode = SpreadsheetFileMode.Create,
        CancellationToken cancellationToken = default
    ) {
        ArgumentNullException.ThrowIfNull(path);
        cancellationToken.ThrowIfCancellationRequested();
        FormulaDiagnostics = null;

        using MemoryStream buffer = RenderToBuffer();
        FileStream fileStream = new(
            path, ToFileMode(fileMode), FileAccess.Write, FileShare.Read, FileStreamBufferSize, useAsync: true
        );
        await using (fileStream.ConfigureAwait(false)) {
            await buffer.CopyToAsync(fileStream, cancellationToken).ConfigureAwait(false);
        }
    }

    private static void ValidateWritableStream(Stream stream) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) {
            throw new ArgumentException("Stream must be writable.", nameof(stream));
        }
    }

    private List<SheetLayout> CreateLayouts() {
        if (sheets.Count == 0) {
            throw new SheetDefinitionNotFoundException();
        }

        // 先建立全部版面再檢查。手動分頁超過上限、錨點無法解析或重複、頁首頁尾過長時，
        // 不會呼叫 renderer，也不會寫入任何輸出
        List<SheetLayout> layouts = BuildLayouts(GetTemplateLayouts());
        List<LayoutDiagnostic> diagnostics = [.. GetPageBreakDiagnostics(layouts), .. ResolveLayouts(layouts)];
        if (diagnostics.Count > 0) {
            throw new SpreadsheetLayoutException(diagnostics);
        }

        return layouts;
    }

    private List<IReadOnlyList<TemplateLayout>> GetTemplateLayouts() {
        return sheets.Select(SheetLayout.GetTemplateLayouts).ToList();
    }

    private List<SheetLayout> BuildLayouts(IReadOnlyList<IReadOnlyList<TemplateLayout>> templateLayouts) {
        return sheets
            .Select((sheet, index) => new SheetLayout(sheet, DefaultFont, templateLayouts[index]) {
                DocumentProperties = Properties
            })
            .ToList();
    }

    private static List<LayoutDiagnostic> ResolveLayouts(IReadOnlyList<SheetLayout> layouts) {
        List<LayoutDiagnostic> diagnostics = [];
        AnchorResolver.Resolve(layouts, diagnostics);
        AppendHeaderFooterDiagnostics(layouts, diagnostics);
        return diagnostics;
    }

    private static void AppendHeaderFooterDiagnostics(
        IReadOnlyList<SheetLayout> layouts, List<LayoutDiagnostic> diagnostics
    ) {
        for (int sheetIndex = 0; sheetIndex < layouts.Count; sheetIndex++) {
            SheetLayout layout = layouts[sheetIndex];
            AppendHeaderFooterDiagnostic(
                diagnostics, layout, sheetIndex, nameof(PageSettings.Header), layout.PageSettings.Header
            );
            AppendHeaderFooterDiagnostic(
                diagnostics, layout, sheetIndex, nameof(PageSettings.Footer), layout.PageSettings.Footer
            );
        }
    }

    private static void AppendHeaderFooterDiagnostic(
        List<LayoutDiagnostic> diagnostics,
        SheetLayout layout,
        int sheetIndex,
        string propertyName,
        PageHeaderFooter headerFooter
    ) {
        int length = headerFooter.FormatCode.Length;
        if (length <= ExcelWorksheetLimits.MaxHeaderFooterLength) {
            return;
        }

        diagnostics.Add(new LayoutDiagnostic(
            LayoutDiagnosticCodes.HeaderFooterTooLong,
            $"The page {propertyName.ToLowerInvariant()} of sheet '{layout.SheetName}' is {length} characters long, "
            + $"which exceeds the limit of {ExcelWorksheetLimits.MaxHeaderFooterLength}.",
            null,
            new CellSource(
                sheetIndex,
                layout.SheetName,
                -1,
                nameof(SheetDefinition),
                $"Sheets[{sheetIndex}].PageSettings.{propertyName}"
            )
        ));
    }

    private List<LayoutDiagnostic> GetPageBreakDiagnostics(IReadOnlyList<SheetLayout> layouts) {
        List<LayoutDiagnostic> diagnostics = [];
        for (int sheetIndex = 0; sheetIndex < layouts.Count; sheetIndex++) {
            LayoutDiagnostic? diagnostic = SheetLayoutValidator.CreateTooManyPageBreaksDiagnostic(
                sheets[sheetIndex], sheetIndex, layouts[sheetIndex].PageBreakRows.Count
            );
            if (diagnostic is not null) {
                diagnostics.Add(diagnostic);
            }
        }

        return diagnostics;
    }

    private byte[] RenderToArray(IReadOnlyList<SheetLayout> layouts) {
        if (!IsFormulaDiagnosticsEnabled) {
            return renderer.Render(layouts);
        }

        using MemoryStream buffer = new();
        RenderWithFormulaDiagnostics(layouts, buffer);
        return buffer.ToArray();
    }

    private MemoryStream RenderToBuffer() {
        List<SheetLayout> layouts = CreateLayouts();

        if (IsFormulaDiagnosticsEnabled) {
            return CreateBuffer(x => RenderWithFormulaDiagnostics(layouts, x));
        }

        return renderer is ISpreadsheetStreamRenderer streamRenderer
            ? CreateBuffer(x => streamRenderer.Render(layouts, x))
            : new MemoryStream(renderer.Render(layouts), writable: false);
    }

    private static MemoryStream CreateBuffer(Action<Stream> render) {
        MemoryStream buffer = new();
        try {
            render(buffer);
        } catch {
            buffer.Dispose();
            throw;
        }

        buffer.Position = 0;
        return buffer;
    }

    private void RenderWithFormulaDiagnostics(IReadOnlyList<SheetLayout> layouts, Stream stream) {
        if (renderer is not ISpreadsheetFormulaDiagnosticsRenderer diagnosticsRenderer) {
            throw new NotSupportedException(
                $"Formula diagnostics are enabled, but renderer '{renderer.GetType().FullName}' "
                + $"does not implement {nameof(ISpreadsheetFormulaDiagnosticsRenderer)}."
            );
        }

        FormulaDiagnostics = diagnosticsRenderer.RenderWithFormulaDiagnostics(layouts, stream);
    }

    private static FileMode ToFileMode(SpreadsheetFileMode fileMode) {
        return fileMode == SpreadsheetFileMode.Create
            ? FileMode.Create
            : FileMode.CreateNew;
    }

    /// <summary>
    /// Creates a <see cref="SpreadsheetDocument"/> from a JSON string using the renderer
    /// registered via <see cref="SpreadsheetManager.SetRenderer"/>.
    /// </summary>
    /// <param name="json">The JSON string describing sheets and templates.</param>
    /// <returns>A configured <see cref="SpreadsheetDocument"/>.</returns>
    public static SpreadsheetDocument FromJson(string json) {
        return FromJsonCore(json, null);
    }

    /// <summary>
    /// Creates a <see cref="SpreadsheetDocument"/> from a JSON string using the specified document-level named styles.
    /// </summary>
    /// <param name="json">The JSON string describing sheets and templates.</param>
    /// <param name="styles">The document-level named styles.</param>
    /// <returns>A configured <see cref="SpreadsheetDocument"/>.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="styles"/> is <see langword="null"/>.</exception>
    public static SpreadsheetDocument FromJson(string json, SpreadsheetStyleRegistry styles) {
        ArgumentNullException.ThrowIfNull(styles);
        return FromJsonCore(json, styles);
    }

    private static SpreadsheetDocument FromJsonCore(string json, SpreadsheetStyleRegistry? styles) {
        ArgumentNullException.ThrowIfNull(json);

        SpreadsheetDocument document = SpreadsheetManager.CreateDocument();
        if (styles is not null) {
            document.UseStyles(styles);
        }

        using JsonDocument jsonDocument = JsonDocument.Parse(json);
        JsonElement root = jsonDocument.RootElement;
        JsonParseContext rootContext = JsonParseContext.Root;
        if (root.ValueKind != JsonValueKind.Array) {
            throw JsonParseExceptionFactory.InvalidType(rootContext, "an array of sheet definitions");
        }

        int sheetIndex = 0;
        foreach (JsonElement sheetElement in root.EnumerateArray()) {
            JsonParseContext sheetContext = rootContext.Index(sheetIndex++);

            if (sheetElement.ValueKind != JsonValueKind.Object) {
                throw JsonParseExceptionFactory.InvalidType(sheetContext, "a JSON object");
            }

            string? sheetName = sheetElement.TryGetPropertyIgnoreCase(
                "SheetName", sheetContext, out JsonElement sheetNameElement
            )
                && sheetNameElement.ValueKind != JsonValueKind.Null
                ? sheetNameElement.GetStringValue(sheetContext.Property("SheetName"))
                : null;
            double? defaultRowHeight = sheetElement.TryGetPropertyIgnoreCase(
                "DefaultRowHeight", sheetContext, out JsonElement defaultRowHeightElement
            )
                && defaultRowHeightElement.ValueKind != JsonValueKind.Null
                ? defaultRowHeightElement.GetDoubleValue(sheetContext.Property("DefaultRowHeight"))
                : null;

            SheetDefinition sheet = document.CreateSheet(sheetName, defaultRowHeight);
            PopulateSheet(document, sheet, sheetElement, sheetContext);
        }

        return document;
    }

    private string GetUniqueSheetName(string? sheetName) {
        if (string.IsNullOrWhiteSpace(sheetName)) {
            return GenerateDefaultSheetName();
        }
        if (IsSheetNameExists(sheetName)) {
            return GenerateUniqueSheetName(sheetName);
        }
        return sheetName;
    }

    private string GenerateDefaultSheetName() {
        string baseName = DefaultSheetName;
        int i = 1;
        string name;
        do {
            name = $"{baseName}{i++}";
        } while (IsSheetNameExists(name));
        return name;
    }

    private string GenerateUniqueSheetName(string sheetName) {
        int i = 1;
        string name;
        do {
            name = $"{sheetName}({i++})";
        } while (IsSheetNameExists(name));
        return name;
    }

    private bool IsSheetNameExists(string sheetName) {
        // Excel 的工作表名稱不分大小寫
        return sheets.Any(x => string.Equals(x.SheetName, sheetName, StringComparison.OrdinalIgnoreCase));
    }

    private static void PopulateSheet(
        SpreadsheetDocument document,
        SheetDefinition sheet,
        JsonElement sheetElement,
        JsonParseContext sheetContext
    ) {
        if (sheetElement.TryGetPropertyIgnoreCase(
            nameof(SheetDefinition.Password), sheetContext, out JsonElement passwordElement
        )
            && passwordElement.ValueKind != JsonValueKind.Null) {
            sheet.Password = passwordElement.GetStringValue(sheetContext.Property(nameof(SheetDefinition.Password)));
        }

        if (sheetElement.TryGetPropertyIgnoreCase(
            nameof(SheetDefinition.FreezePanes), sheetContext, out JsonElement freezePanesElement
        )
            && freezePanesElement.ValueKind != JsonValueKind.Null) {
            JsonParseContext freezePanesContext = sheetContext.Property(nameof(SheetDefinition.FreezePanes));
            if (freezePanesElement.ValueKind != JsonValueKind.Object) {
                throw JsonParseExceptionFactory.InvalidType(freezePanesContext, "a JSON object");
            }

            if (!freezePanesElement.TryGetPropertyIgnoreCase("Row", freezePanesContext, out JsonElement rowElement)) {
                throw JsonParseExceptionFactory.MissingRequiredProperty(freezePanesContext.Property("Row"));
            }
            if (!freezePanesElement.TryGetPropertyIgnoreCase(
                "Column", freezePanesContext, out JsonElement columnElement
            )) {
                throw JsonParseExceptionFactory.MissingRequiredProperty(freezePanesContext.Property("Column"));
            }
            sheet.FreezePanes = new Point(
                columnElement.GetInt32Value(freezePanesContext.Property("Column")),
                rowElement.GetInt32Value(freezePanesContext.Property("Row"))
            );
        }

        if (sheetElement.TryGetPropertyIgnoreCase(
            nameof(SheetDefinition.IsAutoFilterEnabled), sheetContext, out JsonElement isAutoFilterEnabledElement
        )) {
            sheet.IsAutoFilterEnabled = isAutoFilterEnabledElement.GetBooleanValue(
                sheetContext.Property(nameof(SheetDefinition.IsAutoFilterEnabled))
            );
        }

        bool hasRepeatHeaderRowsEnabled = sheetElement.TryGetPropertyIgnoreCase(
            nameof(SheetDefinition.IsRepeatHeaderRowsEnabled), sheetContext,
            out JsonElement isRepeatHeaderRowsEnabledElement
        );
        if (hasRepeatHeaderRowsEnabled) {
            sheet.IsRepeatHeaderRowsEnabled = isRepeatHeaderRowsEnabledElement.GetBooleanValue(
                sheetContext.Property(nameof(SheetDefinition.IsRepeatHeaderRowsEnabled))
            );
        }

        if (sheetElement.TryGetPropertyIgnoreCase(
            nameof(SheetDefinition.RepeatHeaderRows), sheetContext, out JsonElement repeatHeaderRowsElement
        )
            && repeatHeaderRowsElement.ValueKind != JsonValueKind.Null) {
            sheet.RepeatHeaderRows = ParseRowRange(
                repeatHeaderRowsElement,
                sheetContext.Property(nameof(SheetDefinition.RepeatHeaderRows))
            );

            // 只指定範圍而未寫 IsRepeatHeaderRowsEnabled 時視為啟用，與 SetRepeatHeaderRows 一致
            if (!hasRepeatHeaderRowsEnabled) {
                sheet.IsRepeatHeaderRowsEnabled = true;
            }
        }

        if (sheetElement.TryGetPropertyIgnoreCase(
            nameof(SheetDefinition.PrintArea), sheetContext, out JsonElement printAreaElement
        )
            && printAreaElement.ValueKind != JsonValueKind.Null
        ) {
            sheet.PrintArea = ParseCellRange(
                printAreaElement,
                sheetContext.Property(nameof(SheetDefinition.PrintArea))
            );
        }

        if (sheetElement.TryGetPropertyIgnoreCase("ColumnWidths", sheetContext, out JsonElement columnWidthsElement)) {
            PopulateColumnWidths(sheet, columnWidthsElement, sheetContext.Property("ColumnWidths"));
        }

        if (sheetElement.TryGetPropertyIgnoreCase(
            nameof(SheetDefinition.PageSettings), sheetContext, out JsonElement pageSettingsElement
        )
            && pageSettingsElement.ValueKind != JsonValueKind.Null) {
            PopulatePageSettings(
                sheet.PageSettings,
                pageSettingsElement,
                sheetContext.Property(nameof(SheetDefinition.PageSettings))
            );
        }

        if (sheetElement.TryGetPropertyIgnoreCase(
            nameof(SheetDefinition.Metadata), sheetContext, out JsonElement metadataElement
        )
            && metadataElement.ValueKind != JsonValueKind.Null) {
            foreach (KeyValuePair<string, object?> pair in metadataElement.ToDictionary(
                sheetContext.Property(nameof(SheetDefinition.Metadata))
            )) {
                sheet.Metadata[pair.Key] = pair.Value;
            }
        }

        if (sheetElement.TryGetPropertyIgnoreCase("Styles", sheetContext, out JsonElement stylesElement)) {
            PopulateStyles(sheet.Styles, stylesElement, sheetContext.Property("Styles"));
        }

        if (!sheetElement.TryGetPropertyIgnoreCase(
            nameof(SheetDefinition.Templates), sheetContext, out JsonElement templatesElement
        )) {
            return;
        }

        if (templatesElement.ValueKind != JsonValueKind.Array) {
            throw JsonParseExceptionFactory.InvalidType(
                sheetContext.Property(nameof(SheetDefinition.Templates)), "an array"
            );
        }

        JsonStyleResolver styleResolver = new(document.Styles, sheet.Styles);
        int templateIndex = 0;
        foreach (JsonElement templateElement in templatesElement.EnumerateArray()) {
            JsonParseContext templateContext = sheetContext
                .Property(nameof(SheetDefinition.Templates))
                .Index(templateIndex++)
                .WithStyleResolver(styleResolver);
            ISheetTemplate template = CreateTemplate(templateElement, templateContext);

            // 在此處理而不經過模板 parser，內建與自訂 parser 產生的模板都適用
            bool startsOnNewPage = templateElement.TryGetPropertyIgnoreCase(
                JsonPropertyNames.StartsOnNewPage, templateContext, out JsonElement startsOnNewPageElement
            )
                && startsOnNewPageElement.ValueKind != JsonValueKind.Null
                && startsOnNewPageElement.GetBooleanValue(templateContext.Property(JsonPropertyNames.StartsOnNewPage));
            sheet.AddTemplate(template, startsOnNewPage);
        }
    }

    private static void PopulateStyles(
        SpreadsheetStyleRegistry styles, JsonElement stylesElement, JsonParseContext stylesContext
    ) {
        if (stylesElement.ValueKind != JsonValueKind.Object) {
            throw JsonParseExceptionFactory.InvalidType(stylesContext, "a JSON object");
        }

        foreach (JsonProperty styleProperty in stylesElement.EnumerateObject()) {
            string styleName = styleProperty.GetName(stylesContext);
            if (string.IsNullOrWhiteSpace(styleName)) {
                throw JsonParseExceptionFactory.InvalidValue(stylesContext, "contains a blank style name.");
            }

            styles.Set(
                styleName,
                JsonStyleParser.Parse(styleProperty.Value, stylesContext.Property(styleName))
            );
        }
    }

    private static void PopulateColumnWidths(
        SheetDefinition sheet, JsonElement columnWidthsElement, JsonParseContext columnWidthsContext
    ) {
        if (columnWidthsElement.ValueKind == JsonValueKind.Object) {
            foreach (JsonProperty property in columnWidthsElement.EnumerateObject()) {
                string name = property.GetNonBlankName(columnWidthsContext);
                if (!int.TryParse(name, NumberStyles.Integer, CultureInfo.InvariantCulture, out int index)) {
                    throw JsonParseExceptionFactory.InvalidValue(
                        columnWidthsContext.Property(name),
                        $"Column width key '{name}' must be a zero-based integer index."
                    );
                }

                sheet.SetColumnWidth(index, property.Value.GetDoubleValue(columnWidthsContext.Property(name)));
            }

            return;
        }

        if (columnWidthsElement.ValueKind == JsonValueKind.Array) {
            int columnWidthIndex = 0;
            foreach (JsonElement columnWidthElement in columnWidthsElement.EnumerateArray()) {
                JsonParseContext itemContext = columnWidthsContext.Index(columnWidthIndex++);
                if (columnWidthElement.ValueKind != JsonValueKind.Object) {
                    throw JsonParseExceptionFactory.InvalidType(itemContext, "a JSON object");
                }

                if (!columnWidthElement.TryGetPropertyIgnoreCase("Index", itemContext, out JsonElement indexElement)) {
                    throw JsonParseExceptionFactory.MissingRequiredProperty(itemContext.Property("Index"));
                }

                if (!columnWidthElement.TryGetPropertyIgnoreCase("Width", itemContext, out JsonElement widthElement)) {
                    throw JsonParseExceptionFactory.MissingRequiredProperty(itemContext.Property("Width"));
                }

                sheet.SetColumnWidth(
                    indexElement.GetInt32Value(itemContext.Property("Index")),
                    widthElement.GetDoubleValue(itemContext.Property("Width"))
                );
            }

            return;
        }

        throw JsonParseExceptionFactory.InvalidType(columnWidthsContext, "a JSON object or array");
    }

    private static void PopulatePageSettings(
        PageSettings pageSettings, JsonElement pageSettingsElement, JsonParseContext pageSettingsContext
    ) {
        if (pageSettingsElement.ValueKind != JsonValueKind.Object) {
            throw JsonParseExceptionFactory.InvalidType(pageSettingsContext, "a JSON object");
        }

        if (pageSettingsElement.TryGetPropertyIgnoreCase(
            nameof(PageSettings.PageOrientation), pageSettingsContext, out JsonElement orientationElement
        )) {
            pageSettings.PageOrientation = ParseEnum<PageOrientation>(
                orientationElement,
                pageSettingsContext.Property(nameof(PageSettings.PageOrientation))
            );
        }

        if (pageSettingsElement.TryGetPropertyIgnoreCase(
            nameof(PageSettings.PaperSize), pageSettingsContext, out JsonElement paperSizeElement
        )) {
            pageSettings.PaperSize = ParsePaperSize(
                paperSizeElement,
                pageSettingsContext.Property(nameof(PageSettings.PaperSize))
            );
        }

        if (pageSettingsElement.TryGetPropertyIgnoreCase(
            nameof(PageSettings.FitToPagesWide), pageSettingsContext, out JsonElement fitToPagesWideElement
        )) {
            pageSettings.FitToPagesWide = ParseFitToPagesWide(
                fitToPagesWideElement,
                pageSettingsContext.Property(nameof(PageSettings.FitToPagesWide))
            );
        }

        PopulatePageMargins(pageSettings, pageSettingsElement, pageSettingsContext);

        if (pageSettingsElement.TryGetPropertyIgnoreCase(
            nameof(PageSettings.Header), pageSettingsContext, out JsonElement headerElement
        )) {
            PopulateHeaderFooter(
                pageSettings.Header, headerElement, pageSettingsContext.Property(nameof(PageSettings.Header))
            );
        }

        if (pageSettingsElement.TryGetPropertyIgnoreCase(
            nameof(PageSettings.Footer), pageSettingsContext, out JsonElement footerElement
        )) {
            PopulateHeaderFooter(
                pageSettings.Footer, footerElement, pageSettingsContext.Property(nameof(PageSettings.Footer))
            );
        }
    }

    private static void PopulatePageMargins(
        PageSettings pageSettings, JsonElement pageSettingsElement, JsonParseContext pageSettingsContext
    ) {
        if (pageSettingsElement.TryGetPropertyIgnoreCase(
            nameof(PageSettings.TopMargin), pageSettingsContext, out JsonElement topElement
        )) {
            pageSettings.TopMargin = ParseMargin(
                topElement, pageSettingsContext.Property(nameof(PageSettings.TopMargin))
            );
        }

        if (pageSettingsElement.TryGetPropertyIgnoreCase(
            nameof(PageSettings.BottomMargin), pageSettingsContext, out JsonElement bottomElement
        )) {
            pageSettings.BottomMargin = ParseMargin(
                bottomElement, pageSettingsContext.Property(nameof(PageSettings.BottomMargin))
            );
        }

        if (pageSettingsElement.TryGetPropertyIgnoreCase(
            nameof(PageSettings.LeftMargin), pageSettingsContext, out JsonElement leftElement
        )) {
            pageSettings.LeftMargin = ParseMargin(
                leftElement, pageSettingsContext.Property(nameof(PageSettings.LeftMargin))
            );
        }

        if (pageSettingsElement.TryGetPropertyIgnoreCase(
            nameof(PageSettings.RightMargin), pageSettingsContext, out JsonElement rightElement
        )) {
            pageSettings.RightMargin = ParseMargin(
                rightElement, pageSettingsContext.Property(nameof(PageSettings.RightMargin))
            );
        }

        if (pageSettingsElement.TryGetPropertyIgnoreCase(
            nameof(PageSettings.IsHorizontallyCentered), pageSettingsContext, out JsonElement centeredElement
        )) {
            pageSettings.IsHorizontallyCentered = centeredElement.GetBooleanValue(
                pageSettingsContext.Property(nameof(PageSettings.IsHorizontallyCentered))
            );
        }
    }

    private static double? ParseMargin(JsonElement element, JsonParseContext context) {
        if (element.ValueKind == JsonValueKind.Null) {
            return null;
        }

        double margin = element.GetDoubleValue(context);
        return double.IsFinite(margin) && margin >= 0
            ? margin
            : throw JsonParseExceptionFactory.InvalidValue(context, "must be a number greater than or equal to 0.");
    }

    private static void PopulateHeaderFooter(
        PageHeaderFooter headerFooter, JsonElement element, JsonParseContext context
    ) {
        if (element.ValueKind == JsonValueKind.Null) {
            headerFooter.Left.Clear();
            headerFooter.Center.Clear();
            headerFooter.Right.Clear();
            return;
        }

        if (element.ValueKind != JsonValueKind.Object) {
            throw JsonParseExceptionFactory.InvalidType(context, "a JSON object or null");
        }

        if (element.TryGetPropertyIgnoreCase(nameof(PageHeaderFooter.Left), context, out JsonElement leftElement)) {
            PopulateSection(headerFooter.Left, leftElement, context.Property(nameof(PageHeaderFooter.Left)));
        }

        if (element.TryGetPropertyIgnoreCase(nameof(PageHeaderFooter.Center), context, out JsonElement centerElement)) {
            PopulateSection(headerFooter.Center, centerElement, context.Property(nameof(PageHeaderFooter.Center)));
        }

        if (element.TryGetPropertyIgnoreCase(nameof(PageHeaderFooter.Right), context, out JsonElement rightElement)) {
            PopulateSection(headerFooter.Right, rightElement, context.Property(nameof(PageHeaderFooter.Right)));
        }

        if (headerFooter.FormatCode.Length > ExcelWorksheetLimits.MaxHeaderFooterLength) {
            throw JsonParseExceptionFactory.InvalidValue(
                context,
                $"exceeds the limit of {ExcelWorksheetLimits.MaxHeaderFooterLength} characters after encoding."
            );
        }
    }

    private static void PopulateSection(
        HeaderFooterSection section, JsonElement element, JsonParseContext context
    ) {
        section.Clear();
        switch (element.ValueKind) {
            case JsonValueKind.Null:
                return;
            case JsonValueKind.String:
                AddSectionText(section, element, context);
                return;
            case JsonValueKind.Array:
                int index = 0;
                foreach (JsonElement item in element.EnumerateArray()) {
                    AddSectionItem(section, item, context.Index(index++));
                }

                return;
            default:
                throw JsonParseExceptionFactory.InvalidType(context, "a string, an array, or null");
        }
    }

    private static void AddSectionItem(HeaderFooterSection section, JsonElement item, JsonParseContext context) {
        if (item.ValueKind == JsonValueKind.String) {
            AddSectionText(section, item, context);
            return;
        }

        if (item.ValueKind != JsonValueKind.Object) {
            throw JsonParseExceptionFactory.InvalidType(context, "a string or a JSON object");
        }

        JsonParseContext fieldContext = context.Property("Field");
        if (!item.TryGetPropertyIgnoreCase("Field", context, out JsonElement fieldElement)) {
            throw JsonParseExceptionFactory.MissingRequiredProperty(fieldContext);
        }

        if (fieldElement.ValueKind != JsonValueKind.String) {
            throw JsonParseExceptionFactory.InvalidType(fieldContext, "a string");
        }

        string field = fieldElement.GetWellFormedString(fieldContext);
        if (string.Equals(field, "PageNumber", StringComparison.OrdinalIgnoreCase)) {
            section.AddPageNumber();
        } else if (string.Equals(field, "TotalPages", StringComparison.OrdinalIgnoreCase)) {
            section.AddTotalPages();
        } else {
            throw JsonParseExceptionFactory.InvalidValue(fieldContext, $"contains unknown field '{field}'.");
        }
    }

    private static void AddSectionText(HeaderFooterSection section, JsonElement element, JsonParseContext context) {
        string text = element.GetWellFormedString(context);
        if (!XmlTextUtils.IsValid(text)) {
            throw JsonParseExceptionFactory.InvalidValue(context, "contains characters that XML does not allow.");
        }

        section.AddText(text);
    }

    private static RowRange ParseRowRange(JsonElement element, JsonParseContext context) {
        if (element.ValueKind != JsonValueKind.Object) {
            throw JsonParseExceptionFactory.InvalidType(context, "a JSON object");
        }

        JsonParseContext rowContext = context.Property(nameof(RowRange.Row));
        JsonParseContext rowSpanContext = context.Property(nameof(RowRange.RowSpan));
        if (!element.TryGetPropertyIgnoreCase(nameof(RowRange.Row), context, out JsonElement rowElement)) {
            throw JsonParseExceptionFactory.MissingRequiredProperty(rowContext);
        }
        if (!element.TryGetPropertyIgnoreCase(nameof(RowRange.RowSpan), context, out JsonElement rowSpanElement)) {
            throw JsonParseExceptionFactory.MissingRequiredProperty(rowSpanContext);
        }

        int row = rowElement.GetInt32Value(rowContext);
        if (row < 0) {
            throw JsonParseExceptionFactory.InvalidValue(rowContext, "must be greater than or equal to 0.");
        }

        int rowSpan = rowSpanElement.GetInt32Value(rowSpanContext);
        if (rowSpan < 1) {
            throw JsonParseExceptionFactory.InvalidValue(rowSpanContext, "must be greater than or equal to 1.");
        }

        return new RowRange(row, rowSpan);
    }

    private static CellRange ParseCellRange(JsonElement element, JsonParseContext context) {
        if (element.ValueKind != JsonValueKind.Object) {
            throw JsonParseExceptionFactory.InvalidType(context, "a JSON object");
        }

        // 先確認四個欄位都存在，再檢查值，缺欄位的回報優先於值錯誤
        JsonElement rowElement = GetRequiredProperty(element, nameof(CellRange.Row), context);
        JsonElement columnElement = GetRequiredProperty(element, nameof(CellRange.Column), context);
        JsonElement rowSpanElement = GetRequiredProperty(element, nameof(CellRange.RowSpan), context);
        JsonElement columnSpanElement = GetRequiredProperty(element, nameof(CellRange.ColumnSpan), context);

        int row = GetInt32AtLeast(rowElement, context.Property(nameof(CellRange.Row)), 0);
        int column = GetInt32AtLeast(columnElement, context.Property(nameof(CellRange.Column)), 0);
        int rowSpan = GetInt32AtLeast(rowSpanElement, context.Property(nameof(CellRange.RowSpan)), 1);
        int columnSpan = GetInt32AtLeast(columnSpanElement, context.Property(nameof(CellRange.ColumnSpan)), 1);

        return new CellRange(column, row, columnSpan, rowSpan);
    }

    private static JsonElement GetRequiredProperty(JsonElement element, string name, JsonParseContext context) {
        return element.TryGetPropertyIgnoreCase(name, context, out JsonElement property)
            ? property
            : throw JsonParseExceptionFactory.MissingRequiredProperty(context.Property(name));
    }

    private static int GetInt32AtLeast(JsonElement element, JsonParseContext context, int minimum) {
        int value = element.GetInt32Value(context);
        return value >= minimum
            ? value
            : throw JsonParseExceptionFactory.InvalidValue(context, $"must be greater than or equal to {minimum}.");
    }

    private static int? ParseFitToPagesWide(JsonElement element, JsonParseContext context) {
        if (element.ValueKind == JsonValueKind.Null) {
            return null;
        }

        int pagesWide = element.GetInt32Value(context);
        // 先驗證再指派，避免 PageSettings 的 setter 拋出 ArgumentOutOfRangeException
        return pagesWide >= 1
            ? pagesWide
            : throw JsonParseExceptionFactory.InvalidValue(context, "must be greater than or equal to 1.");
    }

    private static ISheetTemplate CreateTemplate(JsonElement templateElement, JsonParseContext templateContext) {
        if (templateElement.ValueKind != JsonValueKind.Object) {
            throw JsonParseExceptionFactory.InvalidType(templateContext, "a JSON object");
        }

        if (!templateElement.TryGetPropertyIgnoreCase("Type", templateContext, out JsonElement typeElement)) {
            throw JsonParseExceptionFactory.MissingRequiredProperty(templateContext.Property("Type"));
        }

        string typeName = typeElement.GetStringValue(templateContext.Property("Type"));
        return JsonTemplateRegistry.Create(typeName, templateElement, templateContext);
    }

    private static TEnum ParseEnum<TEnum>(JsonElement element, JsonParseContext context)
        where TEnum : struct, Enum {
        if (element.ValueKind == JsonValueKind.String) {
            string raw = element.GetWellFormedString(context);
            if (Enum.TryParse(raw, true, out TEnum enumValue)) {
                return enumValue;
            }
        } else if (element.ValueKind == JsonValueKind.Number && element.TryGetInt32(out int numericValue)) {
            return (TEnum)Enum.ToObject(typeof(TEnum), numericValue);
        }

        throw JsonParseExceptionFactory.InvalidType(context, $"a valid {typeof(TEnum).Name} value");
    }

    private static PaperSize ParsePaperSize(JsonElement element, JsonParseContext context) {
        if (element.ValueKind == JsonValueKind.String) {
            string raw = element.GetWellFormedString(context);
            if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int numericStringValue)) {
                return ParsePaperSizeFromValue(numericStringValue);
            }

            return KnownPaperSizes.Value.TryGetValue(raw, out PaperSize? namedPaperSize)
                ? namedPaperSize
                : throw JsonParseExceptionFactory.InvalidValue(
                    context, $"contains unknown paper size '{raw}'."
                );
        }

        if (element.ValueKind == JsonValueKind.Number && element.TryGetInt32(out int numericValue)) {
            return ParsePaperSizeFromValue(numericValue);
        }

        throw JsonParseExceptionFactory.InvalidType(context, "a paper size name or numeric value");
    }

    private static PaperSize ParsePaperSizeFromValue(int value) {
        return KnownPaperSizes.Value.Values
            .FirstOrDefault(paperSize => paperSize.Value == value)
            ?? new PaperSize(value);
    }

    private static Dictionary<string, PaperSize> CreateKnownPaperSizes() {
        return typeof(PaperSize)
            .GetProperties(BindingFlags.Public | BindingFlags.Static)
            .Where(property => property.PropertyType == typeof(PaperSize))
            .ToDictionary(
                property => property.Name,
                property => (PaperSize)property.GetValue(null)!,
                StringComparer.OrdinalIgnoreCase
            );
    }
}
