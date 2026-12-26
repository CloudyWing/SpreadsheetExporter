using System.Collections.Generic;
using System.Linq;

namespace CloudyWing.SpreadsheetExporter;

internal static class RendererCapabilityValidator {
    internal static IReadOnlyList<LayoutDiagnostic> GetDiagnostics(
        IReadOnlyList<SheetLayout> layouts,
        CellFont? defaultFont,
        bool usesFormulaDiagnostics,
        RendererCapabilities capabilities
    ) {
        List<LayoutDiagnostic> diagnostics = [];
        HashSet<string> reportedCapabilities = [];

        AppendDocumentDiagnostics(
            diagnostics, reportedCapabilities, layouts.Count, defaultFont, usesFormulaDiagnostics, capabilities
        );

        // 文件屬性與 renderer 相同，取第一個版面
        if (layouts.Count > 0 && layouts[0].DocumentProperties is { IsEmpty: false }) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsDocumentProperties,
                nameof(RendererCapabilities.SupportsDocumentProperties),
                "Renderer capability 'SupportsDocumentProperties' is disabled, but the document properties are set.",
                null,
                null
            );
        }

        for (int sheetIndex = 0; sheetIndex < layouts.Count; sheetIndex++) {
            AppendSheetDiagnostics(diagnostics, reportedCapabilities, layouts[sheetIndex], sheetIndex, capabilities);
        }

        return diagnostics.AsReadOnly();
    }

    private static void AppendDocumentDiagnostics(
        List<LayoutDiagnostic> diagnostics,
        HashSet<string> reportedCapabilities,
        int sheetCount,
        CellFont? defaultFont,
        bool usesFormulaDiagnostics,
        RendererCapabilities capabilities
    ) {
        if (sheetCount > 1) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsMultipleSheets,
                nameof(RendererCapabilities.SupportsMultipleSheets),
                "Renderer capability 'SupportsMultipleSheets' is disabled, but the document contains multiple sheets.",
                null,
                null
            );
        }

        if (defaultFont is not null) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsStyles,
                nameof(RendererCapabilities.SupportsStyles),
                "Renderer capability 'SupportsStyles' is disabled, but the document default font is set.",
                null,
                null
            );
        }

        if (usesFormulaDiagnostics) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsFormulaDiagnostics,
                nameof(RendererCapabilities.SupportsFormulaDiagnostics),
                "Renderer capability 'SupportsFormulaDiagnostics' is disabled, but formula diagnostics are enabled.",
                null,
                null
            );
        }
    }

    private static void AppendSheetDiagnostics(
        List<LayoutDiagnostic> diagnostics,
        HashSet<string> reportedCapabilities,
        SheetLayout layout,
        int sheetIndex,
        RendererCapabilities capabilities
    ) {
        CellSource sheetSource = CreateSheetSource(layout, sheetIndex);

        if (layout.FreezePanes is not null) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsFreezePanes,
                nameof(RendererCapabilities.SupportsFreezePanes),
                "Renderer capability 'SupportsFreezePanes' is disabled, "
                + $"but sheet '{layout.SheetName}' uses freeze panes.",
                null,
                sheetSource
            );
        }

        if (layout.RowOutlineLevels.Values.Any(x => x > 0)) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsRowOutlines,
                nameof(RendererCapabilities.SupportsRowOutlines),
                "Renderer capability 'SupportsRowOutlines' is disabled, "
                + $"but sheet '{layout.SheetName}' uses row outlines.",
                null,
                sheetSource
            );
        }

        PageSettings pageSettings = layout.PageSettings;
        if (pageSettings.Header.FormatCode.Length > 0 || pageSettings.Footer.FormatCode.Length > 0) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsHeaderFooter,
                nameof(RendererCapabilities.SupportsHeaderFooter),
                "Renderer capability 'SupportsHeaderFooter' is disabled, "
                + $"but sheet '{layout.SheetName}' uses a page header or footer.",
                null,
                sheetSource
            );
        }

        if (UsesPageMargins(pageSettings)) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsPageMargins,
                nameof(RendererCapabilities.SupportsPageMargins),
                "Renderer capability 'SupportsPageMargins' is disabled, "
                + $"but sheet '{layout.SheetName}' uses page margins or horizontal centering.",
                null,
                sheetSource
            );
        }

        if (layout.PrintArea.HasValue) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsPrintArea,
                nameof(RendererCapabilities.SupportsPrintArea),
                "Renderer capability 'SupportsPrintArea' is disabled, "
                + $"but sheet '{layout.SheetName}' uses a print area.",
                null,
                sheetSource
            );
        }

        if (layout.IsAutoFilterEnabled) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsAutoFilter,
                nameof(RendererCapabilities.SupportsAutoFilter),
                "Renderer capability 'SupportsAutoFilter' is disabled, "
                + $"but sheet '{layout.SheetName}' uses auto filter.",
                null,
                sheetSource
            );
        }

        if (layout.IsProtected) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsWorksheetProtection,
                nameof(RendererCapabilities.SupportsWorksheetProtection),
                "Renderer capability 'SupportsWorksheetProtection' is disabled, "
                + $"but sheet '{layout.SheetName}' is protected.",
                null,
                sheetSource
            );
        }

        if (UsesPageSettings(layout)) {
            AddUnsupportedDiagnostic(
                diagnostics,
                reportedCapabilities,
                capabilities.SupportsPageSettings,
                nameof(RendererCapabilities.SupportsPageSettings),
                "Renderer capability 'SupportsPageSettings' is disabled, "
                + $"but sheet '{layout.SheetName}' uses page settings.",
                null,
                sheetSource
            );
        }

        AppendCellDiagnostics(diagnostics, reportedCapabilities, layout, sheetIndex, capabilities);
    }

    private static void AppendCellDiagnostics(
        List<LayoutDiagnostic> diagnostics,
        HashSet<string> reportedCapabilities,
        SheetLayout layout,
        int sheetIndex,
        RendererCapabilities capabilities
    ) {
        for (int cellIndex = 0; cellIndex < layout.Cells.Count; cellIndex++) {
            Cell cell = layout.Cells[cellIndex];
            CellRange range = new(cell.Point.X, cell.Point.Y, cell.Size.Width, cell.Size.Height);
            CellSource cellSource = CreateCellSource(layout, sheetIndex, cellIndex);

            if (cell.Size.Width > 1 || cell.Size.Height > 1) {
                AddUnsupportedDiagnostic(
                    diagnostics,
                    reportedCapabilities,
                    capabilities.SupportsMergedCells,
                    nameof(RendererCapabilities.SupportsMergedCells),
                    "Renderer capability 'SupportsMergedCells' is disabled, "
                    + $"but sheet '{layout.SheetName}' uses merged cells.",
                    range,
                    cellSource
                );
            }

            if (cell.FormulaGenerator is not null) {
                AddUnsupportedDiagnostic(
                    diagnostics,
                    reportedCapabilities,
                    capabilities.SupportsFormulas,
                    nameof(RendererCapabilities.SupportsFormulas),
                    "Renderer capability 'SupportsFormulas' is disabled, "
                    + $"but sheet '{layout.SheetName}' contains formulas.",
                    range,
                    cellSource
                );
            }

            if (cell.DataValidationGenerator is not null) {
                AddUnsupportedDiagnostic(
                    diagnostics,
                    reportedCapabilities,
                    capabilities.SupportsDataValidation,
                    nameof(RendererCapabilities.SupportsDataValidation),
                    "Renderer capability 'SupportsDataValidation' is disabled, "
                    + $"but sheet '{layout.SheetName}' uses data validation.",
                    range,
                    cellSource
                );
            }

            if (cell.HyperlinkGenerator is not null) {
                AddUnsupportedDiagnostic(
                    diagnostics,
                    reportedCapabilities,
                    capabilities.SupportsHyperlinks,
                    nameof(RendererCapabilities.SupportsHyperlinks),
                    "Renderer capability 'SupportsHyperlinks' is disabled, "
                    + $"but sheet '{layout.SheetName}' uses hyperlinks.",
                    range,
                    cellSource
                );
            }

            if (cell.ImageGenerator is not null) {
                AddUnsupportedDiagnostic(
                    diagnostics,
                    reportedCapabilities,
                    capabilities.SupportsImages,
                    nameof(RendererCapabilities.SupportsImages),
                    "Renderer capability 'SupportsImages' is disabled, "
                    + $"but sheet '{layout.SheetName}' uses images.",
                    range,
                    cellSource
                );
            }

            // 判定框線需要呼叫 CellStyleGenerator，只在尚未回報且 renderer 不支援時呼叫
            if (!capabilities.SupportsCellBorderSides
                && !reportedCapabilities.Contains(nameof(RendererCapabilities.SupportsCellBorderSides))
                && cell.CellStyleGenerator is not null
                && UsesCellBorderSides(cell.GetCellStyle())
            ) {
                AddUnsupportedDiagnostic(
                    diagnostics,
                    reportedCapabilities,
                    false,
                    nameof(RendererCapabilities.SupportsCellBorderSides),
                    "Renderer capability 'SupportsCellBorderSides' is disabled, "
                    + $"but sheet '{layout.SheetName}' uses per-side borders or border colors.",
                    range,
                    cellSource
                );
            }

            if (cell.CellStyleGenerator is not null) {
                AddUnsupportedDiagnostic(
                    diagnostics,
                    reportedCapabilities,
                    capabilities.SupportsStyles,
                    nameof(RendererCapabilities.SupportsStyles),
                    "Renderer capability 'SupportsStyles' is disabled, "
                    + $"but sheet '{layout.SheetName}' contains styled cells.",
                    range,
                    cellSource
                );
            }
        }
    }

    private static void AddUnsupportedDiagnostic(
        List<LayoutDiagnostic> diagnostics,
        HashSet<string> reportedCapabilities,
        bool isSupported,
        string capabilityName,
        string message,
        CellRange? range,
        CellSource? source
    ) {
        if (isSupported || !reportedCapabilities.Add(capabilityName)) {
            return;
        }

        diagnostics.Add(new LayoutDiagnostic(
            LayoutDiagnosticCodes.UnsupportedRendererCapability,
            message,
            range,
            source
        ));
    }

    private static bool UsesPageMargins(PageSettings settings) {
        return settings.TopMargin.HasValue
            || settings.BottomMargin.HasValue
            || settings.LeftMargin.HasValue
            || settings.RightMargin.HasValue
            || settings.IsHorizontallyCentered;
    }

    private static bool UsesCellBorderSides(CellStyle style) {
        return style.TopBorderStyle.HasValue
            || style.BottomBorderStyle.HasValue
            || style.LeftBorderStyle.HasValue
            || style.RightBorderStyle.HasValue
            || !style.BorderColor.IsEmpty;
    }

    private static bool UsesPageSettings(SheetLayout layout) {
        PageSettings pageSettings = layout.PageSettings;
        return pageSettings.PageOrientation != PageOrientation.Portrait
            || pageSettings.PaperSize.Value != PaperSize.A4.Value
            || pageSettings.FitToPagesWide.HasValue
            || layout.RepeatHeaderRows.HasValue
            || layout.PageBreakRows.Count > 0;
    }

    private static CellSource CreateSheetSource(SheetLayout layout, int sheetIndex) {
        return new CellSource(
            sheetIndex,
            layout.SheetName,
            -1,
            nameof(SheetDefinition),
            $"Sheets[{sheetIndex}]"
        );
    }

    private static CellSource CreateCellSource(SheetLayout layout, int sheetIndex, int cellIndex) {
        return new CellSource(
            sheetIndex,
            layout.SheetName,
            -1,
            nameof(Cell),
            $"Sheets[{sheetIndex}].Cells[{cellIndex}]"
        );
    }
}
