using System.Text.Json;

namespace CloudyWing.SpreadsheetExporter.Templates.Json;

internal static class JsonHyperlinkParser {
    private const string UrlPropertyName = "Url";
    private const string SheetNamePropertyName = "SheetName";
    private const string CellPropertyName = "Cell";
    private const string TooltipPropertyName = "Tooltip";
    private const string DefaultCellAddress = "A1";

    internal static CellHyperlink? Parse(JsonElement element, JsonParseContext context) {
        if (element.ValueKind == JsonValueKind.Null || element.ValueKind == JsonValueKind.Undefined) {
            return null;
        }

        if (element.ValueKind != JsonValueKind.Object) {
            throw JsonParseExceptionFactory.InvalidType(context, "a JSON object");
        }

        bool hasUrl = element.TryGetPropertyIgnoreCase(UrlPropertyName, context, out JsonElement urlElement);
        bool hasSheetName = element.TryGetPropertyIgnoreCase(
            SheetNamePropertyName, context, out JsonElement sheetNameElement
        );
        bool hasCell = element.TryGetPropertyIgnoreCase(CellPropertyName, context, out JsonElement cellElement);

        if (hasUrl && hasSheetName) {
            throw JsonParseExceptionFactory.InvalidOperation(context, "cannot specify both 'Url' and 'SheetName'.");
        }

        if (!hasUrl && !hasSheetName) {
            throw JsonParseExceptionFactory.InvalidOperation(context, "must specify either 'Url' or 'SheetName'.");
        }

        if (hasUrl && hasCell) {
            throw JsonParseExceptionFactory.InvalidOperation(context, "'Cell' can only be used with 'SheetName'.");
        }

        string? tooltip = element.TryGetPropertyIgnoreCase(TooltipPropertyName, context, out JsonElement tooltipElement)
            && tooltipElement.ValueKind != JsonValueKind.Null
            ? tooltipElement.GetStringValue(context.Property(TooltipPropertyName))
            : null;

        return hasUrl
            ? ParseExternal(urlElement, tooltip, context)
            : ParseWorkbook(sheetNameElement, hasCell ? cellElement : null, tooltip, context);
    }

    private static ExternalHyperlink ParseExternal(JsonElement urlElement, string? tooltip, JsonParseContext context) {
        JsonParseContext urlContext = context.Property(UrlPropertyName);
        string url = urlElement.GetStringValue(urlContext);

        if (!ExternalHyperlink.TryValidate(url, out string? error)) {
            throw JsonParseExceptionFactory.InvalidValue(urlContext, error!);
        }

        return new ExternalHyperlink(url, tooltip);
    }

    private static WorkbookHyperlink ParseWorkbook(
        JsonElement sheetNameElement, JsonElement? cellElement, string? tooltip, JsonParseContext context
    ) {
        JsonParseContext sheetNameContext = context.Property(SheetNamePropertyName);
        JsonParseContext cellContext = context.Property(CellPropertyName);
        string sheetName = sheetNameElement.GetStringValue(sheetNameContext);
        string cellAddress = cellElement.HasValue
            ? cellElement.Value.GetStringValue(cellContext)
            : DefaultCellAddress;

        if (!WorkbookHyperlink.TryValidate(sheetName, cellAddress, out string? error)) {
            JsonParseContext failedContext = string.IsNullOrWhiteSpace(sheetName) ? sheetNameContext : cellContext;
            throw JsonParseExceptionFactory.InvalidValue(failedContext, error!);
        }

        return new WorkbookHyperlink(sheetName, cellAddress, tooltip);
    }
}
