using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json;

namespace CloudyWing.SpreadsheetExporter.Templates.Json;

internal static class JsonElementExtensions {
    /// <summary>
    /// Gets the value of a string element. The caller must have verified that the element is a string.
    /// A string that contains an unpaired surrogate, which <see cref="JsonElement.GetString"/> rejects with an
    /// <see cref="InvalidOperationException"/>, is reported as a JSON diagnostic.
    /// </summary>
    internal static string GetWellFormedString(this JsonElement element, JsonParseContext context) {
        try {
            return element.GetString()!;
        } catch (InvalidOperationException) {
            throw JsonParseExceptionFactory.InvalidValue(context, "contains an unpaired surrogate code point.");
        }
    }

    /// <summary>
    /// Gets the name of a property. A name that contains an unpaired surrogate, which
    /// <see cref="JsonProperty.Name"/> rejects with an <see cref="InvalidOperationException"/>, is reported as a
    /// JSON diagnostic against the owning object because the name itself cannot be decoded.
    /// </summary>
    internal static string GetName(this JsonProperty property, JsonParseContext ownerContext) {
        try {
            return property.Name;
        } catch (InvalidOperationException) {
            throw JsonParseExceptionFactory.InvalidValue(
                ownerContext, "contains a property name with an unpaired surrogate code point."
            );
        }
    }

    /// <summary>
    /// Gets the name of a property whose name becomes a key and a path segment. A blank name, which
    /// <see cref="JsonParseContext.Property"/> rejects with an <see cref="ArgumentException"/>, is reported as a
    /// JSON diagnostic against the owning object.
    /// </summary>
    internal static string GetNonBlankName(this JsonProperty property, JsonParseContext ownerContext) {
        string name = property.GetName(ownerContext);
        return string.IsNullOrWhiteSpace(name)
            ? throw JsonParseExceptionFactory.InvalidValue(ownerContext, "contains a blank property name.")
            : name;
    }

    internal static bool TryGetPropertyIgnoreCase(
        this JsonElement element, string propertyName, JsonParseContext context, out JsonElement value
    ) {
        if (element.ValueKind == JsonValueKind.Object) {
            foreach (JsonProperty property in element.EnumerateObject()) {
                if (string.Equals(property.GetName(context), propertyName, StringComparison.OrdinalIgnoreCase)) {
                    value = property.Value;
                    return true;
                }
            }
        }

        value = default;
        return false;
    }

    internal static string GetStringValue(this JsonElement element, JsonParseContext context) {
        return element.ValueKind == JsonValueKind.String
            ? element.GetWellFormedString(context)
            : throw JsonParseExceptionFactory.InvalidType(context, "a JSON string");
    }

    internal static int GetInt32Value(this JsonElement element, JsonParseContext context) {
        if (element.ValueKind == JsonValueKind.Number && element.TryGetInt32(out int intValue)) {
            return intValue;
        }

        if (element.ValueKind == JsonValueKind.String && int.TryParse(
            element.GetWellFormedString(context), NumberStyles.Integer, CultureInfo.InvariantCulture,
            out int parsedValue
        )) {
            return parsedValue;
        }

        throw JsonParseExceptionFactory.InvalidType(context, "a 32-bit integer");
    }

    internal static short GetInt16Value(this JsonElement element, JsonParseContext context) {
        if (element.ValueKind == JsonValueKind.Number && element.TryGetInt16(out short int16Value)) {
            return int16Value;
        }

        if (element.ValueKind == JsonValueKind.String && short.TryParse(
            element.GetWellFormedString(context), NumberStyles.Integer, CultureInfo.InvariantCulture,
            out short parsedValue
        )) {
            return parsedValue;
        }

        throw JsonParseExceptionFactory.InvalidType(context, "a 16-bit integer");
    }

    internal static double GetDoubleValue(this JsonElement element, JsonParseContext context) {
        if (element.ValueKind == JsonValueKind.Number) {
            return element.GetDouble();
        }

        if (element.ValueKind == JsonValueKind.String && double.TryParse(
            element.GetWellFormedString(context), NumberStyles.Float | NumberStyles.AllowThousands,
            CultureInfo.InvariantCulture, out double parsedValue
        )) {
            return parsedValue;
        }

        throw JsonParseExceptionFactory.InvalidType(context, "a number");
    }

    internal static bool GetBooleanValue(this JsonElement element, JsonParseContext context) {
        if (element.ValueKind == JsonValueKind.True) {
            return true;
        }

        if (element.ValueKind == JsonValueKind.False) {
            return false;
        }

        if (element.ValueKind == JsonValueKind.String
            && bool.TryParse(element.GetWellFormedString(context), out bool parsedValue)
        ) {
            return parsedValue;
        }

        throw JsonParseExceptionFactory.InvalidType(context, "a Boolean");
    }

    internal static object? ToObject(this JsonElement element, JsonParseContext context) {
        return element.ValueKind switch {
            JsonValueKind.Object => element.ToDictionary(context),
            JsonValueKind.Array => element.EnumerateArray()
                .Select((item, index) => item.ToObject(context.Index(index)))
                .ToList(),
            JsonValueKind.String => element.GetWellFormedString(context),
            JsonValueKind.Number when element.TryGetInt32(out int intValue) => intValue,
            JsonValueKind.Number when element.TryGetInt64(out long longValue) => longValue,
            JsonValueKind.Number when element.TryGetDecimal(out decimal decimalValue) => decimalValue,
            JsonValueKind.Number => element.GetDouble(),
            JsonValueKind.True => true,
            JsonValueKind.False => false,
            JsonValueKind.Null => null,
            _ => null
        };
    }

    internal static Dictionary<string, object?> ToDictionary(this JsonElement element, JsonParseContext context) {
        if (element.ValueKind != JsonValueKind.Object) {
            throw JsonParseExceptionFactory.InvalidType(context, "a JSON object");
        }

        Dictionary<string, object?> dictionary = new(StringComparer.Ordinal);
        foreach (JsonProperty property in element.EnumerateObject()) {
            string name = property.GetNonBlankName(context);
            dictionary[name] = property.Value.ToObject(context.Property(name));
        }

        return dictionary;
    }
}
