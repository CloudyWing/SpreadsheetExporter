using System.Globalization;

namespace CloudyWing.SpreadsheetExporter.Util;

internal static class CellAddressUtils {
    /// <summary>
    /// Converts zero-based coordinates to an A1 address such as <c>B2</c>.
    /// </summary>
    internal static string ToA1(int column, int row) {
        string letters = "";
        for (int number = column + 1; number > 0; number = (number - 1) / 26) {
            letters = (char)('A' + ((number - 1) % 26)) + letters;
        }

        return letters + (row + 1L).ToString(CultureInfo.InvariantCulture);
    }
}
