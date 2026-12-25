using System.Xml;

namespace CloudyWing.SpreadsheetExporter.Util;

internal static class XmlTextUtils {
    /// <summary>
    /// Returns a value indicating whether every character of the text is allowed in XML 1.0.
    /// </summary>
    internal static bool IsValid(string text) {
        for (int i = 0; i < text.Length; i++) {
            if (XmlConvert.IsXmlChar(text[i])) {
                continue;
            }

            // IsXmlSurrogatePair 的參數順序為低位代理在前
            if (i + 1 < text.Length && XmlConvert.IsXmlSurrogatePair(text[i + 1], text[i])) {
                i++;
                continue;
            }

            return false;
        }

        return true;
    }
}
