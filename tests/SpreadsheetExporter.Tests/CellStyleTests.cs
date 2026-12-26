using System.Drawing;
using System.Text.Json;
using CloudyWing.SpreadsheetExporter.Templates.Json;

namespace CloudyWing.SpreadsheetExporter.Tests {
    [TestFixture]
    internal class CellStyleTests {
        [Test]
        public void DefaultConstructor_ShouldInitializeToEmpty() {
            CellStyle defaultStyle = new();

            Assert.That(defaultStyle, Is.EqualTo(CellStyle.Empty));
        }

        [Test]
        public void Constructor_WithParameters_ShouldInitializeProperties() {
            CellFont font = new("Arial", 12);
            CellStyle cellStyle = new(
                HorizontalAlignment.Center,
                VerticalAlignment.Middle,
                true,
                true,
                Color.Blue,
                font,
                "dd/MM/yyyy",
                true
            );

            Assert.Multiple(() => {
                Assert.That(cellStyle.HorizontalAlignment, Is.EqualTo(HorizontalAlignment.Center));
                Assert.That(cellStyle.VerticalAlignment, Is.EqualTo(VerticalAlignment.Middle));
                Assert.That(cellStyle.HasBorder, Is.EqualTo(true));
                Assert.That(cellStyle.WrapText, Is.EqualTo(true));
                Assert.That(cellStyle.BackgroundColor, Is.EqualTo(Color.Blue));
                Assert.That(cellStyle.Font, Is.EqualTo(font));
                Assert.That(cellStyle.DataFormat, Is.EqualTo("dd/MM/yyyy"));
                Assert.That(cellStyle.IsLocked, Is.EqualTo(true));
            });
        }

        [Test]
        public void Empty_ShouldReturnDefaultStyle() {
            CellStyle emptyStyle = CellStyle.Empty;

            Assert.Multiple(() => {
                Assert.That(emptyStyle.HorizontalAlignment, Is.EqualTo(HorizontalAlignment.General));
                Assert.That(emptyStyle.VerticalAlignment, Is.EqualTo(VerticalAlignment.Top));
                Assert.That(emptyStyle.HasBorder, Is.EqualTo(false));
                Assert.That(emptyStyle.WrapText, Is.EqualTo(false));
                Assert.That(emptyStyle.BackgroundColor, Is.EqualTo(default(Color)));
                Assert.That(emptyStyle.Font, Is.EqualTo(default(CellFont)));
                Assert.That(emptyStyle.DataFormat, Is.Null);
                Assert.That(emptyStyle.IsLocked, Is.EqualTo(false));
            });
        }

        [Test]
        public void BorderStyle_Default_ShouldBeNoneAndKeepEmptyEquality() {
            CellStyle style = new();

            Assert.Multiple(() => {
                Assert.That(style.BorderStyle, Is.EqualTo(BorderLineStyle.None));
                Assert.That(style, Is.EqualTo(CellStyle.Empty));
            });
        }

        [Test]
        public void BorderStyle_WithExpression_ShouldParticipateInEquality() {
            CellStyle style = CellStyle.Empty with { BorderStyle = BorderLineStyle.Medium };

            Assert.Multiple(() => {
                Assert.That(style.BorderStyle, Is.EqualTo(BorderLineStyle.Medium));
                Assert.That(style, Is.Not.EqualTo(CellStyle.Empty));
            });
        }

        [TestCase("""{ "TopBorderStyle": "99" }""")]
        [TestCase("""{ "BottomBorderStyle": 99 }""")]
        [TestCase("""{ "LeftBorderStyle": "Wavy" }""")]
        [TestCase("""{ "TopBorderStyle": "Thin, Medium" }""")]
        [TestCase("""{ "RightBorderStyle": "Thin,Thin" }""")]
        [TestCase("""{ "BorderColor": "NotAColor" }""")]
        [TestCase("""{ "BorderColor": "#12345" }""")]
        [TestCase("""{ "BorderColor": "#GGGGGG" }""")]
        public void JsonStyleParser_InvalidBorderValue_ShouldThrowInvalidValue(string json) {
            using JsonDocument document = JsonDocument.Parse(json);

            FormatException? exception = Assert.Throws<FormatException>(
                () => JsonStyleParser.Parse(document.RootElement)
            );

            Assert.That(exception!.Message, Does.StartWith(JsonDiagnosticCodes.InvalidValue));
        }

        [TestCase("""{ "TopBorderStyle": true }""")]
        [TestCase("""{ "RightBorderStyle": 1.5 }""")]
        [TestCase("""{ "BorderColor": 5 }""")]
        public void JsonStyleParser_WrongBorderValueType_ShouldThrowInvalidType(string json) {
            using JsonDocument document = JsonDocument.Parse(json);

            FormatException? exception = Assert.Throws<FormatException>(
                () => JsonStyleParser.Parse(document.RootElement)
            );

            Assert.That(exception!.Message, Does.StartWith(JsonDiagnosticCodes.InvalidType));
        }

        [TestCase("""{ "TopBorderStyle": "\uD800" }""", "TopBorderStyle")]
        [TestCase("""{ "BottomBorderStyle": "\uD800" }""", "BottomBorderStyle")]
        [TestCase("""{ "LeftBorderStyle": "\uD800" }""", "LeftBorderStyle")]
        [TestCase("""{ "RightBorderStyle": "\uD800" }""", "RightBorderStyle")]
        [TestCase("""{ "BorderColor": "\uDC00" }""", "BorderColor")]
        [TestCase("""{ "BorderColor": { "R": "\uD800", "G": 0, "B": 0 } }""", "BorderColor.R")]
        public void JsonStyleParser_UnpairedSurrogate_ShouldThrowInvalidValue(string json, string propertyName) {
            using JsonDocument document = JsonDocument.Parse(json);

            FormatException? exception = Assert.Throws<FormatException>(
                () => JsonStyleParser.Parse(document.RootElement)
            );

            Assert.That(
                exception!.Message,
                Does.StartWith(JsonDiagnosticCodes.InvalidValue).And.Contain(propertyName)
            );
        }

        [TestCase("\"#F00\"", 0xFFFF0000u)]
        [TestCase("\"#00FF00\"", 0xFF00FF00u)]
        [TestCase("\"#800000FF\"", 0x800000FFu)]
        [TestCase("\"Red\"", 0xFFFF0000u)]
        [TestCase("""{ "R": 1, "G": 2, "B": 3 }""", 0xFF010203u)]
        public void JsonStyleParser_ValidBorderColor_ShouldParse(string color, uint expectedArgb) {
            using JsonDocument document = JsonDocument.Parse($$"""{ "BorderColor": {{color}} }""");

            CellStyle style = JsonStyleParser.Parse(document.RootElement);

            Assert.That(style.BorderColor.ToArgb(), Is.EqualTo(unchecked((int)expectedArgb)));
        }
    }
}
