using System.Drawing;
using CloudyWing.SpreadsheetExporter.Config;

namespace CloudyWing.SpreadsheetExporter.Tests.Config;

[TestFixture]
internal class CellStyleConfigurationHyperlinkStyleTests {
    [Test]
    public void HyperlinkStyle_ShouldUseExcelHyperlinkColorAndUnderline() {
        CellStyleConfiguration config = new();

        using (Assert.EnterMultipleScope()) {
            Assert.That(config.HyperlinkStyle.Font.Color.ToArgb(), Is.EqualTo(Color.FromArgb(0x05, 0x63, 0xC1).ToArgb()));
            Assert.That(config.HyperlinkStyle.Font.Style.HasFlag(FontStyles.Underline), Is.True);
            Assert.That(config.HyperlinkStyle.HasBorder, Is.False);
        }
    }

    [Test]
    public void HyperlinkStyle_ShouldDeriveFromBaseCellStyle() {
        CellStyleConfiguration config = new();

        using (Assert.EnterMultipleScope()) {
            Assert.That(config.HyperlinkStyle.HorizontalAlignment, Is.EqualTo(config.CellStyle.HorizontalAlignment));
            Assert.That(config.HyperlinkStyle.VerticalAlignment, Is.EqualTo(config.CellStyle.VerticalAlignment));
            Assert.That(config.HyperlinkStyle.Font.Name, Is.EqualTo(config.CellStyle.Font.Name));
            Assert.That(config.HyperlinkStyle.Font.Size, Is.EqualTo(config.CellStyle.Font.Size));
        }
    }

    [Test]
    public void ExistingStyles_ShouldKeepDefaultValues() {
        CellStyleConfiguration config = new();
        CellStyle expectedBase = new(
            HorizontalAlignment.Center,
            VerticalAlignment.Middle,
            false, false,
            default,
            new CellFont("新細明體", 10, default, FontStyles.None),
            null,
            false
        );

        using (Assert.EnterMultipleScope()) {
            Assert.That(config.CellStyle, Is.EqualTo(expectedBase));
            Assert.That(config.GridCellStyle, Is.EqualTo(expectedBase));
            Assert.That(config.HeaderStyle, Is.EqualTo(expectedBase with {
                HasBorder = true,
                Font = expectedBase.Font with { Style = FontStyles.Bold }
            }));
            Assert.That(config.FieldStyle, Is.EqualTo(expectedBase with { HasBorder = true }));
        }
    }

    [Test]
    public void HyperlinkStyle_ReplacedConfigurationWithoutIt_ShouldUseConstructorDefault() {
        CellStyleConfiguration config = new() {
            FieldStyle = CellStyle.Empty
        };

        Assert.That(config.HyperlinkStyle, Is.EqualTo(new CellStyleConfiguration().HyperlinkStyle));
    }
}
