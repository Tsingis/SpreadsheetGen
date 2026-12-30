using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using SpreadsheetGen.Enums;
using SpreadsheetGen.Extensions;

namespace SpreadsheetGen.Tests;

public class StylesheetTests
{
    [Test]
    public void CreateStylesheet_CurrencySymbols_CreateCustomFormatsPerUniqueSymbol()
    {
        Models.Column[] columns =
        [
            new() { Type = ColumnType.Currency, CurrencySymbol = "€" },
            new() { Type = ColumnType.Currency, CurrencySymbol = "$" },
            new() { Type = ColumnType.Currency, CurrencySymbol = "€" },
            new() { Type = ColumnType.Currency }
        ];

        var stylesheet = WorkbookPartExtensions.CreateStylesheet(columns);

        var numberFormats = stylesheet.NumberingFormats.Elements<NumberingFormat>().ToArray();

        Assert.That(numberFormats, Has.Length.EqualTo(2));
        using (Assert.EnterMultipleScope())
        {
            Assert.That(numberFormats[0].NumberFormatId.Value, Is.EqualTo(164U));
            Assert.That(numberFormats[0].FormatCode.Value, Is.EqualTo("\"€\"#,##0.00"));
            Assert.That(numberFormats[1].NumberFormatId.Value, Is.EqualTo(165U));
            Assert.That(numberFormats[1].FormatCode.Value, Is.EqualTo("\"$\"#,##0.00"));
        }

        var cellFormats = stylesheet.CellFormats.Elements<CellFormat>().ToArray();
        using (Assert.EnterMultipleScope())
        {
            Assert.That(cellFormats[1].NumberFormatId.Value, Is.EqualTo(164U));
            Assert.That(cellFormats[2].NumberFormatId.Value, Is.EqualTo(165U));
            Assert.That(cellFormats[3].NumberFormatId.Value, Is.EqualTo(164U));
            Assert.That(cellFormats[4].NumberFormatId.Value, Is.EqualTo(4U));
        }
    }

    [Test]
    public void CreateStylesheet_CustomDecimalPlaces_UsesCustomNumberFormats()
    {
        Models.Column[] columns =
        [
            new() { Type = ColumnType.Decimal, DecimalPlaces = 0 },
            new() { Type = ColumnType.Percentage, DecimalPlaces = 3 },
            new() { Type = ColumnType.Currency, CurrencySymbol = "€", DecimalPlaces = 1 },
            new() { Type = ColumnType.Currency, DecimalPlaces = 1 },
            new() { Type = ColumnType.Decimal },
            new() { Type = ColumnType.Percentage }
        ];

        var stylesheet = WorkbookPartExtensions.CreateStylesheet(columns);

        var numberFormats = stylesheet.NumberingFormats.Elements<NumberingFormat>().ToArray();
        Assert.That(numberFormats, Has.Length.EqualTo(4));
        using (Assert.EnterMultipleScope())
        {
            Assert.That(numberFormats[0].NumberFormatId.Value, Is.EqualTo(164U));
            Assert.That(numberFormats[0].FormatCode.Value, Is.EqualTo("#,##0"));
            Assert.That(numberFormats[1].NumberFormatId.Value, Is.EqualTo(165U));
            Assert.That(numberFormats[1].FormatCode.Value, Is.EqualTo("0.000%"));
            Assert.That(numberFormats[2].NumberFormatId.Value, Is.EqualTo(166U));
            Assert.That(numberFormats[2].FormatCode.Value, Is.EqualTo("\"€\"#,##0.0"));
            Assert.That(numberFormats[3].NumberFormatId.Value, Is.EqualTo(167U));
            Assert.That(numberFormats[3].FormatCode.Value, Is.EqualTo("#,##0.0"));
        }

        var cellFormats = stylesheet.CellFormats.Elements<CellFormat>().ToArray();
        using (Assert.EnterMultipleScope())
        {
            Assert.That(cellFormats[1].NumberFormatId.Value, Is.EqualTo(164U));
            Assert.That(cellFormats[2].NumberFormatId.Value, Is.EqualTo(165U));
            Assert.That(cellFormats[3].NumberFormatId.Value, Is.EqualTo(166U));
            Assert.That(cellFormats[4].NumberFormatId.Value, Is.EqualTo(167U));
            Assert.That(cellFormats[5].NumberFormatId.Value, Is.EqualTo(4U));
            Assert.That(cellFormats[6].NumberFormatId.Value, Is.EqualTo(10U));
        }
    }

    [TestCase(-1)]
    [TestCase(31)]
    public void CreateStylesheet_InvalidDecimalPlaces_Throws(int decimalPlaces)
    {
        Models.Column[] columns =
        [
            new() { Type = ColumnType.Decimal, DecimalPlaces = decimalPlaces }
        ];

        Assert.That(
            () => WorkbookPartExtensions.CreateStylesheet(columns),
            Throws.TypeOf<ArgumentOutOfRangeException>()
                .With.Property(nameof(ArgumentOutOfRangeException.ParamName)).EqualTo("decimalPlaces"));
    }
}
