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
}
