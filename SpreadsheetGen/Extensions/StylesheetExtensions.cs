using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using SpreadsheetGen.Enums;

namespace SpreadsheetGen.Extensions;

internal static class StylesheetExtensions
{
    private const uint FirstCustomNumberFormatId = 164;
    private const int DefaultDecimalPlaces = 2;
    private const int MaximumDecimalPlaces = 30;

    internal static void AddFonts(this Stylesheet stylesheet)
    {
        var fontElements = new List<OpenXmlElement>();
        var font = new Font();
        fontElements.Add(font);

        var fonts = new Fonts() { Count = 1 };
        fonts.Append(fontElements);

        stylesheet.AppendChild(fonts);
    }

    internal static void AddFills(this Stylesheet stylesheet)
    {
        var nonePatternFill = new PatternFill { PatternType = PatternValues.None };
        var grayPatternFill = new PatternFill { PatternType = PatternValues.Gray125 };

        var nonePatternElements = new List<OpenXmlElement> { nonePatternFill };
        var grayPatternElements = new List<OpenXmlElement> { grayPatternFill };

        var noneFill = new Fill(nonePatternElements);
        var grayFill = new Fill(grayPatternElements);

        var fills = new Fills { Count = 2 };
        fills.AppendChild(noneFill);
        fills.AppendChild(grayFill);

        stylesheet.AppendChild(fills);
    }

    internal static void AddBorders(this Stylesheet stylesheet)
    {
        var border = new Border();
        var borders = new Borders(new List<OpenXmlElement> { border }) { Count = 1 };
        stylesheet.AppendChild(borders);
    }

    internal static void AddCellFormatsAndStyles(this Stylesheet stylesheet, IReadOnlyCollection<Models.Column> columns)
    {
        var baseCellFormat = new CellFormat();
        var baseCellFormatElements = new List<OpenXmlElement> { baseCellFormat };

        var cellStyleFormats = new CellStyleFormats { Count = 1 };
        cellStyleFormats.Append(baseCellFormatElements);

        stylesheet.AppendChild(cellStyleFormats);

        var cellFormats = new CellFormats();
        cellFormats.AppendChild(new CellFormat());
        var numberingFormats = new NumberingFormats();
        var customNumberFormatIds = new Dictionary<string, uint>();

        for (int i = 0; i < columns.Count; i++)
        {
            var column = columns.ElementAt(i);
            uint numberFormatId = GetNumberFormatId(column, numberingFormats, customNumberFormatIds);

            var cellFormat = new CellFormat
            {
                NumberFormatId = numberFormatId,
                ApplyNumberFormat = numberFormatId != 0
            };

            if (i == 0 && string.IsNullOrEmpty(columns.ElementAt(i).Name))
            {
                cellFormat.Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Right };
                cellFormat.ApplyAlignment = true;
            }

            cellFormats.AppendChild(cellFormat);
        }

        cellFormats.Count = (uint)cellFormats.ChildElements.Count;
        stylesheet.AppendChild(cellFormats);

        if (numberingFormats.ChildElements.Count > 0)
        {
            numberingFormats.Count = (uint)numberingFormats.ChildElements.Count;
            stylesheet.InsertAt(numberingFormats, 0);
        }

        var cellStyle = new CellStyle
        {
            Name = "Normal",
            FormatId = 0,
            BuiltinId = 0
        };

        var cellStyleElements = new List<OpenXmlElement> { cellStyle };
        var cellStyles = new CellStyles { Count = 1 };
        cellStyles.Append(cellStyleElements);

        stylesheet.AppendChild(cellStyles);
    }

    /// <summary>
    /// Gets number format by column type
    /// <para>About formats: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.numberingformat?view=openxml-3.0.1</para>
    /// </summary>
    /// <param name="column">Column</param>
    /// <param name="numberingFormats">Custom number formats to add to the stylesheet</param>
    /// <param name="customNumberFormatIds">Format codes already added to the stylesheet</param>
    private static uint GetNumberFormatId(
        Models.Column column,
        NumberingFormats numberingFormats,
        Dictionary<string, uint> customNumberFormatIds)
    {
        return column.Type switch
        {
            ColumnType.Integer => 3,
            ColumnType.Decimal =>
                GetDecimalPlacesNumberFormatId(column.DecimalPlaces, 4, "#,##0", string.Empty, numberingFormats, customNumberFormatIds),
            ColumnType.Currency => GetCurrencyNumberFormatId(column, numberingFormats, customNumberFormatIds),
            ColumnType.Percentage =>
                GetDecimalPlacesNumberFormatId(column.DecimalPlaces, 10, "0", "%", numberingFormats, customNumberFormatIds),
            ColumnType.DateTime => 22,
            ColumnType.Date => 14,
            ColumnType.Time => 21,
            ColumnType.Text or ColumnType.Boolean => 0,
            _ => 0
        };
    }

    private static uint GetCurrencyNumberFormatId(
        Models.Column column,
        NumberingFormats numberingFormats,
        Dictionary<string, uint> customNumberFormatIds)
    {
        if (string.IsNullOrWhiteSpace(column.CurrencySymbol))
        {
            return GetDecimalPlacesNumberFormatId(column.DecimalPlaces, 4, "#,##0", string.Empty, numberingFormats, customNumberFormatIds);
        }

        ValidateDecimalPlaces(column.DecimalPlaces);
        var escapedSymbol = column.CurrencySymbol.Replace("\"", "\\\"", StringComparison.Ordinal);
        var formatCode = $"\"{escapedSymbol}\"{BuildNumberFormatCode("#,##0", column.DecimalPlaces, string.Empty)}";
        return AddCustomNumberFormat(formatCode, numberingFormats, customNumberFormatIds);
    }

    private static uint GetDecimalPlacesNumberFormatId(
        int decimalPlaces,
        uint defaultNumberFormatId,
        string wholeNumberFormat,
        string suffix,
        NumberingFormats numberingFormats,
        Dictionary<string, uint> customNumberFormatIds)
    {
        ValidateDecimalPlaces(decimalPlaces);
        if (decimalPlaces == DefaultDecimalPlaces)
        {
            return defaultNumberFormatId;
        }

        return AddCustomNumberFormat(
            BuildNumberFormatCode(wholeNumberFormat, decimalPlaces, suffix),
            numberingFormats,
            customNumberFormatIds);
    }

    private static string BuildNumberFormatCode(string wholeNumberFormat, int decimalPlaces, string suffix)
    {
        return decimalPlaces == 0
            ? $"{wholeNumberFormat}{suffix}"
            : $"{wholeNumberFormat}.{new string('0', decimalPlaces)}{suffix}";
    }

    private static uint AddCustomNumberFormat(
        string formatCode,
        NumberingFormats numberingFormats,
        Dictionary<string, uint> customNumberFormatIds)
    {
        if (customNumberFormatIds.TryGetValue(formatCode, out var numberFormatId))
        {
            return numberFormatId;
        }

        numberFormatId = FirstCustomNumberFormatId + (uint)customNumberFormatIds.Count;
        numberingFormats.AppendChild(new NumberingFormat
        {
            NumberFormatId = numberFormatId,
            FormatCode = formatCode
        });
        customNumberFormatIds.Add(formatCode, numberFormatId);

        return numberFormatId;
    }

    private static void ValidateDecimalPlaces(int decimalPlaces)
    {
        if (decimalPlaces is < 0 or > MaximumDecimalPlaces)
        {
            throw new ArgumentOutOfRangeException(
                nameof(decimalPlaces),
                decimalPlaces,
                $"Decimal places must be between 0 and {MaximumDecimalPlaces}.");
        }
    }
}
