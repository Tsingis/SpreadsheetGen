using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using NUnit.Framework;
using SpreadsheetGen.Enums;
using SpreadsheetGen.Models;

namespace SpreadsheetGen.Tests;

[NonParallelizable]
public class PackageContentTests
{
    private static TestPackageFixture _fixture => PackageSetUpFixture.Fixture;

    [Test]
    public void Package_WithData_Contains_ExpectedFiles()
    {
        using var archive = ZipFile.OpenRead(_fixture.ContentFilePath);
        var files = archive.Entries.Select(x => x.FullName).ToHashSet();

        string[] expectedFiles =
        [
            "[Content_Types].xml",
            "_rels/.rels",
            "xl/workbook.xml",
            "xl/styles.xml",
            "xl/sharedStrings.xml",
            "xl/tables/table1.xml",
            "xl/worksheets/sheet1.xml",
            "xl/_rels/workbook.xml.rels",
        ];

        Assert.That(expectedFiles.All(files.Contains));
    }

    [Test]
    public async Task Package_WithData_Contains_SharedStringData()
    {
        await using var archive = await ZipFile.OpenReadAsync(_fixture.ContentFilePath, TestContext.CurrentContext.CancellationToken);
        var sharedStringsEntry = archive.Entries
            .FirstOrDefault(x => x.FullName.Equals("xl/sharedStrings.xml", StringComparison.Ordinal));
        if (sharedStringsEntry != null)
        {
            using var sr = new StreamReader(await sharedStringsEntry.OpenAsync(TestContext.CurrentContext.CancellationToken));
            var sharedXml = await sr.ReadToEndAsync(TestContext.CurrentContext.CancellationToken);

            Assert.That(sharedXml, Does.Contain("<x:si>"));
        }
    }

    [Test]
    public async Task Package_WithData_Contains_SheetData()
    {
        await using var archive = await ZipFile.OpenReadAsync(_fixture.ContentFilePath, TestContext.CurrentContext.CancellationToken);
        var firstSheetEntry = archive.Entries
            .FirstOrDefault(x => x.FullName.StartsWith("xl/worksheets/sheet", StringComparison.InvariantCulture));
        using var sr = new StreamReader(await firstSheetEntry.OpenAsync(TestContext.CurrentContext.CancellationToken));
        var xmlContent = await sr.ReadToEndAsync(TestContext.CurrentContext.CancellationToken);

        Assert.That(xmlContent, Does.Contain("<x:sheetData>"));
    }

    [Test]
    public async Task Package_NoData_Contains_ExpectedFiles()
    {
        await using var archive = await ZipFile.OpenReadAsync(_fixture.NoContentFilePath, TestContext.CurrentContext.CancellationToken);
        var files = archive.Entries.Select(x => x.FullName).ToHashSet();

        string[] expectedFiles =
        [
            "[Content_Types].xml",
            "_rels/.rels",
            "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels",
        ];

        Assert.That(expectedFiles.All(files.Contains));
    }

    [Test]
    public async Task Package_NoData_Contains_NoSheetData()
    {
        await using var archive = await ZipFile.OpenReadAsync(_fixture.NoContentFilePath, TestContext.CurrentContext.CancellationToken);
        var firstSheetEntry = archive.Entries
            .FirstOrDefault(x => x.FullName.StartsWith("xl/worksheets/sheet", StringComparison.InvariantCulture));
        using var sr = new StreamReader(await firstSheetEntry.OpenAsync(TestContext.CurrentContext.CancellationToken));
        var xmlContent = await sr.ReadToEndAsync();

        Assert.That(xmlContent, Does.Not.Contain("<x:sheetData>"));
    }

    [TestCase(true)]
    [TestCase(false)]
    public void GeneratedSpreadsheet_ShouldBeValidOpenXml(bool hasContent)
    {
        using var stream = File.OpenRead(hasContent ? _fixture.ContentFilePath : _fixture.NoContentFilePath);
        using var document = SpreadsheetDocument.Open(stream, isEditable: false);

        var errors = new OpenXmlValidator().Validate(document).ToList();

        Assert.That(errors, Is.Empty, string.Join(Environment.NewLine, errors.Select(error => error.Description)));
    }
}

[SetUpFixture]
[NonParallelizable]
public class PackageSetUpFixture
{
    public static TestPackageFixture Fixture { get; private set; }

    [OneTimeSetUp]
    public void GlobalSetUp()
    {
        Fixture = new TestPackageFixture();
    }

    [OneTimeTearDown]
    public void GlobalTearDown()
    {
        Fixture.Dispose();
    }
}

public class TestPackageFixture : IDisposable
{
    public string ContentFilePath { get; }
    public string NoContentFilePath { get; }

    private bool _disposed;

    public TestPackageFixture()
    {
        ContentFilePath = Path.GetFullPath($"test_has_content_{Guid.NewGuid()}.xlsx");
        NoContentFilePath = Path.GetFullPath($"test_no_content_{Guid.NewGuid()}.xlsx");

        List<Column> columns =
        [
            new() { Name = "Text", Type = ColumnType.Text, TotalType = TotalType.Count },
            new() { Name = "Integer", Type = ColumnType.Integer, TotalType = TotalType.Sum },
            new() { Name = "Decimal", Type = ColumnType.Decimal, TotalType = TotalType.Average },
            new() { Name = "Currency", Type = ColumnType.Currency, CurrencySymbol = "€", TotalType = TotalType.Sum },
            new() { Name = "Date", Type = ColumnType.Date },
            new() { Name = "Boolean", Type = ColumnType.Boolean },
            new() { Name = "Percentage", Type = ColumnType.Percentage, TotalType = TotalType.Average },
            new() { Name = "DateTime", Type = ColumnType.DateTime },
            new() { Name = "Time", Type = ColumnType.Time },
        ];

        List<object[]> rows =
        [
            [
                "John Doe",
                1,
                50_000.01m,
                123.45m,
                new DateTime(2020, 1, 15, 0, 0, 0, DateTimeKind.Utc),
                true,
                1.2345m,
                new DateTime(2020, 12, 24, 23, 59, 59,
                DateTimeKind.Utc),
                new TimeOnly(12, 15, 22)
            ],
            [
                "Jane 'Very Long Name' Smith",
                2,
                60_500.50m,
                456.78m,
                new DateTime(2021, 5, 10, 0, 5, 0, DateTimeKind.Utc),
                false,
                0.25m,
                new DateTime(2020, 12, 24, 23, 59, 59, DateTimeKind.Utc),
                new TimeOnly(15, 44, 0, 123)
            ],
        ];

        var contentData = new WorksheetData()
        {
            Columns = columns,
            Rows = rows
        };

        var noContentData = new WorksheetData();

        File.WriteAllBytes(ContentFilePath, contentData.ToByteArray().GetAwaiter().GetResult());
        File.WriteAllBytes(NoContentFilePath, noContentData.ToByteArray().GetAwaiter().GetResult());
    }

    protected virtual void Dispose(bool disposing)
    {
        if (!_disposed)
        {
            if (disposing)
            {
                File.Delete(ContentFilePath);
                File.Delete(NoContentFilePath);
            }
            _disposed = true;
        }
    }

    public void Dispose()
    {
        Dispose(true);
        GC.SuppressFinalize(this);
    }
}
