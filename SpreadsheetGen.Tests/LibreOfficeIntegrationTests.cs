using System.ComponentModel;
using System.Diagnostics;
using NUnit.Framework;
using SpreadsheetGen.Enums;
using SpreadsheetGen.Models;

namespace SpreadsheetGen.Tests;

[NUnit.Framework.Category("LibreOffice")]
public class LibreOfficeIntegrationTests
{
    [Test]
    public async Task GeneratedWorkbook_CanBeOpenedAndRenderedByLibreOffice()
    {
        var tempDirectory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        var configuredOutputDirectory = Environment.GetEnvironmentVariable("LIBREOFFICE_OUTPUT_DIR");
        var frameworkName = $"net{Environment.Version.Major}";
        var outputDirectory = string.IsNullOrWhiteSpace(configuredOutputDirectory)
            ? Path.Combine(tempDirectory, "output")
            : Path.GetFullPath(configuredOutputDirectory);

        var profileDirectory = Path.Combine(tempDirectory, "lo-profile");
        Directory.CreateDirectory(outputDirectory);
        Directory.CreateDirectory(profileDirectory);

        try
        {
            var fileName = $"generated-{frameworkName}";
            var xlsxPath = Path.Combine(tempDirectory, $"{fileName}.xlsx");
            var data = new WorksheetData
            {
                Columns =
                [
                    new Column { Name = "Text", Type = ColumnType.Text },
                    new Column { Name = "Integer", Type = ColumnType.Integer },
                    new Column { Name = "Decimal", Type = ColumnType.Decimal },
                    new Column { Name = "Percentage", Type = ColumnType.Percentage },
                    new Column { Name = "DateTime", Type = ColumnType.DateTime },
                    new Column { Name = "Date", Type = ColumnType.Date },
                    new Column { Name = "Time", Type = ColumnType.Time },
                    new Column { Name = "Boolean", Type = ColumnType.Boolean },
                ],
                Rows =
                [
                    [
                        "Ada Lovelace",
                        42,
                        1234.56m,
                        0.125m,
                        new DateTime(2024, 2, 29, 13, 45, 0, DateTimeKind.Utc),
                        new DateOnly(2024, 2, 29),
                        new TimeOnly(9, 30, 15),
                        true
                    ],
                    [
                        "Grace Hopper",
                        -7,
                        -99.95m,
                        1m,
                        new DateTime(2025, 6, 1, 8, 15, 30, DateTimeKind.Utc),
                        new DateOnly(2025, 6, 1),
                        new TimeOnly(16, 5, 0),
                        false
                    ],
                ],
            };

            await File.WriteAllBytesAsync(xlsxPath, await data.ToByteArray());
            File.Copy(xlsxPath, Path.Combine(outputDirectory, $"{fileName}.xlsx"));

            var executable = Environment.GetEnvironmentVariable("LIBREOFFICE_PATH");
            if (string.IsNullOrWhiteSpace(executable))
            {
                Assert.Ignore("Set LIBREOFFICE_PATH to run the LibreOffice integration test.");
            }

            var startInfo = new ProcessStartInfo(executable)
            {
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
            };

            startInfo.ArgumentList.Add("--headless");
            startInfo.ArgumentList.Add("--convert-to");
            startInfo.ArgumentList.Add("pdf");
            startInfo.ArgumentList.Add("--outdir");
            startInfo.ArgumentList.Add(outputDirectory);
            startInfo.ArgumentList.Add(xlsxPath);
            startInfo.ArgumentList.Add($"-env:UserInstallation={new Uri(profileDirectory).AbsoluteUri}");

            using var process = StartLibreOffice(startInfo);

            var outputTask = process.StandardOutput.ReadToEndAsync();
            var errorTask = process.StandardError.ReadToEndAsync();
            using var timeout = new CancellationTokenSource();

            try
            {
                await process.WaitForExitAsync(timeout.Token);
            }
            catch (OperationCanceledException)
            {
                process.Kill(entireProcessTree: true);
                await process.WaitForExitAsync();
                Assert.Fail("LibreOffice did not finish operation");
            }

            var output = await outputTask;
            var error = await errorTask;
            var pdfPath = Path.Combine(outputDirectory, $"{fileName}.pdf");

            using (Assert.EnterMultipleScope())
            {
                Assert.That(
                            process.ExitCode,
                            Is.Zero,
                            $"LibreOffice failed.{Environment.NewLine}{output}{Environment.NewLine}{error}");
                Assert.That(File.Exists(pdfPath), Is.True, "LibreOffice did not create a PDF.");
                Assert.That(new FileInfo(pdfPath).Length, Is.GreaterThan(0));
            }
        }
        finally
        {
            Directory.Delete(tempDirectory, recursive: true);
        }
    }

    private static Process StartLibreOffice(ProcessStartInfo startInfo)
    {
        try
        {
            return Process.Start(startInfo)
                ?? throw new InvalidOperationException("Could not start LibreOffice.");
        }
        catch (Win32Exception exception)
        {
            Assert.Ignore($"LibreOffice is not installed or not on PATH: {exception.Message}");
            throw;
        }
    }
}
