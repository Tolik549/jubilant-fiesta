using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Zayavka.Domain;
using Zayavka.Infrastructure.Export;

namespace Zayavka.Tests;

/// <summary>
/// Тесты отчёта «Оборудование по цеху»: построение списка оборудования
/// из заявок и экспорт в файлы Excel (.xlsx) и Word (.docx).
/// </summary>
public sealed class EquipmentReportTests : IDisposable
{
    private readonly string _dir;

    public EquipmentReportTests()
    {
        _dir = Path.Combine(Path.GetTempPath(), "zayavka_report_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_dir);
    }

    public void Dispose()
    {
        try
        {
            Directory.Delete(_dir, recursive: true);
        }
        catch
        {
            // Игнорируем проблемы очистки временных файлов.
        }
    }

    private static RequestRecord Request(string workshop, string prefix, string name, string number) =>
        new()
        {
            Number = Guid.NewGuid().ToString("N"),
            Workshop = workshop,
            Prefix = prefix,
            Name = name,
            Equipment = number,
            Volume = "Ремонтные работы",
        };

    [Fact]
    public void Build_GroupsByWorkshopAndDescriptorAndCountsRequests()
    {
        var requests = new List<RequestRecord>
        {
            Request("КТЦ", "1", "КЭН", "3"),
            Request("КТЦ", "1", "КЭН", "3"),
            Request("КТЦ", "2", "НАС", "1"),
            Request("ЭУ", "1", "КЭН", "3"),
        };

        var report = EquipmentReport.Build(requests, workshop: null);

        Assert.Equal("Все цеха", report.Workshop);
        Assert.Equal(3, report.Rows.Count);

        var kenKtc = report.Rows.Single(r => r.Workshop == "КТЦ" && r.Descriptor == "1КЭН-3");
        Assert.Equal(2, kenKtc.RequestCount);
        Assert.Equal("1", kenKtc.Prefix);
        Assert.Equal("КЭН", kenKtc.Name);
        Assert.Equal("3", kenKtc.Number);

        var nas = report.Rows.Single(r => r.Descriptor == "2НАС-1");
        Assert.Equal("КТЦ", nas.Workshop);
        Assert.Equal(1, nas.RequestCount);

        var kenEu = report.Rows.Single(r => r.Workshop == "ЭУ");
        Assert.Equal("1КЭН-3", kenEu.Descriptor);
        Assert.Equal(1, kenEu.RequestCount);
    }

    [Fact]
    public void Build_FiltersByWorkshopCaseInsensitive()
    {
        var requests = new List<RequestRecord>
        {
            Request("КТЦ", "1", "КЭН", "3"),
            Request("эу", "1", "КЭН", "3"),
        };

        var report = EquipmentReport.Build(requests, "ЭУ");

        Assert.Equal("ЭУ", report.Workshop);
        var row = Assert.Single(report.Rows);
        Assert.Equal("эу", row.Workshop);
        Assert.Equal(1, row.RequestCount);
    }

    [Fact]
    public void Build_SkipsRequestsWithoutAnyEquipmentData()
    {
        var requests = new List<RequestRecord>
        {
            Request("КТЦ", string.Empty, string.Empty, string.Empty),
            Request("КТЦ", " ", " ", " "),
        };

        var report = EquipmentReport.Build(requests, workshop: null);

        Assert.Empty(report.Rows);
    }

    [Fact]
    public void ExcelExporter_WritesHeaderAndRows()
    {
        var exporter = new ExcelEquipmentReportExporter();
        var report = EquipmentReport.Build(
            new[]
            {
                Request("КТЦ", "1", "КЭН", "3"),
                Request("КТЦ", "1", "КЭН", "3"),
                Request("КТЦ", "2", "НАС", "1"),
            },
            "КТЦ");

        Assert.True(exporter.CanExport("отчёт.xlsx"));
        Assert.False(exporter.CanExport("отчёт.docx"));

        var path = Path.Combine(_dir, "отчёт.xlsx");
        exporter.Export(path, report);

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheet("Оборудование");

        Assert.Equal("№", sheet.Cell(1, 1).GetString());
        Assert.Equal("Оборудование", sheet.Cell(1, 2).GetString());
        Assert.Equal("Цех", sheet.Cell(1, 6).GetString());
        Assert.Equal("Кол-во заявок", sheet.Cell(1, 7).GetString());

        // Строки отсортированы по обозначению: 1КЭН-3 раньше 2НАС-1.
        Assert.Equal("1КЭН-3", sheet.Cell(2, 2).GetString());
        Assert.Equal("2", sheet.Cell(2, 7).GetString());
        Assert.Equal("2НАС-1", sheet.Cell(3, 2).GetString());
        Assert.Equal("1", sheet.Cell(3, 7).GetString());
    }

    [Fact]
    public void WordExporter_CreatesDocumentWithTable()
    {
        var exporter = new WordEquipmentReportExporter();
        var report = EquipmentReport.Build(
            new[]
            {
                Request("КТЦ", "1", "КЭН", "3"),
                Request("КТЦ", "2", "НАС", "1"),
            },
            "КТЦ");

        Assert.True(exporter.CanExport("отчёт.docx"));
        Assert.False(exporter.CanExport("отчёт.xlsx"));

        var path = Path.Combine(_dir, "отчёт.docx");
        exporter.Export(path, report);

        Assert.True(File.Exists(path));
        Assert.True(new FileInfo(path).Length > 0);

        using var document = WordprocessingDocument.Open(path, false);
        var body = document.MainDocumentPart!.Document.Body!;

        // Файл должен быть валидным по схеме OOXML (порядок элементов и т. п.).
        var validationErrors = new OpenXmlValidator().Validate(document).ToList();
        Assert.True(
            validationErrors.Count == 0,
            string.Join("; ", validationErrors.Select(e => e.Description)));

        var tables = body.Descendants<Table>().ToList();
        Assert.Single(tables);

        var texts = body.Descendants<Text>().Select(t => t.Text).ToList();
        Assert.Contains("Оборудование по цеху: КТЦ", texts);
        Assert.Contains("Оборудование", texts);
        Assert.Contains("Кол-во заявок", texts);
        Assert.Contains("1КЭН-3", texts);
        Assert.Contains("2НАС-1", texts);
    }
}
