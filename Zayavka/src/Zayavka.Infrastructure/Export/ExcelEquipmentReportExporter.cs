using ClosedXML.Excel;
using Zayavka.Domain;
using Zayavka.Domain.Abstractions;

namespace Zayavka.Infrastructure.Export;

/// <summary>
/// Сохраняет отчёт «Оборудование по цеху» в файл Excel (.xlsx) через ClosedXML.
/// Файл создаётся заново, Microsoft Excel для этого не требуется.
/// </summary>
public sealed class ExcelEquipmentReportExporter : IEquipmentReportExporter
{
    private static readonly string[] Headers =
        { "№", "Оборудование", "Префикс", "Наименование", "Номер", "Цех", "Кол-во заявок" };

    public bool CanExport(string filePath) =>
        filePath.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase);

    public void Export(string filePath, EquipmentReport report)
    {
        if (report is null)
        {
            throw new ArgumentNullException(nameof(report));
        }

        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Оборудование");

        for (var column = 0; column < Headers.Length; column++)
        {
            var cell = sheet.Cell(1, column + 1);
            cell.Value = Headers[column];
            cell.Style.Font.Bold = true;
        }

        var row = 2;
        var index = 1;
        foreach (var item in report.Rows)
        {
            sheet.Cell(row, 1).Value = index;
            sheet.Cell(row, 2).Value = item.Descriptor;
            sheet.Cell(row, 3).Value = item.Prefix;
            sheet.Cell(row, 4).Value = item.Name;
            sheet.Cell(row, 5).Value = item.Number;
            sheet.Cell(row, 6).Value = item.Workshop;
            sheet.Cell(row, 7).Value = item.RequestCount;
            row++;
            index++;
        }

        sheet.Columns().AdjustToContents();

        workbook.SaveAs(filePath);
    }
}
