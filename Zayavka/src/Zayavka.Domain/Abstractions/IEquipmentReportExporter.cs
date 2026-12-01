namespace Zayavka.Domain.Abstractions;

/// <summary>
/// Экспортёр отчёта «Оборудование по цеху» в файл (Excel или Word).
/// </summary>
public interface IEquipmentReportExporter
{
    /// <summary>Может ли экспортёр сохранять файл с указанным путём (по расширению).</summary>
    bool CanExport(string filePath);

    /// <summary>Сохраняет отчёт в файл по указанному пути.</summary>
    void Export(string filePath, EquipmentReport report);
}
