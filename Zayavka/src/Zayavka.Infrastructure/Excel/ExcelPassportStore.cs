using System.Globalization;
using ClosedXML.Excel;
using Zayavka.Domain;
using Zayavka.Domain.Abstractions;

namespace Zayavka.Infrastructure.Excel;

/// <summary>
/// Хранилище паспорта оборудования в формате Excel (.xlsx/.xlsm).
/// Запись («добавить работу», «создать паспорт») выполняется «точечно» через
/// живой Excel (COM): меняются только нужные ячейки, оформление файла и остальные
/// ячейки не затрагиваются, резервные копии не создаются. Чтение — ClosedXML
/// (быстрый просмотр, файл при этом не изменяется).
/// </summary>
/// <remarks>
/// Соответствие столбцов (Excel, 1-based):
/// 1 = дата; 2 = Наработка, ч.; 3 = наименование работ;
/// 4 = МТР, расходники; 5 = ед.изм.; 6 = кол-во; 7 = ссылка на доки;
/// 8 = Начало работ; 9 = Окончание работ; 10 = № заявки.
/// Новые столбцы 8–10 дописываются автоматически (миграция старых паспортов).
/// </remarks>
public sealed class ExcelPassportStore : IPassportStore
{
    /// <summary>Имя листа паспорта.</summary>
    public const string SheetName = "паспорт";

    private const int DateColumn = 1;
    private const int WorkColumn = 3;
    private const int WorkStartColumn = 8;  // H
    private const int WorkEndColumn = 9;    // I
    private const int RequestColumn = 10;   // J

    private static readonly string[] Header =
    {
        "дата",
        "Наработка, ч.",
        "наименование работ",
        "МТР, расходники",
        "ед.изм.",
        "кол-во",
        "ссылка на доки",
        "Начало работ",
        "Окончание работ",
        "№ заявки",
    };

    private static readonly string[] SupportedExtensions = { ".xlsx", ".xlsm" };

    private readonly IExcelWorkbookFactory _workbookFactory;

    public ExcelPassportStore(IExcelWorkbookFactory? workbookFactory = null)
    {
        _workbookFactory = workbookFactory ?? CreateDefaultFactory();
    }

    /// <summary>
    /// По умолчанию — живой Excel (COM, только Windows); на других ОС (тесты,
    /// запуск без Excel) — ClosedXML-реализация.
    /// </summary>
    private static IExcelWorkbookFactory CreateDefaultFactory() =>
        OperatingSystem.IsWindows()
            ? new ComExcelWorkbookFactory()
            : new ClosedXmlWorkbookFactory();

    public bool CanHandle(string filePath)
    {
        var ext = Path.GetExtension(filePath);
        return SupportedExtensions.Contains(ext, StringComparer.OrdinalIgnoreCase);
    }

    public IReadOnlyList<PassportWorkEntry> ReadWorkEntries(string filePath)
    {
        var result = new List<PassportWorkEntry>();

        using var workbook = new XLWorkbook(filePath);
        var sheet = GetPassportSheet(workbook);
        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 0;

        for (var row = 2; row <= lastRow; row++)
        {
            var date = ReadCellText(sheet.Cell(row, DateColumn));
            var work = ReadCellText(sheet.Cell(row, WorkColumn));

            if (date.Length == 0 && work.Length == 0)
            {
                continue;
            }

            result.Add(new PassportWorkEntry
            {
                Date = date,
                WorkName = work,
                StartDate = ReadCellText(sheet.Cell(row, WorkStartColumn)),
                EndDate = ReadCellText(sheet.Cell(row, WorkEndColumn)),
                RequestNumber = ReadCellText(sheet.Cell(row, RequestColumn)),
            });
        }

        return result;
    }

    public void AddWorkEntry(string filePath, PassportWorkEntry entry)
    {
        ArgumentNullException.ThrowIfNull(entry);

        var exists = File.Exists(filePath);

        using var wb = exists ? _workbookFactory.Open(filePath) : _workbookFactory.Create();
        var sheet = GetPassportSheet(wb, isNew: !exists);
        EnsureHeader(wb, sheet);

        var targetRow = FindInsertRow(wb, sheet, entry.Date);
        var lastRow = LastDataRow(wb, sheet);

        // Дата записи в середине журнала: вставляем строку со сдвигом вниз,
        // чтобы сохранить хронологический порядок.
        if (targetRow <= lastRow)
        {
            wb.InsertRowsAbove(sheet, targetRow, 1);
        }

        WriteEntry(wb, sheet, targetRow, entry);

        if (exists)
        {
            wb.Save();
        }
        else
        {
            wb.SaveAs(filePath);
        }
    }

    public void CreateEmpty(string filePath, PassportWorkEntry startEntry)
    {
        ArgumentNullException.ThrowIfNull(startEntry);

        using var wb = _workbookFactory.Create();
        var sheet = GetPassportSheet(wb, isNew: true);
        WriteHeader(wb, sheet);
        WriteEntry(wb, sheet, 2, startEntry);

        wb.SaveAs(filePath);
    }

    private static void WriteEntry(IExcelWorkbook wb, int sheet, int row, PassportWorkEntry entry)
    {
        SetCell(wb, sheet, row, DateColumn, entry.Date);
        SetCell(wb, sheet, row, WorkColumn, entry.WorkName);
        SetCell(wb, sheet, row, WorkStartColumn, entry.StartDate);
        SetCell(wb, sheet, row, WorkEndColumn, entry.EndDate);
        SetCell(wb, sheet, row, RequestColumn, entry.RequestNumber);
    }

    private static void SetCell(IExcelWorkbook wb, int sheet, int row, int column, string? value)
    {
        if (string.IsNullOrEmpty(value))
        {
            return;
        }

        wb.WriteValue(sheet, row, column, value);
    }

    /// <summary>Определяет строку для вставки записи (хронологический порядок по дате).</summary>
    private static int FindInsertRow(IExcelWorkbook wb, int sheet, string dateText)
    {
        var lastRow = LastDataRow(wb, sheet);

        if (!TryParseDate(dateText, out var newDate))
        {
            return lastRow + 1; // дата не задана — в конец журнала
        }

        for (var row = 2; row <= lastRow; row++)
        {
            if (TryParseDate(wb.ReadText(sheet, row, DateColumn), out var existing) &&
                existing > newDate)
            {
                return row;
            }
        }

        return lastRow + 1;
    }

    /// <summary>Последняя строка журнала работ (заголовок — строка 1, пустой лист — 1).</summary>
    private static int LastDataRow(IExcelWorkbook wb, int sheet) =>
        Math.Max(1, wb.LastRowUsed(sheet));

    private static void EnsureHeader(IExcelWorkbook wb, int sheet)
    {
        if (wb.LastRowUsed(sheet) == 0)
        {
            WriteHeader(wb, sheet);
            return;
        }

        // Миграция старых паспортов: дописываем только ОТСУТСТВУЮЩИЕ названия
        // колонок (например, новые «Начало работ»/«Окончание работ»/«№ заявки»),
        // не затрагивая существующие данные и заголовки.
        for (var i = 0; i < Header.Length; i++)
        {
            if (wb.ReadText(sheet, 1, i + 1).Length == 0)
            {
                wb.WriteText(sheet, 1, i + 1, Header[i]);
                wb.SetBold(sheet, 1, i + 1, true);
            }
        }
    }

    private static void WriteHeader(IExcelWorkbook wb, int sheet)
    {
        for (var i = 0; i < Header.Length; i++)
        {
            wb.WriteText(sheet, 1, i + 1, Header[i]);
            wb.SetBold(sheet, 1, i + 1, true);
        }
    }

    /// <summary>
    /// Возвращает индекс листа «паспорт» (по имени, без учёта регистра);
    /// для новой книги переименовывает первый лист и убирает лишние листы;
    /// для существующего файла без листа «паспорт» использует первый лист.
    /// </summary>
    private static int GetPassportSheet(IExcelWorkbook wb, bool isNew)
    {
        var index = wb.FindSheetIndex(SheetName);
        if (index > 0)
        {
            return index;
        }

        if (wb.SheetCount == 0)
        {
            return wb.AddSheet(SheetName);
        }

        if (isNew)
        {
            wb.RenameSheet(1, SheetName);
            while (wb.SheetCount > 1)
            {
                wb.DeleteSheet(wb.SheetCount);
            }

            return 1;
        }

        return 1;
    }

    private static IXLWorksheet GetPassportSheet(XLWorkbook workbook)
    {
        if (workbook.Worksheets.Count == 0)
        {
            return workbook.AddWorksheet(SheetName);
        }

        return workbook.Worksheets.FirstOrDefault(
                   w => string.Equals(w.Name, SheetName, StringComparison.OrdinalIgnoreCase))
               ?? workbook.Worksheets.First();
    }

    private static bool TryParseDate(string value, out DateTime date) =>
        DateTime.TryParseExact(value, "dd.MM.yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out date);

    private static string ReadCellText(IXLCell cell)
    {
        if (cell.IsEmpty())
        {
            return string.Empty;
        }

        if (cell.DataType == XLDataType.DateTime)
        {
            return cell.GetDateTime().ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);
        }

        return cell.GetString().Trim();
    }
}
