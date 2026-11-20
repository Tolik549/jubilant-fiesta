using System.Globalization;
using Zayavka.Domain;
using Zayavka.Domain.Abstractions;

namespace Zayavka.Infrastructure.Excel;

/// <summary>
/// Сервис журнала местных заявок в формате Excel (первый лист книги).
/// Импортирует открытые заявки, закрывает и продлевает их, записывая изменения
/// «точечно» в нужные ячейки через живой Excel (COM): оформление файла и остальные
/// ячейки не затрагиваются, резервные копии не создаются. В многопользовательском
/// режиме Excel сам предупреждает об одновременном заполнении файла и предлагает
/// сохранить значения одного из пользователей.
/// </summary>
public sealed class ExcelJournalService : IRequestJournalService
{
    // Столбцы журнала (0-based индексы — как в исходном проекте; в ячейки +1).
    private const int ColNumber = 0;        // A  Номер заявки
    private const int ColDate = 1;          // B  Дата подачи
    private const int ColWorkshop = 3;      // D  Цех
    private const int ColPrefix = 4;        // E  Префикс
    private const int ColName = 5;          // F  Сокращённое диспетчерское наименование
    private const int ColEquipment = 6;     // G  Номер оборудования
    private const int ColVolume = 10;       // K  Объём работ
    private const int ColStartDate = 11;    // L  Дата начала
    private const int ColStartTime = 12;    // M  Время начала
    private const int ColEndDate = 13;      // N  Дата окончания
    private const int ColEndTime = 14;      // O  Время окончания
    private const int ColEmergency = 15;    // P  Аварийная готовность
    private const int ColActualDate = 20;   // U  Дата фактического окончания
    private const int ColActualTime = 21;   // V  Время фактического окончания
    private const int ColPermission = 22;   // W  Разрешение начальника цеха
    private const int ColComment = 23;      // X  Комментарий к разрешению
    private const int ColReserveDate = 24;  // Y  Дата ввода в резерв
    private const int ColReserveTime = 25;  // Z  Время ввода в резерв

    private readonly IAppConfig _config;
    private readonly IExcelWorkbookFactory _workbookFactory;
    private readonly Func<DateTime> _now;

    public ExcelJournalService(
        IAppConfig config,
        IExcelWorkbookFactory? workbookFactory = null,
        Func<DateTime>? nowProvider = null)
    {
        _config = config ?? throw new ArgumentNullException(nameof(config));
        _workbookFactory = workbookFactory ?? CreateDefaultFactory();
        _now = nowProvider ?? (() => DateTime.Now);
    }

    /// <summary>
    /// По умолчанию — живой Excel (COM, только Windows); на других ОС (тесты,
    /// запуск без Excel) — ClosedXML-реализация.
    /// </summary>
    private static IExcelWorkbookFactory CreateDefaultFactory() =>
        OperatingSystem.IsWindows()
            ? new ComExcelWorkbookFactory()
            : new ClosedXmlWorkbookFactory();

    public string JournalPath
    {
        get => _config.JournalPath;
        set => _config.SetJournalPath(value);
    }

    public IReadOnlyList<RequestRecord> ImportOpenRequests()
    {
        var result = new List<RequestRecord>();
        var path = JournalPath;

        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            return result;
        }

        using var wb = _workbookFactory.Open(path);
        var sheet = GetJournalSheet(wb);
        if (sheet < 0)
        {
            return result;
        }

        var lastRow = wb.LastRowUsed(sheet);

        // Строка 1 — заголовок, данные начинаются со строки 2.
        for (var row = 2; row <= lastRow; row++)
        {
            var permission = wb.ReadText(sheet, row, ColPermission + 1);
            var comment = wb.ReadText(sheet, row, ColComment + 1);

            // Открытая заявка — разрешение и комментарий пусты.
            if (permission.Length != 0 || comment.Length != 0)
            {
                continue;
            }

            var record = ReadRequestRow(wb, sheet, row);

            if (record.Number.Length == 0 && record.Name.Length == 0 &&
                record.Equipment.Length == 0 && record.Volume.Length == 0)
            {
                continue;
            }

            result.Add(record);
        }

        return result;
    }

    public RequestRecord? ReadRequest(int sourceRow)
    {
        var path = JournalPath;
        if (string.IsNullOrEmpty(path) || !File.Exists(path) || sourceRow < 2)
        {
            return null;
        }

        using var wb = _workbookFactory.Open(path);
        var sheet = GetJournalSheet(wb);
        if (sheet < 0)
        {
            return null;
        }

        var lastRow = wb.LastRowUsed(sheet);
        return sourceRow > lastRow ? null : ReadRequestRow(wb, sheet, sourceRow);
    }

    public void CloseRequest(RequestRecord request)
    {
        ArgumentNullException.ThrowIfNull(request);
        EnsureJournalExists();

        using var wb = _workbookFactory.Open(JournalPath);
        var sheet = GetJournalSheet(wb);
        if (sheet < 0)
        {
            throw new InvalidOperationException("В журнале нет листов.");
        }

        var row = request.SourceRow;

        var reserveDate = wb.ReadText(sheet, row, ColReserveDate + 1);
        var reserveTime = wb.ReadTime(sheet, row, ColReserveTime + 1);

        // Дата/время фактического окончания: из резерва, иначе — текущие.
        var actualDate = reserveDate.Length > 0
            ? reserveDate
            : _now().ToString("dd.MM.yy", CultureInfo.InvariantCulture);
        var actualTime = reserveTime.Length > 0
            ? reserveTime
            : _now().ToString("HH:mm", CultureInfo.InvariantCulture);

        SetText(wb, sheet, row, ColActualDate, actualDate);
        SetTimeText(wb, sheet, row, ColActualTime, actualTime);
        SetText(wb, sheet, row, ColPermission, "Разрешено");

        // Сохранение выполняет Excel — появляются его диалоги о занятом файле
        // и об одновременном заполнении (если файл открыт другим пользователем).
        wb.Save();
    }

    public string ExtendRequest(RequestRecord request, string newEndDate)
    {
        ArgumentNullException.ThrowIfNull(request);
        ArgumentException.ThrowIfNullOrWhiteSpace(newEndDate);
        EnsureJournalExists();

        using var wb = _workbookFactory.Open(JournalPath);
        var sheet = GetJournalSheet(wb);
        if (sheet < 0)
        {
            throw new InvalidOperationException("В журнале нет листов.");
        }

        var sourceRow = request.SourceRow;
        var lastRow = FindLastRowWithData(wb, sheet, ColNumber);
        var newNumber = GetNextRequestNumber(wb, sheet, lastRow);
        var newRow = lastRow + 1;

        var cleanVolume = CleanVolume(request.Volume);

        SetText(wb, sheet, newRow, ColNumber, newNumber);
        SetText(wb, sheet, newRow, ColDate, _now().ToString("dd.MM.yy", CultureInfo.InvariantCulture));
        SetText(wb, sheet, newRow, ColWorkshop, wb.ReadText(sheet, sourceRow, ColWorkshop + 1));
        SetText(wb, sheet, newRow, ColPrefix, wb.ReadText(sheet, sourceRow, ColPrefix + 1));
        SetText(wb, sheet, newRow, ColName, wb.ReadText(sheet, sourceRow, ColName + 1));
        SetText(wb, sheet, newRow, ColEquipment, wb.ReadText(sheet, sourceRow, ColEquipment + 1));
        SetText(wb, sheet, newRow, ColVolume, cleanVolume + " (Продление заявки №" + request.Number + ")");
        SetText(wb, sheet, newRow, ColStartDate, wb.ReadText(sheet, sourceRow, ColEndDate + 1));
        SetTimeText(wb, sheet, newRow, ColStartTime, wb.ReadTime(sheet, sourceRow, ColEndTime + 1));
        SetText(wb, sheet, newRow, ColEndDate, newEndDate);
        SetTimeText(wb, sheet, newRow, ColEndTime, "17:00");
        SetText(wb, sheet, newRow, ColEmergency, "СЗ");
        SetText(wb, sheet, sourceRow, ColComment, "Заявка продлена. См. заявку №" + newNumber);

        wb.Save();
        return newNumber;
    }

    private static RequestRecord ReadRequestRow(IExcelWorkbook wb, int sheet, int row)
    {
        var permission = wb.ReadText(sheet, row, ColPermission + 1);
        var comment = wb.ReadText(sheet, row, ColComment + 1);

        return new RequestRecord
        {
            Number = wb.ReadText(sheet, row, ColNumber + 1),
            DateStr = wb.ReadText(sheet, row, ColDate + 1),
            StartDate = wb.ReadText(sheet, row, ColStartDate + 1),
            StartTime = wb.ReadTime(sheet, row, ColStartTime + 1),
            Workshop = wb.ReadText(sheet, row, ColWorkshop + 1),
            Prefix = wb.ReadText(sheet, row, ColPrefix + 1),
            Name = wb.ReadText(sheet, row, ColName + 1),
            Equipment = wb.ReadText(sheet, row, ColEquipment + 1),
            Volume = wb.ReadText(sheet, row, ColVolume + 1),
            EndDate = wb.ReadText(sheet, row, ColEndDate + 1),
            EndTime = wb.ReadTime(sheet, row, ColEndTime + 1),
            ActualDate = wb.ReadText(sheet, row, ColActualDate + 1),
            ActualTime = wb.ReadTime(sheet, row, ColActualTime + 1),
            Status = permission.Length == 0 && comment.Length == 0 ? "ОТКРЫТА" : "ЗАКРЫТА",
            ReserveDate = wb.ReadText(sheet, row, ColReserveDate + 1),
            ReserveTime = wb.ReadTime(sheet, row, ColReserveTime + 1),
            SourceRow = row,
        };
    }

    /// <summary>Журнал — первый лист книги; индекс 1, либо -1 если листов нет.</summary>
    private static int GetJournalSheet(IExcelWorkbook wb) =>
        wb.SheetCount > 0 ? 1 : -1;

    private static void SetText(IExcelWorkbook wb, int sheet, int row, int column, string? value) =>
        wb.WriteText(sheet, row, column + 1, value ?? string.Empty);

    private static void SetTimeText(IExcelWorkbook wb, int sheet, int row, int column, string? value) =>
        SetText(wb, sheet, row, column, ExcelCellReader.NormalizeTime(value));

    private void EnsureJournalExists()
    {
        var path = JournalPath;
        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            throw new FileNotFoundException(
                "Файл журнала заявок не найден. Сначала выберите файл журнала.",
                path);
        }
    }

    private static int FindLastRowWithData(IExcelWorkbook wb, int sheet, int column)
    {
        var last = wb.LastRowUsed(sheet);
        for (var row = last; row >= 2; row--)
        {
            if (wb.ReadText(sheet, row, column + 1).Length != 0)
            {
                return row;
            }
        }

        return 0;
    }

    private static string GetNextRequestNumber(IExcelWorkbook wb, int sheet, int lastRow)
    {
        if (lastRow == 0)
        {
            return "1";
        }

        var text = wb.ReadText(sheet, lastRow, ColNumber + 1);
        return int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number)
            ? (number + 1).ToString(CultureInfo.InvariantCulture)
            : "1";
    }

    /// <summary>Удаляет из объёма работ пометки о предыдущих продлениях.</summary>
    private static string CleanVolume(string? volume)
    {
        var text = volume ?? string.Empty;
        const string marker = " (Продление заявки №";

        while (true)
        {
            var start = text.IndexOf(marker, StringComparison.Ordinal);
            if (start < 0)
            {
                break;
            }

            var end = text.IndexOf(')', start);
            if (end < 0)
            {
                break;
            }

            text = text.Remove(start, end - start + 1);
        }

        return text.Trim();
    }
}
