using System.Globalization;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using Zayavka.Domain;
using Zayavka.Domain.Abstractions;
using Zayavka.Infrastructure.Logging;

namespace Zayavka.Infrastructure.Excel;

/// <summary>
/// Сервис журнала местных заявок в формате Excel (первый лист книги).
/// Импортирует открытые заявки, закрывает и продлевает их. Чтение (импорт,
/// актуальные данные заявки) выполняется одним блоком значений:
/// сначала быстрое чтение ClosedXML (без Excel), а если журнал открыт/занят
/// Excel'ем — через живой Excel (COM) одним запросом диапазона, поэтому импорт
/// не зависает на поячейных COM-вызовах и журнал открывается даже в
/// многопользовательском режиме. Запись изменений (закрытие/продление)
/// выполняется «точечно» в нужные ячейки через живой Excel (COM): оформление
/// файла и остальные ячейки не затрагиваются, резервные копии не создаются,
/// файл журнала не заменяется. В многопользовательском режиме при сохранении
/// Excel может спросить, чьи данные сохранить, — программа автоматически
/// соглашается.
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
    private readonly IAppLogger _logger;

    public ExcelJournalService(
        IAppConfig config,
        IExcelWorkbookFactory? workbookFactory = null,
        Func<DateTime>? nowProvider = null,
        IAppLogger? logger = null)
    {
        _config = config ?? throw new ArgumentNullException(nameof(config));
        _logger = logger ?? NullAppLogger.Instance;
        _workbookFactory = workbookFactory ?? CreateDefaultFactory(_logger);
        _now = nowProvider ?? (() => DateTime.Now);
    }

    /// <summary>
    /// По умолчанию — живой Excel (COM, только Windows); на других ОС (тесты,
    /// запуск без Excel) — ClosedXML-реализация.
    /// </summary>
    private static IExcelWorkbookFactory CreateDefaultFactory(IAppLogger logger) =>
        OperatingSystem.IsWindows()
            ? new ComExcelWorkbookFactory(logger)
            : new ClosedXmlWorkbookFactory();

    public string JournalPath
    {
        get => _config.JournalPath;
        set
        {
            _config.SetJournalPath(value);
            _logger.Info("Путь к журналу заявок: " + (value ?? string.Empty));
        }
    }

    /// <summary>Количество столбцов журнала (A..Z = 26).</summary>
    private const int MaxJournalColumn = 26;

    /// <summary>
    /// Читает журнал одним блоком (строки 1..lastRow, столбцы A..Z) как матрицу
    /// «сырых» значений ячеек. Сначала пробует быстрое чтение ClosedXML (без
    /// Excel); если файл занят Excel'ем (журнал открыт пользователем или другим
    /// процессом) — читает через живой Excel (COM) одним запросом диапазона:
    /// импорт не зависает и журнал открывается в многопользовательском режиме.
    /// </summary>
    private object?[,]? ReadJournalGrid(string path, out int lastRow)
    {
        if (TryReadJournalGridViaClosedXml(path, out var grid, out lastRow))
        {
            _logger.Debug("Журнал прочитан ClosedXML (без Excel): " + path);
            return grid;
        }

        _logger.Debug("ClosedXML прочитать не удалось (файл занят/открыт) — читаем через живой Excel (COM): " + path);
        return TryReadJournalGridViaCom(path, out lastRow);
    }

    private bool TryReadJournalGridViaClosedXml(string path, out object?[,]? grid, out int lastRow)
    {
        grid = null;
        lastRow = 0;

        try
        {
            using var wb = new ClosedXmlWorkbook(new XLWorkbook(path), path);
            var sheet = GetJournalSheet(wb);
            if (sheet < 0)
            {
                return false;
            }

            lastRow = wb.LastRowUsed(sheet);
            if (lastRow < 1)
            {
                return false;
            }

            grid = wb.ReadRangeValues(sheet, 1, 1, lastRow, MaxJournalColumn);
            return grid is not null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException)
        {
            // Файл занят/открыт в Excel (или в этот момент пишется) — читаем через
            // живой Excel.
            _logger.Debug($"ClosedXML: файл открыт/занят ({ex.GetType().Name}: {ex.Message}). Переходим к живому Excel.");
            return false;
        }
    }

    private object?[,]? TryReadJournalGridViaCom(string path, out int lastRow)
    {
        // Для чтения не требуется записываемая копия: используется уже открытая
        // книга (в т. ч. read-only) либо read-only копия, поэтому журнал читается
        // даже тогда, когда он открыт в Excel пользователя.
        try
        {
            using var wb = _workbookFactory.OpenReadOnly(path);
            var sheet = GetJournalSheet(wb);
            if (sheet < 0)
            {
                lastRow = 0;
                _logger.Debug("COM: в книге нет листов — журнал не прочитан.");
                return null;
            }

            lastRow = wb.LastRowUsed(sheet);
            if (lastRow < 1)
            {
                _logger.Debug("COM: лист пуст — журнал не прочитан.");
                return null;
            }

            return wb.ReadRangeValues(sheet, 1, 1, lastRow, MaxJournalColumn);
        }
        catch (Exception ex)
        {
            _logger.Error("Не удалось прочитать журнал через живой Excel (COM).", ex);
            throw;
        }
    }

    public IReadOnlyList<RequestRecord> ImportOpenRequests()
    {
        var result = new List<RequestRecord>();
        var path = JournalPath;
        _logger.Info("Импорт открытых заявок. Файл: " + (string.IsNullOrEmpty(path) ? "<не задан>" : path));

        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            _logger.Warn("Импорт открытых заявок: файл журнала не найден.");
            return result;
        }

        var grid = ReadJournalGrid(path, out var lastRow);
        if (grid is null)
        {
            _logger.Debug("Импорт открытых заявок: прочитать журнал не удалось (пусто/нет данных).");
            return result;
        }

        // Строка 1 — заголовок, данные начинаются со строки 2.
        for (var row = 2; row <= lastRow; row++)
        {
            var permission = ReadCellText(grid, row, ColPermission + 1);
            var comment = ReadCellText(grid, row, ColComment + 1);

            // Открытая заявка — разрешение и комментарий пусты.
            if (permission.Length != 0 || comment.Length != 0)
            {
                continue;
            }

            var record = ReadRequestRow(grid, row);

            if (record.Number.Length == 0 && record.Name.Length == 0 &&
                record.Equipment.Length == 0 && record.Volume.Length == 0)
            {
                continue;
            }

            result.Add(record);
        }

        _logger.Info($"Импортировано открытых заявок: {result.Count} (строк журнала до {lastRow}).");
        return result;
    }

    public IReadOnlyList<RequestRecord> ImportAllRequests()
    {
        var result = new List<RequestRecord>();
        var path = JournalPath;
        _logger.Info("Импорт всех заявок. Файл: " + (string.IsNullOrEmpty(path) ? "<не задан>" : path));

        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            _logger.Warn("Импорт всех заявок: файл журнала не найден.");
            return result;
        }

        var grid = ReadJournalGrid(path, out var lastRow);
        if (grid is null)
        {
            _logger.Debug("Импорт всех заявок: прочитать журнал не удалось (пусто/нет данных).");
            return result;
        }

        // Строка 1 — заголовок, данные начинаются со строки 2. Импортируются
        // все заявки (и открытые, и закрытые); статус заполняется в
        // ReadRequestRow.
        for (var row = 2; row <= lastRow; row++)
        {
            var record = ReadRequestRow(grid, row);

            if (record.Number.Length == 0 && record.Name.Length == 0 &&
                record.Equipment.Length == 0 && record.Volume.Length == 0)
            {
                continue;
            }

            result.Add(record);
        }

        _logger.Info($"Импортировано всех заявок: {result.Count} (строк журнала до {lastRow}).");
        return result;
    }

    public RequestRecord? ReadRequest(int sourceRow)
    {
        var path = JournalPath;
        if (string.IsNullOrEmpty(path) || !File.Exists(path) || sourceRow < 2)
        {
            _logger.Debug($"ReadRequest(sourceRow={sourceRow}): журнал не задан, файл не найден или строка недействительна.");
            return null;
        }

        var grid = ReadJournalGrid(path, out var lastRow);
        var result = grid is null || sourceRow > lastRow ? null : ReadRequestRow(grid, sourceRow);
        _logger.Debug($"ReadRequest(sourceRow={sourceRow}): заявка {(result is null ? "не найдена" : "прочитана")}.");
        return result;
    }

    public void CloseRequest(RequestRecord request, string? actualDate = null, string? actualTime = null)
    {
        ArgumentNullException.ThrowIfNull(request);
        _logger.Info($"Закрытие заявки №{request.Number} (строка {request.SourceRow}). Файл: {JournalPath}");
        EnsureJournalExists();

        using var wb = _workbookFactory.Open(JournalPath);
        var sheet = GetJournalSheet(wb);
        if (sheet < 0)
        {
            throw new InvalidOperationException("В журнале нет листов.");
        }

        EnsureWritable(wb);

        var row = request.SourceRow;

        var reserveDate = wb.ReadText(sheet, row, ColReserveDate + 1);
        var reserveTime = wb.ReadTime(sheet, row, ColReserveTime + 1);

        // Дата/время фактического окончания — с приоритетом как в VBA-макросе:
        // 1) дата/время ввода в резерв из журнала (Y/Z);
        // 2) дата/время, указанные пользователем (в макросе — колонки K/L
        //    рабочего листа «Импорт открытых заявок»);
        // 3) текущие дата и время.
        var actualDateValue = reserveDate.Length > 0
            ? reserveDate
            : !string.IsNullOrWhiteSpace(actualDate)
                ? NormalizeJournalDate(actualDate)
                : _now().ToString("dd.MM.yy", CultureInfo.InvariantCulture);

        var actualTimeValue = reserveTime.Length > 0
            ? reserveTime
            : !string.IsNullOrWhiteSpace(actualTime)
                ? ExcelCellReader.NormalizeTime(actualTime)
                : _now().ToString("HH:mm", CultureInfo.InvariantCulture);

        SetDateText(wb, sheet, row, ColActualDate, actualDateValue);
        SetTimeText(wb, sheet, row, ColActualTime, actualTimeValue);
        SetText(wb, sheet, row, ColPermission, "Разрешено");

        // Сохранение выполняет Excel — появляются его диалоги о занятом файле
        // и об одновременном заполнении (если файл открыт другим пользователем).
        wb.Save();
        _logger.Info($"Заявка №{request.Number} закрыта: строка {row}, дата {actualDateValue}, время {actualTimeValue}.");

    }

    public string ExtendRequest(RequestRecord request, string newEndDate)
    {
        ArgumentNullException.ThrowIfNull(request);
        ArgumentException.ThrowIfNullOrWhiteSpace(newEndDate);
        _logger.Info($"Продление заявки №{request.Number} (строка {request.SourceRow}). Новая дата окончания: {newEndDate}. Файл: {JournalPath}");

        EnsureJournalExists();

        using var wb = _workbookFactory.Open(JournalPath);
        var sheet = GetJournalSheet(wb);
        if (sheet < 0)
        {
            throw new InvalidOperationException("В журнале нет листов.");
        }

        EnsureWritable(wb);

        var sourceRow = request.SourceRow;

        var lastRow = FindLastRowWithData(wb, sheet, ColNumber);
        var newNumber = GetNextRequestNumber(wb, sheet, lastRow);
        var newRow = lastRow + 1;

        // В «Объёме работ» смотрим подпись о предыдущем продлении и убираем её
        // (CleanVolume), чтобы старая пометка не копилась, а в новой заявке
        // вставляем подпись нового продления заявки.
        var cleanVolume = CleanVolume(request.Volume);

        SetText(wb, sheet, newRow, ColNumber, newNumber);
        SetDate(wb, sheet, newRow, ColDate, _now().Date);
        SetText(wb, sheet, newRow, ColWorkshop, wb.ReadText(sheet, sourceRow, ColWorkshop + 1));
        SetText(wb, sheet, newRow, ColPrefix, wb.ReadText(sheet, sourceRow, ColPrefix + 1));
        SetText(wb, sheet, newRow, ColName, wb.ReadText(sheet, sourceRow, ColName + 1));
        SetText(wb, sheet, newRow, ColEquipment, wb.ReadText(sheet, sourceRow, ColEquipment + 1));
        SetText(wb, sheet, newRow, ColVolume, cleanVolume + " (Продление заявки №" + request.Number + ")");
        SetDateText(wb, sheet, newRow, ColStartDate, wb.ReadText(sheet, sourceRow, ColEndDate + 1));
        SetTimeText(wb, sheet, newRow, ColStartTime, wb.ReadTime(sheet, sourceRow, ColEndTime + 1));
        SetDateText(wb, sheet, newRow, ColEndDate, newEndDate);
        SetTimeText(wb, sheet, newRow, ColEndTime, "17:00");
        SetText(wb, sheet, newRow, ColEmergency, "СЗ");
        SetText(wb, sheet, sourceRow, ColComment, "Заявка продлена. См. заявку №" + newNumber);

        wb.Save();
        _logger.Info($"Заявка продлена: новая заявка №{newNumber}, строка {newRow}.");
        return newNumber;
    }

    private static RequestRecord ReadRequestRow(object?[,] grid, int row)
    {
        var permission = ReadCellText(grid, row, ColPermission + 1);
        var comment = ReadCellText(grid, row, ColComment + 1);

        return new RequestRecord
        {
            Number = ReadCellText(grid, row, ColNumber + 1),
            DateStr = ReadCellText(grid, row, ColDate + 1),
            StartDate = ReadCellText(grid, row, ColStartDate + 1),
            StartTime = ReadCellTime(grid, row, ColStartTime + 1),
            Workshop = ReadCellText(grid, row, ColWorkshop + 1),
            Prefix = ReadCellText(grid, row, ColPrefix + 1),
            Name = ReadCellText(grid, row, ColName + 1),
            Equipment = ReadCellText(grid, row, ColEquipment + 1),
            Volume = ReadCellText(grid, row, ColVolume + 1),
            EndDate = ReadCellText(grid, row, ColEndDate + 1),
            EndTime = ReadCellTime(grid, row, ColEndTime + 1),
            ActualDate = ReadCellText(grid, row, ColActualDate + 1),
            ActualTime = ReadCellTime(grid, row, ColActualTime + 1),
            Status = permission.Length == 0 && comment.Length == 0 ? "ОТКРЫТА" : "ЗАКРЫТА",
            ReserveDate = ReadCellText(grid, row, ColReserveDate + 1),
            ReserveTime = ReadCellTime(grid, row, ColReserveTime + 1),
            SourceRow = row,
        };
    }

    /// <summary>Значение ячейки из блока значений по 1-based строке/столбцу.</summary>
    private static object? GridGet(object?[,] grid, int row, int column)
    {
        var r = row - 1;
        var c = column - 1;
        return r >= 0 && r < grid.GetLength(0) && c >= 0 && c < grid.GetLength(1)
            ? grid[r, c]
            : null;
    }

    private static string ReadCellText(object?[,] grid, int row, int column) =>
        ExcelCellReader.ReadText(GridGet(grid, row, column));

    private static string ReadCellTime(object?[,] grid, int row, int column) =>
        ExcelCellReader.ReadTime(GridGet(grid, row, column));

    /// <summary>Журнал — первый лист книги; индекс 1, либо -1 если листов нет.</summary>
    private static int GetJournalSheet(IExcelWorkbook wb) =>
        wb.SheetCount > 0 ? 1 : -1;

    private static void SetText(IExcelWorkbook wb, int sheet, int row, int column, string? value) =>
        wb.WriteText(sheet, row, column + 1, value ?? string.Empty);

    private static void SetTimeText(IExcelWorkbook wb, int sheet, int row, int column, string? value) =>
        SetText(wb, sheet, row, column, ExcelCellReader.NormalizeTime(value));

    /// <summary>Пишет известную дату как ячейку «дата» с форматом dd.MM.yyyy.</summary>
    private static void SetDate(IExcelWorkbook wb, int sheet, int row, int column, DateTime date) =>
        wb.WriteDate(sheet, row, column + 1, date);

    /// <summary>
    /// Пишет дату, заданную строкой, как ячейку «дата» с форматом dd.MM.yyyy.
    /// Если строку распознать датой не удалось — сохраняет как текст (не теряет данные).
    /// </summary>
    private static void SetDateText(IExcelWorkbook wb, int sheet, int row, int column, string? value)
    {
        if (TryParseJournalDate(value, out var date))
        {
            SetDate(wb, sheet, row, column, date);
        }
        else
        {
            wb.WriteText(sheet, row, column + 1, value ?? string.Empty);
        }
    }

    /// <summary>Распознаёт дату по форматам журнала (dd.MM.yyyy, d.M.yyyy, dd.MM.yy, d.M.yy).</summary>
    private static bool TryParseJournalDate(string? value, out DateTime date)
    {
        date = default;
        var text = (value ?? string.Empty).Trim();
        return text.Length != 0 &&
               DateTime.TryParseExact(text, DateFormats, CultureInfo.InvariantCulture,
                   DateTimeStyles.None, out date);
    }

    private void EnsureJournalExists()
    {
        var path = JournalPath;
        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            _logger.Error("Файл журнала заявок не найден: " + (string.IsNullOrEmpty(path) ? "<путь не задан>" : path));

            throw new FileNotFoundException(
                "Файл журнала заявок не найден. Сначала выберите файл журнала.",
                path);
        }
        _logger.Debug("Файл журнала существует: " + path);

    }

    /// <summary>
    /// Проверяет, что книгу можно записать. Если журнал открыт только для чтения
    /// (файл занят другим пользователем или открыт в Excel без прав записи),
    /// Excel молча «сохраняет» в память и не записывает файл — изменения были бы
    /// потеряны без сообщения. Такой ложный «успех» исключаем явной ошибкой.
    /// </summary>
    private void EnsureWritable(IExcelWorkbook wb)
    {
        if (wb.IsReadOnly)
        {
            _logger.Warn("Журнал открыт только для чтения — изменения не могут быть сохранены (параллельное редактирование).");
            throw new JournalBusyException(
                "Файл журнала открыт только для чтения — изменения не могут быть сохранены. " +
                "Сейчас журнал редактируется параллельно. Закройте журнал у других пользователей " +
                "или подождите и повторите операцию.");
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

    /// <summary>
    /// Удаляет из объёма работ пометки о ВСЕХ продлениях (и прошлых, и текущего),
    /// чтобы в новой заявке не накапливалось по несколько пометок:
    /// «(Продление заявки №х) (Продление заявки №у)». Распознаёт разные варианты
    /// оформления (с «№» и без, с лишними пробелами) — в т.ч. от старых строк.
    /// </summary>
    private static string CleanVolume(string? volume)
    {
        var text = volume ?? string.Empty;
        text = ExtensionMarkerRegex.Replace(text, string.Empty);
        // Схлопываем лишние пробелы, оставшиеся от удалённых пометок.
        text = Regex.Replace(text, @"\s{2,}", " ", RegexOptions.CultureInvariant).Trim();
        return text;
    }

    /// <summary>Пометка продления в объёме работ: «(Продление заявки №70)» и его варианты.</summary>
    private static readonly Regex ExtensionMarkerRegex = new(
        @"\s*\(\s*Продление\s+заявки\s*№?\s*\d+\s*\)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>
    /// Приводит пользовательскую дату к формату журнала <c>dd.MM.yy</c>
    /// (как в VBA-макросе). Если распознать дату не удалось — значение
    /// передаётся в ячейку как есть.
    /// </summary>
    private static string NormalizeJournalDate(string? value)
    {
        var text = (value ?? string.Empty).Trim();
        if (text.Length == 0)
        {
            return string.Empty;
        }

        if (DateTime.TryParseExact(text, DateFormats, CultureInfo.InvariantCulture,
                DateTimeStyles.None, out var date))
        {
            return date.ToString("dd.MM.yy", CultureInfo.InvariantCulture);
        }

        return text;
    }

    /// <summary>Форматы даты, которые может ввести пользователь.</summary>
    private static readonly string[] DateFormats =
    {
        "dd.MM.yyyy", "d.M.yyyy", "dd.MM.yy", "d.M.yy",
    };
}
