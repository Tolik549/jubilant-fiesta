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

        var row = request.SourceRow;

        // Книга-макрос «Импорт заявок» (MacroWorkbookPath): закрытие выполняет её
        // VBA-макрос через Application.Run. Программа открывает книгу-макрос и
        // передаёт макросу путь к журналу, строку заявки и дату/время фактического
        // окончания; макрос сам открывает журнал (переиспользуя уже открытую книгу),
        // правит нужные ячейки и сохраняет его — ровно как при ручной работе из Excel.
        // Если книга-макрос не задана/недоступна — используется встроенная запись.
        if (TryRunMacroWorkbookMacro(CloseMacroName(), out _,
                JournalPath, row, actualDate ?? string.Empty, actualTime ?? string.Empty))
        {
            _logger.Info($"Заявка №{request.Number} закрыта через макрос книги «Импорт заявок»: строка {row}.");
            return;
        }

        using var wb = _workbookFactory.Open(JournalPath);
        var sheet = GetJournalSheet(wb);
        if (sheet < 0)
        {
            throw new InvalidOperationException("В журнале нет листов.");
        }

        EnsureWritable(wb);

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

        // Если в конфиге задан макрос закрытия — выполняем операцию через готовый
        // VBA-макрос журнала (Application.Run), как это делают пользователи вручную
        // из файла Excel: макрос сам правит нужные ячейки и (обычно) сам сохраняет
        // книгу. Параметры: номер строки, дата и время фактического окончания.
        if (TryRunJournalMacro(wb, _config.JournalCloseMacro, out _,
                row, actualDateValue, actualTimeValue))
        {
            if (!_config.JournalMacroSavesWorkbook)
            {
                wb.Save();
            }

            _logger.Info($"Заявка №{request.Number} закрыта через макрос журнала: строка {row}, дата {actualDateValue}, время {actualTimeValue}.");
            return;
        }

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

        var sourceRow = request.SourceRow;

        // Книга-макрос «Импорт заявок» (MacroWorkbookPath): продление выполняет её
        // VBA-макрос через Application.Run. Программа открывает книгу-макрос и
        // передаёт макросу путь к журналу, строку заявки и новую дату окончания;
        // макрос сам добавляет новую заявку и сохраняет журнал. Номер новой заявки
        // берём из результата макроса; если макрос его не вернул — «последний номер + 1».
        if (TryRunMacroWorkbookMacro(ExtendMacroName(), out var macroWorkbookResult,
                JournalPath, sourceRow, newEndDate))
        {
            var resolvedNumber = MacroResultToString(macroWorkbookResult);
            if (string.IsNullOrWhiteSpace(resolvedNumber))
            {
                resolvedNumber = NextRequestNumberFromJournal();
            }

            _logger.Info($"Заявка продлена через макрос книги «Импорт заявок»: новая заявка №{resolvedNumber}.");
            return resolvedNumber;
        }

        using var wb = _workbookFactory.Open(JournalPath);
        var sheet = GetJournalSheet(wb);
        if (sheet < 0)
        {
            throw new InvalidOperationException("В журнале нет листов.");
        }

        EnsureWritable(wb);

        var lastRow = FindLastRowWithData(wb, sheet, ColNumber);
        var newNumber = GetNextRequestNumber(wb, sheet, lastRow);
        var newRow = lastRow + 1;

        // Если в конфиге задан макрос продления — выполняем операцию через готовый
        // VBA-макрос журнала (Application.Run), как это делают пользователи вручную
        // из файла Excel: макрос сам добавляет новую заявку и (обычно) сам сохраняет
        // книгу. Параметры: номер строки исходной заявки и новая дата окончания.
        // Номер новой заявки берём из результата макроса, если он его вернул;
        // иначе — как во встроенной логике (последний номер + 1).
        if (TryRunJournalMacro(wb, _config.JournalExtendMacro, out var macroResult,
                sourceRow, newEndDate))
        {
            if (!_config.JournalMacroSavesWorkbook)
            {
                wb.Save();
            }

            var resolvedNumber = macroResult is null
                || macroResult is System.Reflection.Missing
                || macroResult is DBNull
                ? null
                : Convert.ToString(macroResult, CultureInfo.InvariantCulture);

            if (string.IsNullOrWhiteSpace(resolvedNumber))
            {
                resolvedNumber = newNumber;
            }

            _logger.Info($"Заявка продлена через макрос журнала: новая заявка №{resolvedNumber}, строка {newRow}.");
            return resolvedNumber;
        }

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
            DateStr = ReadDateCellText(grid, row, ColDate + 1),
            StartDate = ReadDateCellText(grid, row, ColStartDate + 1),
            StartTime = ReadCellTime(grid, row, ColStartTime + 1),
            Workshop = ReadCellText(grid, row, ColWorkshop + 1),
            Prefix = ReadCellText(grid, row, ColPrefix + 1),
            Name = ReadCellText(grid, row, ColName + 1),
            Equipment = ReadCellText(grid, row, ColEquipment + 1),
            Volume = ReadCellText(grid, row, ColVolume + 1),
            EndDate = ReadDateCellText(grid, row, ColEndDate + 1),
            EndTime = ReadCellTime(grid, row, ColEndTime + 1),
            ActualDate = ReadDateCellText(grid, row, ColActualDate + 1),
            ActualTime = ReadCellTime(grid, row, ColActualTime + 1),
            Status = permission.Length == 0 && comment.Length == 0 ? "ОТКРЫТА" : "ЗАКРЫТА",
            ReserveDate = ReadDateCellText(grid, row, ColReserveDate + 1),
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

    /// <summary>
    /// Читает ячейку колонки «дата» журнала как текст <c>dd.MM.yyyy</c>. Дата,
    /// сохранённая «голым» числом — серийным номером OADate (старые/ошибочные
    /// версии программы) — превращается в настоящую дату, чтобы в списке заявок
    /// не отображались «непонятные цифры» и значение правильно переносилось при
    /// закрытии/продлении заявки.
    /// </summary>
    private static string ReadDateCellText(object?[,] grid, int row, int column)
    {
        var raw = GridGet(grid, row, column);
        switch (raw)
        {
            case DateTime dateTime:
                return dateTime.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);

            case double serial when serial >= MinJournalOaDateSerial && serial <= MaxJournalOaDateSerial:
                return DateTime.FromOADate(serial).ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);

            case float single when single >= MinJournalOaDateSerial && single <= MaxJournalOaDateSerial:
                return DateTime.FromOADate(single).ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);

            case string text when TryParseJournalDate(text, out var parsed):
                return parsed.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);

            default:
                return ExcelCellReader.ReadText(raw);
        }
    }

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
        if (text.Length == 0)
        {
            return false;
        }

        if (DateTime.TryParseExact(text, DateFormats, CultureInfo.InvariantCulture,
                DateTimeStyles.None, out date))
        {
            return true;
        }

        // Старые/ошибочные версии программы могли сохранить дату «голым» числом —
        // серийным номером Excel (OADate, например «45992» для 05.11.2025) без
        // формата даты. Распознаём такие значения и превращаем их в настоящую дату,
        // чтобы при переносе в ячейки журнала снова получалась дата, а не «цифры».
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var serial) &&
            serial >= MinJournalOaDateSerial && serial <= MaxJournalOaDateSerial)
        {
            date = DateTime.FromOADate(serial).Date;
            return true;
        }

        return false;
    }

    /// <summary>Минимальный серийный номер OADate, который считаем датой журнала (1990-01-01).</summary>
    private const double MinJournalOaDateSerial = 32874.0;

    /// <summary>Максимальный серийный номер OADate, который считаем датой журнала (2099-12-31).</summary>
    private const double MaxJournalOaDateSerial = 73050.0;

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

    /// <summary>
    /// Пытается выполнить операцию через готовый VBA-макрос журнала
    /// (<c>Application.Run</c>), если в конфиге задано имя макроса. Возвращает
    /// <c>true</c>, если макрос вызван. Если имя макроса пусто (макрос не настроен)
    /// либо открытая книга не умеет запускать макросы (например, ClosedXML в
    /// тестах) — <c>false</c>, и используется встроенная логика записи ячеек.
    /// </summary>
    private bool TryRunJournalMacro(IExcelWorkbook wb, string? macroName, out object? result, params object?[] parameters)
    {
        result = null;

        var name = (macroName ?? string.Empty).Trim();
        if (name.Length == 0)
        {
            return false;
        }

        if (wb is not IExcelMacroRunner runner)
        {
            _logger.Warn(
                $"Макрос '{name}' задан в конфиге, но текущая реализация книги не " +
                "поддерживает запуск VBA-макросов — используется встроенная запись ячеек.");
            return false;
        }

        result = runner.RunMacro(name, parameters);
        return true;
    }

    /// <summary>
    /// Выполняет операцию через макрос книги-макроса «Импорт заявок» (если путь
    /// задан в конфиге): открывает книгу-макрос и вызывает её VBA-макрос через
    /// <c>Application.Run</c> с переданными параметрами. Возвращает <c>true</c>,
    /// если макрос выполнен и вернул «положительный» результат (закрытие — True,
    /// продление — номер новой заявки). Если книга-макрос не задана, файл не найден,
    /// книга не умеет запускать макросы либо макрос вернул «отрицательный» результат
    /// (журнал занят/строка не найдена) — <c>false</c>, и используется встроенная
    /// запись ячеек: для занятого журнала она даст понятную ошибку с автоповтором.
    /// </summary>
    private bool TryRunMacroWorkbookMacro(string macroName, out object? result, params object?[] parameters)
    {
        result = null;

        var bookPath = (_config.MacroWorkbookPath ?? string.Empty).Trim();
        if (bookPath.Length == 0 || !File.Exists(bookPath))
        {
            return false;
        }

        var name = (macroName ?? string.Empty).Trim();
        if (name.Length == 0)
        {
            return false;
        }

        try
        {
            using var wb = _workbookFactory.Open(bookPath);
            if (wb is not IExcelMacroRunner runner)
            {
                _logger.Warn(
                    $"Книга-макрос «Импорт заявок» ({bookPath}) не поддерживает запуск " +
                    "VBA-макросов — используется встроенная запись ячеек.");
                return false;
            }

            result = runner.RunMacro(name, parameters);
            _logger.Debug($"Макрос '{name}' книги-макроса «Импорт заявок» выполнен (результат: {MacroResultToString(result)}).");
            return IsSuccessfulMacroResult(result);
        }
        catch (Exception ex)
        {
            // Макрос не выполнился (COM-ошибка, макрос недоступен и т. п.) — не
            // «молчаливый» сбой, а переход на встроенную запись ячеек.
            _logger.Warn($"Не удалось выполнить макрос '{name}' из книги-макроса «Импорт заявок» — используется встроенная запись ячеек ({ex.Message}).");
            return false;
        }
    }

    /// <summary>
    /// «Положительный» результат макроса книги-макроса: <c>true</c> (закрытие) либо
    /// непустая строка — номер новой заявки (продление). <c>false</c>/пусто — операция
    /// не выполнена (журнал занят, строка не найдена).
    /// </summary>
    private static bool IsSuccessfulMacroResult(object? result)
    {
        switch (result)
        {
            case null:
            case System.Reflection.Missing:
            case DBNull:
                return false;

            case bool ok:
                return ok;

            case string text:
                return !string.IsNullOrWhiteSpace(text);

            default:
                // Число и прочие значения — считаем успехом (макрос вернул результат).
                return true;
        }
    }

    /// <summary>Имя макроса закрытия в книге-макросах: настраиваемое или «CloseRequestAuto».</summary>
    private string CloseMacroName() => ResolveMacroName(_config.JournalCloseMacro, "CloseRequestAuto");

    /// <summary>Имя макроса продления в книге-макросах: настраиваемое или «ExtendRequestAuto».</summary>
    private string ExtendMacroName() => ResolveMacroName(_config.JournalExtendMacro, "ExtendRequestAuto");

    private static string ResolveMacroName(string? configuredName, string defaultName)
    {
        var name = (configuredName ?? string.Empty).Trim();
        return name.Length == 0 ? defaultName : name;
    }

    /// <summary>Текстовое представление результата макроса (для лога и номера заявки).</summary>
    private static string? MacroResultToString(object? result)
    {
        if (result is null || result is System.Reflection.Missing || result is DBNull)
        {
            return null;
        }

        return Convert.ToString(result, CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// Номер новой заявки «по журналу» (последний номер + 1) — используется, когда
    /// макрос книги-макроса выполнил продление, но не вернул номер новой заявки.
    /// </summary>
    private string NextRequestNumberFromJournal()
    {
        var grid = ReadJournalGrid(JournalPath, out var lastRow);
        if (grid is null)
        {
            return "1";
        }

        for (var row = lastRow; row >= 2; row--)
        {
            var numberText = ReadCellText(grid, row, ColNumber + 1);
            if (numberText.Length == 0)
            {
                continue;
            }

            return int.TryParse(numberText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number)
                ? (number + 1).ToString(CultureInfo.InvariantCulture)
                : "1";
        }

        return "1";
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
    /// (как в VBA-макросе). Распознаются форматы журнала и «число-даты» (серийный
    /// номер OADate, который могли оставить старые версии). Если распознать дату
    /// не удалось — значение передаётся в ячейку как есть.
    /// </summary>
    private static string NormalizeJournalDate(string? value)
    {
        var text = (value ?? string.Empty).Trim();
        if (text.Length == 0)
        {
            return string.Empty;
        }

        if (TryParseJournalDate(text, out var date))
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
