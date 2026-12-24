using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;
using Zayavka.Domain;
using Zayavka.Infrastructure.Logging;

namespace Zayavka.Infrastructure.Excel;

/// <summary>
/// Фабрика книг Excel на живом Microsoft Excel (COM).
/// </summary>
[SupportedOSPlatform("windows")]
public sealed class ComExcelWorkbookFactory : IExcelWorkbookFactory
{
    private readonly IAppLogger? _logger;

    public ComExcelWorkbookFactory(IAppLogger? logger = null) => _logger = logger;

    public IExcelWorkbook Open(string filePath) => ComExcelWorkbook.OpenExisting(filePath, _logger);

    public IExcelWorkbook OpenReadOnly(string filePath) => ComExcelWorkbook.OpenExistingReadOnly(filePath, _logger);

    public IExcelWorkbook Create() => ComExcelWorkbook.CreateNew(_logger);
}

/// <summary>
/// Работа с книгой Excel через живой Microsoft Excel (COM-автоматизация,
/// позднее связывание). Правятся только нужные ячейки, а сохранение выполняет
/// сам Excel: оформление файла и остальные ячейки не изменяются, резервные копии
/// не создаются, журнал не заменяется — книга открывается «как есть», правится
/// и сохраняется в том же файле. На время сохранения DisplayAlerts временно
/// отключается: в многопользовательском режиме Excel может спросить, чьи данные
/// сохранить при одновременном заполнении, — программа автоматически соглашается
/// и не зависает на диалоге.
/// </summary>
/// <remarks>
/// Для записи (закрытие/продление заявок) используется вариант B (oleaut32!
/// GetObject по полному пути) с запасным вариантом A (поиск в Running Object
/// Table по моникеру книги): если журнал уже открыт у пользователя в Excel,
/// программа находит и переиспользует уже открытую записываемую книгу в том
/// самом экземпляре Excel — ровно как это делает VBA-макрос (Workbooks(wbName)),
/// без запуска второго экземпляра и без упора в ReadOnly. Окно пользователя и
/// его Excel не закрываются/не завершаются. Если файл журнала никем не открыт —
/// он открывается для записи в собственном фоновом Excel (после сохранения
/// закрывается и завершается Quit). Чтение (импорт) по-прежнему идёт через
/// открытую/read-only книгу в работающем Excel, а для новых паспортов
/// (CreateNew) запускается собственный фоновый Excel.
/// </remarks>
[SupportedOSPlatform("windows")]
public sealed class ComExcelWorkbook : IExcelWorkbook, IExcelMacroRunner
{
    // XlInsertShiftDirection.xlShiftDown.
    private const int XlShiftDown = -4121;

    // XlCorruptLoad.xlRepairFile: при открытии Excel молча восстанавливает файл,
    // который считает «требующим восстановления», вместо ошибки 0x800A03EC.
    private const int XlCorruptLoadXlRepairFile = 1;

    // Сколько раз пытаемся сохранить журнал через Excel (0x800A03EC бывает при
    // кратковременной блокировке файла антивирусом/OneDrive/завершающимся Excel).
    private const int SaveMaxAttempts = 3;

    // Пауза между попытками сохранить журнал (мс).
    private const int SaveRetryDelayMs = 1000;

    // XlFileFormat.xlOpenXMLWorkbook — формат .xlsx.
    private const int XlFileFormatOpenXmlWorkbook = 51;

    // MsoAutomationSecurity.msoAutomationSecurityLow — включаем макросы при открытии
    // журнала собственным Excel: иначе VBA-макросы, которые программа вызывает через
    // Application.Run (закрытие/продление заявки через макрос журнала), недоступны.
    private const int MsoAutomationSecurityLow = 1;

    private dynamic? _excel;
    private dynamic? _workbook;
    private bool _ownsApplication;
    private bool _ownsWorkbook;
    private bool _closed;
    private string? _filePath;
    private readonly IAppLogger? _logger;

    // Получение уже запущенного экземпляра Excel (журнал обычно открыт у
    // пользователя). Сначала быстрый GetActiveObject (oleaut32), затем — полный
    // перебор Running Object Table (ole32) по CLSID Excel: так приложение
    // находит работающий Excel даже там, где GetActiveObject не срабатывает.
    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode)]
    private static extern int CLSIDFromProgID(string lpszProgID, out Guid rclsid);

    [DllImport("oleaut32.dll")]
    private static extern int GetActiveObject(ref Guid rclsid, out IntPtr ppunk);

    [DllImport("ole32.dll")]
    private static extern int CreateBindCtx(int reserved, out IBindCtx ppbc);

    [DllImport("ole32.dll")]
    private static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable prot);

    /// <summary>
    /// oleaut32!GetObject — то же, что VB GetObject(path). По полному пути находит
    /// книгу, уже открытую в любом работающем экземпляре Excel, и возвращает её.
    /// Это поведение VBA-макроса (Workbooks по имени/пути) — надёжнее, чем поиск
    /// работающего Excel по CLSID через ROT.
    /// </summary>
    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetObject(
        [MarshalAs(UnmanagedType.BStr)] string strPathname,
        [MarshalAs(UnmanagedType.BStr)] string strProgId,
        out IntPtr ppObject);

    /// <summary>
    /// Позволяет получить PID процесса по HWND главного окна — так мы находим
    /// PID собственного фонового Excel и можем принудительно завершить его,
    /// если после Quit процесс «завис» и держит файл журнала.
    /// </summary>
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

    /// <summary>CLSID приложения Microsoft Excel (Excel.Application).</summary>
    private const string ExcelClsid = "{00024500-0000-0000-C000-000000000046}";

    /// <summary>
    /// Возвращает работающий экземпляр Excel или <c>null</c>, если Excel не запущен.
    /// GetActiveObject может не найти Excel (он не всегда регистрируется в ROT,
    /// зависит от способа запуска и прав), поэтому при неудаче выполняется полный
    /// перебор Running Object Table по CLSID Excel.
    /// </summary>
    private static dynamic? GetRunningExcel()
    {
        if (TryGetActiveExcel(out var active))
        {
            return active;
        }

        return GetExcelFromRunningObjectTable();
    }

    private static bool TryGetActiveExcel(out dynamic? excel)
    {
        excel = null;

        int clsidResult = CLSIDFromProgID("Excel.Application", out var clsid);
        if (clsidResult != 0)
        {
            return false;
        }

        int activeResult = GetActiveObject(ref clsid, out var unknown);
        if (activeResult != 0)
        {
            return false;
        }

        try
        {
            excel = Marshal.GetObjectForIUnknown(unknown);
            return true;
        }
        finally
        {
            Marshal.Release(unknown);
        }
    }

    /// <summary>
    /// Находит работающий Excel перебором Running Object Table. Записи Excel
    /// регистрируются с моникером, чьё имя содержит CLSID Excel.Application.
    /// </summary>
    private static dynamic? GetExcelFromRunningObjectTable()
    {
        if (CreateBindCtx(0, out var bindCtx) != 0)
        {
            return null;
        }

        try
        {
            if (GetRunningObjectTable(0, out var rot) != 0)
            {
                return null;
            }

            try
            {
                rot.EnumRunning(out var monikers);
                if (monikers is null)
                {
                    return null;
                }

                var fetched = new IMoniker[1];
                var fetchedCount = Marshal.AllocCoTaskMem(sizeof(int));
                try
                {
                    while (monikers.Next(1, fetched, fetchedCount) == 0 &&
                           Marshal.ReadInt32(fetchedCount) == 1)
                    {
                        var moniker = fetched[0];
                        try
                        {
                            moniker.GetDisplayName(bindCtx, null, out var displayName);
                            if (string.IsNullOrEmpty(displayName) ||
                                !displayName.Contains(ExcelClsid, StringComparison.OrdinalIgnoreCase))
                            {
                                continue;
                            }

                            var hr = rot.GetObject(moniker, out var excelObject);
                            if (hr == 0 && excelObject is not null)
                            {
                                return excelObject;
                            }
                        }
                        finally
                        {
                            Marshal.ReleaseComObject(moniker);
                        }
                    }
                }
                finally
                {
                    Marshal.FreeCoTaskMem(fetchedCount);
                }
            }
            finally
            {
                Marshal.ReleaseComObject(rot);
            }
        }
        finally
        {
            Marshal.ReleaseComObject(bindCtx);
        }

        return null;
    }

    private ComExcelWorkbook(IAppLogger? logger = null) => _logger = logger;

    /// <summary>Открывает существующий файл через Excel (лучше — на запись).</summary>
    public static IExcelWorkbook OpenExisting(string filePath, IAppLogger? logger = null)
    {
        var wb = new ComExcelWorkbook(logger);
        try
        {
            wb.OpenWritable(Path.GetFullPath(filePath));
            return wb;
        }
        catch
        {
            // Не удалось открыть на запись — освобождаем Excel/книгу и сообщаем.
            wb.Close();
            throw;
        }
    }

    /// <summary>
    /// Открывает существующий файл только для чтения (для чтения/импорта).
    /// Если журнал уже открыт в работающем Excel — он переиспользуется независимо
    /// от режима; иначе файл открывается read-only копией (не требует права на
    /// запись и не мешает пользователям, держащим журнал открытым).
    /// </summary>
    public static IExcelWorkbook OpenExistingReadOnly(string filePath, IAppLogger? logger = null)
    {
        var wb = new ComExcelWorkbook(logger);
        try
        {
            wb.ConnectToExcel(reuseRunning: true);
            wb.OpenWorkbook(Path.GetFullPath(filePath), readOnly: true);
            return wb;
        }
        catch
        {
            wb.Close();
            throw;
        }
    }

    /// <summary>
    /// Открывает журнал для записи (закрытие/продление заявок): вариант B.
    /// Если журнал уже открыт в другом экземпляре Excel (обычно у пользователя) —
    /// переиспользуем уже открытую книгу через oleaut32!GetObject (как VBA), а не
    /// через ненадёжный поиск работающего Excel по CLSID. Если файл никем не открыт —
    /// открываем его для записи в собственном фоновом Excel.
    /// </summary>
    private void OpenWritable(string fullPath)
    {
        if (IsOpenByOtherProcess(fullPath))
        {
            // Журнал открыт где-то (обычно у пользователя) — переиспользуем книгу.
            AdoptWritableWorkbook(fullPath);
            return;
        }

        // Файл свободен — открываем для записи в собственном экземпляре. Сразу после
        // предыдущей записи Excel/антивирус может ещё не отпустить файл, а сам файл
        // Excel иногда считает «требующим восстановления» — Workbooks.Open кратковременно
        // падает с 0x800A03EC. Поэтому — несколько попыток с паузой.
        for (var attempt = 1; attempt <= FreshOpenMaxAttempts; attempt++)
        {
            try
            {
                OpenFreshWritable(fullPath);
                return;
            }
            catch (COMException openEx) when (_workbook is null)
            {
                _logger?.Warn(
                    $"Открыть файл журнала в собственном Excel не удалось " +
                    $"(попытка {attempt}/{FreshOpenMaxAttempts}): {openEx.Message}");

                // Завершаем «свой» фоновый Excel, чтобы он не держал файл.
                ReleaseOwnedExcel();

                if (attempt < FreshOpenMaxAttempts)
                {
                    System.Threading.Thread.Sleep(FreshOpenRetryDelayMs);
                }
            }
        }

        // Файл был «свободен», но Excel так и не смог открыть его для записи —
        // не сдаёмся: пробуем переиспользовать уже открытую книгу (вариант B
        // oleaut32!GetObject, затем A — поиск в ROT по моникеру книги). Если и она
        // недоступна — AdoptWritableWorkbook бросает понятную ошибку «журнал занят».
        _logger?.Warn("Пробуем переиспользовать уже открытую книгу журнала (вариант B/A)...");
        AdoptWritableWorkbook(fullPath);
    }

    /// <summary>Сколько раз пытаемся открыть файл в собственном Excel перед «переиспользованием» книги.</summary>
    private const int FreshOpenMaxAttempts = 3;

    /// <summary>Пауза между попытками открыть файл в собственном Excel (мс).</summary>
    private const int FreshOpenRetryDelayMs = 500;

    /// <summary>
    /// Файл журнала свободен: открывает его для записи в собственном фоновом Excel
    /// (минуя поиск работающего экземпляра — он не нужен, файл никем не открыт).
    /// </summary>
    private void OpenFreshWritable(string fullPath)
    {
        var excelType = Type.GetTypeFromProgID("Excel.Application")
            ?? throw new InvalidOperationException(
                "Microsoft Excel не установлен на этом компьютере. Установите Excel и повторите операцию.");

        _excel = Activator.CreateInstance(excelType);
        _ownsApplication = true;
        _excel!.Visible = false;   // свой фоновый Excel прячем.
        _logger?.Debug("Файл журнала свободен — запущен собственный скрытый экземпляр Excel для записи.");

        // Notify:=false исключает диалог «файл используется», если файл вдруг занят.
        // CorruptLoad:=1 (xlRepairFile) — если Excel считает файл «требующим
        // восстановления», он открывает его с автоматическим восстановлением ВМЕСТО
        // ошибки 0x800A03EC («Невозможно получить свойство Open класса Workbooks»);
        // для здорового файла параметр ничего не меняет.
        try
        {
            // Макросы журнала (.xlsm) должны быть включены, чтобы после открытия их
            // можно было вызвать через Application.Run. Выставляем низкий уровень
            // безопасности автоматизации на время открытия и восстанавливаем после.
            var previousAutomationSecurity = _excel!.AutomationSecurity;
            _excel!.AutomationSecurity = MsoAutomationSecurityLow;
            try
            {
                WithAlertsSuppressed(() =>
                    _workbook = _excel!.Workbooks.Open(
                        fullPath, ReadOnly: false, IgnoreReadOnlyRecommended: true,
                        Notify: false, CorruptLoad: XlCorruptLoadXlRepairFile));
            }
            finally
            {
                _excel!.AutomationSecurity = previousAutomationSecurity;
            }
        }
        catch (Exception openEx)
        {
            _logger?.Error($"OpenFreshWritable: не удалось открыть файл '{Path.GetFileName(fullPath)}' в собственном Excel (Workbooks.Open).", openEx);
            throw;
        }

        _ownsWorkbook = true;
        _filePath = fullPath;

        if (_workbook is null)
        {
            throw new InvalidOperationException("Не удалось открыть файл журнала в Excel.");
        }

        if ((bool)_workbook.ReadOnly)
        {
            // Редкий случай: файл оказался занят, хотя проверка свободности говорила иначе.
            throw new JournalBusyException(
                "Не удалось открыть журнал для записи — файл занят. Закройте журнал у других " +
                "пользователей или подождите и повторите операцию.");
        }
    }

    /// <summary>
    /// Завершает собственный фоновый Excel (если он был запущен для попытки записи)
    /// и освобождает его RCW, не меняя статус <see cref="_closed"/> — чтобы сразу
    /// можно было продолжить работу (например, переиспользовать уже открытую книгу
    /// журнала после неудачной попытки открыть файл). «Чужой» Excel/книгу
    /// пользователя не трогает.
    /// </summary>
    private void ReleaseOwnedExcel()
    {
        var ownedPid = GetOwnedExcelProcessId();

        if (_workbook is not null)
        {
            if (_ownsWorkbook)
            {
                try
                {
                    WithAlertsSuppressed(() => _workbook.Close(false));
                }
                catch
                {
                    // Книга уже закрыта/сбой при закрытии — продолжаем освобождение.
                }
            }

            try
            {
                Marshal.FinalReleaseComObject((object)_workbook);
            }
            catch
            {
                // RCW уже освобождён.
            }

            _workbook = null;
        }

        if (_excel is not null)
        {
            if (_ownsApplication)
            {
                try
                {
                    // DisplayAlerts=false, чтобы Quit не «завис» на невидимом диалоге.
                    WithAlertsSuppressed(() =>
                    {
                        _excel.Quit();
                        _logger?.Info("OpenWritable: завершение собственного фонового Excel после неудачной попытки открыть файл (Quit).");
                    });
                }
                catch
                {
                    // Excel уже завершён.
                }
            }

            try
            {
                Marshal.FinalReleaseComObject((object)_excel);
            }
            catch
            {
                // RCW уже освобождён.
            }

            _excel = null;
        }

        _ownsWorkbook = false;
        _ownsApplication = false;

        // Даём фоновому Excel возможность по-настоящему закрыться и освободить файл.
        GC.Collect();
        GC.WaitForPendingFinalizers();

        // Если наш Excel «завис» — принудительно завершаем его процесс.
        if (ownedPid is not null)
        {
            EnsureProcessExited(ownedPid.Value);
        }
    }

    /// <summary>
    /// Вариант B: журнал уже открыт в работающем Excel (обычно у пользователя).
    /// Через oleaut32!GetObject (VB GetObject) по полному пути находим и переиспользуем
    /// уже открытую книгу вместе с её экземпляром Excel — ровно как VBA-макрос
    /// (Workbooks(wbName)). Второй экземпляр не открывается, блокировка файла не
    /// мешает — правится та самая живая книга. Окно пользователя и его Excel не
    /// закрываем/не завершаем (мы ими не владеем).
    /// </summary>
    private void AdoptWritableWorkbook(string fullPath)
    {
        object? candidate = null;
        var adopted = false;

        try
        {
            // Вариант B: oleaut32!GetObject по полному пути (как VB GetObject).
            candidate = GetObjectByPath(fullPath);

            // Вариант A (запасной): если связывание по пути не сработало — ищем
            // книгу в Running Object Table по моникеру книги (имя содержит путь).
            if (candidate is null)
            {
                _logger?.Debug("GetObject(path) не нашёл открытую книгу — ищем в Running Object Table по моникеру книги (вариант A)...");
                candidate = FindOpenWorkbookInRot(fullPath);
            }

            if (candidate is null)
            {
                // Журнал занят, но ни GetObject, ни ROT локально не нашли открытую книгу —
                // обычно файл открыт другим пользователем/компьютером (сетевой журнал),
                // либо «свободный» файл не удалось открыть даже собственному Excel
                // (например, «повисший» EXCEL.EXE держит его так, что блокировку не видно,
                // либо файл повреждён). Второй экземпляр Excel по-прежнему не поможет
                // (всегда ReadOnly), поэтому — понятная ошибка; UI повторит операцию
                // автоматически.
                throw new JournalBusyException(
                    "Не удалось открыть журнал для записи — файл занят другим процессом " +
                    "(вероятно, открыт в Excel на другом компьютере) либо повреждён. " +
                    "Закройте все окна Excel, проверьте, что в диспетчере задач нет " +
                    "процессов EXCEL.EXE, и повторите операцию. При необходимости " +
                    "скопируйте журнал под другим именем и откройте его копию.");
            }

            dynamic workbook = candidate;
            try
            {
                var excelApp = workbook.Application;

                if ((bool)workbook.ReadOnly)
                {
                    throw new JournalBusyException(
                        "Файл журнала открыт только для чтения — изменения не могут быть сохранены. " +
                        "Сейчас журнал открыт без права записи. Закройте журнал у других пользователей " +
                        "или подождите и повторите операцию.");
                }

                _workbook = workbook;
                _excel = excelApp;
                _ownsWorkbook = false;      // книга/окно пользователя — не закрываем.
                _ownsApplication = false;   // Excel пользователя — не завершаем.
                adopted = true;
                _logger?.Info($"Переиспользование открытой книги '{Path.GetFileName(fullPath)}' в Excel пользователя (GetObject/ROT — как VBA): запись выполняется прямо в неё.");
            }
            catch (JournalBusyException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    "Не удалось использовать открытую книгу журнала (GetObject).", ex);
            }
        }
        finally
        {
            if (!adopted && candidate is not null)
            {
                try
                {
                    Marshal.FinalReleaseComObject(candidate);
                }
                catch
                {
                    // RCW уже освобождён.
                }
            }
        }
    }

    /// <summary>
    /// Занят ли файл другим процессом (обычно Excel пользователя держит журнал
    /// открытым). Если файл можно открыть на эксклюзивную запись — журнал никем
    /// не открыт.
    /// </summary>
    private static bool IsOpenByOtherProcess(string fullPath)
    {
        try
        {
            using (new FileStream(fullPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                // Эксклюзивный доступ получен — файл никем не открыт.
            }

            return false;
        }
        catch (IOException)
        {
            return true; // открыт/заблокирован другим процессом.
        }
        catch (UnauthorizedAccessException)
        {
            return true; // нет доступа на запись — считаем занятым.
        }
        catch (Exception)
        {
            return true;
        }
    }

    /// <summary>
    /// VB GetObject по полному пути: возвращает объект книги, уже открытой в любом
    /// работающем экземпляре Excel, либо <c>null</c>, если подключиться не удалось.
    /// В этой реализации вызывается только когда файл занят, поэтому GetObject
    /// никогда не создаёт новый экземпляр — всегда переиспользует существующий.
    /// </summary>
    private static object? GetObjectByPath(string fullPath)
    {
        IntPtr unknown;
        try
        {
            var hr = GetObject(fullPath, string.Empty, out unknown);
            if (hr != 0 || unknown == IntPtr.Zero)
            {
                return null;
            }
        }
        catch (Exception ex)
        {
            // GetObject не нашёл/не смог подключиться к открытой книге — вернём null,
            // чтобы ниже выдать понятную ошибку (журнал занят/недоступен), а не сырое
            // COM-исключение пользователю.
            System.Diagnostics.Debug.WriteLine("GetObject(path) не доступен: " + ex.Message);
            return null;
        }

        try
        {
            return Marshal.GetObjectForIUnknown(unknown);
        }
        finally
        {
            Marshal.Release(unknown);
        }
    }

    /// <summary>
    /// Вариант A: если oleaut32!GetObject не смог связать открытую книгу по пути,
    /// ищем её в Running Object Table по моникеру книги. Отображаемое имя моникера
    /// книги Excel обычно имеет вид «!C:\...\файл.xlsx» (может отличаться регистром,
    /// «!»-префиксом и формой пути от того, что передаёт GetObject), поэтому
    /// сравнение выполняется по имени файла и по полному пути без учёта регистра.
    /// Так находится работающий Excel с открытым журналом даже там, где связывание
    /// по пути (вариант B) не срабатывает. Возвращает книгу журнала либо <c>null</c>.
    /// </summary>
    private static object? FindOpenWorkbookInRot(string fullPath)
    {
        var fileName = Path.GetFileName(fullPath);
        if (CreateBindCtx(0, out var bindCtx) != 0)
        {
            return null;
        }

        try
        {
            if (GetRunningObjectTable(0, out var rot) != 0)
            {
                return null;
            }

            try
            {
                rot.EnumRunning(out var monikers);
                if (monikers is null)
                {
                    return null;
                }

                var fetched = new IMoniker[1];
                var fetchedCount = Marshal.AllocCoTaskMem(sizeof(int));
                try
                {
                    while (monikers.Next(1, fetched, fetchedCount) == 0 &&
                           Marshal.ReadInt32(fetchedCount) == 1)
                    {
                        var moniker = fetched[0];
                        try
                        {
                            moniker.GetDisplayName(bindCtx, null, out var displayName);
                            if (string.IsNullOrEmpty(displayName) ||
                                !IsWorkbookMoniker(displayName, fullPath, fileName))
                            {
                                continue;
                            }

                            // По имени ROT-запись похожа на книгу журнала — берём объект
                            // и проверяем по имени книги (надёжно, без ложных срабатываний).
                            if (rot.GetObject(moniker, out var workbookObj) != 0 || workbookObj is null)
                            {
                                continue;
                            }

                            try
                            {
                                dynamic workbook = workbookObj;
                                var bookName = (string)workbook.Name;
                                if (string.Equals(bookName, fileName, StringComparison.OrdinalIgnoreCase))
                                {
                                    return workbookObj;
                                }
                            }
                            catch
                            {
                                // Объект не является книгой Excel — пропускаем.
                            }

                            try
                            {
                                Marshal.FinalReleaseComObject(workbookObj);
                            }
                            catch
                            {
                                // RCW уже освобождён.
                            }
                        }
                        catch (Exception)
                        {
                            // COM-ошибка по конкретной ROT-записи — пропускаем её.
                        }
                        finally
                        {
                            Marshal.ReleaseComObject(moniker);
                        }
                    }
                }
                finally
                {
                    Marshal.FreeCoTaskMem(fetchedCount);
                }
            }
            finally
            {
                Marshal.ReleaseComObject(rot);
            }
        }
        catch (Exception)
        {
            // ROT недоступен — вернём null.
        }
        finally
        {
            Marshal.ReleaseComObject(bindCtx);
        }

        return null;
    }

    /// <summary>
    /// ROT-запись похожа на книгу журнала: имя содержит имя файла (с «!»-префиксом
    /// или без, и в любом регистре) либо совпадает полный путь.
    /// </summary>
    private static bool IsWorkbookMoniker(string displayName, string fullPath, string fileName)
    {
        var text = displayName.TrimStart('!').Trim('"');
        if (text.Length == 0)
        {
            return false;
        }

        if (string.Equals(text, fullPath, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        var name = Path.GetFileName(text);
        return string.Equals(name, fileName, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Создаёт новую пустую книгу.</summary>
    public static IExcelWorkbook CreateNew(IAppLogger? logger = null)
    {
        var wb = new ComExcelWorkbook(logger);
        wb.ConnectToExcel(reuseRunning: false);
        wb._workbook = wb._excel!.Workbooks.Add();
        wb._ownsWorkbook = true;
        return wb;
    }

    private void ConnectToExcel(bool reuseRunning)
    {
        var excelType = Type.GetTypeFromProgID("Excel.Application")
            ?? throw new InvalidOperationException(
                "Microsoft Excel не установлен на этом компьютере. Установите Excel и повторите операцию.");
        _logger?.Debug($"ConnectToExcel: reuseRunning={reuseRunning}. Поиск/запуск Excel...");

        if (reuseRunning)
        {
            // Журнал обычно открыт у пользователя в Excel. Присоединяемся к уже
            // работающему экземпляру, чтобы избежать лишнего скрытого Excel,
            // который мог «повиснуть» на невидимом диалоге «файл используется».
            try
            {
                _excel = GetRunningExcel();
                if (_excel is not null)
                {
                    _ownsApplication = false;   // не закрывать Excel пользователя
                    _logger?.Info("Подключение к уже работающему экземпляру Excel.");

                    return;
                }
            }
            catch
            {
                _logger?.Debug("Работающий Excel не найден — будет запущен собственный фоновый экземпляр.");

                // Работающего Excel нет — запускаем свой фоновый экземпляр.
            }
        }

        _excel = Activator.CreateInstance(excelType);
        _ownsApplication = true;
        // Свой фоновый Excel прячем. Пользовательский Excel не трогаем.
        _excel!.Visible = false;
        _logger?.Debug("Запущен собственный скрытый экземпляр Excel.");

    }

    /// <summary>
    /// Открывает журнал: при <paramref name="readOnly"/>=false — для записи
    /// (переиспользует уже открытую записываемую книгу либо открывает файл
    /// заново ReadOnly:=false), при <paramref name="readOnly"/>=true — для чтения
    /// (подходит любая открытая книга, иначе — read-only копия, без запроса прав
    /// на запись). Записываемую книгу, открытую программой, после сохранения
    /// закрывают (<see cref="Close"/>).
    /// </summary>
    private void OpenWorkbook(string fullPath, bool readOnly)
    {
        var fileName = Path.GetFileName(fullPath);
        _logger?.Debug($"OpenWorkbook: файл '{fileName}', readOnly={readOnly}, полный путь '{fullPath}'.");

        dynamic workbooks = _excel!.Workbooks;

        // 1) Книга уже открыта в этом Excel: для чтения подходит и read-only,
        //    для записи — только записываемая копия. Окно пользователя не закрываем.
        dynamic? existing = null;
        try
        {
            existing = workbooks[fileName];
        }
        catch
        {
            existing = null;
        }

        if (existing is not null && (readOnly || !(bool)existing.ReadOnly))
        {
            _workbook = existing;
            _ownsWorkbook = false;
            _filePath = fullPath;
            _logger?.Info($"OpenWorkbook: книга '{fileName}' уже открыта в Excel (readOnly={readOnly}) — переиспользуем.");

            return;
        }

        // 2) Открываем файл. Notify:=false и ReadOnly=readOnly исключают диалог
        //    «файл используется», когда журнал открыт у другого пользователя.
        //    CorruptLoad:=1 — если Excel считает файл «требующим восстановления»,
        //    открываем с молчаливым восстановлением вместо 0x800A03EC.
        _ownsWorkbook = existing is null;
        try
        {
            WithAlertsSuppressed(() =>
                _workbook = workbooks.Open(
                    fullPath, ReadOnly: readOnly, IgnoreReadOnlyRecommended: true,
                    Notify: false, CorruptLoad: XlCorruptLoadXlRepairFile));
        }
        catch (Exception openEx)
        {
            // Понятное сообщение вместо сырой COMException: файл не открывается,
            // когда он повреждён или захвачен процессом без доступа на чтение.
            _logger?.Error($"OpenWorkbook: не удалось открыть файл '{fileName}' в Excel.", openEx);
            throw new InvalidOperationException(
                "Не удалось открыть файл журнала в Excel. Возможно, файл повреждён либо " +
                "занят другим процессом без доступа для чтения. Закройте Excel, проверьте, " +
                "не остались ли в диспетчере задач процессы EXCEL.EXE, и при необходимости " +
                "восстановите журнал из резервной копии.",
                openEx);
        }

        _logger?.Debug($"OpenWorkbook: книга '{fileName}' открыта, ReadOnly={(bool)_workbook!.ReadOnly}.");

        if (_workbook is null)
        {
            throw new InvalidOperationException("Не удалось открыть файл журнала в Excel.");
        }

        _filePath = fullPath;

        // Для чтения подойдёт и read-only копия — возвращаем её.
        if (readOnly || !(bool)_workbook!.ReadOnly)
        {
            return;
        }

        // Ветка записи через OpenWorkbook больше не используется: запись идёт
        // через OpenWritable (GetObject). Этот метод используется только для чтения.
    }

    public bool IsOpen => !_closed && _workbook is not null;

    /// <summary>
    /// Книга открыта только для чтения (файл занят другим пользователем либо
    /// открыт в Excel без прав записи). Сохранение такой книги Excel молча
    /// пропускает — изменения не попадут в файл.
    /// </summary>
    public bool IsReadOnly
    {
        get
        {
            if (_workbook is null)
            {
                return false;
            }

            try
            {
                return (bool)_workbook!.ReadOnly;
            }
            catch
            {
                return false;
            }
        }
    }

    public int SheetCount => _workbook is null ? 0 : (int)_workbook.Worksheets.Count;

    public string? SheetName(int sheetIndex)
    {
        if (_workbook is null)
        {
            return null;
        }

        try
        {
            return (string?)_workbook.Worksheets[sheetIndex].Name;
        }
        catch
        {
            return null;
        }
    }

    public int FindSheetIndex(string name)
    {
        if (_workbook is null)
        {
            return 0;
        }

        var count = (int)_workbook.Worksheets.Count;
        for (var i = 1; i <= count; i++)
        {
            dynamic sheet = _workbook.Worksheets[i];
            var sheetName = (string?)sheet.Name;
            if (string.Equals(sheetName, name, StringComparison.OrdinalIgnoreCase))
            {
                return (int)sheet.Index;
            }
        }

        return 0;
    }

    public int AddSheet(string name)
    {
        EnsureWorkbook();
        dynamic sheet = _workbook!.Worksheets.Add();
        sheet.Name = name;
        return (int)sheet.Index;
    }

    public void RenameSheet(int sheetIndex, string name)
    {
        EnsureWorkbook();
        _workbook!.Worksheets[sheetIndex].Name = name;
    }

    public void DeleteSheet(int sheetIndex)
    {
        EnsureWorkbook();
        dynamic sheet = _workbook!.Worksheets[sheetIndex];
        sheet.Delete();
    }

    public int LastRowUsed(int sheetIndex)
    {
        EnsureWorkbook();
        dynamic sheet = _workbook!.Worksheets[sheetIndex];
        dynamic used = sheet.UsedRange;
        var lastRow = (int)used.Row + (int)used.Rows.Count - 1;

        // Пустой лист: UsedRange всё равно возвращает A1 — проверяем значение.
        if (lastRow <= 1 && IsEmptyValue(RawValue(sheetIndex, 1, 1)))
        {
            return 0;
        }

        return Math.Max(1, lastRow);
    }

    public string ReadText(int sheetIndex, int row, int column) =>
        ExcelCellReader.ReadText(RawValue(sheetIndex, row, column));

    public string ReadTime(int sheetIndex, int row, int column) =>
        ExcelCellReader.ReadTime(RawValue(sheetIndex, row, column));

    public object? ReadRawValue(int sheetIndex, int row, int column) =>
        RawValue(sheetIndex, row, column);

    public object?[,]? ReadRangeValues(int sheetIndex, int firstRow, int firstColumn, int lastRow, int lastColumn)
    {
        EnsureWorkbook();

        var rows = lastRow - firstRow + 1;
        var cols = lastColumn - firstColumn + 1;
        if (rows <= 0 || cols <= 0)
        {
            return null;
        }

        object raw;
        try
        {
            dynamic sheet = _workbook!.Worksheets[sheetIndex];
            dynamic range = sheet.Range(ToCellAddress(firstRow, firstColumn) + ":" + ToCellAddress(lastRow, lastColumn));
            raw = range.Value;
        }
        catch
        {
            return null;
        }

        var result = new object?[rows, cols];
        if (rows == 1 && cols == 1)
        {
            result[0, 0] = IsEmptyValue(raw) ? null : raw;
            return result;
        }

        // Диапазон из нескольких ячеек: Range.Value возвращает массив с индексами
        // [1..rows, 1..cols]. Копируем в наш 0-based результат одним блоком.
        if (raw is not object[,] values)
        {
            return null;
        }

        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < cols; c++)
            {
                var cell = values[r + 1, c + 1];
                result[r, c] = IsEmptyValue(cell) ? null : cell;
            }
        }

        return result;
    }

    /// <summary>Адрес ячейки Excel, например <c>A1</c>, по 1-based строке и столбцу.</summary>
    private static string ToCellAddress(int row, int column)
    {
        var columnName = string.Empty;
        var index = column;
        while (index > 0)
        {
            var rem = (index - 1) % 26;
            columnName = (char)('A' + rem) + columnName;
            index = (index - 1) / 26;
        }

        return columnName + row.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    public void WriteValue(int sheetIndex, int row, int column, string value)
    {
        EnsureWorkbook();
        dynamic cell = _workbook!.Worksheets[sheetIndex].Cells[row, column];
        // Value2 — «сырое» значение: строка сохраняется как есть, без локального разбора.
        cell.Value2 = value;
    }

    public void WriteText(int sheetIndex, int row, int column, string value)
    {
        EnsureWorkbook();
        dynamic cell = _workbook!.Worksheets[sheetIndex].Cells[row, column];
        cell.NumberFormat = "@";
        cell.Value2 = value;
    }

    public void WriteDate(int sheetIndex, int row, int column, DateTime value)
    {
        EnsureWorkbook();
        dynamic cell = _workbook!.Worksheets[sheetIndex].Cells[row, column];

        var serial = value.ToOADate();

        // Важен порядок: сначала формат ячейки-даты, затем значение. Если ячейка
        // унаследовала текстовый формат «@» или «Общий» (например, от старых/ошибочных
        // записей), Excel при записи числа через Value2 сохранит его как ТЕКСТ — в
        // журнале останутся «непонятные цифры» (серийный номер даты) и формат «Общий».
        // Формат до значения снимает эту ловушку, а ToOADate() даёт число-дату.
        cell.NumberFormat = "dd.MM.yyyy";   // формат «Дата» (не «Общий», не текст)
        cell.Value2 = serial;
        cell.NumberFormat = "dd.MM.yyyy";   // повторно — на случай унаследованного «@»

        // Контроль: если значение всё же осталось текстом (ячейка показывается как
        // «Общий»/цифры) — принудительно пересоздаём ячейку как число-дату.
        var written = cell.Value2;
        if (written is not double && written is not float && written is not int)
        {
            _logger?.Warn(
                $"WriteDate: ячейка {ToCellAddress(row, column)} сохранилась текстом — " +
                "перезаписываю число-дату с форматом «Дата» заново.");
            cell.NumberFormat = "General";
            cell.Value2 = serial;
            cell.NumberFormat = "dd.MM.yyyy";
        }
    }

    public void SetBold(int sheetIndex, int row, int column, bool bold)
    {
        EnsureWorkbook();
        _workbook!.Worksheets[sheetIndex].Cells[row, column].Font.Bold = bold;
    }

    public void InsertRowsAbove(int sheetIndex, int row, int count)
    {
        if (count <= 0)
        {
            return;
        }

        EnsureWorkbook();
        dynamic sheet = _workbook!.Worksheets[sheetIndex];
        dynamic rows = sheet.Range(row + ":" + (row + count - 1));
        rows.Insert(XlShiftDown);
    }

    public void Save()
    {
        EnsureWorkbook();

        if (IsReadOnly)
        {
            // Excel молча «сохраняет» в память и НЕ записывает файл, если книга
            // открыта только для чтения (особенно при подавленных диалогах) —
            // не позволяем отчитаться об успехе, когда изменений в журнале нет.
            _logger?.Error("Save: книга Excel открыта только для чтения — изменения не могут быть сохранены.");

            throw new JournalBusyException(
                "Книга Excel открыта только для чтения — изменения не могут быть сохранены. " +
                "Сейчас журнал редактируется параллельно. Закройте файл у других пользователей " +
                "или подождите и повторите операцию.");
        }

        // Журнал многопользовательский: при сохранении Excel может спросить,
        // чьи данные сохранить при одновременном заполнении. Соглашаемся
        // автоматически — просто сохраняем текущую книгу, ничего не заменяя.
        // Несколько попыток: 0x800A03EC («Невозможно получить свойство Save класса
        // Workbook») бывает при кратковременной блокировке файла антивирусом,
        // OneDrive или ещё не завершившимся предыдущим Excel.
        for (var attempt = 1; attempt <= SaveMaxAttempts; attempt++)
        {
            try
            {
                _logger?.Debug($"Save: сохранение журнала через Excel (попытка {attempt}/{SaveMaxAttempts})...");
                WithAlertsSuppressed(() => _workbook!.Save());
                _logger?.Debug("Save: журнал сохранён через Excel.");
                return;
            }
            catch (COMException ex)
            {
                _logger?.Warn($"Save: не удалось сохранить журнал (попытка {attempt}/{SaveMaxAttempts}): {ex.Message}");

                if (attempt == SaveMaxAttempts)
                {
                    // Последний шанс — пересохранить по полному пути (SaveAs):
                    // «восстановленная» Excel'ем книга иногда не пишется обычным Save().
                    var savePath = _filePath ?? (string)_workbook!.FullName;
                    if (!string.IsNullOrEmpty(savePath))
                    {
                        try
                        {
                            WithAlertsSuppressed(() =>
                                _workbook!.SaveAs(savePath, XlFileFormatOpenXmlWorkbook));
                            _logger?.Debug("Save: журнал сохранён через Excel (SaveAs).");
                            return;
                        }
                        catch (Exception saveAsEx)
                        {
                            _logger?.Error("Save: не удалось сохранить журнал и через SaveAs.", saveAsEx);
                            throw new JournalBusyException(
                                "Не удалось сохранить журнал через Excel — файл занят другим процессом или повреждён. " +
                                "Закройте все окна Excel, проверьте, что в диспетчере задач нет процессов EXCEL.EXE, " +
                                "откройте журнал в Excel (при запросе нажмите «Восстановить») и сохраните его один раз, " +
                                "после чего повторите операцию.",
                                saveAsEx);
                        }
                    }

                    throw new JournalBusyException(
                        "Не удалось сохранить журнал через Excel — файл занят другим процессом или повреждён. " +
                        "Закройте все окна Excel, проверьте, что в диспетчере задач нет процессов EXCEL.EXE, " +
                        "и повторите операцию.",
                        ex);
                }

                System.Threading.Thread.Sleep(SaveRetryDelayMs);
            }
        }
    }

    public void SaveAs(string filePath)
    {
        EnsureWorkbook();

        var fullPath = Path.GetFullPath(filePath);
        var directory = Path.GetDirectoryName(fullPath);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        WithAlertsSuppressed(() => _workbook!.SaveAs(fullPath));
        _filePath = fullPath;
    }

    /// <summary>
    /// Запускает VBA-макрос из открытой книги через <c>Application.Run</c>
    /// (позднее связывание, как это делает пользователь в Excel). Книга при этом
    /// правится самим макросом и (обычно) сохраняется им же — в точности как при
    /// ручной работе из файла журнала. Возвращает результат макроса или <c>null</c>.
    /// </summary>
    /// <remarks>
    /// Макрос выполняется в том же экземпляре Excel, где открыта книга:
    /// <list type="bullet">
    /// <item>если журнал уже открыт у пользователя — книга переиспользуется
    /// (<see cref="AdoptWritableWorkbook"/>) и макрос работает прямо в ней, как
    /// VBA-кнопка;</item>
    /// <item>если файл свободен — макрос выполняется в собственном фоновом Excel
    /// (макросы включены через AutomationSecurity при открытии).</item>
    /// </list>
    /// </remarks>
    public object? RunMacro(string macroName, params object?[] parameters)
    {
        EnsureWorkbook();
        if (string.IsNullOrWhiteSpace(macroName))
        {
            throw new ArgumentException("Имя макроса не задано.", nameof(macroName));
        }

        var excel = _excel ?? throw new InvalidOperationException("Excel не запущен.");
        var args = parameters ?? Array.Empty<object?>();

        _logger?.Debug($"RunMacro: вызов макроса '{macroName}' (параметров: {args.Length}).");

        // Application.Run(Macro, Arg1, ...) через позднее связывание требует передавать
        // параметры отдельными аргументами (массив не «раскрывается»). До 5 параметров.
        object? result = args.Length switch
        {
            0 => excel.Run(macroName),
            1 => excel.Run(macroName, args[0]),
            2 => excel.Run(macroName, args[0], args[1]),
            3 => excel.Run(macroName, args[0], args[1], args[2]),
            4 => excel.Run(macroName, args[0], args[1], args[2], args[3]),
            5 => excel.Run(macroName, args[0], args[1], args[2], args[3], args[4]),
            _ => throw new ArgumentException(
                $"Слишком много параметров макроса ({args.Length}). Поддерживается до 5.", nameof(parameters)),
        };

        _logger?.Info($"RunMacro: макрос '{macroName}' выполнен (результат: {FormatMacroResult(result)}).");
        return result;
    }

    /// <summary>Краткое текстовое представление результата макроса для лога.</summary>
    private static string FormatMacroResult(object? result)
    {
        if (result is null || result is System.Reflection.Missing || result is DBNull)
        {
            return "<пусто>";
        }

        try
        {
            return Convert.ToString(result, System.Globalization.CultureInfo.InvariantCulture) ?? "<пусто>";
        }
        catch
        {
            return result.GetType().Name;
        }
    }

    /// <summary>
    /// Временно отключает DisplayAlerts на время действия (сохранение книги)
    /// и возвращает прежнее значение после. В многопользовательском режиме
    /// Excel при сохранении предлагает выбрать, чьи данные сохранить, — так
    /// программа автоматически соглашается, а не ожидает нажатия кнопки.
    /// </summary>
    private void WithAlertsSuppressed(Action action)
    {
        if (_excel is null)
        {
            action();
            return;
        }

        var excel = _excel!;
        var previousAlerts = excel.DisplayAlerts;
        try
        {
            excel.DisplayAlerts = false;
            action();
        }
        finally
        {
            excel.DisplayAlerts = previousAlerts;
        }
    }

    public void Close()
    {
        if (_closed)
        {
            return;
        }

        _closed = true;

        // PID собственного фонового Excel — нужен, чтобы принудительно завершить
        // его, если после Quit он «завис» (например, на невидимом диалоге после
        // неудачного Save) и навсегда блокирует файл журнала.
        var ownedPid = GetOwnedExcelProcessId();

        if (_workbook is not null)
        {
            if (_ownsWorkbook)
            {
                try
                {
                    WithAlertsSuppressed(() => _workbook.Close(false));
                }
                catch
                {
                    // Уже сохранено через Save/SaveAs; диалоги подавлены.
                }
            }

            try
            {
                Marshal.FinalReleaseComObject((object)_workbook);
            }
            catch
            {
                // RCW уже освобождён.
            }

            _workbook = null;
        }

        if (_excel is not null)
        {
            if (_ownsApplication)
            {
                try
                {
                    // DisplayAlerts=false, чтобы Quit не «завис» на невидимом
                    // диалоге (например, когда Excel ждёт, сохранять ли изменения).
                    WithAlertsSuppressed(() =>
                    {
                        _excel.Quit();
                        _logger?.Info("Close: завершение принадлежащего программе фонового Excel (Quit).");
                    });
                }
                catch
                {
                    // Пользователь уже закрыл Excel.
                }
            }

            try
            {
                Marshal.FinalReleaseComObject((object)_excel);
            }
            catch
            {
                // RCW уже освобождён.
            }

            _excel = null;
        }

        // Принудительно освобождаем RCW, чтобы Excel-процесс завершился,
        // если мы его запускали.
        GC.Collect();
        GC.WaitForPendingFinalizers();

        // Если собственный Excel так и не завершился — завершаем его процесс,
        // иначе он навсегда заблокирует файл журнала («журнал не сохраняется»,
        // «файл используется другим процессом»).
        if (ownedPid is not null)
        {
            EnsureProcessExited(ownedPid.Value);
        }
    }

    /// <summary>
    /// PID процесса Excel, запущенного самой программой (по HWND главного окна),
    /// либо <c>null</c>, если Excel не наш или окно недоступно. Только для
    /// «своего» экземпляра (<c>_ownsApplication == true</c>): чужой Excel
    /// пользователя не трогаем.
    /// </summary>
    private uint? GetOwnedExcelProcessId()
    {
        if (_excel is null || !_ownsApplication)
        {
            return null;
        }

        try
        {
            var hwnd = new IntPtr(Convert.ToInt64(_excel.Hwnd, System.Globalization.CultureInfo.InvariantCulture));
            if (hwnd == IntPtr.Zero || GetWindowThreadProcessId(hwnd, out var pid) == 0 || pid == 0)
            {
                return null;
            }

            return pid;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Ожидает завершения процесса (обычно собственного фонового Excel после Quit)
    /// и при необходимости принудительно завершает его. Так файл журнала остаётся
    /// свободным, даже если Excel «завис» на невидимом диалоге.
    /// </summary>
    private static void EnsureProcessExited(uint processId)
    {
        if (processId == 0)
        {
            return;
        }

        try
        {
            using var process = Process.GetProcessById((int)processId);

            process.WaitForExit(3000);
            if (process.HasExited)
            {
                return;
            }

            process.Kill(entireProcessTree: true);
            process.WaitForExit(1500);
        }
        catch (ArgumentException)
        {
            // Процесс уже завершён.
        }
        catch (Exception)
        {
            // Нет прав на завершение / процесс недоступен — оставляем как есть.
        }
    }

    public void Dispose() => Close();

    private void EnsureWorkbook()
    {
        if (_workbook is null)
        {
            throw new InvalidOperationException("Книга Excel не открыта.");
        }
    }

    private object? RawValue(int sheetIndex, int row, int column)
    {
        if (_workbook is null)
        {
            return null;
        }

        try
        {
            // Value (а не Value2): для ячеек с форматом даты/времени возвращает DateTime.
            return _workbook.Worksheets[sheetIndex].Cells[row, column].Value;
        }
        catch
        {
            return null;
        }
    }

    private static bool IsEmptyValue(object? value) =>
        value is null
        || value is System.Reflection.Missing
        || value is DBNull
        || (value is string text && text.Length == 0);
}
