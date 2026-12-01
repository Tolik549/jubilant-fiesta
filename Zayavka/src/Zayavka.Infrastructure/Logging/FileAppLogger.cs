using System.Globalization;

namespace Zayavka.Infrastructure.Logging;

/// <summary>
/// Пишет лог процесса работы приложения в файл. Каждая запись дописывается
/// потокобезопасно (захват блокировки на время записи). При превышении размера
/// файл переименовывается в <c>*.old</c> и начинается новый. Ошибки записи лога
/// не влияют на работу приложения (всё, что не удалось записать, просто пропускается).
/// </summary>
public sealed class FileAppLogger : IAppLogger
{
    /// <summary>Максимальный размер лога до ротации — 5 МБ.</summary>
    public const long DefaultMaxLogBytes = 5L * 1024 * 1024;

    private readonly string _logPath;
    private readonly long _maxLogBytes;
    private readonly object _sync = new();

    /// <summary>
    /// Создаёт логгер. Каталог создаётся при необходимости; доступность записи
    /// проверяется сразу — конструктор бросает исключение, если писать нельзя.
    /// </summary>
    public FileAppLogger(string logPath, long maxLogBytes = DefaultMaxLogBytes)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(logPath);
        _logPath = logPath;
        _maxLogBytes = maxLogBytes;

        var directory = Path.GetDirectoryName(logPath);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        // Пробная запись: если каталог/файл недоступны, ошибку видно сразу.
        File.AppendAllText(logPath, string.Empty);
    }

    /// <summary>
    /// Возвращает рабочий логгер. Файл лога <c>zayavka.log</c> всегда кладётся
    /// в ту же папку, где находится исполняемый файл (exe) — это основное место,
    /// где его ищет пользователь. Если папка exe недоступна для записи (например,
    /// exe запущен с сетевого диска только для чтения), используется запасной
    /// путь (%LOCALAPPDATA%\Zayavka, затем temp) — при этом в самом логе пишется
    /// явное предупреждение, что он сохранён не рядом с exe.
    /// </summary>
    public static IAppLogger CreateDefault()
    {
        var candidates = new List<string>();

        // Основное место — папка с exe (AppContext.BaseDirectory).
        try
        {
            candidates.Add(Path.Combine(AppContext.BaseDirectory, "zayavka.log"));
        }
        catch
        {
        }

        // Запасные пути, если папку exe невозможно записать.
        try
        {
            var appData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (!string.IsNullOrWhiteSpace(appData))
            {
                candidates.Add(Path.Combine(appData, "Zayavka", "zayavka.log"));
            }
        }
        catch
        {
        }

        try
        {
            candidates.Add(Path.Combine(Path.GetTempPath(), "zayavka.log"));
        }
        catch
        {
        }

        var preferredPath = candidates.Count > 0 ? candidates[0] : string.Empty;

        for (var index = 0; index < candidates.Count; index++)
        {
            var path = candidates[index];
            try
            {
                var logger = new FileAppLogger(path);
                logger.Info("Нач��ло журнала работы Zayavka. Файл лога: " + path);
                if (index > 0)
                {
                    logger.Warn(
                        "Не удалось создать файл лога в папке exe: " + preferredPath + ". " +
                        "Файл лога сохранён по запасному пути: " + path);
                }

                return logger;
            }
            catch
            {
                // Каталог/файл недоступны для записи — пробуем следующий путь.
            }
        }

        return NullAppLogger.Instance;
    }

    public void Debug(string message) => Write("DEBUG", message, null);

    public void Info(string message) => Write("INFO", message, null);

    public void Warn(string message) => Write("WARN", message, null);

    public void Error(string message, Exception? exception = null) => Write("ERROR", message, exception);

    private void Write(string level, string message, Exception? exception)
    {
        var timestamp = DateTime.Now.ToString("dd.MM.yyyy HH:mm:ss.fff", CultureInfo.InvariantCulture);
        var text = $"[{timestamp}] [{level,-5}] {message}";
        if (exception is not null)
        {
            text += Environment.NewLine + exception;
        }

        lock (_sync)
        {
            try
            {
                var directory = Path.GetDirectoryName(_logPath);
                if (!string.IsNullOrEmpty(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                RotateIfNeeded();
                File.AppendAllText(_logPath, text + Environment.NewLine);
            }
            catch
            {
                // Запись лога не должна ломать работу приложения.
            }
        }
    }

    private void RotateIfNeeded()
    {
        var info = new FileInfo(_logPath);
        if (!info.Exists || info.Length <= _maxLogBytes)
        {
            return;
        }

        var backupPath = _logPath + ".old";
        File.Delete(backupPath);
        File.Move(_logPath, backupPath);
    }
}