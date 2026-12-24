using System.Text;
using Zayavka.Domain.Abstractions;

namespace Zayavka.Infrastructure.Configuration;

/// <summary>
/// Конфигурация приложения на основе ini-файлов рядом с exe:
/// <list type="bullet">
/// <item><c>passport_config.ini</c> — путь к папке паспортов оборудования;</item>
/// <item><c>import_requests_config.ini</c> — путь к файлу журнала заявок.</item>
/// </list>
/// Первая непустая, не комментарная строка файла — значение.
/// </summary>
public sealed class IniAppConfig : IAppConfig
{
    private const string DefaultFolderName = "Паспорта оборудования";

    private readonly string _configPath;
    private readonly string _journalConfigPath;

    public IniAppConfig(string? configPath = null, string? journalConfigPath = null)
    {
        _configPath = configPath ?? Path.Combine(AppContext.BaseDirectory, "passport_config.ini");
        _journalConfigPath = journalConfigPath ?? Path.Combine(AppContext.BaseDirectory, "import_requests_config.ini");
    }

    /// <summary>Путь к файлу конфигурации паспортов (для тестов и диагностики).</summary>
    public string ConfigPath => _configPath;

    /// <summary>Путь к файлу конфигурации журнала заявок (для тестов и диагностики).</summary>
    public string JournalConfigPath => _journalConfigPath;

    public string PassportDirectory => ReadFirstValue(_configPath) ?? DefaultPassportDirectory;

    public string DefaultPassportDirectory =>
        Path.Combine(AppContext.BaseDirectory, DefaultFolderName);

    public void SetPassportDirectory(string path) =>
        WriteValue(_configPath, path,
            "; Путь к папке паспортов оборудования (первая строка — путь).");

    public string JournalPath => ReadFirstValue(_journalConfigPath) ?? string.Empty;

    public void SetJournalPath(string path)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        // Сменой пути не стираем настройки макросов журнала и книгу-макрос — сохраняем их.
        WriteJournalConfig(_journalConfigPath, path,
            JournalCloseMacro, JournalExtendMacro, JournalMacroSavesWorkbook, MacroWorkbookPath);
    }

    public string JournalCloseMacro =>
        ReadKeyValue(_journalConfigPath, "CloseMacro") ?? string.Empty;

    public string JournalExtendMacro =>
        ReadKeyValue(_journalConfigPath, "ExtendMacro") ?? string.Empty;

    public string MacroWorkbookPath =>
        ReadKeyValue(_journalConfigPath, "MacroWorkbookPath") ?? string.Empty;

    public bool JournalMacroSavesWorkbook
    {
        get
        {
            var value = ReadKeyValue(_journalConfigPath, "MacroSavesWorkbook");
            if (string.IsNullOrWhiteSpace(value))
            {
                return true; // по умолчанию — макрос сам сохраняет журнал (как в Excel).
            }

            return string.Equals(value, "true", StringComparison.OrdinalIgnoreCase) || value == "1";
        }
    }

    public void SetJournalMacros(string? closeMacro, string? extendMacro, bool? macroSavesWorkbook = null)
    {
        var path = JournalPath;
        var saves = macroSavesWorkbook ?? JournalMacroSavesWorkbook;
        WriteJournalConfig(_journalConfigPath, path, closeMacro ?? string.Empty,
            extendMacro ?? string.Empty, saves, MacroWorkbookPath);
    }

    public void SetMacroWorkbookPath(string path)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        // Сменой книги-макроса не стираем путь журнала и настройки макросов — сохраняем их.
        WriteJournalConfig(_journalConfigPath, JournalPath, JournalCloseMacro,
            JournalExtendMacro, JournalMacroSavesWorkbook, path);
    }

    /// <summary>
    /// Читает значение ключа <c>Ключ=Значение</c> из ini-файла (без учёта регистра
    /// ключа). Комментарии (<c>;</c>/<c>#</c>) и пустые строки пропускаются.
    /// Возвращает <c>null</c>, если ключа нет.
    /// </summary>
    private static string? ReadKeyValue(string configPath, string key)
    {
        try
        {
            if (File.Exists(configPath))
            {
                foreach (var raw in File.ReadAllLines(configPath))
                {
                    var line = raw.Trim();
                    if (line.Length == 0 || line.StartsWith(';') || line.StartsWith('#'))
                    {
                        continue;
                    }

                    var separator = line.IndexOf('=');
                    if (separator <= 0)
                    {
                        continue;
                    }

                    var lineKey = line[..separator].Trim();
                    if (string.Equals(lineKey, key, StringComparison.OrdinalIgnoreCase))
                    {
                        return line[(separator + 1)..].Trim();
                    }
                }
            }
        }
        catch
        {
            // Повреждённый/недоступный конфиг — используем значение по умолчанию.
        }

        return null;
    }

    /// <summary>
    /// Записывает файл конфигурации журнала: путь — первой строкой (как раньше),
    /// затем необязательные настройки книги-макроса «Импорт заявок»
    /// (MacroWorkbookPath) и макросов (CloseMacro/ExtendMacro/MacroSavesWorkbook).
    /// </summary>
    private static void WriteJournalConfig(
        string configPath, string path, string closeMacro, string extendMacro,
        bool macroSavesWorkbook, string macroWorkbookPath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        var directory = Path.GetDirectoryName(configPath);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        var content = string.Join(Environment.NewLine,
        [
            "; Путь к файлу журнала заявок (первая строка — путь).",
            path,
            "; Путь к книге-макросу «Импорт заявок» (.xlsm с VBA-макросами работы с журналом). Пусто — книга-макрос не используется (встроенная запись).",
            "MacroWorkbookPath=" + macroWorkbookPath,
            "; Имя VBA-макроса закрытия заявки (Application.Run; параметры: номер строки, дата, время). Пусто — встроенная запись.",
            "CloseMacro=" + closeMacro,
            "; Имя VBA-макроса продления заявки (Application.Run; параметры: номер строки, новая дата окончания). Пусто — встроенная запись.",
            "ExtendMacro=" + extendMacro,
            "; Макрос сам сохраняет журнал (true), либо программа сохраняет книгу после вызова (false).",
            "MacroSavesWorkbook=" + (macroSavesWorkbook ? "true" : "false"),
        ]);
        File.WriteAllText(configPath, content, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
    }

    private static string? ReadFirstValue(string configPath)
    {
        try
        {
            if (File.Exists(configPath))
            {
                foreach (var raw in File.ReadAllLines(configPath))
                {
                    var line = raw.Trim();
                    if (line.Length == 0 || line.StartsWith(';') || line.StartsWith('#'))
                    {
                        continue;
                    }

                    return line;
                }
            }
        }
        catch
        {
            // Повреждённый/недоступный конфиг — используем значение по умолчанию.
        }

        return null;
    }

    private static void WriteValue(string configPath, string value, string comment)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(value);

        var directory = Path.GetDirectoryName(configPath);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        var content = comment + Environment.NewLine + value;
        File.WriteAllText(configPath, content, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
    }
}

