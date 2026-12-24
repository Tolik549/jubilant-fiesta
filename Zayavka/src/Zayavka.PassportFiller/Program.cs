using System.Diagnostics;
using Zayavka.Domain;
using Zayavka.Domain.Abstractions;
using Zayavka.Infrastructure;
using Zayavka.Infrastructure.Configuration;
using Zayavka.Infrastructure.Csv;
using Zayavka.Infrastructure.Excel;
using Zayavka.Infrastructure.Logging;

namespace Zayavka.PassportFiller;

/// <summary>
/// Консольная утилита автоматического заполнения паспортов оборудования.
/// Кладётся в папку с паспортами и по заданию Планировщика Windows запускается
/// каждый день в 00:00: читает журнал заявок, берёт только закрытые заявки
/// и дозаписывает их объём работ в паспорта (как кнопка «Заполнить паспорта
/// (по списку)» в окне «Оборудование по цеху»). Конфигурация (папка паспортов
/// и путь к журналу) хранится в <c>passport_config.ini</c> и
/// <c>import_requests_config.ini</c> рядом с exe; по умолчанию папка паспортов —
/// папка, где лежит сам exe (утилита размещается в папке паспортов).
/// </summary>
internal static class Program
{
    /// <summary>Имя задания Планировщика Windows для ежедневного заполнения.</summary>
    private const string TaskName = "ZayavkaFillPassportsDaily";

    /// <summary>Время запуска задания — 00:00.</summary>
    private const string TaskStartTime = "00:00";

    /// <summary>Файл лога утилиты (рядом с exe).</summary>
    private const string LogFileName = "zayavka_passport_filler.log";

    /// <summary>Код возврата: настройка не завершена (не указан журнал).</summary>
    private const int ExitNotConfigured = 2;

    private static int Main(string[] args)
    {
        var options = ParseArguments(args);
        if (options.Help)
        {
            PrintHelp();
            return 0;
        }

        var logger = CreateLogger();

        try
        {
            var exeDirectory = AppContext.BaseDirectory;
            logger.Info("Запуск Zayavka.PassportFiller. Версия: " + VersionInfo());
            logger.Info("Каталог запуска (exe): " + exeDirectory);

            if (options.Uninstall)
            {
                UninstallScheduledTask(logger);
                Console.WriteLine("Задание «" + TaskName + "» удалено (если было создано).");
                return 0;
            }

            // Конфиг рядом с exe: passport_config.ini и import_requests_config.ini.
            var config = new IniAppConfig(
                Path.Combine(exeDirectory, "passport_config.ini"),
                Path.Combine(exeDirectory, "import_requests_config.ini"));

            // Папка паспортов: параметр --passports, иначе значение из ini,
            // иначе сама папка, где лежит утилита (она размещается в папке паспортов).
            var passportsDirectory = ResolvePassportsDirectory(options, config);
            config.SetPassportDirectory(passportsDirectory);

            // Путь к журналу: параметр --journal, иначе значение из ini.
            var journalPath = options.JournalPath ?? config.JournalPath;
            if (string.IsNullOrWhiteSpace(journalPath))
            {
                logger.Warn("Путь к журналу заявок не задан.");
                Console.WriteLine(
                    "Не задан путь к файлу журнала заявок." + Environment.NewLine +
                    "Укажите его при первом запуске:" + Environment.NewLine +
                    "  Zayavka.PassportFiller.exe --journal \"путь\\журнал.xlsx\"" + Environment.NewLine +
                    "либо скопируйте import_requests_config.ini из папки основной программы" + Environment.NewLine +
                    "рядом с этим exe.");
                return ExitNotConfigured;
            }

            journalPath = Path.GetFullPath(journalPath);
            config.SetJournalPath(journalPath);

            logger.Info("Папка паспортов: " + passportsDirectory);
            logger.Info("Журнал заявок: " + journalPath);

            // Ежедневное задание 00:00 — регистрируем при --install, а также
            // автоматически при обычном ручном запуске (чтобы после первого
            // запуска заполнение повторялось каждый день само).
            if (options.Install || !options.Silent)
            {
                InstallScheduledTask(Environment.ProcessPath ?? exeDirectory, logger);
            }

            if (!File.Exists(journalPath))
            {
                logger.Error("Файл журнала не найден: " + journalPath);
                Console.WriteLine("Файл журнала не найден: " + journalPath);
                return 1;
            }

            return FillPassports(config, logger);
        }
        catch (Exception ex)
        {
            logger.Error("Неустранимая ошибка утилиты заполнения паспортов.", ex);
            Console.WriteLine("Ошибка: " + ex.Message);
            return 1;
        }
    }

    /// <summary>
    /// Выполняет само заполнение: импортирует все заявки журнала, берёт только
    /// закрытые и дозаписывает их объём работ в паспорта оборудования.
    /// </summary>
    private static int FillPassports(IAppConfig config, IAppLogger logger)
    {
        // Запись в паспорта — через живой Excel (COM) на Windows; на других ОС
        // (запуск утилиты в тестах) — через ClosedXML. Фабрика выбирается
        // автоматически по платформе.
        var passportRepository = new PassportRepository(
            config,
            new IPassportStore[]
            {
                new ExcelPassportStore(),
                new CsvPassportStore(),
            });

        var journalService = new ExcelJournalService(config, logger: logger);

        var requests = journalService.ImportAllRequests();
        var closedCount = requests.Count(PassportFilling.IsClosed);
        logger.Info($"Заявок в журнале: {requests.Count}, закрытых: {closedCount}.");

        var result = PassportFilling.FillAll(passportRepository, requests);

        logger.Info(
            $"Заполнение паспортов: записано {result.Written}, дубликатов {result.Duplicates}, " +
            $"закрытых заявок без паспорта {result.SkippedNoPassport}, ошибок {result.Errors.Count}.");

        Console.WriteLine($"Заполнение паспортов завершено в {DateTime.Now:dd.MM.yyyy HH:mm:ss}:");
        Console.WriteLine($"  записано работ:                {result.Written}");
        Console.WriteLine($"  дубликатов (уже были):         {result.Duplicates}");
        Console.WriteLine($"  закрытых заявок без паспорта:  {result.SkippedNoPassport}");
        Console.WriteLine($"  закрытых заявок без объёма:    {result.SkippedNoVolume}");
        Console.WriteLine($"  ошибок:                        {result.Errors.Count}");

        foreach (var error in result.Errors)
        {
            logger.Error(error);
            Console.WriteLine("  ошибка: " + error);
        }

        return result.Errors.Count == 0 ? 0 : 1;
    }

    /// <summary>
    /// Регистрирует в Планировщике Windows ежедневное задание (каждый день
    /// в 00:00), запускающее этот exe с параметром --silent. Повторная
    /// регистрация (ключ /F) просто обновляет задание, дубликатов не создаёт.
    /// </summary>
    private static void InstallScheduledTask(string exePath, IAppLogger logger)
    {
        logger.Info("Регистрация задания планировщика «" + TaskName + "» (ежедневно в " + TaskStartTime + ").");

        // Задание выполняется от текущего пользователя, пока он вошёл в систему
        // (так работает COM-автоматизация Excel). Для сетевых путей это удобно:
        // доступ к папке паспортов и журналу берётся от прав пользователя.
        var arguments =
            $"/Create /F /SC DAILY /ST {TaskStartTime} " +
            $"/TN \"{TaskName}\" " +
            $"/TR \"\\\"{exePath}\\\" --silent\"";

        var output = RunScheduledTask(arguments, logger);
        Console.WriteLine(output.Length == 0
            ? "Задание «" + TaskName + "» зарегистрировано (ежедневно в 00:00)."
            : output.Trim());
    }

    /// <summary>Удаляет задание планировщика (если оно есть).</summary>
    private static void UninstallScheduledTask(IAppLogger logger)
    {
        logger.Info("Удаление задания планировщика «" + TaskName + "».");
        RunScheduledTask($"/Delete /F /TN \"{TaskName}\"", logger);
    }

    /// <summary>Запускает schtasks.exe с заданной командной строкой и возвращает вывод.</summary>
    private static string RunScheduledTask(string arguments, IAppLogger logger)
    {
        try
        {
            var psi = new ProcessStartInfo("schtasks.exe", arguments)
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
            };

            using var process = Process.Start(psi);
            if (process is null)
            {
                return string.Empty;
            }

            var stdout = process.StandardOutput.ReadToEnd();
            var stderr = process.StandardError.ReadToEnd();
            process.WaitForExit();

            if (!string.IsNullOrWhiteSpace(stdout))
            {
                logger.Info("schtasks: " + stdout.Trim());
            }

            if (!string.IsNullOrWhiteSpace(stderr))
            {
                logger.Warn("schtasks: " + stderr.Trim());
            }

            return stdout + stderr;
        }
        catch (Exception ex)
        {
            logger.Error("Не удалось запустить schtasks.exe (Планировщик Windows).", ex);
            Console.WriteLine("Не удалось запустить Планировщик Windows: " + ex.Message);
            return string.Empty;
        }
    }

    /// <summary>Папка паспортов: параметр, затем ini, затем папка exe.</summary>
    private static string ResolvePassportsDirectory(Options options, IniAppConfig config)
    {
        if (!string.IsNullOrWhiteSpace(options.PassportsDirectory))
        {
            return Path.GetFullPath(options.PassportsDirectory);
        }

        if (File.Exists(config.ConfigPath))
        {
            var fromConfig = config.PassportDirectory;
            if (!string.IsNullOrWhiteSpace(fromConfig))
            {
                return Path.GetFullPath(fromConfig);
            }
        }

        // Утилита размещается в папке с паспортами — её собственная папка и есть
        // папка паспортов (в отличие от основной программы, где ini отсутствует).
        return AppContext.BaseDirectory;
    }

    /// <summary>Разбирает параметры командной строки.</summary>
    private static Options ParseArguments(string[] args)
    {
        var options = new Options();
        for (var index = 0; index < args.Length; index++)
        {
            var arg = args[index];
            switch (arg)
            {
                case "--help":
                case "-h":
                case "/?":
                case "-?":
                    options.Help = true;
                    break;

                case "--install":
                    options.Install = true;
                    break;

                case "--uninstall":
                    options.Uninstall = true;
                    break;

                case "--silent":
                    options.Silent = true;
                    break;

                default:
                    if (TryGetOptionValue(args, ref index, "--journal", out var journal))
                    {
                        options.JournalPath = journal;
                    }
                    else if (TryGetOptionValue(args, ref index, "--passports", out var passports))
                    {
                        options.PassportsDirectory = passports;
                    }
                    else
                    {
                        Console.WriteLine("Неизвестный параметр: " + arg + Environment.NewLine);
                        PrintHelp();
                        Environment.Exit(1);
                    }

                    break;
            }
        }

        return options;
    }

    /// <summary>
    /// Читает значение параметра вида <c>--имя=значение</c> или
    /// <c>--имя значение</c>. При отсутствии значения возвращает пустую строку.
    /// </summary>
    private static bool TryGetOptionValue(string[] args, ref int index, string option, out string? value)
    {
        var arg = args[index];
        if (arg.StartsWith(option + "=", StringComparison.Ordinal))
        {
            value = arg[(option.Length + 1)..];
            return true;
        }

        if (!string.Equals(arg, option, StringComparison.Ordinal))
        {
            value = null;
            return false;
        }

        if (index + 1 < args.Length)
        {
            value = args[++index];
        }
        else
        {
            value = string.Empty;
        }

        return true;
    }

    /// <summary>
    /// Создаёт логгер: файл рядом с exe (основное место), при недоступности —
    /// %LOCALAPPDATA%\Zayavka, затем временная папка.
    /// </summary>
    private static IAppLogger CreateLogger()
    {
        var candidates = new List<string>
        {
            Path.Combine(AppContext.BaseDirectory, LogFileName),
        };

        var appData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        if (!string.IsNullOrWhiteSpace(appData))
        {
            candidates.Add(Path.Combine(appData, "Zayavka", LogFileName));
        }

        candidates.Add(Path.Combine(Path.GetTempPath(), LogFileName));

        foreach (var path in candidates)
        {
            try
            {
                return new FileAppLogger(path);
            }
            catch
            {
                // Каталог/файл недоступны — пробуем следующий путь.
            }
        }

        return NullAppLogger.Instance;
    }

    /// <summary>Версия сборки (информационная).</summary>
    private static string VersionInfo()
    {
        var info = typeof(Program).Assembly
            .GetCustomAttributes(typeof(System.Reflection.AssemblyInformationalVersionAttribute), false)
            .OfType<System.Reflection.AssemblyInformationalVersionAttribute>()
            .FirstOrDefault()?.InformationalVersion;

        if (!string.IsNullOrWhiteSpace(info))
        {
            return info;
        }

        return typeof(Program).Assembly.GetName().Version?.ToString(3) ?? string.Empty;
    }

    private static void PrintHelp()
    {
        Console.WriteLine(
            "Заполнение паспортов оборудования из закрытых заявок журнала." + Environment.NewLine +
            Environment.NewLine +
            "Параметры:" + Environment.NewLine +
            "  --journal <файл>     Путь к файлу журнала заявок (.xlsx)." + Environment.NewLine +
            "                       Сохраняется в import_requests_config.ini рядом с exe." + Environment.NewLine +
            "  --passports <папка>  Папка паспортов. Сохраняется в passport_config.ini." + Environment.NewLine +
            "                       По умолчанию — папка, где лежит этот exe." + Environment.NewLine +
            "  --install            Регистрирует ежедневное задание в Планировщике Windows" + Environment.NewLine +
            "                       (каждый день в 00:00) и запускает заполнение." + Environment.NewLine +
            "  --uninstall          Удаляет задание планировщика." + Environment.NewLine +
            "  --silent             Для задания планировщика (без повторной регистрации задания)." + Environment.NewLine +
            "  --help               Эта справка." + Environment.NewLine +
            Environment.NewLine +
            "Пример первого запуска:" + Environment.NewLine +
            "  Zayavka.PassportFiller.exe --journal \"\\\\server\\Журнал.xlsx\" --install" + Environment.NewLine +
            Environment.NewLine +
            "В паспорта заносится объём работ только закрытых заявок; открытые заявки не копируются.");
    }

    /// <summary>Разобранные параметры командной строки.</summary>
    private sealed class Options
    {
        public bool Help { get; set; }

        public bool Install { get; set; }

        public bool Uninstall { get; set; }

        public bool Silent { get; set; }

        public string? JournalPath { get; set; }

        public string? PassportsDirectory { get; set; }
    }
}
