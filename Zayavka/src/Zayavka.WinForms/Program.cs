using System.Reflection;
using Zayavka.Domain.Abstractions;
using Zayavka.Infrastructure;
using Zayavka.Infrastructure.Configuration;
using Zayavka.Infrastructure.Csv;
using Zayavka.Infrastructure.Excel;
using Zayavka.Infrastructure.Logging;

namespace Zayavka.WinForms;

internal static class Program
{
    /// <summary>
    /// Точка входа приложения «Импорт заявок».
    /// </summary>
    [STAThread]
    private static void Main()
    {
        // Настройки приложения по умолчанию (визуальные стили, шрифт и т. п.).
        ApplicationConfiguration.Initialize();

        // Лог процесса работы: открытие/чтение/запись журнала заявок, состояние
        // COM-операций Excel и все ошибки. Пишется в zayavka.log (рядом с exe,
        // иначе в %LOCALAPPDATA%\Zayavka\zayavka.log).
        var logger = FileAppLogger.CreateDefault();

        // Любая необработанная ошибка сохраняется в лог и рядом с exe в error.log,
        // чтобы причину сбоя можно было увидеть, даже если окно не появилось.
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) =>
        {
            logger.Error("Необработанная ошибка интерфейса.", e.Exception);
            ReportFatal(e.Exception);
        };
        AppDomain.CurrentDomain.UnhandledException += (_, e) =>
        {
            var exception = e.ExceptionObject as Exception;
            logger.Error("Необработанная ошибка.", exception);
            ReportFatal(exception);
        };

        try
        {
            logger.Info("Запуск приложения «Импорт заявок». Версия: " + VersionInfo());
            logger.Info("Каталог запуска: " + AppContext.BaseDirectory);

            // Конфиг рядом с exe: passport_config.ini (папка паспортов)
            // и import_requests_config.ini (путь к журналу заявок).
            IAppConfig config = new IniAppConfig();

            // Хранилища паспортов: Excel (запись «точечно» через живой Excel/COM)
            // и CSV (резервный формат).
            var excelWorkbookFactory = new ComExcelWorkbookFactory(logger);

            var passportRepository = new PassportRepository(
                config,
                new IPassportStore[]
                {
                    new ExcelPassportStore(excelWorkbookFactory),
                    new CsvPassportStore(),
                });

            // Сервис журнала заявок (импорт/закрытие/продление) — через живой Excel (COM),
            // чтобы сохранять оформление файла и не мешать многопользовательской работе.
            var journalService = new ExcelJournalService(config, excelWorkbookFactory, logger: logger);

            Application.Run(new MainForm(config, passportRepository, journalService, logger));
        }
        catch (Exception ex)
        {
            logger.Error("Неустранимая ошибка при запуске.", ex);
            ReportFatal(ex);
        }
    }

    /// <summary>Версия сборки информационной версии (для заголовка окна и лога).</summary>
    private static string VersionInfo()
    {
        var info = typeof(Program).Assembly
            .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;

        if (!string.IsNullOrWhiteSpace(info))
        {
            return info;
        }

        return typeof(Program).Assembly.GetName().Version?.ToString(3) ?? string.Empty;
    }

    /// <summary>
    /// Показывает сообщение о неустранимой ошибке и сохраняет подробности
    /// в <c>error.log</c> рядом с exe (если есть права на запись).
    /// </summary>
    private static void ReportFatal(Exception? exception)
    {
        var details = exception?.ToString() ?? "Неизвестная ошибка.";
        var logPath = Path.Combine(AppContext.BaseDirectory, "error.log");

        try
        {
            File.WriteAllText(logPath,
                $"{DateTime.Now:dd.MM.yyyy HH:mm:ss}{Environment.NewLine}{details}{Environment.NewLine}");
        }
        catch
        {
            // Записать журнал не удалось — показываем сообщение как есть.
        }

        MessageBox.Show(
            "Программа не смогла продолжить работу.\n\n" + details +
            $"\n\nПодробности сохранены в файле:\n{logPath}",
            "Импорт заявок — ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }
}
