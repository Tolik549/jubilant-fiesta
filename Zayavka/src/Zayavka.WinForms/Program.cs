using Zayavka.Domain.Abstractions;
using Zayavka.Infrastructure;
using Zayavka.Infrastructure.Configuration;
using Zayavka.Infrastructure.Csv;
using Zayavka.Infrastructure.Excel;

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

        // Конфиг рядом с exe: passport_config.ini (папка паспортов)
        // и import_requests_config.ini (путь к журналу заявок).
        IAppConfig config = new IniAppConfig();

        // Хранилища паспортов: Excel (запись «точечно» через живой Excel/COM)
        // и CSV (резервный формат).
        var excelWorkbookFactory = new ComExcelWorkbookFactory();

        var passportRepository = new PassportRepository(
            config,
            new IPassportStore[]
            {
                new ExcelPassportStore(excelWorkbookFactory),
                new CsvPassportStore(),
            });

        // Сервис журнала заявок (импорт/закрытие/продление) — через живой Excel (COM),
        // чтобы сохранять оформление файла и не мешать многопользовательской работе.
        var journalService = new ExcelJournalService(config, excelWorkbookFactory);

        Application.Run(new MainForm(passportRepository, journalService));
    }
}