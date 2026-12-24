namespace Zayavka.Domain.Abstractions;

/// <summary>
/// Конфигурация приложения. Путь к папке паспортов хранится в файле
/// <c>passport_config.ini</c> рядом с exe (первая строка — путь).
/// </summary>
public interface IAppConfig
{
    /// <summary>Текущая папка паспортов оборудования.</summary>
    string PassportDirectory { get; }

    /// <summary>Значение по умолчанию, если конфиг не задан.</summary>
    string DefaultPassportDirectory { get; }

    /// <summary>Сохраняет папку паспортов в конфиг.</summary>
    void SetPassportDirectory(string path);

    /// <summary>
    /// Путь к файлу журнала заявок (<c>import_requests_config.ini</c>).
    /// Пустая строка — журнал ещё не выбран.
    /// </summary>
    string JournalPath { get; }

    /// <summary>Сохраняет путь к журналу заявок в конфиг.</summary>
    void SetJournalPath(string path);

    /// <summary>
    /// Имя VBA-макроса журнала для закрытия заявки (вызывается через
    /// <c>Application.Run</c>). Пустая строка — используется встроенная запись.
    /// Параметры, передаваемые макросу: номер строки, дата фактического
    /// окончания (<c>dd.MM.yy</c>), время фактического окончания (<c>HH:mm</c>).
    /// </summary>
    string JournalCloseMacro { get; }

    /// <summary>
    /// Имя VBA-макроса журнала для продления заявки (вызывается через
    /// <c>Application.Run</c>). Пустая строка — используется встроенная запись.
    /// Параметры, передаваемые макросу: номер строки, новая дата окончания
    /// (<c>dd.MM.yy</c>). Макрос должен вернуть номер созданной заявки.
    /// </summary>
    string JournalExtendMacro { get; }

    /// <summary>
    /// Путь к книге-макросу «Импорт заявок» — файлу с VBA-макросами работы с
    /// журналом (обычно <c>.xlsm</c>, в проекте — «Импорт заявок.xlsm»). Когда
    /// задан и файл существует, закрытие и продление заявки выполняются макросами
    /// этой книги через <c>Application.Run</c> (как при ручной работе из Excel):
    /// программа открывает книгу-макрос и вызывает <c>CloseRequestAuto</c> /
    /// <c>ExtendRequestAuto</c> с параметрами (путь к журналу, строка, даты).
    /// Пустая строка — книга-макрос не используется (встроенная запись ячеек).
    /// </summary>
    string MacroWorkbookPath { get; }

    /// <summary>
    /// Сохраняет путь к книге-макросу «Импорт заявок» в конфиг, не меняя путь
    /// к журналу и настройки макросов.
    /// </summary>
    void SetMacroWorkbookPath(string path);

    /// <summary>
    /// Макрос сам сохраняет журнал (<c>true</c>), либо после вызова макроса
    /// программа должна сохранить книгу сама (<c>false</c>). По умолчанию <c>true</c>
    /// — макрос сохраняет книгу так же, как при ручной работе в Excel.
    /// </summary>
    bool JournalMacroSavesWorkbook { get; }

    /// <summary>
    /// Сохраняет настройки макросов журнала в конфиг, не меняя путь к журналу.
    /// Пустой <paramref name="closeMacro"/> / <paramref name="extendMacro"/>
    /// означает «макрос не настроен» (встроенная запись).
    /// </summary>
    void SetJournalMacros(string? closeMacro, string? extendMacro, bool? macroSavesWorkbook = null);
}
