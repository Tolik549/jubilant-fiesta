namespace Zayavka.Domain.Abstractions;

/// <summary>
/// Сервис работы с журналом местных заявок (Excel): импорт открытых заявок,
/// закрытие и продление заявки с записью обратно в файл журнала.
/// </summary>
public interface IRequestJournalService
{
    /// <summary>Путь к файлу журнала заявок (из <c>import_requests_config.ini</c>).</summary>
    string JournalPath { get; set; }

    /// <summary>
    /// Импортирует открытые заявки из журнала. Открытой считается заявка,
    /// у которой пусты столбцы «Разрешение начальника цеха» и
    /// «Комментарий к разрешению».
    /// </summary>
    IReadOnlyList<RequestRecord> ImportOpenRequests();

    /// <summary>
    /// Импортирует все заявки из журнала (открытые и закрытые). Каждая запись
    /// получает статус «ОТКРЫТА» / «ЗАКРЫТА» в зависимости от заполненности
    /// столбцов «Разрешение начальника цеха» и «Комментарий к разрешению».
    /// </summary>
    IReadOnlyList<RequestRecord> ImportAllRequests();

    /// <summary>
    /// Читает заявку по номеру строки журнала (1-based) — актуальные данные
    /// (включая дату фактического окончания/закрытия). Возвращает <c>null</c>,
    /// если строки нет.
    /// </summary>
    RequestRecord? ReadRequest(int sourceRow);

    /// <summary>
    /// Закрывает заявку: проставляет дату/время фактического окончания и
    /// разрешение «Разрешено». Дата/время берутся (как в VBA-макросе) с
    /// приоритетом: дата/время ввода в резерв из журнала (Y/Z), затем указанные
    /// пользователем <paramref name="actualDate"/>/<paramref name="actualTime"/>,
    /// затем текущие дата и время.
    /// </summary>
    void CloseRequest(RequestRecord request, string? actualDate = null, string? actualTime = null);

    /// <summary>
    /// Продлевает заявку: добавляет в конец журнала новую заявку с новой датой
    /// окончания и возвращает её номер.
    /// </summary>
    string ExtendRequest(RequestRecord request, string newEndDate);
}
