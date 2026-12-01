namespace Zayavka.Infrastructure.Logging;

/// <summary>
/// Логгер процесса работы приложения (прежде всего — журнала заявок). Нужен,
/// чтобы понять, на каком шаге и почему возникает ошибка открытия/чтения/записи
/// журнала, даже если пользователь не сохранил текст сообщения на экране.
/// </summary>
public interface IAppLogger
{
    /// <summary>Вспомогательные/технические подробности (переключение на COM, режим открытия книги).</summary>
    void Debug(string message);

    /// <summary>Обычные операции (импорт, закрытие, продление, открытие журнала).</summary>
    void Info(string message);

    /// <summary>Ожидаемые ситуации, требующие внимания (журнал занят, файл не найден).</summary>
    void Warn(string message);

    /// <summary>Ошибка с деталями исключения.</summary>
    void Error(string message, Exception? exception = null);
}