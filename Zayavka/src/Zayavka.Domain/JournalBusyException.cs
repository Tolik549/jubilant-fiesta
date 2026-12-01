namespace Zayavka.Domain;

/// <summary>
/// Возникает, когда журнал заявок занят параллельным редактированием: файл открыт
/// в Excel на запись другим пользователем (или только для чтения), и записываемую
/// копию получить нельзя. Это временная ситуация — операцию можно повторить
/// через некоторое время.
/// </summary>
public sealed class JournalBusyException : InvalidOperationException
{
    public JournalBusyException(string message)
        : base(message)
    {
    }

    public JournalBusyException(string message, Exception inner)
        : base(message, inner)
    {
    }
}
