namespace Zayavka.Domain;

/// <summary>
/// Возникает при попытке повторно записать в паспорт работу, которая уже внесена:
/// совпадают дата записи, объём работ (наименование) и сроки выполнения
/// (начало/окончание работ).
/// </summary>
public sealed class DuplicatePassportWorkException : Exception
{
    public DuplicatePassportWorkException(PassportRecord passport, PassportWorkEntry entry)
        : base($"В паспорте «{passport.Name}» уже есть запись о работе «{entry.WorkName}» от {entry.Date}.")
    {
        Passport = passport;
        Entry = entry;
    }

    /// <summary>Паспорт, в который пытались записать дублирующую запись.</summary>
    public PassportRecord Passport { get; }

    /// <summary>Дублирующая запись, которую пытались добавить.</summary>
    public PassportWorkEntry Entry { get; }
}
