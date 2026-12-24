using System.Globalization;
using Zayavka.Domain.Abstractions;

namespace Zayavka.Domain;

/// <summary>
/// Результат массового заполнения паспортов из заявок журнала.
/// </summary>
/// <param name="Written">Записей успешно добавлено в паспорта.</param>
/// <param name="Duplicates">Повторных записей (уже были в паспорте) пропущено.</param>
/// <param name="SkippedNoPassport">Закрытых заявок с объёмом работ, для которых не найден паспорт.</param>
/// <param name="SkippedNoVolume">Закрытых заявок без объёма работ.</param>
/// <param name="Errors">Ошибки записи по паспортам.</param>
public sealed record PassportFillResult(
    int Written,
    int Duplicates,
    int SkippedNoPassport,
    int SkippedNoVolume,
    IReadOnlyList<string> Errors);

/// <summary>
/// Общие операции заполнения паспортов оборудования из заявок журнала.
/// Используются и окном «Оборудование по цеху» (кнопка «Заполнить паспорта
/// (по списку)»), и отдельной консольной утилитой <c>Zayavka.PassportFiller</c>.
/// В паспорта заносится объём работ только из <b>закрытых</b> заявок — объём
/// открытых заявок в паспорта не копируется.
/// </summary>
public static class PassportFilling
{
    /// <summary>
    /// Заявка считается закрытой, если её статус «ЗАКРЫТА» (в журнале заполнено
    /// «Разрешение начальника цеха» или комментарий) или «ПРОДЛЕНА». Открытая
    /// заявка («ОТКРЫТА») и неизвестный/пустой статус в паспорта не попадают.
    /// </summary>
    public static bool IsClosed(RequestRecord request) =>
        string.Equals(request.Status, "ЗАКРЫТА", StringComparison.Ordinal) ||
        string.Equals(request.Status, "ПРОДЛЕНА", StringComparison.Ordinal);

    /// <summary>
    /// Формирует запись паспорта по заявке (та же логика, что на вкладке
    /// «Импорт заявок»): дата — фактического окончания (U/V), иначе окончания (N/O),
    /// иначе текущая; объём работ; сроки выполнения и номер заявки.
    /// </summary>
    public static PassportWorkEntry BuildEntry(RequestRecord request)
    {
        var recordDate = FirstNonEmpty(
            request.ActualDate,
            request.EndDate,
            DateTime.Today.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture));

        var endDate = FirstNonEmpty(request.ActualDate, request.EndDate);
        var endTime = FirstNonEmpty(request.ActualTime, request.EndTime);

        return new PassportWorkEntry
        {
            Date = recordDate,
            WorkName = request.Volume.Trim(),
            StartDate = Combine(request.StartDate, request.StartTime),
            EndDate = Combine(endDate, endTime),
            RequestNumber = request.Number.Trim(),
        };
    }

    /// <summary>
    /// Заполняет паспорта из закрытых заявок журнала: для каждой закрытой заявки
    /// с объёмом работ находит паспорт по обозначению оборудования (строгое
    /// совпадение) и дозаписывает работу. Повторные записи (дубликаты) пропускаются,
    /// ошибки собираются в результат. Используется консольной утилитой
    /// <c>Zayavka.PassportFiller</c>.
    /// </summary>
    public static PassportFillResult FillAll(
        IPassportRepository passports,
        IReadOnlyList<RequestRecord> requests)
    {
        ArgumentNullException.ThrowIfNull(passports);
        ArgumentNullException.ThrowIfNull(requests);

        var allPassports = passports.GetAll();
        var written = 0;
        var duplicates = 0;
        var skippedNoPassport = 0;
        var skippedNoVolume = 0;
        var errors = new List<string>();

        foreach (var request in requests)
        {
            if (!IsClosed(request))
            {
                continue;
            }

            if (string.IsNullOrWhiteSpace(request.Volume))
            {
                skippedNoVolume++;
                continue;
            }

            var descriptor = EquipmentDescriptor.Build(request);
            if (descriptor.Length == 0)
            {
                skippedNoPassport++;
                continue;
            }

            // Строгое совпадение: паспорт должен точно соответствовать обозначению
            // оборудования (как в окне «Оборудование по цеху»), без частичного поиска.
            var passport = PassportMatcher
                .FindByEquipment(allPassports, descriptor, allowPartialMatch: false)
                .FirstOrDefault();
            if (passport is null)
            {
                skippedNoPassport++;
                continue;
            }

            var entry = BuildEntry(request);
            try
            {
                passports.AddWork(passport, entry);
                written++;
            }
            catch (DuplicatePassportWorkException)
            {
                duplicates++;
            }
            catch (Exception ex)
            {
                errors.Add($"заявка №{request.Number} → «{passport.Name}»: {ex.Message}");
            }
        }

        return new PassportFillResult(written, duplicates, skippedNoPassport, skippedNoVolume, errors);
    }

    private static string Combine(string? date, string? time)
    {
        var datePart = (date ?? string.Empty).Trim();
        var timePart = (time ?? string.Empty).Trim();

        if (datePart.Length == 0)
        {
            return string.Empty;
        }

        return timePart.Length == 0 ? datePart : $"{datePart} {timePart}";
    }

    private static string FirstNonEmpty(params string?[] values)
    {
        foreach (var value in values)
        {
            if (!string.IsNullOrWhiteSpace(value))
            {
                return value.Trim();
            }
        }

        return string.Empty;
    }
}
