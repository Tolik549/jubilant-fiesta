namespace Zayavka.Domain;

/// <summary>
/// Сопоставление паспортов оборудования с обозначением из заявки
/// (напр. «1КЭН-3»): сначала точное совпадение нормализованных имён
/// (чтобы «1КЭН-1» не давало «1КЭН-10»), затем (если включено) частичное
/// совпадение в обе стороны. Строгий режим (<c>allowPartialMatch = false</c>)
/// возвращает только полные совпадения — используется для колонки «Паспорт»
/// в окне «Оборудование по цеху».
/// </summary>
public static class PassportMatcher
{
    /// <summary>
    /// Находит в заданном списке паспортов те, что соответствуют обозначению
    /// оборудования. Работает только с переданным списком (файлы не читаются),
    /// поэтому подходит для массовой проверки «есть ли паспорт» по строкам списка.
    /// При <paramref name="allowPartialMatch"/>=<c>false</c> возвращаются только
    /// паспорта, чьё имя точно равно обозначению оборудования.
    /// </summary>
    public static IReadOnlyList<PassportRecord> FindByEquipment(
        IReadOnlyList<PassportRecord> passports,
        string equipmentDescriptor,
        bool allowPartialMatch = true)
    {
        ArgumentNullException.ThrowIfNull(passports);

        var descriptor = (equipmentDescriptor ?? string.Empty).Trim();
        if (descriptor.Length == 0 || passports.Count == 0)
        {
            return Array.Empty<PassportRecord>();
        }

        var normalized = NormalizeEquipment(descriptor);

        // 1. Точное совпадение нормализованных имён (чтобы «1КЭН-1» не давал «1КЭН-10»).
        var exact = passports
            .Where(p => string.Equals(NormalizeEquipment(p.Name), normalized, StringComparison.OrdinalIgnoreCase))
            .ToList();

        if (exact.Count > 0 || !allowPartialMatch)
        {
            return exact;
        }

        // 2. Частичное совпадение в обе стороны (как в исходном проекте).
        return passports
            .Where(p =>
            {
                var name = NormalizeEquipment(p.Name);
                return name.Contains(normalized, StringComparison.OrdinalIgnoreCase)
                       || normalized.Contains(name, StringComparison.OrdinalIgnoreCase);
            })
            .ToList();
    }

    /// <summary>Срезает служебный префикс «Паспорт на »/«Паспорт » из названия.</summary>
    public static string NormalizeEquipment(string name)
    {
        var value = (name ?? string.Empty).Trim();

        foreach (var prefix in new[] { "Паспорт на ", "Паспорт " })
        {
            if (value.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                return value[prefix.Length..].Trim();
            }
        }

        return value;
    }
}
