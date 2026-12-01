namespace Zayavka.Domain;

/// <summary>
/// Обозначение оборудования из заявки, например «1КЭН-3»
/// (Префикс + Сокращённое диспетчерское наименование + "-" + Номер оборудования).
/// </summary>
public static class EquipmentDescriptor
{
    /// <summary>Строит обозначение из отдельных частей заявки (колонки E/F/G).</summary>
    public static string Build(string? prefix, string? name, string? number)
    {
        var prefixPart = (prefix ?? string.Empty).Trim();
        var namePart = (name ?? string.Empty).Trim();
        var numberPart = (number ?? string.Empty).Trim();

        if (namePart.Length > 0 && numberPart.Length > 0)
        {
            return $"{prefixPart}{namePart}-{numberPart}";
        }

        return (prefixPart + namePart + numberPart).Trim();
    }

    /// <summary>Строит обозначение оборудования из записи заявки.</summary>
    public static string Build(RequestRecord request) =>
        Build(request.Prefix, request.Name, request.Equipment);
}
