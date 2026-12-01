namespace Zayavka.Domain;

/// <summary>
/// Строка отчёта «Оборудование по цеху»: одна единица оборудования в цехе.
/// Количество заявок — число заявок журнала по этому оборудованию в цехе.
/// </summary>
public sealed class EquipmentInfo
{
    public EquipmentInfo(
        string workshop,
        string prefix,
        string name,
        string number,
        string descriptor,
        int requestCount)
    {
        Workshop = workshop;
        Prefix = prefix;
        Name = name;
        Number = number;
        Descriptor = descriptor;
        RequestCount = requestCount;
    }

    /// <summary>Цех (колонка D заявки).</summary>
    public string Workshop { get; }

    /// <summary>Префикс (колонка E заявки).</summary>
    public string Prefix { get; }

    /// <summary>Сокращённое диспетчерское наименование (колонка F заявки).</summary>
    public string Name { get; }

    /// <summary>Номер оборудования (колонка G заявки).</summary>
    public string Number { get; }

    /// <summary>Обозначение оборудования, например «1КЭН-3».</summary>
    public string Descriptor { get; }

    /// <summary>Сколько заявок в цехе относится к этому оборудованию.</summary>
    public int RequestCount { get; }
}

/// <summary>
/// Отчёт «Оборудование по цеху»: список уникальных единиц оборудования,
/// собранный из заявок журнала и отфильтрованный по цеху.
/// </summary>
public sealed class EquipmentReport
{
    private readonly record struct EquipmentKey(string Workshop, string Descriptor);

    private sealed class EquipmentKeyComparer : IEqualityComparer<EquipmentKey>
    {
        public bool Equals(EquipmentKey x, EquipmentKey y) =>
            string.Equals(x.Workshop, y.Workshop, StringComparison.OrdinalIgnoreCase) &&
            string.Equals(x.Descriptor, y.Descriptor, StringComparison.OrdinalIgnoreCase);

        public int GetHashCode(EquipmentKey obj) =>
            StringComparer.OrdinalIgnoreCase.GetHashCode(obj.Workshop) * 397
            ^ StringComparer.OrdinalIgnoreCase.GetHashCode(obj.Descriptor);
    }

    public EquipmentReport(string? workshop, IReadOnlyList<EquipmentInfo> rows)
    {
        Workshop = string.IsNullOrWhiteSpace(workshop) ? "Все цеха" : workshop.Trim();
        Rows = rows;
    }

    /// <summary>Цех, по которому построен отчёт («Все цеха» — без фильтра).</summary>
    public string Workshop { get; }

    /// <summary>Строки отчёта (уникальное оборудование), отсортированы по цеху и обозначению.</summary>
    public IReadOnlyList<EquipmentInfo> Rows { get; }

    /// <summary>
    /// Строит отчёт из заявок журнала: уникальные единицы оборудования,
    /// сгруппированные по цеху и обозначению (Префикс + Наименование + "-" + Номер).
    /// <paramref name="workshop"/> — фильтр по цеху; <c>null</c> или пусто — все цеха.
    /// </summary>
    public static EquipmentReport Build(IEnumerable<RequestRecord> requests, string? workshop)
    {
        if (requests is null)
        {
            throw new ArgumentNullException(nameof(requests));
        }

        var normalizedWorkshop = string.IsNullOrWhiteSpace(workshop) ? null : workshop.Trim();

        var groups = new Dictionary<EquipmentKey, List<RequestRecord>>(new EquipmentKeyComparer());

        foreach (var request in requests)
        {
            var descriptor = EquipmentDescriptor.Build(request);
            if (descriptor.Length == 0)
            {
                continue;
            }

            var requestWorkshop = (request.Workshop ?? string.Empty).Trim();

            if (normalizedWorkshop is not null &&
                !string.Equals(requestWorkshop, normalizedWorkshop, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var key = new EquipmentKey(requestWorkshop, descriptor);
            if (!groups.TryGetValue(key, out var items))
            {
                items = new List<RequestRecord>();
                groups.Add(key, items);
            }

            items.Add(request);
        }

        var rows = groups
            .Select(group => new EquipmentInfo(
                group.Key.Workshop,
                group.Value[0].Prefix.Trim(),
                group.Value[0].Name.Trim(),
                group.Value[0].Equipment.Trim(),
                group.Key.Descriptor,
                group.Value.Count))
            .OrderBy(item => item.Workshop, StringComparer.OrdinalIgnoreCase)
            .ThenBy(item => item.Descriptor, StringComparer.OrdinalIgnoreCase)
            .ToList();

        return new EquipmentReport(normalizedWorkshop, rows);
    }
}
