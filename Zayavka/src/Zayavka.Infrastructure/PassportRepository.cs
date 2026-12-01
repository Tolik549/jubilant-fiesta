using System.Globalization;
using Zayavka.Domain;
using Zayavka.Domain.Abstractions;

namespace Zayavka.Infrastructure;

/// <summary>
/// Репозиторий паспортов оборудования. Сканирует подпапки верхнего уровня папки
/// паспортов (имя подпапки = название паспорта) и ведёт записи в файл паспорта
/// (Excel — приоритетный формат, CSV — резервный). Новые паспорта создаются
/// со структурой «папка „Паспорт на &lt;оборудование&gt;“ + файл Excel
/// „&lt;оборудование&gt;.xlsx“ + подпапки „Вибрация“ и „Документы“».
/// </summary>
public sealed class PassportRepository : IPassportRepository
{
    /// <summary>
    /// Имя файла паспорта Excel по умолчанию (запасной вариант, когда название
    /// оборудования не заканчивается расширением; новые паспорта используют
    /// файл «&lt;оборудование&gt;.xlsx», а это имя поддерживается для поиска старых).
    /// </summary>
    public const string DefaultExcelFileName = "паспорт.xlsx";

    /// <summary>Имя подпапки с замерами вибрации в папке паспорта.</summary>
    public const string VibrationsFolderName = "Вибрация";

    /// <summary>Имя подпапки с документами в папке паспорта.</summary>
    public const string DocumentsFolderName = "Документы";

    private static readonly string[] PassportFileNames =
    {
        "паспорт.xlsx",
        "паспорт.xlsm",
        "паспорт.csv",
    };

    private readonly IAppConfig _config;
    private readonly IReadOnlyList<IPassportStore> _stores;
    private readonly Func<DateTime> _today;

    public PassportRepository(
        IAppConfig config,
        IEnumerable<IPassportStore> stores,
        Func<DateTime>? todayProvider = null)
    {
        _config = config ?? throw new ArgumentNullException(nameof(config));
        _stores = (stores ?? throw new ArgumentNullException(nameof(stores))).ToList();
        _today = todayProvider ?? (() => DateTime.Today);
    }

    public string PassportDirectory
    {
        get => _config.PassportDirectory;
        set => _config.SetPassportDirectory(value);
    }

    public IReadOnlyList<PassportRecord> GetAll()
    {
        var directory = PassportDirectory;
        if (!Directory.Exists(directory))
        {
            return Array.Empty<PassportRecord>();
        }

        var result = new List<PassportRecord>();

        List<string> subFolders;
        try
        {
            subFolders = Directory.EnumerateDirectories(directory)
                .OrderBy(Path.GetFileName, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }
        catch
        {
            return result;
        }

        foreach (var subFolder in subFolders)
        {
            var record = new PassportRecord
            {
                Name = Path.GetFileName(subFolder),
                Path = subFolder,
            };

            record.PassportFile = FindPassportFile(subFolder);
            record.LastWork = GetLastWork(record.PassportFile);
            result.Add(record);
        }

        return result;
    }

    public IReadOnlyList<PassportWorkEntry> GetWorkEntries(PassportRecord passport)
    {
        ArgumentNullException.ThrowIfNull(passport);

        var file = ResolveExistingFile(passport);
        var store = file is null ? null : FindStore(file);
        if (file is null || store is null)
        {
            return Array.Empty<PassportWorkEntry>();
        }

        try
        {
            return store.ReadWorkEntries(file);
        }
        catch
        {
            return Array.Empty<PassportWorkEntry>();
        }
    }

    public IReadOnlyList<PassportRecord> FindByEquipment(string equipmentDescriptor) =>
        PassportMatcher.FindByEquipment(GetAll(), equipmentDescriptor);


    public bool TryCreateNew(string name, out PassportRecord? record, out string? error)
    {
        record = null;
        error = null;

        var trimmedName = (name ?? string.Empty).Trim();
        if (trimmedName.Length == 0)
        {
            error = "Не задано название паспорта.";
            return false;
        }

        if (trimmedName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
        {
            error = "Название содержит недопустимые символы.";
            return false;
        }

        // Стандартная структура нового паспорта:
        // папка «Паспорт на <оборудование>», внутри — файл Excel
        // «<оборудование>.xlsx» и подпапки «Вибрация»/«Документы».
        var equipmentName = PassportMatcher.NormalizeEquipment(trimmedName);
        if (equipmentName.Length == 0)
        {
            error = "Не задано название оборудования.";
            return false;
        }

        var root = PassportDirectory;

        try
        {
            Directory.CreateDirectory(root);
        }
        catch (Exception ex)
        {
            error = $"Не удалось получить доступ к папке паспортов: {ex.Message}";
            return false;
        }

        var folderName = $"Паспорт на {equipmentName}";
        var folder = Path.Combine(root, folderName);
        if (Directory.Exists(folder))
        {
            error = $"Паспорт «{folderName}» уже существует.";
            return false;
        }

        try
        {
            Directory.CreateDirectory(folder);
            CreateStandardSubfolders(folder);

            var file = Path.Combine(folder, equipmentName + ".xlsx");
            var store = FindStore(file)
                ?? throw new InvalidOperationException($"Нет хранилища для формата «{Path.GetExtension(file)}».");

            store.CreateEmpty(file, new PassportWorkEntry(FormatDate(_today()), "Создание паспорта оборудования"));

            record = new PassportRecord
            {
                Name = folderName,
                Path = folder,
                PassportFile = file,
                LastWork = GetLastWork(file),
            };
            return true;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            return false;
        }
    }

    public void AddWork(PassportRecord passport, string workText)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(workText);
        AddWork(passport, new PassportWorkEntry(FormatDate(_today()), workText.Trim()));
    }

    public void AddWork(PassportRecord passport, PassportWorkEntry entry)
    {
        ArgumentNullException.ThrowIfNull(passport);
        ArgumentNullException.ThrowIfNull(entry);

        // Нормализуем даты к единому формату «дд.ММ.гггг»: даты из журнала могут быть
        // в разных форматах, а все записи паспорта должны выглядеть одинаково.
        entry = NormalizeEntry(entry);

        // Не допускаем повторной записи одной и той же работы: проверяем среди уже
        // внесённых записей совпадение по дате, объёму работ и срокам выполнения.
        if (ContainsWork(GetWorkEntries(passport), entry))
        {
            throw new DuplicatePassportWorkException(passport, entry);
        }

        var file = EnsurePassportFile(passport);

        var store = FindStore(file)
            ?? throw new InvalidOperationException($"Формат файла не поддерживается: {file}");

        store.AddWorkEntry(file, entry);
        passport.LastWork = GetLastWork(file);
    }

    /// <summary>
    /// Есть ли среди записей паспорта запись, совпадающая с кандидатом
    /// по дате, объёму работ и срокам выполнения (начало/окончание).
    /// </summary>
    private static bool ContainsWork(IReadOnlyList<PassportWorkEntry> entries, PassportWorkEntry candidate)
    {
        foreach (var entry in entries)
        {
            if (SameField(entry.Date, candidate.Date) &&
                SameField(entry.WorkName, candidate.WorkName) &&
                SameField(entry.StartDate, candidate.StartDate) &&
                SameField(entry.EndDate, candidate.EndDate))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>Сравнение двух текстовых полей без учёта регистра и лишних пробелов.</summary>
    private static bool SameField(string? left, string? right) =>
        string.Equals((left ?? string.Empty).Trim(), (right ?? string.Empty).Trim(), StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Приводит запись к единому формату дат («дд.ММ.гггг»): даты из журнала бывают
    /// с разным количеством цифр («1.10.2025», «03.11.25»), а в паспорте все записи
    /// должны выглядеть и сравниваться одинаково.
    /// </summary>
    private static PassportWorkEntry NormalizeEntry(PassportWorkEntry entry) =>
        new()
        {
            Date = NormalizeDate(entry.Date),
            WorkName = (entry.WorkName ?? string.Empty).Trim(),
            StartDate = NormalizeDateTime(entry.StartDate),
            EndDate = NormalizeDateTime(entry.EndDate),
            RequestNumber = (entry.RequestNumber ?? string.Empty).Trim(),
        };

    /// <summary>Приводит дату к виду «дд.ММ.гггг» (если формат распознаётся).</summary>
    private static string NormalizeDate(string? value)
    {
        var text = (value ?? string.Empty).Trim();
        if (text.Length == 0)
        {
            return string.Empty;
        }

        var formats = new[] { "dd.MM.yyyy", "d.M.yyyy", "dd.MM.yy", "d.M.yy" };
        return DateTime.TryParseExact(text, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var date)
            ? date.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture)
            : text;
    }

    /// <summary>Приводит «дд.ММ.гггг [чч:мм]» к канонической дате (время не меняется).</summary>
    private static string NormalizeDateTime(string? value)
    {
        var text = (value ?? string.Empty).Trim();
        if (text.Length == 0)
        {
            return string.Empty;
        }

        var parts = text.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length == 0)
        {
            return text;
        }

        var datePart = NormalizeDate(parts[0]);
        return parts.Length == 1 ? datePart : $"{datePart} {string.Join(' ', parts.Skip(1))}";
    }

    /// <summary>Возвращает файл паспорта, создавая Excel-файл при его отсутствии.</summary>
    private string EnsurePassportFile(PassportRecord passport)
    {
        var file = ResolveExistingFile(passport);
        if (file is not null)
        {
            return file;
        }

        // Файла нет — создаём Excel-паспорт (приоритетный формат).
        Directory.CreateDirectory(passport.Path);
        CreateStandardSubfolders(passport.Path);

        // Имя файла — по названию оборудования (без служебного префикса «Паспорт на »).
        var equipmentName = PassportMatcher.NormalizeEquipment(passport.Name);
        var fileName = string.IsNullOrEmpty(equipmentName)
            ? DefaultExcelFileName
            : equipmentName + ".xlsx";
        file = Path.Combine(passport.Path, fileName);

        var creator = FindStore(file)
            ?? throw new InvalidOperationException($"Нет хранилища для формата «{Path.GetExtension(file)}».");

        creator.CreateEmpty(file, new PassportWorkEntry(FormatDate(_today()), "Создание паспорта оборудования"));
        passport.PassportFile = file;
        return file;
    }

    private static string? ResolveExistingFile(PassportRecord passport)
    {
        if (!string.IsNullOrEmpty(passport.PassportFile) && File.Exists(passport.PassportFile))
        {
            return passport.PassportFile;
        }

        return FindPassportFile(passport.Path);
    }

    private string GetLastWork(string? file)
    {
        if (string.IsNullOrEmpty(file) || !File.Exists(file))
        {
            return "Нет работ";
        }

        var store = FindStore(file);
        if (store is null)
        {
            return "Нет работ";
        }

        try
        {
            var entries = store.ReadWorkEntries(file);
            if (entries.Count == 0)
            {
                return "Нет работ";
            }

            // Выбираем запись с максимальной датой; при равных датах — 
            // ту, что добавлена позже (ниже в файле, больше индекс строки).
            var best = entries
                .Select((entry, index) => (Entry: entry, Order: ParseDateOrder(entry.Date), Index: index))
                .OrderByDescending(x => x.Order)
                .ThenByDescending(x => x.Index)
                .First();

            return string.IsNullOrWhiteSpace(best.Entry.WorkName) ? "Нет работ" : best.Entry.WorkName;
        }
        catch
        {
            return "Нет работ";
        }
    }

    private IPassportStore? FindStore(string filePath) =>
        _stores.FirstOrDefault(store => store.CanHandle(filePath));

    /// <summary>
    /// Создаёт стандартные подпапки внутри папки паспорта: «Вибрация» и «Документы».
    /// Повторные вызовы безопасны (папки не удаляются и не перезаписываются).
    /// </summary>
    private static void CreateStandardSubfolders(string passportFolder)
    {
        Directory.CreateDirectory(Path.Combine(passportFolder, VibrationsFolderName));
        Directory.CreateDirectory(Path.Combine(passportFolder, DocumentsFolderName));
    }

    private static string? FindPassportFile(string folder)
    {
        if (!Directory.Exists(folder))
        {
            return null;
        }

        // 1. Явно заданные имена (Excel в приоритете).
        foreach (var name in PassportFileNames)
        {
            var candidate = Path.Combine(folder, name);
            if (File.Exists(candidate))
            {
                return candidate;
            }
        }

        // 2. Любой Excel-файл.
        foreach (var pattern in new[] { "*.xlsx", "*.xlsm" })
        {
            var candidate = Directory.EnumerateFiles(folder, pattern)
                .OrderBy(Path.GetFileName, StringComparer.OrdinalIgnoreCase)
                .FirstOrDefault();

            if (candidate is not null)
            {
                return candidate;
            }
        }

        // 3. Любой CSV.
        return Directory.EnumerateFiles(folder, "*.csv")
            .OrderBy(Path.GetFileName, StringComparer.OrdinalIgnoreCase)
            .FirstOrDefault();
    }

    private static string FormatDate(DateTime date) =>
        date.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);

    private static long ParseDateOrder(string value)
    {
        if (DateTime.TryParseExact(
                value,
                "dd.MM.yyyy",
                CultureInfo.InvariantCulture,
                DateTimeStyles.None,
                out var date))
        {
            return date.Ticks;
        }

        return long.MinValue;
    }
}
