using Zayavka.Domain;
using Zayavka.Domain.Abstractions;
using Zayavka.Infrastructure;
using Zayavka.Infrastructure.Configuration;
using Zayavka.Infrastructure.Csv;
using Zayavka.Infrastructure.Excel;

namespace Zayavka.Tests;

public sealed class PassportRepositoryTests : IDisposable
{
    private readonly string _root;
    private readonly IniAppConfig _config;
    private readonly PassportRepository _repository;

    public PassportRepositoryTests()
    {
        _root = Path.Combine(Path.GetTempPath(), "zayavka_repo_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_root);

        _config = new IniAppConfig(Path.Combine(_root, "passport_config.ini"));
        _config.SetPassportDirectory(Path.Combine(_root, "Паспорта"));

        _repository = new PassportRepository(
            _config,
            new IPassportStore[] { new ExcelPassportStore(new ClosedXmlWorkbookFactory()), new CsvPassportStore() },
            () => new DateTime(2025, 11, 3));
    }

    public void Dispose()
    {
        try
        {
            Directory.Delete(_root, recursive: true);
        }
        catch
        {
            // Игнорируем проблемы очистки временных файлов.
        }
    }

    [Fact]
    public void PassportDirectory_IsPersistedToIniFile()
    {
        var saved = File.ReadAllText(_config.ConfigPath);

        Assert.Contains(_config.PassportDirectory, saved);
        Assert.Contains("passport_config.ini", _config.ConfigPath);
    }

    [Fact]
    public void TryCreateNew_CreatesFolderAndExcelPassport()
    {
        var created = _repository.TryCreateNew("1МНР-1", out var record, out var error);

        Assert.True(created, error);
        Assert.NotNull(record);
        Assert.Equal("Паспорт на 1МНР-1", record!.Name);
        Assert.Equal(Path.Combine(_config.PassportDirectory, "Паспорт на 1МНР-1"), record.Path);
        Assert.NotNull(record.PassportFile);
        Assert.True(File.Exists(record.PassportFile!));
        Assert.EndsWith("1МНР-1.xlsx", record.PassportFile!);
    }

    [Fact]
    public void TryCreateNew_NameWithPassportPrefix_IsNotDoubled()
    {
        var created = _repository.TryCreateNew("Паспорт на 1МНР-2", out var record, out var error);

        Assert.True(created, error);
        Assert.NotNull(record);
        Assert.Equal("Паспорт на 1МНР-2", record!.Name);
        Assert.Equal(Path.Combine(_config.PassportDirectory, "Паспорт на 1МНР-2"), record.Path);
        Assert.EndsWith("1МНР-2.xlsx", record.PassportFile!);
    }

    [Fact]
    public void TryCreateNew_CreatesVibrationAndDocumentsFolders()
    {
        var created = _repository.TryCreateNew("1ВИБ-1", out var record, out var error);

        Assert.True(created, error);
        Assert.NotNull(record);

        Assert.True(Directory.Exists(Path.Combine(record!.Path, PassportRepository.VibrationsFolderName)));
        Assert.True(Directory.Exists(Path.Combine(record.Path, PassportRepository.DocumentsFolderName)));
    }

    [Fact]
    public void AddWork_WhenPassportFileMissing_CreatesVibrationAndDocumentsFolders()
    {
        var folder = Path.Combine(_config.PassportDirectory, "1ВИБ-2");
        Directory.CreateDirectory(folder);

        var record = new PassportRecord { Name = "1ВИБ-2", Path = folder };
        _repository.AddWork(record, "Проверка создания паспорта");

        Assert.True(File.Exists(Path.Combine(folder, "1ВИБ-2.xlsx")));
        Assert.True(Directory.Exists(Path.Combine(folder, PassportRepository.VibrationsFolderName)));
        Assert.True(Directory.Exists(Path.Combine(folder, PassportRepository.DocumentsFolderName)));
    }

    [Fact]
    public void AddWork_WhenPassportFileMissing_NamesFileByEquipmentInPrefixedFolder()
    {
        var folder = Path.Combine(_config.PassportDirectory, "Паспорт на 1ВИБ-3");
        Directory.CreateDirectory(folder);

        var record = new PassportRecord { Name = "Паспорт на 1ВИБ-3", Path = folder };
        _repository.AddWork(record, "Проверка создания паспорта");

        Assert.True(File.Exists(Path.Combine(folder, "1ВИБ-3.xlsx")));
    }

    [Fact]
    public void TryCreateNew_ExistingPassport_ReturnsError()
    {
        _repository.TryCreateNew("1КЭН-1", out _, out _);

        var createdAgain = _repository.TryCreateNew("1КЭН-1", out _, out var error);

        Assert.False(createdAgain);
        Assert.NotNull(error);
    }

    [Fact]
    public void AddWork_WritesIntoExcelFile_AndUpdatesLastWork()
    {
        _repository.TryCreateNew("1КЭН-2", out var record, out _);

        _repository.AddWork(record!, "Замена подшипника");

        var reloaded = _repository.GetAll().Single(p => p.Name == "Паспорт на 1КЭН-2");
        Assert.Equal("Замена подшипника", reloaded.LastWork);

        var entries = _repository.GetWorkEntries(reloaded);
        Assert.Equal(2, entries.Count);
        Assert.Equal("03.11.2025", entries[1].Date);
        Assert.Equal("Замена подшипника", entries[1].WorkName);
    }

    [Fact]
    public void GetAll_ReturnsOnlyFolders()
    {
        _repository.TryCreateNew("1КЭН-3", out _, out _);
        File.WriteAllText(Path.Combine(_config.PassportDirectory, "readme.txt"), "текст");

        var all = _repository.GetAll();

        Assert.Single(all);
        Assert.Equal("Паспорт на 1КЭН-3", all[0].Name);
    }

    [Fact]
    public void FindByEquipment_ExactMatchPreferredOverSubstring()
    {
        _repository.TryCreateNew("Паспорт на 1КЭН-1", out _, out _);
        _repository.TryCreateNew("Паспорт на 1КЭН-10", out _, out _);

        var matches = _repository.FindByEquipment("1КЭН-1");

        var match = Assert.Single(matches);
        Assert.Equal("Паспорт на 1КЭН-1", match.Name);
    }

    [Fact]
    public void FindByEquipment_NoMatches_ReturnsEmpty()
    {
        _repository.TryCreateNew("Паспорт на 1МНР-1", out _, out _);

        Assert.Empty(_repository.FindByEquipment("9XXX-9"));
    }

    [Fact]
    public void AddWork_WithEntry_InsertsChronologically()
    {
        _repository.TryCreateNew("1КЭН-5", out var record, out _);

        _repository.AddWork(record!, new PassportWorkEntry
        {
            Date = "01.10.2025",
            WorkName = "Ранняя работа",
            RequestNumber = "70",
        });

        var entries = _repository.GetWorkEntries(record!);
        Assert.Equal(2, entries.Count);

        // Запись от 01.10.2025 встала раньше стартовой от 03.11.2025.
        Assert.Equal("01.10.2025", entries[0].Date);
        Assert.Equal("Ранняя работа", entries[0].WorkName);
        Assert.Equal("70", entries[0].RequestNumber);
        Assert.Equal("03.11.2025", entries[1].Date);
    }

    [Fact]
    public void AddWork_DuplicateByDateVolumeAndPeriod_Throws()
    {
        _repository.TryCreateNew("1КЭН-7", out var record, out _);

        var entry = new PassportWorkEntry
        {
            Date = "01.10.2025",
            WorkName = "Замена подшипника",
            StartDate = "01.10.2025 09:00",
            EndDate = "01.10.2025 12:00",
            RequestNumber = "70",
        };

        _repository.AddWork(record!, entry);

        var exception = Assert.Throws<DuplicatePassportWorkException>(() => _repository.AddWork(record!, entry));
        Assert.Same(record!, exception.Passport);
        Assert.Equal(entry.WorkName, exception.Entry.WorkName);

        // Стартовая запись + одна внесённая: повторно ничего не добавлено.
        Assert.Equal(2, _repository.GetWorkEntries(record!).Count);
    }

    [Fact]
    public void AddWork_SameWorkButDifferentDate_IsNotDuplicate()
    {
        _repository.TryCreateNew("1КЭН-8", out var record, out _);

        var entry1 = new PassportWorkEntry { Date = "01.10.2025", WorkName = "Замена подшипника" };
        var entry2 = new PassportWorkEntry { Date = "02.10.2025", WorkName = "Замена подшипника" };

        _repository.AddWork(record!, entry1);
        _repository.AddWork(record!, entry2);

        Assert.Equal(3, _repository.GetWorkEntries(record!).Count);
    }

    [Fact]
    public void AddWork_SameDateAndVolumeButDifferentPeriod_IsNotDuplicate()
    {
        _repository.TryCreateNew("1КЭН-9", out var record, out _);

        var entry1 = new PassportWorkEntry
        {
            Date = "01.10.2025",
            WorkName = "Замена подшипника",
            StartDate = "01.10.2025 09:00",
            EndDate = "01.10.2025 12:00",
        };
        var entry2 = new PassportWorkEntry
        {
            Date = "01.10.2025",
            WorkName = "Замена подшипника",
            StartDate = "02.10.2025 09:00",
            EndDate = "02.10.2025 10:00",
        };

        _repository.AddWork(record!, entry1);
        _repository.AddWork(record!, entry2);

        Assert.Equal(3, _repository.GetWorkEntries(record!).Count);
    }

    [Fact]
    public void AddWork_StringOverload_TwiceSameTextSameDay_Throws()
    {
        _repository.TryCreateNew("1КЭН-10", out var record, out _);

        _repository.AddWork(record!, "Замена подшипника");

        // Регистр и лишние пробелы различием не считаются.
        Assert.Throws<DuplicatePassportWorkException>(() => _repository.AddWork(record!, "  ЗАМЕНА ПОДШИПНИКА "));
    }

    [Fact]
    public void AddWork_NormalizesDateFormats_FromJournal()
    {
        _repository.TryCreateNew("1КЭН-11", out var record, out _);

        _repository.AddWork(record!, new PassportWorkEntry
        {
            Date = "1.10.2025",          // не канонический формат (как из журнала)
            WorkName = "Работа",
            StartDate = "1.10.2025 8:00",
            EndDate = "1.10.2025 12:00",
            RequestNumber = "70",
        });

        var added = _repository.GetWorkEntries(record!).Single(e => e.WorkName == "Работа");
        Assert.Equal("01.10.2025", added.Date);
        Assert.Equal("01.10.2025 8:00", added.StartDate);
        Assert.Equal("01.10.2025 12:00", added.EndDate);
    }

    [Fact]
    public void AddWork_DuplicateDetectedAcrossDateFormats()
    {
        _repository.TryCreateNew("1КЭН-12", out var record, out _);

        _repository.AddWork(record!, new PassportWorkEntry { Date = "03.11.2025", WorkName = "Работа" });

        // «3.11.2025» после нормализации — та же дата, объём тоже совпадает (без учёта регистра).
        Assert.Throws<DuplicatePassportWorkException>(
            () => _repository.AddWork(record!, new PassportWorkEntry { Date = "3.11.2025", WorkName = "работа" }));
    }
}
