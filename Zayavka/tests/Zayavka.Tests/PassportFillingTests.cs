using Zayavka.Domain;
using Zayavka.Domain.Abstractions;
using Zayavka.Infrastructure;
using Zayavka.Infrastructure.Configuration;
using Zayavka.Infrastructure.Csv;
using Zayavka.Infrastructure.Excel;

namespace Zayavka.Tests;

/// <summary>
/// Тесты заполнения паспортов из заявок журнала (<see cref="PassportFilling"/>):
/// в паспорта заносится объём работ только закрытых заявок, открытые не копируются.
/// Логика используется окном «Оборудование по цеху» и утилитой Zayavka.PassportFiller.
/// </summary>
public sealed class PassportFillingTests
{
    [Theory]
    [InlineData("ОТКРЫТА", false)]
    [InlineData("ЗАКРЫТА", true)]
    [InlineData("ПРОДЛЕНА", true)]
    [InlineData("", false)]
    public void IsClosed_RecognizesClosedRequests(string status, bool expected)
    {
        var request = new RequestRecord { Status = status };

        Assert.Equal(expected, PassportFilling.IsClosed(request));
    }

    [Fact]
    public void BuildEntry_UsesActualDate_WhenPresent()
    {
        var request = new RequestRecord
        {
            ActualDate = "20.11.2025",
            EndDate = "15.11.2025",
            Volume = "  Замена подшипника  ",
            StartDate = "01.11.2025",
            StartTime = "08:30",
            ActualTime = "17:00",
            Number = " 42 ",
        };

        var entry = PassportFilling.BuildEntry(request);

        Assert.Equal("20.11.2025", entry.Date);
        Assert.Equal("Замена подшипника", entry.WorkName);
        Assert.Equal("01.11.2025 08:30", entry.StartDate);
        Assert.Equal("20.11.2025 17:00", entry.EndDate);
        Assert.Equal("42", entry.RequestNumber);
    }

    [Fact]
    public void BuildEntry_FallsBackToEndDate_WhenNoActualDate()
    {
        var request = new RequestRecord
        {
            EndDate = "15.11.2025",
            EndTime = "12:00",
            Volume = "Замер вибрации",
        };

        var entry = PassportFilling.BuildEntry(request);

        Assert.Equal("15.11.2025", entry.Date);
        Assert.Equal("15.11.2025 12:00", entry.EndDate);
        Assert.Empty(entry.StartDate);
    }

    [Fact]
    public void FillAll_WritesOnlyClosedRequestsIntoExistingPassport()
    {
        using var fixture = new PassportFixture();

        // Создаём паспорт «1КЭН-3» и закрытую + открытую заявку по нему.
        Assert.True(fixture.Repository.TryCreateNew("1КЭН-3", out var passport, out var error), error);

        var closed = Request("1", "КЭН", "3", "Замена подшипника", "ЗАКРЫТА");
        var open = Request("1", "КЭН", "3", "Незавершённая работа", "ОТКРЫТА");

        var result = PassportFilling.FillAll(fixture.Repository, new[] { closed, open });

        Assert.Equal(1, result.Written);
        Assert.Equal(0, result.Duplicates);
        Assert.Equal(0, result.SkippedNoPassport);
        Assert.Equal(0, result.SkippedNoVolume);
        Assert.Empty(result.Errors);

        var entries = fixture.Repository.GetWorkEntries(passport!);
        Assert.Contains(entries, e => e.WorkName == "Замена подшипника");
        Assert.DoesNotContain(entries, e => e.WorkName == "Незавершённая работа");
    }

    [Fact]
    public void FillAll_SkipsDuplicate_WhenWorkAlreadyInPassport()
    {
        using var fixture = new PassportFixture();

        Assert.True(fixture.Repository.TryCreateNew("1КЭН-3", out var passport, out var error), error);
        var closed = Request("1", "КЭН", "3", "Замена подшипника", "ЗАКРЫТА");

        var first = PassportFilling.FillAll(fixture.Repository, new[] { closed });
        var second = PassportFilling.FillAll(fixture.Repository, new[] { closed });

        Assert.Equal(1, first.Written);
        Assert.Equal(1, second.Duplicates);
        Assert.Equal(1, fixture.Repository.GetWorkEntries(passport!).Count(e => e.WorkName == "Замена подшипника"));
    }

    [Fact]
    public void FillAll_CountsClosedWithoutPassportAndWithoutVolume()
    {
        using var fixture = new PassportFixture();

        var noPassport = Request("9", "XXX", "9", "Работа без паспорта", "ЗАКРЫТА");
        var noVolume = new RequestRecord
        {
            Status = "ЗАКРЫТА",
            Prefix = "1",
            Name = "КЭН",
            Equipment = "3",
            Volume = "  ",
        };

        var result = PassportFilling.FillAll(fixture.Repository, new[] { noPassport, noVolume });

        Assert.Equal(0, result.Written);
        Assert.Equal(1, result.SkippedNoPassport);
        Assert.Equal(1, result.SkippedNoVolume);
    }

    private static RequestRecord Request(string prefix, string name, string equipment, string volume, string status) =>
        new()
        {
            Status = status,
            Prefix = prefix,
            Name = name,
            Equipment = equipment,
            Volume = volume,
            Number = "10",
        };

    /// <summary>
    /// Временная папка паспортов с репозиторием на ClosedXML-хранилище
    /// (работает на любой ОС, Microsoft Excel не требуется).
    /// </summary>
    private sealed class PassportFixture : IDisposable
    {
        private readonly string _root;

        public PassportFixture()
        {
            _root = Path.Combine(Path.GetTempPath(), "zayavka_filling_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_root);

            var config = new IniAppConfig(
                Path.Combine(_root, "passport_config.ini"),
                Path.Combine(_root, "import_requests_config.ini"));
            config.SetPassportDirectory(Path.Combine(_root, "Паспорта оборудования"));

            Repository = new PassportRepository(
                config,
                new IPassportStore[]
                {
                    new ExcelPassportStore(new ClosedXmlWorkbookFactory()),
                    new CsvPassportStore(),
                });
        }

        public PassportRepository Repository { get; }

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
    }
}
