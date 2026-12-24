using Zayavka.Infrastructure.Configuration;

namespace Zayavka.Tests;

public sealed class IniAppConfigTests : IDisposable
{
    private readonly string _root;

    public IniAppConfigTests()
    {
        _root = Path.Combine(Path.GetTempPath(), "zayavka_config_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_root);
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

    private IniAppConfig CreateConfig() =>
        new(
            Path.Combine(_root, "passport_config.ini"),
            Path.Combine(_root, "import_requests_config.ini"));

    private string JournalConfigPath => Path.Combine(_root, "import_requests_config.ini");

    [Fact]
    public void Macros_DefaultToEmptyAndSavesWorkbook()
    {
        var config = CreateConfig();
        config.SetJournalPath(@"C:\Журнал.xlsx");

        Assert.Equal(@"C:\Журнал.xlsx", config.JournalPath);
        Assert.Equal(string.Empty, config.JournalCloseMacro);
        Assert.Equal(string.Empty, config.JournalExtendMacro);
        Assert.Equal(string.Empty, config.MacroWorkbookPath);
        Assert.True(config.JournalMacroSavesWorkbook);
    }

    [Fact]
    public void SetMacroWorkbookPath_RoundTripsAndPreservesOtherSettings()
    {
        var config = CreateConfig();
        config.SetJournalPath(@"C:\Журнал.xlsx");
        config.SetJournalMacros("ЗакрытьЗаявку", "ПродлитьЗаявку", false);
        config.SetMacroWorkbookPath(@"C:\Импорт заявок.xlsm");

        Assert.Equal(@"C:\Импорт заявок.xlsm", config.MacroWorkbookPath);
        Assert.Equal(@"C:\Журнал.xlsx", config.JournalPath);
        Assert.Equal("ЗакрытьЗаявку", config.JournalCloseMacro);
        Assert.Equal("ПродлитьЗаявку", config.JournalExtendMacro);
        Assert.False(config.JournalMacroSavesWorkbook);
    }

    [Fact]
    public void SetJournalPath_PreservesMacroWorkbookPath()
    {
        var config = CreateConfig();
        config.SetJournalPath(@"C:\Журнал.xlsx");
        config.SetMacroWorkbookPath(@"C:\Импорт заявок.xlsm");

        config.SetJournalPath(@"\\server\Журнал 2025.xlsx");

        Assert.Equal(@"\\server\Журнал 2025.xlsx", config.JournalPath);
        Assert.Equal(@"C:\Импорт заявок.xlsm", config.MacroWorkbookPath);
    }

    [Fact]
    public void SetJournalMacros_PreservesMacroWorkbookPath()
    {
        var config = CreateConfig();
        config.SetJournalPath(@"C:\Журнал.xlsx");
        config.SetMacroWorkbookPath(@"C:\Импорт заявок.xlsm");
        config.SetJournalMacros("ЗакрытьЗаявку", "ПродлитьЗаявку", false);

        Assert.Equal(@"C:\Импорт заявок.xlsm", config.MacroWorkbookPath);
        Assert.Equal("ЗакрытьЗаявку", config.JournalCloseMacro);
        Assert.Equal("ПродлитьЗаявку", config.JournalExtendMacro);
        Assert.False(config.JournalMacroSavesWorkbook);
    }

    [Fact]
    public void SetJournalMacros_RoundTripsAllValues()
    {
        var config = CreateConfig();
        config.SetJournalPath(@"C:\Журнал.xlsx");
        config.SetJournalMacros("ЗакрытьЗаявку", "ПродлитьЗаявку", false);

        Assert.Equal("ЗакрытьЗаявку", config.JournalCloseMacro);
        Assert.Equal("ПродлитьЗаявку", config.JournalExtendMacro);
        Assert.False(config.JournalMacroSavesWorkbook);
        Assert.Equal(@"C:\Журнал.xlsx", config.JournalPath);
    }

    [Fact]
    public void SetJournalPath_PreservesMacroSettings()
    {
        var config = CreateConfig();
        config.SetJournalPath(@"C:\Журнал.xlsx");
        config.SetJournalMacros("ЗакрытьЗаявку", "ПродлитьЗаявку", true);

        config.SetJournalPath(@"\\server\Журнал 2025.xlsx");

        Assert.Equal(@"\\server\Журнал 2025.xlsx", config.JournalPath);
        Assert.Equal("ЗакрытьЗаявку", config.JournalCloseMacro);
        Assert.Equal("ПродлитьЗаявку", config.JournalExtendMacro);
        Assert.True(config.JournalMacroSavesWorkbook);
    }

    [Fact]
    public void MacroSavesWorkbook_ParsesTrueOneAndFalse()
    {
        var config = CreateConfig();

        File.WriteAllText(JournalConfigPath,
            "C:\\Журнал.xlsx" + Environment.NewLine +
            "CloseMacro=ЗакрытьЗаявку" + Environment.NewLine +
            "ExtendMacro=ПродлитьЗаявку" + Environment.NewLine +
            "MacroSavesWorkbook=1");
        Assert.True(config.JournalMacroSavesWorkbook);

        File.WriteAllText(JournalConfigPath,
            "C:\\Журнал.xlsx" + Environment.NewLine +
            "MacroSavesWorkbook=false");
        Assert.False(config.JournalMacroSavesWorkbook);
    }

    [Fact]
    public void MacroKeys_ParsedCaseInsensitively()
    {
        var config = CreateConfig();
        File.WriteAllText(JournalConfigPath,
            "C:\\Журнал.xlsx" + Environment.NewLine +
            "closemacro=МакросЗакрытия" + Environment.NewLine +
            "extendmacro = МакросПродления");

        Assert.Equal("МакросЗакрытия", config.JournalCloseMacro);
        Assert.Equal("МакросПродления", config.JournalExtendMacro);
    }

    [Fact]
    public void JournalPath_StillReadsFirstNonCommentLine()
    {
        // Старые конфиги содержат только путь — они должны читаться как раньше.
        var config = CreateConfig();
        File.WriteAllText(JournalConfigPath,
            "; Путь к файлу журнала заявок (первая строка — путь)." + Environment.NewLine +
            @"C:\Журнал.xlsx");

        Assert.Equal(@"C:\Журнал.xlsx", config.JournalPath);
        Assert.Equal(string.Empty, config.JournalCloseMacro);
        Assert.True(config.JournalMacroSavesWorkbook);
    }
}
