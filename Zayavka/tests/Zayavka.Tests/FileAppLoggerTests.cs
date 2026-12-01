using Zayavka.Infrastructure.Logging;

namespace Zayavka.Tests;

public sealed class FileAppLoggerTests : IDisposable
{
    private readonly string _root;

    public FileAppLoggerTests()
    {
        _root = Path.Combine(Path.GetTempPath(), "zayavka_log_" + Guid.NewGuid().ToString("N"));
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
    public void Writes_InfoAndError_WithTimestampLevelMessageAndException()
    {
        var path = Path.Combine(_root, "logs", "zayavka.log");
        var logger = new FileAppLogger(path);

        logger.Info("Заявка №70 закрыта.");
        logger.Error("Ошибка открытия журнала.", new InvalidOperationException("Файл занят."));

        Assert.True(File.Exists(path));
        var text = File.ReadAllText(path);

        Assert.Contains("INFO", text);
        Assert.Contains("Заявка №70 закрыта.", text);
        Assert.Contains("ERROR", text);
        Assert.Contains("Ошибка открытия журнала.", text);
        Assert.Contains("Файл занят.", text);
        Assert.Contains("InvalidOperationException", text);
    }

    [Fact]
    public void Rotates_WhenFileExceedsMaxSize()
    {
        var path = Path.Combine(_root, "zayavka.log");
        var logger = new FileAppLogger(path, maxLogBytes: 64);

        // Каждая запись больше лимита — уже вторая запись должна увести
        // первую во вспомогательный файл *.old.
        logger.Info(new string('x', 200) + " первый");
        logger.Info(new string('y', 200) + " второй");

        Assert.True(File.Exists(path));
        Assert.True(File.Exists(path + ".old"));
    }

    [Fact]
    public void CreateDefault_ReturnsAtLeastNullLogger()
    {
        // Гарантия: даже без прав на запись создаётся безопасный логгер.
        var logger = FileAppLogger.CreateDefault();
        Assert.NotNull(logger);

        // Запись любым из допустимых уровней не должна бросать исключений.
        logger.Debug("debug");
        logger.Info("info");
        logger.Warn("warn");
        logger.Error("error", new Exception("boom"));
    }
}