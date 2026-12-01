namespace Zayavka.Infrastructure.Logging;

/// <summary>Логгер «в никуда» — используется по умолчанию, если лог не нужен/не настроен.</summary>
public sealed class NullAppLogger : IAppLogger
{
    public static readonly IAppLogger Instance = new NullAppLogger();

    private NullAppLogger()
    {
    }

    public void Debug(string message)
    {
    }

    public void Info(string message)
    {
    }

    public void Warn(string message)
    {
    }

    public void Error(string message, Exception? exception = null)
    {
    }
}