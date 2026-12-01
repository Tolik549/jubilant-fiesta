using System.Globalization;
using System.Text;

namespace Zayavka.WinForms.Configuration;

/// <summary>
/// Размер и положение главного окна, сохранённые между запусками:
/// границы обычного (нераспахнутого) окна и ширина панели списка паспортов.
/// </summary>
internal sealed record WindowPlacement(Rectangle Bounds, int SplitterDistance);

/// <summary>
/// Хранит размер/положение главного окна в файле <c>window_config.ini</c>
/// рядом с exe (формат «ключ=значение», первая строка — комментарий).
/// Ошибки чтения/записи игнорируются: недоступный файл не мешает запуску.
/// </summary>
internal sealed class WindowPlacementStore
{
    private const string FileName = "window_config.ini";

    private readonly string _path;

    public WindowPlacementStore(string? path = null) =>
        _path = path ?? Path.Combine(AppContext.BaseDirectory, FileName);

    /// <summary>Читает сохранённые параметры окна; <c>null</c>, если файла ещё нет.</summary>
    public WindowPlacement? Load()
    {
        try
        {
            if (!File.Exists(_path))
            {
                return null;
            }

            var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var raw in File.ReadAllLines(_path))
            {
                var line = raw.Trim();
                if (line.Length == 0 || line.StartsWith(';') || line.StartsWith('#'))
                {
                    continue;
                }

                var separator = line.IndexOf('=');
                if (separator <= 0)
                {
                    continue;
                }

                values[line[..separator].Trim()] = line[(separator + 1)..].Trim();
            }

            if (!values.TryGetValue("width", out var widthText) ||
                !values.TryGetValue("height", out var heightText) ||
                !int.TryParse(widthText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var width) ||
                !int.TryParse(heightText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var height))
            {
                return null;
            }

            return new WindowPlacement(
                new Rectangle(ReadInt(values, "left"), ReadInt(values, "top"), width, height),
                ReadInt(values, "splitter"));
        }
        catch
        {
            return null;
        }
    }

    /// <summary>Запоминает текущие размеры окна и ширину панели списка паспортов.</summary>
    public void Save(Form form, int splitterDistance)
    {
        try
        {
            // Если окно закрыли развёрнутым или свёрнутым, запоминаем его обычные
            // (восстановленные) границы — при следующем запуске окно не разворачивается.
            var bounds = form.WindowState == FormWindowState.Normal ? form.Bounds : form.RestoreBounds;
            if (bounds.Width < 400 || bounds.Height < 300)
            {
                return;
            }

            var lines = new[]
            {
                "; Размер и положение окна «Импорт заявок» (файл создаётся автоматически).",
                $"left={bounds.Left.ToString(CultureInfo.InvariantCulture)}",
                $"top={bounds.Top.ToString(CultureInfo.InvariantCulture)}",
                $"width={bounds.Width.ToString(CultureInfo.InvariantCulture)}",
                $"height={bounds.Height.ToString(CultureInfo.InvariantCulture)}",
                $"splitter={splitterDistance.ToString(CultureInfo.InvariantCulture)}",
            };

            var directory = Path.GetDirectoryName(_path);
            if (!string.IsNullOrEmpty(directory))
            {
                Directory.CreateDirectory(directory);
            }

            File.WriteAllLines(_path, lines, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        }
        catch
        {
            // Нет прав на запись рядом с exe — просто не запоминаем размер окна.
        }
    }

    private static int ReadInt(Dictionary<string, string> values, string key) =>
        values.TryGetValue(key, out var text) &&
        int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value)
            ? value
            : 0;
}
