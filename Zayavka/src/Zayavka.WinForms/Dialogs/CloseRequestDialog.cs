using System.Globalization;
using Zayavka.Domain;
using Zayavka.WinForms.Theming;

namespace Zayavka.WinForms.Dialogs;

/// <summary>
/// Диалог «Закрытие заявки»: дата и время фактического окончания
/// (аналог колонок K/L рабочего листа «Импорт открытых заявок» в VBA-макросе).
/// Поля предзаполнены датой/временем ввода в резерв из журнала (Y/Z), если они
/// есть, иначе — текущими датой и временем. Приоритет при записи в журнал
/// остаётся за датой ввода в резерв (как в макросе).
/// </summary>
internal sealed class CloseRequestDialog : Form
{
    private readonly DateTimePicker _dtDate;
    private readonly DateTimePicker _dtTime;

    public CloseRequestDialog(RequestRecord request, string? reserveDate, string? reserveTime)
    {
        Text = "Закрытие заявки";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(430, 214);
        MinimizeBox = false;
        MaximizeBox = false;
        ShowInTaskbar = false;

        var header = new Label
        {
            Text = $"Заявка №{request.Number} — {request.Volume}",
            Left = 12,
            Top = 10,
            Width = 406,
            Height = 32,
            AutoEllipsis = true,
        };

        var lblDate = new Label { Text = "Дата факт. окончания:", Left = 12, Top = 54, Width = 160, Height = 20 };
        _dtDate = CreatePicker(180, 52, "dd.MM.yyyy", ParseDateOrDefault(reserveDate, DateTime.Today));

        var lblTime = new Label { Text = "Время факт. окончания:", Left = 12, Top = 88, Width = 160, Height = 20 };
        _dtTime = CreatePicker(180, 86, "HH:mm", ParseTimeOrDefault(reserveTime, DateTime.Now));

        var hint = new Label
        {
            Text = "Если в журнале заполнена дата ввода в резерв (Y/Z), " +
                   "для закрытия используется именно она.",
            Left = 12,
            Top = 122,
            Width = 406,
            Height = 30,
            ForeColor = Color.FromArgb(100, 100, 100),
        };

        var okButton = new Button { Text = "Закрыть", DialogResult = DialogResult.OK, Left = 250, Top = 170, Width = 84, Height = 28 };
        var cancelButton = new Button { Text = "Отмена", DialogResult = DialogResult.Cancel, Left = 340, Top = 170, Width = 84, Height = 28 };
        UiTheme.StyleButton(okButton, primary: true);
        UiTheme.StyleButton(cancelButton);

        Controls.AddRange(new Control[]
        {
            header, lblDate, _dtDate, lblTime, _dtTime, hint, okButton, cancelButton,
        });

        AcceptButton = okButton;
        CancelButton = cancelButton;
    }

    /// <summary>Дата фактического окончания в формате журнала <c>dd.MM.yy</c>.</summary>
    public string ActualDateText => _dtDate.Value.ToString("dd.MM.yy", CultureInfo.InvariantCulture);

    /// <summary>Время фактического окончания в формате <c>HH:mm</c>.</summary>
    public string ActualTimeText => _dtTime.Value.ToString("HH:mm", CultureInfo.InvariantCulture);

    private static DateTimePicker CreatePicker(int left, int top, string format, DateTime value) => new()
    {
        Left = left,
        Top = top,
        Width = 238,
        Format = DateTimePickerFormat.Custom,
        CustomFormat = format,
        ShowUpDown = true,
        Value = value,
    };

    private static DateTime ParseDateOrDefault(string? text, DateTime fallback)
    {
        var formats = new[] { "dd.MM.yyyy", "d.M.yyyy", "dd.MM.yy", "d.M.yy" };
        return !string.IsNullOrWhiteSpace(text)
               && DateTime.TryParseExact(text, formats, CultureInfo.InvariantCulture,
                   DateTimeStyles.None, out var parsed)
            ? parsed
            : fallback;
    }

    private static DateTime ParseTimeOrDefault(string? text, DateTime fallback)
    {
        var formats = new[] { "HH:mm", "H:mm" };
        if (!string.IsNullOrWhiteSpace(text)
            && DateTime.TryParseExact(text, formats, CultureInfo.InvariantCulture,
                DateTimeStyles.None, out var parsed))
        {
            return DateTime.Today.Add(parsed.TimeOfDay);
        }

        return fallback;
    }
}
