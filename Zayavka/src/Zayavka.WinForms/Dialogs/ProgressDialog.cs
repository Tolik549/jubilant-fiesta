using Zayavka.WinForms.Theming;

namespace Zayavka.WinForms.Dialogs;

/// <summary>
/// Окно выполнения длительной операции в окне «Оборудование по цеху»
/// (массовое создание/заполнение паспортов): индикатор прогресса, строка
/// текущего действия и кнопка «Отмена». Показывается немодально поверх
/// владельца (которое на время операции блокируется); обновления прогресса
/// выполняются из цикла операции, а перерисовка — через
/// <see cref="Application.DoEvents"/>.
/// </summary>
internal sealed class ProgressDialog : Form
{
    private readonly ProgressBar _bar = new();
    private readonly Label _label = new();

    /// <summary>Устанавливается в <c>true</c> после нажатия «Отмена»; операция прерывается на следующем шаге.</summary>
    public volatile bool Cancelled;

    public ProgressDialog(string title, string startText)
    {
        Text = title;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(440, 132);
        ShowInTaskbar = false;
        MaximizeBox = false;
        MinimizeBox = false;

        _label.SetBounds(14, 12, ClientSize.Width - 28, 42);
        _label.Text = startText;
        _label.AutoEllipsis = true;

        _bar.SetBounds(14, 58, ClientSize.Width - 28, 20);
        _bar.Minimum = 0;
        _bar.Maximum = 100;
        _bar.Style = ProgressBarStyle.Continuous;

        var cancel = UiTheme.CreateButton("Отмена", () => Cancelled = true);
        cancel.SetBounds(ClientSize.Width - 104, 90, 90, 30);
        CancelButton = cancel;

        Controls.Add(_label);
        Controls.Add(_bar);
        Controls.Add(cancel);
    }

    /// <summary>
    /// Обновляет индикатор (current из total) и текст текущего шага.
    /// Вызывается из цикла массовой операции.
    /// </summary>
    public void SetProgress(int current, int total, string text)
    {
        _bar.Maximum = Math.Max(1, total);
        _bar.Value = Math.Clamp(current, 0, _bar.Maximum);

        if (!string.IsNullOrEmpty(text))
        {
            _label.Text = text;
        }
    }
}