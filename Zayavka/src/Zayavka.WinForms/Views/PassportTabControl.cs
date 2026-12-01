using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using Zayavka.Domain;
using Zayavka.Domain.Abstractions;
using Zayavka.WinForms.Dialogs;
using Zayavka.WinForms.Theming;

namespace Zayavka.WinForms.Views;

/// <summary>
/// Вкладка «Паспорта оборудования»: список паспортов, создание нового,
/// добавление работ (запись в файл паспорта Excel/CSV) и просмотр деталей.
/// </summary>
public sealed class PassportTabControl : UserControl
{
    /// <summary>Минимальная ширина панели списка паспортов.</summary>
    private const int ListPanelMinWidth = 420;

    /// <summary>Минимальная ширина панели журнала работ.</summary>
    private const int DetailsPanelMinWidth = 380;

    private readonly IPassportRepository _repository;

    private readonly ListView _lvPassports = new()
    {
        Dock = DockStyle.Fill,
        View = View.Details,
        FullRowSelect = true,
        MultiSelect = false,
        HideSelection = false,
        GridLines = true,
    };

    private readonly TextBox _txtDetails = new()
    {
        Dock = DockStyle.Fill,
        Multiline = true,
        ReadOnly = true,
        ScrollBars = ScrollBars.Vertical,
        Font = new Font("Consolas", 9F),
    };

    private readonly ToolStripTextBox _txtSearch = new() { Width = 200 };

    /// <summary>
    /// Разделитель «список паспортов / журнал работ». Ширину панели списка можно
    /// менять мышью; при изменении размера окна пропорции сохраняются.
    /// </summary>
    private readonly SplitContainer _split = new()
    {
        Dock = DockStyle.Fill,
        Orientation = Orientation.Vertical,
        FixedPanel = FixedPanel.None,
        SplitterWidth = 6,
    };

    /// <summary>Ширина панели списка, сохранённая между запусками (0 — не задана).</summary>
    private int _savedSplitterDistance;

    private readonly ToolStripStatusLabel _lblStatus = new()
    {
        Spring = true,
        TextAlign = ContentAlignment.MiddleLeft,
    };

    private List<PassportRecord> _allPassports = new();

    public PassportTabControl(IPassportRepository repository)
    {
        _repository = repository ?? throw new ArgumentNullException(nameof(repository));
        BuildUi();
        Load += (_, _) =>
        {
            ApplyInitialSplitterDistance();
            RefreshList();
        };
    }

    /// <summary>
    /// Ширина панели списка паспортов. Используется главным окном, чтобы
    /// запоминать положение разделителя между запусками.
    /// </summary>
    [Browsable(false)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public int SplitterDistance
    {
        get => _split.SplitterDistance;
        set => _savedSplitterDistance = value;
    }

    private void BuildUi()
    {
        _lvPassports.Columns.Add("Паспорт", 220);
        // Ширина -2 = «заполнить остаток»: второй столбец растягивается на всю
        // доступную ширину, поэтому обе колонки таблицы всегда видны целиком.
        _lvPassports.Columns.Add("Последняя работа", -2);
        _lvPassports.SelectedIndexChanged += (_, _) => ShowDetails();

        var toolStrip = new ToolStrip { GripStyle = ToolStripGripStyle.Hidden };
        toolStrip.Items.Add(new ToolStripButton("Указать папку", null, (_, _) => ChooseFolder()));
        toolStrip.Items.Add(new ToolStripButton("Обновить", null, (_, _) => RefreshList()));
        toolStrip.Items.Add(new ToolStripSeparator());
        toolStrip.Items.Add(new ToolStripLabel("Поиск:"));
        _txtSearch.ToolTipText = "Поиск по названию паспорта или последней работе";
        _txtSearch.TextChanged += (_, _) => ApplyFilter();
        toolStrip.Items.Add(_txtSearch);
        toolStrip.Items.Add(new ToolStripButton("Сброс", null, (_, _) => _txtSearch.Text = string.Empty));
        UiTheme.ApplyToolStrip(toolStrip);

        var statusStrip = new StatusStrip();
        statusStrip.Items.Add(_lblStatus);
        UiTheme.ApplyStatusStrip(statusStrip);

        _split.Panel1.Controls.Add(_lvPassports);
        _split.Panel2.Controls.Add(BuildDetailsPanel());

        Controls.Add(_split);
        Controls.Add(toolStrip);
        Controls.Add(statusStrip);
    }

    /// <summary>
    /// Задаёт начальное положение разделителя: сохранённое пользователем или
    /// 55% ширины — так оба столбца списка паспортов видны целиком, а журналу
    /// работ остаётся больше места. Значение ограничивается размерами панелей.
    /// </summary>
    private void ApplyInitialSplitterDistance()
    {
        var width = _split.Width;
        if (width <= ListPanelMinWidth + DetailsPanelMinWidth + _split.SplitterWidth)
        {
            // Панель ещё не получила нормальную ширину — минимальные размеры не
            // задаём: на узком SplitContainer это приводит к исключению.
            return;
        }

        _split.Panel1MinSize = ListPanelMinWidth;
        _split.Panel2MinSize = DetailsPanelMinWidth;

        var minimum = _split.Panel1MinSize;
        var maximum = width - _split.Panel2MinSize - _split.SplitterWidth;
        if (maximum <= minimum)
        {
            return;
        }

        var distance = _savedSplitterDistance > 0 ? _savedSplitterDistance : (int)(width * 0.55);
        _split.SplitterDistance = Math.Clamp(distance, minimum, maximum);
    }

    private Control BuildDetailsPanel()
    {
        var panel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(6) };

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 38,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Padding = new Padding(0, 2, 0, 2),
        };

        buttons.Controls.Add(UiTheme.CreateButton("Создать паспорт", CreatePassport));
        buttons.Controls.Add(UiTheme.CreateButton("Добавить работу", AddWork, primary: true));
        buttons.Controls.Add(UiTheme.CreateButton("Открыть папку", OpenPassportFolder));
        buttons.Controls.Add(UiTheme.CreateButton("Открыть файл", OpenPassportFile));

        panel.Controls.Add(_txtDetails);
        panel.Controls.Add(buttons);
        return panel;
    }

    private void RefreshList()
    {
        try
        {
            _allPassports = _repository.GetAll().ToList();
        }
        catch (Exception ex)
        {
            _allPassports = new List<PassportRecord>();
            MessageBox.Show(this, $"Не удалось прочитать список паспортов: {ex.Message}", "Ошибка",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        ApplyFilter();

        _lblStatus.Text = $"Папка: {_repository.PassportDirectory}   |   Паспортов: {_allPassports.Count}";
    }

    private void ApplyFilter()
    {
        var query = _txtSearch.Text.Trim();

        _lvPassports.BeginUpdate();
        try
        {
            _lvPassports.Items.Clear();

            foreach (var passport in _allPassports)
            {
                if (query.Length > 0 &&
                    passport.Name.IndexOf(query, StringComparison.OrdinalIgnoreCase) < 0 &&
                    passport.LastWork.IndexOf(query, StringComparison.OrdinalIgnoreCase) < 0)
                {
                    continue;
                }

                var item = new ListViewItem(passport.Name) { Tag = passport };
                item.SubItems.Add(passport.LastWork);
                _lvPassports.Items.Add(item);
            }
        }
        finally
        {
            _lvPassports.EndUpdate();
        }

        ShowDetails();
    }

    private PassportRecord? GetSelected() =>
        _lvPassports.SelectedItems.Count > 0
            ? _lvPassports.SelectedItems[0].Tag as PassportRecord
            : null;

    private void ShowDetails()
    {
        var passport = GetSelected();
        if (passport is null)
        {
            _txtDetails.Text = "Выберите паспорт из списка.";
            return;
        }

        var builder = new StringBuilder();
        builder.AppendLine($"Паспорт: {passport.Name}");
        builder.AppendLine($"Папка:   {passport.Path}");
        builder.AppendLine($"Файл:    {passport.PassportFile ?? "не найден (создастся при добавлении работы)"}");
        builder.AppendLine();
        builder.AppendLine("Журнал работ:");
        builder.AppendLine(new string('-', 60));

        var entries = _repository.GetWorkEntries(passport);
        if (entries.Count == 0)
        {
            builder.AppendLine("(записей нет)");
        }
        else
        {
            foreach (var entry in entries)
            {
                builder.AppendLine($"{entry.Date,-12} {entry.WorkName}");
            }
        }

        _txtDetails.Text = builder.ToString();
        _txtDetails.SelectionStart = 0;
    }

    private void ChooseFolder()
    {
        using var dialog = new FolderBrowserDialog
        {
            Description = "Выберите папку с паспортами оборудования",
            UseDescriptionForTitle = true,
            SelectedPath = _repository.PassportDirectory,
        };

        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            _repository.PassportDirectory = dialog.SelectedPath;
            RefreshList();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void CreatePassport()
    {
        var name = InputDialog.Show(this, "Новый паспорт", "Введите название оборудования:");
        if (string.IsNullOrWhiteSpace(name))
        {
            return;
        }

        if (!_repository.TryCreateNew(name, out var record, out var error))
        {
            MessageBox.Show(this, error ?? "Не удалось создать паспорт.", "Ошибка",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        RefreshList();
        SetStatus($"Паспорт «{record?.Name ?? name.Trim()}» создан.");
    }

    private void AddWork()
    {
        var passport = GetSelected();
        if (passport is null)
        {
            MessageBox.Show(this, "Сначала выберите паспорт из списка.", "Добавить работу",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        using var dialog = new AddWorkDialog(passport.Name);
        if (dialog.ShowDialog(this) != DialogResult.OK || dialog.WorkText.Length == 0)
        {
            return;
        }

        try
        {
            if (dialog.HasPeriod)
            {
                _repository.AddWork(passport, new PassportWorkEntry
                {
                    Date = DateTime.Today.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture),
                    WorkName = dialog.WorkText,
                    StartDate = dialog.StartText,
                    EndDate = dialog.EndText,
                });
            }
            else
            {
                _repository.AddWork(passport, dialog.WorkText);
            }

            RefreshList();
            SetStatus($"Запись добавлена в паспорт «{passport.Name}».");
        }
        catch (DuplicatePassportWorkException ex)
        {
            // Такая запись (дата, объём работ, сроки выполнения) уже есть в паспорте.
            SetStatus("Запись уже есть в паспорте — повторно не добавлена.");
            MessageBox.Show(this, ex.Message, "Добавить работу",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this,
                "Не удалось записать работу в файл паспорта.\n\n" + ex.Message +
                "\n\nУбедитесь, что Microsoft Excel установлен, и повторите попытку.",
                "Ошибка записи", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void OpenPassportFolder()
    {
        var passport = GetSelected();
        if (passport is not null)
        {
            OpenInShell(passport.Path);
        }
    }

    private void OpenPassportFile()
    {
        var passport = GetSelected();
        if (passport is null)
        {
            return;
        }

        if (string.IsNullOrEmpty(passport.PassportFile) || !File.Exists(passport.PassportFile))
        {
            MessageBox.Show(this, "Файл паспорта ещё не создан.", "Открыть файл",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        OpenInShell(passport.PassportFile);
    }

    private void OpenInShell(string path)
    {
        try
        {
            Process.Start(new ProcessStartInfo { FileName = path, UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void SetStatus(string message) => _lblStatus.Text = message;
}
