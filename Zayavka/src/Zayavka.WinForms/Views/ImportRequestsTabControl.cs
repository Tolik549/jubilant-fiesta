using System.Globalization;
using Zayavka.Domain;
using Zayavka.Domain.Abstractions;
using Zayavka.Infrastructure.Logging;
using Zayavka.WinForms.Dialogs;
using Zayavka.WinForms.Theming;

namespace Zayavka.WinForms.Views;

/// <summary>
/// Вкладка «Импорт заявок»: импорт открытых заявок из журнала Excel,
/// фильтр по цеху, закрытие и продление заявок с записью обратно в журнал.
/// Перенос логики <c>ImportRequestsTab.pas</c>.
/// </summary>
public sealed class ImportRequestsTabControl : UserControl
{
    private const string AllWorkshops = "Все цеха";

    /// <summary>Цех, который включается фильтром по умолчанию после импорта.</summary>
    private const string DefaultWorkshop = "КТЦ";

    private const string AllStatuses = "Все статусы";
    private const string StatusOpen = "Открытые";
    private const string StatusClosed = "Закрытые";

    /// <summary>Интервал автообновления заявок — 5 минут (как в VBA-макросе).</summary>
    private const int AutoRefreshIntervalMs = 5 * 60 * 1000;

    /// <summary>Задержка перед повтором записи, если журнал занят (параллельное редактирование).</summary>
    private const int JournalBusyRetryDelayMs = 5000;

    /// <summary>Максимум попыток записи при занятом журнале.</summary>
    private const int JournalBusyMaxAttempts = 3;

    private readonly IRequestJournalService _journal;
    private readonly IPassportRepository _passports;
    private readonly IAppConfig _config;
    private readonly IAppLogger _logger;

    /// <summary>
    /// Таймер автообновления: каждые 5 минут заявки молча подтягиваются из
    /// журнала (аналог StartAutoUpdate/ScheduleNextUpdate VBA-макроса). Фильтры
    /// и выделение сохраняются, модальные окна не показываются.
    /// </summary>
    private readonly System.Windows.Forms.Timer _autoRefreshTimer = new() { Interval = AutoRefreshIntervalMs };

    private readonly ListView _lvRequests = new()
    {
        Dock = DockStyle.Fill,
        View = View.Details,
        FullRowSelect = true,
        MultiSelect = false,
        HideSelection = false,
        GridLines = true,
    };

    private readonly ToolStripComboBox _cbWorkshop = new()
    {
        DropDownStyle = ComboBoxStyle.DropDownList,
        Width = 160,
    };

    private readonly ToolStripComboBox _cbStatus = new()
    {
        DropDownStyle = ComboBoxStyle.DropDownList,
        Width = 130,
    };

    private readonly ToolStripTextBox _txtSearch = new() { Width = 180 };

    private readonly ToolStripStatusLabel _lblStatus = new()
    {
        Spring = true,
        TextAlign = ContentAlignment.MiddleLeft,
    };

    private readonly List<RequestRecord> _requests = new();

    /// <summary>
    /// Активный фильтр по оборудованию (обозначение вида «1КЭН-3»). Когда задан —
    /// в списке показываются только заявки по этому оборудованию. <c>null</c> — все.
    /// </summary>
    private string? _equipmentFilter;

    public ImportRequestsTabControl(
        IAppConfig config,
        IRequestJournalService journal,
        IPassportRepository passports,
        IAppLogger? logger = null)
    {
        _config = config ?? throw new ArgumentNullException(nameof(config));
        _journal = journal ?? throw new ArgumentNullException(nameof(journal));
        _passports = passports ?? throw new ArgumentNullException(nameof(passports));
        _logger = logger ?? NullAppLogger.Instance;
        BuildUi();

        // Автообновление каждые 5 минут (как в VBA-макросе). Таймер работает
        // всё время работы приложения, пока выбран журнал; если журнал не выбран —
        // просто ждёт следующей проверки.
        _autoRefreshTimer.Tick += (_, _) => AutoRefresh();
        _autoRefreshTimer.Start();
        Disposed += (_, _) => _autoRefreshTimer.Stop();
    }

    /// <summary>
    /// Автоматический импорт заявок при открытии вкладки «Импорт заявок».
    /// В отличие от кнопки «Импорт» не показывает модальных окон, если журнал
    /// не выбран или файл отсутствует, — оставляет подсказку в строке состояния.
    /// </summary>
    public void ImportIfConfigured()
    {
        var path = _journal.JournalPath;
        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            UpdateStatus("Файл журнала не выбран. Нажмите «Выбрать файл».");
            return;
        }

        Import();
    }

    private void BuildUi()
    {
        _lvRequests.Columns.Add("№ заявки", 80);
        _lvRequests.Columns.Add("Дата подачи", 85);
        _lvRequests.Columns.Add("Префикс", 70);
        _lvRequests.Columns.Add("Оборудование", 90);
        _lvRequests.Columns.Add("Номер", 70);
        _lvRequests.Columns.Add("Объем работ", 360);
        _lvRequests.Columns.Add("Дата окончания", 100);
        _lvRequests.Columns.Add("Статус", 90);
        _lvRequests.Columns.Add("Дата факт. окончания", 120);
        _lvRequests.Columns.Add("Время факт. окончания", 120);
        _lvRequests.Columns.Add("Дата ввода в резерв", 130);
        _lvRequests.Columns.Add("Время ввода в резерв", 130);

        var menu = new ContextMenuStrip();
        menu.Items.Add("Закрыть заявку", null, (_, _) => CloseRequest());
        menu.Items.Add("Продлить заявку", null, (_, _) => ExtendRequest());
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("Копировать объём работ", null, (_, _) => CopyVolume());
        menu.Items.Add("Записать в паспорт", null, (_, _) => WriteToPassport());
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("Сортировать по оборудованию строки", null, (_, _) => FilterBySelectedEquipment());
        menu.Items.Add("Сбросить фильтр по оборудованию", null, (_, _) => ResetEquipmentFilter());
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("Оборудование по цеху…", null, (_, _) => ShowEquipmentByWorkshop());
        _lvRequests.ContextMenuStrip = menu;
        _lvRequests.MouseDown += OnListMouseDown;

        var toolStrip = new ToolStrip { GripStyle = ToolStripGripStyle.Hidden };
        toolStrip.Items.Add(new ToolStripButton("Выбрать файл", null, (_, _) => ChooseJournalFile()));
        toolStrip.Items.Add(new ToolStripButton("Импорт", null, (_, _) => Import()));
        toolStrip.Items.Add(new ToolStripButton("Открыть журнал", null, (_, _) => OpenJournal()));
        toolStrip.Items.Add(new ToolStripButton("Книга-макрос…", null, (_, _) => ChooseMacroWorkbook())
        {
            ToolTipText = "Указать книгу «Импорт заявок» (.xlsm) — её макросами программа закрывает и продлевает заявки",
        });
        toolStrip.Items.Add(new ToolStripSeparator());
        toolStrip.Items.Add(new ToolStripButton("Копировать объём работ", null, (_, _) => CopyVolume()));
        toolStrip.Items.Add(new ToolStripButton("Записать в паспорт", null, (_, _) => WriteToPassport()));
        toolStrip.Items.Add(new ToolStripSeparator());
        toolStrip.Items.Add(new ToolStripLabel("Фильтр по цеху:"));
        _cbWorkshop.SelectedIndexChanged += (_, _) => ApplyFilter();
        toolStrip.Items.Add(_cbWorkshop);
        toolStrip.Items.Add(new ToolStripLabel("Статус:"));
        _cbStatus.SelectedIndexChanged += (_, _) => ApplyFilter();
        toolStrip.Items.Add(_cbStatus);
        toolStrip.Items.Add(new ToolStripSeparator());
        toolStrip.Items.Add(new ToolStripLabel("Поиск:"));
        _txtSearch.ToolTipText = "Поиск по № заявки, дате, оборудованию, объёму работ и др.";
        _txtSearch.TextChanged += (_, _) => ApplyFilter();
        toolStrip.Items.Add(_txtSearch);
        toolStrip.Items.Add(new ToolStripButton("Сброс", null, (_, _) => _txtSearch.Text = string.Empty));
        toolStrip.Items.Add(new ToolStripSeparator());
        toolStrip.Items.Add(new ToolStripButton("Сортировать по оборудованию", null, (_, _) => FilterBySelectedEquipment()));
        toolStrip.Items.Add(new ToolStripButton("Сбросить фильтр по оборудованию", null, (_, _) => ResetEquipmentFilter()));
        toolStrip.Items.Add(new ToolStripSeparator());
        toolStrip.Items.Add(new ToolStripButton("Оборудование по цеху…", null, (_, _) => ShowEquipmentByWorkshop()));
        UiTheme.ApplyToolStrip(toolStrip);

        var statusStrip = new StatusStrip();
        statusStrip.Items.Add(_lblStatus);
        UiTheme.ApplyStatusStrip(statusStrip);

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 46,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Padding = new Padding(6, 6, 6, 6),
        };
        buttons.Controls.Add(UiTheme.CreateButton("Закрыть заявку", CloseRequest));
        buttons.Controls.Add(UiTheme.CreateButton("Продлить заявку", ExtendRequest));
        buttons.Controls.Add(UiTheme.CreateButton("Копировать объём работ", CopyVolume));
        buttons.Controls.Add(UiTheme.CreateButton("Записать в паспорт", WriteToPassport, primary: true));
        buttons.Controls.Add(UiTheme.CreateButton("Сортировать по оборудованию", FilterBySelectedEquipment));
        buttons.Controls.Add(UiTheme.CreateButton("Сбросить фильтр по оборудованию", ResetEquipmentFilter));

        Controls.Add(_lvRequests);
        Controls.Add(buttons);
        Controls.Add(statusStrip);
        Controls.Add(toolStrip);
    }

    private void OnListMouseDown(object? sender, MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Right)
        {
            return;
        }

        var item = _lvRequests.GetItemAt(e.X, e.Y);
        if (item is not null)
        {
            item.Selected = true;
        }
    }

    private RequestRecord? GetSelected() =>
        _lvRequests.SelectedItems.Count > 0
            ? _lvRequests.SelectedItems[0].Tag as RequestRecord
            : null;

    /// <summary>
    /// Сортирует (фильтрует) список по оборудованию выделенной заявки: в списке
    /// остаются только строки, у которых оборудование совпадает с оборудованием
    /// выделенной строки.
    /// </summary>
    private void FilterBySelectedEquipment()
    {
        var request = GetSelected();
        if (request is null)
        {
            Warn("Выделите строку с оборудованием в списке заявок.");
            return;
        }

        var descriptor = EquipmentDescriptor.Build(request);
        if (descriptor.Length == 0)
        {
            Warn("У выделенной заявки не указано оборудование.");
            return;
        }

        _equipmentFilter = descriptor;
        ApplyFilter();
        UpdateStatus($"Фильтр по оборудованию: {descriptor}.");
    }

    /// <summary>Убирает фильтр по оборудованию — показываются все заявки.</summary>
    private void ResetEquipmentFilter()
    {
        if (_equipmentFilter is null)
        {
            return;
        }

        _equipmentFilter = null;
        ApplyFilter();
        UpdateStatus($"Фильтр по оборудованию снят.");
    }

    /// <summary>
    /// Открывает отдельное окно «Оборудование по цеху»: список всего оборудования
    /// заявок выбранного цеха с сохранением отчёта в Excel или Word. По умолчанию
    /// в окне выбирается текущий фильтр по цеху.
    /// </summary>
    private void ShowEquipmentByWorkshop()
    {
        if (_requests.Count == 0)
        {
            Warn("Журнал заявок не импортирован. Сначала нажмите «Импорт».");
            return;
        }

        var selected = _cbWorkshop.SelectedItem as string;
        var initialWorkshop = string.Equals(selected, AllWorkshops, StringComparison.Ordinal) ? null : selected;

        using var dialog = new EquipmentByWorkshopDialog(_requests, initialWorkshop, _passports);
        dialog.ShowDialog(this);
    }

    private void UpdateStatus(string message) => _lblStatus.Text = message;

    private void ChooseJournalFile()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Выберите файл журнала заявок",
            Filter = "Журнал заявок (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|Все файлы (*.*)|*.*",
            CheckFileExists = true,
        };

        var current = _journal.JournalPath;
        if (!string.IsNullOrEmpty(current))
        {
            var directory = Path.GetDirectoryName(current);
            if (!string.IsNullOrEmpty(directory) && Directory.Exists(directory))
            {
                dialog.InitialDirectory = directory;
            }
        }

        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            _journal.JournalPath = dialog.FileName;
            _logger.Info("Выбран файл журнала заявок: " + dialog.FileName);
            UpdateStatus($"Журнал: {dialog.FileName}");
        }
        catch (Exception ex)
        {
            _logger.Error("Ошибка сохранения пути к журналу заявок.", ex);
            Warn(ex.Message);
        }
    }

    /// <summary>
    /// Указывает книгу-макрос «Импорт заявок» (.xlsm). Когда книга задана,
    /// закрытие и продление заявок выполняются её VBA-макросами
    /// (<c>CloseRequestAuto</c>/<c>ExtendRequestAuto</c>) через
    /// <c>Application.Run</c> — ровно как при ручной работе из Excel; иначе —
    /// встроенной записью ячеек.
    /// </summary>
    private void ChooseMacroWorkbook()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Выберите книгу-макрос «Импорт заявок»",
            Filter = "Книга с макросами (*.xlsm;*.xls)|*.xlsm;*.xls|Все файлы (*.*)|*.*",
            CheckFileExists = true,
        };

        var current = _config.MacroWorkbookPath;
        if (!string.IsNullOrEmpty(current))
        {
            var directory = Path.GetDirectoryName(current);
            if (!string.IsNullOrEmpty(directory) && Directory.Exists(directory))
            {
                dialog.InitialDirectory = directory;
            }
        }

        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            _config.SetMacroWorkbookPath(dialog.FileName);
            _logger.Info("Выбрана книга-макрос «Импорт заявок»: " + dialog.FileName);
            UpdateStatus($"Книга-макрос: {dialog.FileName}");
        }
        catch (Exception ex)
        {
            _logger.Error("Ошибка сохранения пути к книге-макросу.", ex);
            Warn(ex.Message);
        }
    }

    /// <summary>
    /// Импортирует заявки из журнала. При <paramref name="autoRefresh"/>=true
    /// (фоновое автообновление каждые 5 минут, как в VBA-макросе) фильтры и
    /// выделение сохраняются, а ошибки показываются только в строке состояния —
    /// без модальных окон.
    /// </summary>
    private void Import(bool autoRefresh = false)
    {
        var path = _journal.JournalPath;
        _logger.Info($"Импорт заявок из журнала (autoRefresh={autoRefresh}). Файл: {(string.IsNullOrEmpty(path) ? "<не задан>" : path)}");
        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            if (!autoRefresh)
            {
                Warn("Файл журнала не найден. Выберите файл журнала заявок.");
            }

            return;
        }

        // Перед автообновлением запоминаем выделенную заявку, чтобы восстановить
        // её в обновлённом списке (по номеру строки в журнале).
        var selectedSourceRow = autoRefresh ? GetSelected()?.SourceRow ?? -1 : -1;

        try
        {
            _requests.Clear();
            _requests.AddRange(_journal.ImportAllRequests());

            if (!autoRefresh)
            {
                _equipmentFilter = null;
                LoadWorkshopFilter();
                LoadStatusFilter();
            }

            ApplyFilter();
            _logger.Info($"Импорт завершён: заявок {_requests.Count}.");

            if (autoRefresh)
            {
                RestoreSelection(selectedSourceRow);
                UpdateStatus($"Автообновление: {DateTime.Now:HH:mm:ss}, заявок: {_requests.Count}. " +
                             "Следующая проверка через 5 минут.");
            }
            else
            {
                UpdateStatus($"Импортировано заявок: {_requests.Count}");
            }
        }
        catch (Exception ex)
        {
            _logger.Error("Ошибка импорта журнала заявок.", ex);
            if (!autoRefresh)
            {
                MessageBox.Show(this,
                    "Не удалось прочитать журнал.\n\n" + ex.Message +
                    "\n\nУбедитесь, что Microsoft Excel установлен, и повторите попытку.",
                    "Ошибка импорта", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            UpdateStatus(autoRefresh
                ? "Ошибка автообновления: " + ex.Message
                : "Ошибка импорта журнала.");
        }
    }

    /// <summary>
    /// Фоновое автообновление (каждые 5 минут): молча подтягивает заявки из
    /// журнала, если он выбран. При отсутствии журнала просто ожидает следующей
    /// проверки — модальные окна не показываются.
    /// </summary>
    private void AutoRefresh()
    {
        var path = _journal.JournalPath;
        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            return;
        }

        Import(autoRefresh: true);
    }

    /// <summary>Восстанавливает выделение заявки по номеру строки журнала.</summary>
    private void RestoreSelection(int sourceRow)
    {
        if (sourceRow < 0)
        {
            return;
        }

        foreach (ListViewItem item in _lvRequests.Items)
        {
            if (item.Tag is RequestRecord request && request.SourceRow == sourceRow)
            {
                item.Selected = true;
                item.EnsureVisible();
                return;
            }
        }
    }

    private void LoadWorkshopFilter()
    {
        var workshops = _requests
            .Where(r => !string.IsNullOrWhiteSpace(r.Workshop))
            .Select(r => r.Workshop.Trim())
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(w => w, StringComparer.OrdinalIgnoreCase)
            .ToList();

        _cbWorkshop.Items.Clear();
        _cbWorkshop.Items.Add(AllWorkshops);
        foreach (var workshop in workshops)
        {
            _cbWorkshop.Items.Add(workshop);
        }

        // По умолчанию включаем фильтр по цеху «КТЦ», если такой цех есть в
        // журнале; иначе — «Все цеха».
        var defaultItem = _cbWorkshop.Items
            .Cast<string>()
            .FirstOrDefault(w => string.Equals(w, DefaultWorkshop, StringComparison.OrdinalIgnoreCase));

        _cbWorkshop.SelectedItem = defaultItem ?? _cbWorkshop.Items[0];
    }

    private void LoadStatusFilter()
    {
        _cbStatus.Items.Clear();
        _cbStatus.Items.Add(AllStatuses);
        _cbStatus.Items.Add(StatusOpen);
        _cbStatus.Items.Add(StatusClosed);
        _cbStatus.SelectedIndex = 0;
    }

    private void ApplyFilter()
    {
        var workshopFilter = _cbWorkshop.SelectedItem as string;
        if (string.IsNullOrEmpty(workshopFilter))
        {
            workshopFilter = AllWorkshops;
        }

        var statusFilter = _cbStatus.SelectedItem as string;
        if (string.IsNullOrEmpty(statusFilter))
        {
            statusFilter = AllStatuses;
        }

        var equipmentFilter = _equipmentFilter;
        if (string.IsNullOrEmpty(equipmentFilter))
        {
            equipmentFilter = null;
        }

        var searchText = _txtSearch.Text.Trim();

        _lvRequests.BeginUpdate();
        try
        {
            _lvRequests.Items.Clear();

            foreach (var request in _requests)
            {
                if (workshopFilter != AllWorkshops &&
                    !string.Equals(request.Workshop, workshopFilter, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var isOpen = StatusMatchesOpen(request.Status);
                if (statusFilter == StatusOpen && !isOpen)
                {
                    continue;
                }

                if (statusFilter == StatusClosed && isOpen)
                {
                    continue;
                }

                if (equipmentFilter is not null &&
                    !string.Equals(EquipmentDescriptor.Build(request), equipmentFilter, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (searchText.Length > 0 && !RequestMatches(request, searchText))
                {
                    continue;
                }

                var item = new ListViewItem(request.Number) { Tag = request };
                item.SubItems.Add(request.DateStr);
                item.SubItems.Add(request.Prefix);
                item.SubItems.Add(request.Name);
                item.SubItems.Add(request.Equipment);
                item.SubItems.Add(request.Volume);
                item.SubItems.Add(request.EndDate);
                item.SubItems.Add(request.Status);
                item.SubItems.Add(request.ActualDate);
                item.SubItems.Add(request.ActualTime);
                item.SubItems.Add(request.ReserveDate);
                item.SubItems.Add(request.ReserveTime);
                _lvRequests.Items.Add(item);
            }
        }
        finally
        {
            _lvRequests.EndUpdate();
        }

        _lblStatus.Text = searchText.Length > 0
            ? $"Поиск «{searchText}»: найдено {_lvRequests.Items.Count} из {_requests.Count}"
            : $"Заявок: {_requests.Count}, показано: {_lvRequests.Items.Count}";
    }

    /// <summary>Совпадает ли заявка с поисковым запросом (подстрока в любом поле).</summary>
    private static bool RequestMatches(RequestRecord request, string query) =>
        Contains(request.Number, query) ||
        Contains(request.DateStr, query) ||
        Contains(request.Prefix, query) ||
        Contains(request.Name, query) ||
        Contains(request.Equipment, query) ||
        Contains(request.Volume, query) ||
        Contains(request.EndDate, query) ||
        Contains(request.Status, query) ||
        Contains(request.ActualDate, query) ||
        Contains(request.ActualTime, query) ||
        Contains(request.ReserveDate, query) ||
        Contains(request.ReserveTime, query) ||
        Contains(request.Workshop, query);

    /// <summary>Содержит ли строка искомый текст (без учёта регистра).</summary>
    private static bool Contains(string? value, string query) =>
        value is not null && value.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0;

    /// <summary>Соответствует ли статус заявки «Открытой» (не закрытая, не продлённая).</summary>
    private static bool StatusMatchesOpen(string status) =>
        string.Equals(status, "ОТКРЫТА", StringComparison.Ordinal);

    private void OpenJournal()
    {
        var path = _journal.JournalPath;
        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            Warn("Файл журнала не найден.");
            return;
        }

        try
        {
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
            {
                FileName = path,
                UseShellExecute = true,
            });
        }
        catch (Exception ex)
        {
            Warn(ex.Message);
        }
    }

    /// <summary>
    /// Выполняет запись в журнал. Если журнал занят параллельным редактированием
    /// (бросается <see cref="JournalBusyException"/> — файл открыт в Excel на запись
    /// другим пользователем), показывает предупреждение и автоматически повторяет
    /// операцию через несколько секунд. Возвращает <c>true</c> при успехе; при
    /// исчерпании попыток — <c>false</c>. Прочие ошибки пробрасываются вызывающему коду.
    /// Перед каждой попыткой заново читаются свежие данные заявки
    /// (<paramref name="getRequest"/>), чтобы не писать по устаревшей строке.
    /// </summary>
    private async Task<bool> RunJournalWriteAsync(
        string actionName,
        Func<RequestRecord?> getRequest,
        Action<RequestRecord> write)
    {
        for (var attempt = 1; attempt <= JournalBusyMaxAttempts; attempt++)
        {
            _logger.Info($"Попытка {attempt}/{JournalBusyMaxAttempts}: {actionName}.");

            try
            {
                var request = getRequest();
                if (request is null)
                {
                    return false;
                }

                write(request);
                _logger.Info($"«{actionName}» выполнено успешно.");

                return true;
            }
            catch (JournalBusyException ex)
            {
                _logger.Warn($"Журнал занят при «{actionName}»: {ex.Message}");

                if (attempt == JournalBusyMaxAttempts)
                {
                    MessageBox.Show(this,
                        $"Журнал занят — не удалось {actionName} после {attempt} попыток.\n\n{ex.Message}\n\n" +
                        "Убедитесь, что другие пользователи закрыли журнал, и повторите операцию.",
                        "Журнал занят", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    UpdateStatus("Журнал занят: " + ex.Message);
                    return false;
                }

                if (attempt == 1)
                {
                    UpdateStatus($"Журнал занят (параллельное редактирование). " +
                                 $"Повтор «{actionName}» через {JournalBusyRetryDelayMs / 1000} с…");
                    MessageBox.Show(this,
                        $"Журнал сейчас занят — его редактируют в Excel.\n\n" +
                        $"Автоматически повторю попытку «{actionName}» через {JournalBusyRetryDelayMs / 1000} секунд.",
                        "Журнал занят", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                else
                {
                    UpdateStatus($"Журнал занят. Повтор «{actionName}» (попытка {attempt}/{JournalBusyMaxAttempts})…");
                }

                await Task.Delay(JournalBusyRetryDelayMs);
            }
            catch (Exception ex)
            {
                _logger.Error($"Ошибка при «{actionName}»: неожиданное исключение.", ex);
                throw;
            }

        }

        return false;
    }

    private async void CloseRequest()
    {
        var request = GetSelected();
        if (request is null)
        {
            Warn("Выберите заявку в списке.");
            return;
        }

        if (string.IsNullOrEmpty(_journal.JournalPath) || !File.Exists(_journal.JournalPath))
        {
            Warn("Файл журнала не найден. Выполните импорт заново.");
            return;
        }

        // Свежие данные заявки: ключевые значения (дата ввода в резерв и пр.)
        // могли измениться после импорта.
        var fresh = _journal.ReadRequest(request.SourceRow) ?? request;

        // Дата/время фактического окончания — как в VBA-макросе (колонки K/L
        // рабочего листа): пользователь может их указать, но приоритет остаётся
        // за датой ввода в резерв из журнала (Y/Z).
        using var dialog = new CloseRequestDialog(fresh, fresh.ReserveDate, fresh.ReserveTime);
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            // При параллельном редактировании журнала покажем предупреждение
            // и повторим операцию через несколько секунд.
            var ok = await RunJournalWriteAsync("закрыть заявку",
                () => _journal.ReadRequest(request.SourceRow) ?? request,
                r => _journal.CloseRequest(r, dialog.ActualDateText, dialog.ActualTimeText));

            if (!ok)
            {
                return;
            }

            request.Status = "ЗАКРЫТА";
            ApplyFilter();
            UpdateStatus($"Заявка №{request.Number} успешно закрыта.");
            MessageBox.Show(this, $"Заявка №{request.Number} успешно закрыта!",
                "Закрытие заявки", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            _logger.Error("Ошибка закрытия заявки в журнале.", ex);

            MessageBox.Show(this,
                "Не удалось закрыть заявку в журнале.\n\n" + ex.Message +
                "\n\nУбедитесь, что Microsoft Excel установлен, и повторите попытку.",
                "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private async void ExtendRequest()
    {
        var request = GetSelected();
        if (request is null)
        {
            Warn("Выберите заявку в списке.");
            return;
        }

        if (string.IsNullOrEmpty(_journal.JournalPath) || !File.Exists(_journal.JournalPath))
        {
            Warn("Файл журнала не найден. Выполните импорт заново.");
            return;
        }

        var input = InputDialog.Show(this, "Продление заявки",
            "Введите новую дату окончания заявки (дд.мм.гггг):");
        if (string.IsNullOrWhiteSpace(input))
        {
            return;
        }

        if (!TryParseDate(input.Trim(), out var newEndDate))
        {
            Warn("Неверный формат даты!");
            return;
        }

        // Как в исходном проекте: дата для журнала пишется в формате dd.MM.yy.
        var newEndDateStr = newEndDate.ToString("dd.MM.yy", CultureInfo.InvariantCulture);

        string? newNumber = null;
        try
        {
            // Продлеваем именно выделенную заявку: берём свежие данные по её строке
            // в журнале (строка могла измениться после импорта, например, добавилась
            // дата закрытия), иначе — данные из импорта. При параллельном
            // редактировании журнала операция повторится через несколько секунд.
            var ok = await RunJournalWriteAsync("продлить заявку",
                () => _journal.ReadRequest(request.SourceRow) ?? request,
                r => newNumber = _journal.ExtendRequest(r, newEndDateStr));

            if (!ok)
            {
                return;
            }

            request.Status = "ПРОДЛЕНА";
            ApplyFilter();
            UpdateStatus($"Заявка успешно продлена! Новый номер: {newNumber}");
            MessageBox.Show(this, $"Заявка успешно продлена! Новый номер: {newNumber}",
                "Продление заявки", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            _logger.Error("Ошибка продления заявки в журнале.", ex);
            MessageBox.Show(this,
                "Не удалось продлить заявку в журнале.\n\n" + ex.Message +
                "\n\nУбедитесь, что Microsoft Excel установлен, и повторите попытку.",
                "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    /// <summary>Копирует «Объём работ» выбранной заявки в буфер обмена.</summary>
    private void CopyVolume()
    {
        var request = GetSelected();
        if (request is null)
        {
            Warn("Выберите заявку в списке.");
            return;
        }

        if (string.IsNullOrWhiteSpace(request.Volume))
        {
            Warn("У выбранной заявки пустой объём работ.");
            return;
        }

        try
        {
            Clipboard.SetText(request.Volume);
            UpdateStatus($"Объём работ заявки №{request.Number} скопирован в буфер обмена.");
        }
        catch (Exception ex)
        {
            Warn(ex.Message);
        }
    }

    /// <summary>
    /// Записывает «Объём работ» заявки в паспорт соответствующего оборудования.
    /// Дата записи — по дате закрытия заявки (U/V), иначе по дате окончания (N/O),
    /// иначе текущая; строка вставляется в хронологическом порядке.
    /// </summary>
    private void WriteToPassport()
    {
        var selected = GetSelected();
        if (selected is null)
        {
            Warn("Выберите заявку в списке.");
            return;
        }

        if (string.IsNullOrWhiteSpace(selected.Volume))
        {
            Warn("У выбранной заявки пустой объём работ — нечего записывать.");
            return;
        }

        // Свежие данные заявки: дата закрытия могла появиться позже импорта.
        var request = _journal.ReadRequest(selected.SourceRow) ?? selected;

        var passport = ResolvePassport(request);
        if (passport is null)
        {
            return;
        }

        var entry = BuildEntry(request);

        try
        {
            _passports.AddWork(passport, entry);
            UpdateStatus($"Запись добавлена в паспорт «{passport.Name}» (дата {entry.Date}).");
            MessageBox.Show(this,
                $"Объём работ записан в паспорт «{passport.Name}»." +
                $"\nДата записи: {entry.Date}",
                "Паспорт оборудования", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (DuplicatePassportWorkException ex)
        {
            // Такая запись (дата, объём работ, сроки выполнения) уже есть в паспорте.
            UpdateStatus(ex.Message);
            MessageBox.Show(this, ex.Message, "Паспорт оборудования",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            _logger.Error("Ошибка записи объёма работ в паспорт оборудования.", ex);
            MessageBox.Show(this,
                "Не удалось записать в паспорт.\n\n" + ex.Message +
                "\n\nУбедитесь, что Microsoft Excel установлен, и повторите попытку.",
                "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private PassportRecord? ResolvePassport(RequestRecord request)
    {
        var descriptor = EquipmentDescriptor.Build(request);
        var matches = descriptor.Length > 0
            ? _passports.FindByEquipment(descriptor)
            : new List<PassportRecord>();

        if (matches.Count == 1)
        {
            return matches[0];
        }

        var all = _passports.GetAll();
        if (all.Count == 0)
        {
            Warn("Нет доступных паспортов оборудования. Укажите папку паспортов на вкладке «Паспорта оборудования».");
            return null;
        }

        var candidates = matches.Count > 1 ? matches : all;
        var prompt = matches.Count > 1
            ? $"По обозначению «{descriptor}» найдено несколько паспортов. Выберите нужный:"
            : $"Паспорт для «{descriptor}» не найден автоматически. Выберите паспорт:";

        using var dialog = new PassportPickerDialog(prompt, candidates);
        return dialog.ShowDialog(this) == DialogResult.OK ? dialog.SelectedPassport : null;
    }

    private static PassportWorkEntry BuildEntry(RequestRecord request)
    {
        // Дата записи — по дате закрытия заявки (U/V), иначе по дате окончания (N/O),
        // иначе текущая дата.
        var recordDate = FirstNonEmpty(
            request.ActualDate,
            request.EndDate,
            DateTime.Today.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture));

        var endDate = FirstNonEmpty(request.ActualDate, request.EndDate);
        var endTime = FirstNonEmpty(request.ActualTime, request.EndTime);

        return new PassportWorkEntry
        {
            Date = recordDate,
            WorkName = request.Volume.Trim(),
            StartDate = Combine(request.StartDate, request.StartTime),
            EndDate = Combine(endDate, endTime),
            RequestNumber = request.Number.Trim(),
        };
    }

    private static string Combine(string? date, string? time)
    {
        var datePart = (date ?? string.Empty).Trim();
        var timePart = (time ?? string.Empty).Trim();

        if (datePart.Length == 0)
        {
            return string.Empty;
        }

        return timePart.Length == 0 ? datePart : $"{datePart} {timePart}";
    }

    private static string FirstNonEmpty(params string?[] values)
    {
        foreach (var value in values)
        {
            if (!string.IsNullOrWhiteSpace(value))
            {
                return value.Trim();
            }
        }

        return string.Empty;
    }

    private static bool TryParseDate(string value, out DateTime date)
    {
        var formats = new[] { "dd.MM.yyyy", "d.M.yyyy", "dd.MM.yy", "d.M.yy" };

        return DateTime.TryParseExact(value, formats, CultureInfo.InvariantCulture,
                   DateTimeStyles.None, out date)
               || DateTime.TryParse(value, CultureInfo.CurrentCulture, DateTimeStyles.None, out date);
    }

    private void Warn(string message) =>
        MessageBox.Show(this, message, "Импорт заявок", MessageBoxButtons.OK, MessageBoxIcon.Information);
}
