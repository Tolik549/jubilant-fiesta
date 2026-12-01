using System.Globalization;
using Zayavka.Domain;
using Zayavka.Domain.Abstractions;
using Zayavka.Infrastructure.Export;
using Zayavka.WinForms.Theming;

namespace Zayavka.WinForms.Dialogs;

/// <summary>
/// Отдельное окно «Оборудование по цеху»: список всего оборудования заявок
/// выбранного цеха (уникальные обозначения вида «1КЭН-3») с возможностью
/// сохранения отчёта в файл Excel (.xlsx) или Word (.docx) и создания паспорта
/// для выбранной единицы оборудования.
/// </summary>
internal sealed class EquipmentByWorkshopDialog : Form
{
    private const string AllWorkshops = "Все цеха";

    private const string AllPassports = "Все";
    private const string WithPassport = "С паспортом";
    private const string WithoutPassport = "Без паспорта";

    private readonly IReadOnlyList<RequestRecord> _requests;
    private readonly IPassportRepository _passports;

    /// <summary>
    /// Обозначения оборудования списка, для которых найден паспорт (строгое
    /// совпадение). Пересчитывается в <see cref="Rebuild"/> один раз на все строки;
    /// используется колонкой «Паспорт», фильтром и кнопкой «Создать паспорт».
    /// </summary>
    private readonly HashSet<string> _descriptorsWithPassport = new(StringComparer.OrdinalIgnoreCase);

    private readonly ToolStripComboBox _cbWorkshop = new()
    {
        DropDownStyle = ComboBoxStyle.DropDownList,
        Width = 200,
    };

    private readonly ToolStripComboBox _cbPassport = new()
    {
        DropDownStyle = ComboBoxStyle.DropDownList,
        Width = 130,
    };

    private readonly ToolStripTextBox _txtSearch = new() { Width = 160 };

    private readonly ListView _lvEquipment = new()
    {
        Dock = DockStyle.Fill,
        View = View.Details,
        FullRowSelect = true,
        MultiSelect = false,
        HideSelection = false,
        GridLines = true,
    };

    /// <summary>Акцентная шапка окна: название и текущий цех (как выбранная вкладка).</summary>
    private readonly Label _lblHeader = new()
    {
        Dock = DockStyle.Fill,
        AutoSize = false,
        ForeColor = Color.White,
        Font = new Font("Segoe UI", 12F, FontStyle.Bold),
        TextAlign = ContentAlignment.MiddleLeft,
    };

    private readonly ToolStripStatusLabel _lblStatus = new()
    {
        Spring = true,
        TextAlign = ContentAlignment.MiddleLeft,
    };

    private EquipmentReport _report = null!;

    /// <summary>
    /// Строки отчёта, которые сейчас видны в списке (с учётом фильтра по паспорту).
    /// Используется и для отображения, и для экспорта в Excel/Word.
    /// </summary>
    private IReadOnlyList<EquipmentInfo> _visibleRows = Array.Empty<EquipmentInfo>();

    /// <summary>
    /// Цех, для которого построены <see cref="_report"/> и множество паспортов.
    /// Позволяет не пересчитывать снимок папки паспортов при вводе в поиске.
    /// </summary>
    private string? _snapshotWorkshop;

    public EquipmentByWorkshopDialog(
        IReadOnlyList<RequestRecord> requests,
        string? initialWorkshop,
        IPassportRepository passports)
    {
        _requests = requests ?? throw new ArgumentNullException(nameof(requests));
        _passports = passports ?? throw new ArgumentNullException(nameof(passports));
        InitializeUi();
        LoadWorkshopFilter(initialWorkshop);
        LoadPassportFilter();
        Rebuild();
    }

    private void InitializeUi()
    {
        Text = "Оборудование по цеху";
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(920, 560);
        MinimumSize = new Size(700, 420);
        ShowInTaskbar = false;

        _lvEquipment.Columns.Add("№", 50);
        _lvEquipment.Columns.Add("Оборудование", 180);
        _lvEquipment.Columns.Add("Префикс", 90);
        _lvEquipment.Columns.Add("Наименование", 150);
        _lvEquipment.Columns.Add("Номер", 90);
        _lvEquipment.Columns.Add("Цех", 110);
        _lvEquipment.Columns.Add("Кол-во заявок", 110);
        _lvEquipment.Columns.Add("Паспорт", 70);

        var toolStrip = new ToolStrip { GripStyle = ToolStripGripStyle.Hidden };
        toolStrip.Items.Add(new ToolStripLabel("Цех:"));
        _cbWorkshop.SelectedIndexChanged += (_, _) => Rebuild();
        toolStrip.Items.Add(_cbWorkshop);
        toolStrip.Items.Add(new ToolStripLabel("Паспорт:"));
        _cbPassport.SelectedIndexChanged += (_, _) => Rebuild();
        toolStrip.Items.Add(_cbPassport);
        toolStrip.Items.Add(new ToolStripSeparator());
        toolStrip.Items.Add(new ToolStripLabel("Поиск:"));
        _txtSearch.ToolTipText = "Поиск по обозначению, наименованию, номеру или цеху";
        _txtSearch.TextChanged += (_, _) => Rebuild();
        toolStrip.Items.Add(_txtSearch);
        toolStrip.Items.Add(new ToolStripButton("Сброс", null, (_, _) => _txtSearch.Text = string.Empty));
        UiTheme.ApplyToolStrip(toolStrip);

        var statusStrip = new StatusStrip();
        statusStrip.Items.Add(_lblStatus);
        UiTheme.ApplyStatusStrip(statusStrip);

        var header = new Panel
        {
            Dock = DockStyle.Top,
            Height = 44,
            BackColor = UiTheme.Accent,
            Padding = new Padding(14, 0, 14, 0),
        };
        header.Controls.Add(_lblHeader);

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 46,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            Padding = new Padding(6, 6, 6, 6),
        };

        buttons.Controls.Add(UiTheme.CreateButton("Создать паспорт", CreatePassport, primary: true));
        buttons.Controls.Add(UiTheme.CreateButton("Создать паспорта (по списку)", CreatePassportsForCurrentList));
        buttons.Controls.Add(UiTheme.CreateButton("Заполнить паспорта (по списку)", FillPassportsForCurrentList));
        buttons.Controls.Add(UiTheme.CreateButton("Закрыть", () => DialogResult = DialogResult.Cancel));
        buttons.Controls.Add(UiTheme.CreateButton("Сохранить в Word…", SaveToWord));
        buttons.Controls.Add(UiTheme.CreateButton("Сохранить в Excel…", SaveToExcel));

        Controls.Add(_lvEquipment);
        Controls.Add(buttons);
        Controls.Add(statusStrip);
        Controls.Add(toolStrip);
        Controls.Add(header);

        CancelButton = buttons.Controls.OfType<Button>().FirstOrDefault(b => b.Text == "Закрыть");
    }

    private void LoadWorkshopFilter(string? initialWorkshop)
    {
        _cbWorkshop.Items.Clear();
        _cbWorkshop.Items.Add(AllWorkshops);

        foreach (var workshop in _requests
            .Where(r => !string.IsNullOrWhiteSpace(r.Workshop))
            .Select(r => r.Workshop.Trim())
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(w => w, StringComparer.OrdinalIgnoreCase))
        {
            _cbWorkshop.Items.Add(workshop);
        }

        var selected = string.IsNullOrWhiteSpace(initialWorkshop)
            ? AllWorkshops
            : _cbWorkshop.Items
                .Cast<string>()
                .FirstOrDefault(w => string.Equals(w, initialWorkshop, StringComparison.OrdinalIgnoreCase)) ?? AllWorkshops;

        _cbWorkshop.SelectedItem = selected;
    }

    private void LoadPassportFilter()
    {
        _cbPassport.Items.Clear();
        _cbPassport.Items.Add(AllPassports);
        _cbPassport.Items.Add(WithPassport);
        _cbPassport.Items.Add(WithoutPassport);
        _cbPassport.SelectedIndex = 0;
    }

    private void Rebuild()
    {
        var selected = _cbWorkshop.SelectedItem as string;
        var workshop = string.Equals(selected, AllWorkshops, StringComparison.Ordinal) ? null : selected;

        // Снимок паспортов пересчитываем только при смене цеха (от него зависит
        // состав списка), а не при каждом вводе в поиске — чтобы не сканировать
        // папку паспортов и не читать файлы повторно на каждую нажатую клавишу.
        if (!string.Equals(workshop ?? string.Empty, _snapshotWorkshop ?? string.Empty, StringComparison.OrdinalIgnoreCase))
        {
            RebuildPassportSnapshot(workshop);
        }

        ApplyView();
    }

    /// <summary>
    /// Перестраивает список в окне, принудительно пересчитывая и снимок папки
    /// паспортов. Используется после создания паспорта: цех при этом не меняется,
    /// поэтому обычный <see cref="Rebuild"/> оставил бы прежний снимок без нового
    /// паспорта, и колонка «Паспорт»/счётчики не обновились бы.
    /// </summary>
    private void RebuildForcePassportSnapshot()
    {
        var selected = _cbWorkshop.SelectedItem as string;
        var workshop = string.Equals(selected, AllWorkshops, StringComparison.Ordinal) ? null : selected;

        RebuildPassportSnapshot(workshop);
        ApplyView();
    }

    /// <summary>
    /// Строит отчёт по цеху и множество обозначений оборудования, для которых найден
    /// паспорт. Сопоставление строгое: полное обозначение оборудования (Префикс +
    /// Наименование + "-" + Номер, напр. «1КЭН-3») должно точно совпадать с именем
    /// паспорта; частичный поиск в колонке не применяется.
    /// </summary>
    private void RebuildPassportSnapshot(string? workshop)
    {
        _report = EquipmentReport.Build(_requests, workshop);
        _snapshotWorkshop = workshop ?? string.Empty;

        var passports = _passports.GetAll();
        _descriptorsWithPassport.Clear();
        foreach (var item in _report.Rows)
        {
            if (PassportMatcher.FindByEquipment(passports, item.Descriptor, allowPartialMatch: false).Count > 0)
            {
                _descriptorsWithPassport.Add(item.Descriptor);
            }
        }
    }

    /// <summary>
    /// Показывает строки отчёта с учётом фильтра по паспорту и поискового запроса
    /// (подстрока в обозначении, наименовании, номере или цехе).
    /// </summary>
    private void ApplyView()
    {
        var passportFilter = _cbPassport.SelectedItem as string;
        var searchText = _txtSearch.Text.Trim();

        _visibleRows = _report.Rows
            .Where(item => passportFilter switch
            {
                WithPassport => _descriptorsWithPassport.Contains(item.Descriptor),
                WithoutPassport => !_descriptorsWithPassport.Contains(item.Descriptor),
                _ => true,
            })
            .Where(item => searchText.Length == 0 || EquipmentMatches(item, searchText))
            .ToList();

        _lvEquipment.BeginUpdate();
        try
        {
            _lvEquipment.Items.Clear();

            var index = 1;
            foreach (var item in _visibleRows)
            {
                var hasPassport = _descriptorsWithPassport.Contains(item.Descriptor);

                var row = new ListViewItem(index.ToString()) { Tag = item };
                row.SubItems.Add(item.Descriptor);
                row.SubItems.Add(item.Prefix);
                row.SubItems.Add(item.Name);
                row.SubItems.Add(item.Number);
                row.SubItems.Add(item.Workshop);
                row.SubItems.Add(item.RequestCount.ToString());
                row.SubItems.Add(hasPassport ? "Есть" : "Нет");
                _lvEquipment.Items.Add(row);
                index++;
            }
        }
        finally
        {
            _lvEquipment.EndUpdate();
        }

        var withPassport = _descriptorsWithPassport.Count;
        _lblHeader.Text = $"Оборудование по цеху: {_report.Workshop}";
        _lblStatus.Text = searchText.Length > 0
            ? $"Поиск «{searchText}»: найдено {_visibleRows.Count} из {_report.Rows.Count}"
            : $"Цех: {_report.Workshop}   |   Единиц оборудования: {_report.Rows.Count}" +
              $"   |   С паспортом: {withPassport}" +
              $"   |   Без паспорта: {_report.Rows.Count - withPassport}";
    }

    /// <summary>Совпадает ли строка оборудования с поисковым запросом (подстрока в любом поле).</summary>
    private static bool EquipmentMatches(EquipmentInfo item, string query) =>
        Contains(item.Descriptor, query) ||
        Contains(item.Prefix, query) ||
        Contains(item.Name, query) ||
        Contains(item.Number, query) ||
        Contains(item.Workshop, query);

    /// <summary>Содержит ли строка искомый текст (без учёта регистра).</summary>
    private static bool Contains(string? value, string query) =>
        value is not null && value.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0;

    private EquipmentInfo? GetSelectedEquipment() =>
        _lvEquipment.SelectedItems.Count > 0
            ? _lvEquipment.SelectedItems[0].Tag as EquipmentInfo
            : null;

    /// <summary>
    /// Создаёт паспорт для выбранной единицы оборудования. Название по умолчанию —
    /// обозначение оборудования (напр. «1КЭН-3»); итоговая структура паспорта та же,
    /// что у остальных паспортов: папка «Паспорт на &lt;оборудование&gt;», файл Excel
    /// «&lt;оборудование&gt;.xlsx» и подпапки «Вибрация» и «Документы».
    /// </summary>
    private void CreatePassport()
    {
        var equipment = GetSelectedEquipment();
        if (equipment is null)
        {
            MessageBox.Show(this, "Сначала выберите единицу оборудования в списке.",
                "Создать паспорт", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        if (_descriptorsWithPassport.Contains(equipment.Descriptor))
        {
            MessageBox.Show(this, $"Для оборудования «{equipment.Descriptor}» паспорт уже существует.",
                "Создать паспорт", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var name = InputDialog.Show(this, "Новый паспорт",
            "Введите название паспорта:", equipment.Descriptor);
        if (string.IsNullOrWhiteSpace(name))
        {
            return;
        }

        if (!_passports.TryCreateNew(name, out var record, out var error))
        {
            MessageBox.Show(this, error ?? "Не удалось создать паспорт.", "Ошибка",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        // Принудительно обновляем снимок папки паспортов: цех при создании не
        // меняется, поэтому обычный Rebuild() не перечитал бы папку, и созданный
        // паспорт не появился бы в колонке «Паспорт» и в счётчиках сразу.
        RebuildForcePassportSnapshot();

        // Если активен фильтр «Без паспорта», переключаем его на «Все», чтобы
        // созданный паспорт сразу был виден в списке с отметкой «Есть».
        if (string.Equals(_cbPassport.SelectedItem as string, WithoutPassport, StringComparison.Ordinal))
        {
            _cbPassport.SelectedItem = AllPassports;
        }

        SetStatus($"Паспорт «{record?.Name ?? name.Trim()}» создан для оборудования «{equipment.Descriptor}».");
    }

    /// <summary>
    /// Массовое создание паспортов для всех единиц оборудования из текущего списка
    /// (с учётом фильтров по цеху, «С/без паспорта» и поиска). Для каждой единицы,
    /// у которой ещё нет паспорта, создаётся паспорт с названием по обозначению
    /// оборудования (напр. «1КЭН-3»): папка «Паспорт на &lt;оборудование&gt;», файл
    /// Excel «&lt;оборудование&gt;.xlsx» и подпапки «Вибрация»/«Документы».
    /// </summary>
    private void CreatePassportsForCurrentList()
    {
        // Создаём паспорта только для единиц из текущего (отфильтрованного) списка,
        // у которых паспорта ещё нет.
        var pending = _visibleRows
            .Where(item => !_descriptorsWithPassport.Contains(item.Descriptor))
            .ToList();

        if (pending.Count == 0)
        {
            MessageBox.Show(this,
                "У всех единиц оборудования из текущего списка уже есть паспорт.",
                "Создать паспорта", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var question = pending.Count == 1
            ? $"Создать паспорт для «{pending[0].Descriptor}»?"
            : $"Создать паспорта для {pending.Count} единиц оборудования из текущего списка?";
        if (MessageBox.Show(this, question, "Создать паспорта",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
        {
            return;
        }

        var created = 0;
        var skipped = 0;
        var errors = new List<string>();
        var cancelled = false;
        var processed = 0;

        var progress = BeginProgress("Создание паспортов",
            pending.Count == 1
                ? $"Создание паспорта «{pending[0].Descriptor}»…"
                : $"Будет создано паспортов: {pending.Count}");
        try
        {
            foreach (var item in pending)
            {
                if (progress.Cancelled)
                {
                    cancelled = true;
                    break;
                }

                progress.SetProgress(processed, pending.Count,
                    $"{processed + 1} из {pending.Count}: {item.Descriptor}");
                Application.DoEvents();

                // Один и тот же паспорт мог появиться в двух разных цехах списка
                // «Все цеха» — повторная попытка вернёт ошибку «уже существует».
                if (!_passports.TryCreateNew(item.Descriptor, out _, out var error))
                {
                    skipped++;
                    if (!string.IsNullOrWhiteSpace(error) &&
                        !error.Contains("уже существует", StringComparison.OrdinalIgnoreCase))
                    {
                        errors.Add($"«{item.Descriptor}»: {error}");
                    }
                }
                else
                {
                    created++;
                }

                processed++;
            }
        }
        finally
        {
            EndProgress(progress);
        }

        RebuildForcePassportSnapshot();

        // Если активен фильтр «Без паспорта», переключаем его на «Все», чтобы
        // созданные паспорта сразу были видны в списке с отметкой «Есть».
        if (created > 0 && string.Equals(_cbPassport.SelectedItem as string, WithoutPassport, StringComparison.Ordinal))
        {
            _cbPassport.SelectedItem = AllPassports;
        }

        if (cancelled)
        {
            SetStatus($"Создание прервано. Создано паспортов: {created}; пропущено: {skipped};" +
                      $" не обработано: {pending.Count - processed}.");
        }
        else
        {
            SetStatus($"Создано паспортов: {created}; пропущено: {skipped}.");
        }

        var summary = $"Создано паспортов: {created}\n" +
                      $"Пропущено (уже были): {skipped - errors.Count}\n" +
                      $"Не удалось создать: {errors.Count}";
        if (cancelled)
        {
            summary += $"\n\nОперация прервана пользователем (не обработано: {pending.Count - processed}).";
        }
        else if (errors.Count > 0)
        {
            summary += "\n\nНе удалось создать:\n" + string.Join("\n", errors.Take(10)) +
                       (errors.Count > 10 ? $"\n… и ещё {errors.Count - 10}." : string.Empty);
        }

        MessageBox.Show(this, summary, "Создать паспорта", MessageBoxButtons.OK,
            errors.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
    }

    /// <summary>
    /// Массовое заполнение паспортов: для всех единиц из текущего (отфильтрованного)
    /// списка, у которых уже есть паспорт, записывает в паспорт «объём работ» всех
    /// относящихся к ним заявок журнала (аналог «Записать в паспорт» на вкладке
    /// «Импорт заявок», но для всего списка сразу). Повторные записи (та же дата
    /// и объём) пропускаются, остальные ошибки собираются в итоговый отчёт.
    /// </summary>
    private void FillPassportsForCurrentList()
    {
        // Заполняем только единицы из текущего списка, у которых уже есть паспорт.
        var candidates = _visibleRows
            .Where(item => _descriptorsWithPassport.Contains(item.Descriptor))
            .ToList();

        if (candidates.Count == 0)
        {
            MessageBox.Show(this,
                "В текущем списке нет единиц оборудования с паспортом — заполнять нечего.\n" +
                "Сначала создайте паспорта (кнопка «Создать паспорт»/«Создать паспорта (по списку)»).",
                "Заполнить паспорта", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        // Снимок паспортов получаем один раз и по каждому обозначению берём нужный,
        // чтобы записать работу именно в существующий паспорт.
        var allPassports = _passports.GetAll();

        // Собираем работы: (паспорт, заявка, формируемая запись).
        var workEntries = new List<(PassportRecord Passport, RequestRecord Request, PassportWorkEntry Entry)>();
        foreach (var row in candidates)
        {
            var passport = PassportMatcher
                .FindByEquipment(allPassports, row.Descriptor, allowPartialMatch: false)
                .FirstOrDefault();
            if (passport is null)
            {
                continue;
            }

            foreach (var request in RequestsOf(row))
            {
                if (string.IsNullOrWhiteSpace(request.Volume))
                {
                    continue;
                }

                workEntries.Add((passport, request, BuildEntry(request)));
            }
        }

        if (workEntries.Count == 0)
        {
            MessageBox.Show(this,
                "У выбранных паспортов нет заявок с объёмом работ — записывать нечего.",
                "Заполнить паспорта", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var passportCount = workEntries
            .Select(x => x.Passport.Name)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .Count();
        var question =
            $"Будет записано {workEntries.Count} записей по заявкам " +
            $"в {passportCount} паспорт(ов) из текущего списка.\n\nПродолжить?";
        if (MessageBox.Show(this, question, "Заполнить паспорта",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
        {
            return;
        }

        var written = 0;
        var duplicates = 0;
        var errors = new List<string>();
        var cancelled = false;
        var processed = 0;

        var progress = BeginProgress("Заполнение паспортов",
            $"Будет записано работ: {workEntries.Count}");
        try
        {
            foreach (var (passport, request, entry) in workEntries)
            {
                if (progress.Cancelled)
                {
                    cancelled = true;
                    break;
                }

                progress.SetProgress(processed, workEntries.Count,
                    $"{processed + 1} из {workEntries.Count}: заявка №{request.Number} → «{passport.Name}»");
                Application.DoEvents();

                try
                {
                    _passports.AddWork(passport, entry);
                    written++;
                }
                catch (DuplicatePassportWorkException)
                {
                    duplicates++;
                }
                catch (Exception ex)
                {
                    errors.Add($"заявка №{request.Number} → «{passport.Name}»: {ex.Message}");
                }

                processed++;
            }
        }
        finally
        {
            EndProgress(progress);
        }

        var summary = $"Записано работ в паспорта: {written}\n" +
                      $"Дубликатов (уже были): {duplicates}\n" +
                      $"Ошибок: {errors.Count}";
        if (cancelled)
        {
            summary += $"\n\nОперация прервана пользователем (не обработано: {workEntries.Count - processed}).";
            SetStatus($"Заполнение прервано. Записано работ: {written}; дубликатов: {duplicates}.");
        }
        else
        {
            SetStatus($"Записано работ в паспорта: {written}; дубликатов пропущено: {duplicates}.");
        }

        if (errors.Count > 0)
        {
            summary += "\n\nОшибки:\n" + string.Join("\n", errors.Take(10)) +
                       (errors.Count > 10 ? $"\n… и ещё {errors.Count - 10}." : string.Empty);
        }

        MessageBox.Show(this, summary, "Заполнить паспорта", MessageBoxButtons.OK,
            errors.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
    }

    /// <summary>Заявки журнала, относящиеся к строке отчёта (тот же цех и обозначение).</summary>
    private IEnumerable<RequestRecord> RequestsOf(EquipmentInfo row) =>
        _requests.Where(r =>
            string.Equals(r.Workshop.Trim(), row.Workshop, StringComparison.OrdinalIgnoreCase) &&
            string.Equals(EquipmentDescriptor.Build(r), row.Descriptor, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Формирует запись паспорта по заявке (та же логика, что на вкладке
    /// «Импорт заявок»): дата — фактического окончания (U/V), иначе окончания (N/O),
    /// иначе текущая; объём работ; сроки выполнения и номер заявки.
    /// </summary>
    private static PassportWorkEntry BuildEntry(RequestRecord request)
    {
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

    /// <summary>
    /// Показывает окно прогресса поверх текущего окна, блокируя владельца на время
    /// массовой операции. Окно прогресса показывается без отношения «owner»,
    /// чтобы кнопка «Отмена» оставалась активной, пока владелец заблокирован.
    /// Возвращённый <see cref="ProgressDialog"/> нужно закрыть через
    /// <see cref="EndProgress"/> (или Dispose) после завершения операции.
    /// </summary>
    private ProgressDialog BeginProgress(string title, string startText)
    {
        var progress = new ProgressDialog(title, startText);
        progress.StartPosition = FormStartPosition.Manual;
        progress.Location = new Point(
            Left + (Width - progress.Width) / 2,
            Top + (Height - progress.Height) / 2);

        Enabled = false;
        progress.Show();
        Application.DoEvents();

        return progress;
    }

    /// <summary>Закрывает окно прогресса и разблокирует владельца.</summary>
    private void EndProgress(ProgressDialog progress)
    {
        if (progress is not null)
        {
            progress.Close();
            progress.Dispose();
        }

        Enabled = true;
    }

    private void SetStatus(string message) => _lblStatus.Text = message;

    private void SaveToExcel() =>
        SaveReport(new ExcelEquipmentReportExporter(), ".xlsx", "Книга Excel (*.xlsx)|*.xlsx");

    private void SaveToWord() =>
        SaveReport(new WordEquipmentReportExporter(), ".docx", "Документ Word (*.docx)|*.docx");

    private void SaveReport(IEquipmentReportExporter exporter, string extension, string filter)
    {
        using var dialog = new SaveFileDialog
        {
            Title = "Сохранить отчёт «Оборудование по цеху»",
            Filter = $"{filter}|Все файлы (*.*)|*.*",
            AddExtension = true,
            DefaultExt = extension,
            FileName = DefaultFileName(extension),
            OverwritePrompt = true,
        };

        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            // Экспортируем именно то, что видно в списке (с учётом фильтра по паспорту).
            var reportToExport = new EquipmentReport(_report.Workshop, _visibleRows);
            exporter.Export(dialog.FileName, reportToExport);
            MessageBox.Show(this, $"Отчёт сохранён:\n{dialog.FileName}", "Оборудование по цеху",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "Не удалось сохранить отчёт.\n\n" + ex.Message, "Ошибка",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private string DefaultFileName(string extension)
    {
        var workshop = _report.Workshop;
        foreach (var invalid in Path.GetInvalidFileNameChars())
        {
            workshop = workshop.Replace(invalid, ' ');
        }

        return $"Оборудование по цеху - {workshop.Trim()} ({DateTime.Now:yyyy-MM-dd}){extension}";
    }
}

