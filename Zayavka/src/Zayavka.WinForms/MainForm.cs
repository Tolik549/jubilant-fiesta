using System.Reflection;
using Zayavka.Domain.Abstractions;
using Zayavka.Infrastructure.Logging;
using Zayavka.WinForms.Configuration;
using Zayavka.WinForms.Theming;
using Zayavka.WinForms.Views;

namespace Zayavka.WinForms;

/// <summary>
/// Главное окно приложения с двумя вкладками:
/// «Паспорта оборудования» и «Импорт заявок».
/// </summary>
public sealed class MainForm : Form
{
    private const int MinimumWindowWidth = 1020;
    private const int MinimumWindowHeight = 520;

    private readonly IPassportRepository _passportRepository;
    private readonly IRequestJournalService _journalService;
    private readonly IAppLogger? _logger;
    private readonly IAppConfig _config;
    private readonly WindowPlacementStore _windowPlacement = new();

    private PassportTabControl _passportTab = null!;

    public MainForm(
        IAppConfig config,
        IPassportRepository passportRepository,
        IRequestJournalService journalService,
        IAppLogger? logger = null)
    {
        _config = config ?? throw new ArgumentNullException(nameof(config));
        _passportRepository = passportRepository ?? throw new ArgumentNullException(nameof(passportRepository));
        _journalService = journalService ?? throw new ArgumentNullException(nameof(journalService));
        _logger = logger;
        InitializeComponent();
    }

    private void InitializeComponent()
    {
        Text = $"Импорт заявок {VersionText()}";
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(1340, 634);
        MinimumSize = new Size(MinimumWindowWidth, MinimumWindowHeight);
        Font = new Font("Segoe UI", 9F);

        var tabControl = new TabControl { Dock = DockStyle.Fill };

        _passportTab = new PassportTabControl(_passportRepository) { Dock = DockStyle.Fill };

        var passportPage = new TabPage("Паспорта оборудования") { Padding = new Padding(6) };
        passportPage.Controls.Add(_passportTab);

        var importPage = new TabPage("Импорт заявок") { Padding = new Padding(6) };
        var importRequestsTab = new ImportRequestsTabControl(_config, _journalService, _passportRepository, _logger) { Dock = DockStyle.Fill };
        importPage.Controls.Add(importRequestsTab);

        tabControl.TabPages.Add(passportPage);
        tabControl.TabPages.Add(importPage);

        // Акцентное оформление вкладок (выбранная — тёмно-синяя с белым текстом).
        UiTheme.ApplyTabControl(tabControl);

        // Автоматический импорт заявок при каждом открытии вкладки «Импорт заявок».
        tabControl.SelectedIndexChanged += (_, _) =>
        {
            if (tabControl.SelectedTab == importPage)
            {
                importRequestsTab.ImportIfConfigured();
            }
        };

        Controls.Add(tabControl);

        // Окно всегда открывается в обычном (нераспахнутом) виде. Размер, положение
        // и ширину панелей, если пользователь их менял, восстанавливаем из
        // window_config.ini рядом с exe.
        ApplyWindowPlacement();
        FormClosing += (_, _) => _windowPlacement.Save(this, _passportTab.SplitterDistance);
    }

    /// <summary>
    /// Восстанавливает сохранённые размер/положение окна и ширину панели списка
    /// паспортов. Окно всегда открывается в обычном (нераспахнутом) виде; если
    /// сохранённых значений нет — используется размер по умолчанию по центру экрана.
    /// </summary>
    private void ApplyWindowPlacement()
    {
        var placement = _windowPlacement.Load();
        if (placement is null)
        {
            return;
        }

        _passportTab.SplitterDistance = placement.SplitterDistance;

        StartPosition = FormStartPosition.Manual;
        Bounds = ClampToWorkingArea(placement.Bounds);
    }

    /// <summary>
    /// Приводит сохранённые границы окна к видимой области экрана: окно не должно
    /// оказаться за пределами монитора (например, после смены разрешения).
    /// </summary>
    private static Rectangle ClampToWorkingArea(Rectangle bounds)
    {
        var screen = Screen.AllScreens.FirstOrDefault(s => s.WorkingArea.IntersectsWith(bounds))
                     ?? Screen.PrimaryScreen;
        var area = screen?.WorkingArea ?? bounds;

        var width = Math.Min(Math.Max(bounds.Width, MinimumWindowWidth), area.Width);
        var height = Math.Min(Math.Max(bounds.Height, MinimumWindowHeight), area.Height);
        var left = Math.Clamp(bounds.Left, area.Left, area.Right - width);
        var top = Math.Clamp(bounds.Top, area.Top, area.Bottom - height);

        return new Rectangle(left, top, width, height);
    }

    /// <summary>Версия сборки для отображения в заголовке окна.</summary>
    private static string VersionText()
    {
        var info = typeof(MainForm).Assembly
            .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;

        if (!string.IsNullOrWhiteSpace(info))
        {
            return info;
        }

        return typeof(MainForm).Assembly.GetName().Version?.ToString(3) ?? string.Empty;
    }
}
