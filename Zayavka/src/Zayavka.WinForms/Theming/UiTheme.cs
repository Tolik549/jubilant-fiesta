namespace Zayavka.WinForms.Theming;

/// <summary>
/// Единое визуальное оформление интерфейса: акцентные вкладки, заметные кнопки,
/// подсветка панелей инструментов и строки состояния.
/// </summary>
internal static class UiTheme
{
    /// <summary>Основной акцентный цвет (выбранная вкладка, главные кнопки).</summary>
    public static readonly Color Accent = Color.FromArgb(31, 78, 121);

    /// <summary>Акцентный цвет при наведении.</summary>
    public static readonly Color AccentHover = Color.FromArgb(46, 117, 182);

    /// <summary>Акцентный цвет при нажатии.</summary>
    public static readonly Color AccentPressed = Color.FromArgb(20, 58, 92);

    private static readonly Color TabInactiveBack = Color.FromArgb(228, 236, 245);
    private static readonly Color TabInactiveText = Color.FromArgb(38, 56, 76);
    private static readonly Color TabBorder = Color.FromArgb(176, 196, 216);

    private static readonly Color StripBack = Color.FromArgb(244, 248, 252);
    private static readonly Color StripBorder = Color.FromArgb(206, 220, 234);

    private static readonly Color ButtonBack = Color.FromArgb(250, 252, 255);
    private static readonly Color ButtonText = Color.FromArgb(28, 48, 68);
    private static readonly Color ButtonBorder = Color.FromArgb(150, 175, 200);
    private static readonly Color ButtonHoverBack = Color.FromArgb(222, 236, 250);
    private static readonly Color ButtonPressedBack = Color.FromArgb(198, 220, 242);

    private static readonly Font TabFont = new("Segoe UI", 10F, FontStyle.Regular);
    private static readonly Font TabSelectedFont = new("Segoe UI", 10F, FontStyle.Bold);

    /// <summary>
    /// Включает акцентную отрисовку вкладок: выбранная вкладка выделяется цветом
    /// и жирным шрифтом, остальные — светлым фоном с рамкой.
    /// Вызывать после добавления вкладок, чтобы подобрать ширину по их названиям.
    /// </summary>
    public static void ApplyTabControl(TabControl tabs)
    {
        tabs.DrawMode = TabDrawMode.OwnerDrawFixed;
        tabs.SizeMode = TabSizeMode.Fixed;

        var width = 160;
        var height = TextRenderer.MeasureText("Ag", TabSelectedFont).Height + 18;

        foreach (TabPage page in tabs.TabPages)
        {
            width = Math.Max(width, TextRenderer.MeasureText(page.Text, TabSelectedFont).Width + 40);
        }

        tabs.ItemSize = new Size(width, height);
        tabs.DrawItem += DrawTab;
    }

    /// <summary>
    /// Оформляет панель инструментов: светлый фон, рамка и видимые кнопки
    /// с подсветкой при наведении.
    /// </summary>
    public static void ApplyToolStrip(ToolStrip strip)
    {
        strip.GripStyle = ToolStripGripStyle.Hidden;
        strip.BackColor = StripBack;
        strip.Padding = new Padding(6, 4, 6, 4);
        strip.RenderMode = ToolStripRenderMode.Professional;
        strip.Renderer = new ThemeToolStripRenderer();
    }

    /// <summary>Оформляет строку состояния: светлый фон и тёмный текст.</summary>
    public static void ApplyStatusStrip(StatusStrip strip)
    {
        strip.BackColor = StripBack;
        strip.ForeColor = TabInactiveText;
    }

    /// <summary>
    /// Создаёт кнопку в едином стиле: светлая с синей рамкой либо акцентная
    /// (primary) — для главного действия.
    /// </summary>
    public static Button CreateButton(string text, Action onClick, bool primary = false)
    {
        var button = new Button
        {
            Text = text,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            MinimumSize = new Size(0, 30),
            Padding = new Padding(10, 3, 10, 3),
            Margin = new Padding(0, 0, 8, 0),
        };

        StyleButton(button, primary);
        button.Click += (_, _) => onClick();
        return button;
    }

    /// <summary>Применяет единый стиль к существующей кнопке (например, OK/Отмена).</summary>
    public static void StyleButton(Button button, bool primary = false)
    {
        button.FlatStyle = FlatStyle.Flat;
        button.UseVisualStyleBackColor = false;
        button.Cursor = Cursors.Hand;
        button.FlatAppearance.BorderSize = 1;

        if (primary)
        {
            button.BackColor = Accent;
            button.ForeColor = Color.White;
            button.FlatAppearance.BorderColor = Accent;
            button.FlatAppearance.MouseOverBackColor = AccentHover;
            button.FlatAppearance.MouseDownBackColor = AccentPressed;
        }
        else
        {
            button.BackColor = ButtonBack;
            button.ForeColor = ButtonText;
            button.FlatAppearance.BorderColor = ButtonBorder;
            button.FlatAppearance.MouseOverBackColor = ButtonHoverBack;
            button.FlatAppearance.MouseDownBackColor = ButtonPressedBack;
        }
    }

    private static void DrawTab(object? sender, DrawItemEventArgs e)
    {
        if (sender is not TabControl tabs || e.Index < 0 || e.Index >= tabs.TabPages.Count)
        {
            return;
        }

        var bounds = e.Bounds;
        var selected = e.Index == tabs.SelectedIndex;

        using (var back = new SolidBrush(selected ? Accent : TabInactiveBack))
        {
            e.Graphics.FillRectangle(back, bounds);
        }

        if (!selected)
        {
            using var border = new Pen(TabBorder);
            e.Graphics.DrawLine(border, bounds.Left, bounds.Bottom - 1, bounds.Right, bounds.Bottom - 1);
            e.Graphics.DrawLine(border, bounds.Right - 1, bounds.Top + 4, bounds.Right - 1, bounds.Bottom - 5);
        }

        TextRenderer.DrawText(
            e.Graphics,
            tabs.TabPages[e.Index].Text,
            selected ? TabSelectedFont : TabFont,
            bounds,
            selected ? Color.White : TabInactiveText,
            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
            TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
    }

    /// <summary>
    /// Цветовая схема панелей инструментов в тон остальному оформлению.
    /// </summary>
    private sealed class ThemeColorTable : ProfessionalColorTable
    {
        public override Color ToolStripGradientBegin => StripBack;
        public override Color ToolStripGradientMiddle => StripBack;
        public override Color ToolStripGradientEnd => StripBack;
        public override Color ToolStripBorder => StripBorder;
        public override Color SeparatorDark => ButtonBorder;
        public override Color SeparatorLight => Color.White;
    }

    /// <summary>
    /// Отрисовщик панели инструментов: кнопки всегда имеют рамку и светлый фон,
    /// при наведении/нажатии — акцентную подсветку.
    /// </summary>
    private sealed class ThemeToolStripRenderer : ToolStripProfessionalRenderer
    {
        public ThemeToolStripRenderer() : base(new ThemeColorTable())
        {
            RoundedEdges = false;
        }

        protected override void OnRenderButtonBackground(ToolStripItemRenderEventArgs e)
        {
            if (e.Item is not ToolStripButton button || !button.Enabled)
            {
                base.OnRenderButtonBackground(e);
                return;
            }

            var bounds = new Rectangle(0, 0, button.Width - 1, button.Height - 1);
            var backColor = button.Pressed
                ? ButtonPressedBack
                : button.Selected
                    ? ButtonHoverBack
                    : ButtonBack;

            using (var brush = new SolidBrush(backColor))
            {
                e.Graphics.FillRectangle(brush, bounds);
            }

            using var pen = new Pen(button.Selected || button.Pressed ? Accent : ButtonBorder);
            e.Graphics.DrawRectangle(pen, bounds);
        }

        protected override void OnRenderToolStripBorder(ToolStripRenderEventArgs e)
        {
            base.OnRenderToolStripBorder(e);

            var bounds = e.AffectedBounds;
            using var pen = new Pen(StripBorder);
            e.Graphics.DrawLine(pen, bounds.Left, bounds.Bottom - 1, bounds.Right, bounds.Bottom - 1);
        }
    }
}
