using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Zayavka.Domain;
using Zayavka.Domain.Abstractions;

namespace Zayavka.Infrastructure.Export;

/// <summary>
/// Сохраняет отчёт «Оборудование по цеху» в файл Word (.docx) через
/// DocumentFormat.OpenXml. Файл создаётся заново, Microsoft Word для этого
/// не требуется.
/// </summary>
public sealed class WordEquipmentReportExporter : IEquipmentReportExporter
{
    private static readonly string[] Headers =
        { "№", "Оборудование", "Префикс", "Наименование", "Номер", "Цех", "Кол-во заявок" };

    /// <summary>Ширины столбцов таблицы в твипах (1/20 пункта).</summary>
    private static readonly string[] ColumnWidths =
        { "700", "2600", "1100", "1900", "900", "1000", "1300" };

    public bool CanExport(string filePath) =>
        filePath.EndsWith(".docx", StringComparison.OrdinalIgnoreCase);

    public void Export(string filePath, EquipmentReport report)
    {
        if (report is null)
        {
            throw new ArgumentNullException(nameof(report));
        }

        using var document = WordprocessingDocument.Create(filePath, WordprocessingDocumentType.Document);
        var mainPart = document.AddMainDocumentPart();
        var body = new Body();

        body.Append(MakeTitle($"Оборудование по цеху: {report.Workshop}"));
        body.Append(MakeDateParagraph($"Сформировано: {DateTime.Now:dd.MM.yyyy HH:mm}"));
        body.Append(MakeTable(report));

        // Альбомная ориентация и небольшие поля, чтобы широкая таблица поместилась.
        body.Append(MakeSectionProperties());

        mainPart.Document = new Document(body);
        mainPart.Document.Save();
    }

    private static Paragraph MakeTitle(string text)
    {
        var run = new Run(
            new RunProperties(new RunFonts { Ascii = "Times New Roman", HighAnsi = "Times New Roman" }, new Bold()),
            new Text(text));

        return new Paragraph(
            new ParagraphProperties(
                new SpacingBetweenLines { After = "240" },
                new Justification { Val = JustificationValues.Center }),
            run);
    }

    private static Paragraph MakeDateParagraph(string text) =>
        new(
            new ParagraphProperties(
                new SpacingBetweenLines { After = "240" },
                new Justification { Val = JustificationValues.Center }),
            new Run(new Text(text)));

    private static Table MakeTable(EquipmentReport report)
    {
        var grid = new TableGrid();
        foreach (var width in ColumnWidths)
        {
            grid.Append(new GridColumn { Width = width });
        }

        var table = new Table(
            new TableProperties(
                new TableWidth { Width = "9500", Type = TableWidthUnitValues.Dxa },
                new TableBorders(
                    new TopBorder { Val = BorderValues.Single, Size = 4 },
                    new LeftBorder { Val = BorderValues.Single, Size = 4 },
                    new BottomBorder { Val = BorderValues.Single, Size = 4 },
                    new RightBorder { Val = BorderValues.Single, Size = 4 },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4 },
                    new InsideVerticalBorder { Val = BorderValues.Single, Size = 4 }),
                new TableLayout { Type = TableLayoutValues.Fixed }),
            grid);

        var headerRow = new TableRow();
        foreach (var header in Headers)
        {
            headerRow.Append(MakeCell(header, isHeader: true));
        }

        table.Append(headerRow);

        var index = 1;
        foreach (var item in report.Rows)
        {
            var dataRow = new TableRow();
            dataRow.Append(MakeCell(index.ToString(), isNumber: true));
            dataRow.Append(MakeCell(item.Descriptor));
            dataRow.Append(MakeCell(item.Prefix));
            dataRow.Append(MakeCell(item.Name));
            dataRow.Append(MakeCell(item.Number, isNumber: true));
            dataRow.Append(MakeCell(item.Workshop));
            dataRow.Append(MakeCell(item.RequestCount.ToString(), isNumber: true));
            table.Append(dataRow);
            index++;
        }

        return table;
    }

    private static TableCell MakeCell(string text, bool isHeader = false, bool isNumber = false)
    {
        var run = isHeader
            ? new Run(new RunProperties(new Bold()), new Text(text))
            : new Run(new Text(text));

        var justify = isHeader || isNumber ? JustificationValues.Center : JustificationValues.Left;

        return new TableCell(
            new Paragraph(
                new ParagraphProperties(new Justification { Val = justify }),
                run));
    }

    private static SectionProperties MakeSectionProperties()
    {
        // A4 альбомная ориентация: ширина 16838 твип, высота 11906 твип.
        var pageSize = new PageSize
        {
            Width = 16838U,
            Height = 11906U,
            Orient = PageOrientationValues.Landscape,
        };

        var pageMargin = new PageMargin
        {
            Top = 720,
            Right = 720,
            Bottom = 720,
            Left = 720,
            Header = 360,
            Footer = 360,
            Gutter = 0,
        };

        return new SectionProperties(pageSize, pageMargin);
    }
}
