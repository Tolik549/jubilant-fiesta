using ClosedXML.Excel;

namespace Zayavka.Infrastructure.Excel;

/// <summary>
/// Фабрика книг на ClosedXML — используется в тестах (работает на любой ОС
/// без установленного Excel) и повторяет логику продакшн-реализации на COM.
/// </summary>
public sealed class ClosedXmlWorkbookFactory : IExcelWorkbookFactory
{
    public IExcelWorkbook Open(string filePath) =>
        new ClosedXmlWorkbook(new XLWorkbook(filePath), filePath);

    public IExcelWorkbook OpenReadOnly(string filePath) =>
        new ClosedXmlWorkbook(new XLWorkbook(filePath), filePath);

    public IExcelWorkbook Create() =>
        new ClosedXmlWorkbook(new XLWorkbook());
}

/// <summary>
/// ClosedXML-реализация низкоуровневого доступа к книге Excel.
/// </summary>
public sealed class ClosedXmlWorkbook : IExcelWorkbook
{
    private readonly XLWorkbook _workbook;
    private string? _filePath;
    private bool _closed;

    public ClosedXmlWorkbook(XLWorkbook workbook, string? filePath = null)
    {
        _workbook = workbook ?? throw new ArgumentNullException(nameof(workbook));
        _filePath = filePath;
    }

    public bool IsOpen => !_closed;

    public bool IsReadOnly => false;

    public int SheetCount => _workbook.Worksheets.Count;

    public string? SheetName(int sheetIndex) =>
        sheetIndex >= 1 && sheetIndex <= SheetCount ? _workbook.Worksheet(sheetIndex).Name : null;

    public int FindSheetIndex(string name)
    {
        var sheet = _workbook.Worksheets.FirstOrDefault(
            w => string.Equals(w.Name, name, StringComparison.OrdinalIgnoreCase));
        return sheet is null ? 0 : sheet.Position;
    }

    public int AddSheet(string name) => _workbook.AddWorksheet(name).Position;

    public void RenameSheet(int sheetIndex, string name) =>
        _workbook.Worksheet(sheetIndex).Name = name;

    public void DeleteSheet(int sheetIndex) =>
        _workbook.Worksheet(sheetIndex).Delete();

    public int LastRowUsed(int sheetIndex) =>
        _workbook.Worksheet(sheetIndex).LastRowUsed()?.RowNumber() ?? 0;

    public string ReadText(int sheetIndex, int row, int column) =>
        ExcelCellReader.ReadText(_workbook.Worksheet(sheetIndex).Cell(row, column));

    public string ReadTime(int sheetIndex, int row, int column) =>
        ExcelCellReader.ReadTime(_workbook.Worksheet(sheetIndex).Cell(row, column));

    public object? ReadRawValue(int sheetIndex, int row, int column) =>
        ToRawValue(_workbook.Worksheet(sheetIndex).Cell(row, column));

    public object?[,]? ReadRangeValues(int sheetIndex, int firstRow, int firstColumn, int lastRow, int lastColumn)
    {
        var rows = lastRow - firstRow + 1;
        var cols = lastColumn - firstColumn + 1;
        if (rows <= 0 || cols <= 0)
        {
            return null;
        }

        var worksheet = _workbook.Worksheet(sheetIndex);
        var result = new object?[rows, cols];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < cols; c++)
            {
                result[r, c] = ToRawValue(worksheet.Cell(firstRow + r, firstColumn + c));
            }
        }

        return result;
    }

    /// <summary>
    /// Преобразует значение ячейки в «сырое» CLR-значение (совпадает с тем, что
    /// возвращает COM <c>Range.Value</c>): DateTime/строка/число/bool либо
    /// <c>null</c> для пустых ячеек. Время — доля суток (как в Excel).
    /// </summary>
    private static object? ToRawValue(IXLCell cell)
    {
        if (cell.IsEmpty())
        {
            return null;
        }

        return cell.DataType switch
        {
            XLDataType.DateTime => cell.GetDateTime(),
            XLDataType.TimeSpan => cell.GetTimeSpan().TotalDays,
            XLDataType.Number => cell.GetDouble(),
            XLDataType.Boolean => cell.GetBoolean(),
            XLDataType.Error => null,
            _ => cell.GetString(),
        };
    }

    public void WriteValue(int sheetIndex, int row, int column, string value) =>
        _workbook.Worksheet(sheetIndex).Cell(row, column).Value = value;

    public void WriteText(int sheetIndex, int row, int column, string value)
    {
        var cell = _workbook.Worksheet(sheetIndex).Cell(row, column);
        cell.Style.NumberFormat.Format = "@";
        cell.Value = value;
    }

    public void WriteDate(int sheetIndex, int row, int column, DateTime value)
    {
        var cell = _workbook.Worksheet(sheetIndex).Cell(row, column);
        // Порядок — как в COM-реализации: формат даты ставим ДО значения, чтобы
        // ячейка с унаследованным текстовым форматом «@» не сохранила число как текст.
        // После значения формат повторяем — ячейка гарантированно остаётся «Дата».
        cell.Style.NumberFormat.Format = "dd.MM.yyyy"; // формат отображения «дд.мм.гггг»
        cell.Value = value;                            // ClosedXML сделает тип ячейки DateTime
        cell.Style.NumberFormat.Format = "dd.MM.yyyy";
    }

    public void SetBold(int sheetIndex, int row, int column, bool bold) =>
        _workbook.Worksheet(sheetIndex).Cell(row, column).Style.Font.Bold = bold;

    public void InsertRowsAbove(int sheetIndex, int row, int count)
    {
        if (count <= 0)
        {
            return;
        }

        _workbook.Worksheet(sheetIndex).Row(row).InsertRowsAbove(count);
    }

    public void Save()
    {
        if (_filePath is null)
        {
            throw new InvalidOperationException("Книга не связана с файлом.");
        }

        _workbook.Save();
    }

    public void SaveAs(string filePath)
    {
        var fullPath = Path.GetFullPath(filePath);
        var directory = Path.GetDirectoryName(fullPath);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        _workbook.SaveAs(fullPath);
        _filePath = fullPath;
    }

    public void Close()
    {
        if (_closed)
        {
            return;
        }

        _closed = true;
        _workbook.Dispose();
    }

    public void Dispose() => Close();
}
