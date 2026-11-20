using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace Zayavka.Infrastructure.Excel;

/// <summary>
/// Фабрика книг Excel на живом Microsoft Excel (COM).
/// </summary>
[SupportedOSPlatform("windows")]
public sealed class ComExcelWorkbookFactory : IExcelWorkbookFactory
{
    public IExcelWorkbook Open(string filePath) => ComExcelWorkbook.OpenExisting(filePath);

    public IExcelWorkbook Create() => ComExcelWorkbook.CreateNew();
}

/// <summary>
/// Работа с книгой Excel через живой Microsoft Excel (COM-автоматизация,
/// позднее связывание). Правятся только нужные ячейки, а сохранение выполняет
/// сам Excel: оформление файла и остальные ячейки не изменяются, резервные копии
/// не создаются. DisplayAlerts не подавляется — в многопользовательском режиме
/// Excel сам предупреждает о занятом файле и об одновременном заполнении,
/// предлагая сохранить значения одного из пользователей.
/// </summary>
/// <remarks>
/// Запускается новый экземпляр Excel в фоне (без видимого окна). Если файл уже
/// открыт (в том числе другим пользователем), Excel сам предложит «Открыть только
/// для чтения / Уведомить / Отмена» и предупредит об одновременном заполнении при
/// сохранении. После операции закрываются книга и Excel.
/// </remarks>
[SupportedOSPlatform("windows")]
public sealed class ComExcelWorkbook : IExcelWorkbook
{
    // XlInsertShiftDirection.xlShiftDown.
    private const int XlShiftDown = -4121;

    private dynamic? _excel;
    private dynamic? _workbook;
    private bool _ownsApplication;
    private bool _ownsWorkbook;
    private bool _closed;

    private ComExcelWorkbook()
    {
    }

    /// <summary>Открывает существующий файл через Excel.</summary>
    public static IExcelWorkbook OpenExisting(string filePath)
    {
        var wb = new ComExcelWorkbook();
        wb.ConnectToExcel();
        // Если файл занят другим пользователем, Excel сам покажет диалог
        // «файл используется» (Read-Only / Уведомить / Отмена).
        wb._workbook = wb._excel!.Workbooks.Open(Path.GetFullPath(filePath));
        wb._ownsWorkbook = true;
        return wb;
    }

    /// <summary>Создаёт новую пустую книгу.</summary>
    public static IExcelWorkbook CreateNew()
    {
        var wb = new ComExcelWorkbook();
        wb.ConnectToExcel();
        wb._workbook = wb._excel!.Workbooks.Add();
        wb._ownsWorkbook = true;
        return wb;
    }

    private void ConnectToExcel()
    {
        // Запускаем новый экземпляр Excel. Если файл уже открыт (в том числе
        // другим пользователем), Excel сам предупредит об этом при открытии.
        var excelType = Type.GetTypeFromProgID("Excel.Application")
            ?? throw new InvalidOperationException(
                "Microsoft Excel не установлен на этом компьютере. Установите Excel и повторите операцию.");

        _excel = Activator.CreateInstance(excelType);
        _ownsApplication = true;

        // Excel запускаем в фоне — без видимого окна для пользователя (файлы
        // журнала и паспортов открываются скрытно). DisplayAlerts при этом
        // НЕ подавляем: Excel всё равно предупредит о занятом файле /
        // одновременном заполнении, показав свой диалог поверх фонового окна.
        _excel!.Visible = false;
    }

    public bool IsOpen => !_closed && _workbook is not null;

    public int SheetCount => _workbook is null ? 0 : (int)_workbook.Worksheets.Count;

    public string? SheetName(int sheetIndex)
    {
        if (_workbook is null)
        {
            return null;
        }

        try
        {
            return (string?)_workbook.Worksheets[sheetIndex].Name;
        }
        catch
        {
            return null;
        }
    }

    public int FindSheetIndex(string name)
    {
        if (_workbook is null)
        {
            return 0;
        }

        var count = (int)_workbook.Worksheets.Count;
        for (var i = 1; i <= count; i++)
        {
            dynamic sheet = _workbook.Worksheets[i];
            var sheetName = (string?)sheet.Name;
            if (string.Equals(sheetName, name, StringComparison.OrdinalIgnoreCase))
            {
                return (int)sheet.Index;
            }
        }

        return 0;
    }

    public int AddSheet(string name)
    {
        EnsureWorkbook();
        dynamic sheet = _workbook!.Worksheets.Add();
        sheet.Name = name;
        return (int)sheet.Index;
    }

    public void RenameSheet(int sheetIndex, string name)
    {
        EnsureWorkbook();
        _workbook!.Worksheets[sheetIndex].Name = name;
    }

    public void DeleteSheet(int sheetIndex)
    {
        EnsureWorkbook();
        dynamic sheet = _workbook!.Worksheets[sheetIndex];
        sheet.Delete();
    }

    public int LastRowUsed(int sheetIndex)
    {
        EnsureWorkbook();
        dynamic sheet = _workbook!.Worksheets[sheetIndex];
        dynamic used = sheet.UsedRange;
        var lastRow = (int)used.Row + (int)used.Rows.Count - 1;

        // Пустой лист: UsedRange всё равно возвращает A1 — проверяем значение.
        if (lastRow <= 1 && IsEmptyValue(RawValue(sheetIndex, 1, 1)))
        {
            return 0;
        }

        return Math.Max(1, lastRow);
    }

    public string ReadText(int sheetIndex, int row, int column) =>
        ExcelCellReader.ReadText(RawValue(sheetIndex, row, column));

    public string ReadTime(int sheetIndex, int row, int column) =>
        ExcelCellReader.ReadTime(RawValue(sheetIndex, row, column));


    public void WriteValue(int sheetIndex, int row, int column, string value)
    {
        EnsureWorkbook();
        dynamic cell = _workbook!.Worksheets[sheetIndex].Cells[row, column];
        // Value2 — «сырое» значение: строка сохраняется как есть, без локального разбора.
        cell.Value2 = value;
    }

    public void WriteText(int sheetIndex, int row, int column, string value)
    {
        EnsureWorkbook();
        dynamic cell = _workbook!.Worksheets[sheetIndex].Cells[row, column];
        cell.NumberFormat = "@";
        cell.Value2 = value;
    }

    public void SetBold(int sheetIndex, int row, int column, bool bold)
    {
        EnsureWorkbook();
        _workbook!.Worksheets[sheetIndex].Cells[row, column].Font.Bold = bold;
    }

    public void InsertRowsAbove(int sheetIndex, int row, int count)
    {
        if (count <= 0)
        {
            return;
        }

        EnsureWorkbook();
        dynamic sheet = _workbook!.Worksheets[sheetIndex];
        dynamic rows = sheet.Range(row + ":" + (row + count - 1));
        rows.Insert(XlShiftDown);
    }

    public void Save()
    {
        EnsureWorkbook();
        _workbook!.Save();
    }

    public void SaveAs(string filePath)
    {
        EnsureWorkbook();

        var fullPath = Path.GetFullPath(filePath);
        var directory = Path.GetDirectoryName(fullPath);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        _workbook!.SaveAs(fullPath);
    }

    public void Close()
    {
        if (_closed)
        {
            return;
        }

        _closed = true;

        if (_workbook is not null)
        {
            if (_ownsWorkbook)
            {
                try
                {
                    _workbook.Close(false);
                }
                catch
                {
                    // Уже сохранено через Save/SaveAs.
                }
            }

            try
            {
                Marshal.FinalReleaseComObject((object)_workbook);
            }
            catch
            {
                // RCW уже освобождён.
            }

            _workbook = null;
        }

        if (_excel is not null)
        {
            if (_ownsApplication)
            {
                try
                {
                    _excel.Quit();
                }
                catch
                {
                    // Пользователь уже закрыл Excel.
                }
            }

            try
            {
                Marshal.FinalReleaseComObject((object)_excel);
            }
            catch
            {
                // RCW уже освобождён.
            }

            _excel = null;
        }

        // Принудительно освобождаем RCW, чтобы Excel-процесс завершился,
        // если мы его запускали.
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }

    public void Dispose() => Close();

    private void EnsureWorkbook()
    {
        if (_workbook is null)
        {
            throw new InvalidOperationException("Книга Excel не открыта.");
        }
    }

    private object? RawValue(int sheetIndex, int row, int column)
    {
        if (_workbook is null)
        {
            return null;
        }

        try
        {
            // Value (а не Value2): для ячеек с форматом даты/времени возвращает DateTime.
            return _workbook.Worksheets[sheetIndex].Cells[row, column].Value;
        }
        catch
        {
            return null;
        }
    }

    private static bool IsEmptyValue(object? value) =>
        value is null
        || value is System.Reflection.Missing
        || value is DBNull
        || (value is string text && text.Length == 0);
}
