namespace Zayavka.Infrastructure.Excel;

/// <summary>
/// Низкоуровневый доступ к книге Excel для «точечной» работы с ячейками:
/// изменяются только нужные ячейки, остальные данные и оформление не затрагиваются.
/// Индексы листов, строк и столбцов — 1-based (как в Excel).
/// </summary>
public interface IExcelWorkbook : IDisposable
{
    /// <summary>Открыта ли книга.</summary>
    bool IsOpen { get; }

    /// <summary>Количество листов в книге.</summary>
    int SheetCount { get; }

    /// <summary>Имя листа (1-based) или <c>null</c>, если индекс вне диапазона.</summary>
    string? SheetName(int sheetIndex);

    /// <summary>1-based индекс листа по имени (без учёта регистра); 0 — не найден.</summary>
    int FindSheetIndex(string name);

    /// <summary>Добавляет лист с именем и возвращает его 1-based индекс.</summary>
    int AddSheet(string name);

    /// <summary>Переименовывает лист.</summary>
    void RenameSheet(int sheetIndex, string name);

    /// <summary>Удаляет лист.</summary>
    void DeleteSheet(int sheetIndex);

    /// <summary>Последняя строка листа с данными/оформлением; 0 — лист пуст.</summary>
    int LastRowUsed(int sheetIndex);

    /// <summary>Читает значение ячейки как текст (дата → dd.MM.yyyy, число → без лишних нулей).</summary>
    string ReadText(int sheetIndex, int row, int column);

    /// <summary>Читает значение ячейки как время HH:mm.</summary>
    string ReadTime(int sheetIndex, int row, int column);

    /// <summary>Пишет значение как текст (без локального разбора, формат ячейки не меняется).</summary>
    void WriteValue(int sheetIndex, int row, int column, string value);

    /// <summary>Пишет значение в текстовом формате (NumberFormat "@"), как в исходном проекте.</summary>
    void WriteText(int sheetIndex, int row, int column, string value);

    /// <summary>Делает шрифт ячейки полужирным (для заголовков).</summary>
    void SetBold(int sheetIndex, int row, int column, bool bold);

    /// <summary>Вставляет <paramref name="count"/> пустых строк выше указанной (остальные сдвигаются вниз).</summary>
    void InsertRowsAbove(int sheetIndex, int row, int count);

    /// <summary>Сохраняет книгу (если она открыта из файла).</summary>
    void Save();

    /// <summary>Сохраняет книгу в файл (для новых книг).</summary>
    void SaveAs(string filePath);

    /// <summary>Закрывает книгу/Excel. Книгу, уже открытую пользователем, не закрывает.</summary>
    void Close();
}

/// <summary>
/// Фабрика книг Excel. Продакшн-реализация — <see cref="ComExcelWorkbook"/>
/// (живой Microsoft Excel через COM), тесты — <see cref="ClosedXmlWorkbook"/>.
/// </summary>
public interface IExcelWorkbookFactory
{
    /// <summary>Открывает существующий файл (переиспользует уже открытую в Excel книгу).</summary>
    IExcelWorkbook Open(string filePath);

    /// <summary>Создаёт новую пустую книгу.</summary>
    IExcelWorkbook Create();
}
