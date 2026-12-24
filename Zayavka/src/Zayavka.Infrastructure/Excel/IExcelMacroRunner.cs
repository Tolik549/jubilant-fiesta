namespace Zayavka.Infrastructure.Excel;

/// <summary>
/// Умеет запускать VBA-макрос из открытой книги Excel через
/// <c>Application.Run</c> (позднее связывание). Продакшн-реализация —
/// <see cref="ComExcelWorkbook"/> (живой Microsoft Excel, Windows);
/// тестовая <see cref="ClosedXmlWorkbook"/> макросы не запускает
/// (реализация интерфейса не предоставляет).
/// </summary>
public interface IExcelMacroRunner
{
    /// <summary>
    /// Запускает макрос <paramref name="macroName"/> в контексте открытой книги
    /// с указанными параметрами и возвращает результат макроса (или <c>null</c>).
    /// Имя макроса может быть как простым (напр. <c>ЗакрытьЗаявку</c>), так и
    /// с префиксом книги/модуля (напр. <c>'Журнал.xlsm'!Module1.ЗакрытьЗаявку</c>).
    /// </summary>
    object? RunMacro(string macroName, params object?[] parameters);
}
