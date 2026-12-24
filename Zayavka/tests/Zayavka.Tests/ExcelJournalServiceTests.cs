using ClosedXML.Excel;
using Zayavka.Domain;
using Zayavka.Infrastructure.Configuration;
using Zayavka.Infrastructure.Excel;

namespace Zayavka.Tests;

public sealed class ExcelJournalServiceTests : IDisposable
{
    private readonly string _root;
    private readonly IniAppConfig _config;

    public ExcelJournalServiceTests()
    {
        _root = Path.Combine(Path.GetTempPath(), "zayavka_journal_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_root);

        _config = new IniAppConfig(
            Path.Combine(_root, "passport_config.ini"),
            Path.Combine(_root, "import_requests_config.ini"));
    }

    public void Dispose()
    {
        try
        {
            Directory.Delete(_root, recursive: true);
        }
        catch
        {
            // Игнорируем проблемы очистки временных файлов.
        }
    }

    private ExcelJournalService CreateService() =>
        new(_config, new ClosedXmlWorkbookFactory(), () => new DateTime(2025, 11, 3, 10, 30, 0));

    private string CreateJournal(params (int Number, string Workshop, string Volume, string Permission, string Comment)[] rows)
    {
        var path = Path.Combine(_root, "Журнал.xlsx");

        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Заявки");
        sheet.Cell(1, 1).Value = "Номер заявки";
        sheet.Cell(1, 4).Value = "Цех";
        sheet.Cell(1, 5).Value = "Префикс";
        sheet.Cell(1, 6).Value = "Наименование";
        sheet.Cell(1, 7).Value = "Номер";
        sheet.Cell(1, 11).Value = "Объем работ";
        sheet.Cell(1, 14).Value = "Дата окончания";
        sheet.Cell(1, 23).Value = "Разрешение";
        sheet.Cell(1, 24).Value = "Комментарий";
        sheet.Cell(1, 25).Value = "Дата ввода в резерв";
        sheet.Cell(1, 26).Value = "Время ввода в резерв";

        var row = 2;
        foreach (var item in rows)
        {
            sheet.Cell(row, 1).Value = item.Number.ToString();
            sheet.Cell(row, 2).Value = "01.01.2025";
            sheet.Cell(row, 4).Value = item.Workshop;
            sheet.Cell(row, 5).Value = "1";
            sheet.Cell(row, 6).Value = "КЭН";
            sheet.Cell(row, 7).Value = "3";
            sheet.Cell(row, 11).Value = item.Volume;
            sheet.Cell(row, 14).Value = "15.01.2025";
            if (item.Permission.Length > 0)
            {
                sheet.Cell(row, 23).Value = item.Permission;
            }

            if (item.Comment.Length > 0)
            {
                sheet.Cell(row, 24).Value = item.Comment;
            }

            row++;
        }

        workbook.SaveAs(path);
        return path;
    }

    /// <summary>
    /// Создаёт журнал с заполненной колонкой «Дата/Время ввода в резерв» (Y/Z).
    /// </summary>
    private string CreateJournalWithReserve(
        params (int Number, string Workshop, string Volume, string Permission, string Comment, string ReserveDate, string ReserveTime)[] rows)
    {
        var path = Path.Combine(_root, "Журнал.xlsx");

        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Заявки");
        sheet.Cell(1, 1).Value = "Номер заявки";
        sheet.Cell(1, 4).Value = "Цех";
        sheet.Cell(1, 5).Value = "Префикс";
        sheet.Cell(1, 6).Value = "Наименование";
        sheet.Cell(1, 7).Value = "Номер";
        sheet.Cell(1, 11).Value = "Объем работ";
        sheet.Cell(1, 14).Value = "Дата окончания";
        sheet.Cell(1, 23).Value = "Разрешение";
        sheet.Cell(1, 24).Value = "Комментарий";
        sheet.Cell(1, 25).Value = "Дата ввода в резерв";
        sheet.Cell(1, 26).Value = "Время ввода в резерв";

        var row = 2;
        foreach (var item in rows)
        {
            sheet.Cell(row, 1).Value = item.Number.ToString();
            sheet.Cell(row, 2).Value = "01.01.2025";
            sheet.Cell(row, 4).Value = item.Workshop;
            sheet.Cell(row, 5).Value = "1";
            sheet.Cell(row, 6).Value = "КЭН";
            sheet.Cell(row, 7).Value = "3";
            sheet.Cell(row, 11).Value = item.Volume;
            sheet.Cell(row, 14).Value = "15.01.2025";
            if (item.Permission.Length > 0)
            {
                sheet.Cell(row, 23).Value = item.Permission;
            }

            if (item.Comment.Length > 0)
            {
                sheet.Cell(row, 24).Value = item.Comment;
            }

            if (item.ReserveDate.Length > 0)
            {
                sheet.Cell(row, 25).Value = item.ReserveDate;
            }

            if (item.ReserveTime.Length > 0)
            {
                sheet.Cell(row, 26).Value = item.ReserveTime;
            }

            row++;
        }

        workbook.SaveAs(path);
        return path;
    }

    /// <summary>
    /// Создаёт журнал, где «Дата ввода в резерв» (Y) — «голое» число, серийный
    /// номер OADate без формата даты (как сохраняли старые/ошибочные версии).
    /// </summary>
    private string CreateJournalWithNumericReserve(double reserveDate, string reserveTime)
    {
        var path = Path.Combine(_root, "Журнал.xlsx");

        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Заявки");
        sheet.Cell(1, 1).Value = "Номер заявки";
        sheet.Cell(1, 23).Value = "Разрешение";
        sheet.Cell(1, 24).Value = "Комментарий";
        sheet.Cell(1, 25).Value = "Дата ввода в резерв";
        sheet.Cell(1, 26).Value = "Время ввода в резерв";

        sheet.Cell(2, 1).Value = "70";
        sheet.Cell(2, 2).Value = "01.01.2025";
        sheet.Cell(2, 4).Value = "КТЦ";
        sheet.Cell(2, 5).Value = "1";
        sheet.Cell(2, 6).Value = "КЭН";
        sheet.Cell(2, 7).Value = "3";
        sheet.Cell(2, 11).Value = "ТО насоса";
        sheet.Cell(2, 14).Value = "15.01.2025";
        sheet.Cell(2, 25).Value = reserveDate;   // число-дата без формата даты
        sheet.Cell(2, 26).Value = reserveTime;

        workbook.SaveAs(path);
        return path;
    }

    /// <summary>
    /// Создаёт журнал, где «Дата окончания» (N) — «голое» число, серийный номер
    /// OADate без формата даты (как сохраняли старые/ошибочные версии).
    /// </summary>
    private string CreateJournalWithNumericEndDate(double endDate)
    {
        var path = Path.Combine(_root, "Журнал.xlsx");

        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Заявки");
        sheet.Cell(1, 1).Value = "Номер заявки";
        sheet.Cell(1, 14).Value = "Дата окончания";
        sheet.Cell(1, 23).Value = "Разрешение";
        sheet.Cell(1, 24).Value = "Комментарий";

        sheet.Cell(2, 1).Value = "70";
        sheet.Cell(2, 2).Value = "01.01.2025";
        sheet.Cell(2, 4).Value = "КТЦ";
        sheet.Cell(2, 5).Value = "1";
        sheet.Cell(2, 6).Value = "КЭН";
        sheet.Cell(2, 7).Value = "3";
        sheet.Cell(2, 11).Value = "ТО насоса";
        sheet.Cell(2, 14).Value = endDate;       // число-дата без формата даты

        workbook.SaveAs(path);
        return path;
    }

    [Fact]
    public void ImportOpenRequests_ReturnsOnlyOpenRows()
    {
        var path = CreateJournal(
            (70, "КТЦ", "ТО насоса", "", ""),
            (71, "ЭЦ", "ТО ЭД", "Разрешено", ""),
            (72, "ЭЦ", "Замена", "", "продлено"));
        _config.SetJournalPath(path);
        var service = CreateService();

        var requests = service.ImportOpenRequests();

        var request = Assert.Single(requests);
        Assert.Equal("70", request.Number);
        Assert.Equal("КТЦ", request.Workshop);
        Assert.Equal("ТО насоса", request.Volume);
        Assert.Equal("ОТКРЫТА", request.Status);
        Assert.Equal(2, request.SourceRow);
    }

    [Fact]
    public void ImportAllRequests_ReturnsOpenAndClosedRows()
    {
        var path = CreateJournal(
            (70, "КТЦ", "ТО насоса", "", ""),
            (71, "ЭЦ", "ТО ЭД", "Разрешено", ""),
            (72, "ЭЦ", "Замена", "", "продлено"));
        _config.SetJournalPath(path);
        var service = CreateService();

        var requests = service.ImportAllRequests();

        Assert.Equal(3, requests.Count);
        Assert.Equal("70", requests[0].Number);
        Assert.Equal("ОТКРЫТА", requests[0].Status);
        Assert.Equal("71", requests[1].Number);
        Assert.Equal("ЗАКРЫТА", requests[1].Status);
        Assert.Equal("72", requests[2].Number);
        Assert.Equal("ЗАКРЫТА", requests[2].Status);
    }

    [Fact]
    public void ImportAllRequests_MissingFile_ReturnsEmpty()
    {
        _config.SetJournalPath(Path.Combine(_root, "нет_файла.xlsx"));
        var service = CreateService();

        Assert.Empty(service.ImportAllRequests());
    }

    [Fact]
    public void ImportOpenRequests_MissingFile_ReturnsEmpty()
    {
        _config.SetJournalPath(Path.Combine(_root, "нет_файла.xlsx"));
        var service = CreateService();

        Assert.Empty(service.ImportOpenRequests());
    }

    [Fact]
    public void CloseRequest_WritesPermissionAndActualDate()
    {
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        service.CloseRequest(request);

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        Assert.Equal("Разрешено", sheet.Cell(2, 23).GetString());
        var resultDateCell = sheet.Cell(2, 21);
        Assert.Equal(new DateTime(2025, 11, 3), resultDateCell.GetDateTime().Date);
        Assert.Contains("dd.MM.yyyy", resultDateCell.Style.NumberFormat.Format);
        Assert.Equal("10:30", sheet.Cell(2, 22).GetString());

        // После закрытия заявка больше не считается открытой.
        Assert.Empty(service.ImportOpenRequests());
    }

    [Fact]
    public void CloseRequest_WithMacroConfiguredButNoMacroSupport_FallsBackToBuiltInLogic()
    {
        // В конфиге задан макрос закрытия, но тестовая книга (ClosedXML) не умеет
        // запускать VBA-макросы — операция выполняется встроенной логикой записи
        // ячеек, а не завершается ошибкой.
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);
        _config.SetJournalMacros("ЗакрытьЗаявку", null, true);

        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        service.CloseRequest(request, "06.11.2025", "14:30");

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        Assert.Equal("Разрешено", sheet.Cell(2, 23).GetString());
        Assert.Equal(new DateTime(2025, 11, 6), sheet.Cell(2, 21).GetDateTime().Date);
        Assert.Equal("14:30", sheet.Cell(2, 22).GetString());
    }

    [Fact]
    public void CloseRequest_WithMacroWorkbookConfiguredButNoMacroSupport_FallsBackToBuiltInLogic()
    {
        // Книга-макрос «Импорт заявок» задана и существует, но тестовая книга
        // (ClosedXML) не умеет запускать VBA-макросы — операция выполняется
        // встроенной логикой записи ячеек.
        var macroWorkbookPath = Path.Combine(_root, "Импорт заявок.xlsm");
        using (var macroBook = new XLWorkbook())
        {
            macroBook.AddWorksheet("Панель управления");
            macroBook.SaveAs(macroWorkbookPath);
        }

        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);
        _config.SetMacroWorkbookPath(macroWorkbookPath);

        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        service.CloseRequest(request, "06.11.2025", "14:30");

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        Assert.Equal("Разрешено", sheet.Cell(2, 23).GetString());
        Assert.Equal(new DateTime(2025, 11, 6), sheet.Cell(2, 21).GetDateTime().Date);
        Assert.Equal("14:30", sheet.Cell(2, 22).GetString());
    }

    [Fact]
    public void ExtendRequest_WithMacroConfiguredButNoMacroSupport_FallsBackToBuiltInLogic()
    {
        // Как и для закрытия: макрос задан, но книга не умеет запускать макросы —
        // продление выполняется встроенной логикой.
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);
        _config.SetJournalMacros(null, "ПродлитьЗаявку", true);

        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        var newNumber = service.ExtendRequest(request, "20.02.25");

        Assert.Equal("71", newNumber);
        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        Assert.Equal("71", sheet.Cell(3, 1).GetString());
        Assert.Equal("Заявка продлена. См. заявку №71", sheet.Cell(2, 24).GetString());
    }

    [Fact]
    public void ExtendRequest_WithMacroWorkbookConfiguredButNoMacroSupport_FallsBackToBuiltInLogic()
    {
        // Книга-макрос «Импорт заявок» задана и существует, но тестовая книга
        // (ClosedXML) не умеет запускать VBA-макросы — продление выполняется
        // встроенной логикой записи ячеек.
        var macroWorkbookPath = Path.Combine(_root, "Импорт заявок.xlsm");
        using (var macroBook = new XLWorkbook())
        {
            macroBook.AddWorksheet("Панель управления");
            macroBook.SaveAs(macroWorkbookPath);
        }

        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);
        _config.SetMacroWorkbookPath(macroWorkbookPath);

        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        var newNumber = service.ExtendRequest(request, "20.02.25");

        Assert.Equal("71", newNumber);
        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        Assert.Equal("71", sheet.Cell(3, 1).GetString());
        Assert.Equal("Заявка продлена. См. заявку №71", sheet.Cell(2, 24).GetString());
    }

    [Fact]
    public void CloseRequest_UsesReserveDatesOverUserValues()
    {
        // В журнале заполнена дата/время ввода в резерв (Y/Z). Как в VBA-макросе,
        // они имеют приоритет над значениями, указанными пользователем.
        var path = CreateJournalWithReserve(
            (70, "КТЦ", "ТО насоса", "", "", "05.11.25", "13:45"));
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        service.CloseRequest(request, "06.11.2025", "14:30");

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        Assert.Equal("Разрешено", sheet.Cell(2, 23).GetString());
        var reserveDateCell = sheet.Cell(2, 21);
        Assert.Equal(new DateTime(2025, 11, 5), reserveDateCell.GetDateTime().Date);
        Assert.Contains("dd.MM.yyyy", reserveDateCell.Style.NumberFormat.Format);
        Assert.Equal("13:45", sheet.Cell(2, 22).GetString());
    }

    [Fact]
    public void CloseRequest_WithUserDateAndTime_WritesUserValues()
    {
        // Резерва нет — используются дата/время, указанные пользователем
        // (в макросе — колонки K/L рабочего листа). Дата приводится к виду dd.MM.yy.
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        service.CloseRequest(request, "06.11.2025", "14:30");

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        Assert.Equal("Разрешено", sheet.Cell(2, 23).GetString());
        Assert.Equal(new DateTime(2025, 11, 6), sheet.Cell(2, 21).GetDateTime().Date);
        Assert.Equal("14:30", sheet.Cell(2, 22).GetString());
    }

    [Fact]
    public void CloseRequest_WithUserDateOnly_TimeFallsBackToNow()
    {
        // Указана только дата — время берётся текущее (как в макросе).
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        service.CloseRequest(request, actualDate: "06.11.2025");

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        Assert.Equal(new DateTime(2025, 11, 6), sheet.Cell(2, 21).GetDateTime().Date);
        Assert.Equal("10:30", sheet.Cell(2, 22).GetString());
    }

    [Fact]
    public void ExtendRequest_AddsNewRowWithNextNumber()
    {
        var path = CreateJournal(
            (70, "КТЦ", "ТО насоса", "", ""),
            (71, "ЭЦ", "ТО ЭД", "Разрешено", ""),
            (72, "ЭЦ", "Замена", "Разрешено", ""));
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        var newNumber = service.ExtendRequest(request, "20.02.25");

        Assert.Equal("73", newNumber);

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();

        // Новая строка (5) содержит продлённую заявку.
        Assert.Equal("73", sheet.Cell(5, 1).GetString());
        Assert.Equal(new DateTime(2025, 2, 20), sheet.Cell(5, 14).GetDateTime().Date);
        Assert.Equal("ТО насоса (Продление заявки №70)", sheet.Cell(5, 11).GetString());

        // В исходной заявке появился комментарий-ссылка.
        Assert.Equal("Заявка продлена. См. заявку №73", sheet.Cell(2, 24).GetString());
    }

    [Fact]
    public void ExtendRequest_KeepsPreviousRow_AndUsesNewSignature()
    {
        // Заявка №70 уже продлена (в журнале строка 3 — продление №73 со старой
        // пометкой). Повторное продление НЕ удаляет строку 3, а добавляет новую
        // строку: старую подпись убирает и вставляет подпись нового продления.
        var path = CreateJournal(
            (70, "КТЦ", "ТО насоса", "", ""),
            (73, "КТЦ", "ТО насоса (Продление заявки №70)", "Разрешено", ""));
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        var newNumber = service.ExtendRequest(request, "20.02.25");

        Assert.Equal("74", newNumber);

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();

        // Предыдущее продление (строка 3) остаётся на месте, новая заявка (4)
        // не копирует старую подпись, а содержит только подпись нового продления.
        Assert.Equal(4, sheet.LastRowUsed()!.RowNumber());
        Assert.Equal("73", sheet.Cell(3, 1).GetString());
        Assert.Equal("ТО насоса (Продление заявки №70)", sheet.Cell(3, 11).GetString());

        Assert.Equal("74", sheet.Cell(4, 1).GetString());
        Assert.Equal(new DateTime(2025, 2, 20), sheet.Cell(4, 14).GetDateTime().Date);
        Assert.Equal("ТО насоса (Продление заявки №70)", sheet.Cell(4, 11).GetString());
        Assert.Equal("Заявка продлена. См. заявку №74", sheet.Cell(2, 24).GetString());
    }

    [Fact]
    public void CloseRequest_WritesActualDateAsRealDateCell()
    {
        // Дата закрытия пишется настоящей датой (не текстом) с форматом dd.MM.yyyy.
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        service.CloseRequest(request);

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        var cell = sheet.Cell(2, 21);
        Assert.Equal(XLDataType.DateTime, cell.DataType);
        Assert.Equal(new DateTime(2025, 11, 3), cell.GetDateTime().Date);
        Assert.Contains("dd.MM.yyyy", cell.Style.NumberFormat.Format);
    }

    [Fact]
    public void ExtendRequest_WritesDatesAsRealDateCells()
    {
        // Дата подачи, дата начала и дата окончания продления — настоящие даты.
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        service.ExtendRequest(request, "20.02.2025");

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        Assert.Equal(XLDataType.DateTime, sheet.Cell(3, 2).DataType);   // дата подачи
        Assert.Equal(XLDataType.DateTime, sheet.Cell(3, 12).DataType);  // дата начала
        Assert.Equal(XLDataType.DateTime, sheet.Cell(3, 14).DataType);  // дата окончания
        Assert.Equal(new DateTime(2025, 2, 20), sheet.Cell(3, 14).GetDateTime().Date);
        Assert.Contains("dd.MM.yyyy", sheet.Cell(3, 2).Style.NumberFormat.Format);
        Assert.Contains("dd.MM.yyyy", sheet.Cell(3, 12).Style.NumberFormat.Format);
        Assert.Contains("dd.MM.yyyy", sheet.Cell(3, 14).Style.NumberFormat.Format);
    }

    [Fact]
    public void CloseRequest_ConvertsNumericReserveSerialToRealDate()
    {
        // Дата ввода в резерв сохранена в журнале «голым» числом — серийным номером
        // OADate без формата даты (как делали старые/ошибочные версии). При закрытии
        // в колонку фактического окончания должна попасть настоящая дата с форматом,
        // а не «непонятные цифры».
        var reserveSerial = new DateTime(2025, 11, 5).ToOADate();
        var path = CreateJournalWithNumericReserve(reserveSerial, "13:45");
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        service.CloseRequest(request, "06.11.2025", "14:30");

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        var actualDateCell = sheet.Cell(2, 21); // U — дата фактического окончания
        Assert.Equal(XLDataType.DateTime, actualDateCell.DataType);
        Assert.Equal(new DateTime(2025, 11, 5), actualDateCell.GetDateTime().Date);
        Assert.Contains("dd.MM.yyyy", actualDateCell.Style.NumberFormat.Format);
    }

    [Fact]
    public void ExtendRequest_CopiesNumericEndSerialAsRealStartDate()
    {
        // Дата окончания исходной заявки — «голое» число (серийный OADate). При
        // продлении она переносится в «Дату начала» новой заявки настоящей датой.
        var endSerial = new DateTime(2025, 11, 5).ToOADate();
        var path = CreateJournalWithNumericEndDate(endSerial);
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        service.ExtendRequest(request, "20.02.2025");

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        var startDateCell = sheet.Cell(3, 12); // L — дата начала продления
        Assert.Equal(XLDataType.DateTime, startDateCell.DataType);
        Assert.Equal(new DateTime(2025, 11, 5), startDateCell.GetDateTime().Date);
        Assert.Contains("dd.MM.yyyy", startDateCell.Style.NumberFormat.Format);
    }

    [Fact]
    public void ImportAllRequests_PresentsNumericDateSerialsAsDates()
    {
        // «Голое» число-дата в колонке даты отображается как настоящая дата,
        // а не как серийный номер.
        var endSerial = new DateTime(2025, 11, 5).ToOADate();
        var path = CreateJournalWithNumericEndDate(endSerial);
        _config.SetJournalPath(path);
        var service = CreateService();

        var request = Assert.Single(service.ImportAllRequests());
        Assert.Equal("05.11.2025", request.EndDate);
    }

    [Fact]
    public void WriteDate_ReplacesLegacyTextSerialWithRealDateCell()
    {
        // Старые версии оставляли в ячейках «непонятные цифры» — ТЕКСТ, например
        // «45992», с форматом «@»/«Общий». При записи даты программа должна заменить
        // такой текст НАСТОЯЩЕЙ датой (тип DateTime) с форматом «Дата» (dd.MM.yyyy),
        // а не сохранить «Числовой/Общий» формат.
        var path = Path.Combine(_root, "DateOverwrite.xlsx");
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Заявки");
            sheet.Cell(1, 1).Value = "45992";
            sheet.Cell(1, 1).Style.NumberFormat.Format = "@";
            workbook.SaveAs(path);
        }

        using (var wb = new ClosedXmlWorkbook(new XLWorkbook(path), path))
        {
            wb.WriteDate(1, 1, 1, new DateTime(2025, 11, 5));
            wb.Save();
        }

        using var check = new XLWorkbook(path);
        var cell = check.Worksheet(1).Cell(1, 1);
        Assert.Equal(XLDataType.DateTime, cell.DataType);
        Assert.Equal(new DateTime(2025, 11, 5), cell.GetDateTime().Date);
        Assert.Contains("dd.MM.yyyy", cell.Style.NumberFormat.Format);
    }

    [Fact]
    public void ExtendRequest_ClearsAllPreviousExtensionMarkersFromVolume()
    {
        // В объёме работ старой заявки несколько пометок продлений (в т.ч. без «№»,
        // с лишними пробелами) — после продления в новой заявке остаётся только одна.
        var path = CreateJournal(
            (70, "КТЦ", "ТО насоса (Продление заявки 1) и ( Продление заявки № 2 )", "", ""),
            (71, "ЭЦ", "ТО ЭД", "Разрешено", ""));
        _config.SetJournalPath(path);
        var service = CreateService();
        var request = service.ImportOpenRequests().Single();

        var newNumber = service.ExtendRequest(request, "20.02.2025");

        Assert.Equal("72", newNumber);

        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheets.First();
        Assert.Equal("ТО насоса и (Продление заявки №70)", sheet.Cell(4, 11).GetString());
    }

    [Fact]
    public void ImportOpenRequests_LargeJournal_ImportsAllRows()
    {
        // Большой журнал (1500 заявок): импорт читается за один проход (ClosedXML)
        // и возвращает все открытые заявки без потерь.
        var rows = new List<(int Number, string Workshop, string Volume, string Permission, string Comment)>();
        for (var i = 1; i <= 1500; i++)
        {
            rows.Add((i, "КТЦ", "ТО", "", ""));
        }

        var path = CreateJournal(rows.ToArray());
        _config.SetJournalPath(path);
        var service = CreateService();

        var requests = service.ImportOpenRequests();

        Assert.Equal(1500, requests.Count);
        Assert.Equal("1", requests[0].Number);
        Assert.Equal("1500", requests[^1].Number);
        Assert.All(requests, r => Assert.Equal("КТЦ", r.Workshop));
    }

    [Fact]
    public void ImportOpenRequests_FallsBackToLiveWorkbook_WhenFileLockedByExcel()
    {
        // Журнал открыт в Excel (файл занят): чтение ClosedXML даёт сбой и импорт
        // переключается на «живую» открытую книгу Excel (в тесте — замок + копия).
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);

        // «Живой Excel»: книга уже загружена в Excel (до блокировки файла)
        // и читается в обход блокировки.
        var liveCopy = new XLWorkbook(path);

        // Занятый файл: запрещаем общий доступ — как если бы файл держал Excel.
        using var exclusive = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);

        var factory = new FakeLiveWorkbookFactory(liveCopy);
        var service = new ExcelJournalService(
            _config, factory, () => new DateTime(2025, 11, 3, 10, 30, 0));

        var requests = service.ImportOpenRequests();

        var request = Assert.Single(requests);
        Assert.Equal("70", request.Number);
        Assert.Equal("ТО насоса", request.Volume);
        Assert.Equal(2, request.SourceRow);
    }

    [Fact]
    public void ImportAllRequests_ReadsOpenJournal_EvenWhenWritableCopyUnavailable()
    {
        // Журнал открыт в Excel (файл занят), а записываемую копию получить нельзя
        // (Open → ошибка). Раньше импорт падал «Не удалось открыть для записи»;
        // теперь чтение идёт через OpenReadOnly — открытую/read-only книгу, поэтому
        // импорт работает с открытым журналом, как в VBA-макросе.
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);

        var liveCopy = new XLWorkbook(path);
        using var exclusive = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);

        var factory = new WriteUnavailableFactory(liveCopy);
        var service = new ExcelJournalService(
            _config, factory, () => new DateTime(2025, 11, 3, 10, 30, 0));

        var requests = service.ImportAllRequests();

        var request = Assert.Single(requests);
        Assert.Equal("70", request.Number);
        Assert.Equal("ОТКРЫТА", request.Status);
    }

    [Fact]
    public void ClosedXmlWorkbook_ReadRangeValues_ReturnsRawCellValues()
    {
        var path = Path.Combine(_root, "Range.xlsx");
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Лист1");
            sheet.Cell(1, 1).Value = "текст";
            sheet.Cell(2, 1).Value = 42;
            sheet.Cell(3, 1).Value = new DateTime(2025, 11, 3, 10, 30, 0);
            workbook.SaveAs(path);
        }

        using var wb = new ClosedXmlWorkbook(new XLWorkbook(path), path);
        var grid = wb.ReadRangeValues(1, 2, 1, 3, 1);

        Assert.NotNull(grid);
        Assert.Equal(42.0, Assert.IsType<double>(grid![0, 0]));
        Assert.Equal(new DateTime(2025, 11, 3), Assert.IsType<DateTime>(grid[1, 0]).Date);
        Assert.Null(wb.ReadRangeValues(1, 5, 1, 4, 1)); // некорректный диапазон
    }

    [Fact]
    public void CloseRequest_ThrowsWhenJournalOpenReadOnly()
    {
        // Журнал открыт только для чтения (файл занят другим пользователем):
        // раньше программа «отчитывалась об успехе», но Excel молча не сохранял
        // файл. Теперь операция завершается явной ошибкой.
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);

        var service = new ExcelJournalService(_config, new ReadOnlyWorkbookFactory(),
            () => new DateTime(2025, 11, 3, 10, 30, 0));
        var request = service.ImportOpenRequests().Single();

        var ex = Assert.Throws<JournalBusyException>(() => service.CloseRequest(request));
        Assert.Contains("только для чтения", ex.Message);
    }

    /// <summary>«Живой Excel»: книга уже открыта в Excel (загружена в память).</summary>
    private sealed class FakeLiveWorkbookFactory : IExcelWorkbookFactory
    {
        private readonly XLWorkbook _workbook;

        public FakeLiveWorkbookFactory(XLWorkbook workbook) => _workbook = workbook;

        public IExcelWorkbook Open(string filePath) =>
            new ClosedXmlWorkbook(_workbook, filePath);

        public IExcelWorkbook OpenReadOnly(string filePath) =>
            new ClosedXmlWorkbook(_workbook, filePath);

        public IExcelWorkbook Create() => new ClosedXmlWorkbook(new XLWorkbook());
    }

    /// <summary>Фабрика книги, открытой в Excel «только для чтения».</summary>
    private sealed class ReadOnlyWorkbookFactory : IExcelWorkbookFactory
    {
        public IExcelWorkbook Open(string filePath) => new ReadOnlyWorkbook();

        public IExcelWorkbook OpenReadOnly(string filePath) => new ReadOnlyWorkbook();

        public IExcelWorkbook Create() => new ReadOnlyWorkbook();
    }

    /// <summary>
    /// Фабрика, у которой записываемая копия недоступна (журнал открыт в Excel
    /// и не даёт открыть файл на запись), но чтение работает через
    /// <c>OpenReadOnly</c> — «живую» открытую книгу.
    /// </summary>
    private sealed class WriteUnavailableFactory : IExcelWorkbookFactory
    {
        private readonly XLWorkbook _liveCopy;

        public WriteUnavailableFactory(XLWorkbook liveCopy) => _liveCopy = liveCopy;

        public IExcelWorkbook Open(string filePath) =>
            throw new InvalidOperationException("Записываемая копия недоступна — журнал открыт в Excel.");

        public IExcelWorkbook OpenReadOnly(string filePath) =>
            new ClosedXmlWorkbook(_liveCopy, filePath);

        public IExcelWorkbook Create() => new ClosedXmlWorkbook(new XLWorkbook());
    }

    private sealed class ReadOnlyWorkbook : IExcelWorkbook
    {
        public bool IsOpen => true;
        public bool IsReadOnly => true;
        public int SheetCount => 1;
        public string? SheetName(int sheetIndex) => sheetIndex == 1 ? "Журнал" : null;
        public int FindSheetIndex(string name) => 1;
        public int AddSheet(string name) => 1;
        public void RenameSheet(int sheetIndex, string name) { }
        public void DeleteSheet(int sheetIndex) { }
        public int LastRowUsed(int sheetIndex) => 2;
        public string ReadText(int sheetIndex, int row, int column) => string.Empty;
        public string ReadTime(int sheetIndex, int row, int column) => string.Empty;
        public object? ReadRawValue(int sheetIndex, int row, int column) => null;
        public object?[,]? ReadRangeValues(int sheetIndex, int firstRow, int firstColumn, int lastRow, int lastColumn) =>
            new object?[lastRow - firstRow + 1, lastColumn - firstColumn + 1];
        public void WriteValue(int sheetIndex, int row, int column, string value) { }
        public void WriteText(int sheetIndex, int row, int column, string value) { }
        public void WriteDate(int sheetIndex, int row, int column, DateTime value) { }
        public void SetBold(int sheetIndex, int row, int column, bool bold) { }
        public void InsertRowsAbove(int sheetIndex, int row, int count) { }
        public void Save() => throw new InvalidOperationException("Сохранять read-only книгу нельзя");
        public void SaveAs(string filePath) { }
        public void Close() { }
        public void Dispose() { }
    }

    [Fact]
    public void CloseRequest_DoesNotCreateBackupFile()
    {
        var path = CreateJournal((70, "КТЦ", "ТО насоса", "", ""));
        _config.SetJournalPath(path);
        var service = CreateService();

        service.CloseRequest(service.ImportOpenRequests().Single());

        // Резервные копии не создаются — файл перезаписывается «точечно» через Excel.
        var backups = Directory.GetFiles(_root, "*_backup_*");
        Assert.Empty(backups);
    }
}
