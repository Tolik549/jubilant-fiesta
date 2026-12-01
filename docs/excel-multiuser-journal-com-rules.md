# Правила работы с многопользовательским Excel-журналом (запись через живой Excel, COM)

> Шпаргалка для переноса в другие проекты. Выведена из опыта проекта «Импорт заявок»
> (C# / .NET / WinForms): запись в общий Excel-журнал, который пользователи держат
> открытым, из внешнего .NET-процесса — без потери данных и без «вечно зависших»
> скрытых Excel.

---

## 1. Проблема

Несколько пользователей ведут общий журнал в формате `.xlsx` (сетевой файл).
Приложение должно **читать** журнал, когда угодно, и **писать** в него (закрыть/
продлить заявку). При этом:

- пользователи часто держат журнал открытым в Excel (у себя на компьютере);
- VBA-макрос умел это делать, потому что жил **внутри** того самого Excel;
- внешняя программа не может просто открыть файл «на запись», если его держит
  другой процесс, — получит `ReadOnly=True` и тихо «потеряет» сохранение.

## 2. Ключевые знания (то, что дорого далось)

1. **GetActiveObject("Excel.Application") ненадёжен.** Excel не всегда
   регистрирует себя в ROT так, как ожидает `GetActiveObject` (зависит от способа
   запуска, прав, порядка запущенных экземпляров).
2. **Поиск по ROT через CLSID приложения `{00024500-...}` — тупик.** Excel
   регистрирует в Running Object Table **моникеры книг** (отображаемое имя —
   путь к файлу, часто вида `!C:\...\файл.xlsx`), а не моникер приложения
   с CLSID. Фильтр по CLSID не находит открытую книгу.
3. **Открытие файла во «втором» скрытом Excel — тупик.** Если файл держит
   другой процесс, второй экземпляр Excel всегда открывает его ReadOnly.
   Такой fallback лишь маскирует проблему и порождает «молчаливые» потери.
4. **Надёжный путь — «привязаться к книге», а не к приложению:**
   - **Вариант B** — `oleaut32!GetObject(path)` (это и есть VB `GetObject`):
     возвращает книгу, уже открытую в любом работающем Excel, по полному пути;
   - **Вариант A (запасной)** — перебор ROT **по моникеру книги**: сравниваем
     отображаемое имя записи с путём/именем файла (без учёта регистра,
     с отбрасыванием «!»), затем проверяем объект по свойству `Name`.
5. **Если книга открыта на другом компьютере (сетевой файл)** — из этой машины
   подключиться к ней НЕЛЬЗЯ ни по варианту B, ни по A. Правильное поведение —
   понятная ошибка «журнал занят» и автоповтор, а не попытка обойти блокировку.

## 3. Дерево решений при записи (обязательное)

```
Файл занят другим процессом?
├─ НЕТ → открыть для записи в СОБСТВЕННОМ фоновом Excel
│         (владеем: после Save → Close, Excel.Quit, освободить RCW)
└─ ДА →
   ├─ Вариант B: oleaut32!GetObject(fullPath)
   │   └─ нашлась книга И ReadOnly=false → переиспользуем открытую книгу
   │        (НЕ владеем: _ownsWorkbook=false, _ownsApplication=false —
   │         окно и Excel пользователя не трогаем)
   ├─ B не нашла →
   │   └─ Вариант A: перебор ROT по моникеру книги (полный путь/имя файла)
   │       └─ нашлась книга И ReadOnly=false → переиспользуем (как выше)
   └─ B и A не нашли →
        → НЕ открывать второй Excel!
        → throw JournalBusyException("файл занят... закройте журнал у других")
        → UI: предупреждение + автоповтор (несколько попыток с паузой)
```

Чтение — отдельно и проще: **сначала ClosedXML** (без Excel, читает даже занятый
файл), **при IOException — живой Excel в ReadOnly** (read-only копия открывается,
не мешает другим и не требует прав на запись).

## 4. Ключевые фрагменты кода (C#, .NET, Windows)

Помечаем всё `[SupportedOSPlatform("windows")]`; проект — `net*-windows`.

### 4.1 Проверка «файл свободен» (эксклюзивный доступ)

```csharp
static bool IsOpenByOtherProcess(string fullPath)
{
    try
    {
        using var fs = new FileStream(fullPath, FileMode.Open,
            FileAccess.ReadWrite, FileShare.None);
        return false;
    }
    catch (Exception) { return true; } // IOException/UnauthorizedAccess и т.п.
}
```

### 4.2 Вариант B — oleaut32!GetObject

```csharp
[DllImport("oleaut32.dll", CharSet = CharSet.Unicode)]
static extern int GetObject(
    [MarshalAs(UnmanagedType.BStr)] string strPathname,
    [MarshalAs(UnmanagedType.BStr)] string strProgId,
    out IntPtr ppObject);

static object? GetObjectByPath(string fullPath)
{
    IntPtr p;
    try
    {
        var hr = GetObject(fullPath, string.Empty, out p);
        if (hr != 0 || p == IntPtr.Zero) return null;
    }
    catch (Exception) { return null; } // не «сырое» COM-исключение наружу

    try { return Marshal.GetObjectForIUnknown(p); }
    finally { Marshal.Release(p); }
}
```

### 4.3 Вариант A — ROT по моникеру книги (остов)

```csharp
static object? FindOpenWorkbookInRot(string fullPath)
{
    string fileName = Path.GetFileName(fullPath);
    if (CreateBindCtx(0, out IBindCtx bc) != 0) return null;
    try
    {
        if (GetRunningObjectTable(0, out IRunningObjectTable rot) != 0) return null;
        try
        {
            rot.EnumRunning(out IEnumMoniker monikers);
            if (monikers == null) return null;
            var fetched = new IMoniker[1];
            var got = Marshal.AllocCoTaskMem(sizeof(int));
            try
            {
                while (monikers.Next(1, fetched, got) == 0 && Marshal.ReadInt32(got) == 1)
                {
                    var moniker = fetched[0];
                    try
                    {
                        moniker.GetDisplayName(bc, null, out string name);
                        if (string.IsNullOrEmpty(name)) continue;
                        var text = name.TrimStart('!').Trim('"');
                        if (!string.Equals(text, fullPath, StringComparison.OrdinalIgnoreCase)
                            && !string.Equals(Path.GetFileName(text), fileName,
                                StringComparison.OrdinalIgnoreCase))
                            continue; // не наш файл

                        if (rot.GetObject(moniker, out object? wbObj) != 0 || wbObj == null)
                            continue;
                        // обязательная проверка: это действительно наша книга?
                        dynamic wb = wbObj;
                        if (string.Equals((string)wb.Name, fileName,
                                StringComparison.OrdinalIgnoreCase))
                            return wbObj; // нашли — используем
                        Marshal.FinalReleaseComObject(wbObj);
                    }
                    catch (Exception) { /* COM-ошибка по одной записи — пропускаем */ }
                    finally { Marshal.ReleaseComObject(moniker); }
                }
            }
            finally { Marshal.FreeCoTaskMem(got); }
        }
        finally { Marshal.ReleaseComObject(rot); }
    }
    catch (Exception) { /* ROT недоступен */ }
    finally { Marshal.ReleaseComObject(bc); }
    return null;
}
```

Объявления: `ole32!CreateBindCtx`, `ole32!GetRunningObjectTable`,
`System.Runtime.InteropServices.ComTypes.IRunningObjectTable` / `IEnumMoniker`.

### 4.4 Переиспользование открытой книги (не закрывать чужое)

```csharp
_workbook = workbook;                 // dynamic из GetObject/ROT
_excel   = workbook.Application;      // тот самый Excel пользователя
_ownsWorkbook   = false;              // окно пользователя не закрываем
_ownsApplication = false;             // Excel пользователя не Quit'им
```

В `Close()`: если `_ownsWorkbook` → `_workbook.Close(false)`; если
`_ownsApplication` → `_excel.Quit()`. После — `Marshal.FinalReleaseComObject`
и `GC.Collect()/WaitForPendingFinalizers()`, чтобы собственный фоновый Excel
гарантированно завершился.

## 5. Подводные камни (проверено на практике)

- **Не хватайтесь за CLSID в ROT** — ищите по имени книги/пути (Вариант A).
- **`GetObject` может не сработать по форме пути** (регистр, короткие имена,
  «!»-префикс) — для этого и существует запасной Вариант A с нечётким
  сравнением. Оба пути опираются на одну и ту же ROT: если книга не в ROT
  (открыта на другом компьютере), не найдёт ни один.
- **«Второй скрытый Excel» — запрещён как fallback при занятом файле.**
  Используется только когда файл свободен (свой собственный экземпляр).
- **Тихие потери.** Excel с подавленными диалогами молча «сохраняет» в память,
  если книга ReadOnly. Всегда проверяйте `Workbook.ReadOnly` до записи и
  бросайте `JournalBusyException`.
- **Незакрытые RCW → висящие EXCEL.EXE.** Освобождайте все COM-объекты
  (workbook, application, range), особенно в исключениях (`finally`).
- **Сетевая папка**: если файл открыт другим ПК, оба варианта недоступны —
  только внятная ошибка + автоповтор.
- **Не забудьте про `IsOpenByOtherProcess` перед `Workbooks.Open`** — это
  позволяет вообще не дёргать COM, когда файл свободен (быстрее и надёжнее).

## 6. Чек-лист «запись работает»

- [ ] Файл свободен → запись через собственный фоновый Excel, после — Quit.
- [ ] Файл открыт локально в Excel → книга переиспользована (логируется
      `Переиспользование открытой книги ... в Excel пользователя`), окно/Excel
      пользователя не закрыты, изменения сохранены в тот же файл.
- [ ] Файл открыт удалённо/не найден → понятное сообщение «журнал занят»,
      автоповтор, без зависших скрытых Excel.
- [ ] `ReadOnly` проверяется до записи, нет «тихих» потерь.
- [ ] В Диспетчере задач после работы приложения нет лишних `EXCEL.EXE`.
- [ ] Сборка: `dotnet build` + `dotnet test` — зелёные; версия поднята.

## 7. Ограничения метода (честно)

- Работает только с **локально открытым** Excel (тот же компьютер/сессия).
- Зависит от того, регистрирует ли Excel книгу в ROT (обычно да).
- Только Windows (COM); на других ОС — ClosedXML-реализация (без живого Excel).

