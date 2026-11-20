# Zayavka — правила проекта

Полные правила также в `.clinerules` в корне рабочей области.

## Сборка exe — единственный вариант

Компилировать ТОЛЬКО вариант «exe для Windows» — единый self-contained файл:

    /workspaces/jubilant-fiesta/Zayavka/publish/win-x64-selfcontained/Zayavka.WinForms.exe

    cd /workspaces/jubilant-fiesta/Zayavka
    dotnet publish src/Zayavka.WinForms -c Release -r win-x64 \
      --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true \
      -o publish/win-x64-selfcontained

Другие варианты сборки (framework-dependent, архив исходников, сборки в `bin/...`)
по умолчанию НЕ создавать — только если пользователь явно попросит. Другие пути
для выдачи exe не использовать. После публикации удалять промежуточные
`src/*/bin/Release`. Перед публикацией: `dotnet build` + `dotnet test`.

Скрипты: `publish.sh` (Linux/Codespace), `publish.cmd` (Windows).
