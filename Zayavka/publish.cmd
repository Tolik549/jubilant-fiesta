@echo off
rem Сборка self-contained exe (один файл, .NET на ПК не требуется).
rem Здесь собираются ОБА раздаточных exe:
rem   Zayavka.WinForms.exe          — основная программа «Импорт заявок»
rem   Zayavka.PassportFiller.exe    — утилита автозаполнения паспортов
rem                                   (кладётся в папку с паспортами; ежедневное
rem                                   задание 00:00 — по команде --install)
cd /d "%~dp0"
dotnet publish src\Zayavka.WinForms -c Release -r win-x64 ^
  --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true ^
  -o publish\win-x64-selfcontained
dotnet publish src\Zayavka.PassportFiller -c Release -r win-x64 ^
  --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true ^
  -o publish\win-x64-selfcontained
echo.
echo Готово:
echo   publish\win-x64-selfcontained\Zayavka.WinForms.exe
echo   publish\win-x64-selfcontained\Zayavka.PassportFiller.exe
pause
