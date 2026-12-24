#!/usr/bin/env bash
# Сборка готовых exe строго в publish/win-x64-selfcontained
# (единственный «раздаточный» путь — см. ../.clinerules и AGENTS.md).
# Здесь собираются ОБА раздаточных exe:
#   Zayavka.WinForms.exe          — основная программа «Импорт заявок»
#   Zayavka.PassportFiller.exe    — утилита автозаполнения паспортов
#                                   (кладётся в папку с паспортами; ежедневное
#                                   задание 00:00 — по команде --install)
set -euo pipefail

cd "$(dirname "$0")"

dotnet publish src/Zayavka.WinForms -c Release -r win-x64 \
  --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true \
  -o publish/win-x64-selfcontained

dotnet publish src/Zayavka.PassportFiller -c Release -r win-x64 \
  --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true \
  -o publish/win-x64-selfcontained

# Убираем промежуточные сборки, чтобы не путать с готовым exe.
rm -rf src/*/bin/Release

echo
echo "Готово:"
echo "  $(pwd)/publish/win-x64-selfcontained/Zayavka.WinForms.exe"
echo "  $(pwd)/publish/win-x64-selfcontained/Zayavka.PassportFiller.exe"
