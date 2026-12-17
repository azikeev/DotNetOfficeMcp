# Сборка и проверка OfficeDotNetMCP

[К подключению сервера](README.md#подключение) · [Справочник инструментов](TOOLS.md)

## Требования

- Windows и .NET 10 SDK. Проверить установленные версии SDK можно командой `dotnet --list-sdks`.
- При первом запуске сборки нужен доступ к источнику пакетов NuGet, если зависимостей ещё нет в локальном кеше.
- Для сборки и файловых тестов Microsoft Office не нужен. Для полного прогона Live установите настольные Excel и Word.

Все команды выполняются в PowerShell из каталога, где лежат `OfficeDotNetMCP.csproj` и `OfficeDotNetMCP.slnx`.

## Собрать сервер

```powershell
dotnet build .\OfficeDotNetMCP.csproj -c Release
(Resolve-Path .\bin\Release\net10.0-windows\OfficeDotNetMCP.exe).Path
```

Первая команда восстанавливает зависимости и собирает сервер. После успешной сборки вторая команда выводит абсолютный путь к программе. Используйте его в поле `command` в [настройках MCP-клиента](README.md#подключение). Для локальной работы достаточно запускать программу из этой папки.

### Перенос в другую папку

Чтобы получить отдельный каталог для установки, выполните публикацию.

```powershell
dotnet publish .\OfficeDotNetMCP.csproj -c Release --no-self-contained -o .\bin\publish
(Resolve-Path .\bin\publish\OfficeDotNetMCP.exe).Path
```

Скопируйте всё содержимое `bin\publish` вместе с библиотеками и файлами конфигурации, например в `C:\Apps\OfficeDotNetMCP`. Для этого варианта на целевом компьютере нужна среда выполнения .NET 10. Команда `dotnet --list-runtimes` должна показать `Microsoft.NETCore.App 10.0.x`.

## Проверить запуск

Для ручной проверки выполните команду ниже. При обычной работе программу запускает MCP-клиент.

```powershell
dotnet run --project .\OfficeDotNetMCP.csproj -c Release --no-build -- --apps excel,word
```

При запуске сервер пишет в `stderr` выбранные приложения и число зарегистрированных инструментов. Затем он ждёт сообщения JSON-RPC в стандартном вводе. Для остановки нажмите Ctrl+C. Проверить обмен сообщениями можно через [вызов ping в клиенте](README.md#подключение).

Если сборка сообщает, что исполняемый файл или библиотека заняты, отключите соответствующий сервер в MCP-клиенте и повторите сборку.

## Настроить сервер вне клиента

Аргументы запуска описаны в [разделе о доступе](README.md#настройка-доступа). Эти же параметры можно задать в `appsettings.json` рядом с исполняемым файлом. Пример включает только файловый режим для обоих приложений.

```json
{
  "apps": "excel,word",
  "tools": "ping,excel_file_*,word_file_*"
}
```

Сервер также читает переменные окружения `DOTNET_apps`, `DOTNET_tools` и `DOTNET_exclude-tools`. При диагностике проверьте, какие аргументы передаёт клиент. Если имя приложения неизвестно или фильтры исключили все команды, сервер завершается с ошибкой. Для шаблона без совпадений сервер выводит предупреждение.

## Запустить тесты

В обычном сеансе без `OFFICEMCP_LIVE_TESTS=1` тесты Live пропускаются. Для остальных тестов выполните команду ниже.

```powershell
dotnet test .\OfficeDotNetMCP.slnx -c Release
```

Чтобы запустить и файловые тесты, и Live, выполните следующий блок. Тесты Live работают с настоящими приложениями Excel и Word. Блок восстанавливает прежнее значение переменной окружения после прогона.

```powershell
$previous = $env:OFFICEMCP_LIVE_TESTS
try {
    $env:OFFICEMCP_LIVE_TESTS = '1'
    dotnet test .\OfficeDotNetMCP.slnx -c Release --blame-hang-timeout 120s
} finally {
    $env:OFFICEMCP_LIVE_TESTS = $previous
}
```

Для отдельного прогона Live добавьте к команде `dotnet test` параметр `--filter "FullyQualifiedName~Live"`.
