# Сборка и проверка OfficeDotNetMCP

[К подключению сервера](README.md#подключение) · [Справочник инструментов](TOOLS.md)

## Требования

- Windows и .NET 10 SDK. Проверить установленные версии SDK можно командой `dotnet --list-sdks`.
- При первом запуске сборки нужен доступ к источнику пакетов NuGet, если зависимостей ещё нет в локальном кеше.
- Для сборки и обычных тестов Microsoft Office не нужен. Для работы с книгами и тестов Excel Live нужен настольный Excel. Для документов и тестов Word Live нужен настольный Word.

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

Публикация собирает сервер в один файл: все зависимые библиотеки вшиты в `OfficeDotNetMCP.exe`. Скопируйте этот файл (плюс `appsettings.json`, если используете его рядом с сервером) в целевой каталог, например в `C:\Apps\OfficeDotNetMCP`. Для этого варианта на целевом компьютере нужна среда выполнения .NET 10. Команда `dotnet --list-runtimes` должна показать `Microsoft.NETCore.App 10.0.x`.

## Проверить запуск

Для ручной проверки выполните команду ниже. При обычной работе программу запускает MCP-клиент.

```powershell
dotnet run --project .\OfficeDotNetMCP.csproj -c Release --no-build -- --apps excel,word
```

При запуске сервер пишет в `stderr` выбранные приложения и число зарегистрированных инструментов. Без фильтров для двух приложений их 82, для одного Excel — 59, для одного Word — 24. Затем он ждёт сообщения JSON-RPC в стандартном вводе. Для остановки нажмите Ctrl+C. Проверить обмен сообщениями можно через [вызов ping в клиенте](README.md#подключение).

Если сборка сообщает, что исполняемый файл или библиотека заняты, отключите соответствующий сервер в MCP-клиенте и повторите сборку.

## Настроить сервер вне клиента

Аргументы запуска описаны в [разделе о доступе](README.md#настройка-доступа). Эти же параметры можно задать в `appsettings.json` рядом с исполняемым файлом. В этом примере клиент может проверить связь и получить списки открытых книг и документов.

```json
{
  "apps": "excel,word",
  "tools": "ping,excel_live_list_workbooks,word_live_list_documents"
}
```

Сервер также читает переменные окружения `DOTNET_apps`, `DOTNET_tools` и `DOTNET_exclude-tools`. При диагностике проверьте, какие аргументы передаёт клиент. Если имя приложения неизвестно или фильтры исключили все команды, сервер завершается с ошибкой. Для шаблона без совпадений сервер выводит предупреждение.

## Запустить тесты

*(Опубликованный репозиторий не включает проект `tests/` — раздел для локальной разработки. В чистой копии собирайте сервер из `OfficeDotNetMCP.csproj`, команды `.slnx` требуют тестовый проект.)*

Обычный прогон охватывает всё решение. При отключённой переменной `OFFICEMCP_LIVE_TESTS` тесты Live отображаются как пропущенные.

```powershell
$previous = $env:OFFICEMCP_LIVE_TESTS
try {
    $env:OFFICEMCP_LIVE_TESTS = $null
    dotnet build .\OfficeDotNetMCP.slnx -c Release
    if ($LASTEXITCODE) { throw 'Ошибка сборки' }
    dotnet test .\OfficeDotNetMCP.slnx -c Release --no-build --logger 'trx;LogFileName=ordinary.trx'
    if ($LASTEXITCODE) { throw 'Ошибка обычного прогона' }
} finally {
    $env:OFFICEMCP_LIVE_TESTS = $previous
}
```

После успешного обычного прогона сохраните свою работу и закройте Excel и Word. Запускайте тесты Live последовательно на той же сборке в интерактивном сеансе Windows. Во время проверки не открывайте приложения Office и не запускайте параллельно сборку или другие тесты.

```powershell
$previous = $env:OFFICEMCP_LIVE_TESTS
try {
    $env:OFFICEMCP_LIVE_TESTS = '1'
    foreach ($app in 'Excel', 'Word') {
        if (Get-Process EXCEL,WINWORD -ErrorAction SilentlyContinue) {
            throw 'Обнаружен открытый Excel или Word'
        }
        dotnet test .\OfficeDotNetMCP.slnx -c Release --no-build `
            --filter "OfficeLive=$app" --blame-hang-timeout 240s `
            --logger "trx;LogFileName=$app.trx"
        if ($LASTEXITCODE) { throw "Ошибка прогона $app Live" }
    }
} finally {
    $env:OFFICEMCP_LIVE_TESTS = $previous
}
```

В каталоге `TestResults` тестового проекта проверьте свежие отчёты TRX. Обе выборки Live должны содержать тесты и завершиться без пропусков, ошибок и прерываний. Проверьте, что при запуске каждой выборки работало только нужное приложение, после прогона не остались процессы `EXCEL`, `WINWORD` или `testhost` и не появились новые файлы `*_hangdump.dmp` или `Sequence_*.xml`.
