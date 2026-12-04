# AGENTS.md — Ведомости САСК

## Суть проекта

**Ведомости САСК** — локальное настольное приложение для Windows (WPF) для Саратовского архитектурно-строительного колледжа (ГАПОУ СО «САСК»). Оно читает учебные планы Excel, импортирует и хранит списки учебных групп, а затем генерирует готовые к печати документы Word (`.docx`) двух видов: **«Экзаменационная ведомость»** и **«Итог текущего контроля»** (ИТК). Поля даты, отметок, номеров билетов и подписей преподавателя остаются пустыми для последующего заполнения.

## Стек технологий

- **Язык и рантайм:** C#, .NET 10 (`net10.0` для `Core` и `Tests`, `net10.0-windows` для `App`), включены `Nullable` и `ImplicitUsings`.
- **UI:** WPF (`<UseWPF>true</UseWPF>`, имя сборки `CollegeStatements`).
- **Ключевые зависимости (`CollegeStatements.Core.csproj`):**
  - `DocumentFormat.OpenXml` `3.5.1` — чтение Word-списков групп (`.docx`), генерация ведомостей (`.docx`), валидация OpenXML и генерация фикстуры `.xlsx` в тестах.
  - `ExcelDataReader` `3.9.0` — чтение учебных планов `.xls` и `.xlsx`.
  - `Microsoft.Data.Sqlite` `10.0.15` — локальная БД SQLite для хранения групп и студентов.
- **Тесты:** консольный проект `CollegeStatements.Tests` (самописный раннер в `Program.cs`, без xUnit/NUnit/MSTest).
- **CI и линтеры:** в репозитории не настроены (нет `.github`, `.editorconfig` и конфигов линтеров).

## Команды

Команды рассчитаны на Windows PowerShell (WPF-приложение собирается и запускается только на Windows; `Core` и `Tests` нацелены на `net10.0`):

```powershell
# Сборка всего решения (проверено локально с --no-restore --disable-build-servers -m:1: PASS)
dotnet build .\CollegeStatements.sln

# Релизная сборка WPF-приложения (проверено локально с --no-restore --disable-build-servers -m:1: PASS)
dotnet build .\CollegeStatements.App -c Release

# Запуск WPF-приложения (не проверено — GUI)
dotnet run --project .\CollegeStatements.App

# Публикация автономной сборки win-x64 (не проверено — требует сетевого restore runtime-пакетов)
dotnet publish .\CollegeStatements.App -c Release -r win-x64 --self-contained true

# Автоматические проверки (не проверено — требует внешний каталог с учебными планами и Word-списком)
dotnet run --project .\CollegeStatements.Tests -- 'C:\папка-с-исходными-файлами'
```

- Второй необязательный аргумент `CollegeStatements.Tests` — каталог, куда при успешном прогоне сохраняются примеры `Exam.docx` и `CurrentControl.docx`.
- `dotnet test` не применяется: `CollegeStatements.Tests` — обычный `Exe`-проект.

## Структура каталогов

```text
college-statements/
├── CollegeStatements.sln              # Решение Visual Studio (3 проекта)
├── README.md                          # Инструкция пользователя и команды сборки
├── .gitignore                         # Исключения (bin/obj/.vs/*.sqlite*/release/samples)
├── CollegeStatements.Core/            # Библиотека бизнес-логики (net10.0)
│   ├── CollegeStatements.Core.csproj  # Зависимости OpenXml, ExcelDataReader, Sqlite
│   ├── Models.cs                      # Enum-ы и record-модели предметной области
│   ├── PlanReader.cs                  # Парсинг учебных планов Excel (Титул, План, Комплексные)
│   ├── RosterReader.cs                # Импорт группы и ФИО из Word (.docx)
│   ├── GroupStore.cs                  # Хранилище групп и студентов в SQLite
│   ├── StatementWriter.cs             # Генерация DOCX-ведомостей (A4, Times New Roman)
│   └── StudentNames.cs                # Сортировка ФИО по русскому алфавиту (ru-RU)
├── CollegeStatements.App/             # WPF-приложение (net10.0-windows)
│   ├── CollegeStatements.App.csproj   # Конфигурация WinExe/WPF (AssemblyName: CollegeStatements)
│   ├── App.xaml / App.xaml.cs         # Точка входа и базовые стили контролов
│   ├── MainWindow.xaml / .xaml.cs     # Главное окно: план, группа, таблица предметов, экспорт
│   ├── GroupEditorWindow.xaml / .cs   # Модальный редактор групп и состава студентов
│   └── SubjectRow.cs                  # Модель строки таблицы (INotifyPropertyChanged)
└── CollegeStatements.Tests/           # Консольный раннер проверок (net10.0)
    ├── CollegeStatements.Tests.csproj # Ссылка на Core, OutputType=Exe
    └── Program.cs                     # 14 проверок парсеров, SQLite-хранилища и OpenXML
```

## Архитектура / как работает

1. **Чтение учебного плана (`PlanReader`):** при выборе `.xls`/`.xlsx` в `MainWindow` из имени файла автоматически подставляются учебный год и курс (если распознаны). `PlanReader.Read(path, course, semester)` вычисляет сквозной номер семестра `(course - 1) * 2 + semester`, читает специальность с листа `Титул`, предметы и формы аттестации с листа `План` и переопределения с опционального листа `Комплексные`. Для каждого предмета вычисляются рекомендуемый вид ведомости (`Suggested`) и допустимость ручного выбора ИТК (`AllowsCurrentControl`).
2. **Хранение групп (`GroupStore` + `RosterReader`):** группы импортируются из `.docx` (шапка с номером группы + таблица с колонкой `ФИО студента` / `ФИО обучающегося`, строки `Итого`/`Всего` отфильтровываются) либо создаются и редактируются в `GroupEditorWindow`. Данные хранятся в SQLite с `ForeignKeys = true` в таблицах `student_groups(group_key, name)` и `students(group_key, list_position, full_name)`. Ключ `group_key` нормализуется через `PlanReader.Clean` и `ToUpperInvariant`.
3. **Генерация ведомостей (`StatementWriter`):** для отмеченных строк (`SubjectRow`) документы собираются в памяти в формате OpenXML (A4, `Times New Roman`, фиксированная таблица, ФИО всегда отсортированы через `StudentNames.Sort`), затем сохраняются в новую подпапку `Ведомости <группа> <дата-время> <6-hex>` атомарно через `.tmp` и `File.Move`.
4. **Внешние API:** отсутствуют, приложение работает полностью автономно.

## Конфигурация

- Файлов `.env` / `.env.example` и пользовательских переменных окружения нет.
- Путь к базе данных задан в `MainWindow.xaml.cs`: `%LOCALAPPDATA%\CollegeStatements\groups.sqlite`.

## Соглашения и правила для агентов

- **Стиль кода:** file-scoped namespaces, `Nullable` и `ImplicitUsings` включены, неизменяемые `sealed record` для моделей, `[GeneratedRegex]` в `partial`-классах (`PlanReader`, `RosterReader`). Весь UI, сообщения об ошибках и тексты проверок — на русском языке.
- **Проверка изменений:** после правок собирайте решение `dotnet build .\CollegeStatements.sln` (ожидается 0 предупреждений и 0 ошибок). При наличии каталога с исходными планами (`*26-27*.osf.xls`) и Word-списком (`41*СВЕДЕНИЯ К СОЦ ПАСПОРТУ*.docx`) запускайте `CollegeStatements.Tests`.
- **Что не трогать и не коммитить:** каталоги `bin/`, `obj/`, `.vs/`, `/release/`, `/samples/`, файлы баз `*.sqlite*`, а также реальные списки студентов (персональные данные).
- **Особенности и подводные камни (gotchas):**
  - `PlanReader.Clean` (`internal static`) переиспользуется в `GroupStore` и `RosterReader` для нормализации пробелов — сохраняйте её поведение.
  - `PlanReader.Read` регистрирует `CodePagesEncodingProvider.Instance` — это необходимо для чтения бинарных `.xls` в `ExcelDataReader`.
  - `GroupStore.Save` и `TryDelete` выполняют проверку снимка (`Matches`) для защиты от перезаписи устаревшими данными (`GroupSaveResult.Stale`), а переименование и перезапись студентов идут в одной транзакции.
  - Реквизиты колледжа и размеры колонок/полей в `StatementWriter` заданы жёстко в dxa под печатный бланк — не меняйте их без явного требования.
  - В изолированных средах без доступа к реестру/серверам MSBuild для `dotnet build` может потребоваться `$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'` и флаги `--disable-build-servers -m:1`.
