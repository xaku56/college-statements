using CollegeStatements.Core;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Data.Sqlite;
using Xls = DocumentFormat.OpenXml.Spreadsheet;

string inputs = args.Length == 0 ? throw new ArgumentException("Укажите каталог с исходными файлами.") : args[0];
string scratch = Path.Combine(Path.GetTempPath(), "CollegeStatements-tests-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(scratch);
string planFileName = Directory.GetFiles(inputs, "09.02.07*3 курс*.osf.xls").Single();
string rosterFile = Directory.GetFiles(inputs, "41*СВЕДЕНИЯ К СОЦ ПАСПОРТУ*.docx").Single();
var students = new StudentGroup("31 ИС", ["Иванов Иван Иванович", "Петров Пётр Петрович"]);
var discipline = new Subject("ОД.01", "Русский язык", "Экзамен", StatementKind.Exam, true);

var checks = new (string Name, Action Run)[]
{
    ("Учебный план различает первый и второй семестр", () =>
    {
        var first = PlanReader.Read(planFileName, 1, 1);
        var second = PlanReader.Read(planFileName, 1, 2);
        Is(first.Specialty.StartsWith("09.02.07 ", StringComparison.Ordinal), "У специальности есть код и название.");
        Is(first.Subjects.Single(s => s.Code == "ОД.01").Suggested == StatementKind.Exam, "Русский язык — экзамен в семестре 1.");
        Is(first.Subjects.Single(s => s.Code == "ОД.04").Suggested == StatementKind.CurrentControl, "Математика без формы контроля в семестре 1 получает ИТК.");
        Is(second.Subjects.Single(s => s.Code == "ОД.04").Suggested == StatementKind.Exam, "Математика — экзамен в семестре 2.");
        var complexGraded = second.Subjects.Single(s => s.Code.Contains("ОД.02"));
        Is(complexGraded.Suggested == StatementKind.ComplexGradedCredit && !complexGraded.AllowsCurrentControl
            && complexGraded.ComponentNames is { Count: 2 }, "Комплексный дифзачёт объединяется в одну строку с двумя предметами.");
        var complexPractice = PlanReader.Read(planFileName, 2, 2).Subjects.Single(s => s.Code.Contains("УП.02.01"));
        Is(complexPractice.Suggested == StatementKind.ComplexGradedCredit
            && complexPractice.ComponentNames is { Count: 2 }
            && complexPractice.ComponentNames.Any(n => n.StartsWith("УП.02.01 "))
            && complexPractice.ComponentNames.Any(n => n.StartsWith("ПП.02.01 ")),
            "Для практик в комплексном дифзачёте сохраняются их коды.");
        var moduleExam = PlanReader.Read(planFileName, 3, 2).Subjects.Single(s => s.Code == "ПМ.07");
        Is(moduleExam.Suggested == StatementKind.ModuleExam && moduleExam.Name.Contains("Соадминистрирование"),
            "Экзамен по ПМ.07 распознаётся с полным названием модуля.");
        var graded = second.Subjects.First(s => s.Assessment == "Дифзачёт");
        Is(graded.Suggested == StatementKind.GradedCredit && !graded.AllowsCurrentControl, "Обычный дифзачёт предлагается сам и не подменяется ИТК.");
        Is(first.Subjects.All(s => s.Code is not ("ОП" or "ОД")), "Итоговые строки не попадают в список предметов.");
    }),
    ("Все пять учебных планов читаются по своим курсам", () =>
    {
        foreach (var file in Directory.GetFiles(inputs, "*26-27*.osf.xls"))
        {
            var match = System.Text.RegularExpressions.Regex.Match(Path.GetFileName(file), @"([1-4]) курс");
            int course = int.Parse(match.Groups[1].Value);
            Is(PlanReader.Read(file, course, 1).Subjects.Count > 0, "Первый семестр с предметами.");
            Is(PlanReader.Read(file, course, 2).Subjects.Count > 0, "Второй семестр с предметами.");
        }
    }),
    ("Составные номера учитывают каждый семестр", () =>
    {
        string file = Directory.GetFiles(inputs, "07.02.01*4 курс*.osf.xls").Single();
        var first = PlanReader.Read(file, 3, 1).Subjects.Single(s => s.Code == "МДК.01.03");
        var second = PlanReader.Read(file, 3, 2).Subjects.Where(s => s.Code == "МДК.01.03").ToArray();
        Is(first.Assessment.Contains("Курсовая") && first.Suggested == StatementKind.CourseProject && !first.AllowsCurrentControl, "Курсовой проект указан в семестре 5.");
        Is(second.Length == 2
            && second.Any(s => s.Suggested == StatementKind.Exam)
            && second.Any(s => s.Suggested == StatementKind.CourseProject && s.Assessment.Contains("Курсовая")),
            "Экзамен и курсовой проект в семестре 6 идут отдельными строками.");
    }),
    ("Новые виды ведомостей, практики и ИТК по умолчанию для «Форма не указана»", () =>
    {
        string file = Path.Combine(scratch, "current-control.xlsx");
        WriteControlFixture(file);
        var first = PlanReader.Read(file, 1, 1);
        var explicitItk = first.Subjects.Single(s => s.Code == "МДК.01.01");
        var unspecified = first.Subjects.Single(s => s.Code == "МДК.01.02");
        var ambiguous = first.Subjects.Single(s => s.Code == "МДК.01.03");
        var credit = first.Subjects.Single(s => s.Code == "СГ.04");
        var practice = first.Subjects.Single(s => s.Code == "УП.01.01");
        Is(explicitItk.Suggested == StatementKind.CurrentControl && explicitItk.AllowsCurrentControl, "В плане указан ИТК.");
        Is(unspecified.Suggested == StatementKind.CurrentControl && unspecified.AllowsCurrentControl, "Для «Форма не указана» по умолчанию ИТК.");
        Is(ambiguous.Suggested == StatementKind.None && ambiguous.AllowsCurrentControl, "Семестр ИТК не указан.");
        Is(credit.Suggested == StatementKind.Credit && !credit.AllowsCurrentControl, "Обычный зачёт определяется по колонке «Зачеты».");
        Is(practice.Suggested == StatementKind.GradedCredit && !practice.AllowsCurrentControl, "Учебная практика включается в список.");
        var second = PlanReader.Read(file, 1, 2).Subjects.Single(s => s.Code == "МДК.01.01");
        Is(second.Suggested == StatementKind.CurrentControl, "Во втором семестре без формы аттестации подставляется ИТК.");
    }),
    ("Word импортирует группу из шапки и 24 ФИО", () =>
    {
        var group = RosterReader.Read(rosterFile);
        Is(group.Name == "21 ИС", "Группа берётся из шапки Word.");
        Is(group.Students.Count == 24, "Импортируются все 24 записи.");
    }),
    ("Итоговая строка Word не попадает в список ФИО", () =>
    {
        string path = Path.Combine(scratch, "roster-with-total.docx");
        using (var doc = WordprocessingDocument.Create(path, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var part = doc.AddMainDocumentPart();
            part.Document = new Document(new Body(
                new Paragraph(new Run(new Text("Группа 31 ИС"))),
                new Table(RosterRow("№", "ФИО студента"), RosterRow("1", students.Students[0]),
                    RosterRow("", "Всего: 1"))));
        }
        Is(RosterReader.Read(path).Students.SequenceEqual([students.Students[0]]), "Строка с итогом отфильтрована.");
    }),
    ("Общий Word-файл импортирует несколько групп с названиями внутри таблиц", () =>
    {
        string path = Path.Combine(scratch, "multi-roster.docx");
        using (var doc = WordprocessingDocument.Create(path, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var part = doc.AddMainDocumentPart();
            part.Document = new Document(new Body(
                new Table(
                    new TableRow(new TableCell(new Paragraph(new Run(new Text("Группа 11арх"))))),
                    RosterRow("№п/п", "ФИО обучающегося", "Примечание"),
                    RosterRow("1", students.Students[0], "")),
                new Table(
                    new TableRow(new TableCell(new Paragraph(new Run(new Text("Группа 42 АРХ-К (07.02.01)"))))),
                    RosterRow("№", "Примечание"),
                    RosterRow("1", students.Students[1], ""))));
        }
        var imported = RosterReader.ReadAll(path);
        Is(imported.Count == 2, "Прочитаны обе группы.");
        Is(imported[0].Name == "11АРХ" && imported[0].Students.SequenceEqual([students.Students[0]]), "Первая группа из объединённой шапки.");
        Is(imported[1].Name == "42 АРХ-К" && imported[1].Students.SequenceEqual([students.Students[1]]), "Вторая группа с дефисом и без подписи ФИО.");
    }),
    ("Повторный импорт сохраняет существующую группу", () =>
    {
        string path = Path.Combine(scratch, "groups.db");
        var database = new GroupStore(path);
        Is(database.TryAdd(students), "Первая запись группы.");
        Is(!database.TryAdd(new StudentGroup("31 ис", ["Другов Друг Другович"])), "Дубликат распознаётся без учёта регистра.");
        var reopened = new GroupStore(path);
        Is(reopened.List().SequenceEqual(["31 ИС"]), "Группа доступна после открытия базы.");
        Is(reopened.Find("31 ис")!.Students.SequenceEqual(students.Students), "Исходный состав и порядок сохранены.");
    }),
    ("Сохранённый список читается по русскому алфавиту, полные тёзки сохраняются", () =>
    {
        var groups = new GroupStore(Path.Combine(scratch, "alphabet.db"));
        groups.TryAdd(new StudentGroup("11 ИС",
            ["Яковлев Ян Иванович", "фёдоров Фёдор Олегович", "Борисов Борис Иванович", "Борисов Борис Иванович"]));
        Is(groups.Find("11 ИС")!.Students.SequenceEqual(
            ["Борисов Борис Иванович", "Борисов Борис Иванович", "фёдоров Фёдор Олегович", "Яковлев Ян Иванович"]),
            "Список старой группы отсортирован, полные тёзки сохранены.");
    }),
    ("Редактор создаёт пустую группу и сохраняет изменения состава и названия", () =>
    {
        string path = Path.Combine(scratch, "edit.db");
        var groups = new GroupStore(path);
        Is(groups.Save(new StudentGroup("12 ИС", [])).Result == GroupSaveResult.Saved, "Создание пустой группы.");
        var empty = groups.Find("12 ИС")!;
        Is(empty.Students.Count == 0 && groups.List().Contains("12 ИС"), "Пустая группа доступна.");
        Is(groups.Save(new StudentGroup("12 ИС", students.Students), empty).Result == GroupSaveResult.Saved, "Состав заполнен.");
        var original = groups.Find("12 ИС")!;
        Is(groups.Save(new StudentGroup("  22  ИС  ", ["Яковлев Ян  Иванович", "Иванова Анна Ивановна"]), original).Result
            == GroupSaveResult.Saved, "Переименование и правка состава.");
        var reopened = new GroupStore(path);
        Is(reopened.Find("12 ИС") is null && reopened.List().SequenceEqual(["22 ИС"]), "Старый ключ удалён.");
        Is(reopened.Find("22 ИС")!.Students.SequenceEqual(["Иванова Анна Ивановна", "Яковлев Ян Иванович"]),
            "Изменённое ФИО и новый студент сохранились, удалённый студент отсутствует.");
    }),
    ("Занятое название сохраняет обе группы без изменений", () =>
    {
        var groups = new GroupStore(Path.Combine(scratch, "collision.db"));
        groups.TryAdd(students);
        groups.TryAdd(new StudentGroup("32 ИС", ["Иванова Анна Ивановна"]));
        var original = groups.Find("31 ИС")!;
        Is(groups.Save(new StudentGroup(" 32  ис ", []), original).Result == GroupSaveResult.NameInUse, "Проверка дубля с другим регистром.");
        Is(groups.Find("31 ИС")!.Students.SequenceEqual(students.Students), "Исходная группа сохранена.");
        Is(groups.Find("32 ИС")!.Students.SequenceEqual(["Иванова Анна Ивановна"]), "Другая группа сохранена.");
    }),
    ("Устаревшие правки не перезаписывают и не удаляют обновлённую группу", () =>
    {
        var groups = new GroupStore(Path.Combine(scratch, "stale.db"));
        groups.TryAdd(students);
        var snapshot = groups.Find("31 ИС")!;
        Is(groups.Save(new StudentGroup("31 ис", []), snapshot).Result == GroupSaveResult.Saved, "Переименование без смены ключа.");
        Is(groups.Save(students, snapshot).Result == GroupSaveResult.Stale, "Старый редактор отклонён.");
        Is(!groups.TryDelete(snapshot), "Удаление со старым составом отклонено.");
        var latest = groups.Find("31 ИС")!;
        Is(latest.Name == "31 ис" && latest.Students.Count == 0, "Текущие данные сохранены.");
    }),
    ("Удаление убирает выбранную группу вместе с её студентами", () =>
    {
        var groups = new GroupStore(Path.Combine(scratch, "remove.db"));
        groups.TryAdd(students);
        groups.TryAdd(new StudentGroup("11 ИС", ["Иванова Анна Ивановна"]));
        var original = groups.Find("31 ИС")!;
        Is(groups.TryDelete(original), "Группа удалена.");
        Is(groups.Find("31 ИС") is null && groups.List().SequenceEqual(["11 ИС"]), "Другая группа осталась.");
        Is(groups.TryAdd(students), "После удаления группу можно создать заново.");
    }),
    ("Сбой записи при переименовании восстанавливает исходный состав", () =>
    {
        string path = Path.Combine(scratch, "rollback.db");
        var groups = new GroupStore(path);
        groups.TryAdd(students);
        var original = groups.Find("31 ИС")!;
        using (var connection = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = path }.ToString()))
        {
            connection.Open();
            using var command = connection.CreateCommand();
            command.CommandText = """
                CREATE TRIGGER reject_second_student BEFORE INSERT ON students
                WHEN NEW.list_position = 1
                BEGIN SELECT RAISE(ABORT, 'test write failure'); END;
                """;
            command.ExecuteNonQuery();
        }
        try
        {
            groups.Save(new StudentGroup("41 ИС", students.Students), original);
            throw new InvalidOperationException("Тестовый сбой записи не сработал.");
        }
        catch (SqliteException error) when (error.SqliteErrorCode == 19)
        {
            Is(groups.Find("41 ИС") is null && groups.Find("31 ИС")!.Students.SequenceEqual(students.Students),
                "Переименование и запись студентов откатились вместе.");
        }
    }),
    ("Все семь бланков и объединение в один DOCX валидны по OpenXML", () =>
    {
        var complexSubject = new Subject("ОД.02, ПОО.01", "Литература, Родная литература",
            "Комплексный диф. зачет", StatementKind.ComplexGradedCredit, false, ["Литература", "Родная литература"]);
        var moduleSubject = new Subject("ПМ.05", "Проектирование и разработка информационных систем",
            "Экзамен по модулю", StatementKind.ModuleExam, false);
        var allKinds = new[]
        {
            StatementKind.Exam, StatementKind.ModuleExam, StatementKind.Credit, StatementKind.GradedCredit,
            StatementKind.ComplexGradedCredit, StatementKind.CourseProject, StatementKind.CurrentControl
        };
        var combined = new List<Statement>();
        foreach (var kind in allKinds)
        {
            var subj = kind switch
            {
                StatementKind.ComplexGradedCredit => complexSubject,
                StatementKind.ModuleExam => moduleSubject,
                _ => discipline
            };
            var stmt = new Statement(students with { Students = students.Students.Reverse().ToArray() },
                "09.02.11 Информационные системы", 3, 1, "2026/2027", subj, kind);
            combined.Add(stmt);
            string path = Path.Combine(scratch, kind + ".docx");
            using (var output = File.Create(path))
                StatementWriter.Write(output, stmt);
            using var doc = WordprocessingDocument.Open(path, false);
            string? error = new OpenXmlValidator().Validate(doc).Select(e => e.Description).FirstOrDefault();
            Is(error is null, error ?? "");
            var body = doc.MainDocumentPart!.Document!.Body!;
            var table = body.Elements<Table>().Single();
            var rows = table.Elements<TableRow>().ToArray();
            bool exam = kind is StatementKind.Exam or StatementKind.ModuleExam;
            bool complex = kind == StatementKind.ComplexGradedCredit;
            string expectedTitle = kind switch
            {
                StatementKind.Exam or StatementKind.ModuleExam => "ЭКЗАМЕНАЦИОННАЯ ВЕДОМОСТЬ",
                StatementKind.CurrentControl => "ИТОГ ТЕКУЩЕГО КОНТРОЛЯ",
                _ => "ЗАЧЕТНАЯ ВЕДОМОСТЬ"
            };
            Is(body.InnerText.Contains(expectedTitle), "Заголовок формы.");
            if (kind == StatementKind.ModuleExam)
            {
                Is(body.InnerText.Contains("по профессиональному модулю"), "Подзаголовок экзамена по ПМ.");
                Is(body.InnerText.Contains("Председатель экзаменационной комиссии"), "Комиссия в подвале экзамена по ПМ.");
                Is(body.InnerText.Contains("Решение об"), "Колонка решения об освоении.");
            }
            if (kind == StatementKind.CourseProject)
                Is(body.InnerText.Contains("(Курсовой проект)"), "Подзаголовок курсового проекта.");
            if (kind == StatementKind.Credit)
                Is(body.InnerText.Contains("Форма аттестации Зачет"), "Форма аттестации обычного зачёта.");
            if (kind is StatementKind.GradedCredit or StatementKind.CourseProject)
            {
                Is(body.InnerText.Contains("Форма аттестации Дифференцированный зачет"), "Форма аттестации дифзачёта/курсового.");
                Is(body.InnerText.Contains("/,"), "Два места под подпись преподавателя.");
            }
            if (complex)
            {
                Is(body.InnerText.Contains("Форма аттестации Комплексный дифференцированный зачет"), "Форма аттестации комплексного дифзачёта.");
                Is(body.InnerText.Contains("Итоговая оценка") && body.InnerText.Contains("Родная литература"), "Подколонки комплексного дифзачёта.");
                Is(rows.Length == 4 && rows[2].Elements<TableCell>().Count() == 6, "Две строки шапки и 6 колонок данных для 2 предметов.");
                var markWidths = table.Elements<TableGrid>().Single().Elements<GridColumn>().Skip(2).Take(3)
                    .Select(c => c.Width?.Value).Distinct().ToArray();
                Is(markWidths.Length == 1, "Все колонки оценок в комплексном дифзачёте одинаковой ширины.");
                Is(rows.Skip(2).Select(row => row.Elements<TableCell>().ElementAt(1).InnerText)
                    .SequenceEqual(students.Students), "ФИО в комплексном бланке идут по алфавиту.");
            }
            else
            {
                Is(rows.Length == 3 && rows[0].Elements<TableCell>().Count() == (exam ? 5 : 4), "Колонки и число строк.");
                Is(rows.Skip(1).Select(row => row.Elements<TableCell>().ElementAt(exam ? 2 : 1).InnerText)
                    .SequenceEqual(students.Students), "ФИО в бланке идут по алфавиту независимо от исходного порядка.");
                Is(rows[1].Elements<TableCell>().TakeLast(2).All(c => c.InnerText.Length == 0), "Отметки и подписи пустые.");
            }
            Is(body.InnerText.Contains("Семестр 1") && body.InnerText.Contains("2026/2027"), "Семестр и учебный год.");
        }

        string combinedPath = Path.Combine(scratch, "Combined.docx");
        using (var output = File.Create(combinedPath))
            StatementWriter.WriteAll(output, combined);
        using (var doc = WordprocessingDocument.Open(combinedPath, false))
        {
            string? error = new OpenXmlValidator().Validate(doc).Select(e => e.Description).FirstOrDefault();
            Is(error is null, error ?? "");
            var body = doc.MainDocumentPart!.Document!.Body!;
            Is(body.Elements<Table>().Count() == combined.Count, "В едином DOCX присутствуют таблицы всех 6 ведомостей.");
            Is(body.Descendants<Break>().Count(b => b.Type?.Value == BreakValues.Page) == combined.Count - 1,
                "Между ведомостями стоят разрывы страниц.");
        }
    }),
};
int failures = 0;
foreach (var check in checks)
{
    try { check.Run(); Console.WriteLine("PASS " + check.Name); }
    catch (Exception error) { failures++; Console.WriteLine($"FAIL {check.Name} — {error.GetType().Name}: {error.Message}"); }
}
Console.WriteLine($"{checks.Length - failures}/{checks.Length} passed");
if (args.Length > 1 && failures == 0)
{
    foreach (var type in new[]
    {
        StatementKind.Exam, StatementKind.Credit, StatementKind.GradedCredit,
        StatementKind.CourseProject, StatementKind.CurrentControl
    })
    {
        using var sample = File.Create(Path.Combine(args[1], type + ".docx"));
        var group = new StudentGroup("31 ИС", Enumerable.Repeat("Александров Константин Александрович", 30).ToArray());
        StatementWriter.Write(sample, new Statement(group, "09.02.07 Информационные системы и программирование",
            3, 1, "2026/2027", discipline, type));
    }
}
return failures == 0 ? 0 : 1;

static void Is(bool condition, string message)
{
    if (!condition) throw new InvalidOperationException(message);
}

static TableRow RosterRow(params string[] cells) =>
    new(cells.Select(text => new TableCell(new Paragraph(new Run(new Text(text))))));

static void WriteControlFixture(string path)
{
    using var doc = SpreadsheetDocument.Create(path, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook);
    var book = doc.AddWorkbookPart();
    book.Workbook = new Xls.Workbook(new Xls.Sheets());
    AddSheet("Титул", 1, [["09.02.11", "Пример специальности"]]);
    AddSheet("План", 2,
    [
        ["Индекс", "Наименование", "Экзамены", "Зачеты", "Диффер. зачеты", "Курсовые проекты",
            "Курсовые работы", "Контрольные работы", "Другие", "Семестр 1", "Семестр 2"],
        ["МДК.01.01", "Индивидуальный курс", "", "", "", "", "", "", "ИТК 1", "36", "54"],
        ["МДК.01.02", "Смежный курс", "", "", "", "", "", "", "", "36", "54"],
        ["МДК.01.03", "Двухсеместровый курс", "", "", "", "", "", "", "ИТК", "36", "54"],
        ["СГ.04", "Физическая культура", "", "1", "", "", "", "", "", "36", "36"],
        ["УП.01.01", "Учебная практика", "", "", "1", "", "", "", "", "72", ""]
    ]);

    void AddSheet(string name, uint id, string[][] rows)
    {
        var part = book.AddNewPart<WorksheetPart>();
        var data = new Xls.SheetData();
        for (int i = 0; i < rows.Length; i++)
        {
            var row = new Xls.Row { RowIndex = (uint)(i + 1) };
            for (int j = 0; j < rows[i].Length; j++)
            {
                row.Append(new Xls.Cell(new Xls.InlineString(new Xls.Text(rows[i][j])))
                {
                    CellReference = $"{(char)('A' + j)}{i + 1}",
                    DataType = Xls.CellValues.InlineString
                });
            }
            data.Append(row);
        }
        part.Worksheet = new Xls.Worksheet(data);
        book.Workbook.Sheets!.Append(new Xls.Sheet { Name = name, SheetId = id, Id = book.GetIdOfPart(part) });
    }
}
