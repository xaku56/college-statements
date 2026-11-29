using CollegeStatements.Core;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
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
        Is(first.Subjects.Single(s => s.Code == "ОД.04").Suggested == StatementKind.None, "Математика — экзамен в другом семестре.");
        Is(second.Subjects.Single(s => s.Code == "ОД.04").Suggested == StatementKind.Exam, "Математика — экзамен в семестре 2.");
        Is(!second.Subjects.Single(s => s.Code == "ОД.02").AllowsCurrentControl, "Дифзачёт не подменяется ИТК.");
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
        var second = PlanReader.Read(file, 3, 2).Subjects.Single(s => s.Code == "МДК.01.03");
        Is(first.Assessment.Contains("Курсовая") && !first.AllowsCurrentControl, "Курсовой проект указан в семестре 5.");
        Is(second.Assessment.Contains("Курсовая") && second.Suggested == StatementKind.Exam, "Курсовой проект и экзамен в семестре 6.");
    }),
    ("ИТК предлагается только при явном указании", () =>
    {
        string file = Path.Combine(scratch, "current-control.xlsx");
        WriteControlFixture(file);
        var first = PlanReader.Read(file, 1, 1);
        var explicitItk = first.Subjects.Single(s => s.Code == "МДК.01.01");
        var unspecified = first.Subjects.Single(s => s.Code == "МДК.01.02");
        var ambiguous = first.Subjects.Single(s => s.Code == "МДК.01.03");
        Is(explicitItk.Suggested == StatementKind.CurrentControl && explicitItk.AllowsCurrentControl, "В плане указан ИТК.");
        Is(unspecified.Suggested == StatementKind.None && unspecified.AllowsCurrentControl, "ИТК можно указать вручную.");
        Is(ambiguous.Suggested == StatementKind.None && ambiguous.AllowsCurrentControl, "Семестр ИТК не указан.");
        var second = PlanReader.Read(file, 1, 2).Subjects.Single(s => s.Code == "МДК.01.01");
        Is(second.Suggested == StatementKind.None, "Отметка ИТК относится только к первому семестру.");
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
    ("Два бланка содержат таблицу нужного вида", () =>
    {
        foreach (var kind in new[] { StatementKind.Exam, StatementKind.CurrentControl })
        {
            string path = Path.Combine(scratch, kind + ".docx");
            using (var output = File.Create(path))
                StatementWriter.Write(output, new Statement(students, "09.02.11 Информационные системы",
                    3, 1, "2026/2027", discipline, kind));
            using var doc = WordprocessingDocument.Open(path, false);
            string? error = new OpenXmlValidator().Validate(doc).Select(e => e.Description).FirstOrDefault();
            Is(error is null, error ?? "");
            var body = doc.MainDocumentPart!.Document!.Body!;
            var rows = body.Elements<Table>().Single().Elements<TableRow>().ToArray();
            bool exam = kind == StatementKind.Exam;
            Is(body.InnerText.Contains(exam ? "ЭКЗАМЕНАЦИОННАЯ ВЕДОМОСТЬ" : "ИТОГ ТЕКУЩЕГО КОНТРОЛЯ"), "Заголовок формы.");
            Is(body.InnerText.Contains("Семестр 1") && body.InnerText.Contains("2026/2027"), "Семестр и учебный год.");
            Is(rows.Length == 3 && rows[0].Elements<TableCell>().Count() == (exam ? 5 : 4), "Колонки и число строк.");
            Is(rows[1].Elements<TableCell>().ElementAt(exam ? 2 : 1).InnerText == students.Students[0], "Порядок строк.");
            Is(rows[1].Elements<TableCell>().TakeLast(2).All(c => c.InnerText.Length == 0), "Отметки и подписи пустые.");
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
    foreach (var type in new[] { StatementKind.Exam, StatementKind.CurrentControl })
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
        ["МДК.01.03", "Двухсеместровый курс", "", "", "", "", "", "", "ИТК", "36", "54"]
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
