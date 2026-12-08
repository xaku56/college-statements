using ExcelDataReader;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace CollegeStatements.Core;

public static partial class PlanReader
{
    public static SemesterPlan Read(string path, int course, int semester)
    {
        if (course is < 1 or > 4 || semester is < 1 or > 2)
            throw new ArgumentOutOfRangeException(nameof(course), "Выберите курс от 1 до 4 и семестр 1 или 2.");

        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        var sheets = new Dictionary<string, List<object?[]>>(StringComparer.OrdinalIgnoreCase);
        do
        {
            string sheet = reader.Name.Trim();
            if (sheet is not ("Титул" or "План" or "Комплексные")) continue;
            var rows = new List<object?[]>();
            while (reader.Read())
            {
                var values = new object[reader.FieldCount];
                reader.GetValues(values);
                rows.Add(values);
            }
            sheets.Add(sheet, rows);
        } while (reader.NextResult());

        if (!sheets.TryGetValue("План", out var plan) || !sheets.TryGetValue("Титул", out var title))
            throw new InvalidDataException("В книге должны быть листы «Титул» и «План».");

        int globalSemester = (course - 1) * 2 + semester;
        var complex = sheets.TryGetValue("Комплексные", out var complexRows)
            ? ReadComplex(complexRows, globalSemester)
            : new Dictionary<string, ComplexGroup>(StringComparer.OrdinalIgnoreCase);
        return new SemesterPlan(ReadSpecialty(title), ReadSubjects(plan, globalSemester, complex));
    }

    private static string ReadSpecialty(List<object?[]> title)
    {
        foreach (var row in title)
        {
            for (int i = 0; i < row.Length; i++)
            {
                string code = Cell(row, i);
                if (!SpecialtyCode().IsMatch(code)) continue;
                string name = row.Skip(i + 1).Select(value => Clean(value)).FirstOrDefault(s => s.Length > 0) ?? "";
                if (name.Length > 0) return $"{code} {name}";
            }
        }

        throw new InvalidDataException("На листе «Титул» не найдены код и название специальности.");
    }

    private sealed record ComplexItem(string Code, string Name);

    private sealed class ComplexGroup(int id, string assessmentName, bool isGradedCredit)
    {
        public int Id { get; } = id;
        public string AssessmentName { get; } = assessmentName;
        public bool IsGradedCredit { get; } = isGradedCredit;
        public List<ComplexItem> Items { get; } = [];
    }

    private static List<Subject> ReadSubjects(List<object?[]> plan, int semester,
        Dictionary<string, ComplexGroup> complex)
    {
        int headerIndex = plan.FindIndex(row => Column(row, "Экзамены") >= 0 && Column(row, "Зачеты") >= 0);
        if (headerIndex < 0)
            throw new InvalidDataException("На листе «План» не найдены колонки форм аттестации.");

        var header = plan[headerIndex];
        int start = Column(header, $"Семестр {semester}");
        if (start < 0)
            throw new InvalidDataException($"В этом плане отсутствует семестр {semester}.");

        int exam = Column(header, "Экзамены");
        int credit = Column(header, "Зачеты");
        int gradedCredit = Column(header, "Диффер. зачеты");
        int project = Column(header, "Курсовые проекты");
        int coursework = Column(header, "Курсовые работы");
        int check = Column(header, "Контрольные работы");
        int other = Column(header, "Другие");

        var subjects = new List<Subject>();
        var emittedComplex = new HashSet<int>();
        var moduleNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in plan.Skip(headerIndex + 1))
        {
            string code = NormalizeCode(Cell(row, 0));
            string name = Cell(row, 1);
            if (name.Length == 0) continue;

            var moduleHeader = ModuleHeaderCode().Match(code);
            if (moduleHeader.Success)
            {
                moduleNames[$"ПМ.{moduleHeader.Groups[1].Value}"] = name;
                continue;
            }

            var moduleExam = ModuleExamCode().Match(code);
            if (moduleExam.Success)
            {
                if (!IncludesSemester(Cell(row, exam), semester)) continue;
                string moduleCode = $"ПМ.{moduleExam.Groups[1].Value}";
                string moduleName = moduleNames.TryGetValue(moduleCode, out string? found) ? found : name;
                string assessment = name.Length > 0 ? name : "Экзамен по модулю";
                subjects.Add(new Subject(moduleCode, moduleName, assessment, StatementKind.ModuleExam, false));
                continue;
            }

            if (!SubjectCode().IsMatch(code) || SpecialRow().IsMatch(code))
                continue;

            bool hasHours = HasHours(row, start);
            bool hasExam = IncludesSemester(Cell(row, exam), semester);
            bool hasCredit = IncludesSemester(Cell(row, credit), semester);
            bool hasGradedCredit = IncludesSemester(Cell(row, gradedCredit), semester);
            bool hasCoursework = IncludesSemester(Cell(row, project), semester)
                || IncludesSemester(Cell(row, coursework), semester);
            bool hasCheck = IncludesSemester(Cell(row, check), semester);
            string otherCell = Cell(row, other);
            bool hasOther = IncludesSemester(otherCell, semester);
            bool mentionsItk = Itk().IsMatch(otherCell);
            bool hasExplicitItk = mentionsItk && hasOther;
            bool hasUnassignedItk = mentionsItk && !SemesterNumber().IsMatch(otherCell);

            complex.TryGetValue(code, out ComplexGroup? complexGroup);
            if (!hasHours && !hasExam && !hasCredit && !hasGradedCredit && !hasCoursework
                && !hasCheck && !hasOther && !hasExplicitItk && complexGroup is null)
                continue;

            if (complexGroup is not null)
            {
                if (emittedComplex.Add(complexGroup.Id))
                {
                    string combinedCode = string.Join(", ", complexGroup.Items.Select(item => item.Code));
                    string[] componentNames = complexGroup.Items
                        .Select(item => PracticeCode().IsMatch(item.Code) ? $"{item.Code} {item.Name}" : item.Name)
                        .ToArray();
                    string combinedName = string.Join(", ", componentNames);
                    StatementKind complexKind = complexGroup.IsGradedCredit
                        ? StatementKind.ComplexGradedCredit
                        : StatementKind.None;
                    subjects.Add(new Subject(combinedCode, combinedName, complexGroup.AssessmentName,
                        complexKind, false, componentNames));
                }

                if (hasCoursework)
                    subjects.Add(new Subject(code, name, "Курсовая работа / проект", StatementKind.CourseProject, false));
                continue;
            }

            var assessments = new List<string>();
            if (hasExam) assessments.Add("Экзамен");
            if (hasCredit) assessments.Add("Зачёт");
            if (hasGradedCredit) assessments.Add("Дифзачёт");
            if (hasCheck) assessments.Add("Контрольная работа");
            if (hasExplicitItk) assessments.Add("ИТК");
            else if (hasUnassignedItk) assessments.Add("ИТК без номера семестра");
            else if (hasOther) assessments.Add("Другая форма контроля");

            bool onlyCoursework = hasCoursework && assessments.Count == 0;
            if (!onlyCoursework)
            {
                bool allowsItk = !hasCredit && !hasGradedCredit
                    && (hasExplicitItk || (hasHours && !hasCheck));
                StatementKind suggested =
                    hasExam ? StatementKind.Exam :
                    hasGradedCredit ? StatementKind.GradedCredit :
                    hasCredit ? StatementKind.Credit :
                    (hasExplicitItk || assessments.Count == 0) && allowsItk ? StatementKind.CurrentControl :
                    StatementKind.None;
                subjects.Add(new Subject(code, name,
                    assessments.Count == 0 ? "Форма не указана" : string.Join(", ", assessments),
                    suggested, allowsItk));
            }

            if (hasCoursework)
                subjects.Add(new Subject(code, name, "Курсовая работа / проект", StatementKind.CourseProject, false));
        }
        return subjects;
    }

    private static Dictionary<string, ComplexGroup> ReadComplex(List<object?[]> rows, int semester)
    {
        var result = new Dictionary<string, ComplexGroup>(StringComparer.OrdinalIgnoreCase);
        ComplexGroup? currentGroup = null;
        int currentSemester = 0;
        int nextId = 1;
        foreach (var row in rows.Skip(1))
        {
            if (int.TryParse(Cell(row, 1), out _))
            {
                string controlType = Cell(row, 2);
                string name = Cell(row, 3);
                string assessmentName = name.Length > 0 ? name : "Комплексная аттестация";
                bool isGradedCredit = controlType.Contains("диф", StringComparison.OrdinalIgnoreCase)
                    || assessmentName.Contains("диф", StringComparison.OrdinalIgnoreCase);
                currentGroup = new ComplexGroup(nextId++, assessmentName, isGradedCredit);
                int.TryParse(Cell(row, 4), out currentSemester);
            }

            if (currentGroup is null) continue;

            int rowSemester = int.TryParse(Cell(row, 6).Trim('[', ']'), out int value)
                ? value : currentSemester;
            if (rowSemester != semester) continue;

            string rawItem = Cell(row, 7);
            var codeMatch = EmbeddedSubjectCode().Match(rawItem);
            if (!codeMatch.Success) continue;

            string code = NormalizeCode(codeMatch.Value);
            string itemName = rawItem[codeMatch.Length..].Trim();
            if (itemName.Length == 0) itemName = code;

            if (currentGroup.Items.All(item => !item.Code.Equals(code, StringComparison.OrdinalIgnoreCase)))
                currentGroup.Items.Add(new ComplexItem(code, itemName));
            result[code] = currentGroup;
        }
        return result;
    }

    private static bool HasHours(object?[] row, int start) =>
        start >= 0 && double.TryParse(Cell(row, start).Replace(',', '.'), NumberStyles.Float,
            CultureInfo.InvariantCulture, out double hours) && hours > 0;

    private static bool IncludesSemester(string value, int semester)
    {
        char digit = (char)('0' + semester);
        foreach (Match match in SemesterNumber().Matches(value))
        {
            string code = match.Value;
            if (code.Contains(digit)) return true;

            // The plans use both compact lists ("348") and inclusive ranges ("3-7").
            string[] range = code.Split(['-', '–', '—'], StringSplitOptions.TrimEntries);
            if (range is [var first, var last] && first.Length == 1 && last.Length == 1
                && digit >= first[0] && digit <= last[0])
                return true;
        }
        return false;
    }

    private static int Column(object?[] row, string label) =>
        Array.FindIndex(row, value => Clean(value).Replace('ё', 'е')
            .Equals(label, StringComparison.OrdinalIgnoreCase));

    private static string Cell(object?[] row, int column) =>
        column >= 0 && column < row.Length ? Clean(row[column]) : "";

    internal static string Clean(object? value) =>
        WhiteSpace().Replace(Convert.ToString(value, CultureInfo.InvariantCulture) ?? "", " ").Trim();

    private static string NormalizeCode(string code) =>
        WhiteSpace().Replace(code, "").ToUpperInvariant();

    [GeneratedRegex(@"\s+")]
    private static partial Regex WhiteSpace();

    [GeneratedRegex(@"^\d{2}\.\d{2}\.\d{2}$")]
    private static partial Regex SpecialtyCode();

    [GeneratedRegex(@"^[А-ЯЁA-Z][А-ЯЁA-Z.]*\.\d{1,3}(?:\.\d{1,3})*$")]
    private static partial Regex SubjectCode();

    [GeneratedRegex(@"^[А-ЯЁA-Z][А-ЯЁA-Z.]*\.\d{1,3}(?:\.\d{1,3})*(?=\s|$)", RegexOptions.IgnoreCase)]
    private static partial Regex EmbeddedSubjectCode();

    [GeneratedRegex(@"^(?:ПМ|ГИА|ДЭ|ЭК)(?:\.|$)")]
    private static partial Regex SpecialRow();

    [GeneratedRegex(@"^П[МM]\.(\d{1,3})$")]
    private static partial Regex ModuleHeaderCode();

    [GeneratedRegex(@"^П[МM]\.(\d{1,3})\.ЭК$")]
    private static partial Regex ModuleExamCode();

    [GeneratedRegex(@"^(?:УП|ПП|ПДП)(?:\.|$)")]
    private static partial Regex PracticeCode();

    [GeneratedRegex(@"(?<![\d.])[1-8]+(?:\s*[-–—]\s*[1-8]+)?(?![\d.]|\s*%)")]
    private static partial Regex SemesterNumber();

    [GeneratedRegex(@"\b(?:ИТК|итог\w*\s+текущ\w*\s+контрол\w*)\b", RegexOptions.IgnoreCase)]
    private static partial Regex Itk();
}
