using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

namespace CollegeStatements.Core;

public static partial class RosterReader
{
    // TODO: legacy single-group API — можно удалить после полного перехода на ReadAll и общий файл списков.
    public static StudentGroup Read(string path)
    {
        var groups = ReadAll(path);
        if (groups.Count > 1)
            throw new InvalidDataException("В Word-файле найдено несколько списков студентов.");
        return groups[0];
    }

    public static IReadOnlyList<StudentGroup> ReadAll(string path)
    {
        using var document = WordprocessingDocument.Open(path, false);
        var body = document.MainDocumentPart?.Document?.Body
            ?? throw new InvalidDataException("В Word-файле отсутствует содержимое документа.");

        // TODO: legacy format — заголовок группы в абзаце над таблицей (можно удалить после отказа от старых файлов).
        string? legacyParagraphGroup = null;
        var results = new List<StudentGroup>();
        foreach (var block in body.ChildElements)
        {
            if (block is Paragraph paragraph)
                legacyParagraphGroup = ReadGroup(ParagraphText(paragraph)) ?? legacyParagraphGroup;
            if (block is not Table table) continue;

            string? tableGroup = null;
            var rows = table.Elements<TableRow>().ToArray();
            for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++)
            {
                var cells = rows[rowIndex].Elements<TableCell>().ToArray();
                int column = FindNameColumn(cells, rows, rowIndex);
                if (column < 0)
                {
                    if (cells.Length == 1)
                        tableGroup = ReadGroup(CellText(cells[0])) ?? tableGroup;
                    else
                    {
                        foreach (var cell in cells)
                        {
                            string? found = ReadGroup(CellText(cell));
                            if (found is not null) { tableGroup = found; break; }
                        }
                    }
                    continue;
                }

                string? group = tableGroup ?? legacyParagraphGroup;
                legacyParagraphGroup = null;
                if (group is null)
                    throw new InvalidDataException("В шапке таблицы или документа не найдена группа, например «Группа 21 ИС».");

                var names = rows.Skip(rowIndex + 1)
                    .Where(row => row.Elements<TableCell>().Count() > column)
                    .Select(row => CellText(row.Elements<TableCell>().ElementAt(column)))
                    .Where(name => name.Length > 0 && !TotalRow().IsMatch(name)).ToArray();
                if (names.Length == 0)
                    throw new InvalidDataException($"Колонка с ФИО студентов пуста (группа {group}).");

                results.Add(new StudentGroup(group, names));
                break;
            }
        }

        if (results.Count == 0)
            throw new InvalidDataException("Не найдена таблица с колонкой «ФИО студента».");
        return results;
    }

    private static int FindNameColumn(TableCell[] cells, TableRow[] rows, int rowIndex)
    {
        int column = Array.FindIndex(cells, cell => NameHeader().IsMatch(CellText(cell)));
        if (column >= 0) return column;

        // Fallback for tables where the middle header cell ("ФИО студента") was omitted, e.g. ["№", "Примечание"].
        if (cells.Length == 2
            && CellText(cells[0]).StartsWith("№", StringComparison.Ordinal)
            && CellText(cells[1]).Contains("примечан", StringComparison.OrdinalIgnoreCase)
            && rows.Skip(rowIndex + 1).Any(row => row.Elements<TableCell>().Count() >= 3))
            return 1;

        return -1;
    }

    private static string? ReadGroup(string text)
    {
        var match = GroupHeading().Match(text);
        if (!match.Success) return null;
        string name = match.Groups["name"].Value.Trim();
        return PlanReader.Clean(name).ToUpperInvariant();
    }

    private static string CellText(TableCell cell) =>
        PlanReader.Clean(string.Join(" ", cell.Elements<Paragraph>().Select(ParagraphText)));

    private static string ParagraphText(Paragraph paragraph) =>
        string.Concat(paragraph.Descendants().Select(node => node switch
        {
            Text t => t.Text,
            TabChar or Break => " ",
            _ => ""
        }));

    [GeneratedRegex(@"\bгрупп(?:а|ы|е|у|ой)?\s*[:№–—-]?\s*(?<name>\d{1,3}(?:\s*[-–]?\s*[А-ЯЁA-Z]{1,10}(?:[-–][А-ЯЁA-Z]{1,5})?)?(?:[-–]\d{1,3})?)\b",
        RegexOptions.IgnoreCase)]
    private static partial Regex GroupHeading();

    [GeneratedRegex(@"^ф[\s.]*и[\s.]*о[\s.]*(?:студент[а-яё]*|обучающ[а-яё]*)$",
        RegexOptions.IgnoreCase)]
    private static partial Regex NameHeader();

    [GeneratedRegex(@"^(?:итого|всего)(?:\s+(?:студент[а-яё]*|обучающ[а-яё]*))?\s*(?:[:–—-]|\d|$)",
        RegexOptions.IgnoreCase)]
    private static partial Regex TotalRow();
}
