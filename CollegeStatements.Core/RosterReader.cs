using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

namespace CollegeStatements.Core;

public static partial class RosterReader
{
    public static StudentGroup Read(string path)
    {
        using var document = WordprocessingDocument.Open(path, false);
        var body = document.MainDocumentPart?.Document?.Body
            ?? throw new InvalidDataException("В Word-файле отсутствует содержимое документа.");

        string? group = null;
        StudentGroup? result = null;
        foreach (var block in body.ChildElements)
        {
            if (block is Paragraph paragraph)
                group = ReadGroup(ParagraphText(paragraph)) ?? group;
            if (block is not Table table) continue;

            var rows = table.Elements<TableRow>().ToArray();
            for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++)
            {
                var cells = rows[rowIndex].Elements<TableCell>().ToArray();
                int column = Array.FindIndex(cells, cell => NameHeader().IsMatch(CellText(cell)));
                if (column < 0)
                {
                    if (cells.Length == 1) group = ReadGroup(CellText(cells[0])) ?? group;
                    continue;
                }

                if (result is not null)
                    throw new InvalidDataException("В Word-файле найдено несколько списков студентов.");
                if (group is null)
                    throw new InvalidDataException("В шапке Word-файла не найдена группа, например «Группа 21 ИС».");

                var names = rows.Skip(rowIndex + 1)
                    .Where(row => row.Elements<TableCell>().Count() > column)
                    .Select(row => CellText(row.Elements<TableCell>().ElementAt(column)))
                    .Where(name => name.Length > 0 && !TotalRow().IsMatch(name)).ToArray();
                if (names.Length == 0)
                    throw new InvalidDataException("Колонка с ФИО студентов пуста.");

                result = new StudentGroup(group, names);
                break;
            }
        }

        return result ?? throw new InvalidDataException("Не найдена таблица с колонкой «ФИО студента».");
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

    [GeneratedRegex(@"\bгрупп(?:а|ы|е|у|ой)?\s*[:№–—-]?\s*(?<name>\d{1,3}(?:\s*[-–]?\s*[А-ЯЁA-Z]{1,10})?(?:[-–]\d{1,3})?)\b",
        RegexOptions.IgnoreCase)]
    private static partial Regex GroupHeading();

    [GeneratedRegex(@"^ф[\s.]*и[\s.]*о[\s.]*(?:студент[а-яё]*|обучающ[а-яё]*)$",
        RegexOptions.IgnoreCase)]
    private static partial Regex NameHeader();

    [GeneratedRegex(@"^(?:итого|всего)(?:\s+(?:студент[а-яё]*|обучающ[а-яё]*))?\s*(?:[:–—-]|\d|$)",
        RegexOptions.IgnoreCase)]
    private static partial Regex TotalRow();
}
