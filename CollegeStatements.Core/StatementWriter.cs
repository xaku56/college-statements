using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CollegeStatements.Core;

public static class StatementWriter
{
    public static void Write(Stream destination, Statement statement) =>
        WriteAll(destination, [statement]);

    public static void WriteAll(Stream destination, IReadOnlyList<Statement> statements)
    {
        if (statements.Count == 0)
            throw new ArgumentException("Выберите хотя бы одну ведомость.", nameof(statements));
        foreach (var statement in statements)
        {
            if (statement.Kind is StatementKind.None || !Enum.IsDefined(statement.Kind))
                throw new ArgumentException("Выберите вид ведомости.", nameof(statements));
        }

        using var document = WordprocessingDocument.Create(destination, WordprocessingDocumentType.Document);
        var part = document.AddMainDocumentPart();
        var body = new Body();
        part.Document = new Document(body);

        for (int i = 0; i < statements.Count; i++)
        {
            if (i > 0)
                body.Append(new Paragraph(new Run(new Break { Type = BreakValues.Page })));
            AppendStatement(body, statements[i]);
        }

        body.Append(new SectionProperties(
            new PageSize { Width = 11906U, Height = 16838U },
            new PageMargin { Top = 1050, Bottom = 1000, Left = 1134U, Right = 1134U, Header = 420U, Footer = 420U, Gutter = 0U }));
        part.Document.Save();
    }

    private static void AppendStatement(Body body, Statement statement)
    {
        bool exam = statement.Kind == StatementKind.Exam;
        bool complex = statement.Kind == StatementKind.ComplexGradedCredit;
        bool twoTeachers = statement.Kind is StatementKind.GradedCredit or StatementKind.ComplexGradedCredit or StatementKind.CourseProject;
        string title = statement.Kind switch
        {
            StatementKind.Exam => "ЭКЗАМЕНАЦИОННАЯ ВЕДОМОСТЬ",
            StatementKind.CurrentControl => "ИТОГ ТЕКУЩЕГО КОНТРОЛЯ",
            _ => "ЗАЧЕТНАЯ ВЕДОМОСТЬ"
        };
        string? assessmentForm = statement.Kind switch
        {
            StatementKind.Credit => "Зачет",
            StatementKind.GradedCredit or StatementKind.CourseProject => "Дифференцированный зачет",
            StatementKind.ComplexGradedCredit => "Комплексный дифференцированный зачет",
            _ => null
        };
        string subjectLine = complex && statement.Subject.ComponentNames is { Count: > 0 } components
            ? string.Join(", ", components)
            : $"{statement.Subject.Code} {statement.Subject.Name}";

        body.Append(
            Line(JustificationValues.Center, "0", "0", TextRun("МИНИСТЕРСТВО ОБРАЗОВАНИЯ САРАТОВСКОЙ ОБЛАСТИ", true)),
            Line(JustificationValues.Center, "0", "0", TextRun("ГОСУДАРСТВЕННОЕ АВТОНОМНОЕ ПРОФЕССИОНАЛЬНОЕ ОБРАЗОВАТЕЛЬНОЕ")),
            Line(JustificationValues.Center, "0", "0", TextRun("УЧРЕЖДЕНИЕ САРАТОВСКОЙ ОБЛАСТИ")),
            Line(JustificationValues.Center, "0", "245", TextRun("«САРАТОВСКИЙ АРХИТЕКТУРНО-СТРОИТЕЛЬНЫЙ КОЛЛЕДЖ»", true)),
            Line(JustificationValues.Center, "0", statement.Kind == StatementKind.CourseProject ? "0" : "240",
                TextRun(title, true, size: "28")));
        if (statement.Kind == StatementKind.CourseProject)
            body.Append(Line(JustificationValues.Center, "0", "200", TextRun("(Курсовой проект)")));
        body.Append(
            Line(JustificationValues.Left, "0", "48", TextRun("Специальность "), TextRun(statement.Specialty, true, true)),
            Line(JustificationValues.Left, "0", "48", TextRun("Курс "), TextRun(statement.Course.ToString(), true, true),
                TextRun("  Группа "), TextRun(statement.Group.Name, true, true)),
            Line(JustificationValues.Left, "0", "48", TextRun("по "), TextRun(subjectLine, true, true)));
        if (assessmentForm is not null)
            body.Append(Line(JustificationValues.Left, "0", "48",
                TextRun("Форма аттестации "), TextRun(assessmentForm, true, true)));
        body.Append(
            Line(JustificationValues.Left, "0", "145", TextRun($"Семестр {statement.Semester}  {statement.AcademicYear} учебного года")),
            complex ? CreateComplexTable(statement.Group, statement.Subject) : CreateTable(statement.Group, exam),
            Line(JustificationValues.Left, "125", "65", TextRun("Дата __________________________")),
            Line(JustificationValues.Left, "0", "0", TextRun(twoTeachers
                ? "Преподаватель ____________ / ____________ /,   ____________ / ____________ /"
                : "Преподаватель ______________________ / __________________________ /")));
    }

    private static Table CreateComplexTable(StudentGroup group, Subject subject)
    {
        IReadOnlyList<string> components = subject.ComponentNames is { Count: > 0 } list ? list : [subject.Name];
        int compCount = components.Count;
        int subCount = compCount + 1;
        int numberWidth = 720;
        int signWidth = 1700;
        int finalWidth = 520;
        int compWidth = Math.Min(1150, (3200 - finalWidth) / compCount);
        int marksTotalWidth = compWidth * compCount + finalWidth;
        int nameWidth = 9630 - numberWidth - signWidth - marksTotalWidth;

        int maxLen = components.Max(c => c.Length);
        (string fontSize, string lineSpacing, uint headerHeight) = maxLen switch
        {
            <= 45 => ("20", "210", 2200U),
            <= 85 => ("18", "190", 2600U),
            _ => ("16", "170", 3100U)
        };

        var widths = new List<string> { numberWidth.ToString(), nameWidth.ToString() };
        for (int i = 0; i < compCount; i++) widths.Add(compWidth.ToString());
        widths.Add(finalWidth.ToString());
        widths.Add(signWidth.ToString());

        var table = new Table(
            new TableProperties(
                new TableWidth { Type = TableWidthUnitValues.Dxa, Width = "9630" },
                new TableBorders(
                    new TopBorder { Val = BorderValues.Single, Size = 4U },
                    new LeftBorder { Val = BorderValues.Single, Size = 4U },
                    new BottomBorder { Val = BorderValues.Single, Size = 4U },
                    new RightBorder { Val = BorderValues.Single, Size = 4U },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4U },
                    new InsideVerticalBorder { Val = BorderValues.Single, Size = 4U }),
                new TableLayout { Type = TableLayoutValues.Fixed }),
            new TableGrid(widths.Select(width => new GridColumn { Width = width })));

        var topHeader = new TableRow(new TableRowProperties(new CantSplit(), new TableHeader()));
        topHeader.Append(
            MergedHeaderCell("№ п/п", widths[0], MergedCellValues.Restart),
            MergedHeaderCell("ФИО обучающегося", widths[1], MergedCellValues.Restart),
            SpanHeaderCell("Отметка", marksTotalWidth.ToString(), subCount),
            MergedHeaderCell("Подпись\nпреподавателя", widths[^1], MergedCellValues.Restart));
        table.Append(topHeader);

        var bottomHeader = new TableRow(new TableRowProperties(new CantSplit(), new TableHeader(),
            new TableRowHeight { Val = headerHeight, HeightType = HeightRuleValues.AtLeast }));
        bottomHeader.Append(
            MergedHeaderCell("", widths[0], MergedCellValues.Continue),
            MergedHeaderCell("", widths[1], MergedCellValues.Continue));
        for (int i = 0; i < compCount; i++)
            bottomHeader.Append(VerticalCell(components[i], compWidth.ToString(), fontSize, lineSpacing));
        bottomHeader.Append(VerticalCell("Итоговая оценка", finalWidth.ToString(), "20", "210"));
        bottomHeader.Append(MergedHeaderCell("", widths[^1], MergedCellValues.Continue));
        table.Append(bottomHeader);

        string[] students = StudentNames.Sort(group.Students);
        for (int i = 0; i < students.Length; i++)
        {
            var row = new TableRow(new TableRowProperties(new CantSplit(),
                new TableRowHeight { Val = 300U, HeightType = HeightRuleValues.AtLeast }));
            row.Append(
                Cell($"{i + 1}.", widths[0], JustificationValues.Center),
                Cell(students[i], widths[1], JustificationValues.Left));
            for (int c = 0; c < compCount; c++)
                row.Append(Cell("", compWidth.ToString(), JustificationValues.Center));
            row.Append(
                Cell("", finalWidth.ToString(), JustificationValues.Center),
                Cell("", widths[^1], JustificationValues.Center));
            if (i == students.Length - 1)
                foreach (var paragraph in row.Descendants<Paragraph>())
                    paragraph.ParagraphProperties!.PrependChild(new KeepNext());
            table.Append(row);
        }

        return table;
    }

    private static TableCell MergedHeaderCell(string text, string width, MergedCellValues merge) =>
        new(
            new TableCellProperties(
                new TableCellWidth { Type = TableWidthUnitValues.Dxa, Width = width },
                new VerticalMerge { Val = merge },
                new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center }),
            new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines { Before = "10", After = "10", Line = "255", LineRule = LineSpacingRuleValues.Exact },
                    new Justification { Val = JustificationValues.Center }),
                TextRun(text, size: "22")));

    private static TableCell SpanHeaderCell(string text, string width, int span) =>
        new(
            new TableCellProperties(
                new TableCellWidth { Type = TableWidthUnitValues.Dxa, Width = width },
                new GridSpan { Val = span },
                new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center }),
            new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines { Before = "10", After = "10", Line = "255", LineRule = LineSpacingRuleValues.Exact },
                    new Justification { Val = JustificationValues.Center }),
                TextRun(text, size: "22")));

    private static TableCell VerticalCell(string text, string width, string fontSize, string lineSpacing) =>
        new(
            new TableCellProperties(
                new TableCellWidth { Type = TableWidthUnitValues.Dxa, Width = width },
                new TableCellMargin(
                    new TopMargin { Width = "60", Type = TableWidthUnitValues.Dxa },
                    new LeftMargin { Width = "40", Type = TableWidthUnitValues.Dxa },
                    new BottomMargin { Width = "60", Type = TableWidthUnitValues.Dxa },
                    new RightMargin { Width = "40", Type = TableWidthUnitValues.Dxa }),
                new TextDirection { Val = TextDirectionValues.BottomToTopLeftToRight },
                new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center }),
            new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines { Before = "0", After = "0", Line = lineSpacing, LineRule = LineSpacingRuleValues.Exact },
                    new Justification { Val = JustificationValues.Left }),
                TextRun(text, size: fontSize)));

    private static Table CreateTable(StudentGroup group, bool exam)
    {
        string[] widths = exam ? ["690", "930", "4570", "1560", "1880"] : ["690", "4940", "1860", "2140"];
        string[] headers = exam
            ? ["№ п/п", "№ экз.\nбилета", "ФИО обучающегося", "Отметка", "Подпись\nпреподавателя"]
            : ["№ п/п", "ФИО обучающегося", "Отметка", "Подпись\nпреподавателя"];

        var table = new Table(
            new TableProperties(
                new TableWidth { Type = TableWidthUnitValues.Dxa, Width = "9630" },
                new TableBorders(
                    new TopBorder { Val = BorderValues.Single, Size = 4U },
                    new LeftBorder { Val = BorderValues.Single, Size = 4U },
                    new BottomBorder { Val = BorderValues.Single, Size = 4U },
                    new RightBorder { Val = BorderValues.Single, Size = 4U },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4U },
                    new InsideVerticalBorder { Val = BorderValues.Single, Size = 4U }),
                new TableLayout { Type = TableLayoutValues.Fixed }),
            new TableGrid(widths.Select(width => new GridColumn { Width = width })));

        var header = new TableRow(new TableRowProperties(new CantSplit(), new TableHeader()));
        for (int i = 0; i < headers.Length; i++)
            header.Append(Cell(headers[i], widths[i], JustificationValues.Center));
        table.Append(header);

        string[] students = StudentNames.Sort(group.Students);
        for (int i = 0; i < students.Length; i++)
        {
            var row = new TableRow(new TableRowProperties(new CantSplit(),
                new TableRowHeight { Val = 300U, HeightType = HeightRuleValues.AtLeast }));
            row.Append(Cell($"{i + 1}.", widths[0], JustificationValues.Center));
            if (exam) row.Append(Cell("", widths[1], JustificationValues.Center));
            int nameColumn = exam ? 2 : 1;
            row.Append(Cell(students[i], widths[nameColumn], JustificationValues.Left),
                Cell("", widths[nameColumn + 1], JustificationValues.Center),
                Cell("", widths[nameColumn + 2], JustificationValues.Center));
            if (i == students.Length - 1)
                foreach (var paragraph in row.Descendants<Paragraph>())
                    paragraph.ParagraphProperties!.PrependChild(new KeepNext());
            table.Append(row);
        }

        return table;
    }

    private static TableCell Cell(string text, string width, JustificationValues alignment) =>
        new(
            new TableCellProperties(
                new TableCellWidth { Type = TableWidthUnitValues.Dxa, Width = width },
                new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center }),
            new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines { Before = "10", After = "10", Line = "255", LineRule = LineSpacingRuleValues.Exact },
                    new Indentation
                    {
                        Left = alignment == JustificationValues.Left ? "85" : "0",
                        Right = alignment == JustificationValues.Left ? "70" : "0"
                    },
                    new Justification { Val = alignment }),
                TextRun(text, size: "22")));

    private static Paragraph Line(JustificationValues alignment, string before, string after, params Run[] runs)
    {
        var paragraph = new Paragraph(new ParagraphProperties(
            new SpacingBetweenLines { Before = before, After = after, Line = "240", LineRule = LineSpacingRuleValues.Auto },
            new Justification { Val = alignment }));
        paragraph.Append(runs);
        return paragraph;
    }

    private static Run TextRun(string value, bool bold = false, bool underline = false, string size = "24")
    {
        var properties = new RunProperties(new RunFonts
        {
            Ascii = "Times New Roman", HighAnsi = "Times New Roman",
            EastAsia = "Times New Roman", ComplexScript = "Times New Roman"
        });
        if (bold) properties.Append(new Bold());
        properties.Append(new FontSize { Val = size });
        if (underline) properties.Append(new Underline { Val = UnderlineValues.Single });

        var run = new Run(properties);
        string[] lines = value.Split('\n');
        for (int i = 0; i < lines.Length; i++)
        {
            if (i > 0) run.Append(new Break());
            run.Append(new Text(lines[i]) { Space = SpaceProcessingModeValues.Preserve });
        }
        return run;
    }
}
