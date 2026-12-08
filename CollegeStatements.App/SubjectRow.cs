using CollegeStatements.Core;
using System.ComponentModel;

namespace CollegeStatements.App;

public sealed record StatementOption(StatementKind Kind, string Label);

public sealed class SubjectRow : INotifyPropertyChanged
{
    private bool selected;
    private StatementKind kind;

    public SubjectRow(Subject subject)
    {
        Subject = subject;
        var options = new List<StatementOption> { new(StatementKind.None, "—") };
        switch (subject.Suggested)
        {
            case StatementKind.Exam:
                options.Add(new(StatementKind.Exam, "Экзаменационная"));
                break;
            case StatementKind.ModuleExam:
                options.Add(new(StatementKind.ModuleExam, "Экзамен по ПМ"));
                break;
            case StatementKind.Credit:
                options.Add(new(StatementKind.Credit, "Зачёт"));
                break;
            case StatementKind.GradedCredit:
                options.Add(new(StatementKind.GradedCredit, "Дифференцированный зачёт"));
                break;
            case StatementKind.ComplexGradedCredit:
                options.Add(new(StatementKind.ComplexGradedCredit, "Комплексный дифзачёт"));
                break;
            case StatementKind.CourseProject:
                options.Add(new(StatementKind.CourseProject, "Курсовой проект"));
                break;
        }
        if (subject.AllowsCurrentControl)
            options.Add(new(StatementKind.CurrentControl, "Итог текущего контроля"));
        Options = options;
        kind = subject.Suggested;
    }

    public Subject Subject { get; }
    public string Code => Subject.Code;
    public string Name => Subject.Name;
    public string Assessment => Subject.Assessment;
    public bool CanExport => Options.Count > 1;
    public IReadOnlyList<StatementOption> Options { get; }

    public bool Selected
    {
        get => selected;
        set
        {
            if (selected == value) return;
            selected = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Selected)));
        }
    }

    public StatementKind Kind
    {
        get => kind;
        set
        {
            if (kind == value || Options.All(option => option.Kind != value)) return;
            kind = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Kind)));
        }
    }

    public event PropertyChangedEventHandler? PropertyChanged;
}
