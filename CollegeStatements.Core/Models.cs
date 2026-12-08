namespace CollegeStatements.Core;

public enum StatementKind { None, Exam, ModuleExam, Credit, GradedCredit, ComplexGradedCredit, CourseProject, CurrentControl }

public enum GroupSaveResult { Saved, NameInUse, Stale }

public sealed record Subject(string Code, string Name, string Assessment, StatementKind Suggested,
    bool AllowsCurrentControl, IReadOnlyList<string>? ComponentNames = null);

public sealed record SemesterPlan(string Specialty, IReadOnlyList<Subject> Subjects);

public sealed record StudentGroup(string Name, IReadOnlyList<string> Students);

public sealed record Statement(StudentGroup Group, string Specialty, int Course, int Semester,
    string AcademicYear, Subject Subject, StatementKind Kind);
