namespace CollegeStatements.Core;

public enum StatementKind { None, Exam, Credit, GradedCredit, CourseProject, CurrentControl }

public enum GroupSaveResult { Saved, NameInUse, Stale }

public sealed record Subject(string Code, string Name, string Assessment, StatementKind Suggested,
    bool AllowsCurrentControl);

public sealed record SemesterPlan(string Specialty, IReadOnlyList<Subject> Subjects);

public sealed record StudentGroup(string Name, IReadOnlyList<string> Students);

public sealed record Statement(StudentGroup Group, string Specialty, int Course, int Semester,
    string AcademicYear, Subject Subject, StatementKind Kind);
