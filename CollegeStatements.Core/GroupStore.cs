using Microsoft.Data.Sqlite;

namespace CollegeStatements.Core;

public sealed class GroupStore
{
    private readonly string connectionString;

    public GroupStore(string databasePath)
    {
        string path = Path.GetFullPath(databasePath);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        connectionString = new SqliteConnectionStringBuilder
        {
            DataSource = path,
            ForeignKeys = true
        }.ToString();

        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = """
            CREATE TABLE IF NOT EXISTS student_groups (
                group_key TEXT PRIMARY KEY,
                name TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS students (
                group_key TEXT NOT NULL REFERENCES student_groups(group_key),
                list_position INTEGER NOT NULL,
                full_name TEXT NOT NULL,
                PRIMARY KEY(group_key, list_position)
            );
            """;
        command.ExecuteNonQuery();
    }

    public IReadOnlyList<string> List()
    {
        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = "SELECT name FROM student_groups ORDER BY name";
        using var reader = command.ExecuteReader();
        var names = new List<string>();
        while (reader.Read()) names.Add(reader.GetString(0));
        return names;
    }

    public StudentGroup? Find(string name)
    {
        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = """
            SELECT g.name, s.full_name
            FROM student_groups g
            JOIN students s USING (group_key)
            WHERE g.group_key = $key
            ORDER BY s.list_position
            """;
        command.Parameters.AddWithValue("$key", Key(name));
        using var reader = command.ExecuteReader();
        if (!reader.Read()) return null;

        string groupName = reader.GetString(0);
        var students = new List<string>();
        do { students.Add(reader.GetString(1)); } while (reader.Read());
        return new StudentGroup(groupName, students);
    }

    public bool TryAdd(StudentGroup group)
    {
        string name = PlanReader.Clean(group.Name);
        string[] students = group.Students.Select(value => PlanReader.Clean(value)).ToArray();
        if (name.Length == 0 || students.Length == 0 || students.Any(string.IsNullOrWhiteSpace))
            throw new InvalidDataException("Для сохранения нужны группа и ФИО всех студентов.");

        string key = Key(name);
        using var connection = Open();
        using var transaction = connection.BeginTransaction();
        using var insertGroup = connection.CreateCommand();
        insertGroup.Transaction = transaction;
        insertGroup.CommandText = """
            INSERT INTO student_groups(group_key, name) VALUES($key, $name)
            ON CONFLICT(group_key) DO NOTHING
            """;
        insertGroup.Parameters.AddWithValue("$key", key);
        insertGroup.Parameters.AddWithValue("$name", name);
        if (insertGroup.ExecuteNonQuery() == 0) return false;

        using var insertStudent = connection.CreateCommand();
        insertStudent.Transaction = transaction;
        insertStudent.CommandText = """
            INSERT INTO students(group_key, list_position, full_name) VALUES($key, $position, $name)
            """;
        insertStudent.Parameters.AddWithValue("$key", key);
        var position = insertStudent.Parameters.Add("$position", SqliteType.Integer);
        var studentName = insertStudent.Parameters.Add("$name", SqliteType.Text);
        for (int i = 0; i < students.Length; i++)
        {
            position.Value = i;
            studentName.Value = students[i];
            insertStudent.ExecuteNonQuery();
        }

        transaction.Commit();
        return true;
    }

    private SqliteConnection Open()
    {
        var connection = new SqliteConnection(connectionString);
        connection.Open();
        return connection;
    }

    private static string Key(string name) => PlanReader.Clean(name).ToUpperInvariant();
}
