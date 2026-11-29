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
        return Find(connection, null, Key(name));
    }

    public bool TryAdd(StudentGroup group)
    {
        if (group.Students.Count == 0)
            throw new InvalidDataException("Для импорта нужен список студентов.");

        return Save(group).Result == GroupSaveResult.Saved;
    }

    public (GroupSaveResult Result, StudentGroup? Group) Save(StudentGroup group, StudentGroup? original = null)
    {
        string name = PlanReader.Clean(group.Name);
        if (name.Length == 0)
            throw new InvalidDataException("Введите название группы.");

        string[] students = group.Students.Select(PlanReader.Clean).ToArray();
        if (students.Any(string.IsNullOrWhiteSpace))
            throw new InvalidDataException("Укажите ФИО каждого студента.");

        string key = Key(name);
        using var connection = Open();
        using var transaction = connection.BeginTransaction();

        if (original is null)
        {
            if (!InsertGroup(connection, transaction, key, name)) return (GroupSaveResult.NameInUse, null);
        }
        else
        {
            string originalKey = Key(original.Name);
            if (!Matches(Find(connection, transaction, originalKey), original))
                return (GroupSaveResult.Stale, null);

            if (key == originalKey)
            {
                using var update = ForGroup(connection, transaction, key, """
                    UPDATE student_groups SET name = $name WHERE group_key = $key;
                    DELETE FROM students WHERE group_key = $key;
                    """);
                update.Parameters.AddWithValue("$name", name);
                update.ExecuteNonQuery();
            }
            else
            {
                if (!InsertGroup(connection, transaction, key, name)) return (GroupSaveResult.NameInUse, null);
                DeleteGroup(connection, transaction, originalKey);
            }
        }

        InsertStudents(connection, transaction, key, students);
        var saved = new StudentGroup(name, StudentNames.Sort(students));
        transaction.Commit();
        return (GroupSaveResult.Saved, saved);
    }

    public bool TryDelete(StudentGroup original)
    {
        using var connection = Open();
        using var transaction = connection.BeginTransaction();
        string key = Key(original.Name);
        if (!Matches(Find(connection, transaction, key), original)) return false;

        DeleteGroup(connection, transaction, key);
        transaction.Commit();
        return true;
    }

    private static StudentGroup? Find(SqliteConnection connection, SqliteTransaction? transaction, string key)
    {
        using var command = ForGroup(connection, transaction, key, """
            SELECT g.name, s.full_name
            FROM student_groups g
            LEFT JOIN students s USING (group_key)
            WHERE g.group_key = $key
            ORDER BY s.list_position
            """);
        using var reader = command.ExecuteReader();
        if (!reader.Read()) return null;

        string groupName = reader.GetString(0);
        var students = new List<string>();
        do
        {
            if (!reader.IsDBNull(1)) students.Add(reader.GetString(1));
        } while (reader.Read());
        return new StudentGroup(groupName, StudentNames.Sort(students));
    }

    private static bool Matches(StudentGroup? actual, StudentGroup original) =>
        actual is not null && actual.Name == original.Name
            && actual.Students.SequenceEqual(StudentNames.Sort(original.Students), StringComparer.Ordinal);

    private static bool InsertGroup(SqliteConnection connection, SqliteTransaction transaction, string key, string name)
    {
        using var command = ForGroup(connection, transaction, key, """
            INSERT INTO student_groups(group_key, name) VALUES($key, $name)
            ON CONFLICT(group_key) DO NOTHING
            """);
        command.Parameters.AddWithValue("$name", name);
        return command.ExecuteNonQuery() == 1;
    }

    private static void InsertStudents(SqliteConnection connection, SqliteTransaction transaction, string key, string[] students)
    {
        using var command = ForGroup(connection, transaction, key, """
            INSERT INTO students(group_key, list_position, full_name) VALUES($key, $position, $name)
            """);
        var position = command.Parameters.Add("$position", SqliteType.Integer);
        var studentName = command.Parameters.Add("$name", SqliteType.Text);
        for (int i = 0; i < students.Length; i++)
        {
            position.Value = i;
            studentName.Value = students[i];
            command.ExecuteNonQuery();
        }
    }

    private static void DeleteGroup(SqliteConnection connection, SqliteTransaction transaction, string key)
    {
        using var command = ForGroup(connection, transaction, key, """
            DELETE FROM students WHERE group_key = $key;
            DELETE FROM student_groups WHERE group_key = $key;
            """);
        command.ExecuteNonQuery();
    }

    private static SqliteCommand ForGroup(SqliteConnection connection, SqliteTransaction? transaction, string key, string sql)
    {
        var command = connection.CreateCommand();
        command.Transaction = transaction;
        command.CommandText = sql;
        command.Parameters.AddWithValue("$key", key);
        return command;
    }

    private SqliteConnection Open()
    {
        var connection = new SqliteConnection(connectionString);
        connection.Open();
        return connection;
    }

    private static string Key(string name) => PlanReader.Clean(name).ToUpperInvariant();
}
