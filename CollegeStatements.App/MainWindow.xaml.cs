using CollegeStatements.Core;
using Microsoft.Win32;
using System.IO;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;

namespace CollegeStatements.App;

public partial class MainWindow : Window
{
    private GroupStore? groups;
    private SemesterPlan? plan;
    private List<SubjectRow> rows = [];
    private string? excelPath;
    private bool groupHasStudents;
    private bool refreshingGroups;
    private bool updatingSelectAll;

    public MainWindow()
    {
        InitializeComponent();
        CourseBox.ItemsSource = new[] { 1, 2, 3, 4 };
        SemesterBox.ItemsSource = new[] { 1, 2 };
        CourseBox.SelectedIndex = 0;
        SemesterBox.SelectedIndex = 0;
        var now = DateTime.Today;
        int year = now.Month >= 9 ? now.Year : now.Year - 1;
        AcademicYear.Text = $"{year}/{year + 1}";
    }

    private void OnLoaded(object sender, RoutedEventArgs e)
    {
        try
        {
            string root = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            groups = new GroupStore(Path.Combine(root, "CollegeStatements", "groups.sqlite"));
            RefreshGroups();
        }
        catch (Exception error)
        {
            ShowError("Не удалось открыть базу групп.", error);
        }
    }

    private void OnChooseExcel(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title = "Выберите учебный план",
            Filter = "Книги Excel (*.xls;*.xlsx)|*.xls;*.xlsx"
        };
        if (dialog.ShowDialog(this) != true) return;

        excelPath = dialog.FileName;
        string fileName = Path.GetFileName(excelPath);
        PlanFile.Text = fileName;
        var period = Regex.Match(fileName, @"(?<!\d)(\d{4}|\d{2})\s*[-–_]\s*(\d{4}|\d{2})(?!\d)");
        if (period.Success)
        {
            int start = int.Parse(period.Groups[1].Value);
            int end = int.Parse(period.Groups[2].Value);
            if (start < 100) start += 2000;
            if (end < 100) end += 2000;
            if (end == start + 1) AcademicYear.Text = $"{start}/{end}";
        }

        var course = Regex.Match(fileName, @"(?<!\d)([1-4])\s*курс", RegexOptions.IgnoreCase);
        if (int.TryParse(course.Groups[1].Value, out int suggested) && !Equals(CourseBox.SelectedItem, suggested))
            CourseBox.SelectedItem = suggested;
        else
            LoadPlan();
    }

    private void OnPeriodChanged(object sender, SelectionChangedEventArgs e)
    {
        if (IsLoaded) LoadPlan();
    }

    private void LoadPlan()
    {
        if (excelPath is null || CourseBox.SelectedItem is not int course || SemesterBox.SelectedItem is not int semester)
            return;

        plan = null;
        rows = [];
        try
        {
            plan = PlanReader.Read(excelPath, course, semester);
            rows = plan.Subjects.Select(subject => new SubjectRow(subject)).ToList();
            SpecialtyText.Text = plan.Specialty;
            StatusText.Text = rows.Count == 0
                ? "В выбранном семестре нет предметов."
                : "Отметьте нужные предметы. При необходимости вид ведомости можно изменить в колонке «Ведомость».";
        }
        catch (Exception error)
        {
            SpecialtyText.Text = "Предметы";
            StatusText.Text = $"Не удалось прочитать выбранный семестр. {error.Message}";
        }

        foreach (var row in rows)
            row.PropertyChanged += (_, _) => UpdateExportButton();

        SubjectsTable.ItemsSource = rows;
        UpdateExportButton();
    }

    private void OnImportWord(object sender, RoutedEventArgs e)
    {
        if (groups is null) return;
        var dialog = new OpenFileDialog
        {
            Title = "Выберите список студентов",
            Filter = "Документ Word (*.docx)|*.docx"
        };
        if (dialog.ShowDialog(this) != true) return;

        try
        {
            var imported = RosterReader.ReadAll(dialog.FileName);
            if (imported.Count == 1)
            {
                // TODO: legacy single-group import flow — можно упростить после полного перехода на общий файл списков.
                var group = imported[0];
                if (groups.Find(group.Name) is not null)
                {
                    RefreshGroups(group.Name);
                    StatusText.Text = $"Группа {group.Name} уже есть в базе. Открыт сохранённый список.";
                    return;
                }

                if (!ConfirmImport(group)) return;
                bool saved = groups.TryAdd(group);
                RefreshGroups(group.Name);
                StatusText.Text = saved
                    ? $"Группа {group.Name} добавлена. Студентов: {group.Students.Count}."
                    : $"Группа {group.Name} уже есть в базе. Открыт сохранённый список.";
                return;
            }

            var existingByName = new Dictionary<string, StudentGroup>(StringComparer.OrdinalIgnoreCase);
            foreach (var group in imported)
            {
                var found = groups.Find(group.Name);
                if (found is not null) existingByName[group.Name] = found;
            }

            if (!ConfirmBulkImport(imported, existingByName.Keys, out bool updateExisting)) return;

            int added = 0;
            int updated = 0;
            int skipped = 0;
            foreach (var group in imported)
            {
                if (groups.TryAdd(group))
                {
                    added++;
                    continue;
                }

                if (!updateExisting)
                {
                    skipped++;
                    continue;
                }

                var current = groups.Find(group.Name);
                if (current is not null && groups.Save(group, current).Result == GroupSaveResult.Saved)
                    updated++;
                else
                    skipped++;
            }

            RefreshGroups(GroupBox.SelectedItem as string ?? imported[0].Name);
            StatusText.Text = $"Импорт завершён. Добавлено: {added}, обновлено: {updated}, пропущено: {skipped}.";
        }
        catch (Exception error)
        {
            ShowError("Не удалось импортировать список студентов.", error);
        }
    }

    private void OnEditGroups(object sender, RoutedEventArgs e)
    {
        if (groups is null) return;

        try
        {
            var editor = new GroupEditorWindow(groups, GroupBox.SelectedItem as string) { Owner = this };
            editor.ShowDialog();
            RefreshGroups(editor.SelectedGroupName);
        }
        catch (Exception error)
        {
            ShowError("Не удалось открыть редактор групп.", error);
        }
    }

    private bool ConfirmImport(StudentGroup group)
    {
        var panel = new DockPanel { Margin = new Thickness(18), LastChildFill = true };
        var heading = new TextBlock
        {
            Text = $"Группа {group.Name} из шапки документа\nСтудентов: {group.Students.Count}",
            Margin = new Thickness(0, 0, 0, 12)
        };
        DockPanel.SetDock(heading, Dock.Top);
        panel.Children.Add(heading);

        var buttons = new StackPanel
        {
            Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
            Margin = new Thickness(0, 12, 0, 0)
        };
        var cancel = new Button { Content = "Отмена", IsCancel = true, Margin = new Thickness(0, 0, 8, 0) };
        var save = new Button { Content = "Сохранить группу", IsDefault = true };
        buttons.Children.Add(cancel);
        buttons.Children.Add(save);
        DockPanel.SetDock(buttons, Dock.Bottom);
        panel.Children.Add(buttons);
        panel.Children.Add(new ListBox { ItemsSource = StudentNames.Sort(group.Students) });

        var preview = new Window
        {
            Owner = this, Title = "Проверка состава группы", WindowStartupLocation = WindowStartupLocation.CenterOwner,
            ShowInTaskbar = false, Width = 480, Height = 485, MinWidth = 410, MinHeight = 330,
            FontFamily = FontFamily, FontSize = FontSize, Content = panel
        };
        save.Click += (_, _) => preview.DialogResult = true;
        return preview.ShowDialog() == true;
    }

    private bool ConfirmBulkImport(IReadOnlyList<StudentGroup> imported, ICollection<string> existingNames,
        out bool updateExisting)
    {
        var existingSet = new HashSet<string>(existingNames, StringComparer.OrdinalIgnoreCase);
        int existingCount = imported.Count(g => existingSet.Contains(g.Name));
        int newCount = imported.Count - existingCount;

        var panel = new DockPanel { Margin = new Thickness(18), LastChildFill = true };
        var heading = new TextBlock
        {
            Text = $"Найдено групп в файле: {imported.Count} (новых: {newCount}, уже в базе: {existingCount})",
            Margin = new Thickness(0, 0, 0, 12),
            TextWrapping = TextWrapping.Wrap
        };
        DockPanel.SetDock(heading, Dock.Top);
        panel.Children.Add(heading);

        var buttons = new StackPanel
        {
            Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
            Margin = new Thickness(0, 12, 0, 0)
        };
        var cancel = new Button { Content = "Отмена", IsCancel = true, Margin = new Thickness(0, 0, 8, 0) };
        var save = new Button { Content = "Импортировать", IsDefault = true };
        buttons.Children.Add(cancel);
        buttons.Children.Add(save);
        DockPanel.SetDock(buttons, Dock.Bottom);
        panel.Children.Add(buttons);

        CheckBox? overwriteBox = null;
        if (existingCount > 0)
        {
            overwriteBox = new CheckBox
            {
                Content = $"Обновить состав уже существующих групп ({existingCount})",
                IsChecked = false,
                Margin = new Thickness(0, 10, 0, 0)
            };
            DockPanel.SetDock(overwriteBox, Dock.Bottom);
            panel.Children.Add(overwriteBox);
        }

        var items = imported.Select(g =>
        {
            string status = existingSet.Contains(g.Name) ? "уже в базе" : "новая";
            return $"{g.Name} — студентов: {g.Students.Count} ({status})";
        }).ToArray();
        panel.Children.Add(new ListBox { ItemsSource = items });

        var preview = new Window
        {
            Owner = this, Title = "Импорт групп из Word", WindowStartupLocation = WindowStartupLocation.CenterOwner,
            ShowInTaskbar = false, Width = 520, Height = 520, MinWidth = 440, MinHeight = 360,
            FontFamily = FontFamily, FontSize = FontSize, Content = panel
        };
        save.Click += (_, _) => preview.DialogResult = true;
        bool confirmed = preview.ShowDialog() == true;
        updateExisting = overwriteBox?.IsChecked == true;
        return confirmed;
    }

    private void RefreshGroups(string? selected = null)
    {
        selected ??= GroupBox.SelectedItem as string;
        if (groups is null) return;
        var names = groups.List();
        refreshingGroups = true;
        try
        {
            GroupBox.ItemsSource = names;
            GroupBox.SelectedItem = names.FirstOrDefault(name => name.Equals(selected, StringComparison.OrdinalIgnoreCase))
                ?? (names.Count == 1 ? names[0] : null);
        }
        finally
        {
            refreshingGroups = false;
        }
        UpdateSelectedGroup();
    }

    private void OnGroupChanged(object sender, SelectionChangedEventArgs e)
    {
        if (IsLoaded && !refreshingGroups) UpdateSelectedGroup();
    }

    private void UpdateSelectedGroup()
    {
        var group = GroupBox.SelectedItem as string;
        groupHasStudents = false;
        GroupDetails.Text = "";
        try
        {
            int? count = group is null ? null : groups?.Find(group)?.Students.Count;
            groupHasStudents = count > 0;
            GroupDetails.Text = count is int n ? $"Студентов в группе: {n}" : "";
        }
        catch (Exception error)
        {
            ShowError("Не удалось прочитать состав группы.", error);
        }

        UpdateExportButton();
    }

    private void OnSelectAllClick(object sender, RoutedEventArgs e)
    {
        if (updatingSelectAll) return;
        bool check = SelectAllCheck.IsChecked == true;
        updatingSelectAll = true;
        try
        {
            foreach (var row in rows)
            {
                if (row.CanExport)
                    row.Selected = check;
            }
        }
        finally
        {
            updatingSelectAll = false;
        }
        UpdateExportButton();
    }

    private void UpdateExportButton()
    {
        ExportButton.IsEnabled = plan is not null && groupHasStudents
            && rows.Any(row => row.Selected && row.Kind != StatementKind.None);

        if (updatingSelectAll) return;
        updatingSelectAll = true;
        try
        {
            var exportable = rows.Where(row => row.CanExport).ToArray();
            SelectAllCheck.IsEnabled = exportable.Length > 0;
            if (exportable.Length == 0 || exportable.All(row => !row.Selected))
                SelectAllCheck.IsChecked = false;
            else if (exportable.All(row => row.Selected))
                SelectAllCheck.IsChecked = true;
            else
                SelectAllCheck.IsChecked = null;
        }
        finally
        {
            updatingSelectAll = false;
        }
    }

    private void OnExport(object sender, RoutedEventArgs e)
    {
        if (plan is null || groups is null || GroupBox.SelectedItem is not string groupName
            || CourseBox.SelectedItem is not int course || SemesterBox.SelectedItem is not int semester) return;

        string academicYear = AcademicYear.Text.Trim();
        var year = Regex.Match(academicYear, @"^(\d{4})/(\d{4})$");
        if (!year.Success || int.Parse(year.Groups[2].Value) != int.Parse(year.Groups[1].Value) + 1)
        {
            StatusText.Text = "Введите учебный год в формате 2026/2027.";
            AcademicYear.Focus();
            return;
        }

        var selected = rows.Where(row => row.Selected).ToArray();
        if (selected.Length == 0 || selected.Any(row => row.Kind == StatementKind.None))
        {
            StatusText.Text = "Выберите вид ведомости для каждого отмеченного предмета.";
            return;
        }

        bool singleFile = SingleFileCheck.IsChecked == true;
        string? output = null;
        int saved = 0;
        try
        {
            var group = groups.Find(groupName)
                ?? throw new InvalidDataException("Выбранная группа отсутствует в базе.");
            if (group.Students.Count == 0)
                throw new InvalidDataException("Добавьте студентов в выбранную группу.");

            var statements = selected.Select(row =>
                new Statement(group, plan.Specialty, course, semester, academicYear, row.Subject, row.Kind)).ToArray();

            if (singleFile)
            {
                var saveDialog = new SaveFileDialog
                {
                    Title = "Сохранить ведомости в один файл",
                    Filter = "Документ Word (*.docx)|*.docx",
                    FileName = $"Ведомости {FileNamePart(group.Name, 20)} {DateTime.Now:yyyy-MM-dd}.docx"
                };
                if (saveDialog.ShowDialog(this) != true) return;

                using var buffer = new MemoryStream();
                StatementWriter.WriteAll(buffer, statements);
                output = saveDialog.FileName;
                string pending = output + ".tmp";
                File.WriteAllBytes(pending, buffer.ToArray());
                File.Move(pending, output, overwrite: true);
                saved = statements.Length;
                StatusText.Text = $"Готово. Ведомостей в файле: {saved}. {output}";
                MessageBox.Show(this, StatusText.Text, "Ведомости сохранены", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            var dialog = new OpenFolderDialog { Title = "Выберите папку для сохранения ведомостей" };
            if (dialog.ShowDialog(this) != true) return;

            var docs = statements.Select(statement =>
            {
                using var buffer = new MemoryStream();
                StatementWriter.Write(buffer, statement);
                return buffer.ToArray();
            }).ToArray();

            string unique = Guid.NewGuid().ToString("N")[..6];
            output = Path.Combine(dialog.FolderName,
                $"Ведомости {FileNamePart(group.Name, 20)} {DateTime.Now:yyyy-MM-dd HH-mm-ss} {unique}");
            Directory.CreateDirectory(output);
            for (int i = 0; i < selected.Length; i++)
            {
                var row = selected[i];
                string type = row.Kind switch
                {
                    StatementKind.Exam => "Экзамен",
                    StatementKind.ModuleExam => "Экзамен по ПМ",
                    StatementKind.Credit => "Зачёт",
                    StatementKind.GradedCredit => "Дифзачёт",
                    StatementKind.ComplexGradedCredit => "Комплексный дифзачёт",
                    StatementKind.CourseProject => "Курсовой проект",
                    StatementKind.CurrentControl => "ИТК",
                    _ => throw new InvalidOperationException("Не выбран вид ведомости.")
                };
                string file = $"{i + 1:00} {FileNamePart(row.Code, 20)} {FileNamePart(row.Name, 65)} — {type}.docx";
                string path = Path.Combine(output, file);
                string pending = path + ".tmp";
                File.WriteAllBytes(pending, docs[i]);
                File.Move(pending, path);
                saved++;
            }
            StatusText.Text = $"Готово. Документов: {saved}. {output}";
            MessageBox.Show(this, StatusText.Text, "Ведомости сохранены", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception error)
        {
            string message = saved > 0
                ? $"Сохранено документов: {saved} из {selected.Length}.\n{output}"
                : "Не удалось сохранить ведомости.";
            ShowError(message, error);
        }
    }

    private static string FileNamePart(string value, int limit)
    {
        string clean = string.Join(" ", value.Split(Path.GetInvalidFileNameChars(),
            StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));
        return clean[..Math.Min(clean.Length, limit)].TrimEnd(' ', '.');
    }

    private void ShowError(string message, Exception error)
    {
        StatusText.Text = message;
        MessageBox.Show(this, $"{message}\n\n{error.Message}", "Ведомости САСК",
            MessageBoxButton.OK, MessageBoxImage.Error);
    }
}
