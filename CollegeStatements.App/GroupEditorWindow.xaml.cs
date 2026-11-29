using CollegeStatements.Core;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace CollegeStatements.App;

public partial class GroupEditorWindow : Window
{
    private readonly GroupStore store;
    private readonly string? initialGroup;
    private StudentGroup? original;
    private List<string> students = [];
    private bool creatingGroup;
    private bool changingSelection;

    public GroupEditorWindow(GroupStore store, string? selectedGroup)
    {
        this.store = store;
        initialGroup = selectedGroup;
        InitializeComponent();
    }

    public string? SelectedGroupName => original?.Name;

    private bool HasChanges => original is null
        ? creatingGroup && (!string.IsNullOrWhiteSpace(GroupNameBox.Text) || students.Count > 0)
        : GroupNameBox.Text != original.Name || !students.SequenceEqual(original.Students, StringComparer.Ordinal);

    private void OnLoaded(object sender, RoutedEventArgs e)
    {
        try
        {
            ReloadGroups(initialGroup);
        }
        catch (Exception error)
        {
            ShowError("Не удалось открыть список групп.", error);
        }
    }

    private void ReloadGroups(string? preferred)
    {
        string? next = RefreshGroupList(preferred, selectFirst: true);
        LoadDraft(next is null ? null : store.Find(next));
    }

    private string? RefreshGroupList(string? preferred, bool selectFirst)
    {
        var names = store.List();
        string? next = names.Contains(preferred) ? preferred : selectFirst ? names.FirstOrDefault() : null;

        changingSelection = true;
        try
        {
            GroupList.ItemsSource = names;
            GroupList.SelectedItem = next;
        }
        finally
        {
            changingSelection = false;
        }

        return next;
    }

    private void LoadDraft(StudentGroup? group, bool creating = false)
    {
        original = group;
        creatingGroup = creating;
        GroupNameBox.Text = group?.Name ?? "";
        SetStudents(group?.Students ?? []);
        StatusText.Text = group is null && !creating ? "Создайте группу или импортируйте её из Word." : "";
        UpdateState();
    }

    private void OnGroupSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (changingSelection || GroupList.SelectedItem is not string name) return;

        if (!ConfirmDraft())
        {
            SelectGroupInList(original?.Name);
            return;
        }

        try
        {
            SelectGroupInList(name);
            LoadDraft(store.Find(name));
        }
        catch (Exception error)
        {
            SelectGroupInList(original?.Name);
            ShowError("Не удалось прочитать группу.", error);
        }
    }

    private void SelectGroupInList(string? name)
    {
        changingSelection = true;
        try
        {
            GroupList.SelectedItem = name;
        }
        finally
        {
            changingSelection = false;
        }
    }

    private void OnCreateGroup(object sender, RoutedEventArgs e)
    {
        if (!ConfirmDraft()) return;

        SelectGroupInList(null);
        LoadDraft(null, creating: true);
        GroupNameBox.Focus();
    }

    private void OnGroupNameChanged(object sender, TextChangedEventArgs e)
    {
        if (IsLoaded) UpdateState();
    }

    private void OnStudentSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (IsLoaded) UpdateState();
    }

    private void OnStudentDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (e.OriginalSource is DependencyObject source &&
            ItemsControl.ContainerFromElement(RosterList, source) is ListBoxItem)
            EditStudent();
    }

    private void OnAddStudent(object sender, RoutedEventArgs e)
    {
        string? name = PromptStudentName("Добавление студента", "");
        if (name is null) return;

        students.Add(name);
        SetStudents(students, name);
    }

    private void OnEditStudent(object sender, RoutedEventArgs e) => EditStudent();

    private void EditStudent()
    {
        int index = RosterList.SelectedIndex;
        if (index < 0) return;

        string? name = PromptStudentName("Изменение ФИО", students[index]);
        if (name is null) return;

        students[index] = name;
        SetStudents(students, name);
    }

    private void OnRemoveStudent(object sender, RoutedEventArgs e)
    {
        int index = RosterList.SelectedIndex;
        if (index < 0) return;

        students.RemoveAt(index);
        SetStudents(students);
    }

    private void SetStudents(IEnumerable<string> names, string? selected = null)
    {
        students = StudentNames.Sort(names).ToList();
        RosterList.ItemsSource = students.ToArray();
        RosterList.SelectedIndex = selected is null ? -1 : students.IndexOf(selected);
        if (RosterList.SelectedItem is string visible) RosterList.ScrollIntoView(visible);
        RosterLabel.Content = $"Студенты ({students.Count})";
        UpdateState();
    }

    private string? PromptStudentName(string title, string name)
    {
        var input = new TextBox { Text = name, Margin = new Thickness(0, 0, 0, 12) };
        var save = new Button { Content = "Готово", IsDefault = true, IsEnabled = !string.IsNullOrWhiteSpace(name) };
        var cancel = new Button { Content = "Отмена", IsCancel = true, Margin = new Thickness(0, 0, 8, 0) };
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        buttons.Children.Add(cancel);
        buttons.Children.Add(save);

        var content = new StackPanel { Margin = new Thickness(16) };
        content.Children.Add(new Label { Content = "ФИО студента", Target = input, Padding = new Thickness(0, 0, 0, 6) });
        content.Children.Add(input);
        content.Children.Add(buttons);

        var dialog = new Window
        {
            Owner = this, Title = title, WindowStartupLocation = WindowStartupLocation.CenterOwner,
            ShowInTaskbar = false, ResizeMode = ResizeMode.NoResize, Width = 465,
            SizeToContent = SizeToContent.Height, FontFamily = FontFamily, FontSize = FontSize, Content = content
        };
        dialog.Loaded += (_, _) => { input.Focus(); input.SelectAll(); };
        input.TextChanged += (_, _) => save.IsEnabled = !string.IsNullOrWhiteSpace(input.Text);
        save.Click += (_, _) => dialog.DialogResult = true;
        return dialog.ShowDialog() == true ? input.Text.Trim() : null;
    }

    private void OnSave(object sender, RoutedEventArgs e) => TrySave();

    private bool TrySave()
    {
        if (!HasChanges) return true;

        StudentGroup saved;
        try
        {
            var draft = new StudentGroup(GroupNameBox.Text, students);
            var (result, group) = store.Save(draft, original);
            if (group is null)
            {
                StatusText.Text = result == GroupSaveResult.NameInUse
                    ? "Группа с таким названием уже существует."
                    : "Группа уже изменена в другом окне. Откройте её заново перед сохранением.";
                if (result == GroupSaveResult.NameInUse) GroupNameBox.Focus();
                return false;
            }
            saved = group;
        }
        catch (Exception error)
        {
            ShowError("Не удалось сохранить группу.", error);
            return false;
        }

        LoadDraft(saved);
        try
        {
            RefreshGroupList(saved.Name, selectFirst: false);
            StatusText.Text = $"Группа {saved.Name} сохранена.";
        }
        catch (Exception error)
        {
            ShowError($"Группа {saved.Name} сохранена. Не удалось обновить список групп.", error);
        }
        return true;
    }

    private bool ConfirmDraft()
    {
        if (!HasChanges) return true;

        return MessageBox.Show(this, "Сохранить изменения в группе?", "Несохранённые изменения",
            MessageBoxButton.YesNoCancel, MessageBoxImage.Question, MessageBoxResult.Cancel) switch
        {
            MessageBoxResult.Yes => TrySave(),
            MessageBoxResult.No => true,
            _ => false
        };
    }

    private void OnDeleteGroup(object sender, RoutedEventArgs e)
    {
        if (original is not StudentGroup target) return;

        string message = $"Удалить группу «{target.Name}»?\n\nСтудентов в базе: {target.Students.Count}.\n"
            + "Список группы будет удалён из базы.";
        if (HasChanges) message += "\nНесохранённые правки будут потеряны.";

        if (MessageBox.Show(this, message, "Удаление группы", MessageBoxButton.YesNo,
            MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes)
            return;

        try
        {
            if (!store.TryDelete(target))
            {
                StatusText.Text = "Группа уже изменилась. Откройте её заново перед удалением.";
                return;
            }
        }
        catch (Exception error)
        {
            ShowError("Не удалось удалить группу.", error);
            return;
        }

        SelectGroupInList(null);
        LoadDraft(null);
        try
        {
            ReloadGroups(null);
            StatusText.Text = $"Группа {target.Name} удалена.";
        }
        catch (Exception error)
        {
            ShowError($"Группа {target.Name} удалена. Не удалось обновить список групп.", error);
        }
    }

    private void UpdateState()
    {
        EditorPanel.IsEnabled = original is not null || creatingGroup;
        DeleteGroupButton.IsEnabled = original is not null;
        EditStudentButton.IsEnabled = RosterList.SelectedIndex >= 0;
        RemoveStudentButton.IsEnabled = EditStudentButton.IsEnabled;
        SaveButton.IsEnabled = HasChanges;
    }

    private void OnClosing(object? sender, CancelEventArgs e) => e.Cancel = !ConfirmDraft();

    private void OnClose(object sender, RoutedEventArgs e) => Close();

    private void ShowError(string message, Exception error)
    {
        StatusText.Text = message;
        MessageBox.Show(this, $"{message}\n\n{error.Message}", Title, MessageBoxButton.OK, MessageBoxImage.Error);
    }
}
