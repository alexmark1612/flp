using System.Collections.ObjectModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using DocxGenerator.Models;
using DocxGenerator.Services;
using Microsoft.Win32;

namespace DocxGenerator
{
    /// <summary>
    /// Логика взаимодействия для MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        private readonly PlaceholderData _data;
        private readonly DocumentGenerator _generator;
        private string _templatePath;

        public MainWindow()
        {
            InitializeComponent();

            _data = new PlaceholderData();
            _data.Attachments = new ObservableCollection<Attachment>();

            // Определяем путь к шаблону
            _templatePath = FindTemplatePath();

            if (string.IsNullOrEmpty(_templatePath))
            {
                txtStatus.Text = "Шаблон template.docx не найден!";
                btnGenerate.IsEnabled = false;
            }
            else
            {
                txtStatus.Text = $"Шаблон загружен: {Path.GetFileName(_templatePath)}";
            }

            _generator = new DocumentGenerator(_templatePath);

            // Устанавливаем значения по умолчанию для сохранения
            txtFileName.Text = "письмо";
            txtOutputDirectory.Text = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);

            // Подписываемся на изменения текста для валидации
            SubscribeToTextChanges();

            // Устанавливаем attachmentsList как ItemsSource
            attachmentsList.ItemsSource = _data.Attachments;
        }

        /// <summary>
        /// Ищет файл шаблона template.docx в директории приложения и выше.
        /// </summary>
        private string FindTemplatePath()
        {
            // Проверяем текущую директорию
            string currentDir = Directory.GetCurrentDirectory();
            string templatePath = Path.Combine(currentDir, "template.docx");
            if (File.Exists(templatePath))
                return templatePath;

            // Проверяем директорию с исполняемым файлом
            string exeDir = Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) ?? currentDir;
            templatePath = Path.Combine(exeDir, "template.docx");
            if (File.Exists(templatePath))
                return templatePath;

            // Ищем на уровень выше
            string parentDir = Directory.GetParent(currentDir)?.FullName ?? string.Empty;
            if (!string.IsNullOrEmpty(parentDir))
            {
                templatePath = Path.Combine(parentDir, "template.docx");
                if (File.Exists(templatePath))
                    return templatePath;
            }

            return string.Empty;
        }

        /// <summary>
        /// Подписывается на события изменения текста во всех полях ввода.
        /// </summary>
        private void SubscribeToTextChanges()
        {
            txtNumber.TextChanged += OnFieldChanged;
            txtSubject.TextChanged += OnFieldChanged;
            txtCourseNumber.TextChanged += OnFieldChanged;
            txtGroup.TextChanged += OnFieldChanged;
            txtFullName.TextChanged += OnFieldChanged;
            txtTheme.TextChanged += OnFieldChanged;
            txtDirection.TextChanged += OnFieldChanged;
            txtDate.TextChanged += OnFieldChanged;
            txtGrade.TextChanged += OnFieldChanged;
            txtTeacher.TextChanged += OnFieldChanged;
            txtYear.TextChanged += OnFieldChanged;
            txtFileName.TextChanged += OnFieldChanged;
        }

        /// <summary>
        /// Обработчик изменения любого поля. Обновляет данные.
        /// </summary>
        private void OnFieldChanged(object sender, RoutedEventArgs e)
        {
            UpdateDataFromFields();
        }

        /// <summary>
        /// Обновляет модель данных из полей ввода.
        /// </summary>
        private void UpdateDataFromFields()
        {
            _data.Number = txtNumber.Text;
            _data.Subject = txtSubject.Text;
            _data.CourseNumber = txtCourseNumber.Text;
            _data.Group = txtGroup.Text;
            _data.FullName = txtFullName.Text;
            _data.Theme = txtTheme.Text;
            _data.Direction = txtDirection.Text;
            _data.Date = txtDate.Text;
            _data.Grade = txtGrade.Text;
            _data.Teacher = txtTeacher.Text;
            _data.Year = txtYear.Text;
        }

        /// <summary>
        /// Обновляет состояние кнопки "Сгенерировать".
        /// Кнопка теперь всегда доступна.
        /// </summary>
        private void UpdateGenerateButtonState()
        {
            // Кнопка всегда доступна — валидация происходит при нажатии
        }

        /// <summary>
        /// Обработчик кнопки "Выбрать папку".
        /// </summary>
        private void SelectDirectory_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFolderDialog
            {
                Title = "Выберите директорию для сохранения файла"
            };

            if (dialog.ShowDialog() == true)
            {
                txtOutputDirectory.Text = dialog.FolderName;
            }
        }

        /// <summary>
        /// Обработчик кнопки "Сгенерировать".
        /// </summary>
        private void Generate_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Проверяем заполненность всех плейсхолдеров
                var emptyPlaceholders = GetEmptyPlaceholders();
                if (emptyPlaceholders.Count > 0)
                {
                    string message = "Следующие поля не заполнены:\n\n" +
                                     string.Join("\n", emptyPlaceholders.Select((kv, i) => $"{i + 1}. {kv.Value}")) +
                                     "\n\nПожалуйста, заполните все поля перед генерацией.";

                    MessageBox.Show(
                        message,
                        "Незаполненные поля",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return;
                }

                // Валидация (лаб. 3)
                if (!ValidateFields())
                    return;

                UpdateDataFromFields();

                string outputPath = Path.Combine(txtOutputDirectory.Text, txtFileName.Text + ".docx");

                _generator.Generate(outputPath, _data);

                txtStatus.Text = $"Файл успешно создан: {outputPath}";

                MessageBox.Show(
                    $"Документ успешно создан!\n\nПуть: {outputPath}",
                    "Успех",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                txtStatus.Text = $"Ошибка: {ex.Message}";
                MessageBox.Show(
                    $"Произошла ошибка при генерации документа:\n\n{ex.Message}",
                    "Ошибка",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }

        /// <summary>
        /// Возвращает список незаполненных плейсхолдеров с их русскими названиями.
        /// </summary>
        private List<KeyValuePair<string, string>> GetEmptyPlaceholders()
        {
            var placeholders = new Dictionary<string, string>
            {
                { nameof(txtNumber), "Номер лабораторной работы" },
                { nameof(txtSubject), "Название предмета" },
                { nameof(txtCourseNumber), "Номер курса" },
                { nameof(txtGroup), "Номер группы" },
                { nameof(txtFullName), "ФИО" },
                { nameof(txtTheme), "Тема" },
                { nameof(txtDirection), "Направление подготовки" },
                { nameof(txtDate), "Дата" },
                { nameof(txtGrade), "Оценка" },
                { nameof(txtTeacher), "Преподаватель" },
                { nameof(txtYear), "Год" }
            };

            var emptyFields = new List<KeyValuePair<string, string>>();

            foreach (var field in placeholders)
            {
                string value = field.Key switch
                {
                    nameof(txtNumber) => txtNumber.Text,
                    nameof(txtSubject) => txtSubject.Text,
                    nameof(txtCourseNumber) => txtCourseNumber.Text,
                    nameof(txtGroup) => txtGroup.Text,
                    nameof(txtFullName) => txtFullName.Text,
                    nameof(txtTheme) => txtTheme.Text,
                    nameof(txtDirection) => txtDirection.Text,
                    nameof(txtDate) => txtDate.Text,
                    nameof(txtGrade) => txtGrade.Text,
                    nameof(txtTeacher) => txtTeacher.Text,
                    nameof(txtYear) => txtYear.Text,
                    _ => string.Empty
                };

                if (string.IsNullOrWhiteSpace(value))
                {
                    emptyFields.Add(field);
                }
            }

            return emptyFields;
        }

        /// <summary>
        /// Валидация полей перед генерацией (лаб. 3).
        /// </summary>
        private bool ValidateFields()
        {
            // Проверка темы письма (обязательное поле)
            if (string.IsNullOrWhiteSpace(txtTheme.Text))
            {
                MessageBox.Show(
                    "Поле «Тема» обязательно для заполнения.",
                    "Ошибка валидации",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                txtTheme.Focus();
                return false;
            }

            // Проверка ФИО
            if (string.IsNullOrWhiteSpace(txtFullName.Text))
            {
                MessageBox.Show(
                    "Поле «ФИО» обязательно для заполнения.",
                    "Ошибка валидации",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                txtFullName.Focus();
                return false;
            }

            // Проверка даты
            if (string.IsNullOrWhiteSpace(txtDate.Text))
            {
                MessageBox.Show(
                    "Поле «Дата» обязательно для заполнения.",
                    "Ошибка валидации",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                txtDate.Focus();
                return false;
            }

            // Проверка преподавателя
            if (string.IsNullOrWhiteSpace(txtTeacher.Text))
            {
                MessageBox.Show(
                    "Поле «Преподаватель» обязательно для заполнения.",
                    "Ошибка валидации",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                txtTeacher.Focus();
                return false;
            }

            // Проверка приложений (лаб. 2)
            foreach (var attachment in _data.Attachments)
            {
                if (string.IsNullOrWhiteSpace(attachment.Title))
                {
                    MessageBox.Show(
                        "Заголовок приложения не может быть пустым.",
                        "Ошибка валидации",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return false;
                }
                if (attachment.PageCount < 1)
                {
                    MessageBox.Show(
                        "Количество листов приложения должно быть не менее 1.",
                        "Ошибка валидации",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return false;
                }
            }

            return true;
        }

        /// <summary>
        /// Обработчик кнопки "Очистить".
        /// </summary>
        private void Clear_Click(object sender, RoutedEventArgs e)
        {
            txtNumber.Clear();
            txtSubject.Clear();
            txtCourseNumber.Clear();
            txtGroup.Clear();
            txtFullName.Clear();
            txtTheme.Clear();
            txtDirection.Clear();
            txtDate.Clear();
            txtGrade.Clear();
            txtTeacher.Clear();
            txtYear.Clear();
            txtFileName.Clear();
            txtOutputDirectory.Clear();
            _data.Attachments.Clear();
            txtStatus.Text = "Поля очищены";
            UpdateGenerateButtonState();
        }

        /// <summary>
        /// Обработчик кнопки "Закрыть".
        /// </summary>
        private void Close_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }

        /// <summary>
        /// Обработчик кнопки "Добавить приложение".
        /// </summary>
        private void AddAttachment_Click(object sender, RoutedEventArgs e)
        {
            _data.Attachments.Add(new Attachment());
        }

        /// <summary>
        /// Обработчик кнопки "Удалить приложение".
        /// </summary>
        private void RemoveAttachment_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Attachment attachment)
            {
                _data.Attachments.Remove(attachment);
            }
        }
    }
}