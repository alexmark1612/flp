using System.Collections.ObjectModel;

namespace DocxGenerator.Models
{
    /// <summary>
    /// Модель данных, содержащая все значения плейсхолдеров и информацию о приложениях.
    /// </summary>
    public class PlaceholderData
    {
        // Основные поля
        public string Number { get; set; } = string.Empty;           // {N}
        public string Subject { get; set; } = string.Empty;          // {PREDMET}
        public string CourseNumber { get; set; } = string.Empty;     // {NK}
        public string Group { get; set; } = string.Empty;            // {GROUP}
        public string FullName { get; set; } = string.Empty;         // {FIO}
        public string Theme { get; set; } = string.Empty;            // {THEME}
        public string Direction { get; set; } = string.Empty;        // {NAPRAVLENIE}
        public string Date { get; set; } = string.Empty;             // {DATE}
        public string Grade { get; set; } = string.Empty;            // {POINT}
        public string Teacher { get; set; } = string.Empty;          // {PREPOD}
        public string Year { get; set; } = string.Empty;             // {YEAR}

        // Приложения (лаб. 2)
        public ObservableCollection<Attachment> Attachments { get; set; } = new();

        /// <summary>
        /// Проверяет, заполнены ли все обязательные поля.
        /// </summary>
        public bool IsValid =>
            !string.IsNullOrWhiteSpace(Number) &&
            !string.IsNullOrWhiteSpace(Subject) &&
            !string.IsNullOrWhiteSpace(CourseNumber) &&
            !string.IsNullOrWhiteSpace(Group) &&
            !string.IsNullOrWhiteSpace(FullName) &&
            !string.IsNullOrWhiteSpace(Theme) &&
            !string.IsNullOrWhiteSpace(Direction) &&
            !string.IsNullOrWhiteSpace(Date) &&
            !string.IsNullOrWhiteSpace(Grade) &&
            !string.IsNullOrWhiteSpace(Teacher) &&
            !string.IsNullOrWhiteSpace(Year);

        /// <summary>
        /// Очищает все поля.
        /// </summary>
        public void Clear()
        {
            Number = string.Empty;
            Subject = string.Empty;
            CourseNumber = string.Empty;
            Group = string.Empty;
            FullName = string.Empty;
            Theme = string.Empty;
            Direction = string.Empty;
            Date = string.Empty;
            Grade = string.Empty;
            Teacher = string.Empty;
            Year = string.Empty;
            Attachments.Clear();
        }

        /// <summary>
        /// Возвращает словарь плейсхолдер -> значение для замены.
        /// </summary>
        public Dictionary<string, string> ToPlaceholderDictionary()
        {
            return new Dictionary<string, string>
            {
                { "{N}", Number },
                { "{PREDMET}", Subject },
                { "{NK}", CourseNumber },
                { "{GROUP}", Group },
                { "{FIO}", FullName },
                { "{THEME}", Theme },
                { "{NAPRAVLENIE}", Direction },
                { "{DATE}", Date },
                { "{POINT}", Grade },
                { "{PREPOD}", Teacher },
                { "{YEAR}", Year }
            };
        }
    }

    /// <summary>
    /// Модель приложения к письму (лаб. 2).
    /// </summary>
    public class Attachment
    {
        public string Title { get; set; } = string.Empty;
        public string Content { get; set; } = string.Empty;
        public int PageCount { get; set; } = 1;
    }
}