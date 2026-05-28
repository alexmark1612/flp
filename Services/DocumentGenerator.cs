using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxGenerator.Models;

namespace DocxGenerator.Services
{
    /// <summary>
    /// Сервис для генерации DOCX-документов из шаблона.
    /// </summary>
    public class DocumentGenerator
    {
        private readonly string _templatePath;

        public DocumentGenerator(string templatePath)
        {
            _templatePath = templatePath;
        }

        /// <summary>
        /// Генерирует документ, заменяя плейсхолдеры в шаблоне и добавляя приложения.
        /// </summary>
        /// <param name="outputPath">Путь к выходному файлу.</param>
        /// <param name="data">Данные для подстановки.</param>
        public void Generate(string outputPath, PlaceholderData data)
        {
            // Копируем шаблон в выходной файл
            File.Copy(_templatePath, outputPath, overwrite: true);

            // Открываем копию на редактирование
            using (var wordDoc = WordprocessingDocument.Open(outputPath, true))
            {
                // Заменяем плейсхолдеры в теле документа
                ReplacePlaceholdersInBody(wordDoc, data);

                // Заменяем плейсхолдеры в колонтитулах, если они есть
                ReplacePlaceholdersInHeadersFooters(wordDoc, data);

                // Добавляем приложения, если они есть (лаб. 2)
                if (data.Attachments.Count > 0)
                {
                    AddAttachments(wordDoc, data);
                }

                wordDoc.Save();
            }
        }

        /// <summary>
        /// Заменяет плейсхолдеры в теле документа.
        /// Плейсхолдер может быть разорван между несколькими <w:t> элементами,
        /// поэтому склеиваем соседние элементы перед заменой.
        /// </summary>
        private void ReplacePlaceholdersInBody(WordprocessingDocument wordDoc, PlaceholderData data)
        {
            var body = wordDoc.MainDocumentPart?.Document?.Body;
            if (body == null) return;

            var placeholders = data.ToPlaceholderDictionary();
            // Используем Descendants, чтобы обработать параграфы внутри таблиц
            ReplaceInParagraphs(body.Descendants<Paragraph>(), placeholders);
        }

        /// <summary>
        /// Заменяет плейсхолдеры в колонтитулах.
        /// </summary>
        private void ReplacePlaceholdersInHeadersFooters(WordprocessingDocument wordDoc, PlaceholderData data)
        {
            var placeholders = data.ToPlaceholderDictionary();

            foreach (var headerPart in wordDoc.MainDocumentPart!.HeaderParts)
            {
                var header = headerPart.Header;
                if (header != null)
                {
                    ReplaceInParagraphs(header.Elements<Paragraph>(), placeholders);
                }
            }

            foreach (var footerPart in wordDoc.MainDocumentPart.FooterParts)
            {
                var footer = footerPart.Footer;
                if (footer != null)
                {
                    ReplaceInParagraphs(footer.Elements<Paragraph>(), placeholders);
                }
            }
        }

        /// <summary>
        /// Заменяет плейсхолдеры в коллекции параграфов.
        /// Склеивает разорванные плейсхолдеры между соседними <w:t> элементами.
        /// </summary>
        private void ReplaceInParagraphs(IEnumerable<Paragraph> paragraphs, Dictionary<string, string> placeholders)
        {
            foreach (var paragraph in paragraphs)
            {
                // Собираем все текстовые элементы параграфа
                var textElements = paragraph.Descendants<Text>().ToList();

                // Склеиваем разорванные плейсхолдеры
                MergeSplitPlaceholders(textElements);

                // Заменяем плейсхолдеры в каждом текстовом элементе
                foreach (var text in textElements)
                {
                    if (text.Text != null)
                    {
                        foreach (var kvp in placeholders)
                        {
                            if (text.Text.Contains(kvp.Key))
                            {
                                text.Text = text.Text.Replace(kvp.Key, kvp.Value);
                            }
                        }
                    }
                }
            }
        }

        /// <summary>
        /// Склеивает разорванные плейсхолдеры между соседними <w:t> элементами.
        /// Например, если текст разбит как "{" "N" "}" между тремя элементами,
        /// они будут объединены в один элемент с текстом "{N}".
        /// </summary>
        private void MergeSplitPlaceholders(List<Text> textElements)
        {
            for (int i = 0; i < textElements.Count - 1; i++)
            {
                var current = textElements[i];

                if (current.Text == null || current.Text == string.Empty) continue;

                // Пропускаем, если нет открывающей скобки — нечего склеивать
                if (!current.Text.Contains('{')) continue;

                // Накапливаем текст, пока не найдём закрывающую '}'
                for (int j = i + 1; j < textElements.Count; j++)
                {
                    var next = textElements[j];
                    if (next.Text == null || next.Text == string.Empty) continue;

                    string combined = current.Text + next.Text;

                    // Проверяем, содержит ли комбинация плейсхолдер {XXX}
                    if (ContainsPlaceholder(combined))
                    {
                        // Полный плейсхолдер собран — объединяем и выходим
                        current.Text = combined;
                        next.Text = string.Empty;
                        break;
                    }

                    // Если в current есть '{' без '}', продолжаем склейку
                    bool currentHasOpenBrace = current.Text.Contains('{') && !current.Text.Contains('}');
                    if (currentHasOpenBrace)
                    {
                        current.Text = combined;
                        next.Text = string.Empty;
                        // Продолжаем внутренний цикл, чтобы склеить со следующим
                    }
                    else
                    {
                        // Нет открывающей скобки без закрывающей — не склеиваем
                        break;
                    }
                }
            }
        }

        /// <summary>
        /// Проверяет, содержит ли строка какой-либо плейсхолдер вида {XXX}.
        /// </summary>
        private bool ContainsPlaceholder(string text)
        {
            // Ищем паттерн {XXX} где X - любой символ кроме }
            int startIdx = text.IndexOf('{');
            int endIdx = text.IndexOf('}');

            return startIdx != -1 && endIdx != -1 && startIdx < endIdx;
        }

        /// <summary>
        /// Добавляет приложения в конец документа (лаб. 2).
        /// </summary>
        private void AddAttachments(WordprocessingDocument wordDoc, PlaceholderData data)
        {
            var body = wordDoc.MainDocumentPart?.Document?.Body;
            if (body == null) return;

            // Добавляем пустую строку перед приложениями
            body.AppendChild(new Paragraph(new Run(new Text(""))));

            // Заголовок "Приложение:" или "Приложения:"
            string attachmentHeader = data.Attachments.Count == 1
                ? "Приложение:"
                : "Приложения:";

            body.AppendChild(CreateParagraph(attachmentHeader, true, false));

            // Добавляем каждое приложение
            for (int i = 0; i < data.Attachments.Count; i++)
            {
                var attachment = data.Attachments[i];
                string number = data.Attachments.Count == 1
                    ? "Приложение"
                    : $"Приложение {i + 1}";

                // Номер приложения (справа)
                body.AppendChild(CreateParagraph(number, false, true));

                // Заголовок приложения (по центру)
                body.AppendChild(CreateParagraph(attachment.Title, true, false, true));

                // Текст приложения
                body.AppendChild(CreateParagraph(attachment.Content, false, false));

                // Количество листов
                string pagesInfo = $"({attachment.PageCount} {(attachment.PageCount == 1 ? "лист" : "листов")})";
                body.AppendChild(CreateParagraph(pagesInfo, false, true));

                // Пустая строка между приложениями
                body.AppendChild(new Paragraph(new Run(new Text(""))));
            }
        }

        /// <summary>
        /// Создаёт параграф с заданным текстом и форматированием.
        /// </summary>
        private Paragraph CreateParagraph(string text, bool bold, bool rightAligned, bool centerAligned = false)
        {
            var paragraph = new Paragraph();
            var run = new Run();
            var runProperties = new RunProperties();

            if (bold)
            {
                runProperties.Append(new Bold());
            }

            // Размер шрифта 14pt
            runProperties.Append(new FontSize { Val = "28" });
            runProperties.Append(new FontSizeComplexScript { Val = "28" });

            run.Append(runProperties);
            run.Append(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
            paragraph.Append(run);

            if (rightAligned)
            {
                paragraph.Append(new ParagraphProperties(
                    new Justification { Val = JustificationValues.Right }));
            }
            else if (centerAligned)
            {
                paragraph.Append(new ParagraphProperties(
                    new Justification { Val = JustificationValues.Center }));
            }

            return paragraph;
        }
    }
}