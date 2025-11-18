using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Office.Interop.Word;

namespace ProjectAddIn_Vega_v._1.Integration
{
    /// <summary>
    /// Реализация сервиса для работы с Word
    /// </summary>
    public class WordService : IWordService
    {
        private Application _wordApp;

        public WordService()
        {
            try
            {
                _wordApp = new Application();
                _wordApp.Visible = false;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("Не удалось инициализировать Word", ex);
            }
        }

        public Document CreateDocumentFromTemplate(string templatePath)
        {
            if (!File.Exists(templatePath))
            {
                throw new FileNotFoundException($"Шаблон не найден: {templatePath}");
            }

            try
            {
                return _wordApp.Documents.Add(templatePath);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Не удалось создать документ из шаблона: {ex.Message}", ex);
            }
        }

        public void FillReportDocument(Document document, Dictionary<string, string> placeholders)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                foreach (var placeholder in placeholders)
                {
                    ReplaceTextInDocument(document, placeholder.Key, placeholder.Value);
                }
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Не удалось заполнить документ: {ex.Message}", ex);
            }
        }

        public Table InsertTable(Document document, int rows, int columns)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                var range = document.Content;
                var table = document.Tables.Add(range, rows, columns);
                return table;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Не удалось вставить таблицу: {ex.Message}", ex);
            }
        }

        public void FillTableData(Table table, List<List<string>> data)
        {
            if (table == null)
            {
                throw new ArgumentNullException(nameof(table));
            }

            try
            {
                for (int row = 0; row < data.Count && row < table.Rows.Count; row++)
                {
                    for (int col = 0; col < data[row].Count && col < table.Columns.Count; col++)
                    {
                        table.Cell(row + 1, col + 1).Range.Text = data[row][col];
                    }
                }
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Не удалось заполнить таблицу: {ex.Message}", ex);
            }
        }

        public void SaveDocument(Document document, string filePath)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                // Создаем директорию, если она не существует
                var directory = Path.GetDirectoryName(filePath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                document.SaveAs(filePath);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Не удалось сохранить документ: {ex.Message}", ex);
            }
        }

        public void CloseDocument(Document document)
        {
            if (document != null)
            {
                try
                {
                    document.Close(SaveChanges: false);
                }
                catch (Exception ex)
                {
                    // Логируем ошибку, но не прерываем выполнение
                    System.Diagnostics.Debug.WriteLine($"Ошибка закрытия документа: {ex.Message}");
                }
            }
        }

        public void QuitWord()
        {
            if (_wordApp != null)
            {
                try
                {
                    _wordApp.Quit(SaveChanges: false);
                    _wordApp = null;
                }
                catch (Exception ex)
                {
                    // Логируем ошибку, но не прерываем выполнение
                    System.Diagnostics.Debug.WriteLine($"Ошибка закрытия Word: {ex.Message}");
                }
            }
        }

        public void ReplaceTextInDocument(Document document, string findText, string replaceText)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                var range = document.Content;
                range.Find.ClearFormatting();
                range.Find.Text = findText;
                range.Find.Replacement.ClearFormatting();
                range.Find.Replacement.Text = replaceText;
                range.Find.Execute(FindText: findText, ReplaceWith: replaceText, Replace: WdReplace.wdReplaceAll);
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось заменить текст в документе: {ex.Message}", ex);
            }
        }

        public void InsertTextAtPosition(Document document, string text, int position)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                var range = document.Range(position, position);
                range.InsertAfter(text);
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось вставить текст в позицию: {ex.Message}", ex);
            }
        }

        public void FormatTable(Table table, bool addBorders = true, bool addHeaderFormatting = true)
        {
            if (table == null)
            {
                throw new ArgumentNullException(nameof(table));
            }

            try
            {
                if (addBorders)
                {
                    table.Borders.Enable = 1;
                }

                if (addHeaderFormatting && table.Rows.Count > 0)
                {
                    var headerRow = table.Rows[1];
                    headerRow.Range.Font.Bold = 1;
                    headerRow.Range.Font.Size = 12;
                }
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось отформатировать таблицу: {ex.Message}", ex);
            }
        }

        public void AddPageBreak(Document document)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                var range = document.Content;
                range.InsertBreak(Type: WdBreakType.wdPageBreak);
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось добавить разрыв страницы: {ex.Message}", ex);
            }
        }

        public void SetDocumentProperties(Document document, string title, string author, string subject)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                if (!string.IsNullOrEmpty(title))
                    document.CustomDocumentProperties["Title"].Value = title;
                if (!string.IsNullOrEmpty(author))
                    document.CustomDocumentProperties["Author"].Value = author;
                if (!string.IsNullOrEmpty(subject))
                    document.CustomDocumentProperties["Subject"].Value = subject;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось установить свойства документа: {ex.Message}", ex);
            }
        }

        public void PrintDocument(Document document, string printerName = null)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                if (!string.IsNullOrEmpty(printerName))
                {
                    document.PrintOut(Background: false, Copies: 1, Pages: "", PageType: WdPrintOutPages.wdPrintAllPages, 
                        PrintToFile: false, Collate: true, ManualDuplexPrint: false, PrintZoomColumn: 0, 
                        PrintZoomRow: 0, PrintZoomPaperWidth: 0, PrintZoomPaperHeight: 0);
                }
                else
                {
                    document.PrintOut();
                }
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось распечатать документ: {ex.Message}", ex);
            }
        }

        public void Dispose()
        {
            if (_wordApp != null)
            {
                try
                {
                    _wordApp.Quit(SaveChanges: false);
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(_wordApp);
                }
                catch
                {
                    // Игнорируем ошибки при закрытии
                }
                finally
                {
                    _wordApp = null;
                }
            }
        }

        public void FillBookmark(Document document, string bookmarkName, string text)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                if (document.Bookmarks.Exists(bookmarkName))
                {
                    var bookmark = document.Bookmarks[bookmarkName];
                    bookmark.Range.Text = text ?? "";
                }
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось заполнить закладку '{bookmarkName}': {ex.Message}", ex);
            }
        }

        public Table GetTableFromBookmark(Document document, string bookmarkName)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                if (document.Bookmarks.Exists(bookmarkName))
                {
                    var bookmark = document.Bookmarks[bookmarkName];
                    var range = bookmark.Range;
                    
                    // Ищем таблицу в диапазоне закладки
                    foreach (Table table in document.Tables)
                    {
                        if (table.Range.Start <= range.Start && table.Range.End >= range.End)
                        {
                            return table;
                        }
                    }
                }
                
                return null;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось получить таблицу из закладки '{bookmarkName}': {ex.Message}", ex);
            }
        }
    }
} 