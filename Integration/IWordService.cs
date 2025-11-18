using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;

namespace ProjectAddIn_Vega_v._1.Integration
{
    /// <summary>
    /// Интерфейс сервиса для работы с Word
    /// </summary>
    public interface IWordService
    {
        /// <summary>
        /// Создать документ на основе шаблона
        /// </summary>
        Document CreateDocumentFromTemplate(string templatePath);
        
        /// <summary>
        /// Заполнить документ данными отчета
        /// </summary>
        void FillReportDocument(Document document, Dictionary<string, string> placeholders);
        
        /// <summary>
        /// Вставить таблицу в документ
        /// </summary>
        Table InsertTable(Document document, int rows, int columns);
        
        /// <summary>
        /// Заполнить таблицу данными
        /// </summary>
        void FillTableData(Table table, List<List<string>> data);
        
        /// <summary>
        /// Сохранить документ
        /// </summary>
        void SaveDocument(Document document, string filePath);
        
        /// <summary>
        /// Закрыть документ
        /// </summary>
        void CloseDocument(Document document);
        
        /// <summary>
        /// Выйти из Word
        /// </summary>
        void QuitWord();
        
        /// <summary>
        /// Найти и заменить текст в документе
        /// </summary>
        void ReplaceTextInDocument(Document document, string findText, string replaceText);
        
        /// <summary>
        /// Вставить текст в документ на определенную позицию
        /// </summary>
        void InsertTextAtPosition(Document document, string text, int position);
        
        /// <summary>
        /// Отформатировать таблицу
        /// </summary>
        void FormatTable(Table table, bool addBorders = true, bool addHeaderFormatting = true);
        
        /// <summary>
        /// Вставить разрыв страницы в документе
        /// </summary>
        void AddPageBreak(Document document);
        
        /// <summary>
        /// Установить свойства документа
        /// </summary>
        void SetDocumentProperties(Document document, string title, string author, string subject);
        
        /// <summary>
        /// Печать документа
        /// </summary>
        void PrintDocument(Document document, string printerName = null);
        
        /// <summary>
        /// Освободить ресурсы
        /// </summary>
        void Dispose();
        
        /// <summary>
        /// Заполнить закладку в документе
        /// </summary>
        void FillBookmark(Document document, string bookmarkName, string text);
        
        /// <summary>
        /// Получить таблицу из закладки
        /// </summary>
        Table GetTableFromBookmark(Document document, string bookmarkName);
    }
} 