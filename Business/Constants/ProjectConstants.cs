namespace ProjectAddIn_Vega_v._1.Business.Constants
{
    /// <summary>
    /// Константы для работы с проектом
    /// </summary>
    public static class ProjectConstants
    {
        /// <summary>
        /// Коды изменений
        /// </summary>
        public static class ChangeCodes
        {
            public const string NewTask = "1";
            public const string DateChange = "2";
            public const string TaskClose = "3";
            public const string PartialClose = "3а";
            public const string ResourceChange = "4";
            public const string WorkChange = "5";
            public const string Other = "6";
        }

        /// <summary>
        /// Названия полей MS Project
        /// </summary>
        public static class MSProjectFields
        {
            public const string WBS = "WBS";
            public const string Name = "Name";
            public const string Start = "Start";
            public const string Finish = "Finish";
            public const string Work = "Work";
            public const string BaselineWork = "BaselineWork";
            public const string Text1 = "Text1";
            public const string Number1 = "Number1";
            public const string CodeIzm = "CodeIzm";
            public const string Predecessors = "Predecessors";
            public const string Successors = "Successors";
            public const string EmailsForReport = "EmailsForReport";
            public const string EmailsContact = "EmailsContact";
        }

        /// <summary>
        /// Названия столбцов в таблице
        /// </summary>
        public static class TableColumns
        {
            public const int WBS = 0;
            public const int TaskName = 1;
            public const int CodeIzm = 2;
            public const int Start = 3;
            public const int End = 4;
            public const int BaseStart = 5;
            public const int BaseEnd = 6;
            public const int EndKHR = 7;
            public const int Predecessors = 8;
            public const int Successors = 9;
            public const int Resources = 10;
            public const int Work = 11;
            public const int BaseWork = 12;
            public const int CurrentFactWork = 13;
            public const int ActualWork = 14;
            public const int CalculatedRemainingWork = 15;
            public const int RemainingWork = 16;
            public const int ApprovedRemainingWork = 17;
            public const int EmailsForReport = 18;
            public const int EmailsContact = 19;
        }

        /// <summary>
        /// Названия отчетов
        /// </summary>
        public static class ReportTypes
        {
            public const string MainReport = "Отчет";
            public const string ApprovalReport = "Отчет об утверждении";
            public const string HistoryReport = "Отчет по истории изменений";
            public const string CurrentTasksReport = "Отчет по текущим задачам";
        }

        /// <summary>
        /// Шаблоны файлов
        /// </summary>
        public static class FileTemplates
        {
            public const string KHRFileExtension = ".khr";
            public const string WordFileExtension = ".docx";
            public const string DefaultTemplatePath = "Templates\\";
        }

        /// <summary>
        /// Email шаблоны
        /// </summary>
        public static class EmailTemplates
        {
            public const string ReportSubject = "{ReportType} №{NumKHR} от {Date}";
            public const string ChangeNotificationSubject = "Уведомление об изменениях в проекте";
            public const string NewTasksNotificationSubject = "Уведомление о новых задачах";
        }

        /// <summary>
        /// Сообщения об ошибках
        /// </summary>
        public static class ErrorMessages
        {
            public const string FileNotFound = "Файл не найден: {0}";
            public const string InvalidFileFormat = "Неверный формат файла";
            public const string ValidationFailed = "Данные не прошли валидацию";
            public const string EmptyRecipients = "Список получателей не может быть пустым";
            public const string EmptyTasks = "Список задач не может быть пустым";
            public const string ProjectNotActive = "Активный проект не найден";
        }

        /// <summary>
        /// Сообщения об успехе
        /// </summary>
        public static class SuccessMessages
        {
            public const string ResourceStringUpdated = "Строки ресурсов для КХР успешно обновлены!";
            public const string WorkCalculated = "Трудозатраты для задач успешно обновлены!";
            public const string ReportCreated = "Отчет успешно создан";
            public const string EmailSent = "Email успешно отправлен";
            public const string TaskCreated = "Задача успешно создана";
        }
    }
} 