using System;
using System.Collections.Generic;
using ProjectAddIn_Vega_v._1.Business.Models;

namespace ProjectAddIn_Vega_v._1.Business.Services
{
    /// <summary>
    /// Интерфейс сервиса для работы с email
    /// </summary>
    public interface IEmailService
    {
        /// <summary>
        /// Отправить отчет по email
        /// </summary>
        void SendReportByEmail(ReportData reportData, string reportFilePath, List<string> recipients);
        
        /// <summary>
        /// Отправить уведомление об изменениях
        /// </summary>
        void SendChangeNotification(List<TaskData> changedTasks, List<string> recipients);
        
        /// <summary>
        /// Отправить уведомление о новых задачах
        /// </summary>
        void SendNewTasksNotification(List<TaskData> newTasks, List<string> recipients);
        
        /// <summary>
        /// Создать задачу в Outlook
        /// </summary>
        void CreateOutlookTask(TaskData task, string assigneeEmail);
        
        /// <summary>
        /// Получить список email адресов из строки
        /// </summary>
        List<string> ParseEmailAddresses(string emailString);
        
        /// <summary>
        /// Валидировать email адрес
        /// </summary>
        bool ValidateEmailAddress(string email);
        
        /// <summary>
        /// Подготовить тему письма
        /// </summary>
        string PrepareEmailSubject(string reportType, string numKHR);
        
        /// <summary>
        /// Подготовить тело письма
        /// </summary>
        string PrepareEmailBody(ReportData reportData, string reportType);

        void SendReportEmail(ReportData reportData, string reportFilePath, List<string> recipients);
        void SendApprovalEmail(ReportData reportData, string reportFilePath, List<string> recipients);
        void SendTaskNotificationEmail(TaskData task, List<string> recipients);
        void SendBulkTaskNotifications(List<TaskData> tasks, List<string> recipients);
        bool IsValidEmail(string email);
        string PrepareReportEmailBody(ReportData reportData);
        string PrepareApprovalEmailBody(ReportData reportData);
        string PrepareTaskNotificationBody(TaskData task);
        string PrepareBulkTaskNotificationBody(List<TaskData> tasks);
        bool ValidateEmailData(ReportData reportData, List<string> recipients);
        bool ValidateTaskEmailData(TaskData task, List<string> recipients);
        List<string> GetDefaultRecipients();
        void SendTestEmail(string recipient);
        
        /// <summary>
        /// Отправить email
        /// </summary>
        bool SendEmail(string to, string subject, string body, string attachmentPath = null);
    }
} 