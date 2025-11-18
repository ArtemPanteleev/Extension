using System;
using System.Collections.Generic;

namespace ProjectAddIn_Vega_v._1.Integration
{
    /// <summary>
    /// Интерфейс сервиса для работы с Outlook
    /// </summary>
    public interface IOutlookService
    {
        void SendEmail(List<string> recipients, string subject, string body);
        void SendEmailWithAttachment(List<string> recipients, string subject, string body, string attachmentPath);
        void SendEmailWithMultipleAttachments(List<string> recipients, string subject, string body, List<string> attachmentPaths);
        void CreateTask(string subject, string body, DateTime dueDate, List<string> recipients = null);
        void CreateAppointment(string subject, string body, DateTime startDate, DateTime endDate, List<string> recipients = null);
        List<string> GetContacts();
        void SendEmailWithHTMLBody(List<string> recipients, string subject, string htmlBody);
        void SendEmailWithCC(List<string> recipients, List<string> ccRecipients, string subject, string body);
        void QuitOutlook();
        void Dispose();
        
        // Добавляем недостающие методы
        void SendReportEmail(string subject, string body, List<string> recipients, string attachmentPath = null);
        void CreateAndSaveTask(string subject, string body, DateTime dueDate, string assigneeEmail);
    }
} 