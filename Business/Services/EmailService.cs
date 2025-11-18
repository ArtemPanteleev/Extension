using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ProjectAddIn_Vega_v._1.Business.Models;
using ProjectAddIn_Vega_v._1.Integration;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace ProjectAddIn_Vega_v._1.Business.Services
{
    /// <summary>
    /// Реализация сервиса для работы с email
    /// </summary>
    public class EmailService : IEmailService
    {
        private readonly IOutlookService _outlookService;

        public EmailService()
        {
            _outlookService = new OutlookService();
        }

        public void SendReportByEmail(ReportData reportData, string reportFilePath, List<string> recipients)
        {
            if (reportData == null)
            {
                throw new ArgumentNullException(nameof(reportData));
            }

            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей не может быть пустым");
            }

            try
            {
                var subject = PrepareEmailSubject("Отчет", reportData.NumKHR);
                var body = PrepareEmailBody(reportData, "Отчет");

                _outlookService.SendReportEmail(subject, body, recipients, reportFilePath);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка отправки отчета по email: {ex.Message}", ex);
            }
        }

        public void SendChangeNotification(List<TaskData> changedTasks, List<string> recipients)
        {
            if (changedTasks == null || changedTasks.Count == 0)
            {
                throw new ArgumentException("Список измененных задач не может быть пустым");
            }

            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей не может быть пустым");
            }

            try
            {
                var subject = "Уведомление об изменениях в проекте";
                var body = PrepareChangeNotificationBody(changedTasks);

                _outlookService.SendReportEmail(subject, body, recipients);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка отправки уведомления об изменениях: {ex.Message}", ex);
            }
        }

        public void SendNewTasksNotification(List<TaskData> newTasks, List<string> recipients)
        {
            if (newTasks == null || newTasks.Count == 0)
            {
                throw new ArgumentException("Список новых задач не может быть пустым");
            }

            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей не может быть пустым");
            }

            try
            {
                var subject = "Уведомление о новых задачах";
                var body = PrepareNewTasksNotificationBody(newTasks);

                _outlookService.SendReportEmail(subject, body, recipients);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка отправки уведомления о новых задачах: {ex.Message}", ex);
            }
        }

        public void CreateOutlookTask(TaskData task, string assigneeEmail)
        {
            try
            {
                var subject = $"Задача: {task.TaskName}";
                var body = GenerateTaskBody(task);
                var dueDate = task.End ?? DateTime.Today.AddDays(7);

                _outlookService.CreateAndSaveTask(subject, body, dueDate, assigneeEmail);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка создания задачи в Outlook: {ex.Message}", ex);
            }
        }

        public List<string> ParseEmailAddresses(string emailString)
        {
            var emails = new List<string>();
            
            if (string.IsNullOrEmpty(emailString))
            {
                System.Diagnostics.Debug.WriteLine("ParseEmailAddresses: emailString is null or empty");
                return emails;
            }

            System.Diagnostics.Debug.WriteLine($"ParseEmailAddresses: Input string: '{emailString}'");

            // Разделяем по запятой и точке с запятой
            var emailParts = emailString.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
            
            System.Diagnostics.Debug.WriteLine($"ParseEmailAddresses: Found {emailParts.Length} parts after splitting");
            
            foreach (var part in emailParts)
            {
                var trimmedEmail = part.Trim();
                System.Diagnostics.Debug.WriteLine($"ParseEmailAddresses: Processing part: '{trimmedEmail}'");
                
                if (IsValidEmail(trimmedEmail))
                {
                    System.Diagnostics.Debug.WriteLine($"ParseEmailAddresses: Valid email found: '{trimmedEmail}'");
                    emails.Add(trimmedEmail);
                }
                else
                {
                    System.Diagnostics.Debug.WriteLine($"ParseEmailAddresses: Invalid email: '{trimmedEmail}'");
                }
            }

            var result = emails.Distinct().ToList();
            System.Diagnostics.Debug.WriteLine($"ParseEmailAddresses: Final result count: {result.Count}");
            return result;
        }

        public bool ValidateEmailAddress(string email)
        {
            if (string.IsNullOrEmpty(email))
            {
                return false;
            }

            try
            {
                var emailPattern = @"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$";
                return Regex.IsMatch(email, emailPattern);
            }
            catch
            {
                return false;
            }
        }

        public string PrepareEmailSubject(string reportType, string numKHR)
        {
            return $"{reportType} №{numKHR} от {DateTime.Today:dd.MM.yyyy}";
        }

        public string PrepareEmailBody(ReportData reportData, string reportType)
        {
            var body = new System.Text.StringBuilder();
            
            body.AppendLine($"Уважаемые коллеги!");
            body.AppendLine();
            body.AppendLine($"Направляем {reportType.ToLower()} №{reportData.NumKHR} от {reportData.ReportDate:dd.MM.yyyy}.");
            body.AppendLine();
            body.AppendLine($"Номер заказа: {reportData.NumOrder}");
            body.AppendLine($"Ответственный: {reportData.Responsible}");
            body.AppendLine($"Отдел: {reportData.Otdel}");
            body.AppendLine($"Базовый план: {reportData.BasePlan}");
            body.AppendLine($"Количество задач: {reportData.Tasks?.Count ?? 0}");
            body.AppendLine();
            body.AppendLine("С уважением,");
            body.AppendLine("Система управления проектами");

            return body.ToString();
        }

        public void SendReportEmail(ReportData reportData, string reportFilePath, List<string> recipients)
        {
            SendReportByEmail(reportData, reportFilePath, recipients);
        }

        public void SendApprovalEmail(ReportData reportData, string reportFilePath, List<string> recipients)
        {
            if (reportData == null)
            {
                throw new ArgumentNullException(nameof(reportData));
            }

            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей не может быть пустым");
            }

            try
            {
                var subject = PrepareEmailSubject("Запрос на утверждение", reportData.NumKHR);
                var body = PrepareApprovalEmailBody(reportData);

                _outlookService.SendReportEmail(subject, body, recipients, reportFilePath);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка отправки запроса на утверждение: {ex.Message}", ex);
            }
        }

        public void SendTaskNotificationEmail(TaskData task, List<string> recipients)
        {
            if (task == null)
            {
                throw new ArgumentNullException(nameof(task));
            }

            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей не может быть пустым");
            }

            try
            {
                var subject = $"Уведомление о задаче: {task.TaskName}";
                var body = PrepareTaskNotificationBody(task);

                _outlookService.SendReportEmail(subject, body, recipients);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка отправки уведомления о задаче: {ex.Message}", ex);
            }
        }

        public void SendBulkTaskNotifications(List<TaskData> tasks, List<string> recipients)
        {
            if (tasks == null || tasks.Count == 0)
            {
                throw new ArgumentException("Список задач не может быть пустым");
            }

            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей не может быть пустым");
            }

            try
            {
                var subject = "Уведомления о задачах";
                var body = PrepareBulkTaskNotificationBody(tasks);

                _outlookService.SendReportEmail(subject, body, recipients);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка отправки массовых уведомлений: {ex.Message}", ex);
            }
        }

        public bool IsValidEmail(string email)
        {
            return ValidateEmailAddress(email);
        }

        public string PrepareReportEmailBody(ReportData reportData)
        {
            return PrepareEmailBody(reportData, "Отчет");
        }

        public string PrepareApprovalEmailBody(ReportData reportData)
        {
            var body = new System.Text.StringBuilder();
            
            body.AppendLine("Уважаемые коллеги!");
            body.AppendLine();
            body.AppendLine($"Направляем на утверждение отчет №{reportData.NumKHR} от {reportData.ReportDate:dd.MM.yyyy}.");
            body.AppendLine();
            body.AppendLine($"Номер заказа: {reportData.NumOrder}");
            body.AppendLine($"Ответственный: {reportData.Responsible}");
            body.AppendLine($"Отдел: {reportData.Otdel}");
            body.AppendLine($"Базовый план: {reportData.BasePlan}");
            body.AppendLine();
            body.AppendLine("Просим рассмотреть и утвердить представленные материалы.");
            body.AppendLine();
            body.AppendLine("С уважением,");
            body.AppendLine("Система управления проектами");

            return body.ToString();
        }

        public string PrepareTaskNotificationBody(TaskData task)
        {
            var body = new System.Text.StringBuilder();
            
            body.AppendLine("Уважаемые коллеги!");
            body.AppendLine();
            body.AppendLine($"Уведомляем о новой задаче:");
            body.AppendLine();
            body.AppendLine($"Название: {task.TaskName}");
            body.AppendLine($"WBS: {task.WBS}");
            body.AppendLine($"Начало: {task.Start:dd.MM.yyyy}");
            body.AppendLine($"Окончание: {task.End:dd.MM.yyyy}");
            body.AppendLine($"Ответственный: {task.Responsible}");
            body.AppendLine();
            body.AppendLine("С уважением,");
            body.AppendLine("Система управления проектами");

            return body.ToString();
        }

        public string PrepareBulkTaskNotificationBody(List<TaskData> tasks)
        {
            var body = new System.Text.StringBuilder();
            
            body.AppendLine("Уважаемые коллеги!");
            body.AppendLine();
            body.AppendLine($"Уведомляем о {tasks.Count} новых задачах:");
            body.AppendLine();

            foreach (var task in tasks)
            {
                body.AppendLine($"- {task.TaskName} (WBS: {task.WBS}, Ответственный: {task.Responsible})");
            }

            body.AppendLine();
            body.AppendLine("С уважением,");
            body.AppendLine("Система управления проектами");

            return body.ToString();
        }

        public bool ValidateEmailData(ReportData reportData, List<string> recipients)
        {
            if (reportData == null)
                return false;

            if (recipients == null || recipients.Count == 0)
                return false;

            if (string.IsNullOrEmpty(reportData.NumKHR))
                return false;

            return recipients.All(r => IsValidEmail(r));
        }

        public bool ValidateTaskEmailData(TaskData task, List<string> recipients)
        {
            if (task == null)
                return false;

            if (recipients == null || recipients.Count == 0)
                return false;

            if (string.IsNullOrEmpty(task.TaskName))
                return false;

            return recipients.All(r => IsValidEmail(r));
        }

        public List<string> GetDefaultRecipients()
        {
            return new List<string>
            {
                "project.manager@company.com",
                "team.lead@company.com"
            };
        }

        public void SendTestEmail(string recipient)
        {
            if (string.IsNullOrEmpty(recipient))
            {
                throw new ArgumentException("Email получателя не может быть пустым");
            }

            if (!IsValidEmail(recipient))
            {
                throw new ArgumentException("Некорректный email адрес");
            }

            try
            {
                var subject = "Тестовое письмо";
                var body = "Это тестовое письмо для проверки работы системы отправки email.";

                _outlookService.SendReportEmail(subject, body, new List<string> { recipient });
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка отправки тестового письма: {ex.Message}", ex);
            }
        }

        private string PrepareChangeNotificationBody(List<TaskData> changedTasks)
        {
            var body = new System.Text.StringBuilder();
            
            body.AppendLine("Уважаемые коллеги!");
            body.AppendLine();
            body.AppendLine("Уведомляем об изменениях в проекте:");
            body.AppendLine();

            foreach (var task in changedTasks)
            {
                body.AppendLine($"- {task.TaskName} (WBS: {task.WBS})");
            }

            body.AppendLine();
            body.AppendLine("С уважением,");
            body.AppendLine("Система управления проектами");

            return body.ToString();
        }

        private string PrepareNewTasksNotificationBody(List<TaskData> newTasks)
        {
            var body = new System.Text.StringBuilder();
            
            body.AppendLine("Уважаемые коллеги!");
            body.AppendLine();
            body.AppendLine("Уведомляем о новых задачах в проекте:");
            body.AppendLine();

            foreach (var task in newTasks)
            {
                body.AppendLine($"- {task.TaskName} (WBS: {task.WBS}, Ответственный: {task.Responsible})");
            }

            body.AppendLine();
            body.AppendLine("С уважением,");
            body.AppendLine("Система управления проектами");

            return body.ToString();
        }

        private string GenerateTaskBody(TaskData task)
        {
            var body = new System.Text.StringBuilder();
            
            body.AppendLine($"Задача: {task.TaskName}");
            body.AppendLine($"WBS: {task.WBS}");
            body.AppendLine($"Начало: {task.Start:dd.MM.yyyy}");
            body.AppendLine($"Окончание: {task.End:dd.MM.yyyy}");
            body.AppendLine($"Ответственный: {task.Responsible}");
            body.AppendLine($"Процент выполнения: {task.PercentComplete}%");
            body.AppendLine();
            body.AppendLine("Описание:");
            body.AppendLine(task.Description ?? "Описание отсутствует");

            return body.ToString();
        }

        public bool SendEmail(string to, string subject, string body, string attachmentPath = null)
        {
            try
            {
                // Парсим адреса получателей
                var recipients = ParseEmailAddresses(to);
                if (recipients.Count == 0)
                {
                    throw new ArgumentException("Не найдены корректные email адреса");
                }

                _outlookService.SendReportEmail(subject, body, recipients, attachmentPath);
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка отправки email: {ex.Message}");
                return false;
            }
        }
    }
} 