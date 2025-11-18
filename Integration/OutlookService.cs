using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Office.Interop.Outlook;
using ProjectAddIn_Vega_v._1.Business.Models;

namespace ProjectAddIn_Vega_v._1.Integration
{
    /// <summary>
    /// Реализация сервиса для работы с Outlook
    /// </summary>
    public class OutlookService : IOutlookService
    {
        private Application _outlookApp;

        public OutlookService()
        {
            try
            {
                _outlookApp = new Application();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось инициализировать Outlook", ex);
            }
        }

        public void SendEmail(List<string> recipients, string subject, string body)
        {
            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей пуст");
            }

            MailItem mailItem = null;
            try
            {
                mailItem = _outlookApp.CreateItem(OlItemType.olMailItem);
                mailItem.Subject = subject ?? "";
                mailItem.Body = body ?? "";

                // Добавляем получателей
                foreach (var recipient in recipients)
                {
                    if (!string.IsNullOrEmpty(recipient))
                    {
                        mailItem.Recipients.Add(recipient);
                    }
                }

                mailItem.Send();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось отправить email: {ex.Message}", ex);
            }
            finally
            {
                if (mailItem != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(mailItem);
                }
            }
        }

        public void SendEmailWithAttachment(List<string> recipients, string subject, string body, string attachmentPath)
        {
            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей пуст");
            }

            if (!File.Exists(attachmentPath))
            {
                throw new FileNotFoundException($"Файл вложения не найден: {attachmentPath}");
            }

            MailItem mailItem = null;
            try
            {
                mailItem = _outlookApp.CreateItem(OlItemType.olMailItem);
                mailItem.Subject = subject ?? "";
                mailItem.Body = body ?? "";

                // Добавляем получателей
                foreach (var recipient in recipients)
                {
                    if (!string.IsNullOrEmpty(recipient))
                    {
                        mailItem.Recipients.Add(recipient);
                    }
                }

                // Добавляем вложение
                mailItem.Attachments.Add(attachmentPath);

                mailItem.Send();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось отправить email с вложением: {ex.Message}", ex);
            }
            finally
            {
                if (mailItem != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(mailItem);
                }
            }
        }

        public void SendEmailWithMultipleAttachments(List<string> recipients, string subject, string body, List<string> attachmentPaths)
        {
            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей пуст");
            }

            if (attachmentPaths != null)
            {
                foreach (var path in attachmentPaths)
                {
                    if (!File.Exists(path))
                    {
                        throw new FileNotFoundException($"Файл вложения не найден: {path}");
                    }
                }
            }

            MailItem mailItem = null;
            try
            {
                mailItem = _outlookApp.CreateItem(OlItemType.olMailItem);
                mailItem.Subject = subject ?? "";
                mailItem.Body = body ?? "";

                // Добавляем получателей
                foreach (var recipient in recipients)
                {
                    if (!string.IsNullOrEmpty(recipient))
                    {
                        mailItem.Recipients.Add(recipient);
                    }
                }

                // Добавляем вложения
                if (attachmentPaths != null)
                {
                    foreach (var path in attachmentPaths)
                    {
                        mailItem.Attachments.Add(path);
                    }
                }

                mailItem.Send();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось отправить email с вложениями: {ex.Message}", ex);
            }
            finally
            {
                if (mailItem != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(mailItem);
                }
            }
        }

        public void CreateTask(string subject, string body, DateTime dueDate, List<string> recipients = null)
        {
            TaskItem taskItem = null;
            try
            {
                taskItem = _outlookApp.CreateItem(OlItemType.olTaskItem);
                taskItem.Subject = subject ?? "";
                taskItem.Body = body ?? "";
                taskItem.DueDate = dueDate;

                // Добавляем получателей, если указаны
                if (recipients != null)
                {
                    foreach (var recipient in recipients)
                    {
                        if (!string.IsNullOrEmpty(recipient))
                        {
                            taskItem.Recipients.Add(recipient);
                        }
                    }
                }

                taskItem.Save();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось создать задачу: {ex.Message}", ex);
            }
            finally
            {
                if (taskItem != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(taskItem);
                }
            }
        }

        public void CreateAppointment(string subject, string body, DateTime startDate, DateTime endDate, List<string> recipients = null)
        {
            AppointmentItem appointmentItem = null;
            try
            {
                appointmentItem = _outlookApp.CreateItem(OlItemType.olAppointmentItem);
                appointmentItem.Subject = subject ?? "";
                appointmentItem.Body = body ?? "";
                appointmentItem.Start = startDate;
                appointmentItem.End = endDate;

                // Добавляем получателей, если указаны
                if (recipients != null)
                {
                    foreach (var recipient in recipients)
                    {
                        if (!string.IsNullOrEmpty(recipient))
                        {
                            appointmentItem.Recipients.Add(recipient);
                        }
                    }
                }

                appointmentItem.Save();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось создать встречу: {ex.Message}", ex);
            }
            finally
            {
                if (appointmentItem != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(appointmentItem);
                }
            }
        }

        public List<string> GetContacts()
        {
            var contacts = new List<string>();
            try
            {
                var namespaceObj = _outlookApp.GetNamespace("MAPI");
                var contactsFolder = namespaceObj.GetDefaultFolder(OlDefaultFolders.olFolderContacts);

                foreach (ContactItem contact in contactsFolder.Items)
                {
                    if (!string.IsNullOrEmpty(contact.Email1Address))
                    {
                        contacts.Add(contact.Email1Address);
                    }
                }
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось получить контакты: {ex.Message}", ex);
            }

            return contacts;
        }

        public void SendEmailWithHTMLBody(List<string> recipients, string subject, string htmlBody)
        {
            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей пуст");
            }

            MailItem mailItem = null;
            try
            {
                mailItem = _outlookApp.CreateItem(OlItemType.olMailItem);
                mailItem.Subject = subject ?? "";
                mailItem.HTMLBody = htmlBody ?? "";

                // Добавляем получателей
                foreach (var recipient in recipients)
                {
                    if (!string.IsNullOrEmpty(recipient))
                    {
                        mailItem.Recipients.Add(recipient);
                    }
                }

                mailItem.Send();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось отправить HTML email: {ex.Message}", ex);
            }
            finally
            {
                if (mailItem != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(mailItem);
                }
            }
        }

        public void SendEmailWithCC(List<string> recipients, List<string> ccRecipients, string subject, string body)
        {
            if (recipients == null || recipients.Count == 0)
            {
                throw new ArgumentException("Список получателей пуст");
            }

            MailItem mailItem = null;
            try
            {
                mailItem = _outlookApp.CreateItem(OlItemType.olMailItem);
                mailItem.Subject = subject ?? "";
                mailItem.Body = body ?? "";

                // Добавляем получателей
                foreach (var recipient in recipients)
                {
                    if (!string.IsNullOrEmpty(recipient))
                    {
                        mailItem.Recipients.Add(recipient);
                    }
                }

                // Добавляем получателей копии
                if (ccRecipients != null)
                {
                    foreach (var ccRecipient in ccRecipients)
                    {
                        if (!string.IsNullOrEmpty(ccRecipient))
                        {
                            var recipient = mailItem.Recipients.Add(ccRecipient);
                            recipient.Type = (int)OlMailRecipientType.olCC;
                        }
                    }
                }

                mailItem.Send();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось отправить email с копией: {ex.Message}", ex);
            }
            finally
            {
                if (mailItem != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(mailItem);
                }
            }
        }

        public void QuitOutlook()
        {
            if (_outlookApp != null)
            {
                try
                {
                    _outlookApp.Quit();
                    _outlookApp = null;
                }
                catch (System.Exception ex)
                {
                    // Логируем ошибку, но не прерываем выполнение
                    System.Diagnostics.Debug.WriteLine($"Ошибка закрытия Outlook: {ex.Message}");
                }
            }
        }

        public void Dispose()
        {
            if (_outlookApp != null)
            {
                try
                {
                    _outlookApp.Quit();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(_outlookApp);
                }
                catch
                {
                    // Игнорируем ошибки при закрытии
                }
                finally
                {
                    _outlookApp = null;
                }
            }
        }

        public void SendReportEmail(string subject, string body, List<string> recipients, string attachmentPath = null)
        {
            try
            {
                var mailItem = _outlookApp.CreateItem(OlItemType.olMailItem);
                mailItem.Subject = subject ?? "";
                mailItem.Body = body ?? "";
                
                foreach (var recipient in recipients)
                {
                    mailItem.Recipients.Add(recipient);
                }
                
                if (!string.IsNullOrEmpty(attachmentPath) && File.Exists(attachmentPath))
                {
                    mailItem.Attachments.Add(attachmentPath);
                }
                
                mailItem.Send();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось отправить email: {ex.Message}", ex);
            }
        }

        public void CreateAndSaveTask(string subject, string body, DateTime dueDate, string assigneeEmail)
        {
            TaskItem taskItem = null;
            try
            {
                taskItem = _outlookApp.CreateItem(OlItemType.olTaskItem);
                taskItem.Subject = subject ?? "";
                taskItem.Body = body ?? "";
                taskItem.DueDate = dueDate;

                // Добавляем исполнителя, если указан
                if (!string.IsNullOrEmpty(assigneeEmail))
                {
                    taskItem.Recipients.Add(assigneeEmail);
                }

                taskItem.Save();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось создать и сохранить задачу: {ex.Message}", ex);
            }
            finally
            {
                if (taskItem != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(taskItem);
                }
            }
        }
    }
} 