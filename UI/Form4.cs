using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using ProjectAddIn_Vega_v._1.Business.Services;
using ProjectAddIn_Vega_v._1.Integration;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace ProjectAddIn_Vega_v._1
{
    public partial class FormOutlookMessage : Form
    {
        private readonly IEmailService _emailService;

        //===========Обработчик инициализации формы и компонентов формы===========
        public FormOutlookMessage(string MailTo, string MailSubject, string MailAttachments, string MailBody)
        {
            InitializeComponent();
            
            // Отладочная информация
            System.Diagnostics.Debug.WriteLine($"FormOutlookMessage constructor:");
            System.Diagnostics.Debug.WriteLine($"MailTo: '{MailTo}'");
            System.Diagnostics.Debug.WriteLine($"MailSubject: '{MailSubject}'");
            System.Diagnostics.Debug.WriteLine($"MailAttachments: '{MailAttachments}'");
            System.Diagnostics.Debug.WriteLine($"MailBody: '{MailBody}'");
            
            textBoxMailTo.Text = MailTo.Replace(";", "; ");
            textBoxMailSubject.Text = MailSubject;
            textBoxMailAttachment.Text = MailAttachments;
            textBoxBody.Text = MailBody;
            textBoxBody.Select(textBoxBody.Text.Length, 0);

            // Инициализация сервиса
            _emailService = new EmailService();
        }

        //===========Обработчик кнопки "Отправить"===========
        private void buttonMailSent_Click(object sender, EventArgs e)
        {
            try
            {
                // Проверяем, что адреса не пустые
                if (string.IsNullOrEmpty(textBoxMailTo.Text.Trim()))
                {
                    var result1 = MessageBox.Show("Поле 'Кому' пустое!\n\nХотите добавить тестовые адреса?", 
                        "Внимание!", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    if (result1 == DialogResult.Yes)
                    {
                        buttonTestAddress_Click(sender, e);
                    }
                    return;
                }

                // Тестируем парсинг адресов
                var testEmails = _emailService.ParseEmailAddresses(textBoxMailTo.Text);
                if (testEmails.Count == 0)
                {
                    var result2 = MessageBox.Show($"Не найдены корректные email адреса в строке: '{textBoxMailTo.Text}'\n\nХотите добавить тестовые адреса?", 
                        "Внимание!", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    if (result2 == DialogResult.Yes)
                    {
                        buttonTestAddress_Click(sender, e);
                    }
                    return;
                }

                // Показываем информацию о найденных адресах
                var addressInfo = string.Join(", ", testEmails);
                var result3 = MessageBox.Show($"Найдены адреса: {addressInfo}\n\nПродолжить отправку?", "Подтверждение", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (result3 != DialogResult.Yes)
                {
                    return;
                }

                // Используем новый сервис для отправки email
                var success = _emailService.SendEmail(
                    textBoxMailTo.Text.Replace("; ", ";"),
                    textBoxMailSubject.Text,
                    textBoxBody.Text,
                    textBoxMailAttachment.Text
                );

                if (success)
                {
                    DialogResult dialogResult = MessageBox.Show("Сообщение успешно отправлено!", "Отправка сообщения", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                    if (dialogResult == DialogResult.OK)
                    {
                        this.Close();
                    }
                }
                else
                {
                    MessageBox.Show("Сообщение не отправлено", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при отправке сообщения: {ex.Message}\n\nДетали: {ex.StackTrace}", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        //===========Обработчик кнопки "Тестовый адрес"===========
        private void buttonTestAddress_Click(object sender, EventArgs e)
        {
            textBoxMailTo.Text = "test@example.com; admin@company.com; user@domain.com";
            MessageBox.Show("Добавлены тестовые адреса:\n" +
                          "• test@example.com\n" +
                          "• admin@company.com\n" +
                          "• user@domain.com\n\n" +
                          "Замените на реальные адреса перед отправкой.", 
                          "Тестовые адреса", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        //===========Обработчик кнопки "Отмена"===========
        private void buttonCancel_Click(object sender, EventArgs e)
        {
            this.Close();
        }
    }
} 