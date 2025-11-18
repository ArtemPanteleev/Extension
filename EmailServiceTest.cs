using System;
using System.Collections.Generic;
using System.Windows.Forms;
using ProjectAddIn_Vega_v._1.Business.Services;

namespace ProjectAddIn_Vega_v._1
{
    /// <summary>
    /// Тестовый класс для проверки работы EmailService
    /// </summary>
    public static class EmailServiceTest
    {
        /// <summary>
        /// Тестирует парсинг email адресов
        /// </summary>
        public static void TestEmailParsing()
        {
            try
            {
                var emailService = new EmailService();
                
                // Тестовые строки
                var testStrings = new[]
                {
                    "test@example.com",
                    "test@example.com; user@domain.com",
                    "test@example.com, user@domain.com",
                    "test@example.com; user@domain.com; admin@company.com",
                    "invalid-email",
                    "test@example.com; invalid-email; user@domain.com",
                    "",
                    null
                };

                foreach (var testString in testStrings)
                {
                    var emails = emailService.ParseEmailAddresses(testString ?? "");
                    var result = string.Join(", ", emails);
                    
                    System.Diagnostics.Debug.WriteLine($"Input: '{testString}' -> Output: [{result}]");
                    
                    MessageBox.Show($"Input: '{testString}'\nOutput: [{result}]\nCount: {emails.Count}", 
                        "Email Parsing Test", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при тестировании: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// Тестирует валидацию email адресов
        /// </summary>
        public static void TestEmailValidation()
        {
            try
            {
                var emailService = new EmailService();
                
                // Тестовые адреса
                var testEmails = new[]
                {
                    "test@example.com",
                    "user@domain.com",
                    "admin@company.org",
                    "invalid-email",
                    "test@",
                    "@domain.com",
                    "test@domain",
                    "",
                    null
                };

                foreach (var email in testEmails)
                {
                    var isValid = emailService.IsValidEmail(email ?? "");
                    System.Diagnostics.Debug.WriteLine($"Email: '{email}' -> Valid: {isValid}");
                    
                    MessageBox.Show($"Email: '{email}'\nValid: {isValid}", 
                        "Email Validation Test", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при тестировании: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// Запускает все тесты
        /// </summary>
        public static void RunAllTests()
        {
            var result = MessageBox.Show("Запустить тест парсинга email адресов?", "Тестирование", 
                MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            
            if (result == DialogResult.Yes)
            {
                TestEmailParsing();
            }

            result = MessageBox.Show("Запустить тест валидации email адресов?", "Тестирование", 
                MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            
            if (result == DialogResult.Yes)
            {
                TestEmailValidation();
            }
        }
    }
} 