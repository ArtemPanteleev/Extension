using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Security;
using System.IO;
using ProjectAddIn_Vega_v._1.Business.Services;
using ProjectAddIn_Vega_v._1.Business.Models;
using ProjectAddIn_Vega_v._1.Integration;
using Outlook = Microsoft.Office.Interop.Outlook;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace ProjectAddIn_Vega_v._1
{
    public partial class FormApprovalReport : DataTableForm
    {
        private readonly IProjectDataService _projectDataService;
        private readonly IReportService _reportService;
        private readonly IEmailService _emailService;
        private ReportData _currentReportData;

        //===========Инициализация компонентов на форме при создании===========
        public FormApprovalReport()
        {
            InitializeComponent();
            //Показываем столбец "Ответственные исполнители", т.к. в этой форме dataGridViewTasks шире и увеличиваем ширину столбца "Название работы"
            EmailsContactToolStripMenuItem.Checked = true;
            EmailsContactToolStripMenuItem.CheckState = System.Windows.Forms.CheckState.Checked;

            InitializeComponentDataTableForm();  //Инициализируем компоненты для загрузки задачи
            dataGridViewTasks.Size = new System.Drawing.Size(1095, 455);    //Устанавливаем новые размеры формы
            HeaderTableVisible(dataGridViewTasks);  //Показываем заголовок таблицы
            TableColunmsVisible(dataGridViewTasks); //Скрываем ненужные столбцы в таблице
            dataGridViewTasks.Columns[1].Width = 355; //Увеличиваем ширину столбца "Название работы"

            // Инициализация сервисов
            var msProjectService = new MSProjectService();
            _projectDataService = new ProjectDataService(msProjectService);
            _reportService = new ReportService();
            _emailService = new EmailService();
            _currentReportData = new ReportData();
        }

        //Скрываем форму, если нажимаем на "крестик" закрыть форму
        private void FormApprovalReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            this.Visible = false;
            e.Cancel = true;
            //Приложение MS Project - объявляем и присваиваем значение
            var msProjectService = new MSProjectService();
            var project = msProjectService.GetActiveProject();
            if (project != null)
            {
                // Разворачиваем окно MS Project
                project.Application.WindowState = MSProject.PjWindowState.pjMaximized;
            }
        }

        //===========Обработчик кнопки "Указать файл отчёта"===========
        private void ButtonPathReport_Click(object sender, EventArgs e)
        {
            if (openFileDialogReport.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    TextBoxPathReport.Text = openFileDialogReport.FileName;
                }
                catch (SecurityException ex)
                {
                    MessageBox.Show($"Ошибка доступа.\n\nСообщение об ошибке: {ex.Message}\n\n" + $"Детали:\n\n{ex.StackTrace}");
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка чтения!\n\nСообщение об ошибке: {ex.Message}", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                }
            }
        }

        //========Обработчик кнопки "Открыть файл .khr""===========
        private void buttonOpenFile_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    // Используем новый сервис для загрузки данных
                    _currentReportData = _projectDataService.LoadDataFromKHRFile(openFileDialog.FileName);
                    
                    // Заполняем поля формы
                    TextBoxNumKHR.Text = _currentReportData.NumKHR;
                    // textBoxNumOrder.Text = _currentReportData.NumOrder; // Элемент не существует в Designer
                    // textBoxResponsible.Text = _currentReportData.Responsible; // Элемент не существует в Designer
                    // textBoxOtdel.Text = _currentReportData.Otdel; // Элемент не существует в Designer
                    
                    // Устанавливаем базовый план
                    if (_currentReportData.BasePlan.Contains("Базовый план"))
                    {
                        var planNumber = _currentReportData.BasePlan.Replace("Базовый план", "").Trim();
                        if (string.IsNullOrEmpty(planNumber))
                            comboBoxBasePlanUpdate.SelectedIndex = 0;
                        else if (int.TryParse(planNumber, out int res))
                            comboBoxBasePlanUpdate.SelectedIndex = res;
                    }

                    // Загружаем только задачи с кодами изменений
                    var tasksWithChanges = _currentReportData.Tasks.Where(t => !string.IsNullOrEmpty(t.CodeIzm)).ToList();
                    LoadTasksToGrid(tasksWithChanges);
                    
                    toolStripStatusLabel1.Text = $"Количество задач с изменениями: {tasksWithChanges.Count}";
                    toolStripProgressBar1.Value = 100;
                }
                catch (SecurityException ex)
                {
                    MessageBox.Show($"Ошибка доступа.\n\nСообщение об ошибке: {ex.Message}\n\n" + $"Детали:\n\n{ex.StackTrace}");
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка чтения файла!\n\nСообщение об ошибке: {ex.Message}", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                }
            }
        }

        private void LoadTasksToGrid(List<TaskData> tasks)
        {
            dataGridViewTasks.RowCount = tasks.Count;
            
            for (int i = 0; i < tasks.Count; i++)
            {
                FillGridRow(dataGridViewTasks, i, tasks[i]);
                toolStripProgressBar1.Value = (i + 1) * 100 / tasks.Count;
            }
            
            dataGridViewTasks.AutoResizeRows();
            TableColunmsVisible(dataGridViewTasks);
        }

        private void FillGridRow(DataGridView grid, int rowIndex, TaskData task)
        {
            grid[0, rowIndex].Value = task.WBS;
            grid[1, rowIndex].Value = task.TaskName;
            grid[2, rowIndex].Value = task.CodeIzm;
            grid[3, rowIndex].Value = task.Start?.ToString("dd.MM.yyyy");
            grid[4, rowIndex].Value = task.End?.ToString("dd.MM.yyyy");
            grid[5, rowIndex].Value = task.BaseStart?.ToString("dd.MM.yyyy");
            grid[6, rowIndex].Value = task.BaseEnd?.ToString("dd.MM.yyyy");
            grid[7, rowIndex].Value = task.EndKHR?.ToString("dd.MM.yyyy");
            grid[8, rowIndex].Value = task.Predecessors;
            grid[9, rowIndex].Value = task.Successors;
            grid[10, rowIndex].Value = task.Resources;
            grid[11, rowIndex].Value = task.Work;
            grid[12, rowIndex].Value = task.BaseWork;
            grid[13, rowIndex].Value = task.CurrentFactWork;
            grid[14, rowIndex].Value = task.ActualWork;
            grid[15, rowIndex].Value = task.CalculatedRemainingWork;
            grid[16, rowIndex].Value = task.RemainingWork;
            grid[17, rowIndex].Value = task.ApprovedRemainingWork;
            grid[18, rowIndex].Value = task.EmailsForReport;
            grid[19, rowIndex].Value = task.EmailsContact;
        }

        //===========Обработчик кнопки "Утвердить изменения"===========
        private void buttonUpdateProject_Click(object sender, EventArgs e)
        {
            try
            {
                if (dataGridViewTasks.RowCount == 0)
                {
                    MessageBox.Show("Нет задач для утверждения!", "Внимание", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var result = MessageBox.Show("Вы уверены, что хотите утвердить изменения в проекте?", "Подтверждение", 
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                
                if (result == DialogResult.Yes)
                {
                    toolStripStatusLabel1.Text = "Утверждение изменений...";
                    toolStripProgressBar1.Value = 0;

                    // Обновляем данные из таблицы
                    UpdateReportDataFromForm();

                    // Утверждаем изменения в проекте
                    foreach (var task in _currentReportData.Tasks)
                    {
                        if (!string.IsNullOrEmpty(task.CodeIzm))
                        {
                            _projectDataService.UpdateTask(task);
                        }
                    }

                    // Сохраняем проект
                    var msProjectService = new MSProjectService();
                    msProjectService.SaveProject();

                    toolStripProgressBar1.Value = 100;
                    toolStripStatusLabel1.Text = "Изменения успешно утверждены!";
                    MessageBox.Show("Изменения успешно утверждены в проекте!", "Успех", 
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при утверждении изменений: {ex.Message}", "Ошибка", 
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void UpdateReportDataFromForm()
        {
            System.Diagnostics.Debug.WriteLine("=== UpdateReportDataFromForm ===");
            
            _currentReportData.NumKHR = TextBoxNumKHR.Text;
            _currentReportData.ReportDate = DateTime.Today;
            
            if (comboBoxBasePlanUpdate.SelectedIndex == 0)
                _currentReportData.BasePlan = "Базовый план";
            else
                _currentReportData.BasePlan = $"Базовый план {comboBoxBasePlanUpdate.SelectedIndex}";

            // Получаем индексы нужных колонок по имени
            int colEmailsContact = -1;
            int colResponsible = -1;
            foreach (DataGridViewColumn col in dataGridViewTasks.Columns)
            {
                if (col.HeaderText.Trim().ToLower().Contains("контактное лицо"))
                    colEmailsContact = col.Index;
                if (col.HeaderText.Trim().ToLower().Contains("ответственный исполнитель"))
                    colResponsible = col.Index;
            }
            System.Diagnostics.Debug.WriteLine($"colEmailsContact: {colEmailsContact}, colResponsible: {colResponsible}");

            _currentReportData.Tasks.Clear();
            System.Diagnostics.Debug.WriteLine($"Количество строк в таблице: {dataGridViewTasks.RowCount}");
            System.Diagnostics.Debug.WriteLine($"Количество колонок в таблице: {dataGridViewTasks.ColumnCount}");
            
            for (int i = 0; i < dataGridViewTasks.RowCount; i++)
            {
                string emailsContact = colEmailsContact >= 0 ? dataGridViewTasks[colEmailsContact, i].Value?.ToString() ?? "" : "";
                string responsible = colResponsible >= 0 ? dataGridViewTasks[colResponsible, i].Value?.ToString() ?? "" : "";
                System.Diagnostics.Debug.WriteLine($"--- Строка {i} ---");
                System.Diagnostics.Debug.WriteLine($"EmailsContact: '{emailsContact}' | Responsible: '{responsible}'");
                
                var task = new TaskData
                {
                    WBS = dataGridViewTasks[0, i].Value?.ToString() ?? "",
                    TaskName = dataGridViewTasks[1, i].Value?.ToString() ?? "",
                    CodeIzm = dataGridViewTasks[2, i].Value?.ToString() ?? "",
                    Start = ParseDate(dataGridViewTasks[3, i].Value?.ToString()),
                    End = ParseDate(dataGridViewTasks[4, i].Value?.ToString()),
                    BaseStart = ParseDate(dataGridViewTasks[5, i].Value?.ToString()),
                    BaseEnd = ParseDate(dataGridViewTasks[6, i].Value?.ToString()),
                    EndKHR = ParseDate(dataGridViewTasks[7, i].Value?.ToString()),
                    Predecessors = dataGridViewTasks[8, i].Value?.ToString() ?? "",
                    Successors = dataGridViewTasks[9, i].Value?.ToString() ?? "",
                    Resources = dataGridViewTasks[10, i].Value?.ToString() ?? "",
                    Work = ParseDouble(dataGridViewTasks[11, i].Value?.ToString()),
                    BaseWork = ParseDouble(dataGridViewTasks[12, i].Value?.ToString()),
                    CurrentFactWork = ParseDouble(dataGridViewTasks[13, i].Value?.ToString()),
                    ActualWork = ParseDouble(dataGridViewTasks[14, i].Value?.ToString()),
                    CalculatedRemainingWork = ParseDouble(dataGridViewTasks[15, i].Value?.ToString()),
                    RemainingWork = ParseDouble(dataGridViewTasks[16, i].Value?.ToString()),
                    ApprovedRemainingWork = ParseDouble(dataGridViewTasks[17, i].Value?.ToString()),
                    EmailsForReport = dataGridViewTasks[18, i].Value?.ToString() ?? "",
                    EmailsContact = emailsContact,
                    Responsible = responsible
                };
                _currentReportData.Tasks.Add(task);
            }
        }

        private DateTime? ParseDate(string dateString)
        {
            if (DateTime.TryParse(dateString, out DateTime result))
                return result;
            return null;
        }

        private double? ParseDouble(string valueString)
        {
            if (double.TryParse(valueString, out double result))
                return result;
            return null;
        }

        //===========Обработчик кнопки "Отправить отчёт по почте"===========
        private void buttonSendMail_Click(object sender, EventArgs e)
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("=== НАЧАЛО ОТПРАВКИ ОТЧЕТА ===");
                
                if (string.IsNullOrEmpty(TextBoxPathReport.Text))
                {
                    MessageBox.Show("Укажите путь к файлу отчёта!", "Внимание", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (!File.Exists(TextBoxPathReport.Text))
                {
                    MessageBox.Show("Файл отчёта не найден!", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // Обновляем данные из формы перед отправкой
                UpdateReportDataFromForm();
                
                System.Diagnostics.Debug.WriteLine($"Количество задач в _currentReportData: {_currentReportData.Tasks?.Count ?? 0}");

                // Собираем все email-адреса из колонки "Контактное лицо"
                var allEmails = new List<string>();
                foreach (var task in _currentReportData.Tasks)
                {
                    if (!string.IsNullOrWhiteSpace(task.EmailsContact))
                    {
                        var emails = _emailService.ParseEmailAddresses(task.EmailsContact);
                        allEmails.AddRange(emails);
                    }
                }
                // Убираем дубли и пустые строки
                var uniqueEmails = allEmails
                    .Select(email => email.Trim())
                    .Where(email => !string.IsNullOrEmpty(email))
                    .Distinct()
                    .ToList();
                string recipientsString = string.Join("; ", uniqueEmails);
                System.Diagnostics.Debug.WriteLine($"Final recipients string: '{recipientsString}'");
                
                // Создаем тему письма
                string subject = $"Отчёт по утверждению изменений КХР {_currentReportData.NumKHR}";
                
                // Создаем тело письма
                string body = $"Уважаемые коллеги!\n\n" +
                             $"Во вложении отчёт по утверждению изменений в КХР {_currentReportData.NumKHR}.\n\n" +
                             $"С уважением,\n" +
                             $"Система управления проектами";

                // Открываем форму отправки email (всегда, даже если email-адреса не найдены)
                FormOutlookMessage formOutlookMessage = new FormOutlookMessage(
                    recipientsString, 
                    subject, 
                    TextBoxPathReport.Text, 
                    body
                );
                formOutlookMessage.Show(this);

                MessageBox.Show("Форма отправки email открыта!", "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ОШИБКА: {ex.Message}");
                System.Diagnostics.Debug.WriteLine($"StackTrace: {ex.StackTrace}");
                MessageBox.Show($"Ошибка при отправке отчёта: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        //===========Обработчик кнопки "Создать задачи в Outlook"===========
        private void buttonCreateOutlookTask_Click(object sender, EventArgs e)
        {
            try
            {
                if (dataGridViewTasks.RowCount == 0)
                {
                    MessageBox.Show("Нет задач для создания в Outlook!", "Внимание", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // Открываем форму создания задач в Outlook
                FormCreateOutlookTask formCreateOutlookTask = new FormCreateOutlookTask(
                    dataGridViewTasks, 
                    _currentReportData.NumKHR
                );
                formCreateOutlookTask.Show(this);

                MessageBox.Show("Форма создания задач в Outlook открыта!", "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при создании задач в Outlook: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        //===========Тестовая кнопка для проверки данных===========
        private void buttonTestData_Click(object sender, EventArgs e)
        {
            try
            {
                var message = new System.Text.StringBuilder();
                message.AppendLine($"Количество задач: {_currentReportData.Tasks?.Count ?? 0}");
                message.AppendLine();
                
                if (_currentReportData.Tasks != null)
                {
                    for (int i = 0; i < _currentReportData.Tasks.Count; i++)
                    {
                        var task = _currentReportData.Tasks[i];
                        message.AppendLine($"Задача {i + 1}: {task.TaskName}");
                        message.AppendLine($"  Контактное лицо: '{task.EmailsContact}'");
                        message.AppendLine();
                    }
                }
                
                MessageBox.Show(message.ToString(), "Данные задач", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при проверке данных: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Остальные методы остаются без изменений
        private void FormApprovalReport_KeyUp(object sender, KeyEventArgs e)
        {
            //Свойство KeyPreview формы должно быть true, чтобы все нажатия клавиш при фокусе на элементах формы проходили через форму
            if (e.KeyCode == Keys.Escape)
            {
                this.Visible = false;
            }
        }

        private void FormApprovalReport_VisibleChanged(object sender, EventArgs e)
        {
            if (this.Visible)
            {
                // Приложение MS Project - объявляем и присваиваем значение
                var msProjectService = new MSProjectService();
                var project = msProjectService.GetActiveProject();
                if (project != null)
                {
                    // Разворачиваем окно MS Project
                    project.Application.WindowState = MSProject.PjWindowState.pjMaximized;
                }
            }
        }
    }
} 