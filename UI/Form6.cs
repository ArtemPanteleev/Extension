using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using ProjectAddIn_Vega_v._1.Business.Services;
using ProjectAddIn_Vega_v._1.Business.Models;
using ProjectAddIn_Vega_v._1.Integration;
using MSProject = Microsoft.Office.Interop.MSProject;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace ProjectAddIn_Vega_v._1
{
    public partial class FormCreateOutlookTask : DataTableForm
    {
        private readonly IEmailService _emailService;
        private readonly IMSProjectService _msProjectService;
        protected DataGridView dataGridViewOutlookTasks = new System.Windows.Forms.DataGridView();
        
        public FormCreateOutlookTask(DataGridView dataGridViewTasks, string NumberKHR)
        {
            InitializeComponent();

            // Инициализация сервисов
            _emailService = new EmailService();
            _msProjectService = new MSProjectService();

            ((System.ComponentModel.ISupportInitialize)(dataGridViewOutlookTasks)).BeginInit();

            //
            // dataGridViewOutlookTasks
            // 
            dataGridViewOutlookTasks.AllowUserToAddRows = false;
            dataGridViewOutlookTasks.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            dataGridViewOutlookTasks.Location = new System.Drawing.Point(15, 15);
            dataGridViewOutlookTasks.Name = "dataGridViewOutlookTasks1";
            dataGridViewOutlookTasks.Size = new System.Drawing.Size(1100, 350);
            dataGridViewOutlookTasks.TabIndex = 0;
            dataGridViewOutlookTasks.TabStop = false;

            //добавили обработчик события CellContentClick для ячейки Link таблицы dataGridViewOutlookTasks
            //dataGridViewOutlookTasks.CellContentClick += new DataGridViewCellEventHandler(dataGridViewOutlookTasks_CellContentClick);

            //добавили обработчик события CellPainting для DataGridView для изменения границ (имитации объёдинения ячеек)
            dataGridViewOutlookTasks.CellPainting += new DataGridViewCellPaintingEventHandler(dataGridViewOutlookTasks_CellPainting);

            //===========Обработчик события CellFormatting для отрисовки новых границ таблицы dataGridViewOutlookTasks===========
            dataGridViewOutlookTasks.CellFormatting += new DataGridViewCellFormattingEventHandler(dataGridViewOutlookTasks_CellFormatting);

            //===========Обработчик события CellValueChanged для изменения состояния флажков dataGridViewOutlookTasks===========
            dataGridViewOutlookTasks.CellContentClick += new DataGridViewCellEventHandler(dataGridViewOutlookTasks_CellContentClick);

            HeaderTableVisibleForChanges(dataGridViewOutlookTasks);

            this.Controls.Add(dataGridViewOutlookTasks);
            ((System.ComponentModel.ISupportInitialize)(dataGridViewOutlookTasks)).EndInit();

            InitValueDataGrid(dataGridViewOutlookTasks, dataGridViewTasks);
            TextBoxNumberKHR.Text = NumberKHR;
        }

        //===========Скрываем форму, если нажимаем на "крестик" закрыть форму===========
        private void FormCreateOutlookTask_FormClosing(object sender, FormClosingEventArgs e)
        {
            this.Visible = false;
            e.Cancel = true;
            
            // Разворачиваем окно MS Project
            var project = _msProjectService.GetActiveProject();
            if (project != null)
            {
                project.Application.WindowState = MSProject.PjWindowState.pjMaximized;
            }
        }

        //=========== Функция заполнения и настройки заголовков таблицы ===========
        protected new void HeaderTableVisibleForChanges(DataGridView dataGridViewOutlookTasks)
        {
            dataGridViewOutlookTasks.RowHeadersVisible = false; //делаем невидимыми заголовки строк
            dataGridViewOutlookTasks.RowsDefaultCellStyle.WrapMode = DataGridViewTriState.True; // разрешаем многострочный режим в ячейках
            dataGridViewOutlookTasks.ColumnCount = 1;
            dataGridViewOutlookTasks.Columns[0].Name = "Ответственный исполнитель";
            dataGridViewOutlookTasks.Columns[0].Width = 160;
            dataGridViewOutlookTasks.Columns[0].ReadOnly = true;
            DataGridViewCheckBoxColumn CellCreateTaskContact = new DataGridViewCheckBoxColumn();
            CellCreateTaskContact.Name = "Создать задачи, да/нет";
            CellCreateTaskContact.Width = 70;
            CellCreateTaskContact.ThreeState = false;
            
            dataGridViewOutlookTasks.Columns.Add(CellCreateTaskContact);
            
            dataGridViewOutlookTasks.Columns.Add("WBS","СДР");
            dataGridViewOutlookTasks.Columns[2].Width = 40;
            dataGridViewOutlookTasks.Columns[2].ReadOnly = true;
            dataGridViewOutlookTasks.Columns.Add("TaskName", "Название задачи");
            dataGridViewOutlookTasks.Columns[3].Width = 400;
            dataGridViewOutlookTasks.Columns[3].ReadOnly = true;
            dataGridViewOutlookTasks.Columns.Add("CodeIzm", "Код изм.");
            dataGridViewOutlookTasks.Columns[4].Name = "Код изм.";
            dataGridViewOutlookTasks.Columns[4].Width = 50;
            dataGridViewOutlookTasks.Columns[4].ReadOnly = true;
            DataGridViewCheckBoxColumn CellCreateTask = new DataGridViewCheckBoxColumn();
            CellCreateTask.Name = "Создать задачу, да/нет";
            CellCreateTask.Width = 70;
            CellCreateTask.ThreeState = false;
            dataGridViewOutlookTasks.Columns.Add(CellCreateTask);
            dataGridViewOutlookTasks.Columns.Add("Start", "Утв. начало");
            dataGridViewOutlookTasks.Columns[6].Name = "Утв. начало";
            dataGridViewOutlookTasks.Columns[6].Width = 70;
            dataGridViewOutlookTasks.Columns[6].ReadOnly = true;
            dataGridViewOutlookTasks.Columns.Add("End", "Утв. окончание");
            dataGridViewOutlookTasks.Columns[7].Name = "Утв. окончание";
            dataGridViewOutlookTasks.Columns[7].Width = 70;
            dataGridViewOutlookTasks.Columns[7].ReadOnly = true;
            dataGridViewOutlookTasks.Columns.Add("Resources", "Ресурсы");
            dataGridViewOutlookTasks.Columns[8].Name = "Ресурсы";
            dataGridViewOutlookTasks.Columns[8].Width = 60;
            dataGridViewOutlookTasks.Columns[8].ReadOnly = true;
            dataGridViewOutlookTasks.Columns.Add("ApprovedRemainingWork", "Утв. оставшиеся трудозатраты");
            dataGridViewOutlookTasks.Columns[9].Name = "Утв. оставшиеся трудозатраты";
            dataGridViewOutlookTasks.Columns[9].Width = 90;
            dataGridViewOutlookTasks.Columns[9].ReadOnly = true;

            //Закрепляем первый столбез с именем ответственного исполнителя
            dataGridViewOutlookTasks.Columns[0].Frozen = true;
            dataGridViewOutlookTasks.AutoResizeColumnHeadersHeight(); //подгоняем высоту строки заголовков под содержимое
        }

        //=========== Функция заполнения и настройки тела таблицы таблицы из таблицы формы "Утверждение изменений ===========
        protected new void InitValueDataGrid(DataGridView dataGridViewOutlookTasks, DataGridView dataGridViewTasks)
        {
            int RowNumber;
            dataGridViewOutlookTasks.RowCount = dataGridViewTasks.RowCount;
            
            for (RowNumber = 0; RowNumber < dataGridViewTasks.RowCount; RowNumber++)
            {
                dataGridViewOutlookTasks[ProjectAddIn_Vega_v._1.NameColumnsTask.EmailsContact, RowNumber].Value = dataGridViewTasks[NameColumns.EmailsContact, RowNumber].Value;
                dataGridViewOutlookTasks[ProjectAddIn_Vega_v._1.NameColumnsTask.WBS, RowNumber].Value = dataGridViewTasks[NameColumns.WBS, RowNumber].Value;
                dataGridViewOutlookTasks[ProjectAddIn_Vega_v._1.NameColumnsTask.TaskName, RowNumber].Value = dataGridViewTasks[NameColumns.TaskName, RowNumber].Value;
                dataGridViewOutlookTasks[ProjectAddIn_Vega_v._1.NameColumnsTask.CodeIzm, RowNumber].Value = dataGridViewTasks[NameColumns.CodeIzm, RowNumber].Value;
                dataGridViewOutlookTasks[ProjectAddIn_Vega_v._1.NameColumnsTask.BaseStart, RowNumber].Value = dataGridViewTasks[NameColumns.BaseStart, RowNumber].Value;
                dataGridViewOutlookTasks[ProjectAddIn_Vega_v._1.NameColumnsTask.BaseEnd, RowNumber].Value = dataGridViewTasks[NameColumns.BaseEnd, RowNumber].Value;
                dataGridViewOutlookTasks[ProjectAddIn_Vega_v._1.NameColumnsTask.Resources, RowNumber].Value = dataGridViewTasks[NameColumns.Resources, RowNumber].Value;
                dataGridViewOutlookTasks[ProjectAddIn_Vega_v._1.NameColumnsTask.ApprovedRemainingWork, RowNumber].Value = dataGridViewTasks[NameColumns.ApprovedRemainingWork, RowNumber].Value;
            }
            //Сортируем строки по алфавиту эл. почты ответственных лиц
            dataGridViewOutlookTasks.Sort(dataGridViewOutlookTasks.Columns[0],ListSortDirection.Ascending);

            //Заменяем в строчках с повторами ответственных лиц флажки на пустые текстовые ячейки
            for (RowNumber = 1; RowNumber < dataGridViewOutlookTasks.RowCount; RowNumber++)
            {
                if (IsRepeatedCellValue(RowNumber, 0))
                {
                    dataGridViewOutlookTasks[1, RowNumber].Value = false;
                    dataGridViewOutlookTasks[1, RowNumber] = new DataGridViewTextBoxCell();
                    dataGridViewOutlookTasks[1, RowNumber].Value = "";
                }               
            }
        }

        //===========Обработчик события Show при первом появлении формы===========
        private void FormCreateOutlookTask_Shown(object sender, EventArgs e)
        {
            dataGridViewOutlookTasks.AutoResizeRows();
            TextBoxDaysReminder.Text = "1";
        }

        //===========Функция проверки одинаковых значений в ячейках 1-го и 2-го столбца таблицы dataGridViewChanges по вертикали===========
        private bool IsRepeatedCellValue(int rowIndex, int colIndex)
        {
            if (dataGridViewOutlookTasks.Rows[rowIndex].Cells[0].Value.Equals(dataGridViewOutlookTasks.Rows[rowIndex - 1].Cells[0].Value))
            { return true; }
            else { return false; }
        }

        //===========Обработчик события CellFormating для отрисовки новых границ таблицы dataGridViewOutlookTasks (возникает при каждой отрисовке таблицы)===========
        private void dataGridViewOutlookTasks_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            //Первую строку всегда показывать
            if (e.RowIndex == 0)
                return;

            if (IsRepeatedCellValue(e.RowIndex, e.ColumnIndex) && e.ColumnIndex < 2)
            {
                e.Value = "";
                e.FormattingApplied = true;
            }
        }

        //===========Обработчик события CellPainting для отрисовки новых границ таблицы dataGridViewChanges===========
        void dataGridViewOutlookTasks_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            e.AdvancedBorderStyle.Bottom = DataGridViewAdvancedCellBorderStyle.None;
                      
            //Пропуск заголовкаов, колонок и строк, и первой строки
            if (e.RowIndex < 1)
                return;
            if (IsRepeatedCellValue(e.RowIndex, e.ColumnIndex) && e.ColumnIndex < 2)
            {
                e.Paint(e.CellBounds, DataGridViewPaintParts.All & ~DataGridViewPaintParts.Border);
                e.Handled = true;
            }
        }

        private void dataGridViewOutlookTasks_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            if (e.ColumnIndex == 1) // Флажок "Создать задачи, да/нет"
            {
                bool isChecked = (bool)dataGridViewOutlookTasks[e.ColumnIndex, e.RowIndex].EditedFormattedValue;
                string email = dataGridViewOutlookTasks[0, e.RowIndex].Value?.ToString();

                // Обновляем все задачи для этого email
                for (int i = 0; i < dataGridViewOutlookTasks.RowCount; i++)
                {
                    if (dataGridViewOutlookTasks[0, i].Value?.ToString() == email)
                    {
                        dataGridViewOutlookTasks[5, i].Value = isChecked; // Флажок "Создать задачу, да/нет"
                    }
                }
            }
        }

        //===========Обработчик кнопки "Создать задачи в Outlook"===========
        private void ButtonCreateTasks_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(TextBoxNumberKHR.Text))
                {
                    MessageBox.Show("Не указан номер КХР!", "Предупреждение", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (!int.TryParse(TextBoxDaysReminder.Text, out int daysReminder))
                {
                    MessageBox.Show("Неверное количество дней напоминания!", "Предупреждение", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var tasksToCreate = new List<OutlookTaskData>();

                // Собираем задачи для создания
                for (int i = 0; i < dataGridViewOutlookTasks.RowCount; i++)
                {
                    var createTask = dataGridViewOutlookTasks[5, i].Value as bool?;
                    if (createTask == true)
                    {
                        var task = new OutlookTaskData
                        {
                            Email = dataGridViewOutlookTasks[0, i].Value?.ToString() ?? "",
                            WBS = dataGridViewOutlookTasks[2, i].Value?.ToString() ?? "",
                            TaskName = dataGridViewOutlookTasks[3, i].Value?.ToString() ?? "",
                            CodeIzm = dataGridViewOutlookTasks[4, i].Value?.ToString() ?? "",
                            Start = ParseDate(dataGridViewOutlookTasks[6, i].Value?.ToString()),
                            End = ParseDate(dataGridViewOutlookTasks[7, i].Value?.ToString()),
                            Resources = dataGridViewOutlookTasks[8, i].Value?.ToString() ?? "",
                            ApprovedRemainingWork = ParseDouble(dataGridViewOutlookTasks[9, i].Value?.ToString()),
                            NumberKHR = TextBoxNumberKHR.Text,
                            DaysReminder = daysReminder
                        };
                        tasksToCreate.Add(task);
                    }
                }

                if (tasksToCreate.Count == 0)
                {
                    MessageBox.Show("Не выбраны задачи для создания!", "Предупреждение", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // Создаем задачи в Outlook
                var successCount = 0;
                foreach (var task in tasksToCreate)
                {
                    // Конвертируем OutlookTaskData в TaskData
                    var taskData = new TaskData
                    {
                        WBS = task.WBS,
                        TaskName = task.TaskName,
                        CodeIzm = task.CodeIzm,
                        Start = task.Start,
                        End = task.End,
                        Resources = task.Resources,
                        ApprovedRemainingWork = task.ApprovedRemainingWork
                    };
                    
                    _emailService.CreateOutlookTask(taskData, task.Email);
                    successCount++;
                }

                MessageBox.Show($"Создано задач в Outlook: {successCount} из {tasksToCreate.Count}", "Результат", 
                    MessageBoxButtons.OK, successCount > 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при создании задач: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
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

        private void CheckBoxSelectAll_CheckStateChanged(object sender, EventArgs e)
        {
            bool isChecked = CheckBoxSelectAll.Checked;
            
            for (int i = 0; i < dataGridViewOutlookTasks.RowCount; i++)
            {
                dataGridViewOutlookTasks[5, i].Value = isChecked; // Флажок "Создать задачу, да/нет"
            }
        }
    }

    // Модель данных для задач Outlook
    public class OutlookTaskData
    {
        public string Email { get; set; }
        public string WBS { get; set; }
        public string TaskName { get; set; }
        public string CodeIzm { get; set; }
        public DateTime? Start { get; set; }
        public DateTime? End { get; set; }
        public string Resources { get; set; }
        public double? ApprovedRemainingWork { get; set; }
        public string NumberKHR { get; set; }
        public int DaysReminder { get; set; }
    }
} 