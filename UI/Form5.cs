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
using ProjectAddIn_Vega_v._1.Business.Models;
using ProjectAddIn_Vega_v._1.Integration;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace ProjectAddIn_Vega_v._1
{
    public partial class FormHistoryChanges : DataTableForm
    {
        private readonly IReportService _reportService;
        private readonly IMSProjectService _msProjectService;
        protected DataGridView dataGridViewChanges = new System.Windows.Forms.DataGridView();
        
        public FormHistoryChanges()
        {
            InitializeComponent();

            // Инициализация сервисов
            _reportService = new ReportService();
            _msProjectService = new MSProjectService();

            ((System.ComponentModel.ISupportInitialize)(dataGridViewChanges)).BeginInit();

            //
            // dataGridViewTasks
            // 
            dataGridViewChanges.AllowUserToAddRows = false;
            dataGridViewChanges.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            dataGridViewChanges.Location = new System.Drawing.Point(15, 15);
            dataGridViewChanges.Name = "dataGridViewTasks";
            dataGridViewChanges.Size = new System.Drawing.Size(685, 330);
            dataGridViewChanges.TabIndex = 17;
            dataGridViewChanges.TabStop = false;

            //добавили обработчик события CellContentClick для ячейки Link таблицы dataGridViewChanges
            dataGridViewChanges.CellContentClick += new DataGridViewCellEventHandler(dataGridViewChanges_CellContentClick);

            //добавили обработчик события CellPainting для DataGridView для изменения границ (имитации объёдинения ячеек)
            dataGridViewChanges.CellPainting += new DataGridViewCellPaintingEventHandler(dataGridViewChanges_CellPainting);

            //===========Обработчик события CellFormatting для отрисовки новых границ таблицы dataGridViewChanges===========
            dataGridViewChanges.CellFormatting += new DataGridViewCellFormattingEventHandler(dataGridViewChanges_CellFormatting);

            HeaderTableVisibleForChanges(dataGridViewChanges);
                        

            this.Controls.Add(dataGridViewChanges);
            ((System.ComponentModel.ISupportInitialize)(dataGridViewChanges)).EndInit();
        }

        //===========Скрываем форму, если нажимаем на "крестик" закрыть форму===========
        private void FormHistoryChanges_FormClosing(object sender, FormClosingEventArgs e)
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

        protected new void HeaderTableVisibleForChanges(DataGridView dataGridViewChanges)
        {
            dataGridViewChanges.RowHeadersVisible = false; //делаем невидимыми заголовки строк
            dataGridViewChanges.RowsDefaultCellStyle.WrapMode = DataGridViewTriState.True; // разрешаем многострочный режим в ячейках
            dataGridViewChanges.ColumnCount = 4;
            dataGridViewChanges.Columns[0].Name = "СДР";
            dataGridViewChanges.Columns[0].Width = 40;
            dataGridViewChanges.Columns[0].ReadOnly = true;
            dataGridViewChanges.Columns[1].Name = "Название задачи";
            dataGridViewChanges.Columns[1].Width = 400;
            dataGridViewChanges.Columns[1].ReadOnly = true;
            dataGridViewChanges.Columns[2].Name = "Код изм.";
            dataGridViewChanges.Columns[2].Width = 50;
            dataGridViewChanges.Columns[2].ReadOnly = true;
            dataGridViewChanges.Columns[3].Name = "Дата утв. изменений";
            dataGridViewChanges.Columns[3].Width = 80;
            dataGridViewChanges.Columns[3].ReadOnly = true;
            DataGridViewLinkColumn Reports = new DataGridViewLinkColumn();
            //Reports.UseColumnTextForLinkValue = true;
            Reports.Name = "Предложения о внесении изм. №";
            Reports.Width = 110;
            Reports.ReadOnly = true;
            dataGridViewChanges.Columns.Add(Reports);

            DataGridViewColumn Adress = new DataGridViewColumn();

            Adress.Name = "Адрес отчёта";
            Adress.Width = 150;
            Adress.ReadOnly = true;
            Adress.CellTemplate = new DataGridViewTextBoxCell();    //чтобы не было ошибки об отсутствии шаблона ячейки
            Adress.Visible = false;
            
            dataGridViewChanges.Columns.Add(Adress);

            //Закрепляем первый столбез с номером СДР
            dataGridViewChanges.Columns[0].Frozen = true;
            dataGridViewChanges.AutoResizeColumnHeadersHeight(); //подгоняем высоту строки заголовков под содержимое
        }

        //===========Обработчик события Show при первом появлении формы===========
        private void FormHistoryChanges_Shown(object sender, EventArgs e)
        {
            try
            {
                // Получаем активный проект
                var project = _msProjectService.GetActiveProject();
                if (project == null)
                {
                    MessageBox.Show("Не найден активный проект", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // Получаем все задачи из проекта
                var allTasks = new List<TaskData>();
                for (int i = 1; i <= project.Tasks.Count; i++)
                {
                    var task = project.Tasks[i];
                    if (task != null && !task.Summary)
                    {
                        var taskData = new TaskData
                        {
                            WBS = task.OutlineNumber,
                            TaskName = task.Name,
                            CodeIzm = task.GetField(MSProject.PjField.pjTaskText1)?.ToString() ?? "",
                            Start = task.Start,
                            End = task.Finish
                        };
                        allTasks.Add(taskData);
                    }
                }

                // Загружаем историю изменений
                var tasksWithChanges = _reportService.GetHistoryChanges(allTasks);
                
                // Конвертируем в HistoryChangeData
                var historyData = new List<HistoryChangeData>();
                foreach (var task in tasksWithChanges)
                {
                    historyData.Add(new HistoryChangeData
                    {
                        WBS = task.WBS,
                        TaskName = task.TaskName,
                        CodeIzm = task.CodeIzm,
                        ApprovalDate = task.End,
                        ReportNumber = task.CodeIzm,
                        ReportPath = ""
                    });
                }
                
                LoadHistoryToGrid(historyData);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при загрузке истории изменений: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadHistoryToGrid(List<HistoryChangeData> historyData)
        {
            dataGridViewChanges.RowCount = historyData.Count;
            
            for (int i = 0; i < historyData.Count; i++)
            {
                var change = historyData[i];
                dataGridViewChanges[0, i].Value = change.WBS ?? "";
                dataGridViewChanges[1, i].Value = change.TaskName ?? "";
                dataGridViewChanges[2, i].Value = change.CodeIzm ?? "";
                dataGridViewChanges[3, i].Value = change.ApprovalDate?.ToString("dd.MM.yyyy") ?? "";
                dataGridViewChanges[4, i].Value = change.ReportNumber ?? "";
                dataGridViewChanges[5, i].Value = change.ReportPath ?? "";
            }
            
            dataGridViewChanges.AutoResizeRows();
        }

        private void FormHistoryChanges_Activated(object sender, EventArgs e)
        {
            // Разворачиваем окно MS Project
            var project = _msProjectService.GetActiveProject();
            if (project != null)
            {
                project.Application.WindowState = MSProject.PjWindowState.pjMaximized;
            }
        }

        private void dataGridViewChanges_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (IsANonHeaderLinkCell(e))
            {
                try
                {
                    var reportPath = dataGridViewChanges[5, e.RowIndex].Value?.ToString();
                    if (!string.IsNullOrEmpty(reportPath) && System.IO.File.Exists(reportPath))
                    {
                        System.Diagnostics.Process.Start(reportPath);
                    }
                    else
                    {
                        MessageBox.Show("Файл отчёта не найден", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка при открытии файла: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private bool IsANonHeaderLinkCell(DataGridViewCellEventArgs cellEvent)
        {
            return cellEvent.ColumnIndex == 4 && cellEvent.RowIndex != -1;
        }

        private void dataGridViewChanges_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.ColumnIndex == 4 && e.Value != null)
            {
                e.Value = e.Value.ToString();
                e.FormattingApplied = true;
            }
        }

        void dataGridViewChanges_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            if (e.RowIndex < 0) return;

            if (e.ColumnIndex == 1)
            {
                if (IsRepeatedCellValue(e.RowIndex, e.ColumnIndex))
                {
                    e.Paint(e.CellBounds, DataGridViewPaintParts.All & ~DataGridViewPaintParts.Border);
                    e.Handled = true;
                }
            }
        }

        private bool IsRepeatedCellValue(int rowIndex, int colIndex)
        {
            if (rowIndex == 0) return false;
            
            var currentValue = dataGridViewChanges[colIndex, rowIndex].Value?.ToString();
            var previousValue = dataGridViewChanges[colIndex, rowIndex - 1].Value?.ToString();
            
            return currentValue == previousValue;
        }
    }

    // Модель данных для истории изменений
    public class HistoryChangeData
    {
        public string WBS { get; set; }
        public string TaskName { get; set; }
        public string CodeIzm { get; set; }
        public DateTime? ApprovalDate { get; set; }
        public string ReportNumber { get; set; }
        public string ReportPath { get; set; }
    }
} 