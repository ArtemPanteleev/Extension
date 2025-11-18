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
using Word = Microsoft.Office.Interop.Word;
using MSProject = Microsoft.Office.Interop.MSProject;
using System.IO;

namespace ProjectAddIn_Vega_v._1
{
    public partial class FormCurrentTasks : Form
    {
        private readonly IReportService _reportService;
        private readonly IWordService _wordService;
        private readonly IMSProjectService _msProjectService;
        private int count = 0;

        public FormCurrentTasks()
        {
            InitializeComponent();
            
            // Инициализация сервисов
            _reportService = new ReportService();
            _wordService = new WordService();
            _msProjectService = new MSProjectService();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                if (dateTimeStart.Value.Date > dateTimeEnd.Value.Date)
                {
                    MessageBox.Show("Дата начала позже даты завершения!", "Предупреждение", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    return;
                }

                if (comboBox1.SelectedIndex == -1 || comboBox1.SelectedIndex > 10)
                {
                    MessageBox.Show("Выберите утверждёный базовый план для загрузки сроков!", "Предупреждение", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    return;
                }

                if (!checkBoxStart.Checked && !checkBoxGoing.Checked && !checkBoxStop.Checked && !checkBoxEnd.Checked && !checkBoxNoEnd.Checked)
                {
                    MessageBox.Show("Не выбран список", "Предупреждение", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    return;
                }

                toolStripProgressBar1.Value = 0;

                // Создаем документ Word
                var document = _wordService.CreateDocumentFromTemplate("Выписка работ.dotx");
                if (document == null)
                {
                    MessageBox.Show("Не удается создать файл Word, попробуйте снова", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // Заполняем дату в документе
                _wordService.FillBookmark(document, "Дата", $"период с {dateTimeStart.Value.Date:dd.MM.yyyy} по {dateTimeEnd.Value.Date:dd.MM.yyyy}");

                // Получаем таблицу
                var table = _wordService.GetTableFromBookmark(document, "Таблица");
                if (table == null)
                {
                    MessageBox.Show("Не найдена таблица в шаблоне", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // Получаем активный проект
                var project = _msProjectService.GetActiveProject();
                if (project == null)
                {
                    MessageBox.Show("Не найден активный проект", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // Настраиваем заголовки таблицы
                SetupTableHeaders(table, comboBox1.SelectedIndex);

                toolStripProgressBar1.Value = 5;
                count = 2;
                toolLabel.Text = "Формирование документа";

                // Обрабатываем каждый тип задач
                ProcessTaskType(table, checkBoxStart, "С началом в указанном периоде:", 0, 20);
                ProcessTaskType(table, checkBoxGoing, "Выполняемые в указанном периоде:", 1, 40);
                ProcessTaskType(table, checkBoxStop, "С окончанием в указанном периоде:", 2, 60);
                ProcessTaskType(table, checkBoxEnd, "Выполненные:", 3, 80);
                ProcessTaskType(table, checkBoxNoEnd, "Окончившиеся и невыполненные на текущую дату:", 4, 100);

                toolStripProgressBar1.Value = 100;
                toolLabel.Text = "Документ сформирован";

                // Сохраняем документ
                _wordService.SaveDocument(document, "Выписка работ");
                MessageBox.Show("Документ сохранен: Выписка работ", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при создании отчета: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void SetupTableHeaders(Word.Table table, int baselineIndex)
        {
            string index = baselineIndex.ToString();
            if (index != "0")
            {
                table.Cell(1, 8).Range.Text = $"Базовое начало {index}";
                table.Cell(1, 9).Range.Text = $"Базовое окончание {index}";
            }
            else
            {
                table.Cell(1, 8).Range.Text = "Базовое начало ";
                table.Cell(1, 9).Range.Text = "Базовое окончание ";
            }
            table.Cell(1, 8).Range.Font.Bold = 1;
            table.Cell(1, 9).Range.Font.Bold = 1;
        }

        private void ProcessTaskType(Word.Table table, CheckBox checkBox, string headerText, int taskType, int progressValue)
        {
            if (checkBox.Checked)
            {
                table.Rows.Add();
                table.Cell(count, 2).Range.Text = headerText;
                table.Cell(count, 2).Range.Font.Bold = 1;
                count++;

                int startCount = count;
                ProcessTasksByType(table, taskType);

                if (startCount == count)
                {
                    table.Cell(count, 2).Range.Text = $"{headerText} задач нет";
                }
                else
                {
                    table.Rows.Add();
                }
                count++;
            }
            toolStripProgressBar1.Value = progressValue;
        }

        private void ProcessTasksByType(Word.Table table, int taskType)
        {
            var project = _msProjectService.GetActiveProject();
            if (project == null) return;

            var tasks = _reportService.GetTasksByType(project, taskType, dateTimeStart.Value, dateTimeEnd.Value, comboBox1.SelectedIndex);
            
            foreach (var task in tasks)
            {
                table.Rows.Add();
                FillTaskRow(table, count, task);
                count++;
            }
        }

        private void FillTaskRow(Word.Table table, int rowIndex, TaskData task)
        {
            table.Cell(rowIndex, 1).Range.Text = task.WBS ?? "";
            table.Cell(rowIndex, 2).Range.Text = task.TaskName ?? "";
            table.Cell(rowIndex, 3).Range.Text = task.Start?.ToString("dd.MM.yyyy") ?? "";
            table.Cell(rowIndex, 4).Range.Text = task.End?.ToString("dd.MM.yyyy") ?? "";
            table.Cell(rowIndex, 5).Range.Text = task.Work?.ToString() ?? "";
            table.Cell(rowIndex, 6).Range.Text = task.Resources ?? "";
            table.Cell(rowIndex, 7).Range.Text = task.Predecessors ?? "";
            table.Cell(rowIndex, 8).Range.Text = task.BaseStart?.ToString("dd.MM.yyyy") ?? "";
            table.Cell(rowIndex, 9).Range.Text = task.BaseEnd?.ToString("dd.MM.yyyy") ?? "";
        }

        private void FormCurrentTasks_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FormCurrentTasks_VisibleChanged(object sender, EventArgs e)
        {
            if (this.Visible)
            {
                // Разворачиваем окно MS Project
                var project = _msProjectService.GetActiveProject();
                if (project != null)
                {
                    project.Application.WindowState = MSProject.PjWindowState.pjMaximized;
                }
            }
        }
    }
} 