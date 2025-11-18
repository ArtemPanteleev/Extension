using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;
using System.Security;
using System.IO;
using Outlook = Microsoft.Office.Interop.Outlook;
using MSProject = Microsoft.Office.Interop.MSProject;
using ProjectAddIn_Vega_v._1.Business.Services;
using ProjectAddIn_Vega_v._1.Business.Models;
using ProjectAddIn_Vega_v._1.Integration;

namespace ProjectAddIn_Vega_v._1
{
    public partial class FormLoadReport : DataTableForm
    {
        private readonly IProjectDataService _projectDataService;
        private readonly IReportService _reportService;
        private ReportData _currentReportData;

        //===========Инициализация компонентов на форме при создании===========
        public FormLoadReport()
        {
            InitializeComponent();
            InitializeComponentDataTableForm();  //Инициализируем компоненты для загрузки задачи
            HeaderTableVisible(dataGridViewTasks);  //Показываем заголовок таблицы
            TableColunmsVisible(dataGridViewTasks); //Скрываем ненужные столбцы в таблице

            // Инициализация сервисов
            var msProjectService = new MSProjectService();
            _projectDataService = new ProjectDataService(msProjectService);
            _reportService = new ReportService();
            _currentReportData = new ReportData();
        }


        //===========Скрываем форму, если нажимаем на "крестик" закрыть форму===========
        private void FormLoadReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            this.Visible = false;
            e.Cancel=true;
        }


        //========Обработчик кнопки "Открыть файл .khr"===========
        private void ButtonOpenFile_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    // Используем новый сервис для загрузки данных
                    _currentReportData = _projectDataService.LoadDataFromKHRFile(openFileDialog.FileName);
                    
                    // Заполняем поля формы
                    textBoxNumKHR.Text = _currentReportData.NumKHR;
                    textBoxNumOrder.Text = _currentReportData.NumOrder;
                    textBoxResponsible.Text = _currentReportData.Responsible;
                    textBoxOtdel.Text = _currentReportData.Otdel;
                    
                    // Устанавливаем базовый план
                    if (_currentReportData.BasePlan.Contains("Базовый план"))
                    {
                        var planNumber = _currentReportData.BasePlan.Replace("Базовый план", "").Trim();
                        if (string.IsNullOrEmpty(planNumber))
                            comboBoxBasePlan.SelectedIndex = 0;
                        else if (int.TryParse(planNumber, out int res))
                            comboBoxBasePlan.SelectedIndex = res;
                    }

                    // Заполняем таблицу
                    LoadTasksToGrid(_currentReportData.Tasks);
                    
                    toolStripStatusLabel1.Text = $"Количество загруженных задач: {_currentReportData.Tasks.Count}";
                    toolStripProgressBar1.Value = 100;
                }
                catch (SecurityException ex)
                {
                    MessageBox.Show($"Ошибка доступа.\n\nСообщение об ошибке: {ex.Message}\n\n" + $"Детали:\n\n{ex.StackTrace}");
                    return;
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка чтения файла!\n\nСообщение об ошибке: {ex.Message}", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    return;
                }
            }
        }

        private void LoadTasksToGrid(List<TaskData> tasks)
        {
            if (checkBoxAddForLoad.Checked)
            {
                // Добавляем к существующим задачам
                int oldRowCount = dataGridViewTasks.RowCount;
                dataGridViewTasks.RowCount = oldRowCount + tasks.Count;
                
                for (int i = 0; i < tasks.Count; i++)
                {
                    FillGridRow(dataGridViewTasks, oldRowCount + i, tasks[i]);
                    toolStripProgressBar1.Value = (i + 1) * 100 / tasks.Count;
                }
            }
            else
            {
                // Заменяем все задачи
                dataGridViewTasks.RowCount = tasks.Count;
                
                for (int i = 0; i < tasks.Count; i++)
                {
                    FillGridRow(dataGridViewTasks, i, tasks[i]);
                    toolStripProgressBar1.Value = (i + 1) * 100 / tasks.Count;
                }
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


        //===========Обработчик кнопки "Сохранить файл .khr"===========
        private void ButtonSaveFile_Click(object sender, EventArgs e)
        {
            if (dataGridViewTasks.RowCount > 0) //записываем если есть строки в таблице
            {
                try
                {
                    // Обновляем данные отчета из формы
                    UpdateReportDataFromForm();
                    
                    // Формируем имя файла
                    string kod = FormingCodesString(dataGridViewTasks);
                    string fileName = $"{DateTime.Today:yyyy.MM.dd} КХР№{textBoxNumKHR.Text} (коды {kod}) {DateTime.Today:MMMM}";
                    
                    SaveFileDialog saveFileDialog = new SaveFileDialog
                    {
                        FileName = fileName,
                        Filter = "Text Files (*.khr)|*.khr"
                    };

                    if (saveFileDialog.ShowDialog() == DialogResult.OK)
                    {
                        _projectDataService.SaveDataToKHRFile(_currentReportData, saveFileDialog.FileName);
                        MessageBox.Show("Файл успешно сохранен!", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка сохранения файла: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {   //записываем только поля, без строк таблицы
                try
                {
                    UpdateReportDataFromForm();
                    
                    string fileName = $"{DateTime.Today:yyyy.MM.dd} КХР№{textBoxNumKHR.Text} (без задач) {DateTime.Today:MMMM}";
                    
                    SaveFileDialog saveFileDialog = new SaveFileDialog
                    {
                        FileName = fileName,
                        Filter = "Text Files (*.khr)|*.khr"
                    };

                    if (saveFileDialog.ShowDialog() == DialogResult.OK)
                    {
                        _projectDataService.SaveDataToKHRFile(_currentReportData, saveFileDialog.FileName);
                        MessageBox.Show("Файл успешно сохранен!", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка сохранения файла: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void UpdateReportDataFromForm()
        {
            _currentReportData.NumKHR = textBoxNumKHR.Text;
            _currentReportData.NumOrder = textBoxNumOrder.Text;
            _currentReportData.Responsible = textBoxResponsible.Text;
            _currentReportData.Otdel = textBoxOtdel.Text;
            _currentReportData.ReportDate = DateTime.Today;
            
            if (comboBoxBasePlan.SelectedIndex == 0)
                _currentReportData.BasePlan = "Базовый план";
            else
                _currentReportData.BasePlan = $"Базовый план {comboBoxBasePlan.SelectedIndex}";

            // Обновляем задачи из таблицы
            _currentReportData.Tasks.Clear();
            for (int i = 0; i < dataGridViewTasks.RowCount; i++)
            {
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
                    EmailsContact = dataGridViewTasks[19, i].Value?.ToString() ?? ""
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

        //===========Функция считывания кодов изм. из таблицы в массив и формирования строки кодов изм.===========
        protected new string FormingCodesString(DataGridView dataGridViewTasks)
        {
            int rownumber = 0; //номер строки с задачами
            int[] index = new int[10];    //Существующие коды изменений в списке задач в таблице
            string kod = "";    //Строка кодов изменений

            //Считываем какие были коды в массив bool[] index
            for (rownumber = 0; rownumber < dataGridViewTasks.RowCount; rownumber++)
            {
                char[] mas = dataGridViewTasks[2, rownumber].Value?.ToString().ToCharArray() ?? new char[0];

                foreach (char h in mas)
                {
                    if (char.IsDigit(h) == true)
                    {
                        index[(int)(h - '0')]++;
                    }

                    if (h == 'а')
                    {
                        index[9]++;
                        index[3]--;
                    }
                }
            }

            //Формируем строку kod с известными кодами в таблице
            for (int k = 0; k < 10; k++)
            {
                if (index[k] > 0)
                {
                    if (k == 9)
                        kod += "3а";
                    else
                    {
                        kod += k.ToString();
                    }
                    kod += ", ";
                }
            }
            kod = kod.TrimEnd(',', ' ');
            return kod;
        }

        //===========Обработчик кнопки "Сформировать документ MS Word===========
        private void ButtonLoadWord_Click(object sender, EventArgs e)
        {
            toolStripProgressBar1.Style = ProgressBarStyle.Marquee; //Меняем стиль ProgressBar1 на "ожидание"
            MessageBox.Show("Добавьте причину изменения, проверьте отчетный период и список согласующих лиц! Нажмите \"OK\" для продолжения.", "Внимание!", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            toolStripStatusLabel1.Text = "Формирование документа MS Word..."; //Отображение информации на StatusStrip
            toolStripProgressBar1.Style = ProgressBarStyle.Blocks; //Меняем стиль ProgressBar1 на "ход по блокам"
            toolStripProgressBar1.Value = 0; //Отображение информации на StatusStrip
            Word._Application application = null;
            Word._Document document = null;

            Object missingObj = System.Reflection.Missing.Value;
            Object trueObj = true;
            Object falseObj = false;

            application = new Word.Application();
            Object templatePathObj;
            //Object templatePathObj = System.Environment.GetEnvironmentVariable("USERPROFILE") + "\\Documents\\Пользовательские шаблоны Office\\Шаблон КХР.dotx";
            //Object templatePathObj = "C:/Users/O10-SMIRNOV/Documents/Настраиваемые шаблоны Office/ШаблонКХР.dotx";


            if (File.Exists(System.Environment.GetEnvironmentVariable("USERPROFILE") + "\\Documents\\Настраиваемые шаблоны Office\\Шаблон КХР.dotx"))
            {
                templatePathObj = System.Environment.GetEnvironmentVariable("USERPROFILE") + "\\Documents\\Настраиваемые шаблоны Office\\Шаблон КХР.dotx";
            }
            else if (File.Exists(System.Environment.GetEnvironmentVariable("USERPROFILE") + "\\Documents\\Пользовательские шаблоны Office\\Шаблон КХР.dotx"))
            {
                templatePathObj = System.Environment.GetEnvironmentVariable("USERPROFILE") + "\\Documents\\Пользовательские шаблоны Office\\Шаблон КХР.dotx";
            }
            else
            {
                MessageBox.Show("Ошибка открытия файла", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                return;
            }


            try
            {
                document = application.Documents.Add(ref templatePathObj, ref missingObj, ref missingObj, ref missingObj);
            }
            catch (Exception)
            {
                //document.Close(ref falseObj, ref missingObj, ref missingObj);
                document = null;
                application = null;
                MessageBox.Show("Ошибка открытия файла", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                //throw error;
                return;
            }
            //application.Visible = true; // перевести документ Word в видимый режим

            Word.WdUnderline wdUnderline = Word.WdUnderline.wdUnderlineSingle;

            /**/

            //Номер КХР
            Object bookmarkNameObj = "КХР";
            Word.Range bookmarkRange = document.Bookmarks.get_Item(ref bookmarkNameObj).Range;
            bookmarkRange.Text = textBoxNumKHR.Text;
            bookmarkRange.Underline = wdUnderline;

            //Подразделение-исполнитель
            bookmarkNameObj = "Исполнитель";
            bookmarkRange = document.Bookmarks.get_Item(ref bookmarkNameObj).Range;
            bookmarkRange.Text = textBoxOtdel.Text;
            bookmarkRange.Underline = wdUnderline;

            //Номер заказа
            bookmarkNameObj = "Заказ";
            bookmarkRange = document.Bookmarks.get_Item(ref bookmarkNameObj).Range;
            bookmarkRange.Text = textBoxNumOrder.Text;
            bookmarkRange.Underline = wdUnderline;

            //ФИО. и номер исполнителя
            bookmarkNameObj = "Ответственный";
            bookmarkRange = document.Bookmarks.get_Item(ref bookmarkNameObj).Range;
            bookmarkRange.Text = textBoxResponsible.Text + ", " + DateTime.Today.ToString("d");
            bookmarkRange.Underline = wdUnderline;

            //Период 
            bookmarkNameObj = "Период";
            bookmarkRange = document.Bookmarks.get_Item(ref bookmarkNameObj).Range;
            bookmarkRange.Text = DateTime.Today.ToString("MMMM yyyy").ToLower();
            bookmarkRange.Underline = wdUnderline;

            //application.Selection.TypeText();

            bookmarkNameObj = "Таблица";
            Word.Table table_khr = document.Bookmarks.get_Item(ref bookmarkNameObj).Range.Tables[1];

            bool factor = false;
            /*
            toolStripProgressBar1.Value = 5; //Отображение информации на StatusStrip
            foreach (char h in dataGridViewTasks[2, 0].Value.ToString().ToCharArray())
            {
                if (char.IsDigit(h) == true && (int)(h - '0') != 3)
                {
                    bookmarkNameObj = "Причины";
                    bookmarkRange = document.Bookmarks.get_Item(ref bookmarkNameObj).Range;
                    bookmarkRange.Text = "(1) в связи с";
                    break;
                }
            }*/

            for (int i = 0; i < dataGridViewTasks.RowCount; i++)
            {
                table_khr.Rows.Add(ref missingObj);

                bool[] index = new bool[10];
                char[] mas = dataGridViewTasks[2, i].Value.ToString().ToCharArray();

                int co = 0;
                foreach (char h in mas)
                {
                    if (char.IsDigit(h) == true)
                    {
                        index[(int)(h - '0')] = true;
                        co++;
                    }

                    if (h == 'а')
                        index[9] = true;
                }

                table_khr.Cell(i + 4, 1).Range.Text = dataGridViewTasks[0, i].Value.ToString();             //Порядковый номер работы

                table_khr.Cell(i + 4, 2).Range.Text = dataGridViewTasks[1, i].Value.ToString();             //Название работы
                table_khr.Cell(i + 4, 2).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;

                table_khr.Cell(i + 4, 3).Range.Text = dataGridViewTasks[10, i].Value.ToString();            //Подразделения исполнители


                string kod = null;
                for (int k = 0; k < 8; k++)
                {
                    if (index[k] == true)
                    {
                        if ((k == 3) && (index[9] == true))
                            kod += "3а";
                        else if ((k == 3))
                            kod += "3";
                        else
                        {
                            kod += k.ToString() + "()";
                        }


                        co--;
                        if (co != 0)
                            kod += ", ";
                    }
                }

                table_khr.Cell(i + 4, 4).Range.Text = kod;

                int subscript = 0;
                kod = table_khr.Cell(i + 4, 4).Range.Text;
                for (int k = 0; k < kod.Length - 1; k++)
                {
                    if (kod[k] == '(')
                        subscript = 1;
                    if (kod[k] == ',' || kod[k] == '\n')
                        subscript = 0;

                    table_khr.Cell(i + 4, 4).Range.Characters[k + 1].Font.Superscript = subscript;
                }

                //table_khr.Cell(i + 4, 4).Range.Text = dataGridViewTasks[2, i].Value.ToString();             //Код изменения

                table_khr.Cell(i + 4, 5).Range.Text = dataGridViewTasks[8, i].Value.ToString();             //Номера смежных работ (предшествующей)
                table_khr.Cell(i + 4, 6).Range.Text = dataGridViewTasks[9, i].Value.ToString();             //Номера смежных работ (последующей)

                table_khr.Cell(i + 4, 7).Range.Font.StrikeThrough = 0;
                table_khr.Cell(i + 4, 8).Range.Font.StrikeThrough = 0;

                //Дата начала и окончания работы 
                if (index[1] == true)
                {
                    table_khr.Cell(i + 4, 7).Range.Text = dataGridViewTasks[3, i].Value.ToString();
                    table_khr.Cell(i + 4, 8).Range.Text = dataGridViewTasks[4, i].Value.ToString();
                    table_khr.Cell(i + 4, 9).Range.Text = dataGridViewTasks[4, i].Value.ToString();

                }
                else if (index[2] == true)
                {
                    table_khr.Cell(i + 4, 7).Range.Text = dataGridViewTasks[5, i].Value.ToString();
                    //for (int k = 1; k <= 10; k++)
                    //    table_khr.Cell(i + 4, 7).Range.Characters[k].Font.StrikeThrough = 0;

                    if (dataGridViewTasks[5, i].Value.ToString() != dataGridViewTasks[3, i].Value.ToString())
                    {
                        table_khr.Cell(i + 4, 7).Range.Text += dataGridViewTasks[3, i].Value.ToString();

                        if (dataGridViewTasks[3, i].Value.ToString() != "-" && dataGridViewTasks[5, i].Value.ToString() != "-")
                        {
                            for (int k = 1; k <= 10; k++)
                                table_khr.Cell(i + 4, 7).Range.Characters[k].Font.StrikeThrough = 1;

                            for (int k = 12; k <= 21; k++)
                                table_khr.Cell(i + 4, 7).Range.Characters[k].Font.StrikeThrough = 0;
                        }
                    }


                    table_khr.Cell(i + 4, 8).Range.Text = dataGridViewTasks[6, i].Value.ToString();
                    //for (int k = 1; k <= 10; k++)
                    //    table_khr.Cell(i + 4, 8).Range.Characters[k].Font.StrikeThrough = 0;

                    if (dataGridViewTasks[6, i].Value.ToString() != dataGridViewTasks[4, i].Value.ToString())
                    {
                        table_khr.Cell(i + 4, 8).Range.Text += dataGridViewTasks[4, i].Value.ToString();

                        if (dataGridViewTasks[4, i].Value.ToString() != "-" && dataGridViewTasks[6, i].Value.ToString() != "-")
                        {
                            for (int k = 1; k <= 10; k++)
                                table_khr.Cell(i + 4, 8).Range.Characters[k].Font.StrikeThrough = 1;

                            for (int k = 12; k <= 21; k++)
                                table_khr.Cell(i + 4, 8).Range.Characters[k].Font.StrikeThrough = 0;

                            table_khr.Cell(i + 4, 8).Range.Characters[22].Font.StrikeThrough = 0;
                        }
                    }
                    table_khr.Cell(i + 4, 9).Range.Text = dataGridViewTasks[7, i].Value.ToString();             //Дата окончания работы на момент утверждения КХР

                }
                else if (index[3] == true && index[9] == false)
                {
                    table_khr.Cell(i + 4, 7).Range.Text = dataGridViewTasks[5, i].Value.ToString() + "/";
                    table_khr.Cell(i + 4, 7).Range.Text += dataGridViewTasks[3, i].Value.ToString();

                    table_khr.Cell(i + 4, 8).Range.Text = dataGridViewTasks[6, i].Value.ToString() + "/";
                    table_khr.Cell(i + 4, 8).Range.Text += dataGridViewTasks[4, i].Value.ToString();
                    table_khr.Cell(i + 4, 9).Range.Text = dataGridViewTasks[7, i].Value.ToString();             //Дата окончания работы на момент утверждения КХР
                }
                else if (index[9] == true)
                {
                    table_khr.Cell(i + 4, 7).Range.Text = dataGridViewTasks[5, i].Value.ToString();
                    table_khr.Cell(i + 4, 8).Range.Text = dataGridViewTasks[6, i].Value.ToString() + "/";
                    table_khr.Cell(i + 4, 9).Range.Text = dataGridViewTasks[7, i].Value.ToString();
                    table_khr.Cell(i + 4, 8).Range.Text += DateTime.Today.ToString("dd.MM.yyyy");                                                                                                  //Дата окончания работы на момент утверждения КХР
                }
                else
                {
                    table_khr.Cell(i + 4, 7).Range.Text = dataGridViewTasks[5, i].Value.ToString();
                    table_khr.Cell(i + 4, 8).Range.Text = dataGridViewTasks[6, i].Value.ToString();
                    table_khr.Cell(i + 4, 9).Range.Text = dataGridViewTasks[7, i].Value.ToString();             //Дата окончания работы на момент утверждения КХР
                }


                table_khr.Cell(i + 4, 10).Range.Font.StrikeThrough = 0;
                if (index[6] == true && index[9] == true)
                {
                    /*
                    table_khr.Cell(i + 4, 10).Range.Text = dataGridViewTasks[17, i].Value.ToString() + "/" + dataGridViewTasks[16, i].Value.ToString();               //Трудозатраты плановые 
                    int strikeThrough = 1;
                    int n = 0;
                    string textTT = table_khr.Cell(i + 4, 10).Range.Text;
                    for (int k = 0; k < textTT.Length - 1; k++)
                    {
                        if (textTT[k] == '/')
                            strikeThrough = 0;

                        table_khr.Cell(i + 4, 10).Range.Characters[k + 1].Font.StrikeThrough = strikeThrough;
                    }
                    table_khr.Cell(i + 4, 10).Range.Characters[textTT.Length - 1].Font.StrikeThrough = 0;

                    table_khr.Cell(i + 4, 11).Range.Text = dataGridViewTasks[13, i].Value.ToString();              //Трудозатраты в отчетном периоде
                    table_khr.Cell(i + 4, 12).Range.Text = dataGridViewTasks[15, i].Value.ToString();              //Трудозатраты остаток
                    */

                    string[] trud = dataGridViewTasks[(int)NameColumns.ApprovedRemainingWork, i].Value.ToString().Split('\n');
                    string[] trud2 = dataGridViewTasks[(int)NameColumns.RemainingWork, i].Value.ToString().Split('\n');

                    int count = 0;
                    bool[] trudIndex = new bool[trud.Count()];

                    for (int j = 0; j < trud.Count(); j++)
                    {
                        if (count == 0)
                        {
                            if (trud[j] != trud2[j])
                            {
                                table_khr.Cell(i + 4, 10).Range.Text = trud[j] + "/" + trud2[j];

                            }
                            else
                            {
                                table_khr.Cell(i + 4, 10).Range.Text = trud[j];
                                trudIndex[j] = true;
                            }
                            count = 1;
                        }
                        else if (trud[j] != trud2[j])
                        {
                            table_khr.Cell(i + 4, 10).Range.Text += trud[j] + "/" + trud2[j];
                        }
                        else
                        {
                            trudIndex[j] = true;
                            table_khr.Cell(i + 4, 10).Range.Text += trud[j];
                        }

                    }

                    int strikeThrough = 1;
                    int n = 0;
                    string textTT = table_khr.Cell(i + 4, 10).Range.Text;
                    for (int k = 0; k < textTT.Length - 1; k++)
                    {
                        if (trudIndex[n] == true)
                            strikeThrough = 0;

                        if (textTT[k] == '/')
                            strikeThrough = 0;

                        if (textTT[k] == '\r')
                        {
                            strikeThrough = 1;
                            n++;
                        }

                        table_khr.Cell(i + 4, 10).Range.Characters[k + 1].Font.StrikeThrough = strikeThrough;
                    }

                    table_khr.Cell(i + 4, 10).Range.Characters[textTT.Length - 1].Font.StrikeThrough = 0;

                    table_khr.Cell(i + 4, 11).Range.Text = dataGridViewTasks[13, i].Value.ToString();              //Трудозатраты в отчетном периоде
                    table_khr.Cell(i + 4, 12).Range.Text = dataGridViewTasks[15, i].Value.ToString();              //Трудозатраты остаток

                }
                else if (index[6] == true)
                {
                    string[] trud = dataGridViewTasks[(int)NameColumns.ApprovedRemainingWork, i].Value.ToString().Split('\n');
                    string[] trud2 = dataGridViewTasks[(int)NameColumns.Work, i].Value.ToString().Split('\n');
                    int count = 0;
                    bool[] trudIndex = new bool[trud.Count()];

                    for (int j = 0; j < trud.Count(); j++)
                    {
                        if (count == 0)
                        {
                            if (trud[j] != trud2[j])
                            {
                                table_khr.Cell(i + 4, 10).Range.Text = trud[j] + "/" + trud2[j];

                            }
                            else
                            {
                                table_khr.Cell(i + 4, 10).Range.Text = trud[j];
                                trudIndex[j] = true;
                            }
                            count = 1;
                        }
                        else if (trud[j] != trud2[j])
                        {
                            table_khr.Cell(i + 4, 10).Range.Text += trud[j] + "/" + trud2[j];
                        }
                        else
                        {
                            trudIndex[j] = true;
                            table_khr.Cell(i + 4, 10).Range.Text += trud[j];
                        }

                    }


                    int strikeThrough = 1;
                    int n = 0;
                    string textTT = table_khr.Cell(i + 4, 10).Range.Text;
                    for (int k = 0; k < textTT.Length - 1; k++)
                    {
                        if (trudIndex[n] == true)
                            strikeThrough = 0;

                        if (textTT[k] == '/')
                            strikeThrough = 0;

                        if (textTT[k] == '\r')
                        {
                            strikeThrough = 1;
                            n++;
                        }

                        table_khr.Cell(i + 4, 10).Range.Characters[k + 1].Font.StrikeThrough = strikeThrough;
                    }

                    table_khr.Cell(i + 4, 10).Range.Characters[textTT.Length - 1].Font.StrikeThrough = 0;
                }
                else if (index[9] == true)
                {
                    table_khr.Cell(i + 4, 10).Range.Text = dataGridViewTasks[16, i].Value.ToString();               //Трудозатраты плановые 
                    table_khr.Cell(i + 4, 11).Range.Text = dataGridViewTasks[13, i].Value.ToString();              //Трудозатраты в отчетном периоде
                    table_khr.Cell(i + 4, 12).Range.Text = dataGridViewTasks[15, i].Value.ToString();              //Трудозатраты остаток
                }
                else if (index[3] == true && index[9] == false)
                {

                    table_khr.Cell(i + 4, 10).Range.Text = dataGridViewTasks[(int)NameColumns.ApprovedRemainingWork, i].Value.ToString();
                    table_khr.Cell(i + 4, 11).Range.Text = dataGridViewTasks[(int)NameColumns.ApprovedRemainingWork, i].Value.ToString();              //Трудозатраты в отчетном периоде
                    table_khr.Cell(i + 4, 12).Range.Text = "0";
                }
                else if (index[1] == true)
                {
                    table_khr.Cell(i + 4, 10).Range.Text = dataGridViewTasks[(int)NameColumns.Work, i].Value.ToString();
                    table_khr.Cell(i + 4, 11).Range.Text = " ";              //Трудозатраты в отчетном периоде
                    table_khr.Cell(i + 4, 12).Range.Text = " ";             //Трудозатраты остаток
                }
                else
                {
                    table_khr.Cell(i + 4, 10).Range.Text = dataGridViewTasks[(int)NameColumns.ApprovedRemainingWork, i].Value.ToString();
                    table_khr.Cell(i + 4, 11).Range.Text = " ";              //Трудозатраты в отчетном периоде
                    table_khr.Cell(i + 4, 12).Range.Text = " ";             //Трудозатраты остаток
                }

                table_khr.Cell(i + 4, 13).Range.Text = " ";              //Примечание

                //Вертикальное выравниваник
                for (int j = 1; j < 13; j++)
                    table_khr.Cell(i + 4, j).VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;

                if ((index[2] == true && factor == false) || (index[1] == true && factor == false) || (index[4] == true && factor == false) || (index[5] == true && factor == false) || (index[6] == true && factor == false))
                {
                    bookmarkNameObj = "Причины";
                    bookmarkRange = document.Bookmarks.get_Item(ref bookmarkNameObj).Range;
                    bookmarkRange.Text = "(1) в связи с";
                    factor = true;
                }

                toolStripProgressBar1.Value = 5 + i * 95 / dataGridViewTasks.RowCount; //Отображение информации на StatusStrip
            }



            application.Visible = true; // перевести документ Word в видимый режим
            application.WindowState = Word.WdWindowState.wdWindowStateMinimize;
            application.WindowState = Word.WdWindowState.wdWindowStateMaximize;

            toolStripProgressBar1.Value = 100; //Отображение информации на StatusStrip
            toolStripStatusLabel1.Text = "Документ MS Word сформирован!"; //Отображение информации на StatusStrip
            //MessageBox.Show("Документ MS Word сформирован!");

        }

        //===========Обработчик нажатия клавиш на форме, чтобы обнаружить нажатие на клавишу TAB и переключить фокус на текстовых полях, т.к.
        //не работает стандартное переключение (т.к. Form1 - дочерняя форма по отношению к приложению MS Project и используется метод Show()//===========
        private void FormLoadReport_KeyUp(object sender, KeyEventArgs e)
        {   //Свойство KeyPreview формы должно быть true, чтобы все нажатия клавиш при фокусе на элементах формы проходили через форму
            if (e.KeyCode==Keys.Tab)
            {
                //ActiveControl - элемент, с которого надо начинать поиск
                //true - порядок перемещения - вперед
                //true - игнорируются элементы со значением свойства TabStop=false (только для вкладок)
                //true - включить вложенные (дочерние) элементы управления
                //true - продолжать поиск с первого элемента в порядке после достижения последнего элемента
                ActiveControl.Parent.SelectNextControl(ActiveControl, true, true, true, true);
                //ActiveControl.Parent.GetNextControl(ActiveControl, true);
            }
            e.Handled = true; //чтобы после обработки события в форме управление дальше не передавалось
        }

        private void FormLoadReport_Shown(object sender, EventArgs e)
        {

        }
    }

}

