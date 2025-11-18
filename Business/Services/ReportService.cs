using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ProjectAddIn_Vega_v._1.Business.Models;
using ProjectAddIn_Vega_v._1.Integration;
using Word = Microsoft.Office.Interop.Word;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace ProjectAddIn_Vega_v._1.Business.Services
{
    /// <summary>
    /// Реализация сервиса для работы с отчетами
    /// </summary>
    public class ReportService : IReportService
    {
        private readonly IWordService _wordService;
        private readonly IMSProjectService _msProjectService;

        public ReportService()
        {
            _wordService = new WordService();
            _msProjectService = new MSProjectService();
        }

        public string CreateWordReport(ReportData reportData, string templatePath, string outputPath)
        {
            if (!ValidateReportData(reportData))
            {
                throw new ArgumentException("Данные отчета не прошли валидацию");
            }

            Word.Document document = null;
            try
            {
                // Создаем документ из шаблона
                document = _wordService.CreateDocumentFromTemplate(templatePath);

                // Подготавливаем данные для заполнения
                var placeholders = PrepareReportPlaceholders(reportData);
                _wordService.FillReportDocument(document, placeholders);

                // Подготавливаем данные для таблицы
                var tableData = PrepareReportData(reportData.Tasks);
                if (tableData.Count > 0)
                {
                    var table = _wordService.InsertTable(document, tableData.Count, tableData[0].Count);
                    _wordService.FillTableData(table, tableData);
                }

                // Сохраняем документ
                _wordService.SaveDocument(document, outputPath);

                return outputPath;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка создания отчета Word: {ex.Message}", ex);
            }
            finally
            {
                if (document != null)
                {
                    _wordService.CloseDocument(document);
                }
            }
        }

        public string CreateApprovalReport(ReportData reportData, string templatePath, string outputPath)
        {
            if (!ValidateReportData(reportData))
            {
                throw new ArgumentException("Данные отчета не прошли валидацию");
            }

            Word.Document document = null;
            try
            {
                document = _wordService.CreateDocumentFromTemplate(templatePath);

                // Специальная логика для отчета об утверждении
                var placeholders = PrepareApprovalReportPlaceholders(reportData);
                _wordService.FillReportDocument(document, placeholders);

                // Добавляем таблицу с изменениями
                var approvalTasks = reportData.Tasks.Where(t => !string.IsNullOrEmpty(t.CodeIzm)).ToList();
                var tableData = PrepareApprovalTableData(approvalTasks);
                if (tableData.Count > 0)
                {
                    var table = _wordService.InsertTable(document, tableData.Count, tableData[0].Count);
                    _wordService.FillTableData(table, tableData);
                }

                _wordService.SaveDocument(document, outputPath);
                return outputPath;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка создания отчета об утверждении: {ex.Message}", ex);
            }
            finally
            {
                if (document != null)
                {
                    _wordService.CloseDocument(document);
                }
            }
        }

        public string CreateHistoryReport(List<TaskData> tasks, string templatePath, string outputPath)
        {
            Word.Document document = null;
            try
            {
                document = _wordService.CreateDocumentFromTemplate(templatePath);

                // Логика для отчета по истории изменений
                var placeholders = PrepareHistoryReportPlaceholders(tasks);
                _wordService.FillReportDocument(document, placeholders);

                var tableData = PrepareHistoryTableData(tasks);
                if (tableData.Count > 0)
                {
                    var table = _wordService.InsertTable(document, tableData.Count, tableData[0].Count);
                    _wordService.FillTableData(table, tableData);
                }

                _wordService.SaveDocument(document, outputPath);
                return outputPath;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка создания отчета по истории: {ex.Message}", ex);
            }
            finally
            {
                if (document != null)
                {
                    _wordService.CloseDocument(document);
                }
            }
        }

        public string CreateCurrentTasksReport(List<TaskData> tasks, string templatePath, string outputPath)
        {
            Word.Document document = null;
            try
            {
                document = _wordService.CreateDocumentFromTemplate(templatePath);

                // Логика для отчета по текущим задачам
                var placeholders = PrepareCurrentTasksReportPlaceholders(tasks);
                _wordService.FillReportDocument(document, placeholders);

                var tableData = PrepareCurrentTasksTableData(tasks);
                if (tableData.Count > 0)
                {
                    var table = _wordService.InsertTable(document, tableData.Count, tableData[0].Count);
                    _wordService.FillTableData(table, tableData);
                }

                _wordService.SaveDocument(document, outputPath);
                return outputPath;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Ошибка создания отчета по текущим задачам: {ex.Message}", ex);
            }
            finally
            {
                if (document != null)
                {
                    _wordService.CloseDocument(document);
                }
            }
        }

        public List<List<string>> PrepareReportData(List<TaskData> tasks)
        {
            var tableData = new List<List<string>>();

            foreach (var task in tasks)
            {
                var row = new List<string>
                {
                    task.WBS ?? "",
                    task.TaskName ?? "",
                    task.CodeIzm ?? "",
                    task.Start?.ToString("dd.MM.yyyy") ?? "",
                    task.End?.ToString("dd.MM.yyyy") ?? "",
                    task.BaseStart?.ToString("dd.MM.yyyy") ?? "",
                    task.BaseEnd?.ToString("dd.MM.yyyy") ?? "",
                    task.EndKHR?.ToString("dd.MM.yyyy") ?? "",
                    task.Predecessors ?? "",
                    task.Successors ?? "",
                    task.Resources ?? "",
                    task.Work?.ToString() ?? "",
                    task.BaseWork?.ToString() ?? "",
                    task.CurrentFactWork?.ToString() ?? "",
                    task.ActualWork?.ToString() ?? "",
                    task.CalculatedRemainingWork?.ToString() ?? "",
                    task.RemainingWork?.ToString() ?? "",
                    task.ApprovedRemainingWork?.ToString() ?? "",
                    task.EmailsForReport ?? "",
                    task.EmailsContact ?? ""
                };
                tableData.Add(row);
            }

            return tableData;
        }

        public bool ValidateReportData(ReportData reportData)
        {
            if (reportData == null) return false;
            if (string.IsNullOrEmpty(reportData.NumKHR)) return false;
            if (string.IsNullOrEmpty(reportData.NumOrder)) return false;
            if (string.IsNullOrEmpty(reportData.Responsible)) return false;
            if (reportData.Tasks == null) return false;
            
            return true;
        }

        public string GenerateReportFileName(string reportType, string numKHR, DateTime date)
        {
            return $"{date:yyyy.MM.dd} {reportType} №{numKHR}";
        }

        private Dictionary<string, string> PrepareReportPlaceholders(ReportData reportData)
        {
            return new Dictionary<string, string>
            {
                {"{NumKHR}", reportData.NumKHR ?? ""},
                {"{NumOrder}", reportData.NumOrder ?? ""},
                {"{Responsible}", reportData.Responsible ?? ""},
                {"{Otdel}", reportData.Otdel ?? ""},
                {"{BasePlan}", reportData.BasePlan ?? ""},
                {"{ReportDate}", reportData.ReportDate.ToString("dd.MM.yyyy")},
                {"{TasksCount}", reportData.Tasks?.Count.ToString() ?? "0"}
            };
        }

        private Dictionary<string, string> PrepareApprovalReportPlaceholders(ReportData reportData)
        {
            var placeholders = PrepareReportPlaceholders(reportData);
            placeholders.Add("{ApprovalDate}", DateTime.Today.ToString("dd.MM.yyyy"));
            return placeholders;
        }

        private Dictionary<string, string> PrepareHistoryReportPlaceholders(List<TaskData> tasks)
        {
            return new Dictionary<string, string>
            {
                {"{ReportDate}", DateTime.Today.ToString("dd.MM.yyyy")},
                {"{TasksCount}", tasks?.Count.ToString() ?? "0"},
                {"{ChangedTasksCount}", tasks?.Count(t => !string.IsNullOrEmpty(t.CodeIzm)).ToString() ?? "0"}
            };
        }

        private Dictionary<string, string> PrepareCurrentTasksReportPlaceholders(List<TaskData> tasks)
        {
            return new Dictionary<string, string>
            {
                {"{ReportDate}", DateTime.Today.ToString("dd.MM.yyyy")},
                {"{TasksCount}", tasks?.Count.ToString() ?? "0"},
                {"{ActiveTasksCount}", tasks?.Count(t => t.End >= DateTime.Today).ToString() ?? "0"}
            };
        }

        private List<List<string>> PrepareApprovalTableData(List<TaskData> tasks)
        {
            var tableData = new List<List<string>>();

            foreach (var task in tasks)
            {
                var row = new List<string>
                {
                    task.WBS ?? "",
                    task.TaskName ?? "",
                    task.CodeIzm ?? "",
                    task.Start?.ToString("dd.MM.yyyy") ?? "",
                    task.End?.ToString("dd.MM.yyyy") ?? "",
                    task.Work?.ToString() ?? "",
                    task.Resources ?? ""
                };
                tableData.Add(row);
            }

            return tableData;
        }

        private List<List<string>> PrepareHistoryTableData(List<TaskData> tasks)
        {
            var tableData = new List<List<string>>();

            foreach (var task in tasks.Where(t => !string.IsNullOrEmpty(t.CodeIzm)))
            {
                var row = new List<string>
                {
                    task.WBS ?? "",
                    task.TaskName ?? "",
                    task.CodeIzm ?? "",
                    task.Start?.ToString("dd.MM.yyyy") ?? "",
                    task.End?.ToString("dd.MM.yyyy") ?? "",
                    task.BaseStart?.ToString("dd.MM.yyyy") ?? "",
                    task.BaseEnd?.ToString("dd.MM.yyyy") ?? ""
                };
                tableData.Add(row);
            }

            return tableData;
        }

        private List<List<string>> PrepareCurrentTasksTableData(List<TaskData> tasks)
        {
            var tableData = new List<List<string>>();

            foreach (var task in tasks.Where(t => t.End >= DateTime.Today))
            {
                var row = new List<string>
                {
                    task.WBS ?? "",
                    task.TaskName ?? "",
                    task.Start?.ToString("dd.MM.yyyy") ?? "",
                    task.End?.ToString("dd.MM.yyyy") ?? "",
                    task.Work?.ToString() ?? "",
                    task.RemainingWork?.ToString() ?? "",
                    task.Resources ?? ""
                };
                tableData.Add(row);
            }

            return tableData;
        }

        public List<TaskData> GetTasksByType(List<TaskData> allTasks, string taskType)
        {
            if (allTasks == null || string.IsNullOrEmpty(taskType))
                return new List<TaskData>();

            var taskTypeLower = taskType.ToLower();
            return allTasks.Where(task => 
                (task.TaskName?.ToLower().Contains(taskTypeLower) ?? false) ||
                (task.WBS?.ToLower().Contains(taskTypeLower) ?? false) ||
                (task.Description?.ToLower().Contains(taskTypeLower) ?? false)
            ).ToList();
        }

        public List<TaskData> GetTasksByType(dynamic project, int taskType, DateTime startDate, DateTime endDate, int baselineIndex)
        {
            if (project == null)
                return new List<TaskData>();

            var tasks = new List<TaskData>();
            
            try
            {
                // Получаем все задачи из проекта
                var allTasks = GetAllTasksFromProject(project, baselineIndex);
                
                // Фильтруем по типу задачи
                switch (taskType)
                {
                    case 0: // С началом в указанном периоде
                        foreach (var t in allTasks)
                        {
                            if (t.Start >= startDate && t.Start <= endDate)
                                tasks.Add(t);
                        }
                        break;
                    case 1: // Выполняемые в указанном периоде
                        foreach (var t in allTasks)
                        {
                            if ((t.Start <= endDate && t.End >= startDate) || 
                                (t.Start <= startDate && t.End >= endDate))
                                tasks.Add(t);
                        }
                        break;
                    case 2: // С окончанием в указанном периоде
                        foreach (var t in allTasks)
                        {
                            if (t.End >= startDate && t.End <= endDate)
                                tasks.Add(t);
                        }
                        break;
                    case 3: // Выполненные
                        foreach (var t in allTasks)
                        {
                            if (t.PercentComplete >= 100)
                                tasks.Add(t);
                        }
                        break;
                    case 4: // Окончившиеся и невыполненные
                        foreach (var t in allTasks)
                        {
                            if ((t.End < DateTime.Today && t.PercentComplete < 100) ||
                                (t.End == null && t.PercentComplete < 100))
                                tasks.Add(t);
                        }
                        break;
                    default:
                        tasks = allTasks;
                        break;
                }
            }
            catch (Exception ex)
            {
                // Логируем ошибку и возвращаем пустой список
                System.Diagnostics.Debug.WriteLine($"Ошибка при получении задач по типу: {ex.Message}");
            }
            
            return tasks;
        }

        private List<TaskData> GetAllTasksFromProject(dynamic project, int baselineIndex = 0)
        {
            var tasks = new List<TaskData>();
            
            try
            {
                if (project.Tasks != null)
                {
                    foreach (dynamic task in project.Tasks)
                    {
                        if (task != null)
                        {
                            var taskData = new TaskData
                            {
                                WBS = task.WBS ?? "",
                                TaskName = task.Name ?? "",
                                Start = task.Start,
                                End = task.Finish,
                                Work = task.Work,
                                Resources = task.ResourceNames ?? "",
                                Predecessors = task.Predecessors ?? "",
                                PercentComplete = task.PercentComplete,
                                Description = task.Notes ?? ""
                            };
                            
                            // Получаем базовые даты если доступны
                            if (baselineIndex > 0)
                            {
                                try
                                {
                                    taskData.BaseStart = task.GetField($"Baseline{baselineIndex}Start");
                                    taskData.BaseEnd = task.GetField($"Baseline{baselineIndex}Finish");
                                }
                                catch
                                {
                                    // Игнорируем ошибки получения базовых дат
                                }
                            }
                            
                            tasks.Add(taskData);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка при получении задач из проекта: {ex.Message}");
            }
            
            return tasks;
        }

        public List<TaskData> GetHistoryChanges(List<TaskData> allTasks)
        {
            if (allTasks == null || allTasks.Count == 0)
                return new List<TaskData>();

            // Возвращаем задачи, которые имеют код изменения
            return allTasks.Where(t => !string.IsNullOrEmpty(t.CodeIzm)).ToList();
        }

        public ReportData CreateReport(MSProject.Project project, DateTime startDate, DateTime endDate)
        {
            var reportData = new ReportData
            {
                ReportDate = DateTime.Today,
                StartDate = startDate,
                EndDate = endDate,
                Tasks = new List<TaskData>()
            };

            try
            {
                for (int i = 1; i <= project.Tasks.Count; i++)
                {
                    var task = project.Tasks[i];
                    if (task == null || task.Summary) continue;

                    var taskData = new TaskData
                    {
                        WBS = task.OutlineNumber,
                        TaskName = task.Name,
                        Start = task.Start,
                        End = task.Finish,
                        Work = task.Work,
                        PercentComplete = task.PercentComplete,
                        Resources = GetTaskResourcesString(task)
                    };

                    reportData.Tasks.Add(taskData);
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"Ошибка при создании отчета: {ex.Message}", ex);
            }

            return reportData;
        }

        private string GetTaskResourcesString(MSProject.Task task)
        {
            try
            {
                var resourceString = "";
                foreach (MSProject.Assignment assignment in task.Assignments)
                {
                    var work = assignment.Work / 60; // Конвертируем в часы
                    resourceString += $"{assignment.ResourceName} - {work} ч; ";
                }
                return resourceString.TrimEnd(';', ' ');
            }
            catch
            {
                return "";
            }
        }
    }
} 