using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ProjectAddIn_Vega_v._1.Business.Models;
using ProjectAddIn_Vega_v._1.Integration;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace ProjectAddIn_Vega_v._1.Business.Services
{
    /// <summary>
    /// Реализация сервиса для работы с данными проекта
    /// </summary>
    public class ProjectDataService : IProjectDataService
    {
        private readonly IMSProjectService _msProjectService;

        public ProjectDataService(IMSProjectService msProjectService)
        {
            _msProjectService = msProjectService ?? throw new ArgumentNullException(nameof(msProjectService));
        }

        public List<TaskData> GetAllTasks()
        {
            var tasks = new List<TaskData>();
            var tasksCount = _msProjectService.GetTasksCount();

            for (int i = 1; i <= tasksCount; i++)
            {
                var task = _msProjectService.GetTask(i);
                if (task != null)
                {
                    tasks.Add(ConvertToTaskData(task, i));
                }
            }

            return tasks;
        }

        public TaskData GetTaskByWBS(string wbs)
        {
            var msTask = _msProjectService.GetTaskByWBS(wbs);
            if (msTask != null)
            {
                // Находим номер задачи
                for (int i = 1; i <= _msProjectService.GetTasksCount(); i++)
                {
                    var task = _msProjectService.GetTask(i);
                    if (task?.WBS == wbs)
                    {
                        return ConvertToTaskData(task, i);
                    }
                }
            }
            return null;
        }

        public List<TaskData> GetTasksByCodeIzm(string codeIzm)
        {
            return GetAllTasks().Where(t => t.CodeIzm == codeIzm).ToList();
        }

        public void UpdateTask(TaskData taskData)
        {
            if (!ValidateTaskData(taskData))
            {
                throw new ArgumentException("Данные задачи не прошли валидацию");
            }

            // Находим номер задачи по WBS
            for (int i = 1; i <= _msProjectService.GetTasksCount(); i++)
            {
                var task = _msProjectService.GetTask(i);
                if (task?.WBS == taskData.WBS)
                {
                    UpdateTaskFields(task, taskData);
                    break;
                }
            }
        }

        public void CalculateResourceStringForKHR()
        {
            var tasksCount = _msProjectService.GetTasksCount();
            
            for (int i = 1; i <= tasksCount; i++)
            {
                var task = _msProjectService.GetTask(i);
                if (task != null)
                {
                    var resourceString = CalculateResourceString(task);
                    _msProjectService.UpdateTaskData(i, "Text1", resourceString);
                }
            }
        }

        public void CalculateWorkForTasks()
        {
            var tasksCount = _msProjectService.GetTasksCount();
            
            for (int i = 1; i <= tasksCount; i++)
            {
                var task = _msProjectService.GetTask(i);
                if (task != null)
                {
                    var totalWork = CalculateTotalWork(task);
                    _msProjectService.UpdateTaskData(i, "Number1", totalWork);
                }
            }
        }

        public ReportData LoadDataFromKHRFile(string filePath)
        {
            if (!File.Exists(filePath))
            {
                throw new FileNotFoundException($"Файл не найден: {filePath}");
            }

            var lines = File.ReadAllLines(filePath);
            if (lines.Length < 6)
            {
                throw new InvalidOperationException("Неверный формат файла КХР");
            }

            var reportData = new ReportData
            {
                NumKHR = lines[0],
                NumOrder = lines[2],
                Responsible = lines[3],
                Otdel = lines[4],
                ReportDate = DateTime.Today
            };

            // Парсим базовый план
            if (lines[5].Length < 13)
                reportData.BasePlan = "Базовый план";
            else if (lines[5].Length < 15 && int.TryParse(lines[5].Substring(13, 1), out int res))
                reportData.BasePlan = $"Базовый план {res}";
            else if (lines[5].Length > 14 && int.TryParse(lines[5].Substring(13, 2), out res))
                reportData.BasePlan = $"Базовый план {res}";

            // Загружаем задачи
            for (int i = 6; i < lines.Length; i += 2)
            {
                if (i + 1 < lines.Length)
                {
                    var wbs = lines[i];
                    var codeIzm = lines[i + 1];
                    var taskData = GetTaskByWBS(wbs);
                    if (taskData != null)
                    {
                        taskData.CodeIzm = codeIzm;
                        reportData.Tasks.Add(taskData);
                    }
                }
            }

            return reportData;
        }

        public void SaveDataToKHRFile(ReportData reportData, string filePath)
        {
            if (!ValidateReportData(reportData))
            {
                throw new ArgumentException("Данные отчета не прошли валидацию");
            }

            var lines = new List<string>
            {
                reportData.NumKHR,
                reportData.ReportDate.ToString("d"),
                reportData.NumOrder,
                reportData.Responsible,
                reportData.Otdel,
                reportData.BasePlan
            };

            // Добавляем задачи
            foreach (var task in reportData.Tasks)
            {
                lines.Add(task.WBS);
                lines.Add(task.CodeIzm);
            }

            File.WriteAllLines(filePath, lines);
        }

        public List<string> GetBasePlans()
        {
            return _msProjectService.GetBasePlans();
        }

        public ProjectData GetProjectData()
        {
            var project = _msProjectService.GetActiveProject();
            return new ProjectData
            {
                Name = project?.Name ?? "Неизвестный проект",
                Tasks = GetAllTasks(),
                BasePlans = GetBasePlans()
            };
        }

        public bool ValidateTaskData(TaskData task)
        {
            if (task == null) return false;
            if (string.IsNullOrEmpty(task.WBS)) return false;
            if (string.IsNullOrEmpty(task.TaskName)) return false;
            
            return true;
        }

        public List<TaskData> GetTasksForReport(List<string> codesIzm)
        {
            if (codesIzm == null || codesIzm.Count == 0)
            {
                return GetAllTasks();
            }

            return GetAllTasks().Where(t => codesIzm.Contains(t.CodeIzm)).ToList();
        }

        private TaskData ConvertToTaskData(MSProject.Task msTask, int taskNumber)
        {
            return new TaskData
            {
                WBS = msTask.WBS?.ToString() ?? "",
                TaskName = msTask.Name?.ToString() ?? "",
                CodeIzm = GetTaskField(msTask, "CodeIzm")?.ToString() ?? "",
                Start = msTask.Start,
                End = msTask.Finish,
                BaseStart = msTask.BaselineStart,
                BaseEnd = msTask.BaselineFinish,
                EndKHR = GetTaskField(msTask, "EndKHR") as DateTime?,
                Predecessors = msTask.Predecessors?.ToString() ?? "",
                Successors = msTask.Successors?.ToString() ?? "",
                Resources = _msProjectService.GetTaskResourcesString(taskNumber),
                Work = msTask.Work,
                BaseWork = msTask.BaselineWork,
                CurrentFactWork = GetTaskField(msTask, "CurrentFactWork") as double?,
                ActualWork = msTask.ActualWork,
                CalculatedRemainingWork = GetTaskField(msTask, "CalculatedRemainingWork") as double?,
                RemainingWork = msTask.RemainingWork,
                ApprovedRemainingWork = GetTaskField(msTask, "ApprovedRemainingWork") as double?,
                EmailsForReport = GetTaskField(msTask, "EmailsForReport")?.ToString() ?? "",
                EmailsContact = GetTaskField(msTask, "EmailsContact")?.ToString() ?? "",
                Text1 = GetTaskField(msTask, "Text1")?.ToString() ?? "",
                Number1 = GetTaskField(msTask, "Number1") as double?
            };
        }

        private object GetTaskField(MSProject.Task task, string fieldName)
        {
            try
            {
                // Используем PjField для получения поля
                var field = (MSProject.PjField)Enum.Parse(typeof(MSProject.PjField), fieldName);
                return task.GetField(field);
            }
            catch
            {
                return null;
            }
        }

        private void UpdateTaskFields(MSProject.Task msTask, TaskData taskData)
        {
            // Обновляем только те поля, которые изменились
            if (taskData.CodeIzm != null) SetTaskField(msTask, "CodeIzm", taskData.CodeIzm);
            if (taskData.Start.HasValue) msTask.Start = taskData.Start.Value;
            if (taskData.End.HasValue) msTask.Finish = taskData.End.Value;
            if (taskData.Work.HasValue) msTask.Work = taskData.Work.Value;
            if (taskData.Text1 != null) SetTaskField(msTask, "Text1", taskData.Text1);
            if (taskData.Number1.HasValue) SetTaskField(msTask, "Number1", taskData.Number1.Value);
        }

        private void SetTaskField(MSProject.Task task, string fieldName, object value)
        {
            try
            {
                // Используем PjField для установки поля
                var field = (MSProject.PjField)Enum.Parse(typeof(MSProject.PjField), fieldName);
                task.SetField(field, value.ToString());
            }
            catch
            {
                // Игнорируем ошибки установки пользовательских полей
            }
        }

        private string CalculateResourceString(MSProject.Task task)
        {
            var resourceString = "";
            int j = 0;

            foreach (MSProject.Assignment assignment in task.Assignments)
            {
                j++;
                var work = assignment.Work / 60; // Конвертируем в часы
                resourceString += $"{assignment.ResourceName} - {work} ч; ";
            }

            return resourceString.TrimEnd(';', ' ');
        }

        private double CalculateTotalWork(MSProject.Task task)
        {
            double totalWork = 0;
            foreach (MSProject.Assignment assignment in task.Assignments)
            {
                totalWork += assignment.Work;
            }
            return totalWork;
        }

        private bool ValidateReportData(ReportData reportData)
        {
            if (reportData == null) return false;
            if (string.IsNullOrEmpty(reportData.NumKHR)) return false;
            if (string.IsNullOrEmpty(reportData.NumOrder)) return false;
            if (string.IsNullOrEmpty(reportData.Responsible)) return false;
            
            return true;
        }
    }
} 