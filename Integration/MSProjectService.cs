using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.MSProject;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace ProjectAddIn_Vega_v._1.Integration
{
    /// <summary>
    /// Реализация сервиса для работы с MS Project
    /// </summary>
    public class MSProjectService : IMSProjectService
    {
        private readonly Application _application;

        public MSProjectService()
        {
            _application = Globals.ThisAddIn.Application;
        }

        public Project GetActiveProject()
        {
            try
            {
                return _application.ActiveProject;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось получить активный проект", ex);
            }
        }

        public int GetTasksCount()
        {
            try
            {
                var project = GetActiveProject();
                return project.Tasks.Count;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось получить количество задач", ex);
            }
        }

        public Task GetTask(int taskNumber)
        {
            try
            {
                var project = GetActiveProject();
                if (taskNumber > 0 && taskNumber <= project.Tasks.Count)
                {
                    return project.Tasks[taskNumber];
                }
                return null;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось получить задачу {taskNumber}", ex);
            }
        }

        public Task GetTaskByWBS(string wbs)
        {
            try
            {
                var project = GetActiveProject();
                foreach (Task task in project.Tasks)
                {
                    if (task.WBS == wbs)
                    {
                        return task;
                    }
                }
                return null;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось найти задачу с WBS {wbs}", ex);
            }
        }

        public void UpdateTaskData(int taskNumber, string fieldName, object value)
        {
            try
            {
                var task = GetTask(taskNumber);
                if (task != null)
                {
                    if (fieldName.StartsWith("Text") || fieldName.StartsWith("Number") || fieldName.StartsWith("Date"))
                    {
                        var property = task.GetType().GetProperty(fieldName);
                        if (property != null)
                        {
                            property.SetValue(task, value);
                        }
                    }
                    else
                    {
                        if (Enum.TryParse<MSProject.PjField>(fieldName, out var field))
                        {
                            task.SetField(field, value?.ToString() ?? "");
                        }
                    }
                }
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось обновить данные задачи {taskNumber}", ex);
            }
        }

        public string GetTaskResourcesString(int taskNumber)
        {
            try
            {
                var task = GetTask(taskNumber);
                if (task == null) return "";

                var resourceString = "";
                foreach (Assignment assignment in task.Assignments)
                {
                    if (!string.IsNullOrEmpty(resourceString))
                        resourceString += "; ";
                    resourceString += assignment.ResourceName;
                }

                return resourceString;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось получить ресурсы задачи {taskNumber}", ex);
            }
        }

        public List<string> GetBasePlans()
        {
            try
            {
                var project = GetActiveProject();
                var basePlans = new List<string>();

                // Получаем базовые планы из проекта
                // Здесь нужно реализовать логику получения базовых планов
                // в зависимости от структуры проекта

                return basePlans;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось получить базовые планы", ex);
            }
        }

        public void SaveProject()
        {
            try
            {
                var project = GetActiveProject();
                project.Application.FileSave();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось сохранить проект", ex);
            }
        }

        public void CloseProject()
        {
            try
            {
                var project = GetActiveProject();
                project.Application.FileClose();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось закрыть проект", ex);
            }
        }

        public List<Task> GetAllTasks()
        {
            try
            {
                var project = GetActiveProject();
                var tasks = new List<Task>();

                foreach (Task task in project.Tasks)
                {
                    tasks.Add(task);
                }

                return tasks;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось получить все задачи", ex);
            }
        }

        public List<Task> GetTasksByFilter(string filter)
        {
            try
            {
                var project = GetActiveProject();
                var tasks = new List<Task>();

                // Применяем фильтр через Application
                project.Application.FilterApply(filter);

                // Получаем все задачи (фильтр уже применен)
                foreach (Task task in project.Tasks)
                {
                    tasks.Add(task);
                }

                // Убираем фильтр
                project.Application.FilterClear();

                return tasks;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось применить фильтр {filter}", ex);
            }
        }

        public void SetTaskField(int taskNumber, string fieldName, object value)
        {
            try
            {
                var task = GetTask(taskNumber);
                if (task != null)
                {
                    if (fieldName.StartsWith("Text") || fieldName.StartsWith("Number") || fieldName.StartsWith("Date"))
                    {
                        var property = task.GetType().GetProperty(fieldName);
                        if (property != null)
                        {
                            property.SetValue(task, value);
                        }
                    }
                    else
                    {
                        if (Enum.TryParse<MSProject.PjField>(fieldName, out var field))
                        {
                            task.SetField(field, value?.ToString() ?? "");
                        }
                    }
                }
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось установить поле {fieldName} для задачи {taskNumber}", ex);
            }
        }

        public object GetTaskField(int taskNumber, string fieldName)
        {
            try
            {
                var task = GetTask(taskNumber);
                if (task != null)
                {
                    if (fieldName.StartsWith("Text") || fieldName.StartsWith("Number") || fieldName.StartsWith("Date"))
                    {
                        var property = task.GetType().GetProperty(fieldName);
                        if (property != null)
                        {
                            return property.GetValue(task);
                        }
                    }
                    else
                    {
                        if (Enum.TryParse<MSProject.PjField>(fieldName, out var field))
                        {
                            return task.GetField(field);
                        }
                    }
                }
                return null;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException($"Не удалось получить поле {fieldName} для задачи {taskNumber}", ex);
            }
        }

        public void RefreshProject()
        {
            try
            {
                var project = GetActiveProject();
                // Обновляем проект через пересчет
                project.Application.CalculateProject();
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось обновить проект", ex);
            }
        }

        public bool IsProjectOpen()
        {
            try
            {
                var project = GetActiveProject();
                return project != null;
            }
            catch
            {
                return false;
            }
        }

        public string GetProjectName()
        {
            try
            {
                var project = GetActiveProject();
                return project?.Name ?? "";
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось получить имя проекта", ex);
            }
        }

        public DateTime GetProjectStartDate()
        {
            try
            {
                var project = GetActiveProject();
                return project?.ProjectStart ?? DateTime.MinValue;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось получить дату начала проекта", ex);
            }
        }

        public DateTime GetProjectFinishDate()
        {
            try
            {
                var project = GetActiveProject();
                return project?.ProjectFinish ?? DateTime.MinValue;
            }
            catch (System.Exception ex)
            {
                throw new InvalidOperationException("Не удалось получить дату окончания проекта", ex);
            }
        }
    }
} 