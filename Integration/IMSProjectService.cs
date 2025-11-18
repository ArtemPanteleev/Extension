using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.MSProject;

namespace ProjectAddIn_Vega_v._1.Integration
{
    /// <summary>
    /// Интерфейс сервиса для работы с MS Project
    /// </summary>
    public interface IMSProjectService
    {
        /// <summary>
        /// Получить активное приложение MS Project
        /// </summary>
        Project GetActiveProject();
        
        /// <summary>
        /// Получить все задачи проекта
        /// </summary>
        int GetTasksCount();
        
        /// <summary>
        /// Получить задачу по номеру
        /// </summary>
        Task GetTask(int taskNumber);
        
        /// <summary>
        /// Получить задачу по WBS
        /// </summary>
        Task GetTaskByWBS(string wbs);
        
        /// <summary>
        /// Обновить данные задачи
        /// </summary>
        void UpdateTaskData(int taskNumber, string fieldName, object value);
        
        /// <summary>
        /// Получить ресурсы задачи
        /// </summary>
        string GetTaskResourcesString(int taskNumber);
        
        /// <summary>
        /// Получить базовые планы проекта
        /// </summary>
        List<string> GetBasePlans();
        
        /// <summary>
        /// Сохранить проект
        /// </summary>
        void SaveProject();
        
        /// <summary>
        /// Закрыть проект
        /// </summary>
        void CloseProject();
        
        /// <summary>
        /// Получить все задачи проекта
        /// </summary>
        List<Task> GetAllTasks();
        
        /// <summary>
        /// Получить задачи по фильтру
        /// </summary>
        List<Task> GetTasksByFilter(string filter);
        
        /// <summary>
        /// Установить значение поля задачи
        /// </summary>
        void SetTaskField(int taskNumber, string fieldName, object value);
        
        /// <summary>
        /// Получить значение поля задачи
        /// </summary>
        object GetTaskField(int taskNumber, string fieldName);
        
        /// <summary>
        /// Обновить проект
        /// </summary>
        void RefreshProject();
        
        /// <summary>
        /// Проверяет, открыт ли проект
        /// </summary>
        bool IsProjectOpen();
        
        /// <summary>
        /// Получить имя проекта
        /// </summary>
        string GetProjectName();
        
        /// <summary>
        /// Получить дату начала проекта
        /// </summary>
        DateTime GetProjectStartDate();
        
        /// <summary>
        /// Получить дату окончания проекта
        /// </summary>
        DateTime GetProjectFinishDate();
    }
} 