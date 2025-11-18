using System;
using System.Collections.Generic;
using ProjectAddIn_Vega_v._1.Business.Models;

namespace ProjectAddIn_Vega_v._1.Business.Services
{
    /// <summary>
    /// Интерфейс сервиса для работы с данными проекта
    /// </summary>
    public interface IProjectDataService
    {
        List<TaskData> GetAllTasks();
        TaskData GetTaskByWBS(string wbs);
        List<TaskData> GetTasksByCodeIzm(string codeIzm);
        void UpdateTask(TaskData taskData);
        void CalculateResourceStringForKHR();
        void CalculateWorkForTasks();
        ReportData LoadDataFromKHRFile(string filePath);
        void SaveDataToKHRFile(ReportData reportData, string filePath);
        List<string> GetBasePlans();
        ProjectData GetProjectData();
        bool ValidateTaskData(TaskData task);
        List<TaskData> GetTasksForReport(List<string> codesIzm);
    }
} 