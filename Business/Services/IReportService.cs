using System;
using System.Collections.Generic;
using ProjectAddIn_Vega_v._1.Business.Models;

namespace ProjectAddIn_Vega_v._1.Business.Services
{
    /// <summary>
    /// Интерфейс сервиса для работы с отчетами
    /// </summary>
    public interface IReportService
    {
        /// <summary>
        /// Создать отчет на основе шаблона Word
        /// </summary>
        string CreateWordReport(ReportData reportData, string templatePath, string outputPath);
        
        /// <summary>
        /// Создать отчет об утверждении изменений
        /// </summary>
        string CreateApprovalReport(ReportData reportData, string templatePath, string outputPath);
        
        /// <summary>
        /// Создать отчет по истории изменений
        /// </summary>
        string CreateHistoryReport(List<TaskData> tasks, string templatePath, string outputPath);
        
        /// <summary>
        /// Создать отчет по текущим задачам
        /// </summary>
        string CreateCurrentTasksReport(List<TaskData> tasks, string templatePath, string outputPath);
        
        /// <summary>
        /// Подготовить данные для отчета
        /// </summary>
        List<List<string>> PrepareReportData(List<TaskData> tasks);
        
        /// <summary>
        /// Валидировать данные отчета
        /// </summary>
        bool ValidateReportData(ReportData reportData);
        
        /// <summary>
        /// Сгенерировать имя файла отчета
        /// </summary>
        string GenerateReportFileName(string reportType, string numKHR, DateTime date);
        
        /// <summary>
        /// Получить задачи по типу
        /// </summary>
        List<TaskData> GetTasksByType(List<TaskData> allTasks, string taskType);
        
        /// <summary>
        /// Получить задачи по типу (перегрузка для совместимости)
        /// </summary>
        List<TaskData> GetTasksByType(dynamic project, int taskType, DateTime startDate, DateTime endDate, int baselineIndex);
        
        /// <summary>
        /// Получить историю изменений
        /// </summary>
        List<TaskData> GetHistoryChanges(List<TaskData> allTasks);
    }
} 