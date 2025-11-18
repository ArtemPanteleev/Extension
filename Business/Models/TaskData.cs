using System;
using System.Collections.Generic;

namespace ProjectAddIn_Vega_v._1.Business.Models
{
    /// <summary>
    /// Модель данных задачи проекта
    /// </summary>
    public class TaskData
    {
        public string WBS { get; set; } = "";
        public string TaskName { get; set; } = "";
        public string CodeIzm { get; set; } = "";
        public DateTime? Start { get; set; }
        public DateTime? End { get; set; }
        public DateTime? BaseStart { get; set; }
        public DateTime? BaseEnd { get; set; }
        public DateTime? EndKHR { get; set; }
        public string Predecessors { get; set; } = "";
        public string Successors { get; set; } = "";
        public string Resources { get; set; } = "";
        public double? Work { get; set; }
        public double? BaseWork { get; set; }
        public double? CurrentFactWork { get; set; }
        public double? ActualWork { get; set; }
        public double? CalculatedRemainingWork { get; set; }
        public double? RemainingWork { get; set; }
        public double? ApprovedRemainingWork { get; set; }
        public string EmailsForReport { get; set; } = "";
        public string EmailsContact { get; set; } = "";
        public string Text1 { get; set; } = "";
        public double? Number1 { get; set; }
        public string Responsible { get; set; }
        public double? PercentComplete { get; set; }
        public string Description { get; set; }
    }

    /// <summary>
    /// Модель данных ресурса
    /// </summary>
    public class ResourceData
    {
        public string Name { get; set; }
        public double Work { get; set; }
        public string Email { get; set; }
    }

    /// <summary>
    /// Модель данных для создания задач в Outlook
    /// </summary>
    public class OutlookTaskData
    {
        public string Subject { get; set; }
        public string Description { get; set; }
        public DateTime? DueDate { get; set; }
        public string AssigneeEmail { get; set; }
        public string Priority { get; set; } = "Normal";
    }

    /// <summary>
    /// Модель данных для истории изменений
    /// </summary>
    public class HistoryChangeData
    {
        public string WBS { get; set; } = "";
        public string TaskName { get; set; } = "";
        public string CodeIzm { get; set; } = "";
        public DateTime? ChangeDate { get; set; }
        public string ChangeType { get; set; } = "";
        public string OldValue { get; set; } = "";
        public string NewValue { get; set; } = "";
        public string Description { get; set; } = "";
    }
} 