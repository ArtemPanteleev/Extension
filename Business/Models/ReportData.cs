using System;
using System.Collections.Generic;

namespace ProjectAddIn_Vega_v._1.Business.Models
{
    /// <summary>
    /// Модель данных для отчета
    /// </summary>
    public class ReportData
    {
        public string NumKHR { get; set; } = "";
        public string NumOrder { get; set; } = "";
        public string Responsible { get; set; } = "";
        public string Otdel { get; set; } = "";
        public string BasePlan { get; set; } = "";
        public DateTime ReportDate { get; set; } = DateTime.Today;
        public DateTime? StartDate { get; set; }
        public DateTime? EndDate { get; set; }
        public List<TaskData> Tasks { get; set; } = new List<TaskData>();
    }
} 