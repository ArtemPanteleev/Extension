using System;
using System.Collections.Generic;

namespace ProjectAddIn_Vega_v._1.Business.Models
{
    /// <summary>
    /// Модель данных для проекта
    /// </summary>
    public class ProjectData
    {
        public string Name { get; set; } = "";
        public DateTime StartDate { get; set; } = DateTime.MinValue;
        public DateTime FinishDate { get; set; } = DateTime.MinValue;
        public List<TaskData> Tasks { get; set; } = new List<TaskData>();
        public List<string> BasePlans { get; set; } = new List<string>();
    }
} 