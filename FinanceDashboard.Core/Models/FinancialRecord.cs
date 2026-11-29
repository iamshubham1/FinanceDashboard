using System;
using System.Collections.Generic;
using System.Text;

namespace FinanceDashboard.Core.Models
{
    public class FinancialRecord
    {
        public string Segment { get; set; }
        public string Country { get; set; }
        public string MetricName { get; set; }

        // Key = First day of month
        // Value = Financial amount or percentage
        // Null = Missing observation
        public Dictionary<DateTime, decimal?> MonthlyValues
        {
            get;
            set;
        } = new Dictionary<DateTime, decimal?>();
    }
}
