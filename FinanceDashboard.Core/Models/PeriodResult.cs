using System;
using System.Collections.Generic;
using System.Text;

namespace FinanceDashboard.Core.Models
{
    public class PeriodResult
    {
        public DateTime StartDate { get; set; }

        public DateTime EndDate { get; set; }

        public string PeriodLabel { get; set; }

        public decimal? Value { get; set; }

        public decimal? PreviousValue { get; set; }

        public decimal? ChangePercentage { get; set; }
    }
}
