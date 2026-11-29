using FinanceDashboard.Core.Enums;
using System;
using System.Collections.Generic;
using System.Text;

namespace FinanceDashboard.Core.Models
{
    public class MetricDefinition
    {
        public string MetricName { get; set; }

        public string DisplayName { get; set; }

        public MetricValueType ValueType { get; set; }

        // Used for derived metrics such as
        // Cost-to-income percentage.
        public string NumeratorMetric { get; set; }

        public string DenominatorMetric { get; set; }

        public bool IsCalculated { get; set; }
    }
}
