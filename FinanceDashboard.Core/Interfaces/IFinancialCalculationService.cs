using FinanceDashboard.Core.Models;
using System;
using System.Collections.Generic;
using System.Text;

namespace FinanceDashboard.Core.Interfaces
{
    public interface IFinancialCalculationService
    {
        IReadOnlyList<PeriodResult> Calculate(
            DashboardFilter filter,
            IReadOnlyList<FinancialRecord> records,
            IReadOnlyList<MetricDefinition> metrics);
    }
}
