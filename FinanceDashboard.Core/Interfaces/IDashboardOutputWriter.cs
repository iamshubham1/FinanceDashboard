using System.Collections.Generic;
using FinanceDashboard.Core.Models;

namespace FinanceDashboard.Core.Interfaces
{
    public interface IDashboardOutputWriter
    {
        void WriteDashboard(
            DashboardFilter filter,
            MetricDefinition metric,
            IReadOnlyList<PeriodResult> results);
    }
}