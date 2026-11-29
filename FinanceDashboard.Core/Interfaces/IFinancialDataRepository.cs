using FinanceDashboard.Core.Models;
using System;
using System.Collections.Generic;
using System.Text;

namespace FinanceDashboard.Core.Interfaces
{
    public interface IFinancialDataRepository
    {
        IReadOnlyList<FinancialRecord> GetFinancialRecords();

        IReadOnlyList<MetricDefinition> GetMetricDefinitions();
    }
}
