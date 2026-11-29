using System;
using System.Linq;
using FinanceDashboard.Core.Interfaces;
using FinanceDashboard.Core.Models;

namespace FinanceDashboard.Bootstrap
{
    public sealed class DashboardController : IDashboardController
    {
        private readonly IFinancialDataRepository _repository;
        private readonly IFinancialCalculationService _calculationService;
        private readonly IDashboardOutputWriter _outputWriter;

        public DashboardController(IFinancialDataRepository repository, IFinancialCalculationService calculationService, IDashboardOutputWriter outputWriter)
        {
            _repository = repository;
            _calculationService = calculationService;
            _outputWriter = outputWriter;
        }

        public void RefreshDashboard(DashboardFilter filter)
        {
            if (filter == null)
                throw new ArgumentNullException(nameof(filter));

            // 1. Read workbook data.
            var records = _repository.GetFinancialRecords();
            var metrics = _repository.GetMetricDefinitions();

            // 2. Find selected metric.
            var selectedMetric = metrics.FirstOrDefault(m =>
                string.Equals(
                    m.MetricName,
                    filter.SelectedMetric,
                    StringComparison.OrdinalIgnoreCase)
                ||
                string.Equals(
                    m.DisplayName,
                    filter.SelectedMetric,
                    StringComparison.OrdinalIgnoreCase));

            if (selectedMetric == null)
            {
                throw new InvalidOperationException(
                    "Selected metric was not found: "
                    + filter.SelectedMetric);
            }

            // 3. Calculate results.
            var results = _calculationService.Calculate(
                filter,
                records,
                metrics);

            // 4. Write results and chart to Dashboard.
            _outputWriter.WriteDashboard(
                filter,
                selectedMetric,
                results);
        }
    }
}