using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using FinanceDashboard.Core.Interfaces;
using FinanceDashboard.Core.Models;

namespace FinanceDashboard.Core.Calculations
{
    public sealed class FinancialCalculationService: IFinancialCalculationService
    {
        public IReadOnlyList<PeriodResult> Calculate(DashboardFilter filter, IReadOnlyList<FinancialRecord> records, IReadOnlyList<MetricDefinition> metrics)
        {
            if (filter == null)
                throw new ArgumentNullException(nameof(filter));

            if (records == null)
                throw new ArgumentNullException(nameof(records));

            if (metrics == null)
                throw new ArgumentNullException(nameof(metrics));

            if (filter.PeriodCount <= 0)
                throw new ArgumentException("Period count must be greater than zero.");

            MetricDefinition selectedMetric = metrics.FirstOrDefault(m =>
                string.Equals(m.MetricName, filter.SelectedMetric, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(m.DisplayName, filter.SelectedMetric, StringComparison.OrdinalIgnoreCase));

            if (selectedMetric == null)
            {
                throw new InvalidOperationException("Selected metric was not found: " + filter.SelectedMetric);
            }

            DateTime latestMonth = records
                .Where(r => r.MonthlyValues != null)
                .SelectMany(r => r.MonthlyValues.Keys)
                .DefaultIfEmpty()
                .Max();

            if (latestMonth == default(DateTime))
            {
                throw new InvalidOperationException(
                    "No monthly financial data was found.");
            }

            List<PeriodResult> periods = CreatePeriods(filter, latestMonth);

            foreach (PeriodResult period in periods)
            {
                period.Value = CalculatePeriodValue(
                    selectedMetric,
                    filter,
                    records,
                    period.StartDate,
                    period.EndDate);
            }

            CalculateChanges(periods);

            return periods;
        }

        private static List<PeriodResult> CreatePeriods(DashboardFilter filter, DateTime latestMonth)
        {
            var periods = new List<PeriodResult>();

            if (filter.SelectedPeriod == Enums.PeriodType.Monthly)
            {
                DateTime latest = new DateTime(latestMonth.Year, latestMonth.Month, 1);

                for (int i = filter.PeriodCount - 1; i >= 0; i--)
                {
                    DateTime start = latest.AddMonths(-i);
                    DateTime end = start.AddMonths(1).AddDays(-1);

                    periods.Add(new PeriodResult
                    {
                        StartDate = start,
                        EndDate = end,
                        PeriodLabel = start.ToString(
                            "MMM yy",
                            CultureInfo.InvariantCulture)
                    });
                }
            }
            else
            {
                int quarterStartMonth = ((latestMonth.Month - 1) / 3) * 3 + 1;

                DateTime latestQuarter = new DateTime(latestMonth.Year, quarterStartMonth, 1);

                for (int i = filter.PeriodCount - 1; i >= 0; i--)
                {
                    DateTime start = latestQuarter.AddMonths(-3 * i);
                    DateTime end = start.AddMonths(3).AddDays(-1);
                    int quarterNumber = ((start.Month - 1) / 3) + 1;

                    periods.Add(new PeriodResult
                    {
                        StartDate = start,
                        EndDate = end,
                        PeriodLabel = "Q"
                            + quarterNumber
                            + " "
                            + start.ToString(
                                "yy",
                                CultureInfo.InvariantCulture)
                    });
                }
            }

            return periods;
        }

        private static decimal? CalculatePeriodValue(
            MetricDefinition metric,
            DashboardFilter filter,
            IReadOnlyList<FinancialRecord> records,
            DateTime startDate,
            DateTime endDate)
        {
            if (!metric.IsCalculated)
            {
                // Loans are balances, so use the period-end value.
                bool isBalanceMetric = string.Equals(
                    metric.MetricName,
                    "Loans",
                    StringComparison.OrdinalIgnoreCase);

                return AggregateMetric(
                    records,
                    metric.MetricName,
                    filter.SelectedSegment,
                    filter.SelectedCountry,
                    startDate,
                    endDate,
                    isBalanceMetric);
            }

            return CalculateCostToIncome(
                metric,
                filter,
                records,
                startDate,
                endDate);
        }

        private static decimal? CalculateCostToIncome(
            MetricDefinition metric,
            DashboardFilter filter,
            IReadOnlyList<FinancialRecord> records,
            DateTime startDate,
            DateTime endDate)
        {
            if (string.Equals(
                filter.SelectedSegment,
                "All",
                StringComparison.OrdinalIgnoreCase))
            {
                // Assignment-specific E4 rule:
                // calculate each segment's ratio, then average
                // the valid segment-level ratios.

                var segments = records
                    .Where(r => Matches(
                        r.Country,
                        filter.SelectedCountry))
                    .Where(r =>
                        string.Equals(
                            r.MetricName,
                            metric.NumeratorMetric,
                            StringComparison.OrdinalIgnoreCase)
                        ||
                        string.Equals(
                            r.MetricName,
                            metric.DenominatorMetric,
                            StringComparison.OrdinalIgnoreCase))
                    .Select(r => r.Segment)
                    .Distinct(StringComparer.OrdinalIgnoreCase);

                var ratios = new List<decimal>();

                foreach (string segment in segments)
                {
                    decimal? expenses = AggregateMetric(
                        records,
                        metric.NumeratorMetric,
                        segment,
                        filter.SelectedCountry,
                        startDate,
                        endDate,
                        false);

                    decimal? revenue = AggregateMetric(
                        records,
                        metric.DenominatorMetric,
                        segment,
                        filter.SelectedCountry,
                        startDate,
                        endDate,
                        false);

                    decimal? ratio = CalculateRatio(
                        expenses,
                        revenue);

                    if (ratio.HasValue)
                        ratios.Add(ratio.Value);
                }

                if (ratios.Count == 0)
                    return null;

                return ratios.Average();
            }

            // A specific segment uses total expenses / total revenue.
            decimal? totalExpenses = AggregateMetric(
                records,
                metric.NumeratorMetric,
                filter.SelectedSegment,
                filter.SelectedCountry,
                startDate,
                endDate,
                false);

            decimal? totalRevenue = AggregateMetric(
                records,
                metric.DenominatorMetric,
                filter.SelectedSegment,
                filter.SelectedCountry,
                startDate,
                endDate,
                false);

            return CalculateRatio(totalExpenses, totalRevenue);
        }

        private static decimal? CalculateRatio(
            decimal? numerator,
            decimal? denominator)
        {
            if (!numerator.HasValue ||
                !denominator.HasValue ||
                denominator.Value == 0)
            {
                return null;
            }

            return numerator.Value / denominator.Value * 100m;
        }

        private static decimal? AggregateMetric(IReadOnlyList<FinancialRecord> records, string metricName, string segment, string country, DateTime startDate, DateTime endDate, bool usePeriodEndValue)
        {
            IEnumerable<FinancialRecord> matchingRecords =
                records.Where(r =>
                    string.Equals(
                        r.MetricName,
                        metricName,
                        StringComparison.OrdinalIgnoreCase)
                    &&
                    Matches(r.Segment, segment)
                    &&
                    Matches(r.Country, country));

            decimal total = 0m;
            bool hasValue = false;

            if (usePeriodEndValue)
            {
                // For a balance metric, use the last month
                // of the selected period.
                DateTime periodEndMonth = new DateTime(
                    endDate.Year,
                    endDate.Month,
                    1);

                foreach (FinancialRecord record in matchingRecords)
                {
                    if (record.MonthlyValues == null)
                        continue;

                    if (record.MonthlyValues.TryGetValue(
                        periodEndMonth,
                        out decimal? value)
                        && value.HasValue)
                    {
                        total += value.Value;
                        hasValue = true;
                    }
                }
            }
            else
            {
                // For flow metrics, sum all monthly values
                // within the selected period.
                foreach (FinancialRecord record in matchingRecords)
                {
                    if (record.MonthlyValues == null)
                        continue;

                    DateTime month = new DateTime(
                        startDate.Year,
                        startDate.Month,
                        1);

                    DateTime lastMonth = new DateTime(
                        endDate.Year,
                        endDate.Month,
                        1);

                    while (month <= lastMonth)
                    {
                        if (record.MonthlyValues.TryGetValue(
                            month,
                            out decimal? value)
                            && value.HasValue)
                        {
                            total += value.Value;
                            hasValue = true;
                        }

                        month = month.AddMonths(1);
                    }
                }
            }

            return hasValue ? total : (decimal?)null;
        }

        private static bool Matches(
            string actual,
            string selected)
        {
            return string.IsNullOrWhiteSpace(selected)
                || string.Equals(
                    selected,
                    "All",
                    StringComparison.OrdinalIgnoreCase)
                || string.Equals(
                    actual,
                    selected,
                    StringComparison.OrdinalIgnoreCase);
        }

        private static void CalculateChanges(
            List<PeriodResult> periods)
        {
            for (int i = 0; i < periods.Count; i++)
            {
                if (i == 0)
                    continue;

                decimal? previous = periods[i - 1].Value;
                decimal? current = periods[i].Value;

                periods[i].PreviousValue = previous;

                if (previous.HasValue &&
                    current.HasValue &&
                    previous.Value != 0)
                {
                    periods[i].ChangePercentage =
                        (current.Value - previous.Value)
                        / Math.Abs(previous.Value) * 100m;
                }
            }
        }
    }
}
