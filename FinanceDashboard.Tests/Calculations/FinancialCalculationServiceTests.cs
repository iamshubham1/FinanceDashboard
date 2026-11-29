
using System;
using System.Collections.Generic;
using System.Linq;
using FinanceDashboard.Core.Calculations;
using FinanceDashboard.Core.Enums;
using FinanceDashboard.Core.Models;
using Xunit;

namespace FinanceDashboard.Tests.Calculations
{
    public class FinancialCalculationServiceTests
    {
        private readonly FinancialCalculationService _service =
            new FinancialCalculationService();

        private readonly List<MetricDefinition> _metrics =
            new List<MetricDefinition>
            {
                new MetricDefinition
                {
                    MetricName = "Loans",
                    DisplayName = "Loans outstanding",
                    ValueType = MetricValueType.Amount
                },
                new MetricDefinition
                {
                    MetricName = "Revenue",
                    DisplayName = "Revenue",
                    ValueType = MetricValueType.Amount
                },
                new MetricDefinition
                {
                    MetricName = "Expenses",
                    DisplayName = "Operating expenses",
                    ValueType = MetricValueType.Amount
                },
                new MetricDefinition
                {
                    MetricName = "CostToIncome",
                    DisplayName = "Cost-to-income %",
                    ValueType = MetricValueType.Percentage,
                    IsCalculated = true,
                    NumeratorMetric = "Expenses",
                    DenominatorMetric = "Revenue"
                }
            };

        [Fact]
        public void E1_Loans_Retail_AllCountries_Quarterly4_ReturnsExpectedValues()
        {
            var filter = new DashboardFilter
            {
                SelectedMetric = "Loans",
                SelectedSegment = "Retail",
                SelectedCountry = "All",
                SelectedPeriod = PeriodType.Quarterly,
                PeriodCount = 4
            };

            var result = _service.Calculate(
                filter, CreateRecords(), _metrics);

            Assert.Equal(
                new decimal[] { 424204m, 437325m, 448003m, 453406m },
                result.Select(x => x.Value.Value).ToArray());
        }

        [Fact]
        public void E2_Revenue_AllSegments_India_Monthly6_ReturnsExpectedValues()
        {
            var filter = new DashboardFilter
            {
                SelectedMetric = "Revenue",
                SelectedSegment = "All",
                SelectedCountry = "India",
                SelectedPeriod = PeriodType.Monthly,
                PeriodCount = 6
            };

            var result = _service.Calculate(
                filter, CreateRecords(), _metrics);

            Assert.Equal(
                new decimal[]
                {
                    10420m, 9833m, 9338m,
                    10295m, 10549m, 10265m
                },
                result.Select(x => x.Value.Value).ToArray());
        }

        [Fact]
        public void E3_CostToIncome_Treasury_India_Quarterly4_ReturnsExpectedValues()
        {
            var filter = new DashboardFilter
            {
                SelectedMetric = "CostToIncome",
                SelectedSegment = "Treasury",
                SelectedCountry = "India",
                SelectedPeriod = PeriodType.Quarterly,
                PeriodCount = 4
            };

            var result = _service.Calculate(
                filter, CreateRecords(), _metrics);

            Assert.Equal(
                new decimal[] { 39.0m, 31.2m, 36.5m, 37.4m },
                result.Select(x =>
                    Math.Round(x.Value.Value, 1)).ToArray());
        }

        [Fact]
        public void E4_CostToIncome_AllSegments_India_Quarterly4_ReturnsExpectedValues()
        {
            var filter = new DashboardFilter
            {
                SelectedMetric = "CostToIncome",
                SelectedSegment = "All",
                SelectedCountry = "India",
                SelectedPeriod = PeriodType.Quarterly,
                PeriodCount = 4
            };

            var result = _service.Calculate(
                filter, CreateRecords(), _metrics);

            Assert.Equal(
                new decimal[] { 57.0m, 56.4m, 57.5m, 56.3m },
                result.Select(x =>
                    Math.Round(x.Value.Value, 1)).ToArray());
        }

        private static List<FinancialRecord> CreateRecords()
        {
            var records = new List<FinancialRecord>();

            DateTime firstMonth = new DateTime(2024, 7, 1);

            // Values are monthly totals from the supplied workbook.
            AddRecord(records, "Corporate", "India", "Expenses",
                new decimal[] {
                    1309,1396,1288,1371,1362,1384,
                    1484,1492,1403,1434,1436,1511
                }, firstMonth);

            AddRecord(records, "Corporate", "India", "Revenue",
                new decimal[] {
                    3667,3233,3549,3297,3460,3120,
                    3565,3213,3272,3605,3566,3709
                }, firstMonth);

            AddRecord(records, "Treasury", "India", "Expenses",
                new decimal[] {
                    340,365,365,341,363,372,
                    353,359,390,391,400,404
                }, firstMonth);

            AddRecord(records, "Treasury", "India", "Revenue",
                new decimal[] {
                    1029,943,775,1128,1296,1030,
                    1321,733,962,1361,1049,781
                }, firstMonth);

            AddRecord(records, "Wealth", "India", "Expenses",
                new decimal[] {
                    507,517,522,500,495,497,
                    537,508,535,557,539,524
                }, firstMonth);

            AddRecord(records, "Wealth", "India", "Revenue",
                new decimal[] {
                    602,590,571,541,526,578,
                    556,621,585,624,607,622
                }, firstMonth);

            AddRecord(records, "Retail", "India", "Expenses",
                new decimal[] {
                    2790,3034,3000,3015,2737,2908,
                    3118,2966,2819,3174,3016,2946
                }, firstMonth);

            AddRecord(records, "Retail", "India", "Revenue",
                new decimal[] {
                    4366,5096,4547,4575,4457,4880,
                    4978,5266,4519,4705,5327,5153
                }, firstMonth);

            // Retail loans across all countries.
            var loans = new FinancialRecord
            {
                Segment = "Retail",
                Country = "USA",
                MetricName = "Loans"
            };

            loans.MonthlyValues[new DateTime(2024, 9, 1)] = 424204m;
            loans.MonthlyValues[new DateTime(2024, 12, 1)] = 437325m;
            loans.MonthlyValues[new DateTime(2025, 3, 1)] = 448003m;
            loans.MonthlyValues[new DateTime(2025, 6, 1)] = 453406m;

            records.Add(loans);

            return records;
        }

        private static void AddRecord(
            List<FinancialRecord> records,
            string segment,
            string country,
            string metric,
            decimal[] values,
            DateTime firstMonth)
        {
            var record = new FinancialRecord
            {
                Segment = segment,
                Country = country,
                MetricName = metric
            };

            for (int i = 0; i < values.Length; i++)
            {
                record.MonthlyValues[
                    firstMonth.AddMonths(i)] = values[i];
            }

            records.Add(record);
        }
    }
}
