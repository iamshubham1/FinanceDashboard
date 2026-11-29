
using System;
using System.Collections.Generic;
using System.Globalization;
using FinanceDashboard.Core.Enums;
using FinanceDashboard.Core.Interfaces;
using FinanceDashboard.Core.Models;
using FinanceDashboard.Infrastructure.Excel.Helpers;

namespace FinanceDashboard.Infrastructure.Excel.Repositories
{
    public sealed class ExcelDataRepository : IFinancialDataRepository
    {
        private readonly ExcelWorkbookReader _reader;

        public ExcelDataRepository(ExcelWorkbookReader reader)
        {
            _reader = reader ?? throw new ArgumentNullException(nameof(reader));
        }

        public IReadOnlyList<FinancialRecord> GetFinancialRecords()
        {
            object[,] data = _reader.ReadUsedRange("Financials");

            if (data.GetLength(0) < 2)
                throw new InvalidOperationException("Financials sheet does not contain any data rows.");

            var headers = GetHeaderMap(data);

            int segmentColumn = GetRequiredColumn(headers, "Segment");
            int countryColumn = GetRequiredColumn(headers, "Country");
            int metricColumn = GetRequiredColumn(headers, "Metric");

            var monthlyColumns = new Dictionary<int, DateTime>();

            for (int column = 0; column < data.GetLength(1); column++)
            {
                string header = Convert.ToString(data[0, column],CultureInfo.InvariantCulture);

                if (TryParseMonthHeader(header, out DateTime month))
                    monthlyColumns[column] = month;
            }

            if (monthlyColumns.Count == 0)
                throw new InvalidOperationException(
                    "No monthly columns such as 2023M01 were found.");

            var records = new List<FinancialRecord>();

            for (int row = 1; row < data.GetLength(0); row++)
            {
                string? segment = GetCellText(data, row, segmentColumn);
                string? country = GetCellText(data, row, countryColumn);
                string? metric = GetCellText(data, row, metricColumn);

                if (string.IsNullOrWhiteSpace(segment) ||
                    string.IsNullOrWhiteSpace(country) ||
                    string.IsNullOrWhiteSpace(metric))
                {
                    continue;
                }

                var record = new FinancialRecord
                {
                    Segment = segment!.Trim(),
                    Country = country!.Trim(),
                    MetricName = metric!.Trim()
                };

                foreach (var monthlyColumn in monthlyColumns)
                {
                    decimal? value = GetNullableDecimal(data[row, monthlyColumn.Key]);

                    record.MonthlyValues[monthlyColumn.Value] = value;
                }

                records.Add(record);
            }

            return records;
        }

        public IReadOnlyList<MetricDefinition> GetMetricDefinitions()
        {
            object[,] data = _reader.ReadUsedRange("Metrics");

            if (data.GetLength(0) < 2)
                throw new InvalidOperationException(
                    "Metrics sheet does not contain any definitions.");

            var headers = GetHeaderMap(data);

            int metricColumn = GetRequiredColumn(headers, "Metric");
            int displayNameColumn =
                GetRequiredColumn(headers, "Display Name");
            int shownAsColumn = GetRequiredColumn(headers, "Shown as");
            int calculatedFromColumn =
                GetRequiredColumn(headers, "Calculated from");

            var definitions = new List<MetricDefinition>();

            for (int row = 1; row < data.GetLength(0); row++)
            {
                string? metricName = GetCellText(data, row, metricColumn);

                if (string.IsNullOrWhiteSpace(metricName))
                    continue;

                string? displayName = GetCellText(data, row, displayNameColumn);
                string? shownAs = GetCellText(data, row, shownAsColumn);
                string? calculatedFrom = GetCellText(data, row, calculatedFromColumn);

                bool isCalculated = !string.IsNullOrWhiteSpace(calculatedFrom);

                string? numeratorMetric = null;
                string? denominatorMetric = null;

                if (isCalculated)
                {
                    if (!string.IsNullOrEmpty(calculatedFrom))
                    {
                        string[] components = calculatedFrom!.Split(new[] { " and " }, StringSplitOptions.RemoveEmptyEntries);

                        if (components.Length == 2)
                        {
                            numeratorMetric = components[0].Trim();
                            denominatorMetric = components[1].Trim();
                        }
                        else
                        {
                            throw new InvalidOperationException(
                                "Unexpected calculation definition for metric: "
                                + metricName);
                        }
                    }
                }

                definitions.Add(new MetricDefinition
                {
                    MetricName = metricName?? string.Empty.Trim(),
                    DisplayName = displayName?? string.Empty.Trim(),
                    ValueType = string.Equals(
                        shownAs,
                        "Percent",
                        StringComparison.OrdinalIgnoreCase)
                            ? MetricValueType.Percentage
                            : MetricValueType.Amount,
                    NumeratorMetric = numeratorMetric ?? string.Empty,
                    DenominatorMetric = denominatorMetric ?? string.Empty,
                    IsCalculated = isCalculated
                });
            }

            return definitions;
        }

        private static Dictionary<string, int> GetHeaderMap(object[,] data)
        {
            var headers = new Dictionary<string, int>(
                StringComparer.OrdinalIgnoreCase);

            for (int column = 0; column < data.GetLength(1); column++)
            {
                string header = Convert.ToString(
                    data[0, column],
                    CultureInfo.InvariantCulture);

                if (!string.IsNullOrWhiteSpace(header) &&
                    !headers.ContainsKey(header.Trim()))
                {
                    headers.Add(header.Trim(), column);
                }
            }

            return headers;
        }

        private static int GetRequiredColumn(
            Dictionary<string, int> headers,
            string columnName)
        {
            if (!headers.TryGetValue(columnName, out int column))
            {
                throw new InvalidOperationException(
                    "Required column '" + columnName + "' was not found.");
            }

            return column;
        }

        private static string? GetCellText(object[,] data, int row, int column)
        {
            return Convert.ToString(data[row, column], CultureInfo.InvariantCulture)?.Trim();
        }

        private static bool TryParseMonthHeader(string header, out DateTime month)
        {
            month = DateTime.MinValue;

            if (string.IsNullOrWhiteSpace(header))
                return false;

            return DateTime.TryParseExact(header.Trim(), "yyyy'M'MM", CultureInfo.InvariantCulture, DateTimeStyles.None, out month);
        }

        private static decimal? GetNullableDecimal(object value)
        {
            if (value == null)
                return null;

            string text = Convert.ToString(value, CultureInfo.InvariantCulture);

            if (string.IsNullOrWhiteSpace(text))
                return null;

            if (decimal.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal result))
                return result;

            throw new InvalidOperationException(
                "Invalid financial value found in workbook: " + text);
        }
    }
}
