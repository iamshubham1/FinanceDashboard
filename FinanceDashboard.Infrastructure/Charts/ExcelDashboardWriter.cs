
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using FinanceDashboard.Core.Enums;
using FinanceDashboard.Core.Interfaces;
using FinanceDashboard.Core.Models;
using ExcelInterop = global::Microsoft.Office.Interop.Excel;

namespace FinanceDashboard.Infrastructure.Charts
{
    public sealed class ExcelDashboardWriter : IDashboardOutputWriter
    {
        private readonly Func<ExcelInterop.Workbook> _workbookProvider;

        public ExcelDashboardWriter(
            Func<ExcelInterop.Workbook> workbookProvider)
        {
            _workbookProvider = workbookProvider
                ?? throw new ArgumentNullException(
                    nameof(workbookProvider));
        }

        public void WriteDashboard(
            DashboardFilter filter,
            MetricDefinition metric,
            IReadOnlyList<PeriodResult> results)
        {
            if (filter == null)
                throw new ArgumentNullException(nameof(filter));

            if (metric == null)
                throw new ArgumentNullException(nameof(metric));

            if (results == null)
                throw new ArgumentNullException(nameof(results));

            if (results.Count == 0)
                throw new InvalidOperationException(
                    "There are no results to display.");

            ExcelInterop.Workbook workbook = _workbookProvider();

            if (workbook == null)
                throw new InvalidOperationException(
                    "No active Excel workbook found.");

            ExcelInterop.Sheets worksheets = null;
            ExcelInterop.Worksheet worksheet = null;

            ExcelInterop.Range usedRange = null;
            ExcelInterop.Range outputRange = null;
            ExcelInterop.Range chartRange = null;
            ExcelInterop.Range columnsRange = null;

            ExcelInterop.ChartObjects chartObjects = null;
            ExcelInterop.ChartObject chartObject = null;
            ExcelInterop.Chart chart = null;
            ExcelInterop.Axis valueAxis = null;

            try
            {
                worksheets = workbook.Worksheets;

                worksheet = worksheets["Dashboard"]
                    as ExcelInterop.Worksheet;

                if (worksheet == null)
                    throw new InvalidOperationException(
                        "Dashboard worksheet was not found.");

                // Clear only the Dashboard worksheet.
                usedRange = worksheet.UsedRange;
                usedRange.ClearContents();

                // Remove existing charts from Dashboard.
                chartObjects = worksheet.ChartObjects(
                    Type.Missing) as ExcelInterop.ChartObjects;

                if (chartObjects != null)
                {
                    for (int i = chartObjects.Count; i >= 1; i--)
                    {
                        ExcelInterop.ChartObject existingChart = null;

                        try
                        {
                            existingChart =
                                chartObjects.Item(i)
                                as ExcelInterop.ChartObject;

                            if (existingChart != null)
                                existingChart.Delete();
                        }
                        finally
                        {
                            ReleaseComObject(existingChart);
                        }
                    }
                }

                // Dashboard heading and selected filters.
                worksheet.Range["A1"].Value2 =
                    metric.DisplayName;

                worksheet.Range["A2"].Value2 =
                    "Segment: " + filter.SelectedSegment
                    + " | Country: " + filter.SelectedCountry
                    + " | Period: " + filter.SelectedPeriod
                    + " | Period count: " + filter.PeriodCount;

                // Prepare output table.
                object[,] data = new object[results.Count + 1, 4];

                data[0, 0] = "Period";
                data[0, 1] = metric.DisplayName;
                data[0, 2] = "Previous period";
                data[0, 3] = "Change (%)";

                for (int i = 0; i < results.Count; i++)
                {
                    PeriodResult result = results[i];

                    data[i + 1, 0] = result.PeriodLabel;

                    data[i + 1, 1] = result.Value.HasValue
                        ? (object)result.Value.Value
                        : null;

                    data[i + 1, 2] = result.PreviousValue.HasValue
                        ? (object)result.PreviousValue.Value
                        : null;

                    data[i + 1, 3] = result.ChangePercentage.HasValue
                        ? (object)result.ChangePercentage.Value
                        : null;
                }

                int lastRow = results.Count + 4;

                string lastRowAddress =
                    lastRow.ToString(CultureInfo.InvariantCulture);

                // Write output table.
                outputRange = worksheet.Range[
                    "A4",
                    "D" + lastRowAddress];

                outputRange.Value2 = data;

                // Format table headers.
                worksheet.Range["A4", "D4"].Font.Bold = true;

                // Format metric values.
                worksheet.Range[
                    "B5",
                    "C" + lastRowAddress
                ].NumberFormat =
                    metric.ValueType == MetricValueType.Percentage
                        ? "0.0\"%\""
                        : "#,##0.0";

                // Format percentage change.
                worksheet.Range[
                    "D5",
                    "D" + lastRowAddress
                ].NumberFormat = "0.0\"%\"";

                // Auto-fit dashboard columns.
                columnsRange = worksheet.Range["A:D"];
                columnsRange.Columns.AutoFit();

                // Create chart.
                chartObject = chartObjects.Add(
                    350,
                    40,
                    650,
                    360);

                chart = chartObject.Chart;

                chartRange = worksheet.Range[
                    "A4",
                    "B" + lastRowAddress];

                chart.SetSourceData(chartRange);

                chart.ChartType = GetExcelChartType(
                    filter.SelectedChartType);

                chart.HasTitle = true;
                chart.ChartTitle.Text = metric.DisplayName;

                chart.HasLegend = false;

                // Format chart value axis.
                valueAxis = chart.Axes(
                    ExcelInterop.XlAxisType.xlValue,
                    ExcelInterop.XlAxisGroup.xlPrimary)
                    as ExcelInterop.Axis;

                if (valueAxis != null)
                {
                    valueAxis.TickLabels.NumberFormat =
                        metric.ValueType == MetricValueType.Percentage
                            ? "0.0\"%\""
                            : "#,##0.0";
                }
            }
            finally
            {
                // Release COM objects in reverse acquisition order.
                ReleaseComObject(valueAxis);
                ReleaseComObject(chartRange);
                ReleaseComObject(chart);
                ReleaseComObject(chartObject);
                ReleaseComObject(chartObjects);
                ReleaseComObject(columnsRange);
                ReleaseComObject(outputRange);
                ReleaseComObject(usedRange);
                ReleaseComObject(worksheet);
                ReleaseComObject(worksheets);
            }
        }

        private static ExcelInterop.XlChartType GetExcelChartType(
            ChartType chartType)
        {
            switch (chartType)
            {
                case ChartType.Line:
                    return ExcelInterop.XlChartType.xlLine;

                case ChartType.Area:
                    return ExcelInterop.XlChartType.xlArea;

                case ChartType.Column:
                default:
                    return ExcelInterop.XlChartType.xlColumnClustered;
            }
        }

        private static void ReleaseComObject(object comObject)
        {
            if (comObject != null &&
                Marshal.IsComObject(comObject))
            {
                Marshal.ReleaseComObject(comObject);
            }
        }
    }
}
