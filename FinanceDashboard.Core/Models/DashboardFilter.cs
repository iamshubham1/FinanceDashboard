using FinanceDashboard.Core.Enums;
namespace FinanceDashboard.Core.Models
{
    public class DashboardFilter
    {
        public string SelectedMetric { get; set; }

        public string SelectedSegment { get; set; } = "All";

        public string SelectedCountry { get; set; } = "All";

        public PeriodType SelectedPeriod { get; set; }
            = PeriodType.Monthly;

        public int PeriodCount { get; set; } = 6;

        public ChartType SelectedChartType { get; set; }
            = ChartType.Column;
    }
}
