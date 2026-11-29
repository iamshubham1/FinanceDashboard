
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using FinanceDashboard.Core.Enums;
using FinanceDashboard.Core.Interfaces;
using FinanceDashboard.Core.Models;
using System;
using System.Collections.ObjectModel;

namespace FinanceDashboard.UI.ViewModels
{
    public partial class DashboardViewModel : ObservableObject
    {
        private readonly IDashboardController _dashboardController;

        public DashboardViewModel(IDashboardController dashboardController)
        {
            _dashboardController = dashboardController
                ?? throw new ArgumentNullException(nameof(dashboardController));
        }

        [ObservableProperty]
        private string errorMessage;

        [ObservableProperty]
        private string statusMessage;

        [ObservableProperty]
        private string selectedMetric = "Revenue";

        [ObservableProperty]
        private string selectedSegment = "All";

        [ObservableProperty]
        private string selectedCountry = "All";

        [ObservableProperty]
        private PeriodType selectedPeriod = PeriodType.Monthly;

        [ObservableProperty]
        private int periodCount = 6;

        [ObservableProperty]
        private ChartType selectedChartType = ChartType.Column;

        public ObservableCollection<string> Metrics { get; } =
            new ObservableCollection<string>
            {
                "Loans", "Revenue", "Expenses", "CostToIncome"
            };

        public ObservableCollection<string> Segments { get; } =
            new ObservableCollection<string>
            {
                "All", "Corporate", "Treasury", "Wealth", "Retail"
            };

        public ObservableCollection<string> Countries { get; } =
            new ObservableCollection<string>
            {
                "All", "India", "UK", "USA"
            };

        public ObservableCollection<PeriodType> PeriodTypes { get; } =
            new ObservableCollection<PeriodType>
            {
                PeriodType.Monthly, PeriodType.Quarterly
            };

        public ObservableCollection<ChartType> ChartTypes { get; } =
            new ObservableCollection<ChartType>
            {
                ChartType.Column, ChartType.Line, ChartType.Area
            };

        // Creates the filter from the selected UI values.
        public DashboardFilter CreateFilter()
        {
            return new DashboardFilter
            {
                SelectedMetric = SelectedMetric,
                SelectedSegment = SelectedSegment,
                SelectedCountry = SelectedCountry,
                SelectedPeriod = SelectedPeriod,
                PeriodCount = PeriodCount,
                SelectedChartType = SelectedChartType
            };
        }

        [RelayCommand]
        private void GenerateDashboard()
        {
            ErrorMessage = string.Empty;
            StatusMessage = string.Empty;

            try
            {
                _dashboardController.RefreshDashboard(CreateFilter());
                StatusMessage = "Dashboard generated successfully.";
            }
            catch (Exception ex)
            {
                ErrorMessage = ex.Message;
            }
        }
    }
}
