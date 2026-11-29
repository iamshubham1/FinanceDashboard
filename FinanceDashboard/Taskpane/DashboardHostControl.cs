using FinanceDashboard.Core.Interfaces;
using FinanceDashboard.Core.Models;
using FinanceDashboard.UI.ViewModels;
using FinanceDashboard.UI.Views;
using System;
using System.Windows.Forms;
using System.Windows.Forms.Integration;

namespace FinanceDashboard.UI
{
    public partial class DashboardHostControl : UserControl
    {
        private readonly DashboardViewModel _viewModel;

        public event Action<DashboardFilter>  DashboardRequested;
        public DashboardHostControl(IDashboardController dashboardController)
        {
            InitializeComponent();

            _viewModel = new DashboardViewModel(dashboardController);

            var dashboardView = new DashboardView
            {
                DataContext = _viewModel
            };

            var elementHost = new ElementHost
            {
                Dock = DockStyle.Fill,
                Child = dashboardView
            };

            Controls.Add(elementHost);
        }
    }
}
