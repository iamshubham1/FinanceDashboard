using FinanceDashboard.Bootstrap;
using FinanceDashboard.Core.Models;
using FinanceDashboard.UI;
using Microsoft.Extensions.DependencyInjection;
using System;

namespace FinanceDashboard
{
    public partial class ThisAddIn
    {
        private DashboardHostControl _dashboardHostControl;

        private Microsoft.Office.Tools.CustomTaskPane _dashboardTaskPane;
        private ServiceProvider _serviceProvider;
        private DashboardController _dashboardController;
        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            _serviceProvider = DependencyConfig.ConfigureServices();
            _dashboardHostControl = _serviceProvider.GetRequiredService<DashboardHostControl>();
            _dashboardTaskPane = this.CustomTaskPanes.Add(_dashboardHostControl, "Finance Dashboard");
            _dashboardTaskPane.Width = 350;
            _dashboardTaskPane.Visible = false;
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            if (_dashboardTaskPane != null)
            {
                this.CustomTaskPanes.Remove(_dashboardTaskPane);
                _dashboardTaskPane = null;
            }

            if (_dashboardHostControl != null)
            {
                _dashboardHostControl.Dispose();
                _dashboardHostControl = null;
            }
            _serviceProvider?.Dispose();
        }

        public void ToggleDashboardTaskPane()
        {
            if (_dashboardTaskPane == null)
                return;

            _dashboardTaskPane.Visible = !_dashboardTaskPane.Visible;
        }

        internal void RefreshDashboard(DashboardFilter filter)
        {
            if (_dashboardController == null)
            {
                throw new InvalidOperationException(
                    "Dashboard services have not been initialized.");
            }

            _dashboardController.RefreshDashboard(filter);
        }

        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        #endregion
    }
}
