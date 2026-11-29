using FinanceDashboard.Core.Models;

namespace FinanceDashboard.Core.Interfaces
{
    public interface IDashboardController
    {
        void RefreshDashboard(DashboardFilter filter);
    }
}