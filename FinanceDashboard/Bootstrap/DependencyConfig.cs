using FinanceDashboard.Core.Calculations;
using FinanceDashboard.Core.Interfaces;
using FinanceDashboard.Infrastructure.Charts;
using FinanceDashboard.Infrastructure.Excel.Helpers;
using FinanceDashboard.Infrastructure.Excel.Repositories;
using FinanceDashboard.UI;
using Microsoft.Extensions.DependencyInjection;
using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace FinanceDashboard.Bootstrap
{
    public static class DependencyConfig
    {
        public static ServiceProvider ConfigureServices()
        {
            var services = new ServiceCollection();

            // Excel workbook provider.
            services.AddSingleton<Func<Excel.Workbook>>(provider => () => Globals.ThisAddIn.Application.ActiveWorkbook);

            // Excel infrastructure.
            services.AddSingleton<ExcelWorkbookReader>();

            services.AddSingleton<IFinancialDataRepository, ExcelDataRepository>();

            services.AddSingleton<IDashboardOutputWriter, ExcelDashboardWriter>();
            // Core business logic.
            services.AddSingleton<IFinancialCalculationService, FinancialCalculationService>();

            // Dashboard orchestration.
            services.AddSingleton<IDashboardController, DashboardController>();

            services.AddSingleton<DashboardHostControl>();

            return services.BuildServiceProvider();
        }
    }
}