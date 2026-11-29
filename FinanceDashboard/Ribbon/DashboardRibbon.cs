using FinanceDashboard.Core.Enums;
using FinanceDashboard.Core.Models;
using Microsoft.Office.Tools.Ribbon;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace FinanceDashboard
{
    public partial class DashboardRibbon
    {
        private void DashboardRibbon_Load(object sender, RibbonUIEventArgs e)
        {

        }

        private void btnGenerateDashboard_Click(object sender,RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.ToggleDashboardTaskPane();
        }
    }
}
