namespace FinanceDashboard
{
    partial class DashboardRibbon : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public DashboardRibbon()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

        /// <summary> 
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.tabFinanceDashboard = this.Factory.CreateRibbonTab();
            this.groupDashboard = this.Factory.CreateRibbonGroup();
            this.btnGenerateDashboard = this.Factory.CreateRibbonButton();
            this.tabFinanceDashboard.SuspendLayout();
            this.groupDashboard.SuspendLayout();
            this.SuspendLayout();
            // 
            // tabFinanceDashboard
            // 
            this.tabFinanceDashboard.ControlId.ControlIdType = Microsoft.Office.Tools.Ribbon.RibbonControlIdType.Office;
            this.tabFinanceDashboard.Groups.Add(this.groupDashboard);
            this.tabFinanceDashboard.Label = "Finance Dashboard";
            this.tabFinanceDashboard.Name = "tabFinanceDashboard";
            // 
            // groupDashboard
            // 
            this.groupDashboard.Items.Add(this.btnGenerateDashboard);
            this.groupDashboard.Label = "Dashboard";
            this.groupDashboard.Name = "groupDashboard";
            // 
            // btnGenerateDashboard
            // 
            this.btnGenerateDashboard.Label = "Generate Dashboard";
            this.btnGenerateDashboard.Name = "btnGenerateDashboard";
            this.btnGenerateDashboard.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnGenerateDashboard_Click);
            // 
            // DashboardRibbon
            // 
            this.Name = "DashboardRibbon";
            this.RibbonType = "Microsoft.Excel.Workbook";
            this.Tabs.Add(this.tabFinanceDashboard);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.DashboardRibbon_Load);
            this.tabFinanceDashboard.ResumeLayout(false);
            this.tabFinanceDashboard.PerformLayout();
            this.groupDashboard.ResumeLayout(false);
            this.groupDashboard.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tabFinanceDashboard;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupDashboard;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnGenerateDashboard;
    }

    partial class ThisRibbonCollection
    {
        internal DashboardRibbon DashboardRibbon
        {
            get { return this.GetRibbon<DashboardRibbon>(); }
        }
    }
}
