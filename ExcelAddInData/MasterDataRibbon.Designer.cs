namespace ExcelAddInData
{
    partial class MasterDataRibbon : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public MasterDataRibbon()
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
            Microsoft.Office.Tools.Ribbon.RibbonDropDownItem ribbonDropDownItemImpl1 = this.Factory.CreateRibbonDropDownItem();
            Microsoft.Office.Tools.Ribbon.RibbonDropDownItem ribbonDropDownItemImpl2 = this.Factory.CreateRibbonDropDownItem();
            this.MasterData = this.Factory.CreateRibbonTab();
            this.group1 = this.Factory.CreateRibbonGroup();
            this.export = this.Factory.CreateRibbonButton();
            this.import = this.Factory.CreateRibbonButton();
            this.group2 = this.Factory.CreateRibbonGroup();
            this.Data = this.Factory.CreateRibbonDropDown();
            this.MasterData.SuspendLayout();
            this.group1.SuspendLayout();
            this.group2.SuspendLayout();
            this.SuspendLayout();
            // 
            // MasterData
            // 
            this.MasterData.Groups.Add(this.group1);
            this.MasterData.Groups.Add(this.group2);
            this.MasterData.Label = "MasterData";
            this.MasterData.Name = "MasterData";
            // 
            // group1
            // 
            this.group1.Items.Add(this.export);
            this.group1.Items.Add(this.import);
            this.group1.Label = "Ra vao du lieu";
            this.group1.Name = "group1";
            // 
            // export
            // 
            this.export.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.export.Label = "export";
            this.export.Name = "export";
            this.export.ShowImage = true;
            this.export.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.export_Click);
            // 
            // import
            // 
            this.import.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.import.Label = "import";
            this.import.Name = "import";
            this.import.ShowImage = true;
            this.import.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.import_Click);
            // 
            // group2
            // 
            this.group2.Items.Add(this.Data);
            this.group2.Name = "group2";
            // 
            // Data
            // 
            ribbonDropDownItemImpl1.Label = "Customer";
            ribbonDropDownItemImpl2.Label = "Port";
            this.Data.Items.Add(ribbonDropDownItemImpl1);
            this.Data.Items.Add(ribbonDropDownItemImpl2);
            this.Data.Label = "Data";
            this.Data.Name = "Data";
            this.Data.SelectionChanged += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.Data_SelectionChanged);
            // 
            // MasterDataRibbon
            // 
            this.Name = "MasterDataRibbon";
            this.RibbonType = "Microsoft.Excel.Workbook";
            this.Tabs.Add(this.MasterData);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.MasterDataRibbon_Load);
            this.MasterData.ResumeLayout(false);
            this.MasterData.PerformLayout();
            this.group1.ResumeLayout(false);
            this.group1.PerformLayout();
            this.group2.ResumeLayout(false);
            this.group2.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab MasterData;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton export;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton import;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group2;
        internal Microsoft.Office.Tools.Ribbon.RibbonDropDown Data;
    }

    partial class ThisRibbonCollection
    {
        internal MasterDataRibbon MasterDataRibbon
        {
            get { return this.GetRibbon<MasterDataRibbon>(); }
        }
    }
}
