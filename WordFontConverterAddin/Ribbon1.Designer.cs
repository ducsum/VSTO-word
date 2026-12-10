namespace WordFontConverterAddin
{
    partial class Ribbon1 : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public Ribbon1()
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Ribbon1));
            this.tab1 = this.Factory.CreateRibbonTab();
            this.Format = this.Factory.CreateRibbonGroup();
            this.Format2 = this.Factory.CreateRibbonGroup();
            this.grpDMY = this.Factory.CreateRibbonGroup();
            this.grpChu_ky = this.Factory.CreateRibbonGroup();
            this.grpLayout = this.Factory.CreateRibbonGroup();
            this.grpContents = this.Factory.CreateRibbonGroup();
            this.btnConvert = this.Factory.CreateRibbonButton();
            this.btnBnW = this.Factory.CreateRibbonButton();
            this.btnTimes14 = this.Factory.CreateRibbonButton();
            this.btnTimes13 = this.Factory.CreateRibbonButton();
            this.btnSpace1 = this.Factory.CreateRibbonButton();
            this.btnSpacing1_15 = this.Factory.CreateRibbonButton();
            this.btnSpacingUser = this.Factory.CreateRibbonButton();
            this.btnL0_R0 = this.Factory.CreateRibbonButton();
            this.btnL10_R0 = this.Factory.CreateRibbonButton();
            this.btnHN_DMY = this.Factory.CreateRibbonButton();
            this.btnDMY = this.Factory.CreateRibbonButton();
            this.btnshort_DMY = this.Factory.CreateRibbonButton();
            this.btnTP_B8 = this.Factory.CreateRibbonButton();
            this.btnPP_B8 = this.Factory.CreateRibbonButton();
            this.btnKTCN_Tang = this.Factory.CreateRibbonButton();
            this.btnKTCN_Hao = this.Factory.CreateRibbonButton();
            this.btnGiamdoc = this.Factory.CreateRibbonButton();
            this.btnThoDuc = this.Factory.CreateRibbonButton();
            this.btnKhuatDung = this.Factory.CreateRibbonButton();
            this.btnLayout = this.Factory.CreateRibbonButton();
            this.btnPageNumber = this.Factory.CreateRibbonButton();
            this.btnA4ngang = this.Factory.CreateRibbonButton();
            this.btnSetAll = this.Factory.CreateRibbonButton();
            this.btnOneRowSign = this.Factory.CreateRibbonButton();
            this.btnNormal = this.Factory.CreateRibbonButton();
            this.btnTieuDe = this.Factory.CreateRibbonButton();
            this.btnTieuDeDonVi = this.Factory.CreateRibbonButton();
            this.btnNoiNhan = this.Factory.CreateRibbonButton();
            this.btnStyleBCTK = this.Factory.CreateRibbonButton();
            this.btnSetFirgure = this.Factory.CreateRibbonButton();
            this.btnCreateToc = this.Factory.CreateRibbonButton();
            this.tab1.SuspendLayout();
            this.Format.SuspendLayout();
            this.Format2.SuspendLayout();
            this.grpDMY.SuspendLayout();
            this.grpChu_ky.SuspendLayout();
            this.grpLayout.SuspendLayout();
            this.grpContents.SuspendLayout();
            this.SuspendLayout();
            // 
            // tab1
            // 
            this.tab1.ControlId.ControlIdType = Microsoft.Office.Tools.Ribbon.RibbonControlIdType.Office;
            this.tab1.Groups.Add(this.Format);
            this.tab1.Groups.Add(this.Format2);
            this.tab1.Groups.Add(this.grpDMY);
            this.tab1.Groups.Add(this.grpChu_ky);
            this.tab1.Groups.Add(this.grpLayout);
            this.tab1.Groups.Add(this.grpContents);
            this.tab1.Label = "Sum_coder";
            this.tab1.Name = "tab1";
            // 
            // Format
            // 
            this.Format.Items.Add(this.btnConvert);
            this.Format.Items.Add(this.btnBnW);
            this.Format.Items.Add(this.btnTimes14);
            this.Format.Items.Add(this.btnTimes13);
            this.Format.Items.Add(this.btnSpace1);
            this.Format.Items.Add(this.btnSpacing1_15);
            this.Format.Items.Add(this.btnSpacingUser);
            this.Format.Label = "Format";
            this.Format.Name = "Format";
            // 
            // Format2
            // 
            this.Format2.Items.Add(this.btnL0_R0);
            this.Format2.Items.Add(this.btnL10_R0);
            this.Format2.Label = "Định dạng";
            this.Format2.Name = "Format2";
            // 
            // grpDMY
            // 
            this.grpDMY.Items.Add(this.btnHN_DMY);
            this.grpDMY.Items.Add(this.btnDMY);
            this.grpDMY.Items.Add(this.btnshort_DMY);
            this.grpDMY.Label = "Ngày tháng";
            this.grpDMY.Name = "grpDMY";
            // 
            // grpChu_ky
            // 
            this.grpChu_ky.Items.Add(this.btnTP_B8);
            this.grpChu_ky.Items.Add(this.btnPP_B8);
            this.grpChu_ky.Items.Add(this.btnKTCN_Tang);
            this.grpChu_ky.Items.Add(this.btnKTCN_Hao);
            this.grpChu_ky.Items.Add(this.btnGiamdoc);
            this.grpChu_ky.Items.Add(this.btnThoDuc);
            this.grpChu_ky.Items.Add(this.btnKhuatDung);
            this.grpChu_ky.Label = "Các chữ ký";
            this.grpChu_ky.Name = "grpChu_ky";
            // 
            // grpLayout
            // 
            this.grpLayout.Items.Add(this.btnLayout);
            this.grpLayout.Items.Add(this.btnPageNumber);
            this.grpLayout.Items.Add(this.btnA4ngang);
            this.grpLayout.Items.Add(this.btnSetAll);
            this.grpLayout.Items.Add(this.btnOneRowSign);
            this.grpLayout.Items.Add(this.btnNormal);
            this.grpLayout.Items.Add(this.btnTieuDe);
            this.grpLayout.Items.Add(this.btnTieuDeDonVi);
            this.grpLayout.Items.Add(this.btnNoiNhan);
            this.grpLayout.Items.Add(this.btnStyleBCTK);
            this.grpLayout.Items.Add(this.btnSetFirgure);
            this.grpContents.Items.Add(this.btnCreateToc);
            this.grpLayout.Label = "Bố cục";
            this.grpLayout.Name = "grpLayout";
            this.grpContents.Label = "Mục lục";
            this.grpContents.Name = "grpContents";
            // 
            // btnConvert
            // 
            this.btnConvert.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnConvert.Image = ((System.Drawing.Image)(resources.GetObject("btnConvert.Image")));
            this.btnConvert.Label = "Chuyển sang Unicode";
            this.btnConvert.Name = "btnConvert";
            this.btnConvert.ShowImage = true;
            this.btnConvert.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.button1_Click);
            // 
            // btnBnW
            // 
            this.btnBnW.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnBnW.Image = ((System.Drawing.Image)(resources.GetObject("btnBnW.Image")));
            this.btnBnW.Label = "Chuyển trắng đen";
            this.btnBnW.Name = "btnBnW";
            this.btnBnW.ShowImage = true;
            this.btnBnW.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnBnW_Click);
            // 
            // btnTimes14
            // 
            this.btnTimes14.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnTimes14.Image = ((System.Drawing.Image)(resources.GetObject("btnTimes14.Image")));
            this.btnTimes14.Label = "Times 14";
            this.btnTimes14.Name = "btnTimes14";
            this.btnTimes14.ShowImage = true;
            this.btnTimes14.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTimes14_Click);
            // 
            // btnTimes13
            // 
            this.btnTimes13.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnTimes13.Image = ((System.Drawing.Image)(resources.GetObject("btnTimes13.Image")));
            this.btnTimes13.Label = "Times13";
            this.btnTimes13.Name = "btnTimes13";
            this.btnTimes13.ShowImage = true;
            this.btnTimes13.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btmTimes13_Click);
            // 
            // btnSpace1
            // 
            this.btnSpace1.Label = "Dãn dòng 1";
            this.btnSpace1.Name = "btnSpace1";
            this.btnSpace1.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnSpace1.Image = ((System.Drawing.Image)(resources.GetObject("btnSpace1.Image")));
            this.btnSpace1.ShowImage = true;
            this.btnSpace1.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnSpace1_Click);
            // 
            // btnSpacing1_15
            // 
            this.btnSpacing1_15.Label = "Dãn dòng 1,15";
            this.btnSpacing1_15.Name = "btnSpacing1_15";
            this.btnSpacing1_15.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnSpacing1_15.Image = ((System.Drawing.Image)(resources.GetObject("btnSpacing1_15.Image")));
            this.btnSpacing1_15.ShowImage = true;
            this.btnSpacing1_15.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnSpacing1_15_Click);
            // 
            // btnSpacingUser
            // 
            this.btnSpacingUser.Label = "Dãn dòng nhập vào (đuôi)";
            this.btnSpacingUser.Name = "btnSpacingUser";
            this.btnSpacingUser.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnSpacingUser.Image = ((System.Drawing.Image)(resources.GetObject("btnSpacingUser.Image")));
            this.btnSpacingUser.ShowImage = true;
            this.btnSpacingUser.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnSpacingUser_Click);
            // 
            // btnL0_R0
            // 
            this.btnL0_R0.Label = "Trái 0 Phải 0";
            this.btnL0_R0.Name = "btnL0_R0";
            this.btnL0_R0.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnL0_R0.Image = ((System.Drawing.Image)(resources.GetObject("btnL0_R0.Image")));
            this.btnL0_R0.ShowImage = true;
            this.btnL0_R0.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnL0_R0_Click);
            // 
            // btnL10_R0
            // 
            this.btnL10_R0.Label = "Trái 12,7 Phải 0";
            this.btnL10_R0.Name = "btnL10_R0";
            this.btnL10_R0.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnL10_R0.Image = ((System.Drawing.Image)(resources.GetObject("btnL10_R0.Image")));
            this.btnL10_R0.ShowImage = true;
            this.btnL10_R0.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnL10_R0_Click);
            // 
            // btnHN_DMY
            // 
            this.btnHN_DMY.Label = "HN, ngày tháng năm";
            this.btnHN_DMY.Name = "btnHN_DMY";
            this.btnHN_DMY.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnHN_DMY.Image = ((System.Drawing.Image)(resources.GetObject("btnHN_DMY.Image")));
            this.btnHN_DMY.ShowImage = true;
            this.btnHN_DMY.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnHN_DMY_Click);
            // 
            // btnDMY
            // 
            this.btnDMY.Label = "Ngày tháng năm";
            this.btnDMY.Name = "btnDMY";
            this.btnDMY.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnDMY.Image = ((System.Drawing.Image)(resources.GetObject("btnDMY.Image")));
            this.btnDMY.ShowImage = true;
            this.btnDMY.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDMY_Click);
            // 
            // btnshort_DMY
            // 
            this.btnshort_DMY.Label = "DD/MM/YYYY";
            this.btnshort_DMY.Name = "btnshort_DMY";
            this.btnshort_DMY.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnshort_DMY.Image = ((System.Drawing.Image)(resources.GetObject("btnshort_DMY.Image")));
            this.btnshort_DMY.ShowImage = true;
            this.btnshort_DMY.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnshort_DMY_Click);
            // 
            // btnTP_B8
            // 
            this.btnTP_B8.Label = "Anh Tăng (TP)";
            this.btnTP_B8.Name = "btnTP_B8";
            this.btnTP_B8.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnTP_B8.Image = ((System.Drawing.Image)(resources.GetObject("signature.Image")));
            this.btnTP_B8.ShowImage = true;
            this.btnTP_B8.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTP_B8_Click);
            // 
            // btnPP_B8
            // 
            this.btnPP_B8.Label = "Anh Hào (PP)";
            this.btnPP_B8.Name = "btnPP_B8";
            this.btnPP_B8.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnPP_B8.Image = ((System.Drawing.Image)(resources.GetObject("signature.Image")));
            this.btnPP_B8.ShowImage = true;
            this.btnPP_B8.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPP_B8_Click);
            // 
            // btnKTCN_Tang
            // 
            this.btnKTCN_Tang.Label = "Anh Tăng (KTCN)";
            this.btnKTCN_Tang.Name = "btnKTCN_Tang";
            this.btnKTCN_Tang.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnKTCN_Tang.Image = ((System.Drawing.Image)(resources.GetObject("signature.Image")));
            this.btnKTCN_Tang.ShowImage = true;
            this.btnKTCN_Tang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnKTCN_Tang_Click);
            // 
            // btnKTCN_Hao
            // 
            this.btnKTCN_Hao.Label = "Anh Hào (KTCN)";
            this.btnKTCN_Hao.Name = "btnKTCN_Hao";
            this.btnKTCN_Hao.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnKTCN_Hao.Image = ((System.Drawing.Image)(resources.GetObject("signature.Image")));
            this.btnKTCN_Hao.ShowImage = true;
            this.btnKTCN_Hao.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnKTCN_Hao_Click);
            // 
            // btnGiamdoc
            // 
            this.btnGiamdoc.Label = "Giám đốc";
            this.btnGiamdoc.Name = "btnGiamdoc";
            this.btnGiamdoc.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnGiamdoc.Image = ((System.Drawing.Image)(resources.GetObject("signature.Image")));
            this.btnGiamdoc.ShowImage = true;
            this.btnGiamdoc.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnGiamdoc_Click);
            // 
            // btnThoDuc
            // 
            this.btnThoDuc.Label = "TT Đức";
            this.btnThoDuc.Name = "btnThoDuc";
            this.btnThoDuc.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnThoDuc.Image = ((System.Drawing.Image)(resources.GetObject("signature.Image")));
            this.btnThoDuc.ShowImage = true;
            this.btnThoDuc.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnThoDuc_Click);
            // 
            // btnKhuatDung
            // 
            this.btnKhuatDung.Label = "TT K. Dũng";
            this.btnKhuatDung.Name = "btnKhuatDung";
            this.btnKhuatDung.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnKhuatDung.Image = ((System.Drawing.Image)(resources.GetObject("signature.Image")));
            this.btnKhuatDung.ShowImage = true;
            this.btnKhuatDung.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnKhuatDung_Click);
            // 
            // btnLayout
            // 
            this.btnLayout.Label = "A4 đứng";
            this.btnLayout.Name = "btnLayout";
            this.btnLayout.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnLayout.Image = ((System.Drawing.Image)(resources.GetObject("btnLayout.Image")));
            this.btnLayout.ShowImage = true;
            this.btnLayout.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnLayout_Click);
            // 
            // btnPageNumber
            // 
            this.btnPageNumber.Label = "Số trang";
            this.btnPageNumber.Name = "btnPageNumber";
            this.btnPageNumber.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnPageNumber.Image = ((System.Drawing.Image)(resources.GetObject("btnPageNumber.Image")));
            this.btnPageNumber.ShowImage = true;
            this.btnPageNumber.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPageNumber_Click);
            // 
            // btnA4ngang
            // 
            this.btnA4ngang.Label = "A4 ngang";
            this.btnA4ngang.Name = "btnA4ngang";
            this.btnA4ngang.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnA4ngang.Image = ((System.Drawing.Image)(resources.GetObject("btnA4ngang.Image")));
            this.btnA4ngang.ShowImage = true;
            this.btnA4ngang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnA4ngang_Click);
            // 
            // btnSetAll
            // 
            this.btnSetAll.Label = "Set All";
            this.btnSetAll.Name = "btnSetAll";
            this.btnSetAll.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnSetAll.Image = ((System.Drawing.Image)(resources.GetObject("btnSetAll.Image")));
            this.btnSetAll.ShowImage = true;
            this.btnSetAll.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnSetAll_Click);
            // 
            // btnOneRowSign
            // 
            this.btnOneRowSign.Label = "tbl 1 row";
            this.btnOneRowSign.Name = "btnOneRowSign";
            this.btnOneRowSign.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnOneRowSign.Image = ((System.Drawing.Image)(resources.GetObject("btnOneRowSign.Image")));
            this.btnOneRowSign.ShowImage = true;
            this.btnOneRowSign.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnOneRowSign_Click);
            // 
            // btnNormal
            // 
            this.btnNormal.Label = "Normal";
            this.btnNormal.Name = "btnNormal";
            this.btnNormal.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnNormal.Image = ((System.Drawing.Image)(resources.GetObject("btnNormal.Image")));
            this.btnNormal.ShowImage = true;
            this.btnNormal.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnNormal_Click);
            // 
            // btnTieuDe
            // 
            this.btnTieuDe.Label = "Tiêu đề";
            this.btnTieuDe.Name = "btnTieuDe";
            this.btnTieuDe.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnTieuDe.Image = ((System.Drawing.Image)(resources.GetObject("btnTieuDe.Image")));
            this.btnTieuDe.ShowImage = true;
            this.btnTieuDe.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTieuDe_Click);
            // 
            // btnTieuDeDonVi
            // 
            this.btnTieuDeDonVi.Label = "Tiêu đề đơn vị";
            this.btnTieuDeDonVi.Name = "btnTieuDeDonVi";
            this.btnTieuDeDonVi.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnTieuDeDonVi.Image = ((System.Drawing.Image)(resources.GetObject("btnTieuDe.Image")));
            this.btnTieuDeDonVi.ShowImage = true;
            this.btnTieuDeDonVi.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTieuDeDonVi_Click);
            // 
            // btnNoiNhan
            // 
            this.btnNoiNhan.Label = "Nơi nhận";
            this.btnNoiNhan.Name = "btnNoiNhan";
            this.btnNoiNhan.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnNoiNhan.Image = ((System.Drawing.Image)(resources.GetObject("btnTieuDe.Image")));
            this.btnNoiNhan.ShowImage = true;
            this.btnNoiNhan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnNoiNhan_Click);
            // 
            // btnStyleBCTK
            // 
            this.btnStyleBCTK.Label = "StyleBCTK";
            this.btnStyleBCTK.Name = "btnStyleBCTK";
            this.btnStyleBCTK.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnStyleBCTK.Image = ((System.Drawing.Image)(resources.GetObject("btnStyleBCTK.Image")));
            this.btnStyleBCTK.ShowImage = true;
            this.btnStyleBCTK.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnStyleBCTK_Click);
            // 
            // btnSetFirgure
            // 
            this.btnSetFirgure.Label = "Cài firgure";
            this.btnSetFirgure.Name = "btnSetFirgure";
            this.btnSetFirgure.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnSetFirgure.Image = ((System.Drawing.Image)(resources.GetObject("btnSetFirgure.Image")));
            this.btnSetFirgure.ShowImage = true;
            this.btnSetFirgure.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnSetFirgure_Click);
            // 
            // btnCreateToc
            // 
            this.btnCreateToc.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeRegular;
            this.btnCreateToc.Image = ((System.Drawing.Image)(resources.GetObject("btnCreateToc.Image")));
            this.btnCreateToc.Label = "Tạo / cập nhật";
            this.btnCreateToc.Name = "btnCreateToc";
            this.btnCreateToc.ShowImage = true;
            this.btnCreateToc.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnCreateToc_Click);
            // 
            // Ribbon1
            // 
            this.Name = "Ribbon1";
            this.RibbonType = "Microsoft.Word.Document";
            this.Tabs.Add(this.tab1);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.Ribbon1_Load);
            this.tab1.ResumeLayout(false);
            this.tab1.PerformLayout();
            this.Format.ResumeLayout(false);
            this.Format.PerformLayout();
            this.Format2.ResumeLayout(false);
            this.Format2.PerformLayout();
            this.grpDMY.ResumeLayout(false);
            this.grpDMY.PerformLayout();
            this.grpChu_ky.ResumeLayout(false);
            this.grpChu_ky.PerformLayout();
            this.grpLayout.ResumeLayout(false);
            this.grpLayout.PerformLayout();
            this.grpContents.ResumeLayout(false);
            this.grpContents.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup Format;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnConvert;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnBnW;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTimes14;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTimes13;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSpace1;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSpacing1_15;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSpacingUser;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup Format2;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnL0_R0;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnL10_R0;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup grpDMY;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnHN_DMY;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDMY;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnshort_DMY;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup grpChu_ky;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTP_B8;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnPP_B8;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnKTCN_Tang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnKTCN_Hao;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnGiamdoc;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup grpLayout;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup grpContents;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCreateToc;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnLayout;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnPageNumber;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnThoDuc;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnKhuatDung;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSetAll;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnOneRowSign;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnNormal;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTieuDe;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTieuDeDonVi;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnNoiNhan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnA4ngang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnStyleBCTK;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSetFirgure;
    }

    partial class ThisRibbonCollection
    {
        internal Ribbon1 Ribbon1
        {
            get { return this.GetRibbon<Ribbon1>(); }
        }
    }
}
