namespace ATSTemplate
{
    partial class Form1
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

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

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form1));
            this.panel1 = new System.Windows.Forms.Panel();
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            this.btnSFCS = new System.Windows.Forms.Button();
            this.rtbSFCS = new System.Windows.Forms.RichTextBox();
            this.btnTestMode = new System.Windows.Forms.Button();
            this.lblPN = new System.Windows.Forms.Label();
            this.lblPCName = new System.Windows.Forms.Label();
            this.panel2 = new System.Windows.Forms.Panel();
            this.tlpTPvalue = new System.Windows.Forms.TableLayoutPanel();
            this.lbl6gtx = new System.Windows.Forms.Label();
            this.lbl6grx = new System.Windows.Forms.Label();
            this.lbl5gtx = new System.Windows.Forms.Label();
            this.lbl5grx = new System.Windows.Forms.Label();
            this.lbl2gtx = new System.Windows.Forms.Label();
            this.lbl2grx = new System.Windows.Forms.Label();
            this.lblwaive6g = new System.Windows.Forms.Label();
            this.lblMAC = new System.Windows.Forms.Label();
            this.lblSN = new System.Windows.Forms.Label();
            this.lblTestTime = new System.Windows.Forms.Label();
            this.lblTestIem = new System.Windows.Forms.Label();
            this.lblErrorCode = new System.Windows.Forms.Label();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.btnDetail = new System.Windows.Forms.Button();
            this.btnTest = new System.Windows.Forms.Button();
            this.lblStatus = new System.Windows.Forms.Label();
            this.testTimer = new System.Windows.Forms.Timer(this.components);
            this.menuStrip1 = new System.Windows.Forms.MenuStrip();
            this.fileToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.exitToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.goldenToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.configGoldenToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.failedListToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.cableToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.switchIPToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.networkConnectionToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.ItemTimer = new System.Windows.Forms.Timer(this.components);
            this.tableLayoutPanel1 = new System.Windows.Forms.TableLayoutPanel();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.lblInput = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.lblPass1 = new System.Windows.Forms.Label();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.lblFail1 = new System.Windows.Forms.Label();
            this.gbYR = new System.Windows.Forms.GroupBox();
            this.lblYR1 = new System.Windows.Forms.Label();
            this.chbsavepathloss = new System.Windows.Forms.CheckBox();
            this.lblBuildName = new System.Windows.Forms.Label();
            this.contextMenuStrip1 = new System.Windows.Forms.ContextMenuStrip(this.components);
            this.OpenfixtureToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.closeFixtureToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.checkBox_parselog = new System.Windows.Forms.CheckBox();
            this.chboffscan = new System.Windows.Forms.CheckBox();
            this.lblServerIP = new System.Windows.Forms.Label();
            this.lblType = new System.Windows.Forms.Label();
            this.panel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            this.panel2.SuspendLayout();
            this.tlpTPvalue.SuspendLayout();
            this.menuStrip1.SuspendLayout();
            this.tableLayoutPanel1.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.gbYR.SuspendLayout();
            this.contextMenuStrip1.SuspendLayout();
            this.SuspendLayout();
            // 
            // panel1
            // 
            this.panel1.BackColor = System.Drawing.Color.Silver;
            this.panel1.Controls.Add(this.pictureBox1);
            this.panel1.Controls.Add(this.btnSFCS);
            this.panel1.Controls.Add(this.rtbSFCS);
            this.panel1.Controls.Add(this.btnTestMode);
            this.panel1.Controls.Add(this.lblType);
            this.panel1.Controls.Add(this.lblPN);
            this.panel1.Controls.Add(this.lblServerIP);
            this.panel1.Controls.Add(this.lblPCName);
            this.panel1.Location = new System.Drawing.Point(0, 107);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(912, 111);
            this.panel1.TabIndex = 0;
            // 
            // pictureBox1
            // 
            this.pictureBox1.Image = global::ATSTemplate.Properties.Resources.QR_Eric;
            this.pictureBox1.Location = new System.Drawing.Point(803, 4);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(109, 101);
            this.pictureBox1.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
            this.pictureBox1.TabIndex = 5;
            this.pictureBox1.TabStop = false;
            this.pictureBox1.Click += new System.EventHandler(this.pictureBox1_Click);
            // 
            // btnSFCS
            // 
            this.btnSFCS.BackColor = System.Drawing.Color.Lime;
            this.btnSFCS.FlatAppearance.BorderColor = System.Drawing.Color.Black;
            this.btnSFCS.FlatAppearance.MouseDownBackColor = System.Drawing.Color.Black;
            this.btnSFCS.FlatAppearance.MouseOverBackColor = System.Drawing.Color.Black;
            this.btnSFCS.Font = new System.Drawing.Font("Microsoft Sans Serif", 10F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnSFCS.Location = new System.Drawing.Point(459, 59);
            this.btnSFCS.Name = "btnSFCS";
            this.btnSFCS.Size = new System.Drawing.Size(94, 46);
            this.btnSFCS.TabIndex = 4;
            this.btnSFCS.Text = "SFCS ON";
            this.btnSFCS.UseVisualStyleBackColor = false;
            this.btnSFCS.Click += new System.EventHandler(this.btnSFCS_Click);
            // 
            // rtbSFCS
            // 
            this.rtbSFCS.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.rtbSFCS.Location = new System.Drawing.Point(559, 4);
            this.rtbSFCS.Name = "rtbSFCS";
            this.rtbSFCS.Size = new System.Drawing.Size(238, 101);
            this.rtbSFCS.TabIndex = 3;
            this.rtbSFCS.Text = "";
            this.rtbSFCS.Click += new System.EventHandler(this.rtbSFCS_Click);
            this.rtbSFCS.KeyDown += new System.Windows.Forms.KeyEventHandler(this.rtbSFCS_KeyDown);
            // 
            // btnTestMode
            // 
            this.btnTestMode.BackColor = System.Drawing.Color.Tomato;
            this.btnTestMode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnTestMode.ForeColor = System.Drawing.Color.Black;
            this.btnTestMode.Location = new System.Drawing.Point(459, 4);
            this.btnTestMode.Name = "btnTestMode";
            this.btnTestMode.Size = new System.Drawing.Size(94, 49);
            this.btnTestMode.TabIndex = 2;
            this.btnTestMode.Text = "Debug";
            this.btnTestMode.UseVisualStyleBackColor = false;
            this.btnTestMode.Click += new System.EventHandler(this.btnTestMode_Click);
            // 
            // lblPN
            // 
            this.lblPN.BackColor = System.Drawing.Color.Gray;
            this.lblPN.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.lblPN.Font = new System.Drawing.Font("Microsoft Sans Serif", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblPN.ForeColor = System.Drawing.Color.White;
            this.lblPN.Location = new System.Drawing.Point(231, 4);
            this.lblPN.Name = "lblPN";
            this.lblPN.Size = new System.Drawing.Size(222, 50);
            this.lblPN.TabIndex = 1;
            this.lblPN.Text = "820-01100";
            this.lblPN.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // lblPCName
            // 
            this.lblPCName.BackColor = System.Drawing.Color.Gray;
            this.lblPCName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.lblPCName.Font = new System.Drawing.Font("Microsoft Sans Serif", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblPCName.ForeColor = System.Drawing.Color.White;
            this.lblPCName.Location = new System.Drawing.Point(3, 4);
            this.lblPCName.Name = "lblPCName";
            this.lblPCName.Size = new System.Drawing.Size(222, 50);
            this.lblPCName.TabIndex = 0;
            this.lblPCName.Text = "MBFT-7103";
            this.lblPCName.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // panel2
            // 
            this.panel2.BackColor = System.Drawing.Color.Silver;
            this.panel2.Controls.Add(this.tlpTPvalue);
            this.panel2.Controls.Add(this.lblwaive6g);
            this.panel2.Controls.Add(this.lblMAC);
            this.panel2.Controls.Add(this.lblSN);
            this.panel2.Controls.Add(this.lblTestTime);
            this.panel2.Controls.Add(this.lblTestIem);
            this.panel2.Controls.Add(this.lblErrorCode);
            this.panel2.Controls.Add(this.progressBar1);
            this.panel2.Controls.Add(this.btnDetail);
            this.panel2.Controls.Add(this.btnTest);
            this.panel2.Controls.Add(this.lblStatus);
            this.panel2.Location = new System.Drawing.Point(0, 284);
            this.panel2.Name = "panel2";
            this.panel2.Size = new System.Drawing.Size(912, 374);
            this.panel2.TabIndex = 1;
            this.panel2.MouseDown += new System.Windows.Forms.MouseEventHandler(this.panel2_MouseDown);
            this.panel2.MouseUp += new System.Windows.Forms.MouseEventHandler(this.panel2_MouseUp);
            // 
            // tlpTPvalue
            // 
            this.tlpTPvalue.ColumnCount = 6;
            this.tlpTPvalue.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 16.66667F));
            this.tlpTPvalue.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 16.66667F));
            this.tlpTPvalue.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 16.66667F));
            this.tlpTPvalue.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 16.66667F));
            this.tlpTPvalue.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 16.66667F));
            this.tlpTPvalue.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 16.66667F));
            this.tlpTPvalue.Controls.Add(this.lbl6gtx, 0, 0);
            this.tlpTPvalue.Controls.Add(this.lbl6grx, 1, 0);
            this.tlpTPvalue.Controls.Add(this.lbl5gtx, 2, 0);
            this.tlpTPvalue.Controls.Add(this.lbl5grx, 3, 0);
            this.tlpTPvalue.Controls.Add(this.lbl2gtx, 4, 0);
            this.tlpTPvalue.Controls.Add(this.lbl2grx, 5, 0);
            this.tlpTPvalue.Location = new System.Drawing.Point(335, 332);
            this.tlpTPvalue.Name = "tlpTPvalue";
            this.tlpTPvalue.RowCount = 1;
            this.tlpTPvalue.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tlpTPvalue.Size = new System.Drawing.Size(408, 35);
            this.tlpTPvalue.TabIndex = 15;
            this.tlpTPvalue.Visible = false;
            // 
            // lbl6gtx
            // 
            this.lbl6gtx.AutoSize = true;
            this.lbl6gtx.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lbl6gtx.Font = new System.Drawing.Font("Microsoft Sans Serif", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbl6gtx.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.lbl6gtx.Location = new System.Drawing.Point(3, 0);
            this.lbl6gtx.Name = "lbl6gtx";
            this.lbl6gtx.Size = new System.Drawing.Size(62, 35);
            this.lbl6gtx.TabIndex = 0;
            this.lbl6gtx.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // lbl6grx
            // 
            this.lbl6grx.AutoSize = true;
            this.lbl6grx.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lbl6grx.Font = new System.Drawing.Font("Microsoft Sans Serif", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbl6grx.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.lbl6grx.Location = new System.Drawing.Point(71, 0);
            this.lbl6grx.Name = "lbl6grx";
            this.lbl6grx.Size = new System.Drawing.Size(62, 35);
            this.lbl6grx.TabIndex = 1;
            this.lbl6grx.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // lbl5gtx
            // 
            this.lbl5gtx.AutoSize = true;
            this.lbl5gtx.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lbl5gtx.Font = new System.Drawing.Font("Microsoft Sans Serif", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbl5gtx.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.lbl5gtx.Location = new System.Drawing.Point(139, 0);
            this.lbl5gtx.Name = "lbl5gtx";
            this.lbl5gtx.Size = new System.Drawing.Size(62, 35);
            this.lbl5gtx.TabIndex = 2;
            this.lbl5gtx.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // lbl5grx
            // 
            this.lbl5grx.AutoSize = true;
            this.lbl5grx.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lbl5grx.Font = new System.Drawing.Font("Microsoft Sans Serif", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbl5grx.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.lbl5grx.Location = new System.Drawing.Point(207, 0);
            this.lbl5grx.Name = "lbl5grx";
            this.lbl5grx.Size = new System.Drawing.Size(62, 35);
            this.lbl5grx.TabIndex = 3;
            this.lbl5grx.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // lbl2gtx
            // 
            this.lbl2gtx.AutoSize = true;
            this.lbl2gtx.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lbl2gtx.Font = new System.Drawing.Font("Microsoft Sans Serif", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbl2gtx.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.lbl2gtx.Location = new System.Drawing.Point(275, 0);
            this.lbl2gtx.Name = "lbl2gtx";
            this.lbl2gtx.Size = new System.Drawing.Size(62, 35);
            this.lbl2gtx.TabIndex = 4;
            this.lbl2gtx.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // lbl2grx
            // 
            this.lbl2grx.AutoSize = true;
            this.lbl2grx.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lbl2grx.Font = new System.Drawing.Font("Microsoft Sans Serif", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbl2grx.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.lbl2grx.Location = new System.Drawing.Point(343, 0);
            this.lbl2grx.Name = "lbl2grx";
            this.lbl2grx.Size = new System.Drawing.Size(62, 35);
            this.lbl2grx.TabIndex = 5;
            this.lbl2grx.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // lblwaive6g
            // 
            this.lblwaive6g.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(136)));
            this.lblwaive6g.ForeColor = System.Drawing.Color.Red;
            this.lblwaive6g.Location = new System.Drawing.Point(267, 327);
            this.lblwaive6g.Name = "lblwaive6g";
            this.lblwaive6g.Size = new System.Drawing.Size(452, 46);
            this.lblwaive6g.TabIndex = 13;
            this.lblwaive6g.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // lblMAC
            // 
            this.lblMAC.AutoSize = true;
            this.lblMAC.Location = new System.Drawing.Point(9, 331);
            this.lblMAC.Name = "lblMAC";
            this.lblMAC.Size = new System.Drawing.Size(36, 13);
            this.lblMAC.TabIndex = 12;
            this.lblMAC.Text = "MAC :";
            // 
            // lblSN
            // 
            this.lblSN.AutoSize = true;
            this.lblSN.Location = new System.Drawing.Point(9, 309);
            this.lblSN.Name = "lblSN";
            this.lblSN.Size = new System.Drawing.Size(31, 13);
            this.lblSN.TabIndex = 11;
            this.lblSN.Text = "SN : ";
            // 
            // lblTestTime
            // 
            this.lblTestTime.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
            this.lblTestTime.Font = new System.Drawing.Font("Microsoft Sans Serif", 30F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblTestTime.ForeColor = System.Drawing.Color.Blue;
            this.lblTestTime.Location = new System.Drawing.Point(604, 246);
            this.lblTestTime.Name = "lblTestTime";
            this.lblTestTime.Size = new System.Drawing.Size(166, 93);
            this.lblTestTime.TabIndex = 10;
            this.lblTestTime.Text = "00:00";
            this.lblTestTime.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // lblTestIem
            // 
            this.lblTestIem.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)));
            this.lblTestIem.Font = new System.Drawing.Font("Microsoft Sans Serif", 10.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblTestIem.ForeColor = System.Drawing.Color.Blue;
            this.lblTestIem.Location = new System.Drawing.Point(5, 346);
            this.lblTestIem.Name = "lblTestIem";
            this.lblTestIem.Size = new System.Drawing.Size(557, 23);
            this.lblTestIem.TabIndex = 9;
            this.lblTestIem.Text = "Test Item";
            this.lblTestIem.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // lblErrorCode
            // 
            this.lblErrorCode.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)));
            this.lblErrorCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblErrorCode.ForeColor = System.Drawing.Color.Red;
            this.lblErrorCode.Location = new System.Drawing.Point(4, 250);
            this.lblErrorCode.Name = "lblErrorCode";
            this.lblErrorCode.Size = new System.Drawing.Size(560, 23);
            this.lblErrorCode.TabIndex = 8;
            this.lblErrorCode.Text = "Error Code";
            this.lblErrorCode.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // progressBar1
            // 
            this.progressBar1.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)));
            this.progressBar1.Location = new System.Drawing.Point(8, 277);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(556, 23);
            this.progressBar1.Step = 1;
            this.progressBar1.TabIndex = 7;
            // 
            // btnDetail
            // 
            this.btnDetail.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
            this.btnDetail.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(224)))), ((int)(((byte)(224)))), ((int)(((byte)(224)))));
            this.btnDetail.FlatAppearance.BorderColor = System.Drawing.Color.Black;
            this.btnDetail.FlatAppearance.MouseDownBackColor = System.Drawing.Color.Black;
            this.btnDetail.FlatAppearance.MouseOverBackColor = System.Drawing.Color.Black;
            this.btnDetail.Font = new System.Drawing.Font("Microsoft Sans Serif", 10F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnDetail.Location = new System.Drawing.Point(777, 312);
            this.btnDetail.Name = "btnDetail";
            this.btnDetail.Size = new System.Drawing.Size(123, 53);
            this.btnDetail.TabIndex = 6;
            this.btnDetail.Text = "Detail";
            this.btnDetail.UseVisualStyleBackColor = false;
            this.btnDetail.Click += new System.EventHandler(this.btnDetail_Click);
            // 
            // btnTest
            // 
            this.btnTest.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
            this.btnTest.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(224)))), ((int)(((byte)(224)))), ((int)(((byte)(224)))));
            this.btnTest.Font = new System.Drawing.Font("Microsoft Sans Serif", 10F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnTest.ForeColor = System.Drawing.Color.Black;
            this.btnTest.Location = new System.Drawing.Point(777, 253);
            this.btnTest.Name = "btnTest";
            this.btnTest.Size = new System.Drawing.Size(123, 53);
            this.btnTest.TabIndex = 5;
            this.btnTest.Text = "Test";
            this.btnTest.UseVisualStyleBackColor = false;
            this.btnTest.Click += new System.EventHandler(this.btnTest_Click);
            // 
            // lblStatus
            // 
            this.lblStatus.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.lblStatus.BackColor = System.Drawing.Color.SkyBlue;
            this.lblStatus.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            this.lblStatus.Font = new System.Drawing.Font("Microsoft Sans Serif", 40F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblStatus.ForeColor = System.Drawing.Color.White;
            this.lblStatus.Location = new System.Drawing.Point(3, 8);
            this.lblStatus.Name = "lblStatus";
            this.lblStatus.Size = new System.Drawing.Size(906, 236);
            this.lblStatus.TabIndex = 0;
            this.lblStatus.Text = "READY";
            this.lblStatus.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            this.lblStatus.Click += new System.EventHandler(this.lblStatus_Click);
            this.lblStatus.MouseDown += new System.Windows.Forms.MouseEventHandler(this.lblStatus_MouseDown);
            this.lblStatus.MouseUp += new System.Windows.Forms.MouseEventHandler(this.lblStatus_MouseUp);
            // 
            // testTimer
            // 
            this.testTimer.Interval = 1000;
            this.testTimer.Tick += new System.EventHandler(this.testTimer_Tick);
            // 
            // menuStrip1
            // 
            this.menuStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.fileToolStripMenuItem,
            this.goldenToolStripMenuItem,
            this.failedListToolStripMenuItem,
            this.cableToolStripMenuItem,
            this.switchIPToolStripMenuItem,
            this.networkConnectionToolStripMenuItem});
            this.menuStrip1.Location = new System.Drawing.Point(0, 0);
            this.menuStrip1.Name = "menuStrip1";
            this.menuStrip1.Size = new System.Drawing.Size(912, 24);
            this.menuStrip1.TabIndex = 2;
            this.menuStrip1.Text = "menuStrip1";
            // 
            // fileToolStripMenuItem
            // 
            this.fileToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.exitToolStripMenuItem});
            this.fileToolStripMenuItem.Name = "fileToolStripMenuItem";
            this.fileToolStripMenuItem.Size = new System.Drawing.Size(37, 20);
            this.fileToolStripMenuItem.Text = "File";
            // 
            // exitToolStripMenuItem
            // 
            this.exitToolStripMenuItem.Name = "exitToolStripMenuItem";
            this.exitToolStripMenuItem.Size = new System.Drawing.Size(92, 22);
            this.exitToolStripMenuItem.Text = "Exit";
            this.exitToolStripMenuItem.Click += new System.EventHandler(this.exitToolStripMenuItem_Click);
            // 
            // goldenToolStripMenuItem
            // 
            this.goldenToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.configGoldenToolStripMenuItem});
            this.goldenToolStripMenuItem.Name = "goldenToolStripMenuItem";
            this.goldenToolStripMenuItem.Size = new System.Drawing.Size(57, 20);
            this.goldenToolStripMenuItem.Text = "Golden";
            // 
            // configGoldenToolStripMenuItem
            // 
            this.configGoldenToolStripMenuItem.Name = "configGoldenToolStripMenuItem";
            this.configGoldenToolStripMenuItem.Size = new System.Drawing.Size(151, 22);
            this.configGoldenToolStripMenuItem.Text = "Config Golden";
            this.configGoldenToolStripMenuItem.Click += new System.EventHandler(this.configGoldenToolStripMenuItem_Click);
            // 
            // failedListToolStripMenuItem
            // 
            this.failedListToolStripMenuItem.Name = "failedListToolStripMenuItem";
            this.failedListToolStripMenuItem.Size = new System.Drawing.Size(71, 20);
            this.failedListToolStripMenuItem.Text = "Failed List";
            this.failedListToolStripMenuItem.Click += new System.EventHandler(this.failedListToolStripMenuItem_Click);
            // 
            // cableToolStripMenuItem
            // 
            this.cableToolStripMenuItem.Name = "cableToolStripMenuItem";
            this.cableToolStripMenuItem.Size = new System.Drawing.Size(49, 20);
            this.cableToolStripMenuItem.Text = "Cable";
            this.cableToolStripMenuItem.Click += new System.EventHandler(this.cableToolStripMenuItem_Click);
            // 
            // switchIPToolStripMenuItem
            // 
            this.switchIPToolStripMenuItem.Name = "switchIPToolStripMenuItem";
            this.switchIPToolStripMenuItem.Size = new System.Drawing.Size(72, 20);
            this.switchIPToolStripMenuItem.Text = "IP Control";
            this.switchIPToolStripMenuItem.Click += new System.EventHandler(this.switchIPToolStripMenuItem_Click);
            // 
            // networkConnectionToolStripMenuItem
            // 
            this.networkConnectionToolStripMenuItem.Name = "networkConnectionToolStripMenuItem";
            this.networkConnectionToolStripMenuItem.Size = new System.Drawing.Size(129, 20);
            this.networkConnectionToolStripMenuItem.Text = "Network Connection";
            this.networkConnectionToolStripMenuItem.Click += new System.EventHandler(this.networkConnectionToolStripMenuItem_Click);
            // 
            // ItemTimer
            // 
            this.ItemTimer.Interval = 1000;
            this.ItemTimer.Tick += new System.EventHandler(this.ItemTimer_Tick);
            // 
            // tableLayoutPanel1
            // 
            this.tableLayoutPanel1.ColumnCount = 4;
            this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tableLayoutPanel1.Controls.Add(this.groupBox1, 0, 0);
            this.tableLayoutPanel1.Controls.Add(this.groupBox2, 1, 0);
            this.tableLayoutPanel1.Controls.Add(this.groupBox3, 2, 0);
            this.tableLayoutPanel1.Controls.Add(this.gbYR, 3, 0);
            this.tableLayoutPanel1.Location = new System.Drawing.Point(0, 218);
            this.tableLayoutPanel1.Name = "tableLayoutPanel1";
            this.tableLayoutPanel1.RowCount = 1;
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tableLayoutPanel1.Size = new System.Drawing.Size(912, 66);
            this.tableLayoutPanel1.TabIndex = 12;
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.Silver;
            this.groupBox1.Controls.Add(this.lblInput);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.ForeColor = System.Drawing.Color.Black;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(222, 60);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "INPUT";
            // 
            // lblInput
            // 
            this.lblInput.AutoSize = true;
            this.lblInput.Font = new System.Drawing.Font("Microsoft Sans Serif", 27F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblInput.Location = new System.Drawing.Point(76, 11);
            this.lblInput.Name = "lblInput";
            this.lblInput.Size = new System.Drawing.Size(38, 40);
            this.lblInput.TabIndex = 0;
            this.lblInput.Text = "0";
            this.lblInput.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.Silver;
            this.groupBox2.Controls.Add(this.lblPass1);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox2.ForeColor = System.Drawing.Color.Black;
            this.groupBox2.Location = new System.Drawing.Point(231, 3);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(222, 60);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "PASS";
            // 
            // lblPass1
            // 
            this.lblPass1.AutoSize = true;
            this.lblPass1.Font = new System.Drawing.Font("Microsoft Sans Serif", 27F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblPass1.Location = new System.Drawing.Point(79, 11);
            this.lblPass1.Name = "lblPass1";
            this.lblPass1.Size = new System.Drawing.Size(38, 40);
            this.lblPass1.TabIndex = 0;
            this.lblPass1.Text = "0";
            this.lblPass1.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // groupBox3
            // 
            this.groupBox3.BackColor = System.Drawing.Color.Silver;
            this.groupBox3.Controls.Add(this.lblFail1);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox3.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox3.ForeColor = System.Drawing.Color.Black;
            this.groupBox3.Location = new System.Drawing.Point(459, 3);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(222, 60);
            this.groupBox3.TabIndex = 2;
            this.groupBox3.TabStop = false;
            this.groupBox3.Text = "FAIL";
            // 
            // lblFail1
            // 
            this.lblFail1.AutoSize = true;
            this.lblFail1.Font = new System.Drawing.Font("Microsoft Sans Serif", 27F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblFail1.Location = new System.Drawing.Point(80, 11);
            this.lblFail1.Name = "lblFail1";
            this.lblFail1.Size = new System.Drawing.Size(38, 40);
            this.lblFail1.TabIndex = 0;
            this.lblFail1.Text = "0";
            this.lblFail1.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // gbYR
            // 
            this.gbYR.BackColor = System.Drawing.Color.Lime;
            this.gbYR.Controls.Add(this.lblYR1);
            this.gbYR.Dock = System.Windows.Forms.DockStyle.Fill;
            this.gbYR.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.gbYR.ForeColor = System.Drawing.Color.Black;
            this.gbYR.Location = new System.Drawing.Point(687, 3);
            this.gbYR.Name = "gbYR";
            this.gbYR.Size = new System.Drawing.Size(222, 60);
            this.gbYR.TabIndex = 3;
            this.gbYR.TabStop = false;
            this.gbYR.Text = "Y.R";
            // 
            // lblYR1
            // 
            this.lblYR1.AutoSize = true;
            this.lblYR1.Font = new System.Drawing.Font("Microsoft Sans Serif", 27F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblYR1.Location = new System.Drawing.Point(61, 11);
            this.lblYR1.Name = "lblYR1";
            this.lblYR1.Size = new System.Drawing.Size(113, 40);
            this.lblYR1.TabIndex = 0;
            this.lblYR1.Text = "100%";
            this.lblYR1.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // chbsavepathloss
            // 
            this.chbsavepathloss.AutoSize = true;
            this.chbsavepathloss.BackColor = System.Drawing.Color.White;
            this.chbsavepathloss.Location = new System.Drawing.Point(816, 4);
            this.chbsavepathloss.Name = "chbsavepathloss";
            this.chbsavepathloss.Size = new System.Drawing.Size(94, 17);
            this.chbsavepathloss.TabIndex = 13;
            this.chbsavepathloss.Text = "Save Pathloss";
            this.chbsavepathloss.UseVisualStyleBackColor = false;
            this.chbsavepathloss.CheckedChanged += new System.EventHandler(this.chbsavepathloss_CheckedChanged);
            // 
            // lblBuildName
            // 
            this.lblBuildName.BackColor = System.Drawing.Color.Silver;
            this.lblBuildName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.lblBuildName.Font = new System.Drawing.Font("Microsoft Sans Serif", 50F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblBuildName.ForeColor = System.Drawing.Color.Black;
            this.lblBuildName.Location = new System.Drawing.Point(0, 24);
            this.lblBuildName.Name = "lblBuildName";
            this.lblBuildName.Size = new System.Drawing.Size(912, 80);
            this.lblBuildName.TabIndex = 1;
            this.lblBuildName.Text = "PVT";
            this.lblBuildName.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // contextMenuStrip1
            // 
            this.contextMenuStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.OpenfixtureToolStripMenuItem,
            this.closeFixtureToolStripMenuItem});
            this.contextMenuStrip1.Name = "contextMenuStrip1";
            this.contextMenuStrip1.Size = new System.Drawing.Size(247, 52);
            // 
            // OpenfixtureToolStripMenuItem
            // 
            this.OpenfixtureToolStripMenuItem.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.OpenfixtureToolStripMenuItem.Name = "OpenfixtureToolStripMenuItem";
            this.OpenfixtureToolStripMenuItem.Size = new System.Drawing.Size(246, 24);
            this.OpenfixtureToolStripMenuItem.Text = "Open fixture ( mở khuôn )";
            this.OpenfixtureToolStripMenuItem.Click += new System.EventHandler(this.OpenfixtureToolStripMenuItem_Click);
            // 
            // closeFixtureToolStripMenuItem
            // 
            this.closeFixtureToolStripMenuItem.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.closeFixtureToolStripMenuItem.Name = "closeFixtureToolStripMenuItem";
            this.closeFixtureToolStripMenuItem.Size = new System.Drawing.Size(246, 24);
            this.closeFixtureToolStripMenuItem.Text = "Close fixture ( đóng khuôn )";
            this.closeFixtureToolStripMenuItem.Click += new System.EventHandler(this.closeFixtureToolStripMenuItem_Click);
            // 
            // checkBox_parselog
            // 
            this.checkBox_parselog.AutoSize = true;
            this.checkBox_parselog.BackColor = System.Drawing.Color.White;
            this.checkBox_parselog.Location = new System.Drawing.Point(736, 4);
            this.checkBox_parselog.Name = "checkBox_parselog";
            this.checkBox_parselog.Size = new System.Drawing.Size(74, 17);
            this.checkBox_parselog.TabIndex = 16;
            this.checkBox_parselog.Text = "Parse Log";
            this.checkBox_parselog.UseVisualStyleBackColor = false;
            // 
            // chboffscan
            // 
            this.chboffscan.AutoSize = true;
            this.chboffscan.BackColor = System.Drawing.Color.White;
            this.chboffscan.Location = new System.Drawing.Point(656, 4);
            this.chboffscan.Name = "chboffscan";
            this.chboffscan.Size = new System.Drawing.Size(74, 17);
            this.chboffscan.TabIndex = 16;
            this.chboffscan.Text = "OFF Scan";
            this.chboffscan.UseVisualStyleBackColor = false;
            // 
            // lblServerIP
            // 
            this.lblServerIP.BackColor = System.Drawing.Color.Gray;
            this.lblServerIP.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.lblServerIP.Font = new System.Drawing.Font("Microsoft Sans Serif", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblServerIP.ForeColor = System.Drawing.Color.White;
            this.lblServerIP.Location = new System.Drawing.Point(3, 58);
            this.lblServerIP.Name = "lblServerIP";
            this.lblServerIP.Size = new System.Drawing.Size(222, 50);
            this.lblServerIP.TabIndex = 0;
            this.lblServerIP.Text = "10.90.x.x";
            this.lblServerIP.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // lblType
            // 
            this.lblType.BackColor = System.Drawing.Color.Gray;
            this.lblType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.lblType.Font = new System.Drawing.Font("Microsoft Sans Serif", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblType.ForeColor = System.Drawing.Color.White;
            this.lblType.Location = new System.Drawing.Point(231, 58);
            this.lblType.Name = "lblType";
            this.lblType.Size = new System.Drawing.Size(222, 50);
            this.lblType.TabIndex = 1;
            this.lblType.Text = "Normal";
            this.lblType.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.Gray;
            this.ClientSize = new System.Drawing.Size(912, 661);
            this.ContextMenuStrip = this.contextMenuStrip1;
            this.Controls.Add(this.chboffscan);
            this.Controls.Add(this.checkBox_parselog);
            this.Controls.Add(this.chbsavepathloss);
            this.Controls.Add(this.tableLayoutPanel1);
            this.Controls.Add(this.panel2);
            this.Controls.Add(this.lblBuildName);
            this.Controls.Add(this.panel1);
            this.Controls.Add(this.menuStrip1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MainMenuStrip = this.menuStrip1;
            this.MaximizeBox = false;
            this.Name = "Form1";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Form1";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.Form1_FormClosing);
            this.FormClosed += new System.Windows.Forms.FormClosedEventHandler(this.Form1_FormClosed);
            this.Load += new System.EventHandler(this.Form1_Load);
            this.Shown += new System.EventHandler(this.Form1_Shown);
            this.panel1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            this.panel2.ResumeLayout(false);
            this.panel2.PerformLayout();
            this.tlpTPvalue.ResumeLayout(false);
            this.tlpTPvalue.PerformLayout();
            this.menuStrip1.ResumeLayout(false);
            this.menuStrip1.PerformLayout();
            this.tableLayoutPanel1.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.gbYR.ResumeLayout(false);
            this.gbYR.PerformLayout();
            this.contextMenuStrip1.ResumeLayout(false);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.Button btnSFCS;
        private System.Windows.Forms.RichTextBox rtbSFCS;
        private System.Windows.Forms.Button btnTestMode;
        private System.Windows.Forms.Label lblPN;
        private System.Windows.Forms.Label lblPCName;
        private System.Windows.Forms.Panel panel2;
        private System.Windows.Forms.Label lblTestIem;
        private System.Windows.Forms.Label lblErrorCode;
        private System.Windows.Forms.ProgressBar progressBar1;
        private System.Windows.Forms.Button btnDetail;
        private System.Windows.Forms.Button btnTest;
        private System.Windows.Forms.Label lblStatus;
        private System.Windows.Forms.Label lblTestTime;
        private System.Windows.Forms.Timer testTimer;
        private System.Windows.Forms.PictureBox pictureBox1;
        private System.Windows.Forms.MenuStrip menuStrip1;
        private System.Windows.Forms.ToolStripMenuItem fileToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem exitToolStripMenuItem;
        private System.Windows.Forms.Timer ItemTimer;
        private System.Windows.Forms.Label lblMAC;
        private System.Windows.Forms.Label lblSN;
        private System.Windows.Forms.Label lblwaive6g;
        private System.Windows.Forms.ToolStripMenuItem goldenToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem configGoldenToolStripMenuItem;
        private System.Windows.Forms.TableLayoutPanel tlpTPvalue;
        private System.Windows.Forms.Label lbl6gtx;
        private System.Windows.Forms.Label lbl6grx;
        private System.Windows.Forms.Label lbl5gtx;
        private System.Windows.Forms.Label lbl5grx;
        private System.Windows.Forms.Label lbl2gtx;
        private System.Windows.Forms.Label lbl2grx;
        private System.Windows.Forms.TableLayoutPanel tableLayoutPanel1;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label lblInput;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label lblPass1;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Label lblFail1;
        private System.Windows.Forms.GroupBox gbYR;
        private System.Windows.Forms.Label lblYR1;
        private System.Windows.Forms.CheckBox chbsavepathloss;
        private System.Windows.Forms.Label lblBuildName;
        private System.Windows.Forms.ToolStripMenuItem failedListToolStripMenuItem;
        private System.Windows.Forms.ContextMenuStrip contextMenuStrip1;
        private System.Windows.Forms.ToolStripMenuItem OpenfixtureToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem closeFixtureToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem cableToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem switchIPToolStripMenuItem;
        public System.Windows.Forms.CheckBox checkBox_parselog;
        private System.Windows.Forms.ToolStripMenuItem networkConnectionToolStripMenuItem;
        public System.Windows.Forms.CheckBox chboffscan;
        private System.Windows.Forms.Label lblType;
        private System.Windows.Forms.Label lblServerIP;
    }
}

