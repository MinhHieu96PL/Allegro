namespace ATSTemplate
{
    partial class Switch_IP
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Switch_IP));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.txtCurrentIP_11 = new System.Windows.Forms.TextBox();
            this.btnSetIP_11 = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.txtCurrentIP_another = new System.Windows.Forms.TextBox();
            this.txtIP = new System.Windows.Forms.TextBox();
            this.btnSetIP_another = new System.Windows.Forms.Button();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.btnSearch = new System.Windows.Forms.Button();
            this.txtSN_Search = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.txtsn = new System.Windows.Forms.TextBox();
            this.txtStation = new System.Windows.Forms.TextBox();
            this.txtSearchIP = new System.Windows.Forms.TextBox();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.groupBox4.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.txtCurrentIP_11);
            this.groupBox1.Controls.Add(this.btnSetIP_11);
            this.groupBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(298, 12);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(248, 93);
            this.groupBox1.TabIndex = 1;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Set IP back to 192.168.1.1";
            // 
            // txtCurrentIP_11
            // 
            this.txtCurrentIP_11.ForeColor = System.Drawing.Color.Gray;
            this.txtCurrentIP_11.Location = new System.Drawing.Point(6, 39);
            this.txtCurrentIP_11.Name = "txtCurrentIP_11";
            this.txtCurrentIP_11.Size = new System.Drawing.Size(175, 26);
            this.txtCurrentIP_11.TabIndex = 1;
            this.txtCurrentIP_11.Text = "Current IP";
            this.txtCurrentIP_11.Enter += new System.EventHandler(this.txtCurrentIP_11_Enter);
            this.txtCurrentIP_11.Leave += new System.EventHandler(this.txtCurrentIP_11_Leave);
            // 
            // btnSetIP_11
            // 
            this.btnSetIP_11.Font = new System.Drawing.Font("Microsoft Sans Serif", 10F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnSetIP_11.Location = new System.Drawing.Point(187, 38);
            this.btnSetIP_11.Name = "btnSetIP_11";
            this.btnSetIP_11.Size = new System.Drawing.Size(55, 27);
            this.btnSetIP_11.TabIndex = 0;
            this.btnSetIP_11.Text = "SET";
            this.btnSetIP_11.UseVisualStyleBackColor = true;
            this.btnSetIP_11.Click += new System.EventHandler(this.btnSetIP_11_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.txtCurrentIP_another);
            this.groupBox2.Controls.Add(this.txtIP);
            this.groupBox2.Controls.Add(this.btnSetIP_another);
            this.groupBox2.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox2.Location = new System.Drawing.Point(298, 111);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(248, 123);
            this.groupBox2.TabIndex = 2;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "Set to another IP";
            // 
            // txtCurrentIP_another
            // 
            this.txtCurrentIP_another.ForeColor = System.Drawing.Color.Gray;
            this.txtCurrentIP_another.Location = new System.Drawing.Point(6, 34);
            this.txtCurrentIP_another.Name = "txtCurrentIP_another";
            this.txtCurrentIP_another.Size = new System.Drawing.Size(175, 26);
            this.txtCurrentIP_another.TabIndex = 1;
            this.txtCurrentIP_another.Text = "Current IP";
            this.txtCurrentIP_another.Enter += new System.EventHandler(this.txtCurrentIP_another_Enter);
            this.txtCurrentIP_another.Leave += new System.EventHandler(this.txtCurrentIP_another_Leave);
            // 
            // txtIP
            // 
            this.txtIP.ForeColor = System.Drawing.Color.Gray;
            this.txtIP.Location = new System.Drawing.Point(6, 77);
            this.txtIP.Name = "txtIP";
            this.txtIP.Size = new System.Drawing.Size(175, 26);
            this.txtIP.TabIndex = 1;
            this.txtIP.Text = "Target IP";
            this.txtIP.Enter += new System.EventHandler(this.txtIP_Enter);
            this.txtIP.Leave += new System.EventHandler(this.txtIP_Leave);
            // 
            // btnSetIP_another
            // 
            this.btnSetIP_another.Font = new System.Drawing.Font("Microsoft Sans Serif", 10F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnSetIP_another.Location = new System.Drawing.Point(187, 77);
            this.btnSetIP_another.Name = "btnSetIP_another";
            this.btnSetIP_another.Size = new System.Drawing.Size(55, 27);
            this.btnSetIP_another.TabIndex = 0;
            this.btnSetIP_another.Text = "SET";
            this.btnSetIP_another.UseVisualStyleBackColor = true;
            this.btnSetIP_another.Click += new System.EventHandler(this.btnSetIP_another_Click);
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.groupBox4);
            this.groupBox3.Controls.Add(this.btnSearch);
            this.groupBox3.Controls.Add(this.txtSN_Search);
            this.groupBox3.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox3.Location = new System.Drawing.Point(12, 12);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(280, 222);
            this.groupBox3.TabIndex = 3;
            this.groupBox3.TabStop = false;
            this.groupBox3.Text = "Search IP";
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.txtSearchIP);
            this.groupBox4.Controls.Add(this.txtStation);
            this.groupBox4.Controls.Add(this.txtsn);
            this.groupBox4.Controls.Add(this.label2);
            this.groupBox4.Controls.Add(this.label4);
            this.groupBox4.Controls.Add(this.label1);
            this.groupBox4.Location = new System.Drawing.Point(6, 85);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(268, 131);
            this.groupBox4.TabIndex = 2;
            this.groupBox4.TabStop = false;
            this.groupBox4.Text = "Results";
            // 
            // btnSearch
            // 
            this.btnSearch.Font = new System.Drawing.Font("Microsoft Sans Serif", 10F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnSearch.Location = new System.Drawing.Point(199, 39);
            this.btnSearch.Name = "btnSearch";
            this.btnSearch.Size = new System.Drawing.Size(75, 27);
            this.btnSearch.TabIndex = 1;
            this.btnSearch.Text = "Search";
            this.btnSearch.UseVisualStyleBackColor = true;
            this.btnSearch.Click += new System.EventHandler(this.btnSearch_Click);
            // 
            // txtSN_Search
            // 
            this.txtSN_Search.ForeColor = System.Drawing.Color.Gray;
            this.txtSN_Search.Location = new System.Drawing.Point(17, 39);
            this.txtSN_Search.Name = "txtSN_Search";
            this.txtSN_Search.Size = new System.Drawing.Size(175, 26);
            this.txtSN_Search.TabIndex = 0;
            this.txtSN_Search.Text = "SN";
            this.txtSN_Search.Enter += new System.EventHandler(this.txtSN_Search_Enter);
            this.txtSN_Search.Leave += new System.EventHandler(this.txtSN_Search_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 11F, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(12, 66);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(58, 18);
            this.label1.TabIndex = 0;
            this.label1.Text = "Station:";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 11F, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(12, 101);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(25, 18);
            this.label2.TabIndex = 0;
            this.label2.Text = "IP:";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 11F, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(12, 32);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(33, 18);
            this.label4.TabIndex = 0;
            this.label4.Text = "SN:";
            // 
            // txtsn
            // 
            this.txtsn.BackColor = System.Drawing.Color.LightBlue;
            this.txtsn.BorderStyle = System.Windows.Forms.BorderStyle.None;
            this.txtsn.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtsn.ForeColor = System.Drawing.Color.Red;
            this.txtsn.Location = new System.Drawing.Point(73, 31);
            this.txtsn.Name = "txtsn";
            this.txtsn.ReadOnly = true;
            this.txtsn.Size = new System.Drawing.Size(189, 19);
            this.txtsn.TabIndex = 1;
            // 
            // txtStation
            // 
            this.txtStation.BackColor = System.Drawing.Color.LightBlue;
            this.txtStation.BorderStyle = System.Windows.Forms.BorderStyle.None;
            this.txtStation.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtStation.ForeColor = System.Drawing.Color.Red;
            this.txtStation.Location = new System.Drawing.Point(73, 65);
            this.txtStation.Name = "txtStation";
            this.txtStation.ReadOnly = true;
            this.txtStation.Size = new System.Drawing.Size(189, 19);
            this.txtStation.TabIndex = 1;
            // 
            // txtSearchIP
            // 
            this.txtSearchIP.BackColor = System.Drawing.Color.LightBlue;
            this.txtSearchIP.BorderStyle = System.Windows.Forms.BorderStyle.None;
            this.txtSearchIP.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSearchIP.ForeColor = System.Drawing.Color.Red;
            this.txtSearchIP.Location = new System.Drawing.Point(73, 100);
            this.txtSearchIP.Name = "txtSearchIP";
            this.txtSearchIP.ReadOnly = true;
            this.txtSearchIP.Size = new System.Drawing.Size(189, 19);
            this.txtSearchIP.TabIndex = 1;
            // 
            // Switch_IP
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.LightBlue;
            this.ClientSize = new System.Drawing.Size(558, 242);
            this.Controls.Add(this.groupBox3);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.groupBox2);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.Name = "Switch_IP";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.TopMost = true;
            this.Load += new System.EventHandler(this.Switch_IP_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.groupBox4.ResumeLayout(false);
            this.groupBox4.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox txtCurrentIP_11;
        private System.Windows.Forms.Button btnSetIP_11;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TextBox txtCurrentIP_another;
        private System.Windows.Forms.TextBox txtIP;
        private System.Windows.Forms.Button btnSetIP_another;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.Button btnSearch;
        private System.Windows.Forms.TextBox txtSN_Search;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox txtSearchIP;
        private System.Windows.Forms.TextBox txtStation;
        private System.Windows.Forms.TextBox txtsn;
    }
}