namespace ExcelMacroAdd.Forms
{
    partial class SelectionSwitch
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
            this.mainPanel = new System.Windows.Forms.FlowLayoutPanel();
            this.rowsPanel = new System.Windows.Forms.FlowLayoutPanel();
            this.bottomPanel = new System.Windows.Forms.Panel();
            this.button1 = new System.Windows.Forms.Button();
            this.addRowButton = new System.Windows.Forms.PictureBox();
            this.removeRowButton = new System.Windows.Forms.PictureBox();
            this.switchRow1 = new ExcelMacroAdd.Forms.CustomUI.SwitchRowControl();
            this.mainPanel.SuspendLayout();
            this.rowsPanel.SuspendLayout();
            this.bottomPanel.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.addRowButton)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.removeRowButton)).BeginInit();
            this.SuspendLayout();
            // 
            // mainPanel
            // 
            this.mainPanel.AutoSize = true;
            this.mainPanel.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink;
            this.mainPanel.Controls.Add(this.rowsPanel);
            this.mainPanel.Controls.Add(this.bottomPanel);
            this.mainPanel.FlowDirection = System.Windows.Forms.FlowDirection.TopDown;
            this.mainPanel.Location = new System.Drawing.Point(9, 9);
            this.mainPanel.Name = "mainPanel";
            this.mainPanel.Size = new System.Drawing.Size(587, 140);
            this.mainPanel.TabIndex = 0;
            this.mainPanel.WrapContents = false;
            // 
            // rowsPanel
            // 
            this.rowsPanel.AutoSize = true;
            this.rowsPanel.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink;
            this.rowsPanel.Controls.Add(this.switchRow1);
            this.rowsPanel.FlowDirection = System.Windows.Forms.FlowDirection.TopDown;
            this.rowsPanel.Location = new System.Drawing.Point(0, 0);
            this.rowsPanel.Margin = new System.Windows.Forms.Padding(0);
            this.rowsPanel.Name = "rowsPanel";
            this.rowsPanel.Size = new System.Drawing.Size(587, 91);
            this.rowsPanel.TabIndex = 0;
            this.rowsPanel.WrapContents = false;
            // 
            // bottomPanel
            // 
            this.bottomPanel.Controls.Add(this.button1);
            this.bottomPanel.Controls.Add(this.addRowButton);
            this.bottomPanel.Controls.Add(this.removeRowButton);
            this.bottomPanel.Location = new System.Drawing.Point(0, 91);
            this.bottomPanel.Margin = new System.Windows.Forms.Padding(0);
            this.bottomPanel.Name = "bottomPanel";
            this.bottomPanel.Size = new System.Drawing.Size(587, 49);
            this.bottomPanel.TabIndex = 1;
            // 
            // button1
            // 
            this.button1.Location = new System.Drawing.Point(10, 10);
            this.button1.Margin = new System.Windows.Forms.Padding(10);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(102, 29);
            this.button1.TabIndex = 0;
            this.button1.Text = "Сделать хорошо";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // addRowButton
            // 
            this.addRowButton.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.addRowButton.Cursor = System.Windows.Forms.Cursors.Hand;
            this.addRowButton.Image = global::ExcelMacroAdd.Properties.Resources.AddRow;
            this.addRowButton.Location = new System.Drawing.Point(511, 12);
            this.addRowButton.Name = "addRowButton";
            this.addRowButton.Size = new System.Drawing.Size(24, 24);
            this.addRowButton.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
            this.addRowButton.TabIndex = 1;
            this.addRowButton.TabStop = false;
            this.addRowButton.Click += new System.EventHandler(this.addRowButton_Click);
            // 
            // removeRowButton
            // 
            this.removeRowButton.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.removeRowButton.Cursor = System.Windows.Forms.Cursors.Hand;
            this.removeRowButton.Image = global::ExcelMacroAdd.Properties.Resources.RemoveRow;
            this.removeRowButton.Location = new System.Drawing.Point(545, 12);
            this.removeRowButton.Name = "removeRowButton";
            this.removeRowButton.Size = new System.Drawing.Size(24, 24);
            this.removeRowButton.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
            this.removeRowButton.TabIndex = 2;
            this.removeRowButton.TabStop = false;
            this.removeRowButton.Click += new System.EventHandler(this.removeRowButton_Click);
            // 
            // switchRow1
            // 
            this.switchRow1.Location = new System.Drawing.Point(3, 3);
            this.switchRow1.Margin = new System.Windows.Forms.Padding(3, 3, 3, 1);
            this.switchRow1.Name = "switchRow1";
            this.switchRow1.Size = new System.Drawing.Size(581, 87);
            this.switchRow1.TabIndex = 0;
            // 
            // SelectionSwitch
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.AutoSize = true;
            this.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink;
            this.ClientSize = new System.Drawing.Size(605, 158);
            this.Controls.Add(this.mainPanel);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "SelectionSwitch";
            this.Padding = new System.Windows.Forms.Padding(9);
            this.Text = "Модульные рубильники";
            this.FormClosed += new System.Windows.Forms.FormClosedEventHandler(this.SelectionSwitch_FormClosed);
            this.Load += new System.EventHandler(this.SelectionSwitch_Load);
            this.mainPanel.ResumeLayout(false);
            this.mainPanel.PerformLayout();
            this.rowsPanel.ResumeLayout(false);
            this.bottomPanel.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.addRowButton)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.removeRowButton)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        private System.Windows.Forms.FlowLayoutPanel mainPanel;
        private System.Windows.Forms.FlowLayoutPanel rowsPanel;
        private ExcelMacroAdd.Forms.CustomUI.SwitchRowControl switchRow1;
        private System.Windows.Forms.Panel bottomPanel;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.PictureBox addRowButton;
        private System.Windows.Forms.PictureBox removeRowButton;
    }
}
