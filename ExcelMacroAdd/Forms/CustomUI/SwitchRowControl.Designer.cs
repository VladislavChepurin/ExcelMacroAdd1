namespace ExcelMacroAdd.Forms.CustomUI
{
    partial class SwitchRowControl
    {
        /// <summary> 
        /// Обязательная переменная конструктора.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary> 
        /// Освободить все используемые ресурсы.
        /// </summary>
        /// <param name="disposing">истинно, если управляемый ресурс должен быть удален; иначе ложно.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Код, автоматически созданный конструктором компонентов

        /// <summary> 
        /// Требуемый метод для поддержки конструктора — не изменяйте 
        /// содержимое этого метода с помощью редактора кода.
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            this.groupBox = new System.Windows.Forms.GroupBox();
            this.vendorLabel = new System.Windows.Forms.Label();
            this.vendorComboBox = new System.Windows.Forms.ComboBox();
            this.seriesLabel = new System.Windows.Forms.Label();
            this.seriesComboBox = new System.Windows.Forms.ComboBox();
            this.groupLabel = new System.Windows.Forms.Label();
            this.quantityLabel = new System.Windows.Forms.Label();
            this.quantityTextBox = new System.Windows.Forms.TextBox();
            this.copyDownPictureBox = new System.Windows.Forms.PictureBox();
            this.currentLabel = new System.Windows.Forms.Label();
            this.currentSelector = new ExcelMacroAdd.Forms.CustomUI.CharacteristicSelector();
            this.polesLabel = new System.Windows.Forms.Label();
            this.polesSelector = new ExcelMacroAdd.Forms.CustomUI.CharacteristicSelector();
            this.toolTip = new System.Windows.Forms.ToolTip(this.components);
            this.groupBox.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.copyDownPictureBox)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox
            // 
            this.groupBox.Controls.Add(this.vendorLabel);
            this.groupBox.Controls.Add(this.vendorComboBox);
            this.groupBox.Controls.Add(this.seriesLabel);
            this.groupBox.Controls.Add(this.seriesComboBox);
            this.groupBox.Controls.Add(this.groupLabel);
            this.groupBox.Controls.Add(this.quantityLabel);
            this.groupBox.Controls.Add(this.quantityTextBox);
            this.groupBox.Controls.Add(this.copyDownPictureBox);
            this.groupBox.Controls.Add(this.currentLabel);
            this.groupBox.Controls.Add(this.currentSelector);
            this.groupBox.Controls.Add(this.polesLabel);
            this.groupBox.Controls.Add(this.polesSelector);
            this.groupBox.Location = new System.Drawing.Point(0, 0);
            this.groupBox.Name = "groupBox";
            this.groupBox.Size = new System.Drawing.Size(581, 87);
            this.groupBox.TabIndex = 0;
            this.groupBox.TabStop = false;
            this.groupBox.Text = "1";
            // 
            // vendorLabel
            // 
            this.vendorLabel.AutoSize = true;
            this.vendorLabel.Location = new System.Drawing.Point(6, 12);
            this.vendorLabel.Name = "vendorLabel";
            this.vendorLabel.Size = new System.Drawing.Size(44, 13);
            this.vendorLabel.TabIndex = 0;
            this.vendorLabel.Text = "Вендор";
            // 
            // vendorComboBox
            // 
            this.vendorComboBox.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.vendorComboBox.FormattingEnabled = true;
            this.vendorComboBox.Location = new System.Drawing.Point(9, 30);
            this.vendorComboBox.Name = "vendorComboBox";
            this.vendorComboBox.Size = new System.Drawing.Size(65, 21);
            this.vendorComboBox.TabIndex = 1;
            // 
            // seriesLabel
            // 
            this.seriesLabel.AutoSize = true;
            this.seriesLabel.Location = new System.Drawing.Point(81, 12);
            this.seriesLabel.Name = "seriesLabel";
            this.seriesLabel.Size = new System.Drawing.Size(38, 13);
            this.seriesLabel.TabIndex = 2;
            this.seriesLabel.Text = "Серия";
            // 
            // seriesComboBox
            // 
            this.seriesComboBox.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.seriesComboBox.FormattingEnabled = true;
            this.seriesComboBox.Location = new System.Drawing.Point(84, 30);
            this.seriesComboBox.Name = "seriesComboBox";
            this.seriesComboBox.Size = new System.Drawing.Size(90, 21);
            this.seriesComboBox.TabIndex = 3;
            // 
            // groupLabel
            // 
            this.groupLabel.AutoSize = true;
            this.groupLabel.Location = new System.Drawing.Point(182, 34);
            this.groupLabel.Name = "groupLabel";
            this.groupLabel.Size = new System.Drawing.Size(42, 13);
            this.groupLabel.TabIndex = 4;
            this.groupLabel.Text = "Группа";
            // 
            // quantityLabel
            // 
            this.quantityLabel.AutoSize = true;
            this.quantityLabel.Location = new System.Drawing.Point(452, 34);
            this.quantityLabel.Name = "quantityLabel";
            this.quantityLabel.Size = new System.Drawing.Size(41, 13);
            this.quantityLabel.TabIndex = 5;
            this.quantityLabel.Text = "Кол-во";
            // 
            // quantityTextBox
            // 
            this.quantityTextBox.Location = new System.Drawing.Point(497, 30);
            this.quantityTextBox.Name = "quantityTextBox";
            this.quantityTextBox.Size = new System.Drawing.Size(36, 20);
            this.quantityTextBox.TabIndex = 6;
            // 
            // copyDownPictureBox
            // 
            this.copyDownPictureBox.Cursor = System.Windows.Forms.Cursors.Hand;
            this.copyDownPictureBox.Image = global::ExcelMacroAdd.Properties.Resources.CopyDown;
            this.copyDownPictureBox.Location = new System.Drawing.Point(545, 28);
            this.copyDownPictureBox.Name = "copyDownPictureBox";
            this.copyDownPictureBox.Size = new System.Drawing.Size(24, 24);
            this.copyDownPictureBox.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
            this.copyDownPictureBox.TabIndex = 7;
            this.copyDownPictureBox.TabStop = false;
            this.toolTip.SetToolTip(this.copyDownPictureBox, "Скопировать вендора и серию в группы ниже");
            // 
            // currentLabel
            // 
            this.currentLabel.AutoSize = true;
            this.currentLabel.Location = new System.Drawing.Point(6, 62);
            this.currentLabel.Name = "currentLabel";
            this.currentLabel.Size = new System.Drawing.Size(39, 13);
            this.currentLabel.TabIndex = 8;
            this.currentLabel.Text = "Ток, А";
            // 
            // currentSelector
            // 
            this.currentSelector.Items = new string[] {
        "16",
        "20",
        "25",
        "32",
        "40",
        "50",
        "63",
        "80",
        "100",
        "125"};
            this.currentSelector.Location = new System.Drawing.Point(56, 58);
            this.currentSelector.Name = "currentSelector";
            this.currentSelector.Size = new System.Drawing.Size(328, 22);
            this.currentSelector.StretchCells = true;
            this.currentSelector.TabIndex = 9;
            // 
            // polesLabel
            // 
            this.polesLabel.AutoSize = true;
            this.polesLabel.Location = new System.Drawing.Point(394, 62);
            this.polesLabel.Name = "polesLabel";
            this.polesLabel.Size = new System.Drawing.Size(53, 13);
            this.polesLabel.TabIndex = 10;
            this.polesLabel.Text = "Полюсов";
            // 
            // polesSelector
            // 
            this.polesSelector.Items = new string[] {
        "1",
        "2",
        "3",
        "4"};
            this.polesSelector.Location = new System.Drawing.Point(451, 58);
            this.polesSelector.Name = "polesSelector";
            this.polesSelector.Size = new System.Drawing.Size(118, 22);
            this.polesSelector.StretchCells = true;
            this.polesSelector.TabIndex = 11;
            // 
            // SwitchRowControl
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.groupBox);
            this.Margin = new System.Windows.Forms.Padding(3, 3, 3, 1);
            this.Name = "SwitchRowControl";
            this.Size = new System.Drawing.Size(581, 87);
            this.groupBox.ResumeLayout(false);
            this.groupBox.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.copyDownPictureBox)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.ToolTip toolTip;
        internal System.Windows.Forms.GroupBox groupBox;
        internal System.Windows.Forms.Label vendorLabel;
        internal System.Windows.Forms.ComboBox vendorComboBox;
        internal System.Windows.Forms.Label seriesLabel;
        internal System.Windows.Forms.ComboBox seriesComboBox;
        internal System.Windows.Forms.Label groupLabel;
        internal System.Windows.Forms.Label quantityLabel;
        internal System.Windows.Forms.TextBox quantityTextBox;
        internal System.Windows.Forms.PictureBox copyDownPictureBox;
        internal System.Windows.Forms.Label currentLabel;
        internal ExcelMacroAdd.Forms.CustomUI.CharacteristicSelector currentSelector;
        internal System.Windows.Forms.Label polesLabel;
        internal ExcelMacroAdd.Forms.CustomUI.CharacteristicSelector polesSelector;
    }
}
