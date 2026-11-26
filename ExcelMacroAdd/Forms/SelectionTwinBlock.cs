using ExcelMacroAdd.BusinessLayer.Interfaces;
using ExcelMacroAdd.Functions;
using ExcelMacroAdd.BusinessLayer.Models;
using ExcelMacroAdd.Serializable.Entity.Interfaces;
using ExcelMacroAdd.Services.Interfaces;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

namespace ExcelMacroAdd.Forms
{
    public partial class SelectionTwinBlock : Form
    {
        private const byte StartSwitchCurrent = 5;
        private readonly IDataInXml dataInXml;
        private readonly ITwinBlockService twinBlockService;
        private int? maxAuxiliaryContacts;
        private bool noContactAvailable;
        private bool ncContactAvailable;
        private bool updatingContactControls;
        private bool directHandleAvailable;
        private bool doorHandleAvailable;
        private bool updatingHandleControls;

        public SelectionTwinBlock(IDataInXml dataInXml, ITwinBlockService twinBlockService, IFormSettings formSettings)
        {
            InitializeComponent();
            ResizeRedraw = true;
            TopMost = formSettings.FormTopMost;
            this.dataInXml = dataInXml;
            this.twinBlockService = twinBlockService;

            checkBoxDirectMountingHandle.CheckedChanged += (s, e) => UpdateHandleControls();
            checkBoxHandleOnDoor.CheckedChanged += (s, e) => UpdateHandleControls();
            UpdateHandleControls();
            checkBoxPhaseBarrier.Enabled = false;

            comboBoxStockLength.DisplayMember = nameof(StockOption.Length);
            comboBoxStockLength.ValueMember = nameof(StockOption.Article);
            comboBoxStockLength.Enabled = false;
            checkBoxHandleRod.CheckedChanged += (s, e) =>
                comboBoxStockLength.Enabled = checkBoxHandleRod.Enabled && checkBoxHandleRod.Checked;

            numericUpDown1.Minimum = numericUpDown2.Minimum = 1;
            numericUpDown1.Maximum = numericUpDown2.Maximum = 9;
            numericUpDown1.Value = numericUpDown2.Value = 1;
            checkBox1.CheckedChanged += (s, e) => UpdateContactControls();
            checkBox2.CheckedChanged += (s, e) => UpdateContactControls();
            numericUpDown1.ValueChanged += (s, e) => UpdateContactControls();
            numericUpDown2.ValueChanged += (s, e) => UpdateContactControls();
            UpdateContactControls();

            comboBoxCurrent.SelectedIndexChanged += (s, e) => CheckingAvailableAccessories();
            checkBoxReverse.CheckedChanged += (s, e) => CheckingAvailableAccessories();
        }

        private void SelectionTwinBlock_Load(object sender, EventArgs e)
        {
            comboBoxCurrent.Items.AddRange(twinBlockService.GetComboBox1Items());
            comboBoxCurrent.SelectedIndex = StartSwitchCurrent;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);

            using (var pen = new Pen(Color.FromArgb(40, 0, 0, 100)))
            {
                int lineY = label1.Top - label1.Height / 2;
                e.Graphics.DrawLine(pen, label1.Left, lineY, ClientSize.Width - pictureBox.Left, lineY);
            }
        }

        private void CheckingAvailableAccessories()
        {
            if (comboBoxCurrent.SelectedItem == null)
            {
                LoadAuxiliaryContacts(null);
                LoadStocks(null);
                directHandleAvailable = doorHandleAvailable = false;
                UpdateHandleControls();
                UpdateCheckBox(checkBoxPhaseBarrier, null);
                btnGoSheet.Enabled = false;
                return;
            }

            var data = twinBlockService.GetDataInTableDb(comboBoxCurrent.SelectedItem.ToString(), checkBoxReverse.Checked);

            if (!string.IsNullOrEmpty(data.Item1))
            {
                pictureBox.Image =
                    ByteArrayToImage(twinBlockService.GetBlobPictureDb(comboBoxCurrent.SelectedItem.ToString(),
                        checkBoxReverse.Checked));
                btnGoSheet.Enabled = true;
            }
            else
            {
                pictureBox.Image = Properties.Resources.none;
                btnGoSheet.Enabled = false;
            }

            directHandleAvailable = !string.IsNullOrEmpty(data.Item2);
            doorHandleAvailable = !string.IsNullOrEmpty(data.Item3);
            UpdateHandleControls();
            LoadStocks(string.IsNullOrEmpty(data.Item1) ? null : comboBoxCurrent.SelectedItem.ToString());
            UpdateCheckBox(checkBoxAdditionalPole, data.Item4);
            UpdateCheckBox(checkBoxPhaseBarrier, data.Item5);
            LoadAuxiliaryContacts(string.IsNullOrEmpty(data.Item1) ? null : comboBoxCurrent.SelectedItem.ToString());

        }

        private void UpdateHandleControls()
        {
            if (updatingHandleControls) return;

            updatingHandleControls = true;
            try
            {
                if (!directHandleAvailable) checkBoxDirectMountingHandle.Checked = false;
                if (!doorHandleAvailable) checkBoxHandleOnDoor.Checked = false;
                if (checkBoxDirectMountingHandle.Checked) checkBoxHandleOnDoor.Checked = false;

                checkBoxDirectMountingHandle.Enabled = directHandleAvailable && !checkBoxHandleOnDoor.Checked;
                checkBoxHandleOnDoor.Enabled = doorHandleAvailable && !checkBoxDirectMountingHandle.Checked;
            }
            finally
            {
                updatingHandleControls = false;
            }
        }

        private void LoadStocks(string current)
        {
            var stocks = string.IsNullOrEmpty(current)
                ? Array.Empty<StockOption>()
                : twinBlockService.GetStocks(current, checkBoxReverse.Checked);
            comboBoxStockLength.DataSource = stocks;
            comboBoxStockLength.SelectedIndex = stocks.Length > 0 ? 0 : -1;
            checkBoxHandleRod.Enabled = stocks.Length > 0;
            if (stocks.Length == 0) checkBoxHandleRod.Checked = false;
            comboBoxStockLength.Enabled = checkBoxHandleRod.Enabled && checkBoxHandleRod.Checked;
        }

        private void LoadAuxiliaryContacts(string current)
        {
            maxAuxiliaryContacts = null;
            noContactAvailable = ncContactAvailable = false;

            if (!string.IsNullOrEmpty(current))
            {
                var contacts = twinBlockService.GetAuxiliaryContacts(current, checkBoxReverse.Checked);
                maxAuxiliaryContacts = contacts.MaxAuxiliaryContacts;
                noContactAvailable = !string.IsNullOrEmpty(contacts.NoContactArticle);
                ncContactAvailable = !string.IsNullOrEmpty(contacts.NcContactArticle);
            }

            updatingContactControls = true;
            try
            {
                checkBox1.Checked = checkBox2.Checked = false;
                numericUpDown1.Value = numericUpDown2.Value = 1;
            }
            finally
            {
                updatingContactControls = false;
            }

            UpdateContactControls();
        }

        private void UpdateContactControls()
        {
            if (updatingContactControls) return;

            updatingContactControls = true;
            try
            {
                bool applicable = maxAuxiliaryContacts.HasValue && maxAuxiliaryContacts.Value >= 0;
                int limit = applicable ? (maxAuxiliaryContacts.Value == 0 ? 18 : maxAuxiliaryContacts.Value) : 0;

                if (!applicable || !noContactAvailable) checkBox1.Checked = false;
                if (!applicable || !ncContactAvailable) checkBox2.Checked = false;

                int noCount = checkBox1.Checked ? (int)numericUpDown1.Value : 0;
                int ncCount = checkBox2.Checked ? (int)numericUpDown2.Value : 0;

                numericUpDown1.Maximum = Math.Max(1, Math.Min(9, limit - ncCount));
                noCount = checkBox1.Checked ? (int)numericUpDown1.Value : 0;
                numericUpDown2.Maximum = Math.Max(1, Math.Min(9, limit - noCount));
                ncCount = checkBox2.Checked ? (int)numericUpDown2.Value : 0;

                int remaining = limit - noCount - ncCount;
                checkBox1.Enabled = applicable && noContactAvailable && (checkBox1.Checked || remaining > 0);
                checkBox2.Enabled = applicable && ncContactAvailable && (checkBox2.Checked || remaining > 0);
                numericUpDown1.Enabled = checkBox1.Enabled && checkBox1.Checked;
                numericUpDown2.Enabled = checkBox2.Enabled && checkBox2.Checked;
            }
            finally
            {
                updatingContactControls = false;
            }
        }

        private void UpdateCheckBox(CheckBox checkBox, string itemValue)
        {
            bool shouldEnable = !string.IsNullOrEmpty(itemValue);
            checkBox.Enabled = shouldEnable;
            if (!shouldEnable) checkBox.Checked = false;
        }

        private Image ByteArrayToImage(byte[] byteArrayIn)
        {
            using (var ms = new MemoryStream(byteArrayIn))
            {
                var returnImage = Image.FromStream(ms);
                return returnImage;
            }
        }

        private void btnGoSheet_Click(object sender, EventArgs e)
        {
            if (!ValidateChildren() || comboBoxCurrent.SelectedItem == null) return;

            string current = comboBoxCurrent.SelectedItem.ToString();
            var data = twinBlockService.GetDataInTableDb(current, checkBoxReverse.Checked);
            if (string.IsNullOrEmpty(data.Item1)) return;

            if (checkBoxPhaseBarrier.Checked && string.IsNullOrEmpty(data.Item5))
            {
                MessageBox.Show("Межфазные перегородки недоступны для текущего рубильника.",
                    "Межфазные перегородки", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string stockArticle = null;
            if (checkBoxHandleRod.Checked)
            {
                var selectedStock = comboBoxStockLength.SelectedItem as StockOption;
                var availableStocks = twinBlockService.GetStocks(current, checkBoxReverse.Checked);
                if (selectedStock == null || !availableStocks.Any(s => s.Article == selectedStock.Article))
                {
                    MessageBox.Show("Выберите доступную длину штока для текущего рубильника.",
                        "Шток для ручки", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                stockArticle = selectedStock.Article;
            }

            int noCount = checkBox1.Checked ? (int)numericUpDown1.Value : 0;
            int ncCount = checkBox2.Checked ? (int)numericUpDown2.Value : 0;
            string noArticle = null;
            string ncArticle = null;

            if (noCount > 0 || ncCount > 0)
            {
                var contacts = twinBlockService.GetAuxiliaryContacts(current, checkBoxReverse.Checked);
                if (!contacts.MaxAuxiliaryContacts.HasValue || contacts.MaxAuxiliaryContacts.Value < 0 ||
                    (contacts.MaxAuxiliaryContacts.Value > 0 &&
                     noCount + ncCount > contacts.MaxAuxiliaryContacts.Value) ||
                    noCount > 9 || ncCount > 9 ||
                    (noCount > 0 && string.IsNullOrEmpty(contacts.NoContactArticle)) ||
                    (ncCount > 0 && string.IsNullOrEmpty(contacts.NcContactArticle)))
                {
                    MessageBox.Show("Выбранные допконтакты недоступны или превышают допустимое количество для рубильника.",
                        "Дополнительные контакты", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                noArticle = contacts.NoContactArticle;
                ncArticle = contacts.NcContactArticle;
            }

            using (var scope = new ExcelPerformanceScope(Globals.ThisAddIn.GetApplication()))
            {
                int offsetRow = 0;

                var writeExcel = new WriteExcel(dataInXml, "EKF", data.Item1, offsetRow, 1);
                writeExcel.Start();

                var itemsToProcess = new List<(string ItemValue, CheckBox CheckBox, int Amount)>
                {
                    (data.Item2, checkBoxDirectMountingHandle, 1),
                    (data.Item3, checkBoxHandleOnDoor, 1),
                    (stockArticle, checkBoxHandleRod, 1),
                    (data.Item4, checkBoxAdditionalPole, 1),
                    (noArticle, checkBox1, noCount),
                    (ncArticle, checkBox2, ncCount),
                    (data.Item5, checkBoxPhaseBarrier, 1)
                };

                foreach (var item in itemsToProcess)
                {
                    if (item.CheckBox.Checked && !string.IsNullOrEmpty(item.ItemValue))
                    {
                        writeExcel = new WriteExcel(dataInXml, "EKF", item.ItemValue, ++offsetRow, item.Amount);
                        writeExcel.Start();
                    }
                }
            }
        }

    }
}
