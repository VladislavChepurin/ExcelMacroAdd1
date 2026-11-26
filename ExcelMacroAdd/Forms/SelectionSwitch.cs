using ExcelMacroAdd.BusinessLayer.Interfaces;
using ExcelMacroAdd.Forms.CustomUI;
using ExcelMacroAdd.Models;
using ExcelMacroAdd.Serializable.Entity.Interfaces;
using ExcelMacroAdd.Services.Interfaces;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelMacroAdd.Forms
{
    internal partial class SelectionSwitch : Form
    {
        private readonly SwitchRowsController rowsController;

        private void SelectionSwitch_FormClosed(object sender, FormClosedEventArgs e)
        {
            SelectionModularDevices main = this.Owner as SelectionModularDevices;
            main?.Show();
        }

        public SelectionSwitch(IDataInXml dataInXml, ISwitchService switchService, IFormSettings formSettings)
        {
            TopMost = formSettings.FormTopMost;
            InitializeComponent();
            rowsController = new SwitchRowsController(dataInXml, switchService, rowsPanel, addRowButton, removeRowButton);
        }

        /// <summary>
        /// При старте инициализируется только первая группа
        /// </summary>
        private void SelectionSwitch_Load(object sender, EventArgs e)
        {
            rowsController.Start(switchRow1);
        }

        private void addRowButton_Click(object sender, EventArgs e)
        {
            rowsController.AddRow();
        }

        private void removeRowButton_Click(object sender, EventArgs e)
        {
            rowsController.RemoveLastRow();
        }

        /// <summary>
        /// Данный метод предназначен для извленчения уже заполненых данных из БД и запуска метода заполнения листа Excel
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void button1_Click(object sender, EventArgs e)
        {
            rowsController.WriteToExcel();
        }

        /// <summary>
        /// Особенности рубильников: характеристики ток и полюса.
        /// Общая логика групп находится в <see cref="DeviceRowsController{TControl}"/>.
        /// </summary>
        private sealed class SwitchRowsController : DeviceRowsController<SwitchRowControl>
        {
            private readonly ISwitchService switchService;

            public SwitchRowsController(
                IDataInXml dataInXml,
                ISwitchService switchService,
                FlowLayoutPanel rowsPanel,
                PictureBox addRowButton,
                PictureBox removeRowButton)
                : base(dataInXml, rowsPanel, addRowButton, removeRowButton)
            {
                this.switchService = switchService;
            }

            protected override string[] LoadVendors() =>
                switchService.GetAllUniqueVendors();

            protected override string[] LoadSeries(string vendor) =>
                switchService.GetAllUniqueSeries(vendor);

            protected override void AttachCharacteristicHandlers(DeviceRow<SwitchRowControl> row)
            {
                var control = row.Control;
                control.currentSelector.SelectedItemChanged += (sender, e) => CharacteristicChanged(row);
                control.polesSelector.SelectedItemChanged += (sender, e) => CharacteristicChanged(row);
            }

            protected override void OnSeriesChanged(DeviceRow<SwitchRowControl> row, string vendor, string series)
            {
                var data = switchService.GetDataSwitch(vendor, series);
                row.State = switchService.GetSwitchVariants(vendor, series);

                SetGroupLabel(row.Control.groupLabel, data.group);
                SelectDefaultCurrent(row.Control.currentSelector, data.current);
                UpdateAvailableCharacteristics(row);
            }

            /// <summary>
            /// Каскадно определяет доступные ячейки: ток -> полюса.
            /// Ток доступен, если он есть в выбранной серии; полюса - если в базе есть рубильник
            /// с выбранным током. Если выбранное значение стало недоступным, селектор сам переходит
            /// на первое доступное, поэтому итоговое сочетание всегда существует.
            /// </summary>
            protected override void UpdateAvailableCharacteristics(DeviceRow<SwitchRowControl> row)
            {
                var control = row.Control;

                RunWithoutSelectorEvents(() =>
                {
                    IEnumerable<SwitchVariant> variants =
                        row.State as SwitchVariant[] ?? new SwitchVariant[0];

                    // Ток доступен, если он есть в выбранной серии
                    control.currentSelector.SetAvailableItems(variants.Select(v => v.Current.ToString()));

                    string current = control.currentSelector.SelectedItem;
                    variants = variants.Where(v => v.Current.ToString() == current).ToArray();
                    control.polesSelector.SetAvailableItems(variants.Select(v => v.QuantityPole));
                });
            }

            protected override async Task<string> FindArticleAsync(DeviceRow<SwitchRowControl> row, string vendor, string series)
            {
                var control = row.Control;
                string currentText = control.currentSelector.SelectedItem;
                string poles = control.polesSelector.SelectedItem;

                // Пока не выбраны все характеристики, подбирать нечего
                if (currentText == null || poles == null)
                {
                    return null;
                }

                int.TryParse(currentText, out int current);

                var modules = await switchService.GetEntitySwitch(vendor, series, current, poles);

                return modules?.ArticleNumber;
            }
        }
    }
}
