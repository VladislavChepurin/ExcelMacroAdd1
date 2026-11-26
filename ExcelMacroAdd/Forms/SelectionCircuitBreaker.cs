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
    internal partial class SelectionCircuitBreaker : Form
    {
        private readonly CircuitBreakerRowsController rowsController;

        private void SelectionCircuitBreaker_FormClosed(object sender, FormClosedEventArgs e)
        {
            SelectionModularDevices main = this.Owner as SelectionModularDevices;
            main?.Show();
        }

        public SelectionCircuitBreaker(IDataInXml dataInXml, ICircuitBreakerService circuitBreakerService, IFormSettings formSettings)
        {
            TopMost = formSettings.FormTopMost;
            InitializeComponent();
            rowsController = new CircuitBreakerRowsController(dataInXml, circuitBreakerService, rowsPanel, addRowButton, removeRowButton);
        }

        /// <summary>
        /// При старте инициализируется только первая группа
        /// </summary>
        private void SelectionCircuitBreaker_Load(object sender, EventArgs e)
        {
            rowsController.Start(circuitBreakerRow1);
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
        /// Особенности автоматических выключателей: характеристики ток, кривая, Icn, полюса.
        /// Общая логика групп находится в <see cref="DeviceRowsController{TControl}"/>.
        /// </summary>
        private sealed class CircuitBreakerRowsController : DeviceRowsController<CircuitBreakerRowControl>
        {
            private readonly ICircuitBreakerService circuitBreakerService;

            public CircuitBreakerRowsController(
                IDataInXml dataInXml,
                ICircuitBreakerService circuitBreakerService,
                FlowLayoutPanel rowsPanel,
                PictureBox addRowButton,
                PictureBox removeRowButton)
                : base(dataInXml, rowsPanel, addRowButton, removeRowButton)
            {
                this.circuitBreakerService = circuitBreakerService;
            }

            protected override string[] LoadVendors() =>
                circuitBreakerService.GetAllUniqueVendors();

            protected override string[] LoadSeries(string vendor) =>
                circuitBreakerService.GetAllUniqueSeries(vendor);

            protected override void AttachCharacteristicHandlers(DeviceRow<CircuitBreakerRowControl> row)
            {
                var control = row.Control;
                control.currentSelector.SelectedItemChanged += (sender, e) => CharacteristicChanged(row);
                control.curveSelector.SelectedItemChanged += (sender, e) => CharacteristicChanged(row);
                control.maxCurrentSelector.SelectedItemChanged += (sender, e) => CharacteristicChanged(row);
                control.polesSelector.SelectedItemChanged += (sender, e) => CharacteristicChanged(row);
            }

            protected override void OnSeriesChanged(DeviceRow<CircuitBreakerRowControl> row, string vendor, string series)
            {
                var data = circuitBreakerService.GetDataCircuitBreaker(vendor, series);
                row.State = circuitBreakerService.GetCircuitBreakerVariants(vendor, series);

                SetGroupLabel(row.Control.groupLabel, data.group);
                SelectDefaultCurrent(row.Control.currentSelector, data.current);
                UpdateAvailableCharacteristics(row);
            }

            /// <summary>
            /// Каскадно определяет доступные ячейки: ток -> кривая -> Icn -> полюса.
            /// Ток доступен, если он есть в выбранной серии; остальные значения - если в базе
            /// есть автомат с уже выбранными характеристиками слева. Если выбранное значение стало
            /// недоступным, селектор сам переходит на первое доступное, поэтому итоговое сочетание всегда существует.
            /// </summary>
            protected override void UpdateAvailableCharacteristics(DeviceRow<CircuitBreakerRowControl> row)
            {
                var control = row.Control;

                RunWithoutSelectorEvents(() =>
                {
                    IEnumerable<CircuitBreakerVariant> variants =
                        row.State as CircuitBreakerVariant[] ?? new CircuitBreakerVariant[0];

                    // Ток доступен, если он есть в выбранной серии
                    control.currentSelector.SetAvailableItems(variants.Select(v => v.Current.ToString()));

                    string current = control.currentSelector.SelectedItem;
                    variants = variants.Where(v => v.Current.ToString() == current).ToArray();
                    control.curveSelector.SetAvailableItems(variants.Select(v => v.Kurve));

                    string curve = control.curveSelector.SelectedItem;
                    variants = variants.Where(v => v.Kurve == curve).ToArray();
                    control.maxCurrentSelector.SetAvailableItems(variants.Select(v => v.MaxCurrent));

                    string maxCurrent = control.maxCurrentSelector.SelectedItem;
                    variants = variants.Where(v => v.MaxCurrent == maxCurrent).ToArray();
                    control.polesSelector.SetAvailableItems(variants.Select(v => v.QuantityPole));
                });
            }

            protected override async Task<string> FindArticleAsync(DeviceRow<CircuitBreakerRowControl> row, string vendor, string series)
            {
                var control = row.Control;
                string currentText = control.currentSelector.SelectedItem;
                string curve = control.curveSelector.SelectedItem;
                string maxCurrent = control.maxCurrentSelector.SelectedItem;
                string poles = control.polesSelector.SelectedItem;

                // Пока не выбраны все характеристики, подбирать нечего
                if (currentText == null || curve == null || maxCurrent == null || poles == null)
                {
                    return null;
                }

                int.TryParse(currentText, out int current);

                var modules = await circuitBreakerService.GetEntityCircuitBreaker(
                    vendor,
                    series,
                    current,
                    curve,
                    maxCurrent,
                    poles);

                return modules?.ArticleNumber;
            }
        }
    }
}
