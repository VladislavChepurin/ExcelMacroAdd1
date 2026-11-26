using ExcelMacroAdd.Forms.CustomUI;
using ExcelMacroAdd.Functions;
using ExcelMacroAdd.Services.Interfaces;
using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelMacroAdd.Forms
{
    /// <summary>
    /// Одна группа выбора аппарата: элемент на форме и его текущее состояние
    /// </summary>
    internal sealed class DeviceRow<TControl>
        where TControl : UserControl, IDeviceRowControl
    {
        public DeviceRow(TControl control)
        {
            Control = control;
        }

        public TControl Control { get; }

        /// <summary>
        /// Данные конкретной формы (например, существующие сочетания характеристик серии)
        /// </summary>
        public object State { get; set; }

        /// <summary>
        /// Артикул подобранного аппарата; null, если аппарат не найден
        /// </summary>
        public string Article { get; set; }

        /// <summary>
        /// Вендор подобранного аппарата
        /// </summary>
        public string Vendor { get; set; }

        /// <summary>
        /// Номер последнего запроса к базе: устаревшие ответы игнорируются
        /// </summary>
        public int CheckVersion { get; set; }
    }

    /// <summary>
    /// Общая логика форм выбора модульных аппаратов с динамическими группами:
    /// добавление и удаление групп кнопками "+" и "-" (от 1 до 6), заполнение новой группы
    /// вендором и серией предыдущей, копирование вендора и серии вниз, подбор артикула и вывод в Excel.
    /// Наследник описывает только свое: откуда брать данные и какие у группы характеристики.
    /// </summary>
    internal abstract class DeviceRowsController<TControl>
        where TControl : UserControl, IDeviceRowControl, new()
    {
        private const int MinRowCount = 1;
        private const int MaxRowCount = 6;

        private readonly IDataInXml dataInXml;
        private readonly FlowLayoutPanel rowsPanel;
        private readonly PictureBox addRowButton;
        private readonly PictureBox removeRowButton;
        private readonly List<DeviceRow<TControl>> rows = new List<DeviceRow<TControl>>();

        // Картинки кнопок "+" и "-" в обычном и недоступном ("сером") виде
        private readonly Image addRowImage;
        private readonly Image addRowDisabledImage;
        private readonly Image removeRowImage;
        private readonly Image removeRowDisabledImage;

        private string[] vendors = new string[0];
        private bool suppressSelectorEvents;

        protected DeviceRowsController(
            IDataInXml dataInXml,
            FlowLayoutPanel rowsPanel,
            PictureBox addRowButton,
            PictureBox removeRowButton)
        {
            this.dataInXml = dataInXml;
            this.rowsPanel = rowsPanel;
            this.addRowButton = addRowButton;
            this.removeRowButton = removeRowButton;

            addRowImage = addRowButton.Image;
            addRowDisabledImage = ToolStripRenderer.CreateDisabledImage(addRowImage);
            removeRowImage = removeRowButton.Image;
            removeRowDisabledImage = ToolStripRenderer.CreateDisabledImage(removeRowImage);

            UpdateRowButtons();
        }

        #region Что описывает наследник

        protected abstract string[] LoadVendors();

        protected abstract string[] LoadSeries(string vendor);

        /// <summary>
        /// Подписывает селекторы характеристик группы на <see cref="CharacteristicChanged"/>
        /// </summary>
        protected abstract void AttachCharacteristicHandlers(DeviceRow<TControl> row);

        /// <summary>
        /// В группе выбрана другая серия: нужно загрузить ее данные и обновить доступные характеристики
        /// </summary>
        protected abstract void OnSeriesChanged(DeviceRow<TControl> row, string vendor, string series);

        /// <summary>
        /// Каскадно определяет доступные ячейки селекторов группы
        /// </summary>
        protected abstract void UpdateAvailableCharacteristics(DeviceRow<TControl> row);

        /// <summary>
        /// Ищет в базе аппарат с выбранными в группе характеристиками.
        /// Возвращает артикул или null, если аппарат не найден либо выбраны не все характеристики.
        /// </summary>
        protected abstract Task<string> FindArticleAsync(DeviceRow<TControl> row, string vendor, string series);

        #endregion

        #region Добавление и удаление групп

        /// <summary>
        /// При старте инициализируется только первая группа
        /// </summary>
        public void Start(TControl firstControl)
        {
            vendors = LoadVendors() ?? new string[0];
            InitializeRow(firstControl, null);
            UpdateRowButtons();
        }

        /// <summary>
        /// Добавляет новую группу снизу и заполняет ее вендором и серией предыдущей группы.
        /// Высота окна увеличивается автоматически (AutoSize формы).
        /// </summary>
        public void AddRow()
        {
            if (rows.Count == 0 || rows.Count >= MaxRowCount)
            {
                return;
            }

            DeviceRow<TControl> previousRow = rows[rows.Count - 1];

            var control = new TControl();
            control.GroupBox.Text = (rows.Count + 1).ToString();
            rowsPanel.Controls.Add(control);

            InitializeRow(control, previousRow);
            UpdateRowButtons();
        }

        /// <summary>
        /// Удаляет последнюю группу. Высота окна уменьшается автоматически.
        /// </summary>
        public void RemoveLastRow()
        {
            if (rows.Count <= MinRowCount)
            {
                return;
            }

            DeviceRow<TControl> row = rows[rows.Count - 1];
            rows.Remove(row);

            // Ответ базы на незавершенный запрос этой группы больше не нужен
            row.CheckVersion++;
            rowsPanel.Controls.Remove(row.Control);
            row.Control.Dispose();

            UpdateRowButtons();
        }

        /// <summary>
        /// "-" недоступен при одной группе, "+" недоступен при шести группах
        /// </summary>
        private void UpdateRowButtons()
        {
            int count = rowsPanel.Controls.Count;
            bool canAdd = count < MaxRowCount;
            bool canRemove = count > MinRowCount;

            // PictureBox сам не "сереет" при Enabled = false, поэтому подменяется картинка
            addRowButton.Enabled = canAdd;
            addRowButton.Image = canAdd ? addRowImage : addRowDisabledImage;

            removeRowButton.Enabled = canRemove;
            removeRowButton.Image = canRemove ? removeRowImage : removeRowDisabledImage;
        }

        #endregion

        #region Инициализация группы, вендор и серия

        /// <summary>
        /// Подключает группу к логике формы и заполняет ее.
        /// Первая группа получает вендора по умолчанию, остальные - вендора и серию группы-источника.
        /// </summary>
        private void InitializeRow(TControl control, DeviceRow<TControl> sourceRow)
        {
            var row = new DeviceRow<TControl>(control);
            rows.Add(row);

            control.VendorComboBox.SelectedIndexChanged += (sender, e) => HandleVendorChanged(row);
            control.SeriesComboBox.SelectedIndexChanged += (sender, e) => HandleSeriesChanged(row);
            control.QuantityTextBox.KeyPress += (sender, e) => HandleQuantityKeyPress(e);
            control.CopyDownPictureBox.Click += (sender, e) => CopyVendorAndSeriesDown(row);
            AttachCharacteristicHandlers(row);

            control.VendorComboBox.Items.AddRange(vendors);

            if (sourceRow != null)
            {
                CopyVendorAndSeries(sourceRow, row);
                return;
            }

            int vendorCount = control.VendorComboBox.Items.Count;
            if (vendorCount > 0)
            {
                control.VendorComboBox.SelectedIndex = vendorCount > 1 ? 1 : 0;
            }
        }

        /// <summary>
        /// Нажатие на кнопку со стрелкой вниз: вендор и серия этой группы копируются во все группы ниже
        /// </summary>
        private void CopyVendorAndSeriesDown(DeviceRow<TControl> sourceRow)
        {
            int sourceIndex = rows.IndexOf(sourceRow);
            if (sourceIndex < 0)
            {
                return;
            }

            for (int i = sourceIndex + 1; i < rows.Count; i++)
            {
                CopyVendorAndSeries(sourceRow, rows[i]);
            }
        }

        /// <summary>
        /// Переносит вендора и серию из одной группы в другую.
        /// Смена вендора сама перезагружает список серий, смена серии - доступные характеристики.
        /// </summary>
        private static void CopyVendorAndSeries(DeviceRow<TControl> sourceRow, DeviceRow<TControl> targetRow)
        {
            SelectSameItem(sourceRow.Control.VendorComboBox, targetRow.Control.VendorComboBox);
            SelectSameItem(sourceRow.Control.SeriesComboBox, targetRow.Control.SeriesComboBox);
        }

        private static void SelectSameItem(ComboBox source, ComboBox target)
        {
            int index = source.SelectedIndex;
            if (index >= 0 && index < target.Items.Count)
            {
                target.SelectedIndex = index;
            }
        }

        private void HandleVendorChanged(DeviceRow<TControl> row)
        {
            ComboBox seriesComboBox = row.Control.SeriesComboBox;
            string vendor = row.Control.VendorComboBox.Text;
            string[] loadSeries = LoadSeries(vendor) ?? new string[0];

            seriesComboBox.Items.Clear();
            seriesComboBox.Items.AddRange(loadSeries);

            if (loadSeries.Length > 0)
            {
                seriesComboBox.SelectedIndex = 0;
            }
        }

        private void HandleSeriesChanged(DeviceRow<TControl> row)
        {
            string vendor = row.Control.VendorComboBox.Text;
            string series = row.Control.SeriesComboBox.Text;

            OnSeriesChanged(row, vendor, series);
            RefreshArticle(row);
        }

        private static void HandleQuantityKeyPress(KeyPressEventArgs e)
        {
            char number = e.KeyChar;
            if (!char.IsDigit(number) && number != 8)
            {
                e.Handled = true;
            }
        }

        #endregion

        #region Помощники для наследника

        /// <summary>
        /// Общий обработчик селекторов характеристик группы
        /// </summary>
        protected void CharacteristicChanged(DeviceRow<TControl> row)
        {
            if (suppressSelectorEvents)
            {
                return;
            }

            UpdateAvailableCharacteristics(row);
            RefreshArticle(row);
        }

        /// <summary>
        /// Выполняет действие, не реагируя на события селекторов (для программной смены выбора)
        /// </summary>
        protected void RunWithoutSelectorEvents(Action action)
        {
            bool previous = suppressSelectorEvents;
            suppressSelectorEvents = true;
            try
            {
                action();
            }
            finally
            {
                suppressSelectorEvents = previous;
            }
        }

        /// <summary>
        /// Наборы ячеек фиксированы (заданы в дизайнере), от серии зависит только их доступность.
        /// Если выбранного тока в новой серии нет, выбирается ток по умолчанию (шестой по счету в серии).
        /// </summary>
        protected void SelectDefaultCurrent(CharacteristicSelector currentSelector, int[] seriesCurrents)
        {
            string[] currents = (seriesCurrents ?? new int[0])
                .OrderBy(i => i)
                .Select(i => i.ToString())
                .ToArray();

            string selectedCurrent = currentSelector.SelectedItem;
            if (selectedCurrent != null && currents.Contains(selectedCurrent))
            {
                return;
            }

            string defaultCurrent = currents.Length > 5 ? currents[5] : currents.FirstOrDefault();

            RunWithoutSelectorEvents(() =>
            {
                currentSelector.SetAvailableItems(currents);
                currentSelector.SelectedItem = defaultCurrent;
            });
        }

        protected static void SetGroupLabel(Label label, string group)
        {
            if (group != null)
            {
                label.Visible = true;
                label.Text = group;
                return;
            }

            label.Visible = false;
        }

        #endregion

        #region Подбор артикула и вывод в Excel

        /// <summary>
        /// Ищет в базе аппарат с выбранными в группе характеристиками и запоминает его артикул
        /// </summary>
        private async void RefreshArticle(DeviceRow<TControl> row)
        {
            TControl control = row.Control;
            int version = ++row.CheckVersion;

            string vendor = control.VendorComboBox.SelectedItem?.ToString();
            string series = control.SeriesComboBox.SelectedItem?.ToString();

            if (vendor == null || series == null)
            {
                SetRowResult(row, null, null);
                return;
            }

            try
            {
                string article = await FindArticleAsync(row, vendor, series);

                // Пока шел запрос, выбор в группе изменился или группа удалена
                if (version != row.CheckVersion || control.IsDisposed)
                {
                    return;
                }

                SetRowResult(row, article != null ? vendor : null, article);
            }
            catch (DataException)
            {
                ResetRowResultAfterError(row, version);
                MessageError(
                    "Не удалось подключиться к базе данных, просьба проверить наличие или доступность файла базы данных",
                    "Ошибка базы данных");
            }
            catch (Exception e)
            {
                ResetRowResultAfterError(row, version);
                MessageError(
                    $"Произошла непредвиденная ошибка, пожайлуста сделайте скриншот ошибки, и передайте его разработчику.\n {e.Message}",
                    "Ошибка базы данных");
            }
        }

        /// <summary>
        /// При ошибке базы артикул группы сбрасывается, чтобы в Excel не попал аппарат от предыдущего выбора.
        /// Если пока шел запрос выбор в группе уже изменился, результат нового запроса не трогается.
        /// </summary>
        private static void ResetRowResultAfterError(DeviceRow<TControl> row, int version)
        {
            if (version == row.CheckVersion)
            {
                SetRowResult(row, null, null);
            }
        }

        private static void SetRowResult(DeviceRow<TControl> row, string vendor, string article)
        {
            row.Vendor = vendor;
            row.Article = article;
        }

        /// <summary>
        /// Выводит в Excel аппараты всех групп на форме, для которых аппарат найден в базе
        /// </summary>
        public void WriteToExcel()
        {
            using (var scope = new ExcelPerformanceScope(Globals.ThisAddIn.GetApplication()))
            {
                int offsetRow = default;
                foreach (var row in rows)
                {
                    if (row.Article == null)
                    {
                        continue;
                    }

                    int.TryParse(row.Control.QuantityTextBox.Text, out int quantity);

                    var writeExcel = new WriteExcel(dataInXml, row.Vendor, row.Article, offsetRow++, quantity);
                    writeExcel.Start();
                }
            }
        }

        private static void MessageError(string textMessage, string textAttribute)
        {
            MessageBox.Show(
                textMessage,
                textAttribute,
                MessageBoxButtons.OK,
                MessageBoxIcon.Error,
                MessageBoxDefaultButton.Button1,
                MessageBoxOptions.DefaultDesktopOnly);
        }

        #endregion
    }
}
