using System.Windows.Forms;

namespace ExcelMacroAdd.Forms.CustomUI
{
    /// <summary>
    /// Группа выбора одного рубильника: вендор, серия, ток, полюса, количество.
    /// Предназначена для динамического добавления на форму (до 6 групп).
    /// Бизнес-логики не содержит: вложенные элементы доступны как internal-поля.
    /// </summary>
    internal partial class SwitchRowControl : UserControl, IDeviceRowControl
    {
        public SwitchRowControl()
        {
            InitializeComponent();
        }

        GroupBox IDeviceRowControl.GroupBox => groupBox;

        ComboBox IDeviceRowControl.VendorComboBox => vendorComboBox;

        ComboBox IDeviceRowControl.SeriesComboBox => seriesComboBox;

        Label IDeviceRowControl.GroupLabel => groupLabel;

        TextBox IDeviceRowControl.QuantityTextBox => quantityTextBox;

        PictureBox IDeviceRowControl.CopyDownPictureBox => copyDownPictureBox;
    }
}
