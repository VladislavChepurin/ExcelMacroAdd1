using System.Windows.Forms;

namespace ExcelMacroAdd.Forms.CustomUI
{
    /// <summary>
    /// Общая часть групп выбора модульных аппаратов (автоматы, рубильники):
    /// вендор, серия, метка группы, количество и кнопка копирования вниз.
    /// Позволяет формам использовать общую логику DeviceRowsController.
    /// </summary>
    internal interface IDeviceRowControl
    {
        GroupBox GroupBox { get; }

        ComboBox VendorComboBox { get; }

        ComboBox SeriesComboBox { get; }

        Label GroupLabel { get; }

        TextBox QuantityTextBox { get; }

        PictureBox CopyDownPictureBox { get; }
    }
}
