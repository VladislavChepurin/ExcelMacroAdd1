
namespace ExcelMacroAdd.DataLayer.Entity
{
    public class TwinBlockSwitch
    {
        public int Id { get; set; }
        public string Current { get; set; }
        public bool IsReverse { get; set; }
        public string Article { get; set; }
        public byte[] Picture { get; set; }

        // Внешний ключ
        public int? DirectMountingHandleId { get; set; }
        // Навигационное свойство
        public DirectMountingHandle DirectMountingHandle { get; set; }

        // Внешний ключ
        public int? DoorHandleId { get; set; }
        // Навигационное свойство
        public DoorHandle DoorHandle { get; set; }

        // Группа совместимых штоков (Stocks.Group).
        public int? StockGroup { get; set; }

        // Внешний ключ
        public int? AdditionalPoleId { get; set; }
        // Навигационное свойство
        public AdditionalPole AdditionalPole { get; set; }

        public int? PhaseBarrierId { get; set; }
        public PhaseBarrier PhaseBarrier { get; set; }

        // Внешний ключ
        public int? NoContactId { get; set; }
        // Навигационное свойство
        public TwinBlockAuxiliaryContact NoContact { get; set; }

        // Внешний ключ
        public int? NcContactId { get; set; }
        // Навигационное свойство
        public TwinBlockAuxiliaryContact NcContact { get; set; }

        // Суммарный максимум допконтактов: 0 — без ограничения, null — не применяется.
        public int? MaxAuxiliaryContacts { get; set; }
    }
}
