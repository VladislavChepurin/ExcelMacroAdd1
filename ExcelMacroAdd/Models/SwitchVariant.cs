namespace ExcelMacroAdd.Models
{
    /// <summary>
    /// Существующее в базе сочетание характеристик рубильника в рамках серии
    /// </summary>
    public sealed class SwitchVariant
    {
        public SwitchVariant(int current, string quantityPole)
        {
            Current = current;
            QuantityPole = quantityPole;
        }

        public int Current { get; }

        public string QuantityPole { get; }
    }
}
