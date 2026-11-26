namespace ExcelMacroAdd.Models
{
    /// <summary>
    /// Существующее в базе сочетание характеристик автоматического выключателя в рамках серии
    /// </summary>
    public sealed class CircuitBreakerVariant
    {
        public CircuitBreakerVariant(int current, string kurve, string maxCurrent, string quantityPole)
        {
            Current = current;
            Kurve = kurve;
            MaxCurrent = maxCurrent;
            QuantityPole = quantityPole;
        }

        public int Current { get; }

        public string Kurve { get; }

        public string MaxCurrent { get; }

        public string QuantityPole { get; }
    }
}
