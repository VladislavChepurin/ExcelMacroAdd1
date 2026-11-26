using ExcelMacroAdd.Services;
using Microsoft.Office.Interop.Excel;
using System;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace ExcelMacroAdd.Functions
{
    /// <summary>
    /// Нормализация стоимости в выделенном диапазоне ячеек.
    ///
    /// Приводит текстовую запись цены к числу и выставляет ячейке числовой формат
    /// с двумя знаками после запятой ("0.00"). Разделитель дробной части при
    /// отображении берётся из региональных настроек (в русской локали — запятая).
    /// Поддерживаются любые сочетания разделителей во входных данных:
    ///   «25 844,45» (пробел — разделитель тысяч, запятая перед копейками),
    ///   «25844.45»  (точка перед копейками),
    ///   «25844-45»  (тире перед копейками),
    ///   «1 234 567,89» и т.п. → 25844,45 / 1234567,89
    ///
    /// Ячейка игнорируется, если содержит что-либо, кроме цифр, пробелов,
    /// точек, запятых и тире (в частности, любые буквы A-Z / А-Я).
    ///
    /// Обход диапазона последовательный: внешний цикл по горизонтали (столбцы),
    /// внутренний — по вертикали (строки).
    /// </summary>
    internal sealed class NormaliseNumber : AbstractFunctions
    {
        // Числовой формат: два знака после запятой.
        private const string NumericFormat = "0.00";

        // Допустимый состав ячейки: только цифры, пробелы (включая неразрывный),
        // точки, запятые и тире (обычное, en-dash, em-dash).
        private static readonly Regex AllowedPattern =
            new Regex(@"^[0-9\s .,\-–—]+$", RegexOptions.Compiled);

        // Разделители дробной части (последний из встреченных считается десятичным).
        private static readonly char[] Separators = { '.', ',', '-', '–', '—' };

        public override void Start()
        {
            Range selection = null;
            Range rows = null;
            Range columns = null;

            try
            {
                selection = Application.Selection as Range;
                if (selection == null)
                {
                    MessageInformation("Выделите диапазон ячеек.", "Внимание!");
                    return;
                }

                rows = selection.Rows;
                columns = selection.Columns;
                int rowCount = rows.Count;
                int columnCount = columns.Count;

                // Внешний цикл — горизонталь (столбцы), внутренний — вертикаль (строки).
                for (int column = 1; column <= columnCount; column++)
                {
                    for (int row = 1; row <= rowCount; row++)
                    {
                        Range cell = null;
                        try
                        {
                            cell = selection.Cells[row, column] as Range;
                            if (cell == null)
                            {
                                continue;
                            }

                            // Нормализуем только текстовые значения; готовые числа не трогаем.
                            if (cell.Value2 is string text && TryNormalise(text, out double value))
                            {
                                // Числовой формат с двумя знаками после запятой + само число.
                                cell.NumberFormat = NumericFormat;
                                cell.Value2 = value;
                            }
                        }
                        finally
                        {
                            ReleaseComObject(cell);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageError($"Ошибка: {ex.Message}\n{ex.StackTrace}", "Ошибка нормализации");
                Logger.LogException(ex);
            }
            finally
            {
                ReleaseComObject(columns);
                ReleaseComObject(rows);
                ReleaseComObject(selection);
            }
        }

        /// <summary>
        /// Пытается привести строку к числу. Возвращает false, если строка содержит
        /// недопустимые символы или не содержит цифр — такую ячейку оставляем как есть.
        /// Разбор ведётся в инвариантной культуре (разделитель — точка).
        /// </summary>
        private static bool TryNormalise(string source, out double value)
        {
            value = 0d;

            if (string.IsNullOrWhiteSpace(source))
            {
                return false;
            }

            string trimmed = source.Trim();

            // Присутствуют буквы или иные посторонние символы — игнорируем ячейку.
            if (!AllowedPattern.IsMatch(trimmed))
            {
                return false;
            }

            // Убираем все пробелы (разделители тысяч) — остаются цифры и разделители.
            string compact = Regex.Replace(trimmed, @"[\s ]", string.Empty);

            string normalised;
            int lastSeparator = compact.LastIndexOfAny(Separators);
            if (lastSeparator < 0)
            {
                // Разделителей нет — только целая часть.
                normalised = new string(compact.Where(char.IsDigit).ToArray());
            }
            else
            {
                string integerPart = new string(compact.Substring(0, lastSeparator).Where(char.IsDigit).ToArray());
                string fractionPart = new string(compact.Substring(lastSeparator + 1).Where(char.IsDigit).ToArray());

                normalised = fractionPart.Length > 0
                    ? integerPart + "." + fractionPart
                    : integerPart;
            }

            if (normalised.Length == 0 || !normalised.Any(char.IsDigit))
            {
                return false;
            }

            return double.TryParse(normalised, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
        }

        private static void ReleaseComObject(object comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject))
            {
                Marshal.ReleaseComObject(comObject);
            }
        }
    }
}
