using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace ExcelMacroAdd.Forms.CustomUI
{
    /// <summary>
    /// Селектор характеристики: все значения видны в виде ячеек,
    /// выбранная ячейка подсвечивается, недоступные отображаются "серыми".
    /// </summary>
    [DefaultEvent(nameof(SelectedItemChanged))]
    internal class CharacteristicSelector : Control
    {
        private const int CellGap = 2;
        private const int MinCellWidth = 22;
        private const int TextPadding = 10;

        private static readonly Color CellBackColor = Color.FromArgb(225, 225, 225);
        private static readonly Color CellBorderColor = Color.FromArgb(173, 173, 173);
        private static readonly Color HoverBackColor = Color.FromArgb(229, 241, 251);
        private static readonly Color HoverBorderColor = Color.FromArgb(0, 120, 215);
        private static readonly Color DisabledBorderColor = Color.FromArgb(210, 210, 210);

        private string[] items = new string[0];
        private bool[] available = new bool[0];
        private Rectangle[] cells = new Rectangle[0];
        private int selectedIndex = -1;
        private int hoverIndex = -1;
        private bool stretchCells;

        public CharacteristicSelector()
        {
            SetStyle(
                ControlStyles.UserPaint
                | ControlStyles.AllPaintingInWmPaint
                | ControlStyles.OptimizedDoubleBuffer
                | ControlStyles.ResizeRedraw
                | ControlStyles.Selectable,
                true);
            SetStyle(ControlStyles.StandardDoubleClick, false);
        }

        /// <summary>
        /// Срабатывает при любом изменении выбранной ячейки (мышью, клавиатурой или из кода).
        /// </summary>
        public event EventHandler SelectedItemChanged;

        protected override Size DefaultSize => new Size(150, 22);

        /// <summary>
        /// Фиксированный набор ячеек. Задается в дизайнере, поэтому ячейки видны
        /// и в дизайнере, и в работающей форме. При задании все ячейки доступны, выбор сброшен.
        /// </summary>
        [Category("Data")]
        [Description("Значения ячеек селектора")]
        public string[] Items
        {
            get => (string[])items.Clone();
            set => SetItems(value);
        }

        /// <summary>
        /// Растягивать ячейки на всю ширину элемента, чтобы последняя ячейка
        /// заканчивалась точно по правому краю.
        /// </summary>
        [Category("Layout")]
        [DefaultValue(false)]
        [Description("Растягивать ячейки на всю ширину элемента")]
        public bool StretchCells
        {
            get => stretchCells;
            set
            {
                if (stretchCells == value)
                {
                    return;
                }

                stretchCells = value;
                RecalculateLayout();
                Invalidate();
            }
        }

        [Browsable(false)]
        public int ItemCount => items.Length;

        [Browsable(false)]
        [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
        public int SelectedIndex
        {
            get => selectedIndex;
            set
            {
                if (value < -1 || value >= items.Length)
                {
                    return;
                }

                // Недоступную ячейку выбрать нельзя
                if (value >= 0 && !available[value])
                {
                    return;
                }

                SetSelectedIndexCore(value);
            }
        }

        [Browsable(false)]
        [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
        public string SelectedItem
        {
            get => selectedIndex >= 0 ? items[selectedIndex] : null;
            set => SelectedIndex = value == null ? -1 : Array.IndexOf(items, value);
        }

        /// <summary>
        /// Задает набор ячеек. Все ячейки становятся доступными, выбор сбрасывается.
        /// </summary>
        public void SetItems(IEnumerable<string> values)
        {
            items = (values ?? Enumerable.Empty<string>())
                .Where(value => value != null)
                .Distinct()
                .ToArray();
            available = items.Select(value => true).ToArray();
            hoverIndex = -1;
            RecalculateLayout();
            SetSelectedIndexCore(-1);
            Invalidate();
        }

        /// <summary>
        /// Задает доступные ячейки, остальные становятся "серыми".
        /// Если выбранная ячейка стала недоступной, выбирается первая доступная
        /// (если доступных нет, выбор сбрасывается).
        /// </summary>
        public void SetAvailableItems(IEnumerable<string> availableValues)
        {
            var set = new HashSet<string>(availableValues ?? Enumerable.Empty<string>());

            for (int i = 0; i < items.Length; i++)
            {
                available[i] = set.Contains(items[i]);
            }

            if (selectedIndex < 0 || !available[selectedIndex])
            {
                SetSelectedIndexCore(Array.IndexOf(available, true));
            }

            Invalidate();
        }

        public bool IsItemAvailable(string value)
        {
            int index = Array.IndexOf(items, value);
            return index >= 0 && available[index];
        }

        private void SetSelectedIndexCore(int index)
        {
            if (selectedIndex == index)
            {
                return;
            }

            selectedIndex = index;
            Invalidate();
            SelectedItemChanged?.Invoke(this, EventArgs.Empty);
        }

        private void RecalculateLayout()
        {
            string[] source = items;
            cells = new Rectangle[source.Length];

            if (source.Length == 0 || Width <= 0 || Height <= 0)
            {
                return;
            }

            if (stretchCells)
            {
                // Ячейки делят всю ширину элемента; остаток пикселей раздается первым ячейкам по одному
                int totalWidth = Math.Max(source.Length, Width - CellGap * (source.Length - 1));
                int baseWidth = totalWidth / source.Length;
                int remainder = totalWidth % source.Length;
                int left = 0;

                for (int i = 0; i < source.Length; i++)
                {
                    int width = baseWidth + (i < remainder ? 1 : 0);
                    cells[i] = new Rectangle(left, 0, width, Height);
                    left += width + CellGap;
                }

                return;
            }

            // Все ячейки одной ширины: по самому длинному значению, но не шире доступного места
            int naturalWidth = MinCellWidth;
            foreach (string text in source)
            {
                int textWidth = TextRenderer.MeasureText(text, Font, Size.Empty, TextFormatFlags.NoPadding).Width;
                naturalWidth = Math.Max(naturalWidth, textWidth + TextPadding);
            }

            int fitWidth = (Width - CellGap * (source.Length - 1)) / source.Length;
            int cellWidth = Math.Max(1, Math.Min(naturalWidth, fitWidth));

            for (int i = 0; i < source.Length; i++)
            {
                cells[i] = new Rectangle(i * (cellWidth + CellGap), 0, cellWidth, Height);
            }
        }

        private int HitTest(Point location)
        {
            for (int i = 0; i < cells.Length && i < items.Length; i++)
            {
                if (cells[i].Contains(location))
                {
                    return i;
                }
            }

            return -1;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);

            string[] source = items;
            if (cells.Length != source.Length)
            {
                RecalculateLayout();
            }

            const TextFormatFlags textFlags = TextFormatFlags.HorizontalCenter
                                              | TextFormatFlags.VerticalCenter
                                              | TextFormatFlags.SingleLine
                                              | TextFormatFlags.NoPadding;

            for (int i = 0; i < source.Length; i++)
            {
                Rectangle rect = cells[i];
                bool isAvailable = Enabled && available[i];
                bool isSelected = i == selectedIndex;

                Color back;
                Color border;
                Color fore;

                if (isSelected && isAvailable)
                {
                    back = SystemColors.Highlight;
                    border = SystemColors.Highlight;
                    fore = SystemColors.HighlightText;
                }
                else if (isSelected)
                {
                    back = SystemColors.ControlDark;
                    border = SystemColors.ControlDark;
                    fore = SystemColors.Control;
                }
                else if (!isAvailable)
                {
                    back = SystemColors.Control;
                    border = DisabledBorderColor;
                    fore = SystemColors.GrayText;
                }
                else if (i == hoverIndex)
                {
                    back = HoverBackColor;
                    border = HoverBorderColor;
                    fore = SystemColors.ControlText;
                }
                else
                {
                    back = CellBackColor;
                    border = CellBorderColor;
                    fore = SystemColors.ControlText;
                }

                using (var brush = new SolidBrush(back))
                {
                    e.Graphics.FillRectangle(brush, rect);
                }

                using (var pen = new Pen(border))
                {
                    e.Graphics.DrawRectangle(pen, rect.X, rect.Y, rect.Width - 1, rect.Height - 1);
                }

                TextRenderer.DrawText(e.Graphics, source[i], Font, rect, fore, textFlags);

                if (isSelected && Focused && ShowFocusCues)
                {
                    ControlPaint.DrawFocusRectangle(e.Graphics, Rectangle.Inflate(rect, -2, -2));
                }
            }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);

            if (e.Button != MouseButtons.Left)
            {
                return;
            }

            Focus();

            int index = HitTest(e.Location);
            if (index >= 0)
            {
                SelectedIndex = index;
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);

            int index = HitTest(e.Location);
            if (index != hoverIndex)
            {
                hoverIndex = index;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);

            if (hoverIndex != -1)
            {
                hoverIndex = -1;
                Invalidate();
            }
        }

        protected override bool IsInputKey(Keys keyData)
        {
            switch (keyData & Keys.KeyCode)
            {
                case Keys.Left:
                case Keys.Right:
                    return true;
                default:
                    return base.IsInputKey(keyData);
            }
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);

            if (e.KeyCode != Keys.Left && e.KeyCode != Keys.Right)
            {
                return;
            }

            // Переход к ближайшей доступной ячейке в направлении стрелки
            int step = e.KeyCode == Keys.Left ? -1 : 1;
            for (int i = selectedIndex + step; i >= 0 && i < items.Length; i += step)
            {
                if (available[i])
                {
                    SelectedIndex = i;
                    break;
                }
            }

            e.Handled = true;
        }

        protected override void OnGotFocus(EventArgs e)
        {
            base.OnGotFocus(e);
            Invalidate();
        }

        protected override void OnLostFocus(EventArgs e)
        {
            base.OnLostFocus(e);
            Invalidate();
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            base.OnEnabledChanged(e);
            Invalidate();
        }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            RecalculateLayout();
            Invalidate();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            RecalculateLayout();
        }
    }
}
