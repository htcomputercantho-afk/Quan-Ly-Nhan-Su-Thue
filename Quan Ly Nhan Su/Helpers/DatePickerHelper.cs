using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using TaxPersonnelManagement.Views;

namespace TaxPersonnelManagement.Helpers
{
    public static class DatePickerHelper
    {
        // Attached Property to enable the fix in XAML easily
        public static readonly DependencyProperty FixCalendarLocaleProperty =
            DependencyProperty.RegisterAttached(
                "FixCalendarLocale",
                typeof(bool),
                typeof(DatePickerHelper),
                new PropertyMetadata(false, OnFixCalendarLocaleChanged));

        public static bool GetFixCalendarLocale(DependencyObject obj) => (bool)obj.GetValue(FixCalendarLocaleProperty);
        public static void SetFixCalendarLocale(DependencyObject obj, bool value) => obj.SetValue(FixCalendarLocaleProperty, value);

        // Attached Property for Smart Date Entry (typing 10102026 -> 10/10/2026)
        public static readonly DependencyProperty EnableSmartDateEntryProperty =
            DependencyProperty.RegisterAttached(
                "EnableSmartDateEntry",
                typeof(bool),
                typeof(DatePickerHelper),
                new PropertyMetadata(false, OnEnableSmartDateEntryChanged));

        public static bool GetEnableSmartDateEntry(DependencyObject obj) => (bool)obj.GetValue(EnableSmartDateEntryProperty);
        public static void SetEnableSmartDateEntry(DependencyObject obj, bool value) => obj.SetValue(EnableSmartDateEntryProperty, value);

        private static void OnFixCalendarLocaleChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is DatePicker dp)
            {
                if ((bool)e.NewValue)
                {
                    dp.CalendarOpened += DatePicker_CalendarOpened;
                }
                else
                {
                    dp.CalendarOpened -= DatePicker_CalendarOpened;
                }
            }
        }

        private static void OnEnableSmartDateEntryChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is DatePicker dp)
            {
                if ((bool)e.NewValue)
                {
                    dp.DateValidationError += DatePicker_DateValidationError;
                    dp.PreviewTextInput += DatePicker_PreviewTextInput;
                    dp.PreviewKeyDown += DatePicker_PreviewKeyDown;
                    dp.PreviewKeyUp += DatePicker_PreviewKeyUp;
                    dp.SelectedDateChanged += DatePicker_SelectedDateChanged;
                    dp.Loaded += DatePicker_Loaded;
                    dp.LostFocus += DatePicker_LostFocus;
                    DataObject.AddPastingHandler(dp, DatePicker_Pasting);
                    if (dp.IsLoaded)
                    {
                        FormatDatePickerText(dp);
                    }
                }
                else
                {
                    dp.DateValidationError -= DatePicker_DateValidationError;
                    dp.PreviewTextInput -= DatePicker_PreviewTextInput;
                    dp.PreviewKeyDown -= DatePicker_PreviewKeyDown;
                    dp.PreviewKeyUp -= DatePicker_PreviewKeyUp;
                    dp.SelectedDateChanged -= DatePicker_SelectedDateChanged;
                    dp.Loaded -= DatePicker_Loaded;
                    dp.LostFocus -= DatePicker_LostFocus;
                    DataObject.RemovePastingHandler(dp, DatePicker_Pasting);
                }
            }
        }

        private static void DatePicker_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            // Block any non-digit character (allow only 0-9 and / or -)
            foreach (char c in e.Text)
            {
                if (!char.IsDigit(c) && c != '/' && c != '-')
                {
                    e.Handled = true;
                    return;
                }
            }
        }

        private static void DatePicker_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            // Disallow space bar
            if (e.Key == Key.Space)
            {
                e.Handled = true;
            }
        }

        private static void DatePicker_Pasting(object sender, DataObjectPastingEventArgs e)
        {
            if (e.DataObject.GetDataPresent(DataFormats.UnicodeText))
            {
                string text = (string)e.DataObject.GetData(DataFormats.UnicodeText);
                if (!string.IsNullOrEmpty(text) && text.Any(c => !char.IsDigit(c) && c != '/' && c != '-'))
                {
                    e.CancelCommand();
                }
            }
            else if (e.DataObject.GetDataPresent(DataFormats.Text))
            {
                string text = (string)e.DataObject.GetData(DataFormats.Text);
                if (!string.IsNullOrEmpty(text) && text.Any(c => !char.IsDigit(c) && c != '/' && c != '-'))
                {
                    e.CancelCommand();
                }
            }
        }

        public static string FormatDateForDisplay(DateTime dt)
        {
            string dayPart = dt.Day.ToString("00");
            string yearPart = dt.Year.ToString("0000");
            if (dt.Month <= 2)
            {
                return $"{dayPart}/{dt.Month:00}/{yearPart}";
            }
            else
            {
                return $"{dayPart}/{dt.Month}/{yearPart}";
            }
        }

        private static void FormatDatePickerText(DatePicker dp)
        {
            if (dp.SelectedDate.HasValue)
            {
                DateTime dt = dp.SelectedDate.Value;
                string formattedText = FormatDateForDisplay(dt);
                
                dp.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
                {
                    var textBox = FindVisualChildren<DatePickerTextBox>(dp).FirstOrDefault();
                    if (textBox != null)
                    {
                        textBox.Text = formattedText;
                    }
                }));
            }
        }

        private static readonly DependencyProperty LastValidDateProperty =
            DependencyProperty.RegisterAttached(
                "LastValidDate",
                typeof(DateTime?),
                typeof(DatePickerHelper),
                new PropertyMetadata(null));

        private static DateTime? GetLastValidDate(DependencyObject obj) => (DateTime?)obj.GetValue(LastValidDateProperty);
        private static void SetLastValidDate(DependencyObject obj, DateTime? value) => obj.SetValue(LastValidDateProperty, value);

        private static bool _isRestoringDate = false;
        private static WarningWindow? _activeYearWarningWindow = null;

        public static bool IsReasonableYear(DateTime dt) => dt.Year >= 1900 && dt.Year <= 2100;

        private static void WarnInvalidYearAndReset(DatePicker dp, int invalidYear)
        {
            if (_isRestoringDate) return;
            _isRestoringDate = true;
            try
            {
                DateTime? fallbackDate = GetLastValidDate(dp);
                string restoredText = fallbackDate.HasValue ? FormatDateForDisplay(fallbackDate.Value) : "";

                dp.SelectedDate = fallbackDate;
                var textBox = FindVisualChildren<DatePickerTextBox>(dp).FirstOrDefault();
                if (textBox != null)
                {
                    textBox.Text = restoredText;
                }

                // Re-apply after WPF's internal DatePicker text sync completes
                dp.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
                {
                    _isRestoringDate = true;
                    try
                    {
                        if (dp.SelectedDate != fallbackDate)
                        {
                            dp.SelectedDate = fallbackDate;
                        }
                        var tb = FindVisualChildren<DatePickerTextBox>(dp).FirstOrDefault();
                        if (tb != null)
                        {
                            tb.Text = restoredText;
                        }
                    }
                    finally
                    {
                        _isRestoringDate = false;
                    }
                }));

                if (_activeYearWarningWindow != null)
                {
                    try { _activeYearWarningWindow.Close(); } catch { }
                    _activeYearWarningWindow = null;
                }

                var warning = new WarningWindow(
                    $"Năm \"{invalidYear:0000}\" có vẻ bị nhập nhầm (hợp lệ từ 1900 đến 2100).\nĐã khôi phục lại ngày trước đó. Vui lòng kiểm tra nếu cần nhập lại (ví dụ: {DateTime.Now.Year})!",
                    "Cảnh báo nhập nhầm năm");

                var owner = Window.GetWindow(dp);
                if (owner != null)
                {
                    warning.Owner = owner;
                }

                warning.Deactivated += (s, _) =>
                {
                    if (s is Window w)
                    {
                        w.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>
                        {
                            try
                            {
                                if (w.IsLoaded) w.Close();
                            }
                            catch { }
                        }));
                    }
                };
                warning.Closed += (s, _) =>
                {
                    if (ReferenceEquals(_activeYearWarningWindow, s))
                    {
                        _activeYearWarningWindow = null;
                    }
                };

                _activeYearWarningWindow = warning;
                warning.Show();
            }
            finally
            {
                _isRestoringDate = false;
            }
        }

        private static void DatePicker_SelectedDateChanged(object? sender, SelectionChangedEventArgs e)
        {
            if (sender is DatePicker dp)
            {
                if (_isRestoringDate)
                {
                    FormatDatePickerText(dp);
                    return;
                }

                if (dp.SelectedDate.HasValue)
                {
                    if (IsReasonableYear(dp.SelectedDate.Value))
                    {
                        SetLastValidDate(dp, dp.SelectedDate.Value);
                    }
                    else if (dp.IsKeyboardFocusWithin)
                    {
                        int invalidYear = dp.SelectedDate.Value.Year;
                        WarnInvalidYearAndReset(dp, invalidYear);
                        return;
                    }
                }
                else if (!dp.IsKeyboardFocusWithin)
                {
                    SetLastValidDate(dp, null);
                }

                FormatDatePickerText(dp);
            }
        }

        private static void DatePicker_Loaded(object sender, RoutedEventArgs e)
        {
            if (sender is DatePicker dp)
            {
                if (dp.SelectedDate.HasValue && IsReasonableYear(dp.SelectedDate.Value))
                {
                    SetLastValidDate(dp, dp.SelectedDate.Value);
                }
                FormatDatePickerText(dp);
            }
        }

        public static bool TryParseSmartDate(string input, out DateTime dt)
        {
            dt = default;
            if (string.IsNullOrWhiteSpace(input)) return false;

            // Remove common separators to extract digits
            string digits = new string(input.Where(char.IsDigit).ToArray());
            bool success = false;

            // Try common numeric-only formats
            if (digits.Length == 8)
            {
                success = DateTime.TryParseExact(digits, "ddMMyyyy", null, System.Globalization.DateTimeStyles.None, out dt);
            }
            else if (digits.Length == 7)
            {
                success = DateTime.TryParseExact(digits, "ddMyyyy", null, System.Globalization.DateTimeStyles.None, out dt);
                if (!success)
                {
                    success = DateTime.TryParseExact(digits, "dMMyyyy", null, System.Globalization.DateTimeStyles.None, out dt);
                }
            }
            else if (digits.Length == 6)
            {
                success = DateTime.TryParseExact(digits, "ddMMyy", null, System.Globalization.DateTimeStyles.None, out dt);
                if (!success)
                {
                    success = DateTime.TryParseExact(digits, "dMyyyy", null, System.Globalization.DateTimeStyles.None, out dt);
                }
            }
            else if (digits.Length == 5)
            {
                success = DateTime.TryParseExact(digits, "dMMyy", null, System.Globalization.DateTimeStyles.None, out dt);
                if (!success)
                {
                    success = DateTime.TryParseExact(digits, "ddMyy", null, System.Globalization.DateTimeStyles.None, out dt);
                }
            }
            else if (digits.Length == 4)
            {
                // Assume ddMM of current year
                success = DateTime.TryParseExact(digits + DateTime.Now.Year.ToString(), "ddMMyyyy", null, System.Globalization.DateTimeStyles.None, out dt);
                if (!success)
                {
                    success = DateTime.TryParseExact(digits, "dMyy", null, System.Globalization.DateTimeStyles.None, out dt);
                }
            }
            else
            {
                // Try standard parsing as fallback
                success = DateTime.TryParse(input, out dt);
            }

            return success;
        }

        private static void DatePicker_DateValidationError(object? sender, DatePickerDateValidationErrorEventArgs e)
        {
            if (sender is DatePicker dp)
            {
                string input = e.Text;
                if (string.IsNullOrEmpty(input)) return;

                if (TryParseSmartDate(input, out DateTime dt))
                {
                    e.ThrowException = false;
                    if (!IsReasonableYear(dt))
                    {
                        WarnInvalidYearAndReset(dp, dt.Year);
                        return;
                    }

                    dp.SelectedDate = dt;

                    // Force update the text box to the formatted date
                    dp.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Input, new Action(() =>
                    {
                        var textBox = FindVisualChildren<DatePickerTextBox>(dp).FirstOrDefault();
                        if (textBox != null)
                        {
                            textBox.Text = FormatDateForDisplay(dt);
                        }
                    }));
                }
                else
                {
                    e.ThrowException = false;
                    dp.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>
                    {
                        var textBox = FindVisualChildren<DatePickerTextBox>(dp).FirstOrDefault();
                        if (textBox != null)
                        {
                            textBox.Text = dp.SelectedDate.HasValue ? FormatDateForDisplay(dp.SelectedDate.Value) : "";
                        }
                    }));
                }
            }
        }

        private static void DatePicker_LostFocus(object sender, RoutedEventArgs e)
        {
            if (sender is DatePicker dp)
            {
                if (dp.IsKeyboardFocusWithin) return;

                var textBox = FindVisualChildren<DatePickerTextBox>(dp).FirstOrDefault();
                if (textBox != null && !string.IsNullOrWhiteSpace(textBox.Text))
                {
                    string text = textBox.Text.Trim();
                    if (TryParseSmartDate(text, out DateTime dt))
                    {
                        if (!IsReasonableYear(dt))
                        {
                            WarnInvalidYearAndReset(dp, dt.Year);
                            return;
                        }

                        if (dp.SelectedDate != dt)
                        {
                            dp.SelectedDate = dt;
                        }
                        textBox.Text = FormatDateForDisplay(dt);
                    }
                    else
                    {
                        // Incomplete or non-date text -> revert to current valid SelectedDate or empty
                        textBox.Text = dp.SelectedDate.HasValue ? FormatDateForDisplay(dp.SelectedDate.Value) : "";
                    }
                }
            }
        }

        private static void DatePicker_PreviewKeyUp(object? sender, System.Windows.Input.KeyEventArgs e)
        {
            if (e.OriginalSource is TextBox textBox)
            {
                // Only process numeric keys
                bool isNumeric = (e.Key >= System.Windows.Input.Key.D0 && e.Key <= System.Windows.Input.Key.D9) ||
                                 (e.Key >= System.Windows.Input.Key.NumPad0 && e.Key <= System.Windows.Input.Key.NumPad9);

                if (isNumeric)
                {
                    string text = textBox.Text;
                    
                    // Split the text by '/' to find day, month, year segments
                    string[] parts = text.Split('/');
                    
                    if (parts.Length == 1)
                    {
                        // We are typing the day segment
                        string dayStr = parts[0];
                        if (dayStr.Length == 1)
                        {
                            if (int.TryParse(dayStr, out int day) && day >= 4)
                            {
                                // Single digit day >= 4 is complete (cannot be 40, 50, etc.)
                                textBox.Text = "0" + dayStr + "/";
                                textBox.CaretIndex = textBox.Text.Length;
                                return;
                            }
                        }
                        else if (dayStr.Length == 2)
                        {
                            // 2-digit day is complete, append '/' if not present
                            textBox.Text = dayStr + "/";
                            textBox.CaretIndex = textBox.Text.Length;
                            return;
                        }
                    }
                    else if (parts.Length == 2)
                    {
                        // We are typing the month segment
                        string dayStr = parts[0];
                        string monthStr = parts[1];
                        
                        if (monthStr.Length == 1)
                        {
                            if (int.TryParse(monthStr, out int month))
                            {
                                if (month == 2)
                                {
                                    // Month 2 (February) -> format as 02/
                                    textBox.Text = dayStr + "/02/";
                                    textBox.CaretIndex = textBox.Text.Length;
                                    return;
                                }
                                else if (month >= 3)
                                {
                                    // Month 3 onwards -> format as 3/, 4/, etc. (no leading zero)
                                    textBox.Text = dayStr + "/" + monthStr + "/";
                                    textBox.CaretIndex = textBox.Text.Length;
                                    return;
                                }
                            }
                        }
                        else if (monthStr.Length == 2)
                        {
                            // 2-digit month is complete, append '/'
                            textBox.Text = dayStr + "/" + monthStr + "/";
                            textBox.CaretIndex = textBox.Text.Length;
                            return;
                        }
                    }
                    
                    // Fallback to original logic if needed
                    if ((text.Length == 2 || text.Length == 5) && !text.EndsWith("/"))
                    {
                        textBox.Text = text + "/";
                        textBox.CaretIndex = textBox.Text.Length; // Move caret to end
                    }
                }
            }
        }

        private static void DatePicker_CalendarOpened(object? sender, RoutedEventArgs e)
        {
            if (sender is DatePicker dp)
            {
                // Wait for the popup to be fully rendered
                dp.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
                {
                    FixCalendarDayHeaders(dp);
                }));
            }
        }

        private static void FixCalendarDayHeaders(DatePicker dp)
        {
            // Find the popup through the template
            var popup = dp.Template?.FindName("PART_Popup", dp) as Popup;
            if (popup == null || !popup.IsOpen || popup.Child == null) return;

            // Vietnamese day names starting from Sunday
            string[] baseDayNames = { "CN", "T2", "T3", "T4", "T5", "T6", "T7" };

            // Rotate the array based on FirstDayOfWeek (Sunday=0, Monday=1, ...)
            int firstDayIndex = (int)dp.FirstDayOfWeek;
            string[] rotatedDayNames = new string[7];
            for (int i = 0; i < 7; i++)
            {
                rotatedDayNames[i] = baseDayNames[(i + firstDayIndex) % 7];
            }

            // Walk the visual tree inside the popup to find headers
            var allTextBlocks = FindVisualChildren<TextBlock>(popup.Child);

            // Filters only for single-character headers "T" (Mon-Sat) or "C" (Sun)
            var dayHeaders = allTextBlocks
                .Where(tb => tb.Text != null && tb.Text.Length == 1
                             && (tb.Text == "T" || tb.Text == "C"))
                .ToList();

            // Replace them with properly rotated names
            if (dayHeaders.Count >= 7)
            {
                for (int i = 0; i < 7; i++)
                    dayHeaders[i].Text = rotatedDayNames[i];
            }
        }

        private static IEnumerable<T> FindVisualChildren<T>(DependencyObject parent) where T : DependencyObject
        {
            if (parent == null) yield break;
            int count = VisualTreeHelper.GetChildrenCount(parent);
            for (int i = 0; i < count; i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is T t) yield return t;
                foreach (var grandChild in FindVisualChildren<T>(child))
                    yield return grandChild;
            }
        }
    }
}
