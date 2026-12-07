using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using TaxPersonnelManagement.Data;
using TaxPersonnelManagement.Services;

namespace TaxPersonnelManagement.Views
{
    /// <summary>
    /// Hộp thoại thêm hoặc chỉnh sửa một dòng phân công cán bộ &amp; các ngày trực trong đợt lịch.
    /// Hỗ trợ chọn cán bộ từ bảng Personnel hoặc nhập tay (khi chưa khớp hồ sơ).
    /// </summary>
    public partial class DutyScheduleItemDialog : Window
    {
        public class DateCheckOption
        {
            public int DutyDateId { get; set; }
            public DateTime Date { get; set; }
            public string DayType { get; set; } = string.Empty;
            public string? TimeRange { get; set; }
            public bool IsChecked { get; set; }

            public string DateDisplay => $"{Date:dd/MM/yyyy} ({DayType})";
            public string SubDisplay => string.IsNullOrWhiteSpace(TimeRange) ? "Cả ngày" : TimeRange!;
        }

        private int? _personnelId;
        private string _matchStatus = "Manual";
        private readonly List<DateCheckOption> _dateOptions = new();

        public DutyScheduleItemDto? ResultItem { get; private set; }

        public DutyScheduleItemDialog(List<DutyDateDto> availableDates, DutyScheduleItemDto? existing = null)
        {
            InitializeComponent();

            var selectedDateIds = existing?.Entries
                .Where(e => e.IsAssigned)
                .Select(e => e.DutyDateId)
                .ToHashSet() ?? new HashSet<int>();

            foreach (var d in availableDates.OrderBy(x => x.SortOrder).ThenBy(x => x.Date))
            {
                string? time = (!string.IsNullOrWhiteSpace(d.StartTime) || !string.IsNullOrWhiteSpace(d.EndTime))
                    ? $"{d.StartTime ?? "--"} - {d.EndTime ?? "--"}"
                    : null;

                _dateOptions.Add(new DateCheckOption
                {
                    DutyDateId = d.Id,
                    Date = d.Date,
                    DayType = d.DayType,
                    TimeRange = time,
                    IsChecked = selectedDateIds.Contains(d.Id)
                });
            }

            icDatesChecklist.ItemsSource = _dateOptions;
            txtNoDatesHint.Visibility = _dateOptions.Count == 0 ? Visibility.Visible : Visibility.Collapsed;

            if (existing != null)
            {
                txtHeaderTitle.Text = "CẬP NHẬT DÒNG PHÂN CÔNG TRỰC";
                _personnelId = existing.PersonnelId;
                _matchStatus = existing.MatchStatus;
                txtFullName.Text = existing.FullName;
                txtPosition.Text = existing.Position ?? "";
                txtDepartment.Text = existing.Department ?? "";
                txtDutyContent.Text = existing.DutyContent ?? "";
            }
            else
            {
                txtHeaderTitle.Text = "THÊM DÒNG PHÂN CÔNG TRỰC";
            }

            UpdateMatchBadge();
        }

        private void UpdateMatchBadge()
        {
            if (_personnelId.HasValue)
            {
                txtMatchInfo.Text = $"Đã liên kết hồ sơ nhân sự (ID: #{_personnelId.Value})";
                txtMatchInfo.Foreground = new SolidColorBrush(Color.FromRgb(21, 128, 61));
                btnUnlinkPersonnel.Visibility = Visibility.Visible;
            }
            else
            {
                txtMatchInfo.Text = "Nhập tay / Chưa liên kết hồ sơ nhân sự";
                txtMatchInfo.Foreground = new SolidColorBrush(Color.FromRgb(180, 83, 9));
                btnUnlinkPersonnel.Visibility = Visibility.Collapsed;
            }
        }

        private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (e.LeftButton == MouseButtonState.Pressed) DragMove();
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }

        private void BtnPickPersonnel_Click(object sender, RoutedEventArgs e)
        {
            // Truyền danh sách loại trừ rỗng để 1 cán bộ có thể được phân công thêm dòng nhiệm vụ mới
            var selector = new PersonnelSelectorDialog(new List<int>(), isSingleSelect: true) { Owner = this };
            if (selector.ShowDialog() == true && selector.SelectedPersonnelIds.Count > 0)
            {
                int selectedId = selector.SelectedPersonnelIds[0];
                using var db = new AppDbContext();
                var p = db.Personnel.Find(selectedId);
                if (p != null)
                {
                    _personnelId = p.Id;
                    _matchStatus = "Matched";
                    txtFullName.Text = p.FullName;
                    txtPosition.Text = p.Position ?? "";
                    txtDepartment.Text = p.Department ?? "";
                    UpdateMatchBadge();
                }
            }
        }

        private void BtnUnlinkPersonnel_Click(object sender, RoutedEventArgs e)
        {
            _personnelId = null;
            _matchStatus = "Manual";
            UpdateMatchBadge();
        }

        private void BtnSelectAllDates_Click(object sender, RoutedEventArgs e)
        {
            foreach (var opt in _dateOptions) opt.IsChecked = true;
            icDatesChecklist.Items.Refresh();
        }

        private void BtnClearDates_Click(object sender, RoutedEventArgs e)
        {
            foreach (var opt in _dateOptions) opt.IsChecked = false;
            icDatesChecklist.Items.Refresh();
        }

        private void BtnConfirm_Click(object sender, RoutedEventArgs e)
        {
            string fullName = txtFullName.Text.Trim();
            if (string.IsNullOrWhiteSpace(fullName))
            {
                new WarningWindow("Vui lòng nhập Họ và tên cán bộ hoặc chọn từ hồ sơ nhân sự.", "Thiếu thông tin") { Owner = this }.ShowDialog();
                txtFullName.Focus();
                return;
            }

            var entries = _dateOptions
                .Where(o => o.IsChecked)
                .Select(o => new DutyScheduleEntryDto
                {
                    DutyDateId = o.DutyDateId,
                    IsAssigned = true
                })
                .ToList();

            ResultItem = new DutyScheduleItemDto
            {
                PersonnelId = _personnelId,
                FullName = fullName,
                Position = txtPosition.Text.Trim(),
                Department = txtDepartment.Text.Trim(),
                DutyContent = txtDutyContent.Text.Trim(),
                MatchStatus = _personnelId.HasValue ? _matchStatus : "Unmatched",
                Entries = entries
            };

            DialogResult = true;
            Close();
        }
    }
}
