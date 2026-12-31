using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.Win32;
using TaxPersonnelManagement.Data;
using TaxPersonnelManagement.Models;
using TaxPersonnelManagement.Services;

namespace TaxPersonnelManagement.Views
{
    /// <summary>
    /// Màn hình chính quản lý Lịch trực cơ quan (Danh sách đợt lịch trực &amp; Tra cứu lịch trực cán bộ).
    /// </summary>
    public partial class DutyScheduleView : Page
    {
        public class ScheduleRowViewModel
        {
            public int STT { get; set; }
            public int Id { get; set; }
            public string Title { get; set; } = string.Empty;
            public string ScheduleType { get; set; } = string.Empty;
            public string TimeRangeText { get; set; } = string.Empty;
            public string TimeRangeSubText { get; set; } = string.Empty;
            public Visibility TimeRangeSubVisibility { get; set; } = Visibility.Collapsed;
            public int DateCount { get; set; }
            public int AssignedEntryCount { get; set; }
            public string Status { get; set; } = "Draft";
            public string StatusText { get; set; } = string.Empty;
            public string CreatedByDisplay { get; set; } = "---";
            public string CreatedAtText { get; set; } = string.Empty;
            public string DocumentSubText { get; set; } = string.Empty;
            public Visibility DocumentSubVisibility { get; set; } = Visibility.Collapsed;

            public Brush TypeBg { get; set; } = Brushes.LightGray;
            public Brush TypeFg { get; set; } = Brushes.Black;
            public Brush TypeBorder { get; set; } = Brushes.LightGray;
            public Brush StatusBg { get; set; } = Brushes.LightGray;
            public Brush StatusFg { get; set; } = Brushes.Black;
            public Brush StatusBorder { get; set; } = Brushes.LightGray;

            public Visibility EditVisibility { get; set; } = Visibility.Collapsed;
            public Visibility ConfirmVisibility { get; set; } = Visibility.Collapsed;
            public Visibility ReopenVisibility { get; set; } = Visibility.Collapsed;
            public Visibility DeleteVisibility { get; set; } = Visibility.Collapsed;

            public DutyScheduleSummaryDto SourceDto { get; set; } = new();
        }

        public class LookupRowViewModel
        {
            public DateTime Date { get; set; }
            public string DateText => Date.ToString("dd/MM/yyyy");
            public string ScheduleTitle { get; set; } = string.Empty;
            public string FullName { get; set; } = string.Empty;
            public string PositionDisplay { get; set; } = "---";
            public string DepartmentDisplay { get; set; } = "---";
            public string DutyContentDisplay { get; set; } = "---";
            public string StatusText { get; set; } = string.Empty;
            public Brush StatusBg { get; set; } = Brushes.LightGray;
            public Brush StatusFg { get; set; } = Brushes.Black;
        }

        public class LookupDateGroupViewModel
        {
            public DateTime Date { get; set; }
            public string DateText => Date.ToString("dd/MM/yyyy");
            public string DayOfWeekVi => Date.DayOfWeek switch
            {
                DayOfWeek.Monday => "Thứ Hai",
                DayOfWeek.Tuesday => "Thứ Ba",
                DayOfWeek.Wednesday => "Thứ Tư",
                DayOfWeek.Thursday => "Thứ Năm",
                DayOfWeek.Friday => "Thứ Sáu",
                DayOfWeek.Saturday => "Thứ Bảy",
                DayOfWeek.Sunday => "Chủ Nhật",
                _ => ""
            };
            public List<LookupRowViewModel> Entries { get; set; } = new();
        }

        public class LookupMonthGroupViewModel : System.ComponentModel.INotifyPropertyChanged
        {
            private bool _isExpanded;
            public int Year { get; set; }
            public int Month { get; set; }
            public string MonthTitle => $"Tháng {Month:00}/{Year}";
            public string SummaryText { get; set; } = string.Empty;
            public List<LookupRowViewModel> Entries { get; set; } = new();
            public List<LookupDateGroupViewModel> DateGroups { get; set; } = new();

            public bool IsExpanded
            {
                get => _isExpanded;
                set
                {
                    if (_isExpanded != value)
                    {
                        _isExpanded = value;
                        PropertyChanged?.Invoke(this, new System.ComponentModel.PropertyChangedEventArgs(nameof(IsExpanded)));
                        PropertyChanged?.Invoke(this, new System.ComponentModel.PropertyChangedEventArgs(nameof(ToggleActionText)));
                    }
                }
            }

            public string ToggleActionText => IsExpanded ? "Thu gọn" : "Xem chi tiết";

            public event System.ComponentModel.PropertyChangedEventHandler? PropertyChanged;
        }

        private class FilterOption
        {
            public string Value { get; set; } = string.Empty;
            public string Label { get; set; } = string.Empty;
            public override string ToString() => Label;
        }

        private bool _isInitialized = false;
        private List<DutyScheduleSummaryDto> _currentScheduleDtos = new();
        private CancellationTokenSource? _importCts;

        public DutyScheduleView()
        {
            InitializeComponent();
            ApplyPermissions();
            InitializeFilters();
            _isInitialized = true;
            LoadSchedules();
        }

        private void ApplyPermissions()
        {
            bool canManage = PermissionService.HasPermission(PermissionRegistry.DutySchedule_Manage);
            bool canImportPdf = PermissionService.HasPermission(PermissionRegistry.DutySchedule_ImportPdf);
            btnCreateSchedule.Visibility = canManage ? Visibility.Visible : Visibility.Collapsed;
            btnImportPdf.Visibility = canImportPdf ? Visibility.Visible : Visibility.Collapsed;
        }

        private void InitializeFilters()
        {
            // Năm
            int currentYear = DateTime.Now.Year;
            var yearItems = new List<FilterOption> { new FilterOption { Value = "0", Label = "Tất cả năm" } };
            for (int y = currentYear + 2; y >= 2020; y--)
                yearItems.Add(new FilterOption { Value = y.ToString(), Label = $"Năm {y}" });
            cbFilterYear.ItemsSource = yearItems;
            cbFilterYear.SelectedItem = yearItems.FirstOrDefault(x => x.Value == currentYear.ToString()) ?? yearItems[0];

            // Tháng
            var monthItems = new List<FilterOption> { new FilterOption { Value = "0", Label = "Tất cả tháng" } };
            for (int m = 1; m <= 12; m++)
                monthItems.Add(new FilterOption { Value = m.ToString(), Label = $"Tháng {m}" });
            cbFilterMonth.ItemsSource = monthItems;
            cbFilterMonth.SelectedIndex = 0;

            // Loại lịch
            var typeItems = new List<FilterOption>
            {
                new FilterOption { Value = "Tất cả", Label = "Tất cả loại lịch" },
                new FilterOption { Value = "Thứ 7", Label = "Thứ 7" },
                new FilterOption { Value = "Ngày lễ", Label = "Ngày lễ" },
                new FilterOption { Value = "Tết", Label = "Tết" },
                new FilterOption { Value = "Thứ 7 & Tết", Label = "Thứ 7 & Tết" },
                new FilterOption { Value = "Thứ 7 & Ngày lễ", Label = "Thứ 7 & Ngày lễ" },
                new FilterOption { Value = "Khác", Label = "Khác" }
            };
            cbFilterType.ItemsSource = typeItems;
            cbFilterType.SelectedIndex = 0;

            cbLookupType.ItemsSource = typeItems;
            cbLookupType.SelectedIndex = 0;

            // Trạng thái
            cbFilterStatus.ItemsSource = new List<FilterOption>
            {
                new FilterOption { Value = "Tất cả", Label = "Tất cả trạng thái" },
                new FilterOption { Value = "Draft", Label = "Nháp (Draft)" },
                new FilterOption { Value = "Confirmed", Label = "Đã xác nhận" }
            };
            cbFilterStatus.SelectedIndex = 0;

            // Tháng cho tra cứu (mặc định: Tất cả)
            cbLookupMonth.ItemsSource = monthItems;
            cbLookupMonth.SelectedIndex = 0;
        }

        private void ViewTab_Checked(object sender, RoutedEventArgs e)
        {
            if (!_isInitialized) return;
            bool isSchedulesTab = rbTabSchedules.IsChecked == true;

            filterSchedulesPanel.Visibility = isSchedulesTab ? Visibility.Visible : Visibility.Collapsed;
            dgSchedules.Visibility = isSchedulesTab ? Visibility.Visible : Visibility.Collapsed;

            filterLookupPanel.Visibility = isSchedulesTab ? Visibility.Collapsed : Visibility.Visible;
            svLookupMonths.Visibility = isSchedulesTab ? Visibility.Collapsed : Visibility.Visible;

            if (isSchedulesTab)
            {
                panelEmptyLookup.Visibility = Visibility.Collapsed;
                LoadSchedules();
            }
            else
            {
                panelEmptySchedules.Visibility = Visibility.Collapsed;
                LoadLookup();
            }
        }

        private static string FormatScheduleDisplayTitle(string? title, string? scheduleType, int? month = null, int? year = null)
        {
            if (string.IsNullOrWhiteSpace(title))
            {
                if (month.HasValue && year.HasValue && !string.IsNullOrWhiteSpace(scheduleType))
                    return $"Lịch trực {scheduleType} tháng {month:00}/{year}";
                return string.IsNullOrWhiteSpace(scheduleType) ? string.Empty : scheduleType;
            }

            string trimmed = title.Trim();
            if (trimmed.StartsWith("Về việc", StringComparison.OrdinalIgnoreCase) &&
                trimmed.Length > 75 &&
                month.HasValue && year.HasValue &&
                !string.IsNullOrWhiteSpace(scheduleType))
            {
                if (scheduleType == "Thứ 7 & Tết")
                {
                    string lower = trimmed.ToLowerInvariant();
                    string tetKind = lower.Contains("dương lịch") ? "Tết Dương lịch"
                        : lower.Contains("nguyên đán") ? "Tết Nguyên đán" : "Tết";
                    return $"Lịch trực {tetKind} {year} và trực Thứ 7 tháng {month:00}/{year}";
                }
                if (scheduleType == "Thứ 7 & Ngày lễ")
                    return $"Lịch trực Ngày lễ và trực Thứ 7 tháng {month:00}/{year}";
                return $"Lịch trực {scheduleType} tháng {month:00}/{year}";
            }

            if (!string.IsNullOrWhiteSpace(scheduleType) &&
                string.Equals(trimmed, scheduleType.Trim(), StringComparison.OrdinalIgnoreCase) &&
                month.HasValue && year.HasValue)
            {
                return $"Lịch trực {scheduleType} tháng {month:00}/{year}";
            }

            return trimmed;
        }

        private void ScheduleFilter_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (_isInitialized) LoadSchedules();
        }

        private void TxtSearchSchedule_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (_isInitialized) LoadSchedules();
        }

        public void LoadSchedules()
        {
            if (!PermissionService.HasPermission(PermissionRegistry.Menu_DutySchedule))
                return;

            try
            {
                int? year = cbFilterYear.SelectedItem is FilterOption yOpt && int.TryParse(yOpt.Value, out int y) && y > 0 ? y : null;
                int? month = cbFilterMonth.SelectedItem is FilterOption mOpt && int.TryParse(mOpt.Value, out int m) && m > 0 ? m : null;
                string? type = cbFilterType.SelectedItem is FilterOption tOpt ? tOpt.Value : null;
                string? status = cbFilterStatus.SelectedItem is FilterOption sOpt ? sOpt.Value : null;
                string keyword = txtSearchSchedule.Text.Trim();

                var dtos = DutyScheduleService.GetSchedules(year, type, status, keyword);
                if (month.HasValue)
                {
                    dtos = dtos.Where(d =>
                    {
                        if (d.Month == month.Value) return true;
                        if (d.StartDate.HasValue && d.EndDate.HasValue)
                        {
                            // Kiểm tra khoảng thời gian có giao với tháng đang lọc (hỗ trợ lịch kéo dài qua nhiều tháng)
                            int targetYear = year ?? d.Year;
                            var monthStart = new DateTime(targetYear, month.Value, 1);
                            var monthEnd = monthStart.AddMonths(1).AddDays(-1);
                            return d.StartDate.Value.Date <= monthEnd && d.EndDate.Value.Date >= monthStart;
                        }
                        return (d.StartDate.HasValue && d.StartDate.Value.Month == month.Value) ||
                               (d.EndDate.HasValue && d.EndDate.Value.Month == month.Value);
                    }).ToList();
                }

                _currentScheduleDtos = dtos;
                bool canManage = PermissionService.HasPermission(PermissionRegistry.DutySchedule_Manage);

                var rows = new List<ScheduleRowViewModel>();
                for (int i = 0; i < dtos.Count; i++)
                {
                    var d = dtos[i];
                    bool isDraft = string.Equals(d.Status, "Draft", StringComparison.OrdinalIgnoreCase);

                    string timeRange = d.Month.HasValue
                        ? $"Tháng {d.Month:00}/{d.Year}"
                        : (d.StartDate.HasValue
                            ? $"Tháng {d.StartDate.Value.Month:00}/{d.StartDate.Value.Year}"
                            : $"Năm {d.Year}");

                    string timeRangeSub = "";

                    var (typeBg, typeFg, typeBorder) = d.ScheduleType switch
                    {
                        "Ngày lễ" => (Color.FromRgb(254, 242, 242), Color.FromRgb(185, 28, 28), Color.FromRgb(254, 202, 202)),
                        "Tết" => (Color.FromRgb(255, 247, 237), Color.FromRgb(194, 65, 12), Color.FromRgb(254, 215, 170)),
                        "Thứ 7 & Tết" => (Color.FromRgb(243, 232, 255), Color.FromRgb(126, 34, 206), Color.FromRgb(216, 180, 254)),
                        "Thứ 7 & Ngày lễ" => (Color.FromRgb(252, 231, 243), Color.FromRgb(190, 24, 93), Color.FromRgb(251, 207, 232)),
                        "Khác" => (Color.FromRgb(241, 245, 249), Color.FromRgb(71, 85, 105), Color.FromRgb(226, 232, 240)),
                        _ => (Color.FromRgb(239, 246, 255), Color.FromRgb(29, 78, 216), Color.FromRgb(191, 219, 254))
                    };

                    string docSub = string.IsNullOrWhiteSpace(d.DocumentNumber)
                        ? (string.IsNullOrWhiteSpace(d.IssuingUnit) ? "" : d.IssuingUnit!)
                        : $"Số TB: {d.DocumentNumber}" + (string.IsNullOrWhiteSpace(d.IssuingUnit) ? "" : $" • {d.IssuingUnit}");

                    rows.Add(new ScheduleRowViewModel
                    {
                        STT = i + 1,
                        Id = d.Id,
                        Title = FormatScheduleDisplayTitle(d.Title, d.ScheduleType, d.Month, d.Year),
                        ScheduleType = d.ScheduleType,
                        TimeRangeText = timeRange,
                        TimeRangeSubText = timeRangeSub,
                        TimeRangeSubVisibility = string.IsNullOrWhiteSpace(timeRangeSub) ? Visibility.Collapsed : Visibility.Visible,
                        DateCount = d.DateCount,
                        AssignedEntryCount = d.AssignedEntryCount,
                        Status = d.Status,
                        StatusText = isDraft ? "Nháp" : "Đã xác nhận",
                        CreatedByDisplay = string.IsNullOrWhiteSpace(d.CreatedBy) ? "---" : d.CreatedBy!,
                        CreatedAtText = d.CreatedAt.ToString("dd/MM/yyyy"),
                        DocumentSubText = docSub,
                        DocumentSubVisibility = string.IsNullOrWhiteSpace(docSub) ? Visibility.Collapsed : Visibility.Visible,
                        TypeBg = new SolidColorBrush(typeBg),
                        TypeFg = new SolidColorBrush(typeFg),
                        TypeBorder = new SolidColorBrush(typeBorder),
                        StatusBg = new SolidColorBrush(isDraft ? Color.FromRgb(254, 243, 199) : Color.FromRgb(220, 252, 231)),
                        StatusFg = new SolidColorBrush(isDraft ? Color.FromRgb(180, 83, 9) : Color.FromRgb(21, 128, 61)),
                        StatusBorder = new SolidColorBrush(isDraft ? Color.FromRgb(253, 230, 138) : Color.FromRgb(187, 247, 208)),
                        EditVisibility = (canManage && isDraft) ? Visibility.Visible : Visibility.Collapsed,
                        ConfirmVisibility = (canManage && isDraft) ? Visibility.Visible : Visibility.Collapsed,
                        ReopenVisibility = (canManage && !isDraft) ? Visibility.Visible : Visibility.Collapsed,
                        DeleteVisibility = (canManage && isDraft) ? Visibility.Visible : Visibility.Collapsed,
                        SourceDto = d
                    });
                }

                dgSchedules.ItemsSource = rows;
                panelEmptySchedules.Visibility = (rbTabSchedules.IsChecked == true && rows.Count == 0)
                    ? Visibility.Visible
                    : Visibility.Collapsed;
                panelEmptyLookup.Visibility = Visibility.Collapsed;
            }
            catch (Exception ex)
            {
                if (ex is SyncGateClosedException || ex.InnerException is SyncGateClosedException || DbSyncCoordinator.IsShutdownSharedSealed)
                {
                    App.DebugLog($"LoadSchedules skipped during shutdown/logout: {ex.Message}");
                    return;
                }
                new WarningWindow($"Lỗi tải danh sách lịch trực:\n{ex.Message}", "Lỗi") { Owner = Window.GetWindow(this) }.ShowDialog();
            }
        }

        private void LookupFilter_Changed(object sender, RoutedEventArgs e)
        {
            if (_isInitialized && rbTabLookup.IsChecked == true) LoadLookup();
        }

        private void LookupDate_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (_isInitialized && rbTabLookup.IsChecked == true) LoadLookup();
        }

        private void TxtSearchLookup_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (_isInitialized && rbTabLookup.IsChecked == true) LoadLookup();
        }

        private void BtnClearLookupFilter_Click(object sender, RoutedEventArgs e)
        {
            _isInitialized = false;
            txtSearchLookup.Text = "";
            cbLookupMonth.SelectedIndex = 0;
            cbLookupType.SelectedIndex = 0;
            dpLookupFrom.SelectedDate = null;
            dpLookupTo.SelectedDate = null;
            chkLookupIncludeDraft.IsChecked = false;
            _isInitialized = true;
            LoadLookup();
        }

        private static string ResolveDepartmentDisplay(string? rawDepartment, string? rawPosition)
        {
            if (!string.IsNullOrWhiteSpace(rawDepartment) && rawDepartment.Trim() != "---")
                return rawDepartment.Trim();

            string posLower = (rawPosition ?? string.Empty).ToLowerInvariant();
            if (posLower.Contains("trưởng thuế cơ sở") || posLower.Contains("ban lãnh đạo"))
                return "Ban Lãnh đạo";
            if (posLower.Contains("hành chính"))
                return "Tổ Hành chính, tổng hợp";
            if (posLower.Contains("khoản thu"))
                return "Tổ Quản lý các khoản thu khác";

            return "---";
        }

        private static string FormatShortPosition(string? rawPosition, string? department)
        {
            if (string.IsNullOrWhiteSpace(rawPosition))
                return "---";

            string s = rawPosition.Trim();
            if (!string.IsNullOrWhiteSpace(department) && department != "---")
            {
                int deptIdx = s.IndexOf(department, StringComparison.OrdinalIgnoreCase);
                if (deptIdx > 0)
                    s = s.Substring(0, deptIdx).Trim();
            }

            // Loại bỏ phần tên Tổ / Phòng / Ban đứng sau chức danh (vd: "Công chức Tổ hành chính, tổng hợp" -> "Công chức")
            var match = System.Text.RegularExpressions.Regex.Match(
                s,
                @"^(.*?)(?:\s+(?:Tổ|Phòng|Ban|Đội)\s+.+)$",
                System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (match.Success && !string.IsNullOrWhiteSpace(match.Groups[1].Value))
                s = match.Groups[1].Value.Trim();

            s = s.TrimEnd(' ', '-', ',', ';');
            return string.IsNullOrWhiteSpace(s) ? rawPosition.Trim() : s;
        }

        private static int GetDutyDepartmentSortOrder(string? department, string? position)
        {
            string d = (department ?? string.Empty).ToLowerInvariant();
            string p = (position ?? string.Empty).ToLowerInvariant();

            if (d.Contains("ban lãnh đạo") || d.Contains("lãnh đạo") ||
                p.Contains("quyền trưởng") || p.Contains("trưởng thuế") || p.Contains("phó trưởng thuế"))
                return 0;

            if (d.Contains("hành chính"))
                return 1;

            if (d.Contains("khoản thu"))
                return 2;

            return 3;
        }

        private static int GetDutyPositionRank(string? position)
        {
            string p = (position ?? string.Empty).ToLowerInvariant();
            if (p.Contains("quyền trưởng") || (p.Contains("trưởng") && !p.Contains("phó") && !p.Contains("tổ trưởng")))
                return 0;
            if (p.Contains("phó trưởng"))
                return 1;
            if (p.Contains("tổ trưởng") && !p.Contains("phó"))
                return 2;
            if (p.Contains("phó tổ trưởng"))
                return 3;
            return 4;
        }

        private void LoadLookup()
        {
            if (!PermissionService.HasPermission(PermissionRegistry.Menu_DutySchedule))
                return;

            try
            {
                string? keyword = string.IsNullOrWhiteSpace(txtSearchLookup.Text) ? null : txtSearchLookup.Text.Trim();
                int? monthFilter = cbLookupMonth.SelectedItem is FilterOption mOpt && int.TryParse(mOpt.Value, out int m) && m > 0 ? m : null;
                string? type = cbLookupType.SelectedItem is FilterOption tOpt ? tOpt.Value : null;
                DateTime? fromDate = dpLookupFrom.SelectedDate?.Date;
                DateTime? toDate = dpLookupTo.SelectedDate?.Date;
                bool confirmedOnly = chkLookupIncludeDraft.IsChecked != true;

                var list = DutyScheduleService.SearchAssignments(
                    personnelId: null,
                    keyword: keyword,
                    department: null,
                    scheduleType: type,
                    fromDate: fromDate,
                    toDate: toDate,
                    confirmedOnly: confirmedOnly);

                if (monthFilter.HasValue)
                {
                    list = list.Where(r => r.Date.Month == monthFilter.Value).ToList();
                }

                var lookupRows = list.Select(r =>
                {
                    bool isDraft = string.Equals(r.ScheduleStatus, "Draft", StringComparison.OrdinalIgnoreCase);
                    string deptDisplay = ResolveDepartmentDisplay(r.Department, r.Position);
                    return new LookupRowViewModel
                    {
                        Date = r.Date,
                        ScheduleTitle = r.ScheduleTitle,
                        FullName = r.FullName,
                        PositionDisplay = FormatShortPosition(r.Position, deptDisplay),
                        DepartmentDisplay = deptDisplay,
                        DutyContentDisplay = string.IsNullOrWhiteSpace(r.DutyContent) ? "---" : r.DutyContent!,
                        StatusText = isDraft ? "Nháp" : "Đã xác nhận",
                        StatusBg = new SolidColorBrush(isDraft ? Color.FromRgb(254, 243, 199) : Color.FromRgb(220, 252, 231)),
                        StatusFg = new SolidColorBrush(isDraft ? Color.FromRgb(180, 83, 9) : Color.FromRgb(21, 128, 61))
                    };
                }).ToList();

                var monthGroups = lookupRows
                    .GroupBy(r => new { r.Date.Year, r.Date.Month })
                    .OrderByDescending(g => g.Key.Year)
                    .ThenByDescending(g => g.Key.Month)
                    .Select(g =>
                    {
                        var entries = g
                            .OrderBy(e => e.Date.Date)
                            .ThenBy(e => GetDutyDepartmentSortOrder(e.DepartmentDisplay, e.PositionDisplay))
                            .ThenBy(e => DepartmentSorter.GetSortKey(e.DepartmentDisplay).Order)
                            .ThenBy(e => DepartmentSorter.GetSortKey(e.DepartmentDisplay).Number)
                            .ThenBy(e => GetDutyPositionRank(e.PositionDisplay))
                            .ThenBy(e => e.FullName)
                            .ToList();
                        var dateGroups = entries
                            .GroupBy(e => e.Date.Date)
                            .OrderBy(dg => dg.Key)
                            .Select(dg => new LookupDateGroupViewModel
                            {
                                Date = dg.Key,
                                Entries = dg.ToList()
                            })
                            .ToList();
                        return new LookupMonthGroupViewModel
                        {
                            Year = g.Key.Year,
                            Month = g.Key.Month,
                            SummaryText = $"{entries.Count} lượt phân công trực  •  {dateGroups.Count} ngày trực",
                            Entries = entries,
                            DateGroups = dateGroups,
                            IsExpanded = false
                        };
                    })
                    .ToList();

                icLookupMonths.ItemsSource = monthGroups;
                panelEmptyLookup.Visibility = (rbTabLookup.IsChecked == true && monthGroups.Count == 0)
                    ? Visibility.Visible
                    : Visibility.Collapsed;
                panelEmptySchedules.Visibility = Visibility.Collapsed;
            }
            catch (Exception ex)
            {
                if (ex is SyncGateClosedException || ex.InnerException is SyncGateClosedException || DbSyncCoordinator.IsShutdownSharedSealed)
                {
                    App.DebugLog($"LoadLookup skipped during shutdown/logout: {ex.Message}");
                    return;
                }
                new WarningWindow($"Lỗi tra cứu lịch trực:\n{ex.Message}", "Lỗi") { Owner = Window.GetWindow(this) }.ShowDialog();
            }
        }

        private const long MaxPdfFileSizeBytes = 50L * 1024 * 1024;

        internal static string? ValidatePdfFileBeforeRead(string filePath, long maxFileSizeBytes = MaxPdfFileSizeBytes)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                return "Đường dẫn tệp PDF không hợp lệ.";

            var fi = new FileInfo(filePath);
            if (!fi.Exists)
                return "Không tìm thấy tệp PDF đã chọn. Vui lòng kiểm tra lại đường dẫn tệp.";

            if (fi.Length == 0)
                return "Tệp PDF rỗng (0 byte), không thể nhập dữ liệu.";

            if (fi.Length > maxFileSizeBytes)
                return $"Dung lượng tệp PDF ({fi.Length / (1024.0 * 1024.0):0.00} MB) vượt quá giới hạn tối đa {maxFileSizeBytes / (1024 * 1024)} MB.";

            return null;
        }

        private async void BtnImportPdf_Click(object sender, RoutedEventArgs e)
        {
            var ownerWin = Window.GetWindow(this);
            if (!PermissionService.CheckPermissionOrAlert(ownerWin, PermissionRegistry.DutySchedule_ImportPdf, "Nhập lịch trực từ file PDF"))
                return;

            var dlg = new OpenFileDialog
            {
                Title = "Chọn file PDF thông báo lịch trực cơ quan",
                Filter = "Tài liệu PDF (*.pdf)|*.pdf",
                Multiselect = false
            };

            if (dlg.ShowDialog(ownerWin) != true)
                return;

            string filePath = dlg.FileName;
            string fileName = Path.GetFileName(filePath);

            string? validationError = ValidatePdfFileBeforeRead(filePath);
            if (validationError != null)
            {
                new WarningWindow(validationError, "Tệp PDF không hợp lệ") { Owner = ownerWin }.ShowDialog();
                return;
            }

            _importCts?.Cancel();
            _importCts?.Dispose();
            _importCts = new CancellationTokenSource();

            try
            {
                var fi = new FileInfo(filePath);
                string sizeText = fi.Length >= 1024 * 1024
                    ? $"{fi.Length / 1024.0 / 1024.0:0.00} MB"
                    : $"{Math.Max(1, fi.Length / 1024)} KB";

                txtImportFileInfo.Text = $"Tệp: {fileName} ({sizeText})";
                txtImportStatus.Text = "Bước 1/2: Đang đọc nội dung văn bản và kiểm tra OCR (nếu là bản scan)...";
                panelImportLoading.Visibility = Visibility.Visible;

                byte[] pdfBytes = await File.ReadAllBytesAsync(filePath, _importCts.Token);
                var extraction = await PdfDocumentReaderService.ExtractFromBytesAsync(pdfBytes, fileName, cancellationToken: _importCts.Token);

                if (extraction.Status == PdfExtractionStatus.Failed)
                {
                    panelImportLoading.Visibility = Visibility.Collapsed;
                    string pageErr = string.Join("\n", extraction.Pages.Where(p => !string.IsNullOrWhiteSpace(p.ErrorMessage)).Select(p => $"• Trang {p.PageNumber}: {p.ErrorMessage}"));
                    string detail = string.IsNullOrWhiteSpace(extraction.ErrorMessage) ? pageErr : extraction.ErrorMessage!;
                    new WarningWindow($"Không thể đọc file PDF:\n\n{detail}", "Lỗi đọc PDF") { Owner = ownerWin }.ShowDialog();
                    return;
                }

                txtImportStatus.Text = "Bước 2/2: Đang phân tích cấu trúc bảng, cột ngày trực và dấu X...";
                var parsed = await Task.Run(() => DutyScheduleDocumentParserService.Parse(extraction), _importCts.Token);

                if (string.IsNullOrWhiteSpace(parsed.ScheduleInfo.DocumentNumber) ||
                    parsed.ScheduleInfo.DocumentNumber.StartsWith("/"))
                {
                    string? ocrDocNum = await Task.Run(
                        () => PdfDocumentReaderService.TryExtractHeaderDocumentNumberWithOcr(
                            pdfBytes,
                            parsed.ScheduleInfo.DocumentNumber,
                            extraction.Pages.FirstOrDefault(),
                            _importCts.Token),
                        _importCts.Token);

                    if (!string.IsNullOrWhiteSpace(ocrDocNum) && !ocrDocNum.StartsWith("/"))
                    {
                        parsed.ScheduleInfo.DocumentNumber = ocrDocNum;
                        parsed.ScheduleInfo.DocumentNumberConfidence = 0.85;
                        parsed.Warnings.RemoveAll(w =>
                            w.Contains("Số thông báo", StringComparison.OrdinalIgnoreCase));
                    }
                }
                panelImportLoading.Visibility = Visibility.Collapsed;

                if (extraction.Status == PdfExtractionStatus.PartialSuccess)
                {
                    parsed.Warnings.Add($"Chỉ trích xuất được một phần dữ liệu ({extraction.FailedPageCount}/{extraction.TotalPages} trang lỗi). Vui lòng kiểm tra kỹ trước khi lưu.");
                }

                if (!parsed.IsSuccess)
                {
                    string warnMsg = parsed.Warnings.Count > 0
                        ? string.Join("\n", parsed.Warnings.Select(w => "• " + w))
                        : "Không phát hiện được bảng phân công lịch trực trong file PDF.";

                    var askManual = new ConfirmWindow(
                        $"Không thể tự động nhận diện đầy đủ bảng phân công:\n\n{warnMsg}\n\nBạn có muốn mở màn hình Review để kiểm tra và nhập bổ sung thủ công (vẫn đính kèm file PDF gốc) không?",
                        "Không phát hiện bảng phân công") { Owner = ownerWin };

                    if (askManual.ShowDialog() != true)
                        return;
                }

                var reviewDlg = new DutyScheduleImportReviewDialog(parsed, extraction, pdfBytes, fileName)
                {
                    Owner = ownerWin
                };

                if (reviewDlg.ShowDialog() == true && reviewDlg.CreatedScheduleId > 0)
                {
                    rbTabSchedules.IsChecked = true;
                    LoadSchedules();
                    new SuccessWindow("Đã lưu đợt lịch trực mới từ PDF ở trạng thái Nháp (Draft)!", "Nhập PDF thành công")
                    { Owner = ownerWin }.ShowDialog();
                }
            }
            catch (OperationCanceledException)
            {
                panelImportLoading.Visibility = Visibility.Collapsed;
            }
            catch (Exception ex)
            {
                panelImportLoading.Visibility = Visibility.Collapsed;
                new WarningWindow($"Đã xảy ra lỗi khi xử lý file PDF:\n{ex.Message}", "Lỗi") { Owner = ownerWin }.ShowDialog();
            }
        }

        private void BtnCancelImportPdf_Click(object sender, RoutedEventArgs e)
        {
            _importCts?.Cancel();
            panelImportLoading.Visibility = Visibility.Collapsed;
        }

        private void BtnCreateSchedule_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.DutySchedule_Manage, "Tạo đợt lịch trực mới"))
                return;

            var dlg = new DutyScheduleEditDialog(null) { Owner = Window.GetWindow(this) };
            if (dlg.ShowDialog() == true && dlg.CreatedScheduleId > 0)
            {
                LoadSchedules();
                OpenDetailDialog(dlg.CreatedScheduleId);
            }
        }

        private void LookupDataGrid_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
        {
            if (svLookupMonths == null || e.Handled) return;
            e.Handled = true;
            var eventArg = new MouseWheelEventArgs(e.MouseDevice, e.Timestamp, e.Delta)
            {
                RoutedEvent = UIElement.MouseWheelEvent,
                Source = sender
            };
            svLookupMonths.RaiseEvent(eventArg);
        }

        private void DgSchedules_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (dgSchedules.SelectedItem is ScheduleRowViewModel row)
                OpenDetailDialog(row.Id);
        }

        private void BtnViewSchedule_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.Tag is int id)
                OpenDetailDialog(id);
        }

        private void OpenDetailDialog(int scheduleId)
        {
            var detail = new DutyScheduleDetailDialog(scheduleId) { Owner = Window.GetWindow(this) };
            detail.ShowDialog();
            if (detail.HasChanges)
                LoadSchedules();
        }

        private void BtnEditSchedule_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.DutySchedule_Manage, "Cập nhật thông tin đợt lịch trực"))
                return;

            if (sender is Button btn && btn.Tag is int id)
            {
                var dto = _currentScheduleDtos.FirstOrDefault(x => x.Id == id);
                if (dto == null) return;

                var dlg = new DutyScheduleEditDialog(dto) { Owner = Window.GetWindow(this) };
                if (dlg.ShowDialog() == true)
                    LoadSchedules();
            }
        }

        private void BtnConfirmScheduleRow_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.DutySchedule_Manage, "Xác nhận đợt lịch trực"))
                return;

            if (sender is Button btn && btn.Tag is int id)
            {
                var dto = _currentScheduleDtos.FirstOrDefault(x => x.Id == id);
                if (dto == null) return;

                if (dto.DateCount == 0)
                {
                    new WarningWindow("Đợt lịch trực chưa có ngày trực nào. Vui lòng mở Chi tiết để khai báo ngày trực trước khi xác nhận.", "Chưa đủ dữ liệu")
                    { Owner = Window.GetWindow(this) }.ShowDialog();
                    return;
                }

                var confirm = new ConfirmWindow($"Bạn có chắc chắn muốn xác nhận chính thức đợt lịch:\n\n• {dto.Title}?", "Xác nhận lịch trực")
                { Owner = Window.GetWindow(this) };
                if (confirm.ShowDialog() != true) return;

                try
                {
                    DutyScheduleService.ConfirmSchedule(id);
                    LoadSchedules();
                }
                catch (Exception ex)
                {
                    new WarningWindow($"Không thể xác nhận:\n{ex.Message}", "Lỗi") { Owner = Window.GetWindow(this) }.ShowDialog();
                }
            }
        }

        private void BtnReopenScheduleRow_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.DutySchedule_Manage, "Mở lại đợt lịch trực dạng nháp"))
                return;

            if (sender is Button btn && btn.Tag is int id)
            {
                var dto = _currentScheduleDtos.FirstOrDefault(x => x.Id == id);
                if (dto == null) return;

                var confirm = new ConfirmWindow($"Mở lại đợt lịch \"{dto.Title}\" về trạng thái Nháp để chỉnh sửa?", "Mở lại dạng nháp")
                { Owner = Window.GetWindow(this) };
                if (confirm.ShowDialog() != true) return;

                try
                {
                    DutyScheduleService.ReopenAsDraft(id);
                    LoadSchedules();
                }
                catch (Exception ex)
                {
                    new WarningWindow($"Không thể mở lại:\n{ex.Message}", "Lỗi") { Owner = Window.GetWindow(this) }.ShowDialog();
                }
            }
        }

        private void BtnDeleteSchedule_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.DutySchedule_Manage, "Xóa đợt lịch trực"))
                return;

            if (sender is Button btn && btn.Tag is int id)
            {
                var dto = _currentScheduleDtos.FirstOrDefault(x => x.Id == id);
                if (dto == null) return;

                var confirm = new ConfirmWindow(
                    $"Bạn có chắc chắn muốn xóa đợt lịch trực:\n\n• {dto.Title}\n\nToàn bộ ngày trực và phân công trong đợt này sẽ bị xóa.",
                    "Xác nhận xóa")
                { Owner = Window.GetWindow(this) };
                if (confirm.ShowDialog() != true) return;

                try
                {
                    DutyScheduleService.DeleteSchedule(id, allowDeleteConfirmed: false);
                    LoadSchedules();
                }
                catch (Exception ex)
                {
                    new WarningWindow($"Không thể xóa đợt lịch trực:\n{ex.Message}", "Lỗi") { Owner = Window.GetWindow(this) }.ShowDialog();
                }
            }
        }
    }
}
