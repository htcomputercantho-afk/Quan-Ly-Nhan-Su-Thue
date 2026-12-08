using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using TaxPersonnelManagement.Data;
using TaxPersonnelManagement.Models;
using TaxPersonnelManagement.Services;

namespace TaxPersonnelManagement.Views
{
    /// <summary>
    /// Màn hình chi tiết một đợt lịch trực:
    /// - Xem / chỉnh sửa thông tin đợt
    /// - Khai báo, chỉnh sửa, xóa ngày trực (DutyDate)
    /// - Phân công cán bộ, nhiệm vụ và ngày trực (DutyScheduleItem + DutyScheduleEntry)
    /// - Hỗ trợ quy trình Draft / Confirmed và kiểm soát phân quyền RBAC
    /// </summary>
    public partial class DutyScheduleDetailDialog : Window
    {
        public class DateRowViewModel
        {
            public int Id { get; set; }
            public DateTime Date { get; set; }
            public string DayType { get; set; } = string.Empty;
            public string? StartTime { get; set; }
            public string? EndTime { get; set; }
            public int SortOrder { get; set; }
            public string? Note { get; set; }
            public int AssignedCount { get; set; }

            public string DateString => Date.ToString("dd/MM/yyyy");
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
            public string TimeRangeDisplay => (!string.IsNullOrWhiteSpace(StartTime) || !string.IsNullOrWhiteSpace(EndTime))
                ? $"{StartTime ?? "--"} - {EndTime ?? "--"}"
                : "Cả ngày";
        }

        public class AssignmentRowViewModel
        {
            public int Index { get; set; }
            public int STT { get; set; }
            public int? PersonnelId { get; set; }
            public string FullName { get; set; } = string.Empty;
            public string PositionDisplay { get; set; } = "---";
            public string DepartmentDisplay { get; set; } = "---";
            public string DutyContentDisplay { get; set; } = "---";
            public string AssignedDatesSummary { get; set; } = "Chưa chọn ngày";
            public string AssignedDatesTooltip { get; set; } = "";
            public Visibility UnmatchedVisibility { get; set; } = Visibility.Collapsed;
            public Brush DatesBadgeBg { get; set; } = new SolidColorBrush(Color.FromRgb(241, 245, 249));
            public Brush DatesBadgeFg { get; set; } = new SolidColorBrush(Color.FromRgb(100, 116, 139));
        }

        private readonly int _scheduleId;
        private readonly bool _canManage;
        private DutyScheduleDetailDto? _detail;
        private int? _editingDateId;

        public bool HasChanges { get; private set; }

        public DutyScheduleDetailDialog(int scheduleId)
        {
            InitializeComponent();
            _scheduleId = scheduleId;
            _canManage = PermissionService.HasPermission(PermissionRegistry.DutySchedule_Manage);

            if (!PermissionService.HasPermission(PermissionRegistry.Menu_DutySchedule))
            {
                Loaded += (s, e) =>
                {
                    new WarningWindow("Bạn không có quyền xem chi tiết lịch trực cơ quan.", "Từ chối truy cập") { Owner = this }.ShowDialog();
                    Close();
                };
                return;
            }

            LoadDetail();
        }

        private void LoadDetail()
        {
            _detail = DutyScheduleService.GetScheduleDetail(_scheduleId);
            if (_detail == null)
            {
                new WarningWindow("Không tìm thấy dữ liệu đợt lịch trực.", "Thông báo") { Owner = this }.ShowDialog();
                Close();
                return;
            }

            var s = _detail.Schedule;
            bool isDraft = string.Equals(s.Status, "Draft", StringComparison.OrdinalIgnoreCase);
            bool allowEdit = _canManage && isDraft;

            txtScheduleTitle.Text = s.Title;

            string timeSpan = (s.StartDate.HasValue || s.EndDate.HasValue)
                ? $"{(s.StartDate.HasValue ? s.StartDate.Value.ToString("dd/MM/yyyy") : "?")} - {(s.EndDate.HasValue ? s.EndDate.Value.ToString("dd/MM/yyyy") : "?")}"
                : (s.Month.HasValue ? $"Tháng {s.Month}/{s.Year}" : $"Năm {s.Year}");

            string docInfo = string.IsNullOrWhiteSpace(s.DocumentNumber) ? "" : $"  •  Số TB: {s.DocumentNumber}";
            txtScheduleMeta.Text = $"Loại: {s.ScheduleType}  •  Thời gian: {timeSpan}{docInfo}";

            if (isDraft)
            {
                bdStatusBadge.Background = new SolidColorBrush(Color.FromRgb(254, 243, 199));
                txtStatusBadge.Foreground = new SolidColorBrush(Color.FromRgb(180, 83, 9));
                txtStatusBadge.Text = "Nháp (Draft)";
            }
            else
            {
                bdStatusBadge.Background = new SolidColorBrush(Color.FromRgb(220, 252, 231));
                txtStatusBadge.Foreground = new SolidColorBrush(Color.FromRgb(21, 128, 61));
                txtStatusBadge.Text = "Đã xác nhận (Confirmed)";
            }

            btnEditInfo.Visibility = allowEdit ? Visibility.Visible : Visibility.Collapsed;
            btnConfirmSchedule.Visibility = allowEdit ? Visibility.Visible : Visibility.Collapsed;
            btnReopenDraft.Visibility = (_canManage && !isDraft) ? Visibility.Visible : Visibility.Collapsed;
            bdConfirmedNotice.Visibility = !isDraft ? Visibility.Visible : Visibility.Collapsed;

            panelAssignToolbar.Visibility = allowEdit ? Visibility.Visible : Visibility.Collapsed;
            panelDateEditor.Visibility = allowEdit ? Visibility.Visible : Visibility.Collapsed;
            colAssignActions.Visibility = allowEdit ? Visibility.Visible : Visibility.Collapsed;
            colDateActions.Visibility = allowEdit ? Visibility.Visible : Visibility.Collapsed;

            // Default day type in editor
            SelectComboByContent(cboDayType, s.ScheduleType);
            txtDateSortOrder.Text = (_detail.Dates.Count + 1).ToString();

            BindDates();
            BindAssignments();
            BindMatrix(allowEdit);

            txtTabDatesLabel.Text = $"Ngày trực trong đợt ({_detail.Dates.Count})";
            txtTabAssignLabel.Text = $"Phân công cán bộ ({_detail.Items.Count})";
            txtFooterSummary.Text = $"Tổng số ngày trực: {_detail.Dates.Count}  •  Số dòng phân công: {_detail.Items.Count}  •  Tổng lượt trực: {_detail.Items.Sum(i => i.Entries.Count(e => e.IsAssigned))}";
        }

        private void BindDates()
        {
            if (_detail == null) return;

            var countByDate = _detail.Items
                .SelectMany(i => i.Entries)
                .Where(e => e.IsAssigned)
                .GroupBy(e => e.DutyDateId)
                .ToDictionary(g => g.Key, g => g.Count());

            var rows = _detail.Dates
                .OrderBy(d => d.SortOrder)
                .ThenBy(d => d.Date)
                .Select(d => new DateRowViewModel
                {
                    Id = d.Id,
                    Date = d.Date,
                    DayType = d.DayType,
                    StartTime = d.StartTime,
                    EndTime = d.EndTime,
                    SortOrder = d.SortOrder,
                    Note = d.Note,
                    AssignedCount = countByDate.TryGetValue(d.Id, out int c) ? c : 0
                })
                .ToList();

            dgDates.ItemsSource = rows;
            panelEmptyDates.Visibility = rows.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        private void BindAssignments()
        {
            if (_detail == null) return;

            var dateLookup = _detail.Dates.ToDictionary(d => d.Id, d => d);
            var rows = new List<AssignmentRowViewModel>();

            for (int idx = 0; idx < _detail.Items.Count; idx++)
            {
                var item = _detail.Items[idx];
                var assignedDates = item.Entries
                    .Where(e => e.IsAssigned && dateLookup.ContainsKey(e.DutyDateId))
                    .Select(e => dateLookup[e.DutyDateId])
                    .OrderBy(d => d.SortOrder)
                    .ThenBy(d => d.Date)
                    .ToList();

                string summary = assignedDates.Count == 0
                    ? "Chưa chọn ngày"
                    : string.Join(", ", assignedDates.Select(d => d.Date.ToString("dd/MM")));

                string tooltip = assignedDates.Count == 0
                    ? "Chưa được phân công ngày trực nào"
                    : string.Join("\n", assignedDates.Select(d => $"{d.Date:dd/MM/yyyy} ({d.DayType})"));

                rows.Add(new AssignmentRowViewModel
                {
                    Index = idx,
                    STT = idx + 1,
                    PersonnelId = item.PersonnelId,
                    FullName = item.FullName,
                    PositionDisplay = string.IsNullOrWhiteSpace(item.Position) ? "---" : item.Position!,
                    DepartmentDisplay = string.IsNullOrWhiteSpace(item.Department) ? "---" : item.Department!,
                    DutyContentDisplay = string.IsNullOrWhiteSpace(item.DutyContent) ? "---" : item.DutyContent!,
                    AssignedDatesSummary = summary,
                    AssignedDatesTooltip = tooltip,
                    UnmatchedVisibility = item.PersonnelId.HasValue ? Visibility.Collapsed : Visibility.Visible,
                    DatesBadgeBg = assignedDates.Count > 0
                        ? new SolidColorBrush(Color.FromRgb(224, 242, 254))
                        : new SolidColorBrush(Color.FromRgb(241, 245, 249)),
                    DatesBadgeFg = assignedDates.Count > 0
                        ? new SolidColorBrush(Color.FromRgb(3, 105, 161))
                        : new SolidColorBrush(Color.FromRgb(100, 116, 139))
                });
            }

            dgAssignments.ItemsSource = rows;
            panelEmptyAssignments.Visibility = rows.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        public class MatrixRowViewModel
        {
            public int Index { get; set; }
            public int STT { get; set; }
            public string FullName { get; set; } = string.Empty;
            public string PositionDisplay { get; set; } = "---";
            public string DepartmentDisplay { get; set; } = "---";
            public string DutyContentDisplay { get; set; } = "---";
            public int AssignedDaysCount { get; set; }
            public Dictionary<int, bool> AssignedMap { get; set; } = new();
        }

        private void BindMatrix(bool allowEdit)
        {
            if (_detail == null) return;

            dgMatrix.Columns.Clear();

            var orderedDates = _detail.Dates
                .OrderBy(d => d.SortOrder)
                .ThenBy(d => d.Date)
                .ToList();

            if (orderedDates.Count == 0 || _detail.Items.Count == 0)
            {
                dgMatrix.ItemsSource = null;
                panelEmptyMatrix.Visibility = Visibility.Visible;
                txtMatrixSummary.Text = "";
                return;
            }

            panelEmptyMatrix.Visibility = Visibility.Collapsed;
            txtMatrixHint.Text = allowEdit
                ? "Ma trận phân công trực (Hàng: Cán bộ • Cột: Ngày trực). Bấm trực tiếp vào ô để bật/tắt dấu X."
                : "Ma trận phân công trực (Chế độ chỉ xem — Hàng: Cán bộ • Cột: Ngày trực).";

            // Cột cố định bên trái
            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "STT",
                Binding = new System.Windows.Data.Binding(nameof(MatrixRowViewModel.STT)),
                Width = 60,
                ElementStyle = CreateCenteredTextStyle(FontWeights.Normal, "#64748B")
            });
            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "HỌ TÊN CÁN BỘ",
                Binding = new System.Windows.Data.Binding(nameof(MatrixRowViewModel.FullName)),
                Width = 175,
                ElementStyle = CreateLeftTextStyle(FontWeights.SemiBold, "#0F172A")
            });
            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "CHỨC VỤ",
                Binding = new System.Windows.Data.Binding(nameof(MatrixRowViewModel.PositionDisplay)),
                Width = 120,
                ElementStyle = CreateLeftTextStyle(FontWeights.Normal, "#334155")
            });
            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "BỘ PHẬN",
                Binding = new System.Windows.Data.Binding(nameof(MatrixRowViewModel.DepartmentDisplay)),
                Width = 140,
                ElementStyle = CreateLeftTextStyle(FontWeights.Normal, "#334155")
            });
            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "NỘI DUNG CÔNG VIỆC",
                Binding = new System.Windows.Data.Binding(nameof(MatrixRowViewModel.DutyContentDisplay)),
                Width = 180,
                ElementStyle = CreateLeftTextStyle(FontWeights.Normal, "#334155")
            });

            // Cột ngày trực động
            foreach (var d in orderedDates)
            {
                string shortDay = d.Date.DayOfWeek switch
                {
                    DayOfWeek.Saturday => "T7",
                    DayOfWeek.Sunday => "CN",
                    DayOfWeek.Monday => "T2",
                    DayOfWeek.Tuesday => "T3",
                    DayOfWeek.Wednesday => "T4",
                    DayOfWeek.Thursday => "T5",
                    DayOfWeek.Friday => "T6",
                    _ => ""
                };

                bool isRedundantDayType =
                    (d.Date.DayOfWeek == DayOfWeek.Saturday && d.DayType.Contains("Thứ 7", StringComparison.OrdinalIgnoreCase))
                    || (d.Date.DayOfWeek == DayOfWeek.Sunday && d.DayType.Contains("Chủ nhật", StringComparison.OrdinalIgnoreCase))
                    || string.Equals(d.DayType.Trim(), shortDay, StringComparison.OrdinalIgnoreCase);
                string subHeaderText = isRedundantDayType ? d.DayType : $"{shortDay} • {d.DayType}";

                var headerPanel = new StackPanel { HorizontalAlignment = HorizontalAlignment.Center };
                headerPanel.Children.Add(new TextBlock
                {
                    Text = d.Date.ToString("dd/MM"),
                    FontWeight = FontWeights.Bold,
                    FontSize = 12,
                    HorizontalAlignment = HorizontalAlignment.Center
                });
                headerPanel.Children.Add(new TextBlock
                {
                    Text = subHeaderText,
                    FontSize = 10,
                    Foreground = new SolidColorBrush(Color.FromRgb(100, 116, 139)),
                    HorizontalAlignment = HorizontalAlignment.Center
                });
                ToolTipService.SetToolTip(headerPanel, $"{d.Date:dd/MM/yyyy} ({d.DayType})");

                var col = new DataGridTemplateColumn
                {
                    Header = headerPanel,
                    Width = 94,
                    CellTemplate = CreateMatrixCellTemplate(d.Id, allowEdit)
                };
                dgMatrix.Columns.Add(col);
            }

            // Cột tổng số ngày trực của cán bộ
            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "TỔNG",
                Binding = new System.Windows.Data.Binding(nameof(MatrixRowViewModel.AssignedDaysCount)),
                Width = 80,
                ElementStyle = CreateCenteredTextStyle(FontWeights.Bold, "#0F766E")
            });

            var matrixRows = new List<MatrixRowViewModel>();
            int totalMarks = 0;
            for (int i = 0; i < _detail.Items.Count; i++)
            {
                var item = _detail.Items[i];
                var assignedSet = item.Entries.Where(e => e.IsAssigned).Select(e => e.DutyDateId).ToHashSet();
                var map = new Dictionary<int, bool>();
                int rowCount = 0;
                foreach (var d in orderedDates)
                {
                    bool isMarked = assignedSet.Contains(d.Id);
                    map[d.Id] = isMarked;
                    if (isMarked) rowCount++;
                }
                totalMarks += rowCount;

                matrixRows.Add(new MatrixRowViewModel
                {
                    Index = i,
                    STT = i + 1,
                    FullName = item.FullName,
                    PositionDisplay = string.IsNullOrWhiteSpace(item.Position) ? "---" : item.Position!,
                    DepartmentDisplay = string.IsNullOrWhiteSpace(item.Department) ? "---" : item.Department!,
                    DutyContentDisplay = string.IsNullOrWhiteSpace(item.DutyContent) ? "---" : item.DutyContent!,
                    AssignedDaysCount = rowCount,
                    AssignedMap = map
                });
            }

            dgMatrix.ItemsSource = matrixRows;
            txtMatrixSummary.Text = $"{matrixRows.Count} dòng × {orderedDates.Count} ngày ({totalMarks} dấu X)";
        }

        private DataTemplate CreateMatrixCellTemplate(int dutyDateId, bool allowEdit)
        {
            var template = new DataTemplate();

            var borderFactory = new FrameworkElementFactory(typeof(Border));
            borderFactory.SetValue(Border.WidthProperty, 34.0);
            borderFactory.SetValue(Border.HeightProperty, 28.0);
            borderFactory.SetValue(Border.CornerRadiusProperty, new CornerRadius(6));
            borderFactory.SetValue(Border.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            borderFactory.SetValue(Border.VerticalAlignmentProperty, VerticalAlignment.Center);

            var bgBinding = new System.Windows.Data.Binding($"AssignedMap[{dutyDateId}]")
            {
                Converter = new MatrixBoolToBgConverter()
            };
            borderFactory.SetBinding(Border.BackgroundProperty, bgBinding);

            var textFactory = new FrameworkElementFactory(typeof(TextBlock));
            textFactory.SetValue(TextBlock.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            textFactory.SetValue(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Center);
            textFactory.SetValue(TextBlock.FontWeightProperty, FontWeights.Bold);
            textFactory.SetValue(TextBlock.FontSizeProperty, 13.0);
            textFactory.SetValue(TextBlock.ForegroundProperty, new SolidColorBrush(Color.FromRgb(29, 78, 216)));
            textFactory.SetBinding(TextBlock.TextProperty, new System.Windows.Data.Binding($"AssignedMap[{dutyDateId}]")
            {
                Converter = new MatrixBoolToXConverter()
            });
            borderFactory.AppendChild(textFactory);

            if (allowEdit)
            {
                var btnFactory = new FrameworkElementFactory(typeof(Button));
                btnFactory.SetValue(Button.BackgroundProperty, Brushes.Transparent);
                btnFactory.SetValue(Button.BorderThicknessProperty, new Thickness(0));
                btnFactory.SetValue(Button.PaddingProperty, new Thickness(0));
                btnFactory.SetValue(Button.CursorProperty, Cursors.Hand);
                btnFactory.SetValue(Button.TagProperty, dutyDateId);
                btnFactory.SetValue(Button.ToolTipProperty, "Bấm để đánh dấu / bỏ đánh dấu X");
                btnFactory.AddHandler(Button.ClickEvent, new RoutedEventHandler(BtnMatrixToggle_Click));
                btnFactory.AppendChild(borderFactory);
                template.VisualTree = btnFactory;
            }
            else
            {
                template.VisualTree = borderFactory;
            }

            return template;
        }

        private void BtnMatrixToggle_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Cập nhật phân công ngày trực"))
                return;

            if (sender is Button btn && btn.Tag is int dutyDateId && btn.DataContext is MatrixRowViewModel row)
            {
                if (row.Index < 0 || row.Index >= _detail.Items.Count) return;

                try
                {
                    var items = _detail.Items.ToList();
                    var targetItem = items[row.Index];
                    var existingEntry = targetItem.Entries.FirstOrDefault(x => x.DutyDateId == dutyDateId && x.IsAssigned);
                    if (existingEntry != null)
                        targetItem.Entries.RemoveAll(x => x.DutyDateId == dutyDateId);
                    else
                        targetItem.Entries.Add(new DutyScheduleEntryDto { DutyDateId = dutyDateId, IsAssigned = true });

                    DutyScheduleService.SaveAssignments(_scheduleId, items);
                    HasChanges = true;
                    LoadDetail();
                }
                catch (Exception ex)
                {
                    new WarningWindow($"Không thể cập nhật ô phân công:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
                }
            }
        }

        private static Style CreateCenteredTextStyle(FontWeight weight, string hexColor)
        {
            var st = new Style(typeof(TextBlock));
            st.Setters.Add(new Setter(TextBlock.HorizontalAlignmentProperty, HorizontalAlignment.Center));
            st.Setters.Add(new Setter(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Center));
            st.Setters.Add(new Setter(TextBlock.FontWeightProperty, weight));
            st.Setters.Add(new Setter(TextBlock.ForegroundProperty, (Brush)new BrushConverter().ConvertFromString(hexColor)!));
            return st;
        }

        private static Style CreateLeftTextStyle(FontWeight weight, string hexColor)
        {
            var st = new Style(typeof(TextBlock));
            st.Setters.Add(new Setter(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Center));
            st.Setters.Add(new Setter(TextBlock.TextWrappingProperty, TextWrapping.Wrap));
            st.Setters.Add(new Setter(TextBlock.MarginProperty, new Thickness(6, 6, 6, 6)));
            st.Setters.Add(new Setter(TextBlock.FontWeightProperty, weight));
            st.Setters.Add(new Setter(TextBlock.ForegroundProperty, (Brush)new BrushConverter().ConvertFromString(hexColor)!));
            return st;
        }

        private class MatrixBoolToXConverter : System.Windows.Data.IValueConverter
        {
            public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
                => value is bool b && b ? "X" : "";
            public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
                => throw new NotImplementedException();
        }

        private class MatrixBoolToBgConverter : System.Windows.Data.IValueConverter
        {
            private static readonly Brush MarkedBg = new SolidColorBrush(Color.FromRgb(219, 234, 254));
            private static readonly Brush EmptyBg = new SolidColorBrush(Color.FromRgb(248, 250, 252));
            public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
                => value is bool b && b ? MarkedBg : EmptyBg;
            public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
                => throw new NotImplementedException();
        }

        private static void SelectComboByContent(ComboBox combo, string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) { combo.SelectedIndex = 0; return; }
            foreach (var item in combo.Items)
            {
                if (item is ComboBoxItem cbi && string.Equals(cbi.Content?.ToString(), value, StringComparison.OrdinalIgnoreCase))
                {
                    combo.SelectedItem = cbi;
                    return;
                }
            }
            combo.SelectedIndex = 0;
        }

        private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (e.LeftButton == MouseButtonState.Pressed) DragMove();
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }

        private void Tab_Checked(object sender, RoutedEventArgs e)
        {
            if (panelAssignments == null || panelMatrix == null || panelDates == null) return;
            panelAssignments.Visibility = rbTabAssignments.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            panelMatrix.Visibility = rbTabMatrix.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            panelDates.Visibility = rbTabDates.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        }

        private void BtnEditInfo_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Chỉnh sửa thông tin đợt lịch trực"))
                return;

            var dlg = new DutyScheduleEditDialog(_detail.Schedule) { Owner = this };
            if (dlg.ShowDialog() == true)
            {
                HasChanges = true;
                LoadDetail();
            }
        }

        private void BtnConfirmSchedule_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Xác nhận đợt lịch trực"))
                return;

            if (_detail.Dates.Count == 0)
            {
                new WarningWindow("Đợt lịch trực chưa có ngày trực nào. Vui lòng khai báo ít nhất 1 ngày trực trước khi xác nhận.", "Chưa đủ dữ liệu") { Owner = this }.ShowDialog();
                rbTabDates.IsChecked = true;
                return;
            }

            var confirm = new ConfirmWindow(
                $"Bạn có chắc chắn muốn XÁC NHẬN chính thức đợt lịch trực:\n\n• {_detail.Schedule.Title}\n\nSau khi xác nhận, lịch trực sẽ bị khóa chỉnh sửa trực tiếp (muốn sửa cần bấm 'Mở lại dạng nháp').",
                "Xác nhận lịch trực") { Owner = this };

            if (confirm.ShowDialog() != true) return;

            try
            {
                DutyScheduleService.ConfirmSchedule(_scheduleId);
                HasChanges = true;
                LoadDetail();
                new SuccessWindow("Đã xác nhận chính thức đợt lịch trực!", "Thành công") { Owner = this }.ShowDialog();
            }
            catch (Exception ex)
            {
                new WarningWindow($"Không thể xác nhận lịch trực:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
            }
        }

        private void BtnReopenDraft_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Mở lại đợt lịch trực dạng nháp"))
                return;

            var confirm = new ConfirmWindow(
                $"Bạn muốn mở lại đợt lịch trực \"{_detail.Schedule.Title}\" về trạng thái Nháp (Draft) để chỉnh sửa?",
                "Mở lại dạng nháp") { Owner = this };

            if (confirm.ShowDialog() != true) return;

            try
            {
                DutyScheduleService.ReopenAsDraft(_scheduleId);
                HasChanges = true;
                LoadDetail();
            }
            catch (Exception ex)
            {
                new WarningWindow($"Không thể mở lại trạng thái nháp:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
            }
        }

        #region Quản lý Ngày trực (DutyDate)

        private void BtnSaveDate_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Lưu ngày trực"))
                return;

            if (!dpDutyDate.SelectedDate.HasValue)
            {
                new WarningWindow("Vui lòng chọn Ngày trực hợp lệ.", "Thiếu thông tin") { Owner = this }.ShowDialog();
                return;
            }

            DateTime selectedDate = dpDutyDate.SelectedDate.Value.Date;
            string dayType = (cboDayType.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Thứ 7";
            int sortOrder = int.TryParse(txtDateSortOrder.Text.Trim(), out int so) && so > 0 ? so : (_detail.Dates.Count + 1);

            // Cảnh báo nếu ngày trùng trong cùng đợt lịch
            bool isDuplicate = _detail.Dates.Any(d => d.Date.Date == selectedDate && d.Id != (_editingDateId ?? 0));
            if (isDuplicate)
            {
                var dupConfirm = new ConfirmWindow(
                    $"Ngày {selectedDate:dd/MM/yyyy} đã có trong đợt lịch trực này.\nBạn có chắc chắn muốn lưu thêm ngày trùng này không?",
                    "Cảnh báo trùng ngày trực") { Owner = this };
                if (dupConfirm.ShowDialog() != true)
                    return;
            }

            var updatedDates = _detail.Dates.Select(d => new DutyDateDto
            {
                Id = d.Id,
                DutyScheduleId = d.DutyScheduleId,
                Date = d.Date,
                DayType = d.DayType,
                StartTime = d.StartTime,
                EndTime = d.EndTime,
                SortOrder = d.SortOrder,
                Note = d.Note
            }).ToList();

            if (_editingDateId.HasValue)
            {
                var target = updatedDates.FirstOrDefault(d => d.Id == _editingDateId.Value);
                if (target != null)
                {
                    target.Date = selectedDate;
                    target.DayType = dayType;
                    target.StartTime = txtStartTime.Text.Trim();
                    target.EndTime = txtEndTime.Text.Trim();
                    target.SortOrder = sortOrder;
                    target.Note = txtDateNote.Text.Trim();
                }
            }
            else
            {
                updatedDates.Add(new DutyDateDto
                {
                    Id = 0,
                    DutyScheduleId = _scheduleId,
                    Date = selectedDate,
                    DayType = dayType,
                    StartTime = txtStartTime.Text.Trim(),
                    EndTime = txtEndTime.Text.Trim(),
                    SortOrder = sortOrder,
                    Note = txtDateNote.Text.Trim()
                });
            }

            try
            {
                DutyScheduleService.SaveDutyDates(_scheduleId, updatedDates);
                HasChanges = true;
                ResetDateEditor();
                LoadDetail();
            }
            catch (Exception ex)
            {
                new WarningWindow($"Không thể lưu ngày trực:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
            }
        }

        private void BtnEditDateRow_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (sender is Button btn && btn.Tag is int dateId)
            {
                var d = _detail.Dates.FirstOrDefault(x => x.Id == dateId);
                if (d == null) return;

                _editingDateId = d.Id;
                dpDutyDate.SelectedDate = d.Date;
                SelectComboByContent(cboDayType, d.DayType);
                txtStartTime.Text = d.StartTime ?? "";
                txtEndTime.Text = d.EndTime ?? "";
                txtDateSortOrder.Text = d.SortOrder.ToString();
                txtDateNote.Text = d.Note ?? "";

                txtSaveDateBtn.Text = "Cập nhật ngày";
                btnCancelEditDate.Visibility = Visibility.Visible;
            }
        }

        private void BtnCancelEditDate_Click(object sender, RoutedEventArgs e)
        {
            ResetDateEditor();
        }

        private void ResetDateEditor()
        {
            _editingDateId = null;
            dpDutyDate.SelectedDate = null;
            txtStartTime.Text = "";
            txtEndTime.Text = "";
            txtDateNote.Text = "";
            txtSaveDateBtn.Text = "Thêm ngày";
            btnCancelEditDate.Visibility = Visibility.Collapsed;
        }

        private void BtnDeleteDateRow_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Xóa ngày trực"))
                return;

            if (sender is Button btn && btn.Tag is int dateId)
            {
                var target = _detail.Dates.FirstOrDefault(d => d.Id == dateId);
                if (target == null) return;

                int assignedCount = _detail.Items.SelectMany(i => i.Entries).Count(x => x.IsAssigned && x.DutyDateId == dateId);
                string msg = assignedCount > 0
                    ? $"CẢNH BÁO: Ngày trực {target.Date:dd/MM/yyyy} đang có {assignedCount} lượt phân công cán bộ.\n\nNếu xóa ngày này, toàn bộ phân công trực của ngày {target.Date:dd/MM/yyyy} sẽ bị mất.\nBạn có chắc chắn muốn xóa?"
                    : $"Bạn có chắc chắn muốn xóa ngày trực {target.Date:dd/MM/yyyy} khỏi đợt lịch này?";

                var confirm = new ConfirmWindow(msg, "Xác nhận xóa ngày trực") { Owner = this };
                if (confirm.ShowDialog() != true) return;

                try
                {
                    var remaining = _detail.Dates.Where(d => d.Id != dateId).ToList();
                    DutyScheduleService.SaveDutyDates(_scheduleId, remaining);
                    HasChanges = true;
                    if (_editingDateId == dateId) ResetDateEditor();
                    LoadDetail();
                }
                catch (Exception ex)
                {
                    new WarningWindow($"Không thể xóa ngày trực:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
                }
            }
        }

        #endregion

        #region Quản lý Phân công (DutyScheduleItem & DutyScheduleEntry)

        private void BtnAddFromPersonnel_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Thêm cán bộ vào lịch trực"))
                return;

            // Truyền danh sách loại trừ rỗng để cho phép 1 người được thêm nhiều lần cho các nhiệm vụ khác nhau
            var selector = new PersonnelSelectorDialog(new List<int>(), isSingleSelect: false) { Owner = this };
            if (selector.ShowDialog() != true || selector.SelectedPersonnelIds.Count == 0)
                return;

            try
            {
                using var db = new AppDbContext();
                var selectedPeople = db.Personnel
                    .Where(p => selector.SelectedPersonnelIds.Contains(p.Id))
                    .ToList();

                var items = _detail.Items.ToList();
                int nextOrder = items.Count;

                foreach (var p in selectedPeople)
                {
                    nextOrder++;
                    items.Add(new DutyScheduleItemDto
                    {
                        Id = 0,
                        DutyScheduleId = _scheduleId,
                        PersonnelId = p.Id,
                        FullName = p.FullName,
                        Position = p.Position,
                        Department = p.Department,
                        DutyContent = "",
                        MatchStatus = "Matched",
                        SortOrder = nextOrder,
                        Entries = new List<DutyScheduleEntryDto>()
                    });
                }

                DutyScheduleService.SaveAssignments(_scheduleId, items);
                HasChanges = true;
                LoadDetail();
            }
            catch (Exception ex)
            {
                new WarningWindow($"Không thể thêm cán bộ:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
            }
        }

        private void BtnAddManualItem_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Thêm dòng phân công trực"))
                return;

            var dlg = new DutyScheduleItemDialog(_detail.Dates, null) { Owner = this };
            if (dlg.ShowDialog() == true && dlg.ResultItem != null)
            {
                try
                {
                    var items = _detail.Items.ToList();
                    dlg.ResultItem.DutyScheduleId = _scheduleId;
                    dlg.ResultItem.SortOrder = items.Count + 1;
                    items.Add(dlg.ResultItem);

                    DutyScheduleService.SaveAssignments(_scheduleId, items);
                    HasChanges = true;
                    LoadDetail();
                }
                catch (Exception ex)
                {
                    new WarningWindow($"Không thể lưu dòng phân công:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
                }
            }
        }

        private void BtnEditAssignment_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Chỉnh sửa dòng phân công trực"))
                return;

            if (sender is Button btn && btn.Tag is int idx && idx >= 0 && idx < _detail.Items.Count)
            {
                var current = _detail.Items[idx];
                var dlg = new DutyScheduleItemDialog(_detail.Dates, current) { Owner = this };
                if (dlg.ShowDialog() == true && dlg.ResultItem != null)
                {
                    try
                    {
                        var items = _detail.Items.ToList();
                        dlg.ResultItem.Id = current.Id;
                        dlg.ResultItem.DutyScheduleId = _scheduleId;
                        dlg.ResultItem.SortOrder = current.SortOrder;
                        items[idx] = dlg.ResultItem;

                        DutyScheduleService.SaveAssignments(_scheduleId, items);
                        HasChanges = true;
                        LoadDetail();
                    }
                    catch (Exception ex)
                    {
                        new WarningWindow($"Không thể cập nhật dòng phân công:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
                    }
                }
            }
        }

        private void BtnDeleteAssignment_Click(object sender, RoutedEventArgs e)
        {
            if (_detail == null) return;
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Xóa dòng phân công trực"))
                return;

            if (sender is Button btn && btn.Tag is int idx && idx >= 0 && idx < _detail.Items.Count)
            {
                var target = _detail.Items[idx];
                var confirm = new ConfirmWindow($"Bạn có chắc chắn muốn xóa phân công của cán bộ \"{target.FullName}\"?", "Xác nhận xóa") { Owner = this };
                if (confirm.ShowDialog() != true) return;

                try
                {
                    var items = _detail.Items.ToList();
                    items.RemoveAt(idx);
                    DutyScheduleService.SaveAssignments(_scheduleId, items);
                    HasChanges = true;
                    LoadDetail();
                }
                catch (Exception ex)
                {
                    new WarningWindow($"Không thể xóa dòng phân công:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
                }
            }
        }

        #endregion
    }
}
