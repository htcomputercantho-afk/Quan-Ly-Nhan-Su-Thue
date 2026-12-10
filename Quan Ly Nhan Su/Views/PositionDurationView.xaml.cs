using TaxPersonnelManagement.Services;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Microsoft.EntityFrameworkCore;
using TaxPersonnelManagement.Data;
using TaxPersonnelManagement.Models;
using Microsoft.Win32;
using ClosedXML.Excel;
using TaxPersonnelManagement.Helpers;

namespace TaxPersonnelManagement.Views
{
    public partial class PositionDurationView : UserControl
    {
        private List<Personnel> _fullList = new List<Personnel>();
        private List<Personnel> _filteredList = new List<Personnel>();
        private int _currentPage = 1;
        private const int PageSize = 20;
        private int _totalPages = 1;

        public PositionDurationView()
        {
            InitializeComponent();
            dpCalculationDate.SelectedDate = DateTime.Now;
            // The localization fix is now handled via Attached Property in XAML:
            // Helpers:DatePickerHelper.FixCalendarLocale="True"
            LoadData();
            ApplyPermissions();
            this.Loaded += (s, e) => ApplyPermissions();
        }

        private void ApplyPermissions()
        {
            bool canExport = PermissionService.HasPermission(PermissionRegistry.PositionDuration_Export);
            if (btnExport != null)
                btnExport.Visibility = canExport ? Visibility.Visible : Visibility.Collapsed;
        }

        private void dpCalculationDate_SelectedDateChanged(object sender, SelectionChangedEventArgs e)
        {
            ApplyFilter();
            dgPositionDuration.Items.Refresh();
        }

        private void LoadData()
        {
            try
            {
                using (var context = new AppDbContext())
                {
                    var query = context.Personnel
                                       .AsNoTracking()
                                       .Include(p => p.LeaveHistories)
                                       .Where(p => string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác")
                                       .AsQueryable();

                    var deptOrder = new List<string> {
                        "Ban lãnh đạo",
                        "Tổ Hành chính, tổng hợp",
                        "Tổ Kiểm tra số 1",
                        "Tổ Kiểm tra số 2",
                        "Tổ Kiểm tra số 3",
                        "Tổ Nghiệp vụ, dự toán, pháp chế",
                        "Tổ Quản lý các khoản thu khác",
                        "Tổ Quản lý, hỗ trợ cá nhân, hộ kinh doanh số 1",
                        "Tổ Quản lý, hỗ trợ cá nhân, hộ kinh doanh số 2",
                        "Tổ Quản lý, hỗ trợ doanh nghiệp số 1",
                        "Tổ Quản lý, hỗ trợ doanh nghiệp số 2"
                    };

                    _fullList = query.AsEnumerable()
                                    .OrderBy(p =>
                                    {
                                        string dept = (p.Department ?? "").Trim();
                                        int index = deptOrder.FindIndex(d => d.Equals(dept, StringComparison.OrdinalIgnoreCase));
                                        return index == -1 ? 999 : index;
                                    })
                                    .ThenBy(p =>
                                    {
                                        string pos = p.Position?.ToLower() ?? "";
                                        string dept3 = (p.Department ?? "").ToLower();

                                        if (dept3.Contains("lãnh đạo"))
                                        {
                                            if (pos.Contains("trưởng") && !pos.Contains("phó") && !pos.Contains("quyền")) return 1;
                                            if (pos.Contains("quyền")) return 2;
                                            if (pos.Contains("phó")) return 3;
                                        }
                                        else
                                        {
                                            if (pos.Contains("tổ trưởng") && !pos.Contains("phó")) return 1;
                                            if (pos.Contains("phó")) return 2;
                                            if (pos.Contains("công chức")) return 3;
                                        }
                                        return 99;
                                    })
                                    .ThenBy(p => p.FullName)
                                    .ToList();

                    _filteredList = _fullList;
                    _currentPage = 1;
                    ApplyPagination();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi tải dữ liệu: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void txtSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            ApplyFilter();
        }

        private void txtYearsFilter_TextChanged(object sender, TextChangedEventArgs e)
        {
            ApplyFilter();
        }

        private void NumberOnly_PreviewTextInput(object sender, System.Windows.Input.TextCompositionEventArgs e)
        {
            var textBox = sender as TextBox;
            if (textBox == null) return;

            string proposedText = textBox.Text.Substring(0, textBox.SelectionStart) + 
                                  e.Text + 
                                  textBox.Text.Substring(textBox.SelectionStart + textBox.SelectionLength);

            System.Text.RegularExpressions.Regex regex = new System.Text.RegularExpressions.Regex(@"^\d*[\.,]?\d*$");
            e.Handled = !regex.IsMatch(proposedText);
        }

        private double CalculateDurationInYears(DateTime start, DateTime end)
        {
            if (end < start) return 0;
            int years = end.Year - start.Year;
            if (start.Date > end.AddYears(-years)) years--;
            DateTime tmpDate = start.AddYears(years);
            int months = 0;
            while (tmpDate.AddMonths(1) <= end)
            {
                months++;
                tmpDate = tmpDate.AddMonths(1);
            }
            return years + (months / 12.0);
        }

        private void ApplyFilter()
        {
            if (txtSearch == null) return;

            string keyword = txtSearch.Text.Trim();
            DateTime referenceDate = dpCalculationDate.SelectedDate ?? DateTime.Now;

            // 1. Parse Thâm niên giữ vị trí (cột "Năm giữ vị trí công tác")
            double? fromPosYears = null;
            if (txtFromPositionYears != null && double.TryParse(txtFromPositionYears.Text.Trim().Replace(",", "."), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double fromPVal))
            {
                fromPosYears = fromPVal;
            }

            double? toPosYears = null;
            if (txtToPositionYears != null && double.TryParse(txtToPositionYears.Text.Trim().Replace(",", "."), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double toPVal))
            {
                toPosYears = toPVal;
            }

            // 2. Parse Thời gian công tác trong ngành (cột "Tổng thời gian công tác trong ngành thuế")
            double? fromTaxYears = null;
            if (txtFromTaxYears != null && double.TryParse(txtFromTaxYears.Text.Trim().Replace(",", "."), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double fromTVal))
            {
                fromTaxYears = fromTVal;
            }

            double? toTaxYears = null;
            if (txtToTaxYears != null && double.TryParse(txtToTaxYears.Text.Trim().Replace(",", "."), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double toTVal))
            {
                toTaxYears = toTVal;
            }

            var queryList = _fullList.AsEnumerable();

            // 1. Text search filter
            if (!string.IsNullOrEmpty(keyword))
            {
                queryList = queryList.Where(p =>
                    TaxPersonnelManagement.Helpers.SearchHelper.IsMatch(p.FullName, keyword) ||
                    TaxPersonnelManagement.Helpers.SearchHelper.IsMatch(p.Department, keyword) ||
                    TaxPersonnelManagement.Helpers.SearchHelper.IsMatch(p.Position, keyword)
                );
            }

            // 2. Filter Thâm niên giữ vị trí (cột "Năm giữ vị trí công tác")
            if (fromPosYears.HasValue || toPosYears.HasValue)
            {
                queryList = queryList.Where(p =>
                {
                    if (!p.PositionDecisionDate.HasValue) return false;
                    DateTime start = p.PositionDecisionDate.Value;
                    DateTime end = referenceDate;
                    if (p.DisplayPositionCalculationDate < end)
                    {
                        end = p.DisplayPositionCalculationDate;
                    }
                    if (end < start) return false;

                    double posYears = CalculateDurationInYears(start, end);

                    if (fromPosYears.HasValue && posYears < fromPosYears.Value)
                        return false;

                    if (toPosYears.HasValue && posYears >= toPosYears.Value)
                        return false;

                    return true;
                });
            }

            // 3. Filter Thời gian công tác trong ngành (cột "Tổng thời gian công tác trong ngành thuế")
            if (fromTaxYears.HasValue || toTaxYears.HasValue)
            {
                queryList = queryList.Where(p =>
                {
                    if (!p.TaxAuthorityStartDate.HasValue) return false;
                    DateTime start = p.TaxAuthorityStartDate.Value;
                    if (start > referenceDate) return false;

                    double taxYears = CalculateDurationInYears(start, referenceDate);

                    if (fromTaxYears.HasValue && taxYears < fromTaxYears.Value)
                        return false;

                    if (toTaxYears.HasValue && taxYears >= toTaxYears.Value)
                        return false;

                    return true;
                });
            }

            _filteredList = queryList.ToList();
            _currentPage = 1;
            ApplyPagination();
        }

        private void ApplyPagination()
        {
            int totalItems = _filteredList.Count;
            _totalPages = Math.Max(1, (int)Math.Ceiling((double)totalItems / PageSize));

            if (_currentPage > _totalPages) _currentPage = _totalPages;
            if (_currentPage < 1) _currentPage = 1;

            var pageItems = _filteredList
                .Skip((_currentPage - 1) * PageSize)
                .Take(PageSize)
                .ToList();

            dgPositionDuration.ItemsSource = pageItems;

            // Update footer
            if (totalItems == 0)
            {
                txtPagingInfo.Text = "Không có dữ liệu";
                txtPageInfo.Text = "0 / 0";
            }
            else
            {
                int startIndex = (_currentPage - 1) * PageSize;
                int from = startIndex + 1;
                int to = startIndex + pageItems.Count;
                txtPagingInfo.Text = $"Hiển thị {from} - {to} trên {totalItems} nhân sự";
                txtPageInfo.Text = $"{_currentPage} / {_totalPages}";
            }

            btnPrevPage.IsEnabled = _currentPage > 1;
            btnNextPage.IsEnabled = _currentPage < _totalPages;

            if (dgPositionDuration.Items.Count > 0)
            {
                dgPositionDuration.ScrollIntoView(dgPositionDuration.Items[0]);
            }
        }

        private void BtnPrevPage_Click(object sender, RoutedEventArgs e)
        {
            if (_currentPage > 1)
            {
                _currentPage--;
                ApplyPagination();
            }
        }

        private void BtnNextPage_Click(object sender, RoutedEventArgs e)
        {
            if (_currentPage < _totalPages)
            {
                _currentPage++;
                ApplyPagination();
            }
        }

        private void dg_LoadingRow(object sender, DataGridRowEventArgs e)
        {
            e.Row.Header = ((_currentPage - 1) * PageSize + e.Row.GetIndex() + 1).ToString();
        }

        private void btnPositionActionMenu_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.ContextMenu != null)
            {
                btn.ContextMenu.PlacementTarget = btn;
                btn.ContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom;
                btn.ContextMenu.IsOpen = true;
            }
        }

        private void btnViewDetail_Click(object sender, RoutedEventArgs e)
        {
            Personnel? p = null;
            int? id = null;

            if (sender is Button btn && btn.DataContext is Personnel gridP)
                id = gridP.Id;
            else if (sender is MenuItem mi && mi.Tag is int miId)
                id = miId;

            if (id.HasValue)
            {
                using var context = new AppDbContext();
                p = context.Personnel
                           .Include(x => x.SalaryRecords)
                           .Include(x => x.LeaveHistories)
                           .Include(x => x.EvaluationRecords)
                           .FirstOrDefault(x => x.Id == id.Value);
            }

            if (p != null && Application.Current.MainWindow is MainWindow mw)
                mw.NavigateToPersonnelDetail(p, 1);
        }

        private void btnExport_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.PositionDuration_Export, "Xuất báo cáo thời gian công tác ra file Excel")) return;

            try
            {
                var data = _filteredList;
                if (data == null || !data.Any())
                {
                    var warning = new WarningWindow("Không có dữ liệu để xuất!", "Thông báo");
                    if (Window.GetWindow(this) is Window parent) warning.Owner = parent;
                    warning.ShowDialog();
                    return;
                }

                DateTime referenceDate = dpCalculationDate.SelectedDate ?? DateTime.Now;
                SaveFileDialog saveFileDialog = new SaveFileDialog
                {
                    Filter = "Excel Files|*.xlsx",
                    FileName = $"ThoiGianGiuViTri_{referenceDate:yyyyMMdd}.xlsx"
                };

                if (saveFileDialog.ShowDialog() == true)
                {
                    using (var workbook = new XLWorkbook())
                    {
                        workbook.Style.Font.FontName = "Times New Roman";
                        var worksheet = workbook.Worksheets.Add("Thoi gian giu vi tri");

                        // Title
                        var titleRange = worksheet.Range("A1:H1");
                        titleRange.Merge();
                        titleRange.Value = "DANH SÁCH THỜI GIAN GIỮ VỊ TRÍ CÔNG TÁC";
                        titleRange.Style.Font.Bold = true;
                        titleRange.Style.Font.FontSize = 14;
                        titleRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        titleRange.Style.Font.FontColor = XLColor.DarkBlue;

                        // Subtitle with Reference Date
                        var subtitleRange = worksheet.Range("A2:H2");
                        subtitleRange.Merge();
                        subtitleRange.Value = $"(Tính đến ngày: {DatePickerHelper.FormatDateForDisplay(referenceDate)})";
                        subtitleRange.Style.Font.Italic = true;
                        subtitleRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                        // Add Filter Info if applied
                        double? fromPosYears = null;
                        if (txtFromPositionYears != null && double.TryParse(txtFromPositionYears.Text.Trim().Replace(",", "."), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double fromPVal))
                        {
                            fromPosYears = fromPVal;
                        }

                        double? toPosYears = null;
                        if (txtToPositionYears != null && double.TryParse(txtToPositionYears.Text.Trim().Replace(",", "."), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double toPVal))
                        {
                            toPosYears = toPVal;
                        }

                        double? fromTaxYears = null;
                        if (txtFromTaxYears != null && double.TryParse(txtFromTaxYears.Text.Trim().Replace(",", "."), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double fromTVal))
                        {
                            fromTaxYears = fromTVal;
                        }

                        double? toTaxYears = null;
                        if (txtToTaxYears != null && double.TryParse(txtToTaxYears.Text.Trim().Replace(",", "."), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double toTVal))
                        {
                            toTaxYears = toTVal;
                        }

                        List<string> filterParts = new List<string>();
                        if (fromPosYears.HasValue && toPosYears.HasValue)
                            filterParts.Add($"Thâm niên giữ vị trí từ {fromPosYears.Value} đến dưới {toPosYears.Value} năm");
                        else if (fromPosYears.HasValue)
                            filterParts.Add($"Thâm niên giữ vị trí từ {fromPosYears.Value} năm trở lên");
                        else if (toPosYears.HasValue)
                            filterParts.Add($"Thâm niên giữ vị trí dưới {toPosYears.Value} năm");

                        if (fromTaxYears.HasValue && toTaxYears.HasValue)
                            filterParts.Add($"Thời gian công tác trong ngành từ {fromTaxYears.Value} đến dưới {toTaxYears.Value} năm");
                        else if (fromTaxYears.HasValue)
                            filterParts.Add($"Thời gian công tác trong ngành từ {fromTaxYears.Value} năm trở lên");
                        else if (toTaxYears.HasValue)
                            filterParts.Add($"Thời gian công tác trong ngành dưới {toTaxYears.Value} năm");

                        string filterText = filterParts.Count > 0 ? $"({string.Join("; ", filterParts)})" : "";

                        if (!string.IsNullOrEmpty(filterText))
                        {
                            var filterRange = worksheet.Range("A3:H3");
                            filterRange.Merge();
                            filterRange.Value = filterText;
                            filterRange.Style.Font.Italic = true;
                            filterRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            filterRange.Style.Font.Bold = true;
                        }

                        // Headers
                        string[] headers = { "STT", "Họ và tên", "Bộ phận", "Ngày quyết định", "Thời gian giữ vị trí", "Tổng thời gian công tác trong ngành Thuế", "Thời gian còn lại đến khi nghỉ hưu", "Ghi chú" };
                        for (int i = 0; i < headers.Length; i++)
                        {
                            var cell = worksheet.Cell(4, i + 1);
                            cell.Value = headers[i];
                            cell.Style.Font.Bold = true;
                            cell.Style.Fill.BackgroundColor = XLColor.LightGray;
                            cell.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        }

                        // Data
                        int row = 5;
                        int stt = 1;

                        foreach (var item in data)
                        {
                            worksheet.Cell(row, 1).Value = stt++;
                            worksheet.Cell(row, 2).Value = item.FullName;
                            worksheet.Cell(row, 3).Value = item.Department;

                            string durationText = "";
                            if (item.PositionDecisionDate.HasValue)
                            {
                                worksheet.Cell(row, 4).Value = DatePickerHelper.FormatDateForDisplay(item.PositionDecisionDate.Value);

                                // Calculate duration
                                DateTime start = item.PositionDecisionDate.Value;
                                DateTime targetEnd = item.DisplayPositionCalculationDate < referenceDate ? item.DisplayPositionCalculationDate : referenceDate;
                                if (targetEnd >= start)
                                {
                                    int years = targetEnd.Year - start.Year;
                                    if (start.Date > targetEnd.AddYears(-years)) years--;

                                    DateTime tmpDate = start.AddYears(years);
                                    int months = 0;
                                    while (tmpDate.AddMonths(1) <= targetEnd)
                                    {
                                        months++;
                                        tmpDate = tmpDate.AddMonths(1);
                                    }
                                    durationText = $"{years} năm {months} tháng";
                                }
                                else
                                {
                                    durationText = "0 năm 0 tháng";
                                }
                            }
                            worksheet.Cell(row, 5).Value = durationText;

                            // Calculate Tax duration
                            string taxDurationText = "";
                            if (item.TaxAuthorityStartDate.HasValue)
                            {
                                DateTime start = item.TaxAuthorityStartDate.Value;
                                if (referenceDate >= start)
                                {
                                    int years = referenceDate.Year - start.Year;
                                    if (start.Date > referenceDate.AddYears(-years)) years--;

                                    DateTime tmpDate = start.AddYears(years);
                                    int months = 0;
                                    while (tmpDate.AddMonths(1) <= referenceDate)
                                    {
                                        months++;
                                        tmpDate = tmpDate.AddMonths(1);
                                    }
                                    taxDurationText = $"{years} năm {months} tháng";
                                }
                                else
                                {
                                    taxDurationText = "0 năm 0 tháng";
                                }
                            }
                            worksheet.Cell(row, 6).Value = taxDurationText;

                            // Calculate remaining duration
                            string remainingDurationText = "";
                            if (item.RetirementDate.HasValue)
                            {
                                DateTime end = item.RetirementDate.Value;
                                if (end >= referenceDate)
                                {
                                    int years = end.Year - referenceDate.Year;
                                    if (referenceDate.Date > end.AddYears(-years)) years--;

                                    DateTime tmpDate = referenceDate.AddYears(years);
                                    int months = 0;
                                    while (tmpDate.AddMonths(1) <= end)
                                    {
                                        months++;
                                        tmpDate = tmpDate.AddMonths(1);
                                    }
                                    remainingDurationText = $"{years} năm {months} tháng";
                                }
                                else
                                {
                                    remainingDurationText = "0 năm 0 tháng";
                                }
                            }
                            worksheet.Cell(row, 7).Value = remainingDurationText;

                            // Ghi chú - Theo dõi nghỉ thai sản (chưa đủ 36 tháng)
                            string ghiChu = "";
                            if (item.LeaveHistories != null)
                            {
                                var maternityLeave = item.LeaveHistories
                                    .Where(l => (l.LeaveType == "Thai sản" || l.LeaveType == "Nghỉ thai sản"))
                                    .OrderByDescending(l => l.StartDate)
                                    .FirstOrDefault();

                                if (maternityLeave != null)
                                {
                                    var endOf36Months = maternityLeave.StartDate.AddMonths(36);
                                    if (referenceDate < endOf36Months)
                                    {
                                        ghiChu = $"Chưa đủ 36 tháng ({DatePickerHelper.FormatDateForDisplay(maternityLeave.StartDate)}-{DatePickerHelper.FormatDateForDisplay(endOf36Months)})";
                                    }
                                }
                            }
                            worksheet.Cell(row, 8).Value = ghiChu;

                            for (int col = 1; col <= 8; col++)
                                worksheet.Cell(row, col).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;

                            row++;
                        }

                        worksheet.Columns().AdjustToContents();
                        workbook.SaveAs(saveFileDialog.FileName);

                        var successWindow = new SuccessWindow("Xuất Excel thành công!", "File đã được lưu tại:", saveFileDialog.FileName, true);
                        successWindow.Owner = Window.GetWindow(this);
                        successWindow.ShowDialog();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Có lỗi khi xuất Excel: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}
