using Microsoft.EntityFrameworkCore;
using System.Linq;
using System.Windows.Controls;
using System.Windows;
using TaxPersonnelManagement.Data;
using TaxPersonnelManagement.Models;
using Microsoft.Win32;
using ClosedXML.Excel;
using TaxPersonnelManagement.Services;
using TaxPersonnelManagement.Helpers;

namespace TaxPersonnelManagement.Views
{
    public partial class SalaryListView : UserControl
    {
        // Pagination
        private List<Personnel> _fullSalaryList = new List<Personnel>();
        private int _currentPage = 1;
        private const int PageSize = 20;
        private int _totalPages = 1;

        public SalaryListView()
        {
            InitializeComponent();
            this.Loaded += (s, e) => ApplyAuthorization();
            ApplyAuthorization();
            try
            {
                using (var context = new AppDbContext())
                {
                    SalaryHelper.SyncAllPersonnelSalaryIncreases(context);
                }
            }
            catch (Exception ex)
            {
                App.DebugLog("SalaryListView sync on init error: " + ex.Message);
            }
            LoadFilterOptions();
            LoadData();
        }

        private void ApplyAuthorization()
        {
            bool canUpdate = PermissionService.HasPermission(PermissionRegistry.Salary_Update);
            bool canExport = PermissionService.HasPermission(PermissionRegistry.Salary_Export);

            if (btnExport != null) btnExport.Visibility = canExport ? Visibility.Visible : Visibility.Collapsed;
            if (btnBatchDecision != null) btnBatchDecision.Visibility = canUpdate ? Visibility.Visible : Visibility.Collapsed;
            if (colSalaryAction != null) colSalaryAction.Visibility = canUpdate ? Visibility.Visible : Visibility.Collapsed;
        }

        private void AdminOnly_Loaded(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.HasPermission(PermissionRegistry.Salary_Update) && sender is FrameworkElement element)
            {
                element.Visibility = Visibility.Collapsed;
            }
        }

        public class FilterItem
        {
            public string Label { get; set; } = string.Empty;
            public int Value { get; set; }
            public FilterType Type { get; set; }
            public bool IsHeader { get; set; }

            public override string ToString() => Label;
        }

        public enum FilterType
        {
            None,
            Month,
            Quarter,
            HalfYear,
            Header
        }

        private bool _isInitializingFilter = false;

        private void LoadFilterOptions()
        {
            var periods = new List<FilterItem>();
            periods.Add(new FilterItem { Label = "Cả năm", Value = 0, Type = FilterType.None });

            periods.Add(new FilterItem { Label = "Theo Quý", IsHeader = true, Type = FilterType.Header });
            periods.Add(new FilterItem { Label = "Quý I (Tháng 1 - 3)", Value = 1, Type = FilterType.Quarter });
            periods.Add(new FilterItem { Label = "Quý II (Tháng 4 - 6)", Value = 2, Type = FilterType.Quarter });
            periods.Add(new FilterItem { Label = "Quý III (Tháng 7 - 9)", Value = 3, Type = FilterType.Quarter });
            periods.Add(new FilterItem { Label = "Quý IV (Tháng 10 - 12)", Value = 4, Type = FilterType.Quarter });

            periods.Add(new FilterItem { Label = "Theo Bán niên", IsHeader = true, Type = FilterType.Header });
            periods.Add(new FilterItem { Label = "6 tháng đầu năm", Value = 1, Type = FilterType.HalfYear });
            periods.Add(new FilterItem { Label = "6 tháng cuối năm", Value = 2, Type = FilterType.HalfYear });

            periods.Add(new FilterItem { Label = "Chi tiết theo Tháng", IsHeader = true, Type = FilterType.Header });
            for (int i = 1; i <= 12; i++)
            {
                periods.Add(new FilterItem { Label = $"Tháng {i}", Value = i, Type = FilterType.Month });
            }

            cbPeriod.ItemsSource = periods;
            cbPeriod.SelectedIndex = 0;

            var scopes = new List<FilterItem>
            {
                new FilterItem { Label = "Tất cả đối tượng nâng lương", Value = 0 },
                new FilterItem { Label = "Chưa vượt khung, chưa kịch khung", Value = 1 },
                new FilterItem { Label = "Đã vượt khung / kịch khung", Value = 2 }
            };
            cbSalaryScope.ItemsSource = scopes;
            cbSalaryScope.SelectedIndex = 0;

            UpdateYearFilterOptions();
        }

        private void UpdateYearFilterOptions()
        {
            try
            {
                using (var context = new AppDbContext())
                {
                    // Lấy động danh sách các năm thực tế có công chức đến hạn nâng lương trong CSDL
                    var distinctYears = context.Personnel
                        .Where(p => (string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác") && p.ExpectedSalaryIncreaseDate.HasValue)
                        .Select(p => p.ExpectedSalaryIncreaseDate!.Value.Year)
                        .Distinct()
                        .ToList();

                    int currentYear = DateTime.Now.Year;
                    if (!distinctYears.Contains(currentYear))
                    {
                        distinctYears.Add(currentYear);
                    }
                    distinctYears.Sort();

                    var years = new List<FilterItem>();
                    years.Add(new FilterItem { Label = "Tất cả các năm", Value = 0 });
                    foreach (var y in distinctYears)
                    {
                        years.Add(new FilterItem { Label = $"Năm {y}", Value = y });
                    }

                    int prevVal = (cbYear.SelectedItem as FilterItem)?.Value ?? 0;

                    _isInitializingFilter = true;
                    cbYear.ItemsSource = years;
                    if (prevVal > 0 && years.Any(i => i.Value == prevVal))
                    {
                        cbYear.SelectedItem = years.First(i => i.Value == prevVal);
                    }
                    else
                    {
                        cbYear.SelectedIndex = 0;
                    }
                    _isInitializingFilter = false;
                }
            }
            catch (Exception ex)
            {
                _isInitializingFilter = false;
                App.DebugLog("UpdateYearFilterOptions error: " + ex.Message);
            }
        }

        private void cbFilter_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_isInitializingFilter) return;
            LoadData();
        }

        private static bool IsAtMaxSalaryStep(string? currentStep)
        {
            if (string.IsNullOrWhiteSpace(currentStep) || !currentStep.Contains('/')) return false;
            var parts = currentStep.Split('/');
            return parts.Length == 2 &&
                   int.TryParse(parts[0].Trim(), out int cur) &&
                   int.TryParse(parts[1].Trim(), out int max) &&
                   max > 0 && cur >= max;
        }

        private void LoadData()
        {
            try
            {
                using (var context = new AppDbContext())
                {
                    var query = context.Personnel
                                       .AsNoTracking()
                                       .Include(p => p.SalaryRecords)
                                       .Where(p => string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác")
                                       .AsQueryable();

                    if (cbYear.SelectedItem is FilterItem selectedYear && selectedYear.Value > 0)
                    {
                        query = query.Where(p => p.ExpectedSalaryIncreaseDate.HasValue && p.ExpectedSalaryIncreaseDate.Value.Year == selectedYear.Value);
                    }

                    if (cbPeriod.SelectedItem is FilterItem selectedPeriod && selectedPeriod.Value > 0)
                    {
                        query = query.Where(p => p.ExpectedSalaryIncreaseDate.HasValue);

                        switch (selectedPeriod.Type)
                        {
                            case FilterType.Month:
                                query = query.Where(p => p.ExpectedSalaryIncreaseDate!.Value.Month == selectedPeriod.Value);
                                break;
                            case FilterType.Quarter:
                                int startMonth = (selectedPeriod.Value - 1) * 3 + 1;
                                int endMonth = startMonth + 2;
                                query = query.Where(p => p.ExpectedSalaryIncreaseDate!.Value.Month >= startMonth && p.ExpectedSalaryIncreaseDate!.Value.Month <= endMonth);
                                break;
                            case FilterType.HalfYear:
                                if (selectedPeriod.Value == 1)
                                    query = query.Where(p => p.ExpectedSalaryIncreaseDate!.Value.Month >= 1 && p.ExpectedSalaryIncreaseDate!.Value.Month <= 6);
                                else
                                    query = query.Where(p => p.ExpectedSalaryIncreaseDate!.Value.Month >= 7 && p.ExpectedSalaryIncreaseDate!.Value.Month <= 12);
                                break;
                        }
                    }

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

                    var filteredItems = query.AsEnumerable();

                    if (cbSalaryScope?.SelectedItem is FilterItem selectedScope && selectedScope.Value != 0)
                    {
                        if (selectedScope.Value == 1)
                        {
                            filteredItems = filteredItems.Where(p => p.ExceedFramePercent <= 0 && !IsAtMaxSalaryStep(p.CurrentSalaryStep));
                        }
                        else if (selectedScope.Value == 2)
                        {
                            filteredItems = filteredItems.Where(p => p.ExceedFramePercent > 0 || IsAtMaxSalaryStep(p.CurrentSalaryStep));
                        }
                    }

                    _fullSalaryList = filteredItems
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
                    _currentPage = 1;
                    ApplyPagination();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi tải dữ liệu: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ApplyPagination()
        {
            int totalItems = _fullSalaryList.Count;
            _totalPages = Math.Max(1, (int)Math.Ceiling((double)totalItems / PageSize));

            if (_currentPage > _totalPages) _currentPage = _totalPages;
            if (_currentPage < 1) _currentPage = 1;

            var pageItems = _fullSalaryList
                .Skip((_currentPage - 1) * PageSize)
                .Take(PageSize)
                .ToList();

            dgSalary.ItemsSource = pageItems;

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

            if (dgSalary.Items.Count > 0)
            {
                dgSalary.ScrollIntoView(dgSalary.Items[0]);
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

        private void dgSalary_LoadingRow(object sender, DataGridRowEventArgs e)
        {
            e.Row.Header = ((_currentPage - 1) * PageSize + e.Row.GetIndex() + 1).ToString();
        }

        /// <summary>
        /// Mở ContextMenu khi bấm nút ⋮ trong bảng lương.
        /// </summary>
        private void btnSalaryActionMenu_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.ContextMenu != null)
            {
                btn.ContextMenu.PlacementTarget = btn;
                btn.ContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom;
                btn.ContextMenu.IsOpen = true;
            }
        }

        private void btnEditSalary_Click(object sender, System.Windows.RoutedEventArgs e)
        {
            Personnel? p = null;

            if (sender is Button btn)
                p = btn.DataContext as Personnel;
            else if (sender is MenuItem mi)
            {
                // Tag là Id (int), tra cứu lại từ DB
                if (mi.Tag is int id)
                {
                    using var context = new AppDbContext();
                    p = context.Personnel
                        .AsNoTracking()
                        .Include(x => x.SalaryRecords)
                        .Include(x => x.LeaveHistories)
                        .Include(x => x.EvaluationRecords)
                        .Include(x => x.PersonnelDegrees)
                        .Include(x => x.WorkHistoryRecords)
                        .FirstOrDefault(x => x.Id == id);
                }
            }

            if (p != null && Application.Current.MainWindow is MainWindow mw)
                mw.NavigateToPersonnelDetail(p, 5);
        }

        /// <summary>
        /// Tạo tên file Excel động dựa trên bộ lọc Năm và Kỳ xem đang chọn.
        /// VD: DanhSachNangLuong_Nam2026_QuýI_20260314.xlsx
        /// Nếu không chọn bộ lọc: DanhSachNangLuong_20260314.xlsx
        /// </summary>
        private string GenerateExportFileName()
        {
            string yearPart = "";
            if (cbYear.SelectedItem is FilterItem yi && yi.Value > 0)
                yearPart = $"_Nam{yi.Value}";

            string periodPart = "";
            if (cbPeriod.SelectedItem is FilterItem pi && pi.Value > 0)
            {
                string label = pi.Label.Replace(" ", "").Replace("(", "").Replace(")", "").Replace("-", "");
                periodPart = $"_{label}";
            }

            return $"DanhSachNangLuong{yearPart}{periodPart}_{DateTime.Now:yyyyMMdd}.xlsx";
        }

        private void btnBatchDecision_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Salary_Update, "Nhập số quyết định nâng lương hàng loạt")) return;

            var dialog = new BatchSalaryDecisionDialog();
            if (Window.GetWindow(this) is Window parent)
            {
                dialog.Owner = parent;
            }

            if (dialog.ShowDialog() == true)
            {
                UpdateYearFilterOptions();
                LoadData();
            }
        }

        private void btnExport_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Salary_Export, "Xuất danh sách nâng lương ra Excel")) return;
            try
            {
                var data = _fullSalaryList;
                if (data == null || !data.Any())
                {
                    var warning = new WarningWindow("Không có dữ liệu để xuất!", "Thông báo");
                    if (Window.GetWindow(this) is Window parent) warning.Owner = parent;
                    warning.ShowDialog();
                    return;
                }

                SaveFileDialog saveFileDialog = new SaveFileDialog
                {
                    Filter = "Excel Files|*.xlsx",
                    FileName = GenerateExportFileName()
                };

                if (saveFileDialog.ShowDialog() == true)
                {
                    using (var workbook = new XLWorkbook())
                    {
                        workbook.Style.Font.FontName = "Times New Roman";
                        var worksheet = workbook.Worksheets.Add("Danh sách lương");

                        // 1. Tiêu đề file Excel - thay đổi theo bộ lọc năm/kỳ
                        string yearText = "Năm " + (cbYear.SelectedItem is FilterItem y ? y.Value.ToString() : DateTime.Now.Year.ToString());
                        if (cbYear.SelectedItem is FilterItem yi && yi.Value == 0) yearText = "";

                        string periodText = cbPeriod.SelectedItem?.ToString() ?? "";
                        bool isAllPeriod = (cbPeriod.SelectedItem is FilterItem pi && pi.Value == 0);

                        string title;
                        if (string.IsNullOrEmpty(yearText) && isAllPeriod)
                        {
                            title = "DANH SÁCH NÂNG LƯƠNG";
                        }
                        else if (isAllPeriod)
                        {
                            title = $"DANH SÁCH NHÂN SỰ ĐẾN HẠN NÂNG LƯƠNG - {yearText}".ToUpper();
                        }
                        else if (string.IsNullOrEmpty(yearText))
                        {
                            title = $"DANH SÁCH NHÂN SỰ ĐẾN HẠN NÂNG LƯƠNG ({periodText})".ToUpper();
                        }
                        else
                        {
                            title = $"DANH SÁCH NHÂN SỰ ĐẾN HẠN NÂNG LƯƠNG - {yearText} ({periodText})".ToUpper();
                        }

                        if (cbSalaryScope?.SelectedItem is FilterItem scopeFilter && scopeFilter.Value != 0)
                        {
                            title += $" - {scopeFilter.Label}".ToUpper();
                        }

                        var titleRange = worksheet.Range("A1:L1");
                        titleRange.Merge();
                        titleRange.Value = title;
                        titleRange.Style.Font.Bold = true;
                        titleRange.Style.Font.FontSize = 14;
                        titleRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        titleRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thick;
                        titleRange.Style.Border.OutsideBorderColor = XLColor.DarkGreen;
                        titleRange.Style.Font.FontColor = XLColor.DarkGreen;

                        // 2. Tiêu đề các cột
                        string[] headers = { "STT", "Họ và tên", "Ngày sinh", "Mã ngạch", "Bậc lương", "Hệ số lương", "% Vượt khung", "Thời điểm tính bậc lương lần sau", "Số QĐ đã nâng bậc", "Tháng", "Dự kiến lên lương", "Ghi chú" };

                        for (int i = 0; i < headers.Length; i++)
                        {
                            var cell = worksheet.Cell(3, i + 1);
                            cell.Value = headers[i];
                            cell.Style.Font.Bold = true;
                            cell.Style.Fill.BackgroundColor = XLColor.LightGray;
                            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                            cell.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                            cell.Style.Alignment.WrapText = true;
                        }

                        // Helper ghi một dòng dữ liệu nhân sự
                        void WritePersonnelRow(int r, int sttVal, Personnel item)
                        {
                            worksheet.Cell(r, 1).Value = sttVal;
                            worksheet.Cell(r, 2).Value = item.FullName;
                            worksheet.Cell(r, 3).Value = item.DateOfBirth.HasValue ? DatePickerHelper.FormatDateForDisplay(item.DateOfBirth.Value) : "";
                            worksheet.Cell(r, 4).Value = item.RankCode;
                            worksheet.Cell(r, 5).Value = item.CurrentSalaryStep;
                            worksheet.Cell(r, 6).Value = item.CurrentSalaryCoefficient;
                            worksheet.Cell(r, 7).Value = item.ExceedFramePercent > 0 ? $"{item.ExceedFramePercent}%" : "";

                            if (item.NextSalaryStepDate.HasValue)
                            {
                                var nextStepCell = worksheet.Cell(r, 8);
                                nextStepCell.Value = DatePickerHelper.FormatDateForDisplay(item.NextSalaryStepDate.Value);
                            }

                            worksheet.Cell(r, 9).Value = item.LatestSalaryDecisionNumber;

                            if (item.ExpectedSalaryIncreaseDate.HasValue)
                            {
                                int month = item.ExpectedSalaryIncreaseDate.Value.Month;
                                worksheet.Cell(r, 10).Value = month <= 2 ? month.ToString("00") : month.ToString();
                                var nextDateCell = worksheet.Cell(r, 11);
                                nextDateCell.Value = DatePickerHelper.FormatDateForDisplay(item.ExpectedSalaryIncreaseDate.Value);
                                nextDateCell.Style.Font.FontColor = XLColor.FromHtml("#1565C0"); // Professional Navy Blue
                                nextDateCell.Style.Font.Bold = true;
                            }

                            if (!string.IsNullOrEmpty(item.SalaryIncreaseDelayType) && item.SalaryIncreaseDelayType != "-- Không lùi --")
                            {
                                var noteCell = worksheet.Cell(r, 12);
                                noteCell.Value = item.SalaryIncreaseDelayType;
                                noteCell.Style.Font.Bold = true;
                                noteCell.Style.Font.FontColor = XLColor.FromHtml("#C62828"); // Prominent Dark Red
                                noteCell.Style.Fill.BackgroundColor = XLColor.FromHtml("#FFEBEE"); // Soft Red background
                            }
                            else
                            {
                                worksheet.Cell(r, 12).Value = "";
                            }

                            // Borders
                            for (int col = 1; col <= 12; col++)
                            {
                                worksheet.Cell(r, col).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                            }
                        }

                        // 3. Ghi dữ liệu từng dòng
                        int row = 4;

                        if (isAllPeriod)
                        {
                            // Trường hợp 1: Chọn "Tất cả" hoặc "Cả năm" -> Giữ nguyên danh sách 1 bảng phẳng liền mạch
                            int stt = 1;
                            foreach (var item in data)
                            {
                                WritePersonnelRow(row, stt++, item);
                                row++;
                            }
                        }
                        else
                        {
                            // Trường hợp 2: Chọn tiêu chí khác ngoài "Cả năm" (Quý, Bán niên, Tháng)
                            // Chia dữ liệu thành 2 phần:
                            // A. Nâng bậc lương thường xuyên (% Vượt khung <= 0)
                            // B. Nâng phụ cấp thâm niên vượt khung (% Vượt khung > 0)

                            // Hàng tiêu đề Phần A
                            worksheet.Cell(row, 1).Value = "A";
                            worksheet.Cell(row, 1).Style.Font.Bold = true;
                            worksheet.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            worksheet.Cell(row, 2).Value = "NÂNG BẬC LƯƠNG THƯỜNG XUYÊN";
                            worksheet.Cell(row, 2).Style.Font.Bold = true;
                            worksheet.Cell(row, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                            for (int col = 1; col <= 12; col++)
                            {
                                worksheet.Cell(row, col).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                            }
                            row++;

                            var regularList = data.Where(p => p.ExceedFramePercent <= 0).ToList();
                            int sttA = 1;
                            foreach (var item in regularList)
                            {
                                WritePersonnelRow(row, sttA++, item);
                                row++;
                            }

                            // Hàng tiêu đề Phần B
                            worksheet.Cell(row, 1).Value = "B";
                            worksheet.Cell(row, 1).Style.Font.Bold = true;
                            worksheet.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            worksheet.Cell(row, 2).Value = "NÂNG PHỤ CẤP THÂM NIÊN VƯỢT KHUNG";
                            worksheet.Cell(row, 2).Style.Font.Bold = true;
                            worksheet.Cell(row, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                            for (int col = 1; col <= 12; col++)
                            {
                                worksheet.Cell(row, col).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                            }
                            row++;

                            var exceedList = data.Where(p => p.ExceedFramePercent > 0).ToList();
                            int sttB = 1;
                            foreach (var item in exceedList)
                            {
                                WritePersonnelRow(row, sttB++, item);
                                row++;
                            }
                        }

                        // 4. Định dạng: Tự động điều chỉnh độ rộng cột, căn giữa dữ liệu
                        if (row > 4)
                        {
                            worksheet.Columns().AdjustToContents();
                            worksheet.Column(8).Width = 20;
                            worksheet.Column(11).Width = 20;

                            // Alignment: Center all data cells by default, except Name (Col 2)
                            var dataRange = worksheet.Range(4, 1, row - 1, 12);
                            dataRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                            // Left align Names and section titles
                            var nameRange = worksheet.Range(4, 2, row - 1, 2);
                            nameRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                        }

                        workbook.SaveAs(saveFileDialog.FileName);
                        var success = new SuccessWindow("Xuất danh sách lương thành công!", null, saveFileDialog.FileName, true);
                        if (Window.GetWindow(this) is Window parent) success.Owner = parent;
                        success.ShowDialog();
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
