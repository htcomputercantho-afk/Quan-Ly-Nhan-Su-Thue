using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using ClosedXML.Excel;
using TaxPersonnelManagement.Services;
using Microsoft.EntityFrameworkCore;
using TaxPersonnelManagement.Data;
using TaxPersonnelManagement.Models;

namespace TaxPersonnelManagement.Views
{
    /// <summary>
    /// ViewModel trung gian để bổ sung các thuộc tính tính toán hiển thị trên DataGrid.
    /// </summary>
    public class RotationRowViewModel
    {
        private RotationRecord _record;

        public RotationRowViewModel(RotationRecord record)
        {
            _record = record;
        }

        // --- Chuyển tiếp các thuộc tính từ RotationRecord ---
        public int Id => _record.Id;
        public int STT { get => _record.STT; set => _record.STT = value; }
        public int PersonnelId => _record.PersonnelId;
        public Personnel? Personnel => _record.Personnel;
        public string? FromDepartment => _record.FromDepartment;
        public string? ToDepartment => _record.ToDepartment;
        public string RotationType => _record.RotationType;
        public string PlanType => _record.PlanType;
        public bool IsCompleted => _record.IsCompleted;
        public string? DecisionNumber => _record.DecisionNumber;
        public DateTime? DecisionDate => _record.DecisionDate;
        public DateTime? EffectiveDate => _record.EffectiveDate;
        public string? Note => _record.Note;

        // Initials cho Avatar
        public string Initials
        {
            get
            {
                var name = System.Text.RegularExpressions.Regex.Replace(Personnel?.FullName ?? "", @"\(.*?\)", "").Trim();
                if (string.IsNullOrEmpty(name)) return "CB";
                var parts = name.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length == 1) return parts[0].Substring(0, Math.Min(2, parts[0].Length)).ToUpper();
                return (parts[0][0].ToString() + parts[^1][0].ToString()).ToUpper();
            }
        }

        // Ảnh đại diện
        public string? AvatarBase64 => Personnel?.AvatarBase64;
        public bool HasAvatar => !string.IsNullOrWhiteSpace(Personnel?.AvatarBase64);

        // Màu nền Avatar phong phú, hiện đại
        public string AvatarBgColor
        {
            get
            {
                var colors = new[] { "#1D4ED8", "#7C3AED", "#0F766E", "#D97706", "#DC2626", "#0369A1", "#4338CA", "#047857" };
                int hash = Math.Abs((Personnel?.FullName ?? "CB").GetHashCode());
                return colors[hash % colors.Length];
            }
        }

        // Huy hiệu giới tính
        public string GenderBadgeBg => Personnel?.Gender == "Nữ" ? "#FDF2F8" : "#EFF6FF";
        public string GenderBadgeFg => Personnel?.Gender == "Nữ" ? "#BE185D" : "#1D4ED8";
        public string GenderBadgeBorder => Personnel?.Gender == "Nữ" ? "#FCE7F3" : "#BFDBFE";
        public string GenderText => string.IsNullOrWhiteSpace(Personnel?.Gender) ? "-" : Personnel.Gender;

        // Trạng thái đã thực hiện / chưa thực hiện
        public string StatusText => IsCompleted ? "Đã thực hiện" : "Chưa thực hiện";
        public string StatusBg => IsCompleted ? "#ECFDF5" : "#FFFBEB";
        public string StatusFg => IsCompleted ? "#047857" : "#B45309";
        public string StatusBorder => IsCompleted ? "#A7F3D0" : "#FDE68A";
        public string StatusIcon => IsCompleted ? "CheckCircle" : "ClockOutline";

        // Chuỗi hiển thị an toàn
        public string DisplayCCCD => string.IsNullOrWhiteSpace(Personnel?.IdentityCardNumber) ? "-" : Personnel.IdentityCardNumber;
        public string DisplayPhone => string.IsNullOrWhiteSpace(Personnel?.PhoneNumber) ? "-" : Personnel.PhoneNumber;
        public string DisplayEmail => string.IsNullOrWhiteSpace(Personnel?.Email) ? "-" : Personnel.Email;
        public string DisplayFromDepartment => !string.IsNullOrWhiteSpace(FromDepartment) ? FromDepartment : (Personnel?.Department ?? "-");
        public string DisplayToDepartment => string.IsNullOrWhiteSpace(ToDepartment) ? "-" : ToDepartment;
        public string DisplayDecisionNumber => string.IsNullOrWhiteSpace(DecisionNumber) ? "-" : DecisionNumber;
        public string DisplayDecisionDate => DecisionDate.HasValue ? DecisionDate.Value.ToString("dd/MM/yyyy") : "-";
        public string DisplayBirthDate => Personnel?.DateOfBirth.HasValue == true ? Personnel.DateOfBirth.Value.ToString("dd/MM/yyyy") : "-";
        public string DisplayStaffId => string.IsNullOrWhiteSpace(Personnel?.StaffId) ? (string.IsNullOrWhiteSpace(Personnel?.IdentityCardNumber) ? "CB" + Id : Personnel.IdentityCardNumber) : Personnel.StaffId;
        public string DisplayPosition => string.IsNullOrWhiteSpace(Personnel?.Position) ? "Công chức" : Personnel.Position;
        public bool HasPositionDuration => Personnel?.PositionDecisionDate.HasValue == true;
        public string DisplayPositionDuration
        {
            get
            {
                if (Personnel?.PositionDecisionDate == null) return "-";
                DateTime start = Personnel.PositionDecisionDate.Value;
                DateTime referenceDate = DateTime.Now;
                DateTime targetEnd = Personnel.DisplayPositionCalculationDate < referenceDate
                    ? Personnel.DisplayPositionCalculationDate
                    : referenceDate;

                if (targetEnd < start) return "0 năm 0 tháng";

                int years = targetEnd.Year - start.Year;
                if (start.Date > targetEnd.AddYears(-years)) years--;

                DateTime tmpDate = start.AddYears(years);
                int months = 0;
                while (tmpDate.AddMonths(1) <= targetEnd)
                {
                    months++;
                    tmpDate = tmpDate.AddMonths(1);
                }
                return $"{years} năm {months} tháng";
            }
        }
        public string DisplayDecisionSummary
        {
            get
            {
                if (!IsCompleted) return "Chưa có quyết định";
                if (!string.IsNullOrWhiteSpace(DecisionNumber) && DecisionDate.HasValue)
                    return $"QĐ: {DecisionNumber} ({DecisionDate.Value:dd/MM/yyyy})";
                if (!string.IsNullOrWhiteSpace(DecisionNumber))
                    return $"QĐ: {DecisionNumber}";
                if (DecisionDate.HasValue)
                    return $"Ngày QĐ: {DecisionDate.Value:dd/MM/yyyy}";
                return "Đã thực hiện";
            }
        }

        // Tham chiếu về bản ghi gốc để dùng khi mở dialog chỉnh sửa
        public RotationRecord Source => _record;
    }

    public partial class RotationManagementView : Page
    {
        // Danh sách gốc (chưa lọc)
        private List<RotationRowViewModel> _allInPlan = new();
        private List<RotationRowViewModel> _allOutPlan = new();

        // Danh sách bộ phận để hiển thị trên combobox lọc
        private List<string> _departments = new();

        private bool _isFilterChanging = true;
        private bool _isLoaded = false;

        public RotationManagementView()
        {
            _isFilterChanging = true;
            InitializeComponent();
            _isFilterChanging = false;
            _isLoaded = true;
            Loaded += (s, e) => LoadData();
        }

        // ============================================================
        // Thuật toán sắp xếp danh sách cán bộ luân chuyển/điều động:
        // - Các bản ghi có QĐ: xếp theo Ngày ra QĐ sớm nhất & Số QĐ nhỏ nhất
        // - Sau đó mới đến các bản ghi chưa có QĐ xếp theo Tên (A-Z) tiếng Việt
        // ============================================================
        private static bool HasDecision(RotationRowViewModel r)
        {
            return r.DecisionDate.HasValue || !string.IsNullOrWhiteSpace(r.DecisionNumber);
        }

        private static int ExtractDecisionNumber(string? decisionNumber)
        {
            if (string.IsNullOrWhiteSpace(decisionNumber)) return int.MaxValue;
            var match = System.Text.RegularExpressions.Regex.Match(decisionNumber, @"\d+");
            if (match.Success && int.TryParse(match.Value, out int num))
                return num;
            return int.MaxValue;
        }

        private static string GetVietnameseNameSortKey(string? fullName)
        {
            if (string.IsNullOrWhiteSpace(fullName)) return "";
            var parts = fullName.Trim().Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 1) return parts[0].ToLower();
            string firstName = parts[^1].ToLower();
            string middleAndLast = string.Join(" ", parts.Take(parts.Length - 1)).ToLower();
            return firstName + " " + middleAndLast;
        }

        private static IEnumerable<RotationRowViewModel> ApplySorting(IEnumerable<RotationRowViewModel> source)
        {
            var culture = new System.Globalization.CultureInfo("vi-VN");
            return source
                // 1. Bản ghi có quyết định lên trước (0), chưa có quyết định xuống sau (1)
                .OrderBy(r => HasDecision(r) ? 0 : 1)
                // 2. Nhóm theo năm ra QĐ (nếu có)
                .ThenBy(r => r.DecisionDate.HasValue ? r.DecisionDate.Value.Year : (r.EffectiveDate.HasValue ? r.EffectiveDate.Value.Year : 9999))
                // 3. Ngày ra QĐ sớm nhất lên đầu tiên
                .ThenBy(r => r.DecisionDate ?? DateTime.MaxValue)
                // 4. Số QĐ nhỏ nhất lên đầu tiên
                .ThenBy(r => ExtractDecisionNumber(r.DecisionNumber))
                .ThenBy(r => r.DecisionNumber ?? "", StringComparer.Create(culture, true))
                // 5. Thứ tự theo họ và tên (ưu tiên Tên chính theo chuẩn tiếng Việt, ví dụ: "Nguyễn Văn Thành" -> xếp theo "Thành")
                .ThenBy(r => GetVietnameseNameSortKey(r.Personnel?.FullName), StringComparer.Create(culture, true));
        }

        // ============================================================
        // Tải dữ liệu từ cơ sở dữ liệu
        // ============================================================
        public void LoadData()
        {
            try
            {
                using var db = new AppDbContext();

                // Tải tất cả bản ghi luân chuyển điều động, kèm thông tin cán bộ
                var records = db.RotationRecords
                    .AsNoTracking()
                    .Include(r => r.Personnel)
                    .ToList();

                // Phân chia theo kế hoạch và sắp xếp chuẩn
                var inPlan = records.Where(r => r.PlanType == "Trong kế hoạch").ToList();
                var outPlan = records.Where(r => r.PlanType == "Ngoài kế hoạch").ToList();

                _allInPlan = ApplySorting(inPlan.Select(r => new RotationRowViewModel(r))).ToList();
                _allOutPlan = ApplySorting(outPlan.Select(r => new RotationRowViewModel(r))).ToList();

                // Gán STT
                for (int i = 0; i < _allInPlan.Count; i++) _allInPlan[i].STT = i + 1;
                for (int i = 0; i < _allOutPlan.Count; i++) _allOutPlan[i].STT = i + 1;

                // Tải danh sách bộ phận để lọc
                _departments = db.Departments
                    .OrderBy(d => d.Name)
                    .Select(d => d.Name)
                    .ToList();

                LoadDepartmentFilters();
                LoadYearFilters();
                ApplyFilters();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi tải dữ liệu: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void LoadDepartmentFilters()
        {
            if (cmbFilterDeptInPlan == null || cmbFilterDeptOutPlan == null) return;
            _isFilterChanging = true;

            // Ghi nhớ lựa chọn hiện tại để khôi phục sau khi nạp lại dữ liệu
            string prevDept = GetSelectedComboText(cmbFilterDeptInPlan);

            // Cập nhật combobox lọc bộ phận cho tab "Trong kế hoạch"
            cmbFilterDeptInPlan.Items.Clear();
            cmbFilterDeptInPlan.Items.Add(new ComboBoxItem { Content = "Tất cả bộ phận" });
            foreach (var d in _departments)
                cmbFilterDeptInPlan.Items.Add(new ComboBoxItem { Content = d });

            // Cập nhật combobox lọc bộ phận cho tab "Ngoài kế hoạch"
            cmbFilterDeptOutPlan.Items.Clear();
            cmbFilterDeptOutPlan.Items.Add(new ComboBoxItem { Content = "Tất cả bộ phận" });
            foreach (var d in _departments)
                cmbFilterDeptOutPlan.Items.Add(new ComboBoxItem { Content = d });

            string target = string.IsNullOrEmpty(prevDept) ? "Tất cả bộ phận" : prevDept;
            SelectComboItemByText(cmbFilterDeptInPlan, target);
            SelectComboItemByText(cmbFilterDeptOutPlan, target);

            _isFilterChanging = false;
        }

        /// <summary>Chọn mục theo nội dung; nếu không tìm thấy thì chọn mục đầu tiên.</summary>
        private void SelectComboItemByText(ComboBox? combo, string text)
        {
            if (combo == null) return;
            for (int i = 0; i < combo.Items.Count; i++)
            {
                if (combo.Items[i] is ComboBoxItem item && item.Content?.ToString() == text)
                {
                    combo.SelectedIndex = i;
                    return;
                }
            }
            combo.SelectedIndex = 0;
        }

        private void LoadYearFilters()
        {
            if (cmbFilterYearInPlan == null || cmbFilterYearOutPlan == null) return;
            _isFilterChanging = true;

            // Ghi nhớ năm đang lọc (mặc định năm hiện tại khi mở app lần đầu)
            string prevYear = GetSelectedComboText(cmbFilterYearInPlan);
            if (string.IsNullOrEmpty(prevYear))
            {
                prevYear = DateTime.Now.Year.ToString();
            }

            int currentYear = DateTime.Now.Year;
            var years = new HashSet<int> { currentYear, currentYear + 1, currentYear - 1, currentYear - 2 };
            foreach (var r in _allInPlan.Concat(_allOutPlan))
            {
                if (r.DecisionDate.HasValue) years.Add(r.DecisionDate.Value.Year);
                if (r.EffectiveDate.HasValue) years.Add(r.EffectiveDate.Value.Year);
            }
            var sortedYears = years.OrderByDescending(y => y).ToList();

            cmbFilterYearInPlan.Items.Clear();
            cmbFilterYearInPlan.Items.Add(new ComboBoxItem { Content = "Tất cả" });
            foreach (var y in sortedYears)
                cmbFilterYearInPlan.Items.Add(new ComboBoxItem { Content = y.ToString() });

            cmbFilterYearOutPlan.Items.Clear();
            cmbFilterYearOutPlan.Items.Add(new ComboBoxItem { Content = "Tất cả" });
            foreach (var y in sortedYears)
                cmbFilterYearOutPlan.Items.Add(new ComboBoxItem { Content = y.ToString() });

            SelectYearInCombo(cmbFilterYearInPlan, prevYear);
            SelectYearInCombo(cmbFilterYearOutPlan, prevYear);

            _isFilterChanging = false;
        }

        private void SelectYearInCombo(ComboBox? combo, string year)
        {
            if (combo == null) return;
            for (int i = 0; i < combo.Items.Count; i++)
            {
                if (combo.Items[i] is ComboBoxItem item && item.Content?.ToString() == year)
                {
                    combo.SelectedIndex = i;
                    return;
                }
            }

            // Nếu không tìm thấy năm mong muốn, thử tìm năm hiện tại
            string curYearStr = DateTime.Now.Year.ToString();
            for (int i = 0; i < combo.Items.Count; i++)
            {
                if (combo.Items[i] is ComboBoxItem item && item.Content?.ToString() == curYearStr)
                {
                    combo.SelectedIndex = i;
                    return;
                }
            }

            combo.SelectedIndex = 0;
        }

        // ============================================================
        // Áp dụng bộ lọc & tìm kiếm
        // ============================================================
        private void ApplyFilters()
        {
            if (!_isLoaded || dgInPlan == null || dgOutPlan == null) return;

            // --- Tab Trong kế hoạch ---
            var inPlanFiltered = (_allInPlan ?? new List<RotationRowViewModel>()).AsEnumerable();

            string deptInPlan = GetSelectedComboText(cmbFilterDeptInPlan);
            if (deptInPlan != "Tất cả bộ phận" && deptInPlan != "Tất cả" && !string.IsNullOrEmpty(deptInPlan))
                inPlanFiltered = inPlanFiltered.Where(r => r.FromDepartment == deptInPlan || r.ToDepartment == deptInPlan);

            string yearInPlan = GetSelectedComboText(cmbFilterYearInPlan);
            if (yearInPlan != "Tất cả" && int.TryParse(yearInPlan, out int yIn))
                inPlanFiltered = inPlanFiltered.Where(r =>
                    (r.DecisionDate.HasValue && r.DecisionDate.Value.Year == yIn) ||
                    (r.EffectiveDate.HasValue && r.EffectiveDate.Value.Year == yIn) ||
                    (!r.DecisionDate.HasValue && !r.EffectiveDate.HasValue && yIn == DateTime.Now.Year));

            string statusInPlan = GetSelectedComboText(cmbFilterStatusInPlan);
            if (statusInPlan == "Đã thực hiện")
                inPlanFiltered = inPlanFiltered.Where(r => r.IsCompleted);
            else if (statusInPlan == "Chưa thực hiện")
                inPlanFiltered = inPlanFiltered.Where(r => !r.IsCompleted);

            if (chkCompletedInPlan?.IsChecked == true)
                inPlanFiltered = inPlanFiltered.Where(r => r.IsCompleted);

            string searchInPlan = txtSearchInPlan?.Text?.Trim().ToLower() ?? "";
            if (!string.IsNullOrEmpty(searchInPlan))
                inPlanFiltered = inPlanFiltered.Where(r =>
                    (r.Personnel?.FullName?.ToLower().Contains(searchInPlan) ?? false) ||
                    (r.Personnel?.IdentityCardNumber?.ToLower().Contains(searchInPlan) ?? false) ||
                    (r.FromDepartment?.ToLower().Contains(searchInPlan) ?? false) ||
                    (r.ToDepartment?.ToLower().Contains(searchInPlan) ?? false) ||
                    (r.DecisionNumber?.ToLower().Contains(searchInPlan) ?? false) ||
                    (r.Personnel?.PhoneNumber?.ToLower().Contains(searchInPlan) ?? false));

            var inList = ApplySorting(inPlanFiltered).ToList();
            for (int i = 0; i < inList.Count; i++) inList[i].STT = i + 1;
            dgInPlan.ItemsSource = inList;

            // --- Tab Ngoài kế hoạch ---
            var outPlanFiltered = (_allOutPlan ?? new List<RotationRowViewModel>()).AsEnumerable();

            string deptOutPlan = GetSelectedComboText(cmbFilterDeptOutPlan);
            if (deptOutPlan != "Tất cả bộ phận" && deptOutPlan != "Tất cả" && !string.IsNullOrEmpty(deptOutPlan))
                outPlanFiltered = outPlanFiltered.Where(r => r.FromDepartment == deptOutPlan || r.ToDepartment == deptOutPlan);

            string yearOutPlan = GetSelectedComboText(cmbFilterYearOutPlan);
            if (yearOutPlan != "Tất cả" && int.TryParse(yearOutPlan, out int yOut))
                outPlanFiltered = outPlanFiltered.Where(r =>
                    (r.DecisionDate.HasValue && r.DecisionDate.Value.Year == yOut) ||
                    (r.EffectiveDate.HasValue && r.EffectiveDate.Value.Year == yOut) ||
                    (!r.DecisionDate.HasValue && !r.EffectiveDate.HasValue && yOut == DateTime.Now.Year));

            string statusOutPlan = GetSelectedComboText(cmbFilterStatusOutPlan);
            if (statusOutPlan == "Đã thực hiện")
                outPlanFiltered = outPlanFiltered.Where(r => r.IsCompleted);
            else if (statusOutPlan == "Chưa thực hiện")
                outPlanFiltered = outPlanFiltered.Where(r => !r.IsCompleted);

            if (chkCompletedOutPlan?.IsChecked == true)
                outPlanFiltered = outPlanFiltered.Where(r => r.IsCompleted);

            string searchOutPlan = txtSearchOutPlan?.Text?.Trim().ToLower() ?? "";
            if (!string.IsNullOrEmpty(searchOutPlan))
                outPlanFiltered = outPlanFiltered.Where(r =>
                    (r.Personnel?.FullName?.ToLower().Contains(searchOutPlan) ?? false) ||
                    (r.Personnel?.IdentityCardNumber?.ToLower().Contains(searchOutPlan) ?? false) ||
                    (r.FromDepartment?.ToLower().Contains(searchOutPlan) ?? false) ||
                    (r.ToDepartment?.ToLower().Contains(searchOutPlan) ?? false) ||
                    (r.DecisionNumber?.ToLower().Contains(searchOutPlan) ?? false) ||
                    (r.Personnel?.PhoneNumber?.ToLower().Contains(searchOutPlan) ?? false));

            var outList = ApplySorting(outPlanFiltered).ToList();
            for (int i = 0; i < outList.Count; i++) outList[i].STT = i + 1;
            dgOutPlan.ItemsSource = outList;

            // Cập nhật động 5 thẻ KPI và badge số lượng theo kết quả lọc thực tế
            UpdateKpiCounts(inList, outList);
        }

        private string GetSelectedComboText(ComboBox? combo)
        {
            if (combo == null) return "";
            if (combo.SelectedItem is ComboBoxItem item)
                return item.Content?.ToString() ?? "";
            return combo.Text ?? "";
        }

        private void UpdateKpiCounts(List<RotationRowViewModel> inList, List<RotationRowViewModel> outList)
        {
            int inPlanCount = inList.Count;
            int outPlanCount = outList.Count;
            int total = inPlanCount + outPlanCount;
            int completedCount = inList.Count(r => r.IsCompleted) + outList.Count(r => r.IsCompleted);
            int pendingCount = inList.Count(r => !r.IsCompleted) + outList.Count(r => !r.IsCompleted);

            double inPlanPct = total > 0 ? (double)inPlanCount / total * 100 : 0;
            double outPlanPct = total > 0 ? (double)outPlanCount / total * 100 : 0;
            double completedPct = total > 0 ? (double)completedCount / total * 100 : 0;
            double pendingPct = total > 0 ? (double)pendingCount / total * 100 : 0;

            if (txtTotalKPICount != null) txtTotalKPICount.Text = total.ToString();
            if (txtInPlanKPICount != null) txtInPlanKPICount.Text = $"{inPlanCount} ({inPlanPct:0.#}%)";
            if (txtOutPlanKPICount != null) txtOutPlanKPICount.Text = $"{outPlanCount} ({outPlanPct:0.#}%)";
            if (txtCompletedKPICount != null) txtCompletedKPICount.Text = $"{completedCount} ({completedPct:0.#}%)";
            if (txtPendingKPICount != null) txtPendingKPICount.Text = $"{pendingCount} ({pendingPct:0.#}%)";

            if (badgeInPlan != null) badgeInPlan.Text = inPlanCount.ToString();
            if (badgeOutPlan != null) badgeOutPlan.Text = outPlanCount.ToString();

            if (txtTotalCount != null)
            {
                int grandTotal = (_allInPlan?.Count ?? 0) + (_allOutPlan?.Count ?? 0);
                if (total == grandTotal)
                    txtTotalCount.Text = $"Theo dõi và quản lý tổng cộng {total} cán bộ luân chuyển, điều động";
                else
                    txtTotalCount.Text = $"Hiển thị {total} / {grandTotal} cán bộ luân chuyển, điều động (theo bộ lọc)";
            }
        }

        // ============================================================
        // Sự kiện KPI Cards & Lọc
        // ============================================================
        private void CardTotal_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            ResetFilters();
        }

        private void CardInPlan_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (tabMain != null && tabInPlan != null)
                tabMain.SelectedItem = tabInPlan;
        }

        private void CardOutPlan_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (tabMain != null && tabOutPlan != null)
                tabMain.SelectedItem = tabOutPlan;
        }

        private void CardCompleted_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            _isFilterChanging = true;
            if (cmbFilterStatusInPlan != null) cmbFilterStatusInPlan.SelectedIndex = 2; // "Đã thực hiện"
            if (cmbFilterStatusOutPlan != null) cmbFilterStatusOutPlan.SelectedIndex = 2;
            _isFilterChanging = false;
            ApplyFilters();
        }

        private void CardPending_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            _isFilterChanging = true;
            if (cmbFilterStatusInPlan != null) cmbFilterStatusInPlan.SelectedIndex = 1; // "Chưa thực hiện"
            if (cmbFilterStatusOutPlan != null) cmbFilterStatusOutPlan.SelectedIndex = 1;
            _isFilterChanging = false;
            ApplyFilters();
        }

        private void BtnResetFilter_Click(object sender, RoutedEventArgs e)
        {
            ResetFilters();
        }

        private void ResetFilters()
        {
            _isFilterChanging = true;
            if (txtSearchInPlan != null) txtSearchInPlan.Text = "";
            if (txtSearchOutPlan != null) txtSearchOutPlan.Text = "";
            if (cmbFilterDeptInPlan != null) cmbFilterDeptInPlan.SelectedIndex = 0;
            if (cmbFilterDeptOutPlan != null) cmbFilterDeptOutPlan.SelectedIndex = 0;
            if (cmbFilterStatusInPlan != null) cmbFilterStatusInPlan.SelectedIndex = 0;
            if (cmbFilterStatusOutPlan != null) cmbFilterStatusOutPlan.SelectedIndex = 0;
            SelectYearInCombo(cmbFilterYearInPlan, "Tất cả");
            SelectYearInCombo(cmbFilterYearOutPlan, "Tất cả");
            if (chkCompletedInPlan != null) chkCompletedInPlan.IsChecked = false;
            if (chkCompletedOutPlan != null) chkCompletedOutPlan.IsChecked = false;
            _isFilterChanging = false;
            ApplyFilters();
        }

        // ============================================================
        // Sự kiện UI
        // ============================================================
        private void TxtSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (!_isLoaded || _isFilterChanging) return;
            _isFilterChanging = true;
            if (sender == txtSearchInPlan && txtSearchOutPlan != null)
                txtSearchOutPlan.Text = txtSearchInPlan.Text;
            else if (sender == txtSearchOutPlan && txtSearchInPlan != null)
                txtSearchInPlan.Text = txtSearchOutPlan.Text;
            _isFilterChanging = false;
            ApplyFilters();
        }

        private void FilterChanged(object sender, SelectionChangedEventArgs e)
        {
            if (!_isLoaded || _isFilterChanging) return;
            _isFilterChanging = true;
            if (sender == cmbFilterDeptInPlan && cmbFilterDeptOutPlan != null)
                cmbFilterDeptOutPlan.SelectedIndex = cmbFilterDeptInPlan.SelectedIndex;
            else if (sender == cmbFilterDeptOutPlan && cmbFilterDeptInPlan != null)
                cmbFilterDeptInPlan.SelectedIndex = cmbFilterDeptOutPlan.SelectedIndex;
            else if (sender == cmbFilterYearInPlan && cmbFilterYearOutPlan != null)
                cmbFilterYearOutPlan.SelectedIndex = cmbFilterYearInPlan.SelectedIndex;
            else if (sender == cmbFilterYearOutPlan && cmbFilterYearInPlan != null)
                cmbFilterYearInPlan.SelectedIndex = cmbFilterYearOutPlan.SelectedIndex;
            else if (sender == cmbFilterStatusInPlan && cmbFilterStatusOutPlan != null)
                cmbFilterStatusOutPlan.SelectedIndex = cmbFilterStatusInPlan.SelectedIndex;
            else if (sender == cmbFilterStatusOutPlan && cmbFilterStatusInPlan != null)
                cmbFilterStatusInPlan.SelectedIndex = cmbFilterStatusOutPlan.SelectedIndex;
            _isFilterChanging = false;
            ApplyFilters();
        }

        private void ChkCompleted_Changed(object sender, RoutedEventArgs e)
        {
            if (!_isLoaded || _isFilterChanging) return;
            _isFilterChanging = true;
            if (sender == chkCompletedInPlan && chkCompletedOutPlan != null)
                chkCompletedOutPlan.IsChecked = chkCompletedInPlan.IsChecked;
            else if (sender == chkCompletedOutPlan && chkCompletedInPlan != null)
                chkCompletedInPlan.IsChecked = chkCompletedOutPlan.IsChecked;
            _isFilterChanging = false;
            ApplyFilters();
        }

        private void BtnRefresh_Click(object sender, RoutedEventArgs e)
        {
            LoadData();
        }

        /// <summary>Mở dialog thêm mới bản ghi luân chuyển/điều động</summary>
        private void BtnAddRotation_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Rotation_Manage, "Thêm mới luân chuyển điều động")) return;
            // Xác định loại kế hoạch theo tab đang chọn hoặc nút click
            string defaultPlanType = (sender == btnAddRotationOutPlan || tabMain?.SelectedItem == tabOutPlan)
                ? "Ngoài kế hoạch"
                : "Trong kế hoạch";

            int currentYear = DateTime.Now.Year;
            string yearText = GetSelectedComboText(sender == btnAddRotationOutPlan ? cmbFilterYearOutPlan : cmbFilterYearInPlan);
            if (int.TryParse(yearText, out int parsedYear))
                currentYear = parsedYear;

            var dialog = new RotationRecordDialog(null, defaultPlanType, currentYear);
            dialog.Owner = Window.GetWindow(this);
            if (dialog.ShowDialog() == true)
            {
                LoadData();
            }
        }

        /// <summary>Double click vào dòng để mở dialog chỉnh sửa</summary>
        private void DgRotation_DoubleClick(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            var dg = sender as DataGrid;
            if (dg?.SelectedItem is RotationRowViewModel row)
            {
                var dialog = new RotationRecordDialog(row.Source, row.PlanType);
                dialog.Owner = Window.GetWindow(this);
                if (dialog.ShowDialog() == true)
                {
                    LoadData();
                }
            }
        }

        /// <summary>
        /// Xử lý co giãn cột DataGrid linh hoạt khi thay đổi kích thước cửa sổ (chia đôi màn hình / phóng to toàn màn hình).
        /// Khi màn hình nhỏ hơn hoặc bằng 1440px (như khi chia đôi màn hình), giữ kích thước chuẩn để thanh cuộn ngang xuất hiện mượt mà,
        /// không bao giờ ép cột làm vỡ chữ hay giấu thông tin cột.
        /// Khi màn hình rộng hơn (toàn màn hình máy tính lớn), tự động dãn các cột nội dung dài (Họ tên, 2 đơn vị bộ phận) cho kín bảng.
        /// </summary>
        private void DgRotation_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            if (sender is not DataGrid dg || dg.Columns.Count < 8) return;
            const double baseTotal = 1440.0;
            double currentWidth = e.NewSize.Width;

            if (currentWidth > baseTotal)
            {
                double extra = currentWidth - baseTotal;
                dg.Columns[1].Width = new DataGridLength(240 + extra * 0.30);
                dg.Columns[3].Width = new DataGridLength(220 + extra * 0.35);
                dg.Columns[4].Width = new DataGridLength(220 + extra * 0.35);
            }
            else
            {
                dg.Columns[1].Width = new DataGridLength(240);
                dg.Columns[3].Width = new DataGridLength(220);
                dg.Columns[4].Width = new DataGridLength(220);
            }
        }

        /// <summary>Nút Xem chi tiết thông tin luân chuyển / điều động</summary>
        private void BtnViewRow_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.DataContext is RotationRowViewModel row)
            {
                var dialog = new RotationRecordDialog(row.Source, row.PlanType, isViewOnly: true);
                dialog.Owner = Window.GetWindow(this);
                if (dialog.ShowDialog() == true)
                {
                    LoadData();
                }
            }
        }

        /// <summary>Nút Sửa trên từng dòng</summary>
        private void BtnEditRow_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Rotation_Manage, "Chỉnh sửa luân chuyển điều động")) return;
            if (sender is Button btn && btn.DataContext is RotationRowViewModel row)
            {
                var dialog = new RotationRecordDialog(row.Source, row.PlanType);
                dialog.Owner = Window.GetWindow(this);
                if (dialog.ShowDialog() == true)
                {
                    LoadData();
                }
            }
        }

        /// <summary>Nút Xóa trên từng dòng</summary>
        private void BtnDeleteRow_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Rotation_Manage, "Xóa luân chuyển điều động")) return;
            if (sender is Button btn && btn.DataContext is RotationRowViewModel row)
            {
                var confirm = new ConfirmWindow(
                    $"Bạn có chắc chắn muốn XÓA bản ghi luân chuyển/điều động của cán bộ:\n\n{row.Personnel?.FullName ?? "này"}?",
                    "Xác nhận xóa");
                confirm.Owner = Window.GetWindow(this);
                if (confirm.ShowDialog() == true)
                {
                    try
                    {
                        using var db = new AppDbContext();
                        var record = db.RotationRecords.Find(row.Id);
                        if (record != null)
                        {
                            db.RotationRecords.Remove(record);
                            db.SaveChanges();
                        }
                        LoadData();
                    }
                    catch (Exception ex)
                    {
                        var warning = new WarningWindow($"Lỗi khi xóa:\n{ex.Message}", "Lỗi");
                        if (Window.GetWindow(this) is Window parentWin) warning.Owner = parentWin;
                        warning.ShowDialog();
                    }
                }
            }
        }

        /// <summary>Xuất báo cáo Excel tổng hợp và chi tiết theo kế hoạch / ngoài kế hoạch</summary>
        private async void BtnExportExcel_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Rotation_Export, "Xuất Excel danh sách luân chuyển")) return;
            try
            {
                // Lấy toàn bộ danh sách Trong kế hoạch và Ngoài kế hoạch (tôn trọng bộ lọc nếu đang áp dụng)
                var inPlanItems = (dgInPlan.ItemsSource as IEnumerable<RotationRowViewModel>)?.ToList() 
                                  ?? _allInPlan.ToList();
                var outPlanItems = (dgOutPlan.ItemsSource as IEnumerable<RotationRowViewModel>)?.ToList() 
                                   ?? _allOutPlan.ToList();

                if (inPlanItems.Count == 0 && outPlanItems.Count == 0)
                {
                    var warning = new WarningWindow("Không có dữ liệu trong danh sách để xuất file.", "Thông báo");
                    if (Window.GetWindow(this) is Window parent) warning.Owner = parent;
                    warning.ShowDialog();
                    return;
                }

                var saveDialog = new Microsoft.Win32.SaveFileDialog
                {
                    Filter = "Excel Files (*.xlsx)|*.xlsx",
                    FileName = $"BaoCao_LuanChuyen_DieuDong_{DateTime.Now:yyyyMMdd_HHmmss}",
                    DefaultExt = ".xlsx"
                };

                if (saveDialog.ShowDialog() != true) return;

                string filePath = saveDialog.FileName;

                // Hiển thị hiệu ứng loading đợi xuất file
                if (loadingOverlay != null) loadingOverlay.Visibility = Visibility.Visible;

                await Task.Run(() =>
                {
                    ExportToExcelReport(inPlanItems, outPlanItems, filePath);
                });

                // Khoảng nghỉ nhỏ để hiệu ứng chuyển cảnh mượt mà
                await Task.Delay(350);

                // Ẩn hiệu ứng loading
                if (loadingOverlay != null) loadingOverlay.Visibility = Visibility.Collapsed;

                // Hiển thị cửa sổ thông báo xuất file thành công hiện đại với nút Mở tệp / Mở thư mục
                var successWindow = new SuccessWindow("Xuất báo cáo Excel thành công!", null, filePath, true);
                if (Window.GetWindow(this) is Window parentWin) successWindow.Owner = parentWin;
                successWindow.ShowDialog();
            }
            catch (Exception ex)
            {
                if (loadingOverlay != null) loadingOverlay.Visibility = Visibility.Collapsed;
                var warning = new WarningWindow($"Có lỗi xảy ra khi xuất Excel:\n{ex.Message}", "Lỗi xuất file");
                if (Window.GetWindow(this) is Window parentWin) warning.Owner = parentWin;
                warning.ShowDialog();
            }
        }

        private void ExportToExcelReport(List<RotationRowViewModel> inPlanItems, List<RotationRowViewModel> outPlanItems, string filePath)
        {
            List<Personnel> activePersonnel;
            using (var db = new AppDbContext())
            {
                activePersonnel = db.Personnel
                    .AsNoTracking()
                    .Where(p => string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác")
                    .ToList();
            }

            var pendingAll = inPlanItems.Concat(outPlanItems).Where(x => !x.IsCompleted).ToList();

            using var workbook = new XLWorkbook();
            workbook.Style.Font.FontName = "Times New Roman";

            // SHEET 1: Báo Cáo Tổng Hợp & Thống Kê
            CreateSummaryReportSheet(workbook, inPlanItems, outPlanItems);

            // SHEET 2: Danh sách đầy đủ Trong Kế Hoạch
            CreateDetailedSheet(workbook, "Trong Kế Hoạch", "KẾ HOẠCH ĐIỀU ĐỘNG, LUÂN CHUYỂN CÔNG CHỨC", inPlanItems, "#1976D2");

            // SHEET 3: Danh sách đầy đủ Ngoài Kế Hoạch
            CreateDetailedSheet(workbook, "Ngoài Kế Hoạch", "DANH SÁCH ĐIỀU ĐỘNG, LUÂN CHUYỂN NGOÀI KẾ HOẠCH", outPlanItems, "#7C3AED");

            // SHEET 4: Bảng thống kê Tăng, giảm theo tổ (dự kiến)
            CreateIncreaseDecreaseSheet(workbook, activePersonnel, pendingAll);

            // SHEET 5: Danh sách công chức Trước và Sau sắp xếp (dự kiến)
            CreateAfterArrangementSheet(workbook, activePersonnel, pendingAll);

            workbook.SaveAs(filePath);
        }

        private void CreateSummaryReportSheet(XLWorkbook workbook, List<RotationRowViewModel> inPlanItems, List<RotationRowViewModel> outPlanItems)
        {
            var ws = workbook.Worksheets.Add("Tổng Hợp Báo Cáo");
            ws.ShowGridLines = true;

            int totalInPlan = inPlanItems.Count;
            var completedInPlanList = inPlanItems.Where(x => x.IsCompleted).ToList();
            int completedInPlan = completedInPlanList.Count;
            var pendingInPlanList = inPlanItems.Where(x => !x.IsCompleted).ToList();
            int pendingInPlan = pendingInPlanList.Count;

            int totalOutPlan = outPlanItems.Count;
            var completedOutPlanList = outPlanItems.Where(x => x.IsCompleted).ToList();
            int completedOutPlan = completedOutPlanList.Count;

            // 1. Tiêu đề cấp cơ quan & Tiêu đề báo cáo
            ws.Cell("A1").Value = "CỤC THUẾ TỈNH / THÀNH PHỐ";
            ws.Cell("A1").Style.Font.Bold = true;
            ws.Cell("A1").Style.Font.FontSize = 10;
            ws.Cell("A1").Style.Font.FontColor = XLColor.FromHtml("#475569");

            ws.Range("A2:K2").Merge();
            ws.Cell("A2").Value = "BÁO CÁO CÔNG CHỨC LUÂN CHUYỂN, ĐIỀU ĐỘNG";
            ws.Cell("A2").Style.Font.Bold = true;
            ws.Cell("A2").Style.Font.FontSize = 16;
            ws.Cell("A2").Style.Font.FontColor = XLColor.FromHtml("#1E3A8A");
            ws.Cell("A2").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Row(2).Height = 28;

            ws.Range("A3:K3").Merge();
            ws.Cell("A3").Value = $"(Thời điểm trích xuất dữ liệu: {DateTime.Now:dd/MM/yyyy HH:mm} - Hệ thống Quản lý Nhân sự)";
            ws.Cell("A3").Style.Font.Italic = true;
            ws.Cell("A3").Style.Font.FontSize = 10;
            ws.Cell("A3").Style.Font.FontColor = XLColor.FromHtml("#64748B");
            ws.Cell("A3").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            // 2. KHỐI THỐNG KÊ TỔNG HỢP (DASHBOARD)
            int curRow = 5;
            ws.Range(curRow, 1, curRow, 11).Merge();
            ws.Cell(curRow, 1).Value = "A. TỔNG HỢP SỐ LIỆU LUÂN CHUYỂN, ĐIỀU ĐỘNG";
            ws.Cell(curRow, 1).Style.Font.Bold = true;
            ws.Cell(curRow, 1).Style.Font.FontSize = 12;
            ws.Cell(curRow, 1).Style.Font.FontColor = XLColor.FromHtml("#0F172A");
            ws.Row(curRow).Height = 24;

            curRow++;
            ws.Cell(curRow, 1).Value = "STT";
            ws.Range(curRow, 2, curRow, 5).Merge().Value = "NỘI DUNG THEO DÕI";
            ws.Range(curRow, 6, curRow, 7).Merge().Value = "SỐ LƯỢNG (NGƯỜI)";
            ws.Range(curRow, 8, curRow, 11).Merge().Value = "TIẾN ĐỘ THỰC HIỆN / GHI CHÚ";

            var kpiHeaderRange = ws.Range(curRow, 1, curRow, 11);
            kpiHeaderRange.Style.Font.Bold = true;
            kpiHeaderRange.Style.Font.FontColor = XLColor.White;
            kpiHeaderRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#1E293B");
            kpiHeaderRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            kpiHeaderRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            ws.Row(curRow).Height = 26;

            int kpiStartRow = curRow;

            // 1. Tổng số trong kế hoạch
            curRow++;
            ws.Cell(curRow, 1).Value = "1";
            ws.Range(curRow, 2, curRow, 5).Merge().Value = "Tổng số công chức thuộc diện luân chuyển, điều động (Trong kế hoạch)";
            ws.Range(curRow, 6, curRow, 7).Merge().Value = totalInPlan;
            ws.Range(curRow, 8, curRow, 11).Merge().Value = "100% đối tượng theo danh sách kế hoạch đã duyệt";
            ws.Range(curRow, 1, curRow, 11).Style.Font.Bold = true;
            ws.Range(curRow, 1, curRow, 11).Style.Fill.BackgroundColor = XLColor.FromHtml("#EFF6FF");
            ws.Cell(curRow, 6).Style.Font.FontColor = XLColor.FromHtml("#1D4ED8");
            ws.Row(curRow).Height = 22;

            // 1.1 Đã thực hiện
            curRow++;
            ws.Cell(curRow, 1).Value = "1.1";
            ws.Range(curRow, 2, curRow, 5).Merge().Value = "↳ Trong đó: Đã hoàn thành luân chuyển, điều động";
            ws.Range(curRow, 6, curRow, 7).Merge().Value = completedInPlan;
            double pctComp = totalInPlan > 0 ? (double)completedInPlan / totalInPlan * 100 : 0;
            ws.Range(curRow, 8, curRow, 11).Merge().Value = $"Đạt {pctComp:0.#}% (Đã có quyết định điều động chính thức)";
            ws.Cell(curRow, 6).Style.Font.Bold = true;
            ws.Cell(curRow, 6).Style.Font.FontColor = XLColor.FromHtml("#059669");
            ws.Row(curRow).Height = 22;

            // 1.2 Chưa thực hiện
            curRow++;
            ws.Cell(curRow, 1).Value = "1.2";
            ws.Range(curRow, 2, curRow, 5).Merge().Value = "↳ Trong đó: Chưa thực hiện luân chuyển, điều động";
            ws.Range(curRow, 6, curRow, 7).Merge().Value = pendingInPlan;
            double pctPend = totalInPlan > 0 ? (double)pendingInPlan / totalInPlan * 100 : 0;
            ws.Range(curRow, 8, curRow, 11).Merge().Value = $"Còn lại {pctPend:0.#}% (Đang chuẩn bị quy trình / Chờ QĐ)";
            ws.Cell(curRow, 6).Style.Font.Bold = true;
            ws.Cell(curRow, 6).Style.Font.FontColor = XLColor.FromHtml("#D97706");
            ws.Row(curRow).Height = 22;

            // 2. Ngoài kế hoạch đã thực hiện
            curRow++;
            ws.Cell(curRow, 1).Value = "2";
            ws.Range(curRow, 2, curRow, 5).Merge().Value = "Số công chức ngoài kế hoạch đã thực hiện luân chuyển, điều động";
            ws.Range(curRow, 6, curRow, 7).Merge().Value = completedOutPlan;
            ws.Range(curRow, 8, curRow, 11).Merge().Value = $"Phát sinh ngoài kế hoạch (Đã điều động: {completedOutPlan}/{totalOutPlan} người)";
            ws.Range(curRow, 1, curRow, 11).Style.Font.Bold = true;
            ws.Range(curRow, 1, curRow, 11).Style.Fill.BackgroundColor = XLColor.FromHtml("#F5F3FF");
            ws.Cell(curRow, 6).Style.Font.FontColor = XLColor.FromHtml("#7C3AED");
            ws.Row(curRow).Height = 22;

            // Viền và căn lề bảng KPI
            var kpiTable = ws.Range(kpiStartRow, 1, curRow, 11);
            kpiTable.Style.Border.SetOutsideBorder(XLBorderStyleValues.Thin);
            kpiTable.Style.Border.SetOutsideBorderColor(XLColor.FromHtml("#64748B"));
            kpiTable.Style.Border.SetInsideBorder(XLBorderStyleValues.Thin);
            kpiTable.Style.Border.SetInsideBorderColor(XLColor.FromHtml("#CBD5E1"));
            for (int r = kpiStartRow + 1; r <= curRow; r++)
            {
                ws.Cell(r, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(r, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(r, 8).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                ws.Row(r).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            }

            // ====================================================================
            // 3. CHI TIẾT 3 NHÓM (TRẢ LỜI CỤ THỂ "VÀ LÀ NHỮNG AI")
            // ====================================================================
            curRow += 2;
            ws.Range(curRow, 1, curRow, 11).Merge();
            ws.Cell(curRow, 1).Value = "B. DANH SÁCH CHI TIẾT THEO TỪNG DIỆN LUÂN CHUYỂN, ĐIỀU ĐỘNG";
            ws.Cell(curRow, 1).Style.Font.Bold = true;
            ws.Cell(curRow, 1).Style.Font.FontSize = 12;
            ws.Cell(curRow, 1).Style.Font.FontColor = XLColor.FromHtml("#0F172A");
            ws.Row(curRow).Height = 24;

            // --- BẢNG I: TRONG KẾ HOẠCH ĐÃ THỰC HIỆN ({completedInPlan} NGƯỜI) ---
            curRow++;
            RenderSectionTitle(ws, curRow, $"I. DANH SÁCH CÔNG CHỨC TRONG KẾ HOẠCH ĐÃ HOÀN THÀNH LUÂN CHUYỂN, ĐIỀU ĐỘNG ({completedInPlan} người)", "#047857");
            
            curRow++;
            var headersCompleted = new[] { "STT", "Họ và tên", "Số CCCD", "Ngày sinh", "Giới tính", "Đơn vị chuyển đi", "Bộ phận đến", "Loại hình", "Số Quyết định", "Ngày ra QĐ", "Ghi chú" };
            RenderTableHeader(ws, curRow, headersCompleted, "#065F46");

            int tbl1Start = curRow + 1;
            if (completedInPlanList.Count == 0)
            {
                curRow++;
                ws.Range(curRow, 1, curRow, 11).Merge().Value = "Chưa có cán bộ nào trong kế hoạch hoàn thành điều động, luân chuyển.";
                ws.Cell(curRow, 1).Style.Font.Italic = true;
                ws.Cell(curRow, 1).Style.Font.FontColor = XLColor.FromHtml("#64748B");
                ws.Cell(curRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Row(curRow).Height = 22;
            }
            else
            {
                for (int i = 0; i < completedInPlanList.Count; i++)
                {
                    curRow++;
                    var r = completedInPlanList[i];
                    FillRowData(ws, curRow, i + 1, r, isCompletedTable: true);
                }
            }
            FormatTableRange(ws, tbl1Start - 1, 1, curRow, 11);

            // --- BẢNG II: TRONG KẾ HOẠCH CHƯA THỰC HIỆN ({pendingInPlan} NGƯỜI) ---
            curRow += 2;
            RenderSectionTitle(ws, curRow, $"II. DANH SÁCH CÔNG CHỨC TRONG KẾ HOẠCH CHƯA THỰC HIỆN LUÂN CHUYỂN, ĐIỀU ĐỘNG ({pendingInPlan} người)", "#B45309", 12);

            curRow++;
            var headersPending = new[] { "STT", "Họ và tên", "Số CCCD", "Ngày sinh", "Giới tính", "Đơn vị hiện tại", "Bộ phận dự kiến đến", "Năm giữ vị trí công tác", "Loại hình", "Trạng thái", "Ngày hiệu lực dự kiến", "Ghi chú" };
            RenderTableHeader(ws, curRow, headersPending, "#92400E");

            int tbl2Start = curRow + 1;
            if (pendingInPlanList.Count == 0)
            {
                curRow++;
                ws.Range(curRow, 1, curRow, 12).Merge().Value = "✓ 100% công chức thuộc diện theo kế hoạch đều đã hoàn thành điều động, luân chuyển.";
                ws.Cell(curRow, 1).Style.Font.Italic = true;
                ws.Cell(curRow, 1).Style.Font.FontColor = XLColor.FromHtml("#059669");
                ws.Cell(curRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Row(curRow).Height = 22;
            }
            else
            {
                for (int i = 0; i < pendingInPlanList.Count; i++)
                {
                    curRow++;
                    var r = pendingInPlanList[i];
                    FillRowData(ws, curRow, i + 1, r, isCompletedTable: false);
                }
            }
            FormatTableRange(ws, tbl2Start - 1, 1, curRow, 12);

            // --- BẢNG III: NGOÀI KẾ HOẠCH ĐÃ THỰC HIỆN ({completedOutPlan} NGƯỜI) ---
            curRow += 2;
            RenderSectionTitle(ws, curRow, $"III. DANH SÁCH CÔNG CHỨC NGOÀI KẾ HOẠCH ĐÃ LUÂN CHUYỂN, ĐIỀU ĐỘNG ({completedOutPlan} người)", "#6D28D9");

            curRow++;
            RenderTableHeader(ws, curRow, headersCompleted, "#5B21B6");

            int tbl3Start = curRow + 1;
            if (completedOutPlanList.Count == 0)
            {
                curRow++;
                ws.Range(curRow, 1, curRow, 11).Merge().Value = "Không có công chức nào ngoài kế hoạch đã điều động, luân chuyển.";
                ws.Cell(curRow, 1).Style.Font.Italic = true;
                ws.Cell(curRow, 1).Style.Font.FontColor = XLColor.FromHtml("#64748B");
                ws.Cell(curRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Row(curRow).Height = 22;
            }
            else
            {
                for (int i = 0; i < completedOutPlanList.Count; i++)
                {
                    curRow++;
                    var r = completedOutPlanList[i];
                    FillRowData(ws, curRow, i + 1, r, isCompletedTable: true);
                }
            }
            FormatTableRange(ws, tbl3Start - 1, 1, curRow, 11);

            // Đặt độ rộng các cột tối ưu
            ws.Column(1).Width = 7;     // STT
            ws.Column(2).Width = 24;    // Họ và tên
            ws.Column(3).Width = 16;    // CCCD
            ws.Column(4).Width = 14;    // Ngày sinh
            ws.Column(5).Width = 11;    // Giới tính
            ws.Column(6).Width = 25;    // Đơn vị chuyển đi
            ws.Column(7).Width = 25;    // Bộ phận đến
            ws.Column(8).Width = 22;    // Năm giữ vị trí công tác / Loại hình
            ws.Column(9).Width = 18;    // Loại hình / Số QĐ
            ws.Column(10).Width = 18;   // Trạng thái / Ngày ra QĐ
            ws.Column(11).Width = 20;   // Ngày hiệu lực / Ghi chú
            ws.Column(12).Width = 24;   // Ghi chú (Bảng II)
        }

        private void CreateDetailedSheet(XLWorkbook workbook, string sheetName, string title, List<RotationRowViewModel> items, string primaryColor)
        {
            var ws = workbook.Worksheets.Add(sheetName);
            ws.ShowGridLines = true;

            // Tiêu đề sheet
            ws.Cell("A1").Value = title;
            ws.Cell("A1").Style.Font.Bold = true;
            ws.Cell("A1").Style.Font.FontSize = 14;
            ws.Cell("A1").Style.Font.FontColor = XLColor.FromHtml(primaryColor);
            ws.Row(1).Height = 26;

            int completedCount = items.Count(x => x.IsCompleted);
            int pendingCount = items.Count - completedCount;
            ws.Cell("A2").Value = $"Tổng số: {items.Count} người  |  Đã hoàn thành: {completedCount} người  |  Chưa thực hiện: {pendingCount} người";
            ws.Cell("A2").Style.Font.Italic = true;
            ws.Cell("A2").Style.Font.FontSize = 10;
            ws.Cell("A2").Style.Font.FontColor = XLColor.FromHtml("#64748B");
            ws.Row(2).Height = 18;

            int headerRow = 4;
            var headers = new[] { "STT", "Họ và tên", "Số CCCD", "Ngày sinh", "Giới tính", "Đơn vị hiện tại / Chuyển đi", "Bộ phận dự kiến / Đến", "Năm giữ vị trí công tác", "Loại hình", "Trạng thái", "Số Quyết định", "Ngày ra QĐ", "Ghi chú" };
            
            for (int col = 1; col <= headers.Length; col++)
            {
                var cell = ws.Cell(headerRow, col);
                cell.Value = headers[col - 1];
                cell.Style.Font.Bold = true;
                cell.Style.Font.FontSize = 10;
                cell.Style.Font.FontColor = XLColor.White;
                cell.Style.Fill.BackgroundColor = XLColor.FromHtml(primaryColor);
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            }
            ws.Row(headerRow).Height = 26;

            for (int i = 0; i < items.Count; i++)
            {
                int row = headerRow + 1 + i;
                var r = items[i];

                ws.Cell(row, 1).Value = i + 1;
                ws.Cell(row, 2).Value = r.Personnel?.FullName ?? "";
                ws.Cell(row, 2).Style.Font.Bold = true;
                ws.Cell(row, 3).Value = r.Personnel?.IdentityCardNumber ?? "";
                ws.Cell(row, 4).Value = r.Personnel?.DateOfBirth?.ToString("dd/MM/yyyy") ?? "";
                ws.Cell(row, 5).Value = r.Personnel?.Gender ?? "";
                ws.Cell(row, 6).Value = !string.IsNullOrEmpty(r.FromDepartment) ? r.FromDepartment : (r.Personnel?.Department ?? "");
                ws.Cell(row, 7).Value = r.ToDepartment ?? "";

                // Chỉ hiển thị Năm giữ vị trí công tác đối với các trường hợp Chưa thực hiện
                var durCell = ws.Cell(row, 8);
                durCell.Value = r.IsCompleted ? "" : r.DisplayPositionDuration;
                durCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                if (!r.IsCompleted && r.HasPositionDuration)
                {
                    durCell.Style.Font.Bold = true;
                    durCell.Style.Font.FontColor = XLColor.FromHtml("#0288D1");
                }

                ws.Cell(row, 9).Value = r.RotationType;

                var statusCell = ws.Cell(row, 10);
                statusCell.Value = r.IsCompleted ? "Đã thực hiện" : "Chưa thực hiện";
                statusCell.Style.Font.Bold = true;
                statusCell.Style.Font.FontColor = r.IsCompleted ? XLColor.FromHtml("#059669") : XLColor.FromHtml("#D97706");

                ws.Cell(row, 11).Value = r.DecisionNumber ?? "";
                ws.Cell(row, 12).Value = r.DecisionDate?.ToString("dd/MM/yyyy") ?? "";
                ws.Cell(row, 13).Value = r.Note ?? "";

                // Căn chỉnh
                ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 9).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 10).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 11).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 12).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                ws.Row(row).Height = 22;
                ws.Row(row).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

                if (i % 2 == 1)
                    ws.Row(row).Style.Fill.BackgroundColor = XLColor.FromHtml("#F8FAFC");
            }

            int endRow = headerRow + items.Count;
            if (items.Count > 0)
            {
                var tableRange = ws.Range(headerRow, 1, endRow, headers.Length);
                tableRange.Style.Border.SetOutsideBorder(XLBorderStyleValues.Thin);
                tableRange.Style.Border.SetOutsideBorderColor(XLColor.FromHtml("#94A3B8"));
                tableRange.Style.Border.SetInsideBorder(XLBorderStyleValues.Thin);
                tableRange.Style.Border.SetInsideBorderColor(XLColor.FromHtml("#CBD5E1"));
                tableRange.SetAutoFilter();
            }

            ws.Column(1).Width = 7;
            ws.Column(2).Width = 24;
            ws.Column(3).Width = 16;
            ws.Column(4).Width = 14;
            ws.Column(5).Width = 11;
            ws.Column(6).Width = 25;
            ws.Column(7).Width = 25;
            ws.Column(8).Width = 22;
            ws.Column(9).Width = 14;
            ws.Column(10).Width = 16;
            ws.Column(11).Width = 18;
            ws.Column(12).Width = 14;
            ws.Column(13).Width = 24;
        }

        private void RenderSectionTitle(IXLWorksheet ws, int row, string title, string colorHex, int colCount = 11)
        {
            ws.Range(row, 1, row, colCount).Merge().Value = title;
            var range = ws.Range(row, 1, row, colCount);
            range.Style.Font.Bold = true;
            range.Style.Font.FontSize = 11;
            range.Style.Font.FontColor = XLColor.White;
            range.Style.Fill.BackgroundColor = XLColor.FromHtml(colorHex);
            range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            range.Style.Alignment.Indent = 1;
            ws.Row(row).Height = 25;
        }

        private void RenderTableHeader(IXLWorksheet ws, int row, string[] headers, string colorHex)
        {
            for (int col = 1; col <= headers.Length; col++)
            {
                var cell = ws.Cell(row, col);
                cell.Value = headers[col - 1];
                cell.Style.Font.Bold = true;
                cell.Style.Font.FontSize = 9.5;
                cell.Style.Font.FontColor = XLColor.White;
                cell.Style.Fill.BackgroundColor = XLColor.FromHtml(colorHex);
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            }
            ws.Row(row).Height = 24;
        }

        private void FillRowData(IXLWorksheet ws, int row, int stt, RotationRowViewModel r, bool isCompletedTable)
        {
            ws.Cell(row, 1).Value = stt;
            ws.Cell(row, 2).Value = r.Personnel?.FullName ?? "";
            ws.Cell(row, 2).Style.Font.Bold = true;
            ws.Cell(row, 3).Value = r.Personnel?.IdentityCardNumber ?? "";
            ws.Cell(row, 4).Value = r.Personnel?.DateOfBirth?.ToString("dd/MM/yyyy") ?? "";
            ws.Cell(row, 5).Value = r.Personnel?.Gender ?? "";
            ws.Cell(row, 6).Value = !string.IsNullOrEmpty(r.FromDepartment) ? r.FromDepartment : (r.Personnel?.Department ?? "");
            ws.Cell(row, 7).Value = r.ToDepartment ?? "";
            ws.Cell(row, 8).Value = r.RotationType;

            if (isCompletedTable)
            {
                ws.Cell(row, 8).Value = r.RotationType;
                ws.Cell(row, 9).Value = r.DecisionNumber ?? "";
                ws.Cell(row, 10).Value = r.DecisionDate?.ToString("dd/MM/yyyy") ?? "";
                ws.Cell(row, 11).Value = r.Note ?? "";
                ws.Cell(row, 8).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 9).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 10).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            }
            else
            {
                var durCell = ws.Cell(row, 8);
                durCell.Value = r.DisplayPositionDuration;
                durCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                if (r.HasPositionDuration)
                {
                    durCell.Style.Font.Bold = true;
                    durCell.Style.Font.FontColor = XLColor.FromHtml("#0288D1");
                }

                ws.Cell(row, 9).Value = r.RotationType;
                ws.Cell(row, 9).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                var statusCell = ws.Cell(row, 10);
                statusCell.Value = "Chưa thực hiện";
                statusCell.Style.Font.Bold = true;
                statusCell.Style.Font.FontColor = XLColor.FromHtml("#D97706");
                statusCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                ws.Cell(row, 11).Value = r.EffectiveDate?.ToString("dd/MM/yyyy") ?? "";
                ws.Cell(row, 11).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 12).Value = r.Note ?? "";
            }

            // Căn chỉnh
            ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(row, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            ws.Row(row).Height = 21;
            ws.Row(row).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

            if (stt % 2 == 0)
                ws.Row(row).Style.Fill.BackgroundColor = XLColor.FromHtml("#F8FAFC");
        }

        private static List<string> BuildOrderedTeams(List<Personnel> activePersonnel, List<RotationRowViewModel> pendingRotations, bool summaryOrder)
        {
            var preferredOrder = summaryOrder
                ? new[]
                {
                    "Tổ Hành chính, tổng hợp",
                    "Tổ Quản lý các khoản thu khác",
                    "Tổ Kiểm tra số 1",
                    "Tổ Kiểm tra số 2",
                    "Tổ Kiểm tra số 3",
                    "Tổ Nghiệp vụ, dự toán, pháp chế",
                    "Tổ Quản lý, hỗ trợ doanh nghiệp số 1",
                    "Tổ Quản lý, hỗ trợ doanh nghiệp số 2",
                    "Tổ Quản lý, hỗ trợ cá nhân, hộ kinh doanh số 1",
                    "Tổ Quản lý, hỗ trợ cá nhân, hộ kinh doanh số 2"
                }
                : new[]
                {
                    "Tổ Kiểm tra số 1",
                    "Tổ Kiểm tra số 2",
                    "Tổ Kiểm tra số 3",
                    "Tổ Nghiệp vụ, dự toán, pháp chế",
                    "Tổ Quản lý các khoản thu khác",
                    "Tổ Quản lý, hỗ trợ cá nhân, hộ kinh doanh số 1",
                    "Tổ Quản lý, hỗ trợ cá nhân, hộ kinh doanh số 2",
                    "Tổ Quản lý, hỗ trợ doanh nghiệp số 1",
                    "Tổ Quản lý, hỗ trợ doanh nghiệp số 2",
                    "Tổ Hành chính, tổng hợp"
                };

            var allDepts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in activePersonnel)
            {
                string d = (p.Department ?? "").Trim();
                if (!string.IsNullOrEmpty(d) && !d.Equals("Ban lãnh đạo", StringComparison.OrdinalIgnoreCase))
                    allDepts.Add(d);
            }
            foreach (var r in pendingRotations)
            {
                string fromD = r.DisplayFromDepartment.Trim();
                string toD = r.DisplayToDepartment.Trim();
                if (!string.IsNullOrEmpty(fromD) && fromD != "-") allDepts.Add(fromD);
                if (!string.IsNullOrEmpty(toD) && toD != "-") allDepts.Add(toD);
            }

            var result = new List<string>();
            foreach (var pref in preferredOrder)
            {
                var match = allDepts.FirstOrDefault(x => x.Equals(pref, StringComparison.OrdinalIgnoreCase));
                if (match != null)
                {
                    result.Add(match);
                    allDepts.Remove(match);
                }
            }
            result.AddRange(allDepts.OrderBy(x => x));
            return result;
        }

        private void CreateIncreaseDecreaseSheet(XLWorkbook workbook, List<Personnel> activePersonnel, List<RotationRowViewModel> pendingRotations)
        {
            var ws = workbook.Worksheets.Add("Tăng, giảm");
            ws.ShowGridLines = true;

            var teams = BuildOrderedTeams(activePersonnel, pendingRotations, summaryOrder: true);
            var headers = new[] { "STT", "Tên Tổ", "Hiện tại", "Đến", "Đi", "Sau điều động", "Tăng/giảm" };

            for (int c = 1; c <= headers.Length; c++)
            {
                var cell = ws.Cell(1, c);
                cell.Value = headers[c - 1];
                cell.Style.Font.Bold = true;
                cell.Style.Font.FontSize = 11;
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            }
            ws.Row(1).Height = 26;

            int startDataRow = 2;
            for (int i = 0; i < teams.Count; i++)
            {
                int row = startDataRow + i;
                string team = teams[i];

                int currentCount = activePersonnel.Count(p => string.Equals((p.Department ?? "").Trim(), team, StringComparison.OrdinalIgnoreCase));
                int inCount = pendingRotations.Count(r =>
                    string.Equals(r.DisplayToDepartment.Trim(), team, StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(r.DisplayFromDepartment.Trim(), team, StringComparison.OrdinalIgnoreCase));
                int outCount = pendingRotations.Count(r =>
                    string.Equals(r.DisplayFromDepartment.Trim(), team, StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(r.DisplayToDepartment.Trim(), team, StringComparison.OrdinalIgnoreCase));

                ws.Cell(row, 1).Value = i + 1;
                ws.Cell(row, 2).Value = team;
                ws.Cell(row, 3).Value = currentCount;
                ws.Cell(row, 4).Value = inCount;
                ws.Cell(row, 5).Value = outCount;
                ws.Cell(row, 6).FormulaA1 = $"=C{row}+D{row}-E{row}";
                ws.Cell(row, 7).FormulaA1 = $"=F{row}-C{row}";

                ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(row, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                for (int c = 3; c <= 7; c++)
                    ws.Cell(row, c).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                ws.Row(row).Height = 22;
                ws.Row(row).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            }

            int totalRow = startDataRow + teams.Count;
            int lastDataRow = totalRow - 1;
            ws.Cell(totalRow, 2).Value = "TỔNG CỘNG";
            ws.Cell(totalRow, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            if (teams.Count > 0)
            {
                ws.Cell(totalRow, 3).FormulaA1 = $"=SUM(C{startDataRow}:C{lastDataRow})";
                ws.Cell(totalRow, 4).FormulaA1 = $"=SUM(D{startDataRow}:D{lastDataRow})";
                ws.Cell(totalRow, 5).FormulaA1 = $"=SUM(E{startDataRow}:E{lastDataRow})";
                ws.Cell(totalRow, 6).FormulaA1 = $"=SUM(F{startDataRow}:F{lastDataRow})";
                ws.Cell(totalRow, 7).FormulaA1 = $"=SUM(G{startDataRow}:G{lastDataRow})";
            }
            else
            {
                for (int c = 3; c <= 7; c++) ws.Cell(totalRow, c).Value = 0;
            }

            for (int c = 3; c <= 7; c++)
                ws.Cell(totalRow, c).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            ws.Range(totalRow, 1, totalRow, 7).Style.Font.Bold = true;
            ws.Row(totalRow).Height = 24;
            ws.Row(totalRow).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

            var tblRange = ws.Range(1, 1, totalRow, 7);
            tblRange.Style.Border.SetOutsideBorder(XLBorderStyleValues.Thin);
            tblRange.Style.Border.SetOutsideBorderColor(XLColor.Black);
            tblRange.Style.Border.SetInsideBorder(XLBorderStyleValues.Thin);
            tblRange.Style.Border.SetInsideBorderColor(XLColor.Black);

            ws.Column(1).Width = 7;
            ws.Column(2).Width = 44;
            ws.Column(3).Width = 12;
            ws.Column(4).Width = 10;
            ws.Column(5).Width = 10;
            ws.Column(6).Width = 16;
            ws.Column(7).Width = 12;
        }

        private void CreateAfterArrangementSheet(XLWorkbook workbook, List<Personnel> activePersonnel, List<RotationRowViewModel> pendingRotations)
        {
            var ws = workbook.Worksheets.Add("Sau sắp xếp");
            ws.ShowGridLines = true;

            var teams = BuildOrderedTeams(activePersonnel, pendingRotations, summaryOrder: false);
            var highlightFill = XLColor.FromHtml("#FDEADA");

            // Tiêu đề 2 bảng song song (Cột A-C và Cột E-G, cột D để trống làm khoảng cách)
            ws.Range("A1:C2").Merge().Value = "DANH SÁCH CÔNG CHỨC TRƯỚC KHI ĐIỀU ĐỘNG";
            ws.Range("E1:G2").Merge().Value = "DANH SÁCH CÔNG CHỨC SAU KHI ĐIỀU ĐỘNG";
            foreach (var rng in new[] { ws.Range("A1:C2"), ws.Range("E1:G2") })
            {
                rng.Style.Font.Bold = true;
                rng.Style.Font.FontSize = 12;
                rng.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                rng.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                rng.Style.Alignment.WrapText = true;
            }
            ws.Row(1).Height = 20;
            ws.Row(2).Height = 20;

            var pendingByPersonnelId = pendingRotations
                .Where(r => r.PersonnelId > 0)
                .GroupBy(r => r.PersonnelId)
                .ToDictionary(g => g.Key, g => g.First());

            int GetPosRank(string? pos)
            {
                string p = (pos ?? "").ToLowerInvariant();
                if (p.Contains("trưởng") && !p.Contains("phó") && !p.Contains("quyền")) return 1;
                if (p.Contains("quyền")) return 2;
                if (p.Contains("phó")) return 3;
                return 4;
            }

            string FormatShortPos(string? pos)
            {
                string p = (pos ?? "").Trim();
                if (string.IsNullOrEmpty(p)) return "Công chức";
                string lower = p.ToLowerInvariant();
                if (lower.Contains("phó tổ trưởng")) return "Phó Tổ trưởng";
                if (lower.Contains("tổ trưởng")) return "Tổ trưởng";
                if (lower.StartsWith("công chức")) return "Công chức";
                return p;
            }

            var culture = new System.Globalization.CultureInfo("vi-VN");
            var viCmp = StringComparer.Create(culture, true);

            int curRow = 4;
            for (int tIdx = 0; tIdx < teams.Count; tIdx++)
            {
                string team = teams[tIdx];

                var beforeList = activePersonnel
                    .Where(p => string.Equals((p.Department ?? "").Trim(), team, StringComparison.OrdinalIgnoreCase))
                    .OrderBy(p => GetPosRank(p.Position))
                    .ThenBy(p => GetVietnameseNameSortKey(p.FullName), viCmp)
                    .ToList();

                var leavingIds = new HashSet<int>();
                foreach (var p in beforeList)
                {
                    if (pendingByPersonnelId.TryGetValue(p.Id, out var rot) &&
                        !string.Equals(rot.DisplayToDepartment.Trim(), team, StringComparison.OrdinalIgnoreCase))
                    {
                        leavingIds.Add(p.Id);
                    }
                }

                var arrivingRows = pendingRotations
                    .Where(r => string.Equals(r.DisplayToDepartment.Trim(), team, StringComparison.OrdinalIgnoreCase) &&
                                !string.Equals(r.DisplayFromDepartment.Trim(), team, StringComparison.OrdinalIgnoreCase))
                    .ToList();

                var arrivingIds = new HashSet<int>(arrivingRows.Select(r => r.PersonnelId));

                var afterList = beforeList.Where(p => !leavingIds.Contains(p.Id)).ToList();
                foreach (var arr in arrivingRows)
                {
                    var person = activePersonnel.FirstOrDefault(p => p.Id == arr.PersonnelId) ?? arr.Personnel;
                    if (person != null && !afterList.Any(x => x.Id == person.Id))
                        afterList.Add(person);
                }
                afterList = afterList
                    .OrderBy(p => GetPosRank(p.Position))
                    .ThenBy(p => GetVietnameseNameSortKey(p.FullName), viCmp)
                    .ToList();

                int titleRow = curRow;
                ws.Range(titleRow, 1, titleRow, 3).Merge().Value = $"{tIdx + 1}. {team}";
                ws.Range(titleRow, 5, titleRow, 7).Merge().Value = $"{tIdx + 1}. {team}";
                foreach (var rTitle in new[] { ws.Range(titleRow, 1, titleRow, 3), ws.Range(titleRow, 5, titleRow, 7) })
                {
                    rTitle.Style.Font.Bold = true;
                    rTitle.Style.Font.FontSize = 11;
                    rTitle.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    rTitle.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                }
                ws.Row(titleRow).Height = 22;

                int hdrRow = curRow + 1;
                string[] subHeaders = { "STT", "Họ và tên", "Chức vụ" };
                for (int c = 0; c < 3; c++)
                {
                    ws.Cell(hdrRow, 1 + c).Value = subHeaders[c];
                    ws.Cell(hdrRow, 5 + c).Value = subHeaders[c];
                }
                foreach (var rHdr in new[] { ws.Range(hdrRow, 1, hdrRow, 3), ws.Range(hdrRow, 5, hdrRow, 7) })
                {
                    rHdr.Style.Font.Bold = true;
                    rHdr.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    rHdr.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                }
                ws.Row(hdrRow).Height = 21;

                int maxCount = Math.Max(beforeList.Count, afterList.Count);
                for (int i = 0; i < maxCount; i++)
                {
                    int r = hdrRow + 1 + i;
                    ws.Row(r).Height = 20;
                    ws.Row(r).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

                    if (i < beforeList.Count)
                    {
                        var p = beforeList[i];
                        ws.Cell(r, 1).Value = i + 1;
                        ws.Cell(r, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        ws.Cell(r, 2).Value = p.FullName ?? "";
                        ws.Cell(r, 3).Value = FormatShortPos(p.Position);
                        if (leavingIds.Contains(p.Id))
                            ws.Cell(r, 2).Style.Fill.BackgroundColor = highlightFill;
                    }

                    if (i < afterList.Count)
                    {
                        var p = afterList[i];
                        ws.Cell(r, 5).Value = i + 1;
                        ws.Cell(r, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        ws.Cell(r, 6).Value = p.FullName ?? "";
                        ws.Cell(r, 7).Value = FormatShortPos(p.Position);
                        if (arrivingIds.Contains(p.Id))
                            ws.Cell(r, 6).Style.Fill.BackgroundColor = highlightFill;
                    }
                }

                int endBlockRow = hdrRow + Math.Max(maxCount, 1);
                foreach (var blockRng in new[] { ws.Range(titleRow, 1, endBlockRow, 3), ws.Range(titleRow, 5, endBlockRow, 7) })
                {
                    blockRng.Style.Border.SetOutsideBorder(XLBorderStyleValues.Thin);
                    blockRng.Style.Border.SetOutsideBorderColor(XLColor.Black);
                    blockRng.Style.Border.SetInsideBorder(XLBorderStyleValues.Thin);
                    blockRng.Style.Border.SetInsideBorderColor(XLColor.Black);
                }

                curRow = endBlockRow + 1;
            }

            ws.Column(1).Width = 6;
            ws.Column(2).Width = 26;
            ws.Column(3).Width = 18;
            ws.Column(4).Width = 5;
            ws.Column(5).Width = 6;
            ws.Column(6).Width = 26;
            ws.Column(7).Width = 18;
        }

        private void FormatTableRange(IXLWorksheet ws, int startRow, int startCol, int endRow, int endCol)
        {
            var range = ws.Range(startRow, startCol, endRow, endCol);
            range.Style.Border.SetOutsideBorder(XLBorderStyleValues.Thin);
            range.Style.Border.SetOutsideBorderColor(XLColor.FromHtml("#94A3B8"));
            range.Style.Border.SetInsideBorder(XLBorderStyleValues.Thin);
            range.Style.Border.SetInsideBorderColor(XLColor.FromHtml("#CBD5E1"));
        }
    }
}
