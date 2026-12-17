using Microsoft.EntityFrameworkCore;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using TaxPersonnelManagement.Data;
using TaxPersonnelManagement.Helpers;
using TaxPersonnelManagement.Models;

namespace TaxPersonnelManagement.Views
{
    public partial class BatchSalaryDecisionDialog : Window
    {
        public class CandidateItem : INotifyPropertyChanged
        {
            private bool _isSelected;
            private DateTime? _effectiveDate;

            public int PersonnelId { get; set; }
            public string FullName { get; set; } = string.Empty;
            public string Department { get; set; } = string.Empty;
            public string RankCode { get; set; } = string.Empty;

            public string CurrentStep { get; set; } = string.Empty;
            public double CurrentCoefficient { get; set; }
            public double CurrentExceedPercent { get; set; }

            public string NewStep { get; set; } = string.Empty;
            public string NewCoefficientStr { get; set; } = string.Empty;
            public double NewCoefficientVal { get; set; }
            public double NewExceedPercent { get; set; }

            public DateTime? BaseNextSalaryStepDate { get; set; }
            public DateTime? BaseExpectedDate { get; set; }

            public bool HasExistingDecisionInYear { get; set; }
            public string ExistingDecisionInfo { get; set; } = string.Empty;
            public bool IsBackfillOnly { get; set; }

            public string StatusText { get; set; } = string.Empty;
            public Brush StatusBackground { get; set; } = Brushes.Transparent;
            public Brush StatusForeground { get; set; } = Brushes.Black;

            public string CurrentSalaryDisplay
            {
                get
                {
                    string baseStr = $"{CurrentStep} ({CurrentCoefficient.ToString("0.##", CultureInfo.InvariantCulture)})";
                    return CurrentExceedPercent > 0 ? $"{baseStr}\nVK {CurrentExceedPercent:0}%" : baseStr;
                }
            }

            public string NewSalaryDisplay
            {
                get
                {
                    if (IsBackfillOnly) return CurrentSalaryDisplay;
                    string baseStr = $"{NewStep} ({NewCoefficientStr})";
                    return NewExceedPercent > 0 ? $"{baseStr}\nVK {NewExceedPercent:0}%" : baseStr;
                }
            }

            public bool IsSelected
            {
                get => _isSelected;
                set
                {
                    if (_isSelected != value)
                    {
                        _isSelected = value;
                        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsSelected)));
                    }
                }
            }

            public DateTime? EffectiveDate
            {
                get => _effectiveDate;
                set
                {
                    if (_effectiveDate != value)
                    {
                        _effectiveDate = value;
                        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(EffectiveDate)));
                    }
                }
            }

            public event PropertyChangedEventHandler? PropertyChanged;
        }

        private List<CandidateItem> _allCandidates = new List<CandidateItem>();
        private ObservableCollection<CandidateItem> _filteredCandidates = new ObservableCollection<CandidateItem>();
        private bool _isInitializing = true;

        public BatchSalaryDecisionDialog()
        {
            InitializeComponent();
            InitControls();
            _isInitializing = false;
            LoadCandidates();
        }

        private void InitControls()
        {
            try
            {
                using var context = new AppDbContext();
                var distinctYears = context.Personnel
                    .AsNoTracking()
                    .Where(p => (string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác") && p.ExpectedSalaryIncreaseDate.HasValue)
                    .Select(p => p.ExpectedSalaryIncreaseDate!.Value.Year)
                    .Distinct()
                    .OrderBy(y => y)
                    .ToList();

                if (distinctYears.Count == 0)
                {
                    distinctYears.Add(DateTime.Now.Year);
                }

                cboYear.ItemsSource = distinctYears;
                int currentYear = DateTime.Now.Year;
                cboYear.SelectedItem = distinctYears.Contains(currentYear) ? currentYear : distinctYears[0];
            }
            catch
            {
                int currentYear = DateTime.Now.Year;
                cboYear.ItemsSource = new List<int> { currentYear };
                cboYear.SelectedItem = currentYear;
            }

            dpDecisionDate.SelectedDate = DateTime.Today;
            dgCandidates.ItemsSource = _filteredCandidates;
        }

        private bool IsEarlyMode => rbEarly?.IsChecked == true;

        private int SelectedYear => cboYear?.SelectedItem is int y ? y : DateTime.Now.Year;

        private int SelectedHalfYear
        {
            get
            {
                if (cboHalfYear?.SelectedItem is ComboBoxItem item && int.TryParse(item.Tag?.ToString(), out int h))
                    return h;
                return 1;
            }
        }

        private int SelectedEarlyMonths
        {
            get
            {
                if (cboEarlyMonths?.SelectedItem is ComboBoxItem item && int.TryParse(item.Tag?.ToString(), out int m))
                    return m;
                return 3;
            }
        }

        private void RaiseType_Changed(object sender, RoutedEventArgs e)
        {
            if (_isInitializing) return;
            if (pnlRegularPeriod != null && pnlEarlyMonths != null)
            {
                pnlRegularPeriod.Visibility = IsEarlyMode ? Visibility.Collapsed : Visibility.Visible;
                pnlEarlyMonths.Visibility = IsEarlyMode ? Visibility.Visible : Visibility.Collapsed;
            }
            LoadCandidates();
        }

        private void FilterCriteria_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (_isInitializing) return;
            LoadCandidates();
        }

        private void cboEarlyMonths_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_isInitializing || !IsEarlyMode) return;
            int months = SelectedEarlyMonths;
            foreach (var item in _allCandidates)
            {
                DateTime baseDt = item.BaseExpectedDate ?? item.BaseNextSalaryStepDate ?? DateTime.Today;
                item.EffectiveDate = baseDt.AddMonths(-months);
            }
        }

        private void LoadCandidates()
        {
            try
            {
                int year = SelectedYear;
                int half = SelectedHalfYear;
                int earlyMonths = SelectedEarlyMonths;

                using var context = new AppDbContext();
                var specs = context.RankSalarySpecs.AsNoTracking().ToList();
                var personnelList = context.Personnel
                    .AsNoTracking()
                    .Include(p => p.SalaryRecords)
                    .Where(p => string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác")
                    .OrderBy(p => p.Department)
                    .ThenBy(p => p.FullName)
                    .ToList();

                var result = new List<CandidateItem>();

                foreach (var p in personnelList)
                {
                    if (IsEarlyMode)
                    {
                        if (IsContractEmployee(p) || p.ExceedFramePercent > 0 || IsAtMaxSalaryStep(p.CurrentSalaryStep))
                            continue;
                        if (!p.ExpectedSalaryIncreaseDate.HasValue || p.ExpectedSalaryIncreaseDate.Value.Year != year)
                            continue;
                    }
                    else
                    {
                        if (!p.ExpectedSalaryIncreaseDate.HasValue || p.ExpectedSalaryIncreaseDate.Value.Year != year)
                            continue;
                        int m = p.ExpectedSalaryIncreaseDate.Value.Month;
                        if (half == 1 && (m < 1 || m > 6)) continue;
                        if (half == 2 && (m < 7 || m > 12)) continue;
                    }

                    // Check if employee already has a SalaryRecord with DecisionNumber in this year
                    var existingDecisionInYear = p.SalaryRecords?
                        .Where(s => !string.IsNullOrWhiteSpace(s.DecisionNumber) &&
                                    ((s.StartDate.HasValue && s.StartDate.Value.Year == year) ||
                                     (s.SalaryCalculationDate.HasValue && s.SalaryCalculationDate.Value.Year == year)))
                        .OrderByDescending(s => s.StartDate ?? DateTime.MinValue)
                        .ThenByDescending(s => s.Id)
                        .FirstOrDefault();

                    // Compute next step/coefficient/exceed frame
                    ComputeNextSalary(p, specs, out string newStep, out string newCoeffStr, out double newCoeffVal, out double newExceed);

                    DateTime? effectiveDate;
                    bool isBackfillOnly = false;
                    if (!IsEarlyMode)
                    {
                        effectiveDate = p.ExpectedSalaryIncreaseDate ?? new DateTime(year, half == 2 ? 7 : 1, 1);
                    }
                    else
                    {
                        DateTime baseDt = p.ExpectedSalaryIncreaseDate ?? p.NextSalaryStepDate ?? DateTime.Today;
                        effectiveDate = baseDt.AddMonths(-earlyMonths);
                    }

                    var candidate = new CandidateItem
                    {
                        PersonnelId = p.Id,
                        FullName = p.FullName ?? "",
                        Department = p.Department ?? "",
                        RankCode = p.RankCode ?? "",
                        CurrentStep = p.CurrentSalaryStep ?? "",
                        CurrentCoefficient = p.CurrentSalaryCoefficient,
                        CurrentExceedPercent = p.ExceedFramePercent,
                        NewStep = newStep,
                        NewCoefficientStr = newCoeffStr,
                        NewCoefficientVal = newCoeffVal,
                        NewExceedPercent = newExceed,
                        BaseNextSalaryStepDate = p.NextSalaryStepDate,
                        BaseExpectedDate = p.ExpectedSalaryIncreaseDate,
                        EffectiveDate = effectiveDate,
                        IsBackfillOnly = isBackfillOnly,
                        HasExistingDecisionInYear = existingDecisionInYear != null,
                        ExistingDecisionInfo = existingDecisionInYear != null
                            ? $"{existingDecisionInYear.DecisionNumber}" + (string.IsNullOrWhiteSpace(existingDecisionInYear.RaiseType) ? "" : $" ({existingDecisionInYear.RaiseType})")
                            : ""
                    };

                    if (existingDecisionInYear != null)
                    {
                        bool isEarlyDup = string.Equals(existingDecisionInYear.RaiseType, "Trước hạn", StringComparison.OrdinalIgnoreCase);
                        candidate.StatusText = isEarlyDup
                            ? $"Đã có QĐ trước hạn: {existingDecisionInYear.DecisionNumber}"
                            : $"Đã có QĐ năm {year}: {existingDecisionInYear.DecisionNumber}";
                        candidate.StatusBackground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FEF3C7"));
                        candidate.StatusForeground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#B45309"));
                        candidate.IsSelected = false; // Auto-uncheck to avoid duplicate QĐ
                    }
                    else if (isBackfillOnly)
                    {
                        candidate.StatusText = "Chưa có số QĐ (Bổ sung vào quá trình)";
                        candidate.StatusBackground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#E0F2FE"));
                        candidate.StatusForeground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#0369A1"));
                        candidate.IsSelected = !IsEarlyMode;
                    }
                    else
                    {
                        candidate.StatusText = IsEarlyMode ? "Sẵn sàng nâng trước hạn" : "Đến hạn nâng bậc";
                        candidate.StatusBackground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#DCFCE7"));
                        candidate.StatusForeground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#15803D"));
                        candidate.IsSelected = !IsEarlyMode;
                    }

                    result.Add(candidate);
                }

                _allCandidates = result;
                ApplySearchFilter();
            }
            catch (Exception ex)
            {
                new WarningWindow($"Lỗi tải danh sách nhân sự: {ex.Message}", "Lỗi").ShowDialog();
            }
        }

        private static bool IsContractEmployee(Personnel p)
        {
            string dept = (p.Department ?? "").Trim();
            string pos = (p.Position ?? "").Trim();
            return dept.Contains("hợp đồng", StringComparison.OrdinalIgnoreCase) ||
                   pos.Contains("hợp đồng", StringComparison.OrdinalIgnoreCase);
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

        private static void ComputeNextSalary(
            Personnel p,
            List<RankSalarySpec> specs,
            out string newStep,
            out string newCoeffStr,
            out double newCoeffVal,
            out double newExceed)
        {
            newStep = p.CurrentSalaryStep ?? "";
            newCoeffVal = p.CurrentSalaryCoefficient;
            newCoeffStr = newCoeffVal > 0 ? newCoeffVal.ToString("0.##", CultureInfo.InvariantCulture) : "";
            newExceed = p.ExceedFramePercent;

            if (newExceed > 0)
            {
                newExceed += 1;
                return;
            }

            if (!string.IsNullOrWhiteSpace(p.CurrentSalaryStep) && p.CurrentSalaryStep.Contains('/'))
            {
                var parts = p.CurrentSalaryStep.Split('/');
                if (parts.Length == 2 && int.TryParse(parts[0].Trim(), out int cur) && int.TryParse(parts[1].Trim(), out int max))
                {
                    if (cur >= max)
                    {
                        // Đã ở bậc cuối cùng -> bắt đầu hưởng phụ cấp thâm niên vượt khung 5%
                        newExceed = 5;
                        return;
                    }

                    string nextStep = $"{cur + 1}/{max}";
                    newStep = nextStep;

                    var spec = specs.FirstOrDefault(s =>
                        string.Equals(s.RankCode?.Trim(), p.RankCode?.Trim(), StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(s.SalaryStep?.Trim(), nextStep, StringComparison.OrdinalIgnoreCase));

                    if (spec != null && spec.Coefficient > 0)
                    {
                        newCoeffVal = spec.Coefficient;
                        newCoeffStr = newCoeffVal.ToString("0.##", CultureInfo.InvariantCulture);
                    }
                }
            }
        }

        private void ApplySearchFilter()
        {
            string keyword = (txtSearch?.Text ?? "").Trim().ToLowerInvariant();
            _filteredCandidates.Clear();

            var items = string.IsNullOrEmpty(keyword)
                ? _allCandidates
                : _allCandidates.Where(c =>
                    c.FullName.ToLowerInvariant().Contains(keyword) ||
                    c.Department.ToLowerInvariant().Contains(keyword) ||
                    c.RankCode.ToLowerInvariant().Contains(keyword));

            foreach (var item in items)
            {
                _filteredCandidates.Add(item);
            }
            UpdateSummary();
        }

        private void txtSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (_isInitializing) return;
            ApplySearchFilter();
        }

        private void CandidateCheckBox_Click(object sender, RoutedEventArgs e)
        {
            UpdateSummary();
        }

        private void btnSelectEligible_Click(object sender, RoutedEventArgs e)
        {
            foreach (var item in _filteredCandidates)
            {
                item.IsSelected = !item.HasExistingDecisionInYear;
            }
            UpdateSummary();
        }

        private void btnDeselectAll_Click(object sender, RoutedEventArgs e)
        {
            foreach (var item in _filteredCandidates)
            {
                item.IsSelected = false;
            }
            UpdateSummary();
        }

        private void UpdateSummary()
        {
            if (txtSummary == null) return;
            int shown = _filteredCandidates.Count;
            int selected = _allCandidates.Count(c => c.IsSelected);
            txtSummary.Text = $"Hiển thị: {shown} nhân sự | Đã chọn: {selected} nhân sự";
        }

        private void btnCancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }

        private void btnSave_Click(object sender, RoutedEventArgs e)
        {
            string decisionNo = (txtDecisionNumber.Text ?? "").Trim();
            if (string.IsNullOrWhiteSpace(decisionNo))
            {
                new WarningWindow("Vui lòng nhập Số quyết định (VB/QĐ)!", "Thiếu thông tin").ShowDialog();
                txtDecisionNumber.Focus();
                return;
            }

            if (!dpDecisionDate.SelectedDate.HasValue)
            {
                new WarningWindow("Vui lòng chọn Ngày ký quyết định!", "Thiếu thông tin").ShowDialog();
                dpDecisionDate.Focus();
                return;
            }

            var selectedItems = _allCandidates.Where(c => c.IsSelected).ToList();
            if (selectedItems.Count == 0)
            {
                new WarningWindow("Vui lòng tích chọn ít nhất 1 nhân sự để áp dụng quyết định!", "Chưa chọn nhân sự").ShowDialog();
                return;
            }

            var duplicates = selectedItems.Where(c => c.HasExistingDecisionInYear).ToList();
            if (duplicates.Count > 0)
            {
                string names = string.Join(", ", duplicates.Take(5).Select(d => $"{d.FullName} ({d.ExistingDecisionInfo})"));
                if (duplicates.Count > 5) names += $" và {duplicates.Count - 5} người khác";
                var confirm = MessageBox.Show(
                    $"Có {duplicates.Count} nhân sự đã có QĐ nâng lương trong năm {SelectedYear}: {names}.\nBạn có chắc chắn muốn tiếp tục ghi thêm QĐ cho những người này không?",
                    "Cảnh báo trùng quyết định",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Warning);
                if (confirm != MessageBoxResult.Yes) return;
            }

            DateTime decisionDate = dpDecisionDate.SelectedDate.Value;
            string raiseType = IsEarlyMode ? "Trước hạn" : "Thường xuyên";

            try
            {
                using var context = new AppDbContext();
                int updatedCount = 0;

                foreach (var item in selectedItems)
                {
                    var p = context.Personnel
                        .Include(x => x.SalaryRecords)
                        .Include(x => x.LeaveHistories)
                        .FirstOrDefault(x => x.Id == item.PersonnelId);

                    if (p == null) continue;
                    p.SalaryRecords ??= new List<SalaryRecord>();

                    DateTime effectiveDate = (item.EffectiveDate ?? DateTime.Today).Date;

                    var existingAtDate = p.SalaryRecords
                        .FirstOrDefault(s => s.StartDate.HasValue && s.StartDate.Value.Date == effectiveDate);

                    if (existingAtDate != null)
                    {
                        existingAtDate.DecisionNumber = decisionNo;
                        existingAtDate.DecisionDate = decisionDate;
                        existingAtDate.RaiseType = raiseType;
                    }
                    else
                    {
                        // Close previous open SalaryRecord right before effectiveDate
                        var previousRecord = p.SalaryRecords
                            .Where(s => s.StartDate.HasValue && s.StartDate.Value.Date < effectiveDate)
                            .OrderByDescending(s => s.StartDate!.Value)
                            .FirstOrDefault();

                        if (previousRecord != null && (!previousRecord.EndDate.HasValue || previousRecord.EndDate.Value.Date >= effectiveDate))
                        {
                            previousRecord.EndDate = effectiveDate.AddDays(-1);
                        }

                        var newRecord = new SalaryRecord
                        {
                            PersonnelId = p.Id,
                            RankCode = p.RankCode ?? "",
                            SalaryStep = item.NewStep,
                            Coefficient = item.NewCoefficientStr,
                            Percentage = 100,
                            ExceedFramePercent = item.NewExceedPercent,
                            StartDate = effectiveDate,
                            EndDate = null,
                            SalaryCalculationDate = effectiveDate,
                            DecisionNumber = decisionNo,
                            DecisionDate = decisionDate,
                            RaiseType = raiseType
                        };
                        p.SalaryRecords.Add(newRecord);

                        // Update Personnel current salary state & sync next expected raise date
                        p.CurrentSalaryStep = item.NewStep;
                        p.CurrentSalaryCoefficient = item.NewCoefficientVal;
                        p.ExceedFramePercent = item.NewExceedPercent;
                        p.NextSalaryStepDate = effectiveDate;

                        var calcRes = SalaryHelper.CalculateSalaryIncrease(p);
                        p.SalaryIncreaseDelayType = calcRes.DelayType;
                        p.ExpectedSalaryIncreaseDate = calcRes.ExpectedDate;
                    }

                    updatedCount++;
                }

                context.SaveChanges();
                new SuccessWindow($"Đã lưu QĐ \"{decisionNo}\" ({raiseType}) cho {updatedCount} nhân sự!", "Thành công").ShowDialog();
                DialogResult = true;
                Close();
            }
            catch (Exception ex)
            {
                new WarningWindow($"Lỗi khi lưu quyết định: {ex.Message}", "Lỗi").ShowDialog();
            }
        }
    }
}
