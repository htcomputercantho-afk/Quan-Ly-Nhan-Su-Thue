using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using TaxPersonnelManagement.Models;
using TaxPersonnelManagement.Services;

namespace TaxPersonnelManagement.Views
{
    /// <summary>
    /// Hộp thoại tạo mới hoặc cập nhật thông tin chung của một đợt Lịch trực cơ quan.
    /// </summary>
    public partial class DutyScheduleEditDialog : Window
    {
        private readonly int? _scheduleId;
        public int CreatedScheduleId { get; private set; }

        public DutyScheduleEditDialog(DutyScheduleSummaryDto? existing = null)
        {
            InitializeComponent();
            InitCombos();

            if (!PermissionService.HasPermission(PermissionRegistry.DutySchedule_Manage))
            {
                Loaded += (s, e) =>
                {
                    new WarningWindow("Bạn không có quyền tạo hoặc chỉnh sửa đợt lịch trực.", "Từ chối truy cập") { Owner = this }.ShowDialog();
                    Close();
                };
                return;
            }

            if (existing != null)
            {
                _scheduleId = existing.Id;
                txtHeaderTitle.Text = "CẬP NHẬT THÔNG TIN ĐỢT LỊCH TRỰC";
                txtSaveBtn.Text = "Lưu thay đổi";

                txtTitle.Text = existing.Title;
                SelectComboByContent(cboScheduleType, existing.ScheduleType);
                cboMonth.SelectedValue = existing.Month ?? 0;
                txtYear.Text = existing.Year.ToString();
                dpStartDate.SelectedDate = existing.StartDate;
                dpEndDate.SelectedDate = existing.EndDate;
                txtDocumentNumber.Text = existing.DocumentNumber ?? "";
                dpDocumentDate.SelectedDate = existing.DocumentDate;
                txtIssuingUnit.Text = existing.IssuingUnit ?? "";
                txtNote.Text = existing.Note ?? "";
            }
            else
            {
                cboScheduleType.SelectedIndex = 0;
                cboMonth.SelectedValue = DateTime.Now.Month;
                txtYear.Text = DateTime.Now.Year.ToString();
            }
        }

        private class MonthOption
        {
            public int Value { get; set; }
            public string Label { get; set; } = string.Empty;
        }

        private void InitCombos()
        {
            var months = new List<MonthOption> { new MonthOption { Value = 0, Label = "-- Không chọn --" } };
            for (int m = 1; m <= 12; m++)
                months.Add(new MonthOption { Value = m, Label = $"Tháng {m}" });

            cboMonth.ItemsSource = months;
            cboMonth.DisplayMemberPath = nameof(MonthOption.Label);
            cboMonth.SelectedValuePath = nameof(MonthOption.Value);
        }

        private static void SelectComboByContent(ComboBox combo, string? value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                combo.SelectedIndex = 0;
                return;
            }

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
            if (e.LeftButton == MouseButtonState.Pressed)
                DragMove();
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_Manage, "Lưu thông tin đợt lịch trực"))
                return;

            string title = txtTitle.Text.Trim();
            if (string.IsNullOrWhiteSpace(title))
            {
                new WarningWindow("Vui lòng nhập Tên đợt lịch trực.", "Thiếu thông tin") { Owner = this }.ShowDialog();
                txtTitle.Focus();
                return;
            }

            if (!int.TryParse(txtYear.Text.Trim(), out int year) || year < 2000 || year > 2100)
            {
                new WarningWindow("Năm áp dụng không hợp lệ (nhập năm từ 2000 đến 2100).", "Dữ liệu không hợp lệ") { Owner = this }.ShowDialog();
                txtYear.Focus();
                return;
            }

            DateTime? startDate = dpStartDate.SelectedDate?.Date;
            DateTime? endDate = dpEndDate.SelectedDate?.Date;
            if (startDate.HasValue && endDate.HasValue && endDate.Value < startDate.Value)
            {
                new WarningWindow("Ngày kết thúc không được nhỏ hơn Ngày bắt đầu.", "Dữ liệu không hợp lệ") { Owner = this }.ShowDialog();
                return;
            }

            string scheduleType = (cboScheduleType.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Thứ 7";
            int? month = cboMonth.SelectedValue is int m && m > 0 ? m : null;

            var request = new DutyScheduleUpsertRequest
            {
                Title = title,
                ScheduleType = scheduleType,
                Month = month,
                Year = year,
                StartDate = startDate,
                EndDate = endDate,
                DocumentNumber = txtDocumentNumber.Text.Trim(),
                DocumentDate = dpDocumentDate.SelectedDate?.Date,
                IssuingUnit = txtIssuingUnit.Text.Trim(),
                InputSource = "Manual",
                Note = txtNote.Text.Trim()
            };

            try
            {
                if (_scheduleId.HasValue)
                {
                    DutyScheduleService.UpdateScheduleInfo(_scheduleId.Value, request, replaceSourceFile: false);
                    CreatedScheduleId = _scheduleId.Value;
                }
                else
                {
                    CreatedScheduleId = DutyScheduleService.CreateSchedule(request);
                }

                DialogResult = true;
                Close();
            }
            catch (Exception ex)
            {
                new WarningWindow($"Không thể lưu thông tin đợt lịch trực:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
            }
        }
    }
}
