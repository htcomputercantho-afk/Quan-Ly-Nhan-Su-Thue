using TaxPersonnelManagement.Services;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Microsoft.EntityFrameworkCore;
using TaxPersonnelManagement.Data;
using TaxPersonnelManagement.Models;

namespace TaxPersonnelManagement.Views
{
    public partial class PersonnelListView : UserControl
    {
        private string _currentCardFilter = "All";
        private bool _isInitializing = true;

        // Pagination
        private List<Personnel> _fullFilteredList = new List<Personnel>();
        private int _currentPage = 1;
        private const int PageSize = 20;
        private int _totalPages = 1;
        private System.Windows.Threading.DispatcherTimer? _searchDebounceTimer;
        private double? _savedScrollOffset = null; // Ghi nhớ vị trí cuộn trước khi update

        public int? TargetPersonnelId { get; set; }

        /// <summary>
        /// True khi UserControl đủ hẹp để hiển 3 nút riêng lế (Full HD);
        /// False khi màn nhỏ - thu gọn vào menu ⋮.
        /// </summary>
        public static readonly DependencyProperty IsCompactProperty =
            DependencyProperty.Register(nameof(IsCompact), typeof(bool), typeof(PersonnelListView),
                new PropertyMetadata(false));

        public bool IsCompact
        {
            get => (bool)GetValue(IsCompactProperty);
            set => SetValue(IsCompactProperty, value);
        }

        public PersonnelListView()
        {
            try
            {
                InitializeComponent();
                ApplyAuthorization();
                LoadDepartments();
                
                // Set up search debounce timer (300ms)
                _searchDebounceTimer = new System.Windows.Threading.DispatcherTimer();
                _searchDebounceTimer.Interval = TimeSpan.FromMilliseconds(300);
                _searchDebounceTimer.Tick += (s, e) =>
                {
                    _searchDebounceTimer.Stop();
                    LoadData(txtSearch.Text);
                };

                LoadData();

                // Responsive: kiểm tra ngay khi load và mỗi khi resize
                this.Loaded += (s, e) =>
                {
                    IsCompact = this.ActualWidth < 1200;
                    ApplyCompactMode();
                    if (TargetPersonnelId.HasValue)
                    {
                        Dispatcher.BeginInvoke(new Action(() =>
                        {
                            RestoreScrollAndSelection();
                        }), System.Windows.Threading.DispatcherPriority.Loaded);
                    }
                };
                this.SizeChanged += (s, e) => { IsCompact = e.NewSize.Width < 1200; ApplyCompactMode(); };
                _isInitializing = false;
            }
            catch (Exception ex)
            {
                string msg = ex.Message;
                if (ex.InnerException != null) msg += "\nInner: " + ex.InnerException.Message;
                MessageBox.Show("Lỗi khởi tạo PersonnelListView:\n" + msg, "Lỗi Debug", MessageBoxButton.OK, MessageBoxImage.Error);
                throw;
            }
        }


        private void ApplyAuthorization()
        {
            btnAdd.Visibility = PermissionService.HasPermission(PermissionRegistry.Personnel_Add) ? Visibility.Visible : Visibility.Collapsed;
            btnImportExcel.Visibility = PermissionService.HasPermission(PermissionRegistry.Personnel_Import) ? Visibility.Visible : Visibility.Collapsed;
            btnExportExcel.Visibility = PermissionService.HasPermission(PermissionRegistry.Personnel_Export) ? Visibility.Visible : Visibility.Collapsed;
        }

        /// <summary>
        /// Thu nhỏ phần header + KPI khi màn nhỏ để bảng danh sách được hiện nhiều dòng hơn.
        /// </summary>
        private void ApplyCompactMode()
        {
            if (wpKPIRow == null || cardTotal == null || cardMaternity == null || cardSick == null || cardLeave == null || cardConvalescence == null || cardUnpaidLeave == null) return;
            bool c = IsCompact;

            // ── Margin top section ──────────────────────────────
            // Tăng nhẹ Top margin từ 6 lên 12 để hint của ComboBox (Outlined) không bị cắt
            spTopContent.Margin = c ? new Thickness(10, 12, 10, 4) : new Thickness(15, 18, 15, 10);
            wpKPIRow.Margin = c ? new Thickness(0, 0, 0, 2) : new Thickness(0, 0, 0, 10);
            wpToolbarRow.Margin = c ? new Thickness(0, 2, 0, 4) : new Thickness(0, 10, 0, 10);

            // ── Subtitle: Thu nhỏ thay vì ẩn hoàn toàn nếu user muốn thấy "Tiêu đề"
            txtSubtitle.Visibility = c ? Visibility.Collapsed : Visibility.Visible;

            // ── KPI Cards: height + auto width ──────────────────
            double cardH = c ? 56 : 95;

            cardTotal.Height = cardH;
            cardMaternity.Height = cardH;
            cardSick.Height = cardH;
            cardLeave.Height = cardH;
            cardConvalescence.Height = cardH;
            cardUnpaidLeave.Height = cardH;

            // Xóa fixed Width / MinWidth để Grid tự co giãn đều 6 thẻ trên cùng 1 hàng
            cardTotal.ClearValue(FrameworkElement.WidthProperty);
            cardTotal.ClearValue(FrameworkElement.MinWidthProperty);
            cardTotal.ClearValue(FrameworkElement.MaxWidthProperty);

            cardMaternity.ClearValue(FrameworkElement.WidthProperty);
            cardMaternity.ClearValue(FrameworkElement.MinWidthProperty);
            cardMaternity.ClearValue(FrameworkElement.MaxWidthProperty);

            cardSick.ClearValue(FrameworkElement.WidthProperty);
            cardSick.ClearValue(FrameworkElement.MinWidthProperty);
            cardSick.ClearValue(FrameworkElement.MaxWidthProperty);

            cardLeave.ClearValue(FrameworkElement.WidthProperty);
            cardLeave.ClearValue(FrameworkElement.MinWidthProperty);
            cardLeave.ClearValue(FrameworkElement.MaxWidthProperty);

            cardConvalescence.ClearValue(FrameworkElement.WidthProperty);
            cardConvalescence.ClearValue(FrameworkElement.MinWidthProperty);
            cardConvalescence.ClearValue(FrameworkElement.MaxWidthProperty);

            cardUnpaidLeave.ClearValue(FrameworkElement.WidthProperty);
            cardUnpaidLeave.ClearValue(FrameworkElement.MinWidthProperty);
            cardUnpaidLeave.ClearValue(FrameworkElement.MaxWidthProperty);

            // ── Ẩn/hiện icon bên trong card ────────────────────
            if (iconTotal != null) iconTotal.Visibility = c ? Visibility.Collapsed : Visibility.Visible;
            if (iconMaternity != null) iconMaternity.Visibility = c ? Visibility.Collapsed : Visibility.Visible;
            if (iconSick != null) iconSick.Visibility = c ? Visibility.Collapsed : Visibility.Visible;
            if (iconLeave != null) iconLeave.Visibility = c ? Visibility.Collapsed : Visibility.Visible;
            if (iconConvalescence != null) iconConvalescence.Visibility = c ? Visibility.Collapsed : Visibility.Visible;
            if (iconUnpaidLeave != null) iconUnpaidLeave.Visibility = c ? Visibility.Collapsed : Visibility.Visible;

            // ── Thu nhỏ font chữ số và label ───────────────────
            double numFont = c ? 18 : 24;
            double lblFont = c ? 10 : 12;
            if (txtTotalCount != null) txtTotalCount.FontSize = numFont;
            if (lblTotal != null) lblTotal.FontSize = lblFont;
            if (txtMaternityCount != null) txtMaternityCount.FontSize = numFont;
            if (lblMaternity != null) lblMaternity.FontSize = lblFont;
            if (txtSickCount != null) txtSickCount.FontSize = numFont;
            if (lblSick != null) lblSick.FontSize = lblFont;
            if (txtLeaveCount != null) txtLeaveCount.FontSize = numFont;
            if (lblLeave != null) lblLeave.FontSize = lblFont;
            if (txtConvalescenceCount != null) txtConvalescenceCount.FontSize = numFont;
            if (lblConvalescence != null) lblConvalescence.FontSize = lblFont;
            if (txtUnpaidLeaveCount != null) txtUnpaidLeaveCount.FontSize = numFont;
            if (lblUnpaidLeave != null) lblUnpaidLeave.FontSize = lblFont;
        }

        private void EditOnly_Loaded(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.HasPermission(PermissionRegistry.Personnel_Edit) && sender is FrameworkElement element)
            {
                element.Visibility = Visibility.Collapsed;
            }
        }

        private void DeleteOnly_Loaded(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.HasPermission(PermissionRegistry.Personnel_Delete) && sender is FrameworkElement element)
            {
                element.Visibility = Visibility.Collapsed;
            }
        }

        private void AdminOnly_Loaded(object sender, RoutedEventArgs e)
        {
            DeleteOnly_Loaded(sender, e);
        }

        private void LoadDepartments()
        {
            var deptOrder = new System.Collections.Generic.List<string> {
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

            using (var context = new AppDbContext())
            {
                var allDepts = context.Departments
                                      .Select(d => d.Name)
                                      .Where(x => !string.IsNullOrEmpty(x))
                                      .Distinct()
                                      .ToList()
                                      .OrderBy(x =>
                                      {
                                          int idx = deptOrder.FindIndex(d => d.Equals(x, StringComparison.OrdinalIgnoreCase));
                                          return idx == -1 ? 999 : idx;
                                      })
                                      .ThenBy(x => x)
                                      .ToList();

                allDepts.Insert(0, "Tất cả bộ phận");
                cbDepartmentFilter.ItemsSource = allDepts;
                cbDepartmentFilter.SelectedIndex = 0;
            }
        }

        public void LoadData(string search = "")
        {
            using (var context = new AppDbContext())
            {
                var query = context.Personnel
                                   .AsNoTracking()
                                   .Include(p => p.LeaveHistories)
                                   .Include(p => p.SalaryRecords)
                                   .Include(p => p.PersonnelDegrees)
                                   .AsQueryable();

                if (cbDepartmentFilter.SelectedItem is string dept && dept != "Tất cả bộ phận")
                {
                    query = query.Where(p => p.Department == dept);
                }

                if (cbStatusFilter != null && cbStatusFilter.SelectedItem is ComboBoxItem statusItem)
                {
                    string status = statusItem.Content?.ToString() ?? "";
                    if (status != "Tất cả trạng thái")
                    {
                        if (status == "Đang công tác")
                        {
                            query = query.Where(p => string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác");
                        }
                        else
                        {
                            query = query.Where(p => p.Status == status);
                        }
                    }
                }

                var allPersonnel = query.ToList();

                if (!string.IsNullOrEmpty(search))
                {
                    allPersonnel = allPersonnel.Where(p =>
                        TaxPersonnelManagement.Helpers.SearchHelper.IsMatch(p.FullName, search) ||
                        TaxPersonnelManagement.Helpers.SearchHelper.IsMatch(p.Department, search)
                    ).ToList();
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

                var list = allPersonnel.AsEnumerable()
                                .OrderBy(p =>
                                {
                                    string dept2 = (p.Department ?? "").Trim();
                                    int index = deptOrder.FindIndex(d => d.Equals(dept2, StringComparison.OrdinalIgnoreCase));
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

                txtTotalCount.Text = list.Count.ToString();

                var now = DateTime.Now.Date;

                int maternity = list.Count(p => p.LeaveHistories != null &&
                                                p.LeaveHistories.Any(l => (l.LeaveType == "Thai sản" || l.LeaveType == "Nghỉ thai sản") &&
                                                                          l.StartDate <= now && (l.EndDate == null || l.EndDate >= now)));
                txtMaternityCount.Text = maternity.ToString();

                int sick = list.Count(p => p.LeaveHistories != null &&
                                           p.LeaveHistories.Any(l => (l.LeaveType == "Nghỉ ốm" || l.LeaveType.Contains("ốm")) &&
                                                                      l.StartDate <= now && (l.EndDate == null || l.EndDate >= now)));
                txtSickCount.Text = sick.ToString();

                int leave = list.Count(p => p.LeaveHistories != null &&
                                            p.LeaveHistories.Any(l => l.LeaveType == "Phép năm" &&
                                                                      l.StartDate <= now && (l.EndDate == null || l.EndDate >= now)));
                txtLeaveCount.Text = leave.ToString();

                int convalescence = list.Count(p => p.LeaveHistories != null &&
                                                    p.LeaveHistories.Any(l => (l.LeaveType == "Dưỡng sức" || l.LeaveType.Contains("dưỡng sức", StringComparison.OrdinalIgnoreCase)) &&
                                                                              l.StartDate <= now && (l.EndDate == null || l.EndDate >= now)));
                txtConvalescenceCount.Text = convalescence.ToString();

                int unpaid = list.Count(p => p.LeaveHistories != null &&
                                             p.LeaveHistories.Any(l => (l.LeaveType == "Không lương" ||
                                                                       l.LeaveType == "Nghỉ không lương" ||
                                                                       l.LeaveType.Contains("không lương", StringComparison.OrdinalIgnoreCase)) &&
                                                                       l.StartDate <= now && (l.EndDate == null || l.EndDate >= now)));
                txtUnpaidLeaveCount.Text = unpaid.ToString();

                var displayList = list.AsEnumerable();
                if (_currentCardFilter == "Maternity")
                {
                    displayList = displayList.Where(p => p.LeaveHistories != null &&
                                                    p.LeaveHistories.Any(l => (l.LeaveType == "Thai sản" || l.LeaveType == "Nghỉ thai sản") &&
                                                                              l.StartDate <= now && (l.EndDate == null || l.EndDate >= now)));
                }
                else if (_currentCardFilter == "Sick")
                {
                    displayList = displayList.Where(p => p.LeaveHistories != null &&
                                                    p.LeaveHistories.Any(l => (l.LeaveType == "Nghỉ ốm" || l.LeaveType.Contains("ốm")) &&
                                                                              l.StartDate <= now && (l.EndDate == null || l.EndDate >= now)));
                }
                else if (_currentCardFilter == "Leave")
                {
                    displayList = displayList.Where(p => p.LeaveHistories != null &&
                                                    p.LeaveHistories.Any(l => l.LeaveType == "Phép năm" &&
                                                                              l.StartDate <= now && (l.EndDate == null || l.EndDate >= now)));
                }
                else if (_currentCardFilter == "Convalescence")
                {
                    displayList = displayList.Where(p => p.LeaveHistories != null &&
                                                    p.LeaveHistories.Any(l => (l.LeaveType == "Dưỡng sức" || l.LeaveType.Contains("dưỡng sức", StringComparison.OrdinalIgnoreCase)) &&
                                                                              l.StartDate <= now && (l.EndDate == null || l.EndDate >= now)));
                }
                else if (_currentCardFilter == "UnpaidLeave")
                {
                    displayList = displayList.Where(p => p.LeaveHistories != null &&
                                                    p.LeaveHistories.Any(l => (l.LeaveType == "Không lương" ||
                                                                              l.LeaveType == "Nghỉ không lương" ||
                                                                              l.LeaveType.Contains("không lương", StringComparison.OrdinalIgnoreCase)) &&
                                                                              l.StartDate <= now && (l.EndDate == null || l.EndDate >= now)));
                }

                // Khi đang lọc theo thẻ nghỉ: sắp xếp người sắp đi làm lại sớm nhất lên đầu
                if (_currentCardFilter != "All")
                {
                    displayList = displayList.OrderBy(p =>
                    {
                        // Lấy lịch nghỉ đang active (StartDate <= hôm nay <= EndDate)
                        var activeLeave = p.LeaveHistories?
                            .Where(l => l.StartDate <= now && (l.EndDate == null || l.EndDate >= now))
                            .OrderBy(l => l.EndDate ?? DateTime.MaxValue)
                            .FirstOrDefault();
                        // Người có EndDate null (chưa xác định ngày về) → xuống cuối
                        return activeLeave?.EndDate ?? DateTime.MaxValue;
                    });
                }

                _fullFilteredList = displayList.ToList();

                if (TargetPersonnelId.HasValue)
                {
                    int index = _fullFilteredList.FindIndex(p => p.Id == TargetPersonnelId.Value);
                    if (index != -1)
                    {
                        _currentPage = (index / PageSize) + 1;
                    }
                }
                else
                {
                    _currentPage = 1;
                }

                ApplyPagination();
            }
        }

        private void ApplyPagination()
        {
            int totalItems = _fullFilteredList.Count;
            _totalPages = Math.Max(1, (int)Math.Ceiling((double)totalItems / PageSize));

            if (_currentPage > _totalPages) _currentPage = _totalPages;
            if (_currentPage < 1) _currentPage = 1;

            var pageItems = _fullFilteredList
                .Skip((_currentPage - 1) * PageSize)
                .Take(PageSize)
                .ToList();

            int startIndex = (_currentPage - 1) * PageSize;
            for (int i = 0; i < pageItems.Count; i++)
            {
                pageItems[i].STT = startIndex + i + 1;
            }

            dgPersonnel.ItemsSource = pageItems;

            // Handle Target Selection and Scroll
            if (TargetPersonnelId.HasValue)
            {
                Dispatcher.BeginInvoke(new Action(() =>
                {
                    RestoreScrollAndSelection();
                }), System.Windows.Threading.DispatcherPriority.Background);
            }

            if (totalItems == 0)
            {
                txtPagingInfo.Text = "Không có dữ liệu";
                txtPageInfo.Text = "0 / 0";
            }
            else
            {
                int from = startIndex + 1;
                int to = startIndex + pageItems.Count;
                txtPagingInfo.Text = $"Hiển thị {from} - {to} trên {totalItems} nhân viên";
                txtPageInfo.Text = $"{_currentPage} / {_totalPages}";
            }

            btnPrevPage.IsEnabled = _currentPage > 1;
            btnNextPage.IsEnabled = _currentPage < _totalPages;

            // Scroll DataGrid to top on page change (only if not restoring scroll/target)
            if (pageItems.Count > 0 && !TargetPersonnelId.HasValue)
            {
                dgPersonnel.ScrollIntoView(pageItems[0]);
            }
        }

        private void btnPrevPage_Click(object sender, RoutedEventArgs e)
        {
            if (_currentPage > 1)
            {
                _currentPage--;
                ApplyPagination();
            }
        }

        private void btnNextPage_Click(object sender, RoutedEventArgs e)
        {
            if (_currentPage < _totalPages)
            {
                _currentPage++;
                ApplyPagination();
            }
        }

        private void cbDepartmentFilter_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_isInitializing) return;
            LoadData(txtSearch?.Text ?? "");
        }

        private void cbStatusFilter_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_isInitializing) return;
            if (cbStatusFilter != null)
            {
                LoadData(txtSearch?.Text ?? "");
            }
        }

        private void UpdateCardVisuals()
        {
            cardTotal.Opacity = _currentCardFilter == "All" ? 1.0 : 0.6;
            cardMaternity.Opacity = _currentCardFilter == "Maternity" ? 1.0 : 0.6;
            cardSick.Opacity = _currentCardFilter == "Sick" ? 1.0 : 0.6;
            cardLeave.Opacity = _currentCardFilter == "Leave" ? 1.0 : 0.6;
            cardConvalescence.Opacity = _currentCardFilter == "Convalescence" ? 1.0 : 0.6;
            cardUnpaidLeave.Opacity = _currentCardFilter == "UnpaidLeave" ? 1.0 : 0.6;
        }

        private void cardTotal_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            _currentCardFilter = "All";
            UpdateCardVisuals();
            LoadData(txtSearch.Text);
        }

        private void cardMaternity_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            _currentCardFilter = "Maternity";
            UpdateCardVisuals();
            LoadData(txtSearch.Text);
        }

        private void cardSick_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            _currentCardFilter = "Sick";
            UpdateCardVisuals();
            LoadData(txtSearch.Text);
        }

        private void cardLeave_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            _currentCardFilter = "Leave";
            UpdateCardVisuals();
            LoadData(txtSearch.Text);
        }

        private void cardConvalescence_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            _currentCardFilter = "Convalescence";
            UpdateCardVisuals();
            LoadData(txtSearch.Text);
        }

        private void cardUnpaidLeave_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            _currentCardFilter = "UnpaidLeave";
            UpdateCardVisuals();
            LoadData(txtSearch?.Text ?? "");
        }

        private void txtSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (_searchDebounceTimer != null)
            {
                _searchDebounceTimer.Stop();
                _searchDebounceTimer.Start();
            }
            else
            {
                LoadData(txtSearch.Text);
            }
        }

        private void btnAdd_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Personnel_Add, "Thêm mới hồ sơ cán bộ")) return;
            if (Application.Current.MainWindow is MainWindow mw)
            {
                _savedScrollOffset = null; // Thêm mới thì không khôi phục cuộn
                mw.NavigateToPersonnelDetail(null);
            }
        }

        /// <summary>
        /// Mở ContextMenu khi bấm nút ⋮ (DotsVertical).
        /// </summary>
        private void btnActionMenu_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.ContextMenu != null)
            {
                btn.ContextMenu.PlacementTarget = btn;
                btn.ContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom;
                btn.ContextMenu.IsOpen = true;
            }
        }

        private void btnEdit_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Personnel_Edit, "Chỉnh sửa hồ sơ cán bộ")) return;

            int? id = sender is Button btn ? btn.Tag as int?
                     : sender is MenuItem mi ? mi.Tag as int? : null;
            if (id == null) return;

            // Lưu lại vị trí cuộn hiện tại trước khi chuyển hướng sang màn hình update
            var scrollViewer = FindVisualChild<ScrollViewer>(dgPersonnel);
            if (scrollViewer != null)
            {
                _savedScrollOffset = scrollViewer.VerticalOffset;
            }

            using (var context = new AppDbContext())
            {
                var p = context.Personnel.Include(p => p.LeaveHistories).Include(p => p.SalaryRecords).Include(p => p.EvaluationRecords).Include(p => p.PersonnelDegrees).FirstOrDefault(x => x.Id == id);
                if (p != null)
                {
                    if (Application.Current.MainWindow is MainWindow mw)
                        mw.NavigateToPersonnelDetail(p);
                }
            }
        }

        private void btnDelete_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Personnel_Delete, "Xóa hồ sơ cán bộ")) return;
            int? id = sender is Button btn ? btn.Tag as int?
                     : sender is MenuItem mi ? mi.Tag as int? : null;
            if (id == null) return;

            var dialog = new ConfirmDialog("Bạn có chắc muốn xóa nhân sự này?");
            if (dialog.ShowDialog() == true)
            {
                using (var context = new AppDbContext())
                {
                    var p = context.Personnel.Find(id);
                    if (p != null)
                    {
                        context.Personnel.Remove(p);
                        context.SaveChanges();
                        LoadData();
                        LoadDepartments();
                    }
                }
            }
        }

        private void btnView_Click(object sender, RoutedEventArgs e)
        {
            int? id = sender is Button btn ? btn.Tag as int?
                     : sender is MenuItem mi ? mi.Tag as int? : null;
            if (id == null) return;

            using (var context = new AppDbContext())
            {
                var p = context.Personnel.Include(p => p.LeaveHistories).Include(p => p.SalaryRecords).Include(p => p.EvaluationRecords).Include(p => p.PersonnelDegrees).FirstOrDefault(x => x.Id == id);
                if (p != null)
                {
                    var dialog = new PersonnelProfileDialog(p);
                    dialog.ShowDialog();
                }
            }
        }

        private async void btnExportExcel_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Personnel_Export, "Xuất danh sách cán bộ ra file Excel")) return;

            if (_fullFilteredList != null && _fullFilteredList.Any())
            {
                var dlg = new Microsoft.Win32.SaveFileDialog();
                dlg.FileName = _currentCardFilter switch
                {
                    "Maternity" => $"DanhSach_NghiThaiSan_{DateTime.Now:yyyyMMdd}",
                    "Sick" => $"DanhSach_NghiOm_{DateTime.Now:yyyyMMdd}",
                    "Leave" => $"DanhSach_NghiPhep_{DateTime.Now:yyyyMMdd}",
                    "Convalescence" => $"DanhSach_NghiDuongSuc_{DateTime.Now:yyyyMMdd}",
                    "UnpaidLeave" => $"DanhSach_NghiKhongLuong_{DateTime.Now:yyyyMMdd}",
                    _ => $"DanhSach_NhanSu_Full_{DateTime.Now:yyyyMMdd}"
                };
                dlg.DefaultExt = ".xlsx";
                dlg.Filter = "Excel Documents (.xlsx)|*.xlsx";

                if (dlg.ShowDialog() == true)
                {
                    string filePath = dlg.FileName;
                    LoadingOverlay.Visibility = Visibility.Visible;
                    try
                    {
                        await Task.Run(() =>
                        {
                            TaxPersonnelManagement.Services.ExcelExporter.Export(_fullFilteredList, filePath);
                        });

                        LoadingOverlay.Visibility = Visibility.Collapsed;
                        var success = new SuccessWindow("Xuất Excel thành công!", null, filePath, true);
                        if (Window.GetWindow(this) is Window parent) success.Owner = parent;
                        success.ShowDialog();
                    }
                    catch (Exception ex)
                    {
                        LoadingOverlay.Visibility = Visibility.Collapsed;
                        MessageBox.Show("Lỗi xuất Excel: " + ex.Message, "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
                    }
                }
            }
        }

        private async void btnImportExcel_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(Window.GetWindow(this), PermissionRegistry.Personnel_Import, "Nhập danh sách cán bộ từ file Excel")) return;

            var dlg = new Microsoft.Win32.OpenFileDialog();
            dlg.DefaultExt = ".xlsx";
            dlg.Filter = "Excel Documents (.xlsx)|*.xlsx";

            if (dlg.ShowDialog() == true)
            {
                try
                {
                    // Hiện hiệu ứng loading
                    LoadingOverlay.Visibility = Visibility.Visible;

                    // Đọc file Excel ở luồng nền (background thread)
                    var importedData = await Task.Run(() => TaxPersonnelManagement.Services.ExcelImporter.Import(dlg.FileName));

                    // Ẩn hiệu ứng loading
                    LoadingOverlay.Visibility = Visibility.Collapsed;

                    if (importedData != null && importedData.Any())
                    {
                        // Lấy danh sách CCCD đã tồn tại trong DB để kiểm tra trùng
                        List<string> existingIds;
                        using (var context = new AppDbContext())
                        {
                            existingIds = context.Personnel
                                .Where(p => !string.IsNullOrEmpty(p.IdentityCardNumber))
                                .Select(p => p.IdentityCardNumber!)
                                .ToList();
                        }

                        // Lọc những người chưa có trong DB (dựa trên CCCD)
                        var newData = importedData.Where(p =>
                            string.IsNullOrEmpty(p.IdentityCardNumber) ||
                            !existingIds.Contains(p.IdentityCardNumber)
                        ).ToList();

                        int skippedCount = importedData.Count - newData.Count;

                        if (newData.Count == 0)
                        {
                            var info = new SuccessWindow($"Toàn bộ {importedData.Count} người trong file đã có trong hệ thống.", "Không có dữ liệu mới");
                            if (Window.GetWindow(this) is Window p1) info.Owner = p1;
                            info.ShowDialog();
                            return;
                        }

                        var confirmMsg = $"Tìm thấy {importedData.Count} nhân sự. Trong đó:\n" +
                                        $"- {newData.Count} nhân sự mới\n" +
                                        $"- {skippedCount} nhân sự đã tồn tại (sẽ bỏ qua)\n\n" +
                                        "Bạn có muốn tiếp tục nhập không?";

                        var confirmDialog = new ConfirmDialog(confirmMsg);
                        if (confirmDialog.ShowDialog() == true)
                        {
                            LoadingOverlay.Visibility = Visibility.Visible;

                            await Task.Run(() =>
                            {
                                using (var context = new AppDbContext())
                                {
                                    context.Personnel.AddRange(newData);
                                    context.SaveChanges();
                                }
                            });

                            LoadingOverlay.Visibility = Visibility.Collapsed;

                            LoadData();
                            LoadDepartments();

                            var success = new SuccessWindow($"Đã nhập thành công {newData.Count} nhân sự mới!", skippedCount > 0 ? $"Đã bỏ qua {skippedCount} người trùng." : "");
                            if (Window.GetWindow(this) is Window parent) success.Owner = parent;
                            success.ShowDialog();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Không tìm thấy dữ liệu hợp lệ trong file Excel.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                }
                catch (Exception ex)
                {
                    LoadingOverlay.Visibility = Visibility.Collapsed;
                    MessageBox.Show("Lỗi nhập Excel: " + ex.Message, "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        /// <summary>
        /// Dynamically adjusts the HỌ VÀ TÊN column width so it fills leftover space
        /// on large screens (no blank filler column), while reverting to MinWidth on small
        /// screens so WPF's built-in horizontal scrollbar handles overflow.
        /// </summary>
        private void dgPersonnel_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            if (dgPersonnel.Columns.Count < 2) return;

            // Total width of all fixed columns: STT + THÔNG TIN + BỘ PHẬN + LIÊN HỆ + HÀNH ĐỘNG
            const double fixedColumnsTotal = 60 + 200 + 250 + 300 + 140; // = 950
            const double nameMinWidth = 280;
            const double scrollBarBuffer = 20; // account for vertical scrollbar

            double available = dgPersonnel.ActualWidth - scrollBarBuffer;
            double nameWidth = Math.Max(nameMinWidth, available - fixedColumnsTotal);

            dgPersonnel.Columns[1].Width = new DataGridLength(nameWidth);
        }

        private void RestoreScrollAndSelection()
        {
            if (!TargetPersonnelId.HasValue) return;

            var pageItems = dgPersonnel.ItemsSource as List<Personnel>;
            if (pageItems == null) return;

            var targetItem = pageItems.FirstOrDefault(p => p.Id == TargetPersonnelId.Value);
            if (targetItem == null)
            {
                // Target item not found in the current page, clear target and saved offset
                TargetPersonnelId = null;
                _savedScrollOffset = null;
                return;
            }

            dgPersonnel.SelectedItem = targetItem;
            dgPersonnel.UpdateLayout();

            var scrollViewer = FindVisualChild<ScrollViewer>(dgPersonnel);
            if (scrollViewer != null)
            {
                if (_savedScrollOffset.HasValue)
                {
                    scrollViewer.ScrollToVerticalOffset(_savedScrollOffset.Value);
                    _savedScrollOffset = null; // Clear offset since we successfully restored it
                }
                else
                {
                    dgPersonnel.ScrollIntoView(targetItem);
                    dgPersonnel.UpdateLayout();
                    int itemIndex = dgPersonnel.Items.IndexOf(targetItem);
                    if (itemIndex != -1)
                    {
                        scrollViewer.ScrollToVerticalOffset(Math.Max(0, itemIndex - 1));
                    }
                }
                TargetPersonnelId = null; // Clear target only when we successfully restored scroll/viewport
            }
        }

        private T? FindVisualChild<T>(DependencyObject obj) where T : DependencyObject
        {
            for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(obj); i++)
            {
                DependencyObject child = System.Windows.Media.VisualTreeHelper.GetChild(obj, i);
                if (child != null && child is T t)
                    return t;
                else if (child != null)
                {
                    T? childOfChild = FindVisualChild<T>(child);
                    if (childOfChild != null)
                        return childOfChild;
                }
            }
            return null;
        }
    }
}
