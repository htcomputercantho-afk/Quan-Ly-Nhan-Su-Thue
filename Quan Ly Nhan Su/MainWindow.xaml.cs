using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Windows;







using System.Windows.Controls;







using System.Windows.Media;







using System.Windows.Navigation;







using Microsoft.EntityFrameworkCore;







using TaxPersonnelManagement.Data;







using TaxPersonnelManagement.Models;







using TaxPersonnelManagement.Services;







using TaxPersonnelManagement.Views;















namespace TaxPersonnelManagement







{







    public partial class MainWindow : Window







    {







        private User? _currentUser;







        private PersonnelDetailView? _personnelDetailCache;







        private DashboardView? _dashboardCache;







        private StatisticsView? _statisticsCache;







        private PlanningManagementView? _planningCache;







        private RotationManagementView? _rotationCache;







        private DutyAssignmentView? _dutyAssignmentCache;
        private DutyScheduleView? _dutyScheduleCache;







        private SalaryListView? _salaryCache;







        private AnnualIncomeView? _annualIncomeCache;







        private LeaveDetailView? _leaveDetailCache;







        private PositionDurationView? _positionDurationCache;







        private EmulationRewardView? _emulationRewardCache;







        private EvaluationListView? _evaluationCache;







        private TrainingListView? _trainingCache;







        private UserListView? _userListCache;







        private BackupRestoreView? _backupRestoreCache;







        private RoleManagementView? _roleManagementCache;
        private readonly List<object> _recentCachedViews = new();
        private System.Windows.Threading.DispatcherTimer? _memoryTrimTimer;

        private const int MaxCachedViewsInMemory = 3;

        private void ClearCacheReference(object view)
        {
            if (ReferenceEquals(view, _statisticsCache)) _statisticsCache = null;
            else if (ReferenceEquals(view, _planningCache)) _planningCache = null;
            else if (ReferenceEquals(view, _rotationCache)) _rotationCache = null;
            else if (ReferenceEquals(view, _dutyAssignmentCache)) _dutyAssignmentCache = null;
            else if (ReferenceEquals(view, _dutyScheduleCache)) _dutyScheduleCache = null;
            else if (ReferenceEquals(view, _salaryCache)) _salaryCache = null;
            else if (ReferenceEquals(view, _annualIncomeCache)) _annualIncomeCache = null;
            else if (ReferenceEquals(view, _leaveDetailCache)) _leaveDetailCache = null;
            else if (ReferenceEquals(view, _positionDurationCache)) _positionDurationCache = null;
            else if (ReferenceEquals(view, _emulationRewardCache)) _emulationRewardCache = null;
            else if (ReferenceEquals(view, _evaluationCache)) _evaluationCache = null;
            else if (ReferenceEquals(view, _trainingCache)) _trainingCache = null;
            else if (ReferenceEquals(view, _userListCache)) _userListCache = null;
            else if (ReferenceEquals(view, _backupRestoreCache)) _backupRestoreCache = null;
            else if (ReferenceEquals(view, _roleManagementCache)) _roleManagementCache = null;
        }







        private System.Windows.Controls.Button? _activeMenuButton;







        private object? _currentView;























        /// <summary>







        /// Khởi tạo cửa sổ chính sau khi đăng nhập thành công.







        /// </summary>







        /// <param name="user">Thông tin người dùng hiện tại.</param>







        public MainWindow(User user)







        {







            App.DebugLog("MainWindow Constructor Entry");







            InitializeComponent();
            UpdateWindowStateUI();
            Loaded += (_, _) => ApplyResponsiveScale(ActualWidth, ActualHeight);







            _currentUser = user;







            App.CurrentUser = user; // Lưu thông tin người dùng vào biến toàn cục của Ứng dụng







            txtWelcome.Text = _currentUser.FullName; // Hiển thị tên người dùng trên thanh tiêu đề















            // Áp dụng phân quyền chi tiết (RBAC) cho thanh menu điều hướng







            ApplyUserPermissions();















            // Điều hướng mặc định tới màn hình Tổng quan (Dashboard) khi mở app







            NavigateDashboard(null, null);







            SetVersionInfo();















            // Auto-collapse sidebar khi app khởi động trên màn hình nhỏ







            this.Loaded += (s, e) =>







            {







                if (this.ActualWidth < 1400)







                    CollapseSidebar();















                // Đợi MainWindow hiển thị và vẽ hoàn tất trên màn hình rồi mới mở các popup cảnh báo / đồng bộ







                Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>







                {







                    // Kiểm tra và hiển thị cảnh báo công chức sắp đi làm lại







                    CheckLeaveReturnAlerts();















                    // Kiểm tra và hiển thị cảnh báo đến hạn (nâng lương / nghỉ hưu / bổ nhiệm)







                    CheckDeadlineAlerts();















                    // Tự động kiểm tra bản cập nhật CSDL trên Google Drive khi mở app;
                    // chỉ prewarm các màn hình nền sau khi kiểm tra/đồng bộ lúc khởi động xong để tránh đụng DB/SaveChanges trong lúc Pull
                    bool registered = App.TryRegisterStartupSyncTask(ct => CheckGoogleDriveStartupSyncAsync(ct));
                    if (!registered)
                    {
                        PrewarmViewsInBackground();
                    }







                }));







            };







        }















        private bool _isClosingHandled = false;
        private bool _allowCloseForCoordinator = false;
        private bool _isLoggingOut = false;
        private bool _isLogoutInProgress = false;















        /// <summary>







        /// Tự động kiểm tra xem trên Google Drive có bản sao lưu CSDL mới hơn máy hiện tại không khi mở app.







        /// Nếu có, hỏi người dùng có muốn tải về để đồng bộ không.







        /// </summary>







        private async System.Threading.Tasks.Task CheckGoogleDriveStartupSyncAsync(CancellationToken cancellationToken = default)
        {
            try
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!App.DriveSync.HasSavedToken()) return;

                if (!App.DriveSync.IsConnected)
                {
                    bool connected = await App.DriveSync.TryLoadSavedTokenAsync(cancellationToken);
                    if (!connected) return;
                }

                var cloudInfo = await App.DriveSync.GetCloudFileInfoAsync(cancellationToken);
                if (cloudInfo == null || !cloudInfo.ModifiedTime.HasValue) return;

                App.DriveSync.InitialCloudModifiedTime = cloudInfo.ModifiedTime;

                if (App.DriveSync.ShouldPromptStartupDownload(cloudInfo, out string reason))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var localTime = App.DriveSync.GetLocalDbLastWriteTime();
                    string localDbPath = System.IO.Path.Combine(AppContext.BaseDirectory, "tax_personnel.db");
                    long? localBytes = System.IO.File.Exists(localDbPath) ? new System.IO.FileInfo(localDbPath).Length : null;

                    var confirmWin = new DriveSyncConfirmDialog(
                        DriveSyncConfirmDialog.DialogMode.StartupDownload,
                        cloudInfo.ModifiedTime,
                        cloudInfo.Size,
                        localTime,
                        localBytes);
                    confirmWin.Owner = this;
                    if (confirmWin.ShowDialog() == true)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var syncDialog = new SyncOnCloseWindow();
                        syncDialog.Owner = this;
                        syncDialog.Show();
                        try
                        {
                            var pullRes = await App.DriveSync.PullAndSealForRestartAsync(cancellationToken);
                            syncDialog.Close();

                            if (App.IsPullReadyForRestart(pullRes))
                            {
                                var successWin = new SuccessWindow(
                                    "Đồng Bộ Thành Công!",
                                    "Đã tải và cập nhật dữ liệu mới nhất từ Google Drive.\nỨng dụng sẽ tự động khởi động lại để áp dụng dữ liệu mới."
                                );
                                successWin.Owner = this;
                                successWin.ShowDialog();

                                // Xóa tham chiếu _startupSyncTask trước khi gọi Shutdown để tránh self-await deadlock
                                App.ClearStartupSyncTaskOnCompletion();
                                await App.RequestCoordinatedShutdownAsync(
                                    App.ShutdownReason.RestartAfterPull,
                                    exitCode: 0,
                                    restart: App.RestartRequest.CurrentExecutable(),
                                    hooks: null,
                                    cancellationToken: CancellationToken.None);
                                return;
                            }
                            else if (pullRes.IsSuccess && !pullRes.RestartGateSealed)
                            {
                                this.IsEnabled = false;
                                _isClosingHandled = true;
                                DbSyncCoordinator.SealSharedAccessForShutdown();
                                var warnWin = new WarningWindow(
                                    "Đã tải dữ liệu mới nhưng không thể khóa Restart Gate an toàn. Ứng dụng sẽ đóng lại để bảo vệ dữ liệu.",
                                    "Cảnh Báo An Toàn");
                                warnWin.Owner = this;
                                warnWin.ShowDialog();
                                await App.RequestCoordinatedShutdownAsync(App.ShutdownReason.NormalCloseWithoutPush);
                                return;
                            }
                            else if (pullRes.Status != PullStatus.Cancelled)
                            {
                                string detail = string.IsNullOrWhiteSpace(pullRes.Message)
                                    ? "Không thể tải dữ liệu từ Google Drive. Vui lòng thử lại sau!"
                                    : pullRes.Message;
                                App.DebugLog($"Pull on startup failed ({pullRes.Status}): {detail}");
                                var warnWin = new WarningWindow(detail, "Lỗi Đồng Bộ");
                                warnWin.Owner = this;
                                warnWin.ShowDialog();
                            }
                        }
                        catch (OperationCanceledException)
                        {
                            try { syncDialog.Close(); } catch { }
                            App.DebugLog("Startup sync pull cancelled before Phase 2.");
                        }
                        catch (Exception ex)
                        {
                            try { syncDialog.Close(); } catch { }
                            App.DebugLog($"Pull on startup error: {ex.Message}");
                        }
                    }
                }
                else
                {
                    App.DebugLog($"Startup sync check: Skipped download prompt ({reason}).");
                }
            }
            catch (OperationCanceledException)
            {
                App.DebugLog("CheckGoogleDriveStartupSyncAsync cancelled.");
            }
            catch (Exception ex)
            {
                App.DebugLog($"CheckGoogleDriveStartupSyncAsync error: {ex.Message}");
            }
            finally
            {
                if (!DbSyncCoordinator.IsShutdownSharedSealed && !App.IsShutdownCommitted)
                {
                    _ = Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>
                    {
                        if (!DbSyncCoordinator.IsShutdownSharedSealed && !App.IsShutdownCommitted)
                        {
                            PrewarmViewsInBackground();
                        }
                    }));
                }
            }
        }















        /// <summary>







        /// Kiểm tra xem có công chức nào sắp hết nghỉ (thai sản / ốm / phép) trong 7 ngày tới không.







        /// Nếu có, hiển thị popup cảnh báo để nhắc nhở.







        /// </summary>







        private void CheckLeaveReturnAlerts()







        {







            try







            {







                var today = DateTime.Today;







                var cutoff = today.AddDays(7);















                using (var db = new AppDbContext())







                {







                    var allPersonnel = db.Personnel







                        .Include(p => p.LeaveHistories)







                        .Where(p => string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác")







                        .ToList();















                    var alerts = new List<LeaveReturnInfo>();















                    foreach (var p in allPersonnel)







                    {







                        if (p.LeaveHistories == null || p.LeaveHistories.Count == 0) continue;















                        // Sắp hết kỳ nghỉ trong 7 ngày tới







                        var upcomingLeave = p.LeaveHistories







                            .Where(l =>







                                l.EndDate.HasValue &&







                                l.StartDate.Date <= today &&







                                l.EndDate.Value.Date >= today &&







                                l.EndDate.Value.Date <= cutoff)







                            .OrderBy(l => l.EndDate)







                            .FirstOrDefault();















                        if (upcomingLeave != null)







                        {







                            var returnDate = upcomingLeave.EndDate!.Value.Date.AddDays(1);







                            alerts.Add(new LeaveReturnInfo







                            {







                                AlertType  = "upcoming",







                                FullName   = p.FullName,







                                Department = p.Department,







                                LeaveType  = upcomingLeave.LeaveType,







                                ReturnDate = returnDate,







                                DaysLeft   = (returnDate - today).Days







                            });







                            continue;







                        }















                        // Đợt nghỉ chưa có ngày kết thúc (thai sản, ốm dài ngày, không lương, dưỡng sức)







                        var openLeave = p.LeaveHistories







                            .Where(l =>







                                !l.EndDate.HasValue &&







                                l.StartDate.Date <= today &&







                                (l.LeaveType.Contains("Thai sản") ||







                                 l.LeaveType.Contains("Nghỉ ốm") ||







                                 l.LeaveType.Contains("Nghỉ thai sản") ||







                                 l.LeaveType.Contains("Không lương") ||







                                 l.LeaveType.Contains("Dưỡng sức")))







                            .OrderByDescending(l => l.StartDate)







                            .FirstOrDefault();















                        if (openLeave != null)







                        {







                            alerts.Add(new LeaveReturnInfo







                            {







                                AlertType  = "open",







                                FullName   = p.FullName,







                                Department = p.Department,







                                LeaveType  = openLeave.LeaveType,







                                ReturnDate = null,







                                DaysLeft   = 0







                            });







                        }







                    }















                    if (alerts.Count > 0)







                    {







                        var alertWindow = new LeaveReturnAlertWindow(alerts);







                        alertWindow.Owner = this;







                        alertWindow.ShowDialog();







                    }







                }







            }







            catch (Exception ex)







            {







                App.DebugLog("CheckLeaveReturnAlerts error: " + ex.Message);







            }







        }















        private void CheckDeadlineAlerts()







        {







            try







            {







                var today = DateTime.Today;







                const int SalaryAlertDays      = 60;







                const int AppointmentAlertDays = 90;







                const int AllowanceAlertDays   = 30;







                const int AppointmentTermYears = 5;















                using (var db = new AppDbContext())







                {







                    var personnelList = db.Personnel







                        .Where(p => string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác")







                        .ToList();















                    var alerts = new List<DeadlineAlertInfo>();















                    foreach (var p in personnelList)







                    {







                        // 1. Thời hạn bảo lưu phụ cấp chức vụ







                        if (p.SalaryReservationDeadline.HasValue)







                        {







                            var allowanceDate = p.SalaryReservationDeadline.Value.Date;







                            int days = (allowanceDate - today).Days;







                            if (days >= 0 && days <= AllowanceAlertDays)







                            {







                                alerts.Add(new DeadlineAlertInfo







                                {







                                    AlertCategory = "allowance",







                                    FullName      = p.FullName,







                                    Department    = p.Department,







                                    DeadlineDate  = allowanceDate,







                                    DaysLeft      = days







                                });







                            }







                        }















                        // 2. Nâng lương định kỳ







                        if (p.ExpectedSalaryIncreaseDate.HasValue)







                        {







                            var salaryDate = p.ExpectedSalaryIncreaseDate.Value.Date;







                            int days = (salaryDate - today).Days;







                            if (days >= 0 && days <= SalaryAlertDays)







                            {







                                alerts.Add(new DeadlineAlertInfo







                                {







                                    AlertCategory = "salary",







                                    FullName      = p.FullName,







                                    Department    = p.Department,







                                    DeadlineDate  = salaryDate,







                                    DaysLeft      = days







                                });







                            }







                        }















                        // 3. Nghỉ hưu







                        if (p.RetirementDate.HasValue)







                        {







                            var retDate = p.RetirementDate.Value.Date;







                            int days = (retDate - today).Days;







                            var oneYearLater = today.AddYears(1);
                            if (retDate >= today && retDate <= oneYearLater)







                            {







                                alerts.Add(new DeadlineAlertInfo







                                {







                                    AlertCategory = "retirement",







                                    FullName      = p.FullName,







                                    Department    = p.Department,







                                    DeadlineDate  = retDate,







                                    DaysLeft      = days







                                });







                            }







                        }















                        // 4. Bổ nhiệm / tái cử (Trưởng / Phó)







                        if (p.PositionDecisionDate.HasValue && !string.IsNullOrWhiteSpace(p.Position))







                        {







                            string pos = p.Position.ToLower();







                            bool isLeader = (pos.Contains("trưởng") || pos.Contains("phó"))







                                         && !pos.Contains("công chức");







                            if (isLeader)







                            {







                                var apptEndDate = p.PositionDecisionDate.Value







                                                    .AddYears(AppointmentTermYears).Date;







                                int days = (apptEndDate - today).Days;







                                if (days >= 0 && days <= AppointmentAlertDays)







                                {







                                    alerts.Add(new DeadlineAlertInfo







                                    {







                                        AlertCategory = "appointment",







                                        FullName      = p.FullName,







                                        Department    = p.Department,







                                        DeadlineDate  = apptEndDate,







                                        DaysLeft      = days







                                    });







                                }







                            }







                        }







                    }















                    if (alerts.Count > 0)







                    {







                        var alertWin = new DeadlineAlertWindow(alerts);







                        alertWin.Owner = this;







                        alertWin.ShowDialog();







                    }







                }







            }







            catch (Exception ex)







            {







                App.DebugLog("CheckDeadlineAlerts error: " + ex.Message);







            }







        }















        /// <summary>







        /// Bắt sự kiện người dùng bấm nút [X] đóng ứng dụng.







        /// Cơ chế Smart Cloud Sync:







        /// - Nếu không có dữ liệu nào bị sửa đổi (IsDataDirty == false): Đóng app ngay, không đẩy đè CSDL.







        /// - Nếu có dữ liệu sửa đổi (IsDataDirty == true): Kiểm tra xung đột với Drive và đẩy lên an toàn.







        /// </summary>







        /// <summary>
        /// Kiểm tra xung đột Google Drive trước khi Push khi đóng app hoặc đăng xuất.
        /// Trả về true nếu cần BỎ QUA Final Push (lỗi preflight hoặc người dùng từ chối ghi đè).
        /// </summary>
        private async System.Threading.Tasks.Task<bool> PreflightCloudConflictShouldSkipPushAsync()
        {
            if (!App.CanCurrentUserUploadToDrive())
                return true;

            if (DbSyncCoordinator.IsFailClosed || !App.IsDataDirty || !App.DriveSync.HasSavedToken())
                return false;

            try
            {
                using var preflightCts = new CancellationTokenSource(TimeSpan.FromSeconds(8));

                if (!App.DriveSync.IsConnected)
                {
                    bool connected = await App.DriveSync.TryLoadSavedTokenAsync(preflightCts.Token);
                    if (!connected)
                    {
                        App.DebugLog("PreflightCloudConflict: TryLoadSavedTokenAsync returned false; skipping push to protect cloud data.");
                        return true;
                    }
                }

                var lookup = await App.DriveSync.LookupCloudBackupAsync(preflightCts.Token);
                if (lookup.Status == CloudLookupStatus.RequestFailed)
                {
                    App.DebugLog($"PreflightCloudConflict: Cloud lookup failed ({lookup.ErrorMessage}); skipping push to preserve Dirty.");
                    return true;
                }

                if (lookup.Status == CloudLookupStatus.ConfirmedNotFound)
                    return false;

                var cloudInfo = lookup.File;
                var initialCloudTime = App.DriveSync.InitialCloudModifiedTime;
                bool hasConflict = false;

                if (cloudInfo?.ModifiedTime.HasValue == true && initialCloudTime.HasValue)
                {
                    if (cloudInfo.ModifiedTime.Value > initialCloudTime.Value.AddSeconds(10))
                        hasConflict = true;
                }
                else if (cloudInfo?.ModifiedTime.HasValue == true && !initialCloudTime.HasValue)
                {
                    if (cloudInfo.ModifiedTime.Value > App.SessionStartTime.AddMinutes(2))
                        hasConflict = true;
                }

                // Kiểm tra thêm theo MD5/baseline: nếu trên Drive có bản từ máy khác mà máy này chưa từng Pull về thì tuyệt đối cảnh báo trước khi Push
                if (!hasConflict && cloudInfo != null && App.DriveSync.ShouldPromptStartupDownload(cloudInfo, out _))
                {
                    hasConflict = true;
                }

                if (hasConflict)
                {
                    var localTime = App.DriveSync.GetLocalDbLastWriteTime();
                    string localDbPath = System.IO.Path.Combine(AppContext.BaseDirectory, "tax_personnel.db");
                    long? localBytes = System.IO.File.Exists(localDbPath) ? new System.IO.FileInfo(localDbPath).Length : null;

                    var confirm = new DriveSyncConfirmDialog(
                        DriveSyncConfirmDialog.DialogMode.UploadConflict,
                        cloudInfo?.ModifiedTime,
                        cloudInfo?.Size,
                        localTime,
                        localBytes);
                    confirm.Owner = this;
                    if (confirm.ShowDialog() != true)
                        return true;
                }

                return false;
            }
            catch (Exception ex)
            {
                App.DebugLog($"PreflightCloudConflict error: {ex.Message}; skipping push to preserve Dirty.");
                return true;
            }
        }

        protected override async void OnClosing(System.ComponentModel.CancelEventArgs e)
        {
            if (_allowCloseForCoordinator || _isLoggingOut || App.IsShutdownCommitted || App.LifecycleState == App.AppLifecycleState.Exited)
            {
                base.OnClosing(e);
                return;
            }

            e.Cancel = true;

            if (_isClosingHandled)
                return;

            _isClosingHandled = true;
            this.IsEnabled = false;

            SyncOnCloseWindow? syncDialog = null;
            try
            {
                bool skipPush = await PreflightCloudConflictShouldSkipPushAsync();
                var reason = skipPush ? App.ShutdownReason.NormalCloseWithoutPush : App.ShutdownReason.NormalClose;

                if (!skipPush && !DbSyncCoordinator.IsFailClosed && App.IsDataDirty && App.DriveSync.HasSavedToken())
                {
                    syncDialog = new SyncOnCloseWindow();
                    syncDialog.Owner = this;
                    syncDialog.Show();
                }

                var result = await App.RequestCoordinatedShutdownAsync(reason);
                try { syncDialog?.Close(); } catch { }

                if (result.Succeeded)
                {
                    _allowCloseForCoordinator = true;
                    return;
                }

                _isClosingHandled = false;
                this.IsEnabled = true;
                var warn = new WarningWindow(
                    $"Không thể đóng ứng dụng an toàn lúc này vì cơ sở dữ liệu chưa hoàn tất đồng bộ/đóng phiên.\n\nChi tiết: {result.Message}",
                    "Chưa Thể Đóng Ứng Dụng");
                warn.Owner = this;
                warn.ShowDialog();
            }
            catch (Exception ex)
            {
                try { syncDialog?.Close(); } catch { }
                App.DebugLog($"OnClosing coordinated shutdown error: {ex.Message}");
                _isClosingHandled = false;
                this.IsEnabled = true;
                var warn = new WarningWindow($"Lỗi khi đóng ứng dụng: {ex.Message}", "Lỗi");
                warn.Owner = this;
                warn.ShowDialog();
            }
        }















        private void SetVersionInfo()







        {







            var version = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;







            txtVersion.Text = $"Version {version?.Major}.{version?.Minor}.{version?.Build}.{version?.Revision}";







        }















        // Constructor trống dành cho hỗ trợ Visual Designer (không dùng trong runtime)







        public MainWindow()







        {







            InitializeComponent();
            UpdateWindowStateUI();
            Loaded += (_, _) => ApplyResponsiveScale(ActualWidth, ActualHeight);







        }















        /// <summary>







        /// Hiển thị một View trên khung giao diện chính với cơ chế chuyển đổi Visibility (0ms).







        /// Toàn bộ Visual Tree của các view đã xem được giữ nguyên trong MainContentGrid,







        /// giúp loại bỏ hoàn toàn độ trễ khi chuyển đổi giữa các menu có dữ liệu lớn.







        /// </summary>







        private void ShowView(object? view)







        {







            if (view == null || MainContentGrid == null) return;







            _currentView = view;















            FrameworkElement? targetElement = null;















            foreach (UIElement child in MainContentGrid.Children)







            {







                if (child is FrameworkElement fe && fe.Tag == view)







                {







                    targetElement = fe;







                    break;







                }







            }















            if (targetElement == null)







            {







                if (view is Page page)







                {







                    var frame = new Frame







                    {







                        Content = page,







                        NavigationUIVisibility = NavigationUIVisibility.Hidden,







                        JournalOwnership = JournalOwnership.UsesParentJournal,







                        Tag = view







                    };







                    targetElement = frame;







                }







                else if (view is FrameworkElement fe)







                {







                    fe.Tag = view;







                    targetElement = fe;







                }







                else







                {







                    targetElement = new ContentControl { Content = view, Tag = view };







                }















                MainContentGrid.Children.Add(targetElement);







            }















            // Hiện view được chọn, ẩn toàn bộ các view khác tức thì (0ms)
            foreach (UIElement child in MainContentGrid.Children)
            {
                if (child is FrameworkElement fe)
                {
                    fe.Visibility = (fe == targetElement) ? Visibility.Visible : Visibility.Collapsed;
                }
            }

            // Giữ tối đa MaxCachedViewsInMemory màn hình phụ gần nhất trong RAM để dùng suốt ngày không bị phình bộ nhớ
            if (!ReferenceEquals(view, _dashboardCache) && !ReferenceEquals(view, _personnelDetailCache))
            {
                _recentCachedViews.Remove(view);
                _recentCachedViews.Insert(0, view);

                while (_recentCachedViews.Count > MaxCachedViewsInMemory)
                {
                    var oldest = _recentCachedViews[^1];
                    _recentCachedViews.RemoveAt(_recentCachedViews.Count - 1);
                    if (!ReferenceEquals(oldest, _currentView))
                    {
                        RemoveViewHost(oldest);
                        ClearCacheReference(oldest);
                    }
                }
            }

            if (_memoryTrimTimer == null)
            {
                _memoryTrimTimer = new System.Windows.Threading.DispatcherTimer
                {
                    Interval = TimeSpan.FromMinutes(15)
                };
                _memoryTrimTimer.Tick += (_, _) =>
                {
                    try { GC.Collect(2, GCCollectionMode.Optimized, blocking: false); } catch { }
                };
                _memoryTrimTimer.Start();
            }
        }















        private void EnsureViewHosted(object? view)







        {







            if (view == null || MainContentGrid == null) return;















            foreach (UIElement child in MainContentGrid.Children)







            {







                if (child is FrameworkElement fe && fe.Tag == view)







                {







                    return; // Đã có trong visual tree







                }







            }















            FrameworkElement targetElement;







            if (view is Page page)







            {







                targetElement = new Frame







                {







                    Content = page,







                    NavigationUIVisibility = NavigationUIVisibility.Hidden,







                    JournalOwnership = JournalOwnership.UsesParentJournal,







                    Tag = view,







                    Visibility = Visibility.Collapsed







                };







            }







            else if (view is FrameworkElement fe)







            {







                fe.Tag = view;







                fe.Visibility = Visibility.Collapsed;







                targetElement = fe;







            }







            else







            {







                targetElement = new ContentControl { Content = view, Tag = view, Visibility = Visibility.Collapsed };







            }















            MainContentGrid.Children.Add(targetElement);







        }















        private void RemoveViewHost(object? view)







        {







            if (view == null || MainContentGrid == null) return;







            for (int i = MainContentGrid.Children.Count - 1; i >= 0; i--)







            {







                if (MainContentGrid.Children[i] is FrameworkElement fe && fe.Tag == view)







                {







                    MainContentGrid.Children.RemoveAt(i);







                    break;







                }







            }







        }















        /// <summary>







        /// Điều hướng tới màn hình Tổng quan







        /// </summary>







        public void NavigateToDashboard(int? targetPersonnelId = null)







        {







            if (_activeMenuButton == btnDashboard && !targetPersonnelId.HasValue && _currentView == _dashboardCache)







                return;















            UpdateMenuState(btnDashboard); // Cập nhật trạng thái hiển thị của nút menu















            if (_dashboardCache == null)







            {







                _dashboardCache = new DashboardView(targetPersonnelId);







            }







            else if (targetPersonnelId.HasValue)







            {







                _dashboardCache.PersonnelList.TargetPersonnelId = targetPersonnelId;







                _dashboardCache.PersonnelList.LoadData();







            }















            ShowView(_dashboardCache);







        }















        private void NavigateDashboard(object? sender, RoutedEventArgs? e)







        {







            NavigateToDashboard();







        }















        private void NavigateStatistics(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnStatistics && _currentView == _statisticsCache) return;







            UpdateMenuState(btnStatistics);







            _statisticsCache ??= new StatisticsView();







            ShowView(_statisticsCache);







        }















        /// <summary>







        /// Điều hướng tới màn hình Chi tiết hồ sơ cán bộ.







        /// </summary>







        /// <param name="p">Hồ sơ cán bộ cần xem/sửa (null nếu muốn thêm mới).</param>







        public void NavigateToPersonnelDetail(Personnel? p, int activeTab = 0)







        {







            UpdateMenuState(btnPersonnel);















            // Nếu là thêm mới, sử dụng cache nếu có







            if (p == null)







            {







                if (_personnelDetailCache == null)







                {







                    _personnelDetailCache = new PersonnelDetailView(null, activeTab);







                }







                ShowView(_personnelDetailCache);







            }







            else







            {







                // Nếu là chỉnh sửa nhân sự cụ thể, gỡ host cũ và tạo view mới







                RemoveViewHost(_personnelDetailCache);







                _personnelDetailCache = new PersonnelDetailView(p, activeTab);







                ShowView(_personnelDetailCache);







            }







        }















        public void ClearPersonnelCache()







        {







            RemoveViewHost(_personnelDetailCache);







            _personnelDetailCache = null;







            InvalidateDataCaches();







        }















        public void InvalidateDataCaches()







        {







            MainContentGrid?.Children.Clear();







            _currentView = null;







            _dashboardCache = null;







            _statisticsCache = null;







            _personnelDetailCache = null;







            _salaryCache = null;







            _annualIncomeCache = null;







            _leaveDetailCache = null;







            _positionDurationCache = null;







            _emulationRewardCache = null;







            _evaluationCache = null;







            _trainingCache = null;







            _planningCache = null;







            _rotationCache = null;







            _dutyAssignmentCache = null;
            _dutyScheduleCache = null;







            _userListCache = null;







            _backupRestoreCache = null;







            _roleManagementCache = null;

            GC.Collect(2, GCCollectionMode.Optimized, blocking: false);







        }















        private void NavigatePersonnel(object sender, RoutedEventArgs e)







        {







            NavigateToPersonnelDetail(null);







            // Ghi chú: Dùng màn hình Tổng quan để xem danh sách nhân sự.







        }















        private void NavigateSalary(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnSalary && _currentView == _salaryCache) return;







            UpdateMenuState(btnSalary);







            _salaryCache ??= new SalaryListView();







            ShowView(_salaryCache);







        }















        private void NavigateAnnualIncome(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnAnnualIncome && _currentView == _annualIncomeCache) return;







            UpdateMenuState(btnAnnualIncome);







            _annualIncomeCache ??= new AnnualIncomeView();







            ShowView(_annualIncomeCache);







        }















        private void NavigateLeaveDetail(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnLeaveDetail && _currentView == _leaveDetailCache) return;







            UpdateMenuState(btnLeaveDetail);







            _leaveDetailCache ??= new LeaveDetailView();







            ShowView(_leaveDetailCache);







        }















        private void NavigateEmulationReward(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnEmulationReward && _currentView == _emulationRewardCache) return;







            UpdateMenuState(btnEmulationReward);







            _emulationRewardCache ??= new EmulationRewardView();







            ShowView(_emulationRewardCache);







        }















        private void NavigateEvaluation(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnEvaluation && _currentView == _evaluationCache) return;







            UpdateMenuState(btnEvaluation);







            _evaluationCache ??= new EvaluationListView();







            ShowView(_evaluationCache);







        }















        private void NavigateTraining(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnTraining && _currentView == _trainingCache) return;







            UpdateMenuState(btnTraining);







            _trainingCache ??= new TrainingListView();







            ShowView(_trainingCache);







        }















        private void NavigatePlanning(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnPlanning && _currentView == _planningCache) return;







            UpdateMenuState(btnPlanning);







            _planningCache ??= new PlanningManagementView();







            ShowView(_planningCache);







        }















        private void NavigateRotation(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnRotation && _currentView == _rotationCache) return;







            UpdateMenuState(btnRotation);







            _rotationCache ??= new RotationManagementView();







            ShowView(_rotationCache);







        }















        private void NavigateDutyAssignment(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnDutyAssignment && _currentView == _dutyAssignmentCache) return;







            UpdateMenuState(btnDutyAssignment);







            _dutyAssignmentCache ??= new DutyAssignmentView();







            ShowView(_dutyAssignmentCache);







        }

        private void NavigateDutySchedule(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.Menu_DutySchedule, "Truy cập Lịch trực cơ quan")) return;
            if (_activeMenuButton == btnDutySchedule && _currentView == _dutyScheduleCache) return;
            UpdateMenuState(btnDutySchedule);
            _dutyScheduleCache ??= new DutyScheduleView();
            ShowView(_dutyScheduleCache);
        }















        private void NavigatePositionDuration(object sender, RoutedEventArgs e)







        {







            if (_activeMenuButton == btnPositionDuration && _currentView == _positionDurationCache) return;







            UpdateMenuState(btnPositionDuration);







            _positionDurationCache ??= new PositionDurationView();







            ShowView(_positionDurationCache);







        }















        private void NavigateRoles(object sender, RoutedEventArgs e)







        {







            if (!PermissionService.HasPermission(PermissionRegistry.RoleManagement_Manage))







            {







                var w = new WarningWindow("Từ chối truy cập", "Tài khoản của bạn không được phân quyền truy cập chức năng này.\n\nVui lòng liên hệ Quản trị viên để được cấp quyền."); w.Owner = this; w.ShowDialog();







                return;







            }







            if (_activeMenuButton == btnRoles && _currentView == _roleManagementCache) return;







            UpdateMenuState(btnRoles);







            _roleManagementCache ??= new RoleManagementView();







            ShowView(_roleManagementCache);







        }















        private void NavigateUsers(object sender, RoutedEventArgs e)







        {







            if (!PermissionService.HasPermission(PermissionRegistry.UserManagement_Manage))







            {







                var w = new WarningWindow("Từ chối truy cập", "Tài khoản của bạn không được phân quyền truy cập chức năng này.\n\nVui lòng liên hệ Quản trị viên để được cấp quyền."); w.Owner = this; w.ShowDialog();







                return;







            }







            if (_activeMenuButton == btnUsers && _currentView == _userListCache) return;







            UpdateMenuState(btnUsers);







            _userListCache ??= new UserListView();







            ShowView(_userListCache);







        }















        private void NavigateBackupRestore(object sender, RoutedEventArgs e)







        {







            if (!PermissionService.HasPermission(PermissionRegistry.BackupRestore_Manage))







            {







                var w = new WarningWindow("Từ chối truy cập", "Tài khoản của bạn không được phân quyền truy cập chức năng này.\n\nVui lòng liên hệ Quản trị viên để được cấp quyền."); w.Owner = this; w.ShowDialog();







                return;







            }







            if (_activeMenuButton == btnBackupRestore && _currentView == _backupRestoreCache) return;







            UpdateMenuState(btnBackupRestore);







            _backupRestoreCache ??= new BackupRestoreView();







            ShowView(_backupRestoreCache);







        }















        public void ApplyUserPermissions()







        {







            PermissionService.ReloadCurrentUserPermissions();















            btnDashboard.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_Dashboard) ? Visibility.Visible : Visibility.Collapsed;







            btnStatistics.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_Statistics) ? Visibility.Visible : Visibility.Collapsed;







            btnPersonnel.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_Personnel) ? Visibility.Visible : Visibility.Collapsed;







            btnSalary.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_Salary) ? Visibility.Visible : Visibility.Collapsed;







            btnAnnualIncome.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_AnnualIncome) ? Visibility.Visible : Visibility.Collapsed;







            btnLeaveDetail.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_LeaveDetail) ? Visibility.Visible : Visibility.Collapsed;







            btnPositionDuration.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_PositionDuration) ? Visibility.Visible : Visibility.Collapsed;







            btnEmulationReward.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_EmulationReward) ? Visibility.Visible : Visibility.Collapsed;







            btnEvaluation.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_Evaluation) ? Visibility.Visible : Visibility.Collapsed;







            btnTraining.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_Training) ? Visibility.Visible : Visibility.Collapsed;







            btnPlanning.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_Planning) ? Visibility.Visible : Visibility.Collapsed;







            btnRotation.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_Rotation) ? Visibility.Visible : Visibility.Collapsed;







            btnDutyAssignment.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_DutyAssignment) ? Visibility.Visible : Visibility.Collapsed;
            btnDutySchedule.Visibility = PermissionService.HasPermission(PermissionRegistry.Menu_DutySchedule) ? Visibility.Visible : Visibility.Collapsed;







            btnRoles.Visibility = PermissionService.HasPermission(PermissionRegistry.RoleManagement_Manage) ? Visibility.Visible : Visibility.Collapsed;







            btnUsers.Visibility = PermissionService.HasPermission(PermissionRegistry.UserManagement_Manage) ? Visibility.Visible : Visibility.Collapsed;







            btnBackupRestore.Visibility = PermissionService.HasPermission(PermissionRegistry.BackupRestore_Manage) ? Visibility.Visible : Visibility.Collapsed;







        }















        private void UpdateMenuState(System.Windows.Controls.Button activeButton)







        {







            if (_activeMenuButton == activeButton) return;







            _activeMenuButton = activeButton;















            // Đặt lại nền tất cả các nút menu về trong suốt







            var transparent = System.Windows.Media.Brushes.Transparent;







            btnDashboard.Background = transparent;







            btnStatistics.Background = transparent;







            btnPersonnel.Background = transparent;







            btnSalary.Background = transparent;







            btnAnnualIncome.Background = transparent;







            btnLeaveDetail.Background = transparent;







            btnPositionDuration.Background = transparent;







            btnEmulationReward.Background = transparent;







            btnEvaluation.Background = transparent;







            btnTraining.Background = transparent;







            btnPlanning.Background = transparent;







            btnRotation.Background = transparent;







            btnDutyAssignment.Background = transparent;
            btnDutySchedule.Background = transparent;







            btnRoles.Background = transparent;







            btnUsers.Background = transparent;







            btnBackupRestore.Background = transparent;















            // Đánh dấu nút đang active với nền trắng bán trong suốt (~30% opacity)







            activeButton.Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromArgb(80, 255, 255, 255));







        }















        /// <summary>







        /// Khởi tạo trước (pre-warm) các màn hình menu trong thời gian rảnh của ứng dụng (ApplicationIdle)







        /// và nạp sẵn vào visual tree của MainContentGrid để khi click lần đầu tiên cũng chuyển tức thì (0ms).







        /// </summary>







        private void PrewarmViewsInBackground()
        {
            // Không khởi tạo trước hàng loạt màn hình nặng lúc mở app để tránh chiếm dụng bộ nhớ ảo khi chưa dùng tới
            /*







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _statisticsCache ??= new StatisticsView(); EnsureViewHosted(_statisticsCache); } catch { }







            }));







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _salaryCache ??= new SalaryListView(); EnsureViewHosted(_salaryCache); } catch { }







            }));







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _leaveDetailCache ??= new LeaveDetailView(); EnsureViewHosted(_leaveDetailCache); } catch { }







            }));







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _positionDurationCache ??= new PositionDurationView(); EnsureViewHosted(_positionDurationCache); } catch { }







            }));







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _annualIncomeCache ??= new AnnualIncomeView(); EnsureViewHosted(_annualIncomeCache); } catch { }







            }));







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _emulationRewardCache ??= new EmulationRewardView(); EnsureViewHosted(_emulationRewardCache); } catch { }







            }));







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _evaluationCache ??= new EvaluationListView(); EnsureViewHosted(_evaluationCache); } catch { }







            }));







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _trainingCache ??= new TrainingListView(); EnsureViewHosted(_trainingCache); } catch { }







            }));







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _planningCache ??= new PlanningManagementView(); EnsureViewHosted(_planningCache); } catch { }







            }));







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _rotationCache ??= new RotationManagementView(); EnsureViewHosted(_rotationCache); } catch { }







            }));







            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>







            {







                try { _dutyAssignmentCache ??= new DutyAssignmentView(); EnsureViewHosted(_dutyAssignmentCache); } catch { }







            }));







        */
        }















        private bool _isSidebarExpanded = true;







        /// <summary>







        /// True nếu người dùng đã bấm toggle thủ công — khi đó SizeChanged không tự ghi đè trạng thái.







        /// </summary>







        private bool _manualToggle = false;















        private void CollapseSidebar()







        {







            _isSidebarExpanded = false;







            colSidebar.Width = new GridLength(70);







            txtLogo.Visibility = Visibility.Collapsed;







            txtOverview.Visibility = Visibility.Collapsed;







            txtStatistics.Visibility = Visibility.Collapsed;







            txtPersonnel.Visibility = Visibility.Collapsed;







            txtSalary.Visibility = Visibility.Collapsed;







            txtAnnualIncome.Visibility = Visibility.Collapsed;







            txtLeaveDetail.Visibility = Visibility.Collapsed;







            txtPositionDuration.Visibility = Visibility.Collapsed;







            txtEmulationReward.Visibility = Visibility.Collapsed;







            txtEvaluation.Visibility = Visibility.Collapsed;







            txtTraining.Visibility = Visibility.Collapsed;







            txtPlanning.Visibility = Visibility.Collapsed;







            txtRotation.Visibility = Visibility.Collapsed;







            txtDutyAssignment.Visibility = Visibility.Collapsed;
                txtDutySchedule.Visibility = Visibility.Collapsed;







            txtRoles.Visibility = Visibility.Collapsed;

            txtUsers.Visibility = Visibility.Collapsed;







            txtBackupRestore.Visibility = Visibility.Collapsed;







            txtLogout.Visibility = Visibility.Collapsed;







            txtCopyright.Visibility = Visibility.Collapsed;







            txtVersion.Visibility = Visibility.Collapsed;







            imgLogo.Margin = new Thickness(0);















            var buttons = new[] { btnDashboard, btnStatistics, btnPersonnel, btnSalary, btnAnnualIncome, btnLeaveDetail, btnPositionDuration, btnEmulationReward, btnEvaluation, btnTraining, btnPlanning, btnRotation, btnDutyAssignment, btnDutySchedule, btnRoles, btnUsers, btnBackupRestore, btnLogout };







            foreach (var btn in buttons)







            {







                btn.Padding = new Thickness(0);







                if (btn.Content is System.Windows.Controls.StackPanel sp && sp.Children.Count > 0)







                {







                    var icon = sp.Children[0] as FrameworkElement;







                    if (icon != null) icon.Margin = new Thickness(14, 0, 0, 0);







                }







            }







        }















        private void ExpandSidebar()







        {







            _isSidebarExpanded = true;







            colSidebar.Width = new GridLength(250);







            txtLogo.Visibility = Visibility.Visible;







            txtOverview.Visibility = Visibility.Visible;







            txtStatistics.Visibility = Visibility.Visible;







            txtPersonnel.Visibility = Visibility.Visible;







            txtSalary.Visibility = Visibility.Visible;







            txtAnnualIncome.Visibility = Visibility.Visible;







            txtLeaveDetail.Visibility = Visibility.Visible;







            txtPositionDuration.Visibility = Visibility.Visible;







            txtEmulationReward.Visibility = Visibility.Visible;







            txtEvaluation.Visibility = Visibility.Visible;







            txtTraining.Visibility = Visibility.Visible;







            txtPlanning.Visibility = Visibility.Visible;







            txtRotation.Visibility = Visibility.Visible;







            txtDutyAssignment.Visibility = Visibility.Visible;
                txtDutySchedule.Visibility = Visibility.Visible;







            txtRoles.Visibility = Visibility.Visible;

            txtUsers.Visibility = Visibility.Visible;







            txtBackupRestore.Visibility = Visibility.Visible;







            txtLogout.Visibility = Visibility.Visible;







            txtCopyright.Visibility = Visibility.Visible;







            txtVersion.Visibility = Visibility.Visible;







            imgLogo.Margin = new Thickness(0, 0, 10, 0);















            var buttons = new[] { btnDashboard, btnStatistics, btnPersonnel, btnSalary, btnAnnualIncome, btnLeaveDetail, btnPositionDuration, btnEmulationReward, btnEvaluation, btnTraining, btnPlanning, btnRotation, btnDutyAssignment, btnDutySchedule, btnRoles, btnUsers, btnBackupRestore, btnLogout };







            foreach (var btn in buttons)







            {







                btn.Padding = new Thickness(25, 0, 25, 0);







                if (btn.Content is System.Windows.Controls.StackPanel sp && sp.Children.Count > 0)







                {







                    var icon = sp.Children[0] as FrameworkElement;







                    if (icon != null) icon.Margin = new Thickness(0, 0, 15, 0);







                }







            }







        }















        private void btnToggleSidebar_Click(object sender, RoutedEventArgs e)







        {







            _manualToggle = true; // Người dùng chủ động bấm — không tự ghi đè nữa







            if (_isSidebarExpanded) CollapseSidebar();







            else ExpandSidebar();







        }















        /// <summary>







        /// Tự động thu gọn/mở rộng Sidebar khi cửa sổ thay đổi kích thước.







        /// Ngưỡng: &lt; 1400px → thu gọn; ≥ 1400px → mở rộng.







        /// Nếu người dùng đã bấm toggle thủ công thì không tự ghi đè.







        /// </summary>







        private double _currentUiScale = 1.0;

        private void ApplyResponsiveScale(double windowWidth, double windowHeight)
        {
            if (RootWindowGrid == null || windowWidth <= 0 || windowHeight <= 0) return;

            // Chuẩn thiết kế ~1560x860 DIPs; trên laptop màn nhỏ (1366x768 hoặc 1920x1080 @ 125%-150%) tự thu nhỏ mượt về 0.78-0.98
            double targetScale = Math.Min(windowWidth / 1560.0, windowHeight / 860.0);
            targetScale = Math.Clamp(targetScale, 0.78, 1.0);
            if (targetScale >= 0.985) targetScale = 1.0;

            if (Math.Abs(targetScale - _currentUiScale) < 0.015) return;
            _currentUiScale = targetScale;

            RootWindowGrid.LayoutTransform = Math.Abs(targetScale - 1.0) < 0.001
                ? Transform.Identity
                : new ScaleTransform(targetScale, targetScale);
        }

        private void MainWindow_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            ApplyResponsiveScale(e.NewSize.Width, e.NewSize.Height);

            if (_manualToggle) return;

            double logicalWidth = e.NewSize.Width / _currentUiScale;
            if (logicalWidth < 1400 && _isSidebarExpanded)
                CollapseSidebar();
            else if (logicalWidth >= 1400 && !_isSidebarExpanded)
                ExpandSidebar();







        }















        #region Window Caption & Title Bar Controls















        private void btnMinimize_Click(object sender, RoutedEventArgs e)







        {







            SystemCommands.MinimizeWindow(this);







        }















        private void btnMaximize_Click(object sender, RoutedEventArgs e)







        {







            if (this.WindowState == WindowState.Maximized)







            {







                SystemCommands.RestoreWindow(this);







            }







            else







            {







                SystemCommands.MaximizeWindow(this);







            }







        }















        private void btnClose_Click(object sender, RoutedEventArgs e)







        {







            SystemCommands.CloseWindow(this);







        }















        private void MainWindow_StateChanged(object? sender, EventArgs e)







        {







            UpdateWindowStateUI();







        }















        private void UpdateWindowStateUI()







        {







            if (this.WindowState == WindowState.Maximized)







            {







                // Bù trừ 7px viền mở rộng của Windows khi cửa sổ Maximized để tránh tràn màn hình







                RootWindowGrid.Margin = new Thickness(7);







                if (pathMaximize != null)







                {







                    pathMaximize.Data = Geometry.Parse("M 2.5,2.5 V 0.5 H 9.5 V 7.5 H 7.5 M 0.5,2.5 H 7.5 V 9.5 H 0.5 Z");







                    btnMaximize.ToolTip = "Khôi phục kích thước";







                }







            }







            else







            {







                RootWindowGrid.Margin = new Thickness(0);







                if (pathMaximize != null)







                {







                    pathMaximize.Data = Geometry.Parse("M 0.5,0.5 H 9.5 V 9.5 H 0.5 Z");







                    btnMaximize.ToolTip = "Phóng to";







                }







            }







        }















        #endregion















        private async void Logout_Click(object sender, RoutedEventArgs e)
        {
            if (_isLogoutInProgress || _isClosingHandled)
                return;

            _isLogoutInProgress = true;
            this.IsEnabled = false;

            if (DbSyncCoordinator.IsFailClosed)
            {
                var warn = new WarningWindow(
                    "Hệ thống cơ sở dữ liệu đang ở trạng thái bảo vệ (Fail-Closed) nên không thể mở phiên đăng nhập mới.\nỨng dụng sẽ đóng an toàn để bảo vệ dữ liệu.",
                    "Không Thể Đăng Xuất");
                warn.Owner = this;
                warn.ShowDialog();
                _isClosingHandled = true;
                var shutdownRes = await App.RequestCoordinatedShutdownAsync(App.ShutdownReason.NormalCloseWithoutPush);
                if (shutdownRes.Succeeded)
                    _allowCloseForCoordinator = true;
                else
                {
                    _isClosingHandled = false;
                    _isLogoutInProgress = false;
                    this.IsEnabled = true;
                }
                return;
            }

            SyncOnCloseWindow? syncDialog = null;
            try
            {
                bool skipPush = await PreflightCloudConflictShouldSkipPushAsync();
                if (!skipPush && App.IsDataDirty && App.DriveSync.HasSavedToken())
                {
                    syncDialog = new SyncOnCloseWindow();
                    syncDialog.Owner = this;
                    syncDialog.Show();
                }

                bool logoutOk = await App.RequestCoordinatedLogoutAsync(skipFinalPush: skipPush);
                try { syncDialog?.Close(); } catch { }

                if (logoutOk &&
                    !DbSyncCoordinator.IsFailClosed &&
                    SyncOperationMutex.GateMode == SyncGateMode.Open)
                {
                    _isLoggingOut = true;
                    Application.Current.ShutdownMode = ShutdownMode.OnExplicitShutdown;
                    this.Close();
                    return;
                }

                _isLogoutInProgress = false;
                this.IsEnabled = true;

                if (DbSyncCoordinator.IsFailClosed)
                {
                    var warn = new WarningWindow(
                        "Hệ thống cơ sở dữ liệu đã chuyển sang trạng thái Fail-Closed nên không thể đăng xuất.\nỨng dụng sẽ đóng an toàn để bảo vệ dữ liệu.",
                        "Không Thể Đăng Xuất");
                    warn.Owner = this;
                    warn.ShowDialog();
                    _isClosingHandled = true;
                    var shutdownRes = await App.RequestCoordinatedShutdownAsync(App.ShutdownReason.NormalCloseWithoutPush);
                    if (shutdownRes.Succeeded)
                        _allowCloseForCoordinator = true;
                    return;
                }

                var failWarn = new WarningWindow("Không thể đăng xuất an toàn lúc này. Vui lòng thử lại sau.", "Đăng Xuất");
                failWarn.Owner = this;
                failWarn.ShowDialog();
            }
            catch (Exception ex)
            {
                try { syncDialog?.Close(); } catch { }
                App.DebugLog($"Logout_Click error: {ex.Message}");
                _isLogoutInProgress = false;
                this.IsEnabled = true;
                var warn = new WarningWindow($"Lỗi khi đăng xuất: {ex.Message}", "Lỗi");
                warn.Owner = this;
                warn.ShowDialog();
            }
        }















        protected override void OnClosed(EventArgs e)
        {
            try
            {
                _memoryTrimTimer?.Stop();
                _memoryTrimTimer = null;
                _recentCachedViews.Clear();
                MainContentGrid?.Children.Clear();
                Converters.Base64ToImageConverter.ClearCache();
            }
            catch { }

            base.OnClosed(e);







            if (_isLoggingOut)
            {
                var login = new LoginView();
                Application.Current.MainWindow = login;
                Application.Current.ShutdownMode = ShutdownMode.OnExplicitShutdown;
                login.Show();







            }







        }







    }







}