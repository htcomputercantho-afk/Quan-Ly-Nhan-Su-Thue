using System.Windows;

using TaxPersonnelManagement.Data;

using TaxPersonnelManagement.Views;

using Microsoft.EntityFrameworkCore;

using AutoUpdaterDotNET;

using System;

using System.IO;

using System.Linq;

using System.Globalization;

using TaxPersonnelManagement.Models;

using TaxPersonnelManagement.Services;

using TaxPersonnelManagement.Helpers;

using System.Threading;

using System.Threading.Tasks;

[assembly: System.Runtime.CompilerServices.InternalsVisibleTo("Stage44C4B2CTest")]



namespace TaxPersonnelManagement

{

    public partial class App : Application

    {

        public static Models.User? CurrentUser { get; set; }



        private static readonly object _dirtyStateLock = new();
        private static long _dataVersion = 0;
        private static bool _isDataDirty = false;

        /// <summary>
        /// Cờ đánh dấu dữ liệu trong CSDL có bị thay đổi (thêm, sửa, xóa) trong phiên làm việc hiện tại hay không.
        /// Được bảo vệ đồng bộ bởi _dirtyStateLock.
        /// </summary>
        public static bool IsDataDirty
        {
            get
            {
                lock (_dirtyStateLock)
                {
                    return _isDataDirty;
                }
            }
            set
            {
                lock (_dirtyStateLock)
                {
                    _isDataDirty = value;
                }
            }
        }

        /// <summary>
        /// Đánh dấu dữ liệu đã thay đổi và tăng bộ đếm phiên bản dữ liệu một cách thread-safe.
        /// </summary>
        public static void MarkDataDirty()
        {
            lock (_dirtyStateLock)
            {
                _dataVersion++;
                _isDataDirty = true;
            }
        }

        /// <summary>
        /// Đọc phiên bản dữ liệu hiện tại một cách thread-safe.
        /// </summary>
        public static long GetDataVersion()
        {
            lock (_dirtyStateLock)
            {
                return _dataVersion;
            }
        }

        /// <summary>
        /// Chỉ đặt IsDataDirty = false sau khi Push thành công nếu không có thay đổi mới phát sinh kể từ lúc chụp snapshot.
        /// </summary>
        public static bool MarkSyncedIfVersionMatches(long snapshotVersion)
        {
            lock (_dirtyStateLock)
            {
                if (_dataVersion == snapshotVersion)
                {
                    _isDataDirty = false;
                    return true;
                }
                return false;
            }
        }

        /// <summary>
        /// Chỉ đặt IsDataDirty = false sau khi Pull thành công nếu không có thay đổi mới phát sinh kể từ lúc bắt đầu Pull.
        /// </summary>
        public static bool ResetDirtyStateAfterPull(long pullStartVersion)
        {
            lock (_dirtyStateLock)
            {
                if (_dataVersion == pullStartVersion)
                {
                    _isDataDirty = false;
                    return true;
                }
                return false;
            }
        }



        /// <summary>

        /// Thời điểm bắt đầu phiên làm việc hiện tại của ứng dụng.

        /// </summary>

        public static DateTime SessionStartTime { get; } = DateTime.Now;



        /// <summary>

        /// Instance dùng chung cho toàn app – BackupRestoreView có thể dùng lại instance này.

        /// </summary>

        public static GoogleDriveSyncService DriveSync { get; } = new GoogleDriveSyncService();



        public App()

        {

            DebugLog("App Constructor Started");

            this.DispatcherUnhandledException += App_DispatcherUnhandledException;

            try

            {

                InitializeComponent();

            }

            catch (Exception ex)

            {

                DebugLog("Error in Constructor: " + ex.ToString());

            }

        }



        private void App_DispatcherUnhandledException(object sender, System.Windows.Threading.DispatcherUnhandledExceptionEventArgs e)

        {

            DebugLog($"Unhandled Exception: {e.Exception.Message}\n{e.Exception.StackTrace}");

            MessageBox.Show($"Lỗi không mong muốn: {e.Exception.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);

            e.Handled = true;

        }



        private static void CleanupObsoleteBuildArtifacts()
        {
            try
            {
                string baseDir = AppContext.BaseDirectory;
                foreach (var fileName in new[]
                {
                    "libSkiaSharp.pdb",
                    "Microsoft.Web.WebView2.Core.xml",
                    "Microsoft.Web.WebView2.WinForms.xml",
                    "Microsoft.Web.WebView2.Wpf.xml"
                })
                {
                    string fullPath = Path.Combine(baseDir, fileName);
                    if (File.Exists(fullPath))
                        File.Delete(fullPath);
                }

                string x86Dir = Path.Combine(baseDir, "x86");
                if (Directory.Exists(x86Dir))
                    Directory.Delete(x86Dir, recursive: true);

                // Dọn các file tạm SQLite cũ (*_tmp-wal, *_tmp-shm, *.upload_tmp, ...) nếu không có giao dịch Pull đang chờ phục hồi
                bool hasPendingPull = Directory.GetFiles(baseDir, "*.pull_journal.json").Length > 0 ||
                                      Directory.GetFiles(baseDir, "*.pull_cleanup_marker.json").Length > 0;
                if (!hasPendingPull)
                {
                    foreach (var pattern in new[] { "*.upload_tmp*", "*.sync_tmp*", "*.rollback_tmp*", "*.restore_tmp*" })
                    {
                        foreach (var tmpFile in Directory.GetFiles(baseDir, pattern))
                        {
                            try { File.Delete(tmpFile); } catch { }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                DebugLog($"CleanupObsoleteBuildArtifacts skipped: {ex.Message}");
            }
        }

        private static void OnAnyWindowLoaded(object sender, RoutedEventArgs e)
        {
            if (sender is not Window win || win is MainWindow) return;

            var workArea = SystemParameters.WorkArea;
            if (workArea.Width <= 0 || workArea.Height <= 0) return;

            double maxW = workArea.Width * 0.96;
            double maxH = workArea.Height * 0.94;

            if (win.WindowState != WindowState.Maximized)
            {
                win.MaxWidth = double.IsInfinity(win.MaxWidth) ? maxW : Math.Min(win.MaxWidth, maxW);
                win.MaxHeight = double.IsInfinity(win.MaxHeight) ? maxH : Math.Min(win.MaxHeight, maxH);

                double screenScale = Math.Clamp(Math.Min(workArea.Width / 1560.0, workArea.Height / 860.0), 0.78, 1.0);
                if (screenScale < 0.98 && win.Content is FrameworkElement content && content.LayoutTransform is not System.Windows.Media.ScaleTransform)
                {
                    content.LayoutTransform = new System.Windows.Media.ScaleTransform(screenScale, screenScale);
                    if (!double.IsNaN(win.Width) && win.SizeToContent != SizeToContent.Width && win.SizeToContent != SizeToContent.WidthAndHeight)
                        win.Width = Math.Min(win.Width * screenScale, maxW);
                    if (!double.IsNaN(win.Height) && win.SizeToContent != SizeToContent.Height && win.SizeToContent != SizeToContent.WidthAndHeight)
                        win.Height = Math.Min(win.Height * screenScale, maxH);
                }

                if (win.ActualWidth > maxW) win.Width = maxW;
                if (win.ActualHeight > maxH) win.Height = maxH;

                if (win.Left < workArea.Left) win.Left = workArea.Left;
                if (win.Top < workArea.Top) win.Top = workArea.Top;
                if (win.Left + win.ActualWidth > workArea.Right)
                    win.Left = Math.Max(workArea.Left, workArea.Right - win.ActualWidth);
                if (win.Top + win.ActualHeight > workArea.Bottom)
                    win.Top = Math.Max(workArea.Top, workArea.Bottom - win.ActualHeight);
            }
        }

        private async void Application_Startup(object sender, StartupEventArgs e)
        {
            if (e.Args.Length >= 1 && e.Args[0] == "--preview-update")
            {
                string changelogPath = Path.GetFullPath("changelog.txt");
                var previewArgs = new AutoUpdaterDotNET.UpdateInfoEventArgs
                {
                    InstalledVersion = new Version("1.6.9.0"),
                    CurrentVersion = "1.7.0.2",
                    ChangelogURL = File.Exists(changelogPath)
                        ? new Uri(changelogPath).AbsoluteUri
                        : "https://raw.githubusercontent.com/htcomputercantho-afk/Quan-Ly-Nhan-Su-Thue/main/changelog.txt"
                };
                var previewWin = new UpdateNotificationWindow(previewArgs)
                {
                    Topmost = true
                };
                previewWin.Loaded += (_, _) => previewWin.Activate();
                previewWin.ShowDialog();
                Shutdown(0);
                return;
            }

            // BẮT BUỘC: Ngăn WPF implicit shutdown khi cửa sổ chính/đăng nhập đóng trước khi Coordinator hoàn tất
            ShutdownMode = ShutdownMode.OnExplicitShutdown;
            this.SessionEnding += Application_SessionEnding;
            CleanupObsoleteBuildArtifacts();
            EventManager.RegisterClassHandler(typeof(Window), FrameworkElement.LoadedEvent, new RoutedEventHandler(OnAnyWindowLoaded));

            // Theo dõi tác vụ nạp token Google Drive khi mở app (có thể hủy an toàn khi Shutdown)
            var tokenCts = new CancellationTokenSource();
            var tokenTask = Task.Run(async () =>
            {
                try
                {
                    await DriveSync.TryLoadSavedTokenAsync(tokenCts.Token).ConfigureAwait(false);
                }
                catch (OperationCanceledException) { }
                catch (Exception ex)
                {
                    DebugLog($"Startup TryLoadSavedTokenAsync warning: {ex.Message}");
                }
            });
            lock (_lifecycleLock)
            {
                _startupTokenCts = tokenCts;
                _startupTokenTask = tokenTask;
            }



            // Cấu hình Tự động cập nhật (Auto-Update)

            // Đăng ký sự kiện để tự thiết kế giao diện thông báo

            AutoUpdater.CheckForUpdateEvent += (args) =>

            {

                if (args.Error == null)

                {

                    if (args.IsUpdateAvailable)

                    {

                        var updateWindow = new UpdateNotificationWindow(args);

                        updateWindow.ShowDialog();

                    }

                }

            };



            // Không chạy ZipExtractor / app mới bằng quyền Admin để tránh lệch %AppData% (mất token Drive) và tránh Windows UIPI chặn bộ gõ UniKey/EVKey
            AutoUpdater.RunUpdateAsAdmin = false;

            // Thêm ?t=... để tránh bị lưu bộ nhớ đệm (Cache) của GitHub

            AutoUpdater.Start($"https://raw.githubusercontent.com/htcomputercantho-afk/Quan-Ly-Nhan-Su-Thue/main/update.xml?t={System.DateTime.Now.Ticks}");



            // Force Standard Vietnamese Culture (Ignore Local OS Overrides)

            var culture = new System.Globalization.CultureInfo("vi-VN", false);

            culture.DateTimeFormat.ShortDatePattern = "dd/MM/yyyy";

            culture.DateTimeFormat.DateSeparator = "/";



            // Thiết lập tên viết tắt các ngày trong tuần tránh bị cắt cụt 1 ký tự

            culture.DateTimeFormat.AbbreviatedDayNames = new string[] { "CN", "T2", "T3", "T4", "T5", "T6", "T7" };

            culture.DateTimeFormat.ShortestDayNames = new string[] { "CN", "T2", "T3", "T4", "T5", "T6", "T7" };



            System.Threading.Thread.CurrentThread.CurrentCulture = culture;

            System.Threading.Thread.CurrentThread.CurrentUICulture = culture;

            CultureInfo.DefaultThreadCurrentCulture = culture;

            CultureInfo.DefaultThreadCurrentUICulture = culture;



            FrameworkElement.LanguageProperty.OverrideMetadata(

                typeof(FrameworkElement),

                new FrameworkPropertyMetadata(

                    System.Windows.Markup.XmlLanguage.GetLanguage(culture.IetfLanguageTag)));



            // Workaround for Unikey/WPF bug where Vietnamese typing gets disabled

            EventManager.RegisterClassHandler(typeof(System.Windows.Controls.TextBox), UIElement.GotKeyboardFocusEvent, new System.Windows.Input.KeyboardFocusChangedEventHandler((s, args) =>

            {

                if (s is System.Windows.Controls.TextBox tb)

                {

                    System.Windows.Input.InputMethod.SetIsInputMethodEnabled(tb, true);

                    System.Windows.Input.InputMethod.SetIsInputMethodSuspended(tb, false);

                }

            }));



            EventManager.RegisterClassHandler(typeof(System.Windows.Controls.PasswordBox), UIElement.GotKeyboardFocusEvent, new System.Windows.Input.KeyboardFocusChangedEventHandler((s, args) =>

            {

                if (s is System.Windows.Controls.PasswordBox pb)

                {

                    System.Windows.Input.InputMethod.SetIsInputMethodEnabled(pb, true);

                    System.Windows.Input.InputMethod.SetIsInputMethodSuspended(pb, false);

                }

            }));



            DebugLog("Application_Startup Fired");

            try

            {
                // BẮT BUỘC: Phục hồi giao dịch Pull bị gián đoạn TRƯỚC KHI mở AppDbContext hoặc chạy migration
                var recovery = GoogleDriveSyncService.RecoverInterruptedPullIfNeeded();
                if (!recovery.CanStartApplication)
                {
                    DebugLog($"Startup aborted due to failed Pull recovery: {recovery.Message}");
                    MessageBox.Show(
                        $"Không thể khởi động ứng dụng vì quá trình phục hồi cơ sở dữ liệu chưa hoàn tất:\n\n{recovery.Message}\n\n" +
                        "Hệ thống đã giữ nguyên các tệp sao lưu/journal để tránh mất dữ liệu.",
                        "Lỗi Phục Hồi Cơ Sở Dữ Liệu",
                        MessageBoxButton.OK,
                        MessageBoxImage.Error);
                    Shutdown(1);
                    return;
                }

                // Khởi tạo cơ sở dữ liệu

                using (var context = new AppDbContext())

                {

                    DebugLog("Ensuring Database Created...");

                    context.Database.EnsureCreated();







                    // Detect if migration is pending and perform auto-backup

                    if (IsSchemaUpdatePending(context))

                    {

                        PerformBackup("before_migration");

                    }





                    // Cập nhật cấu trúc bảng Vai trò (Roles) và thêm cột RoleId vào Users

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS Roles (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            Name TEXT NOT NULL,

                            Description TEXT NULL,

                            PermissionsJson TEXT NULL,

                            IsSystem INTEGER NOT NULL DEFAULT 0,

                            CreatedAt TEXT NOT NULL

                        );");



                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Users ADD COLUMN RoleId INTEGER NULL;"); } catch { }



                    try

                    {

                        var adminRole = context.Roles.FirstOrDefault(r => r.Id == 1 || r.Name.Contains("Quản trị viên"));

                        if (adminRole == null)

                        {

                            adminRole = new TaxPersonnelManagement.Models.Role

                            {

                                Id = 1,

                                Name = "Quản trị viên",

                                Description = "Toàn quyền quản trị hệ thống và tất cả các phân hệ",

                                PermissionsJson = "[\"*\"]",

                                IsSystem = true,

                                CreatedAt = DateTime.Now

                            };

                            context.Roles.Add(adminRole);

                            context.SaveChanges();

                        }

                        else if (!adminRole.IsSystem)

                        {

                            adminRole.IsSystem = true;

                            context.SaveChanges();

                        }



                        var adminUser = context.Users.FirstOrDefault(u => u.Username.ToLower() == "admin");

                        if (adminUser != null && (adminUser.RoleId == null || adminUser.RoleId == 0))

                        {

                            adminUser.RoleId = adminRole.Id;

                            context.SaveChanges();

                        }

                    }

                    catch { }



                    // Cập nhật cấu trúc bảng Phòng ban (Departments)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS Departments (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            Name TEXT NOT NULL

                        );");



                    // Cập nhật cấu trúc bảng Chức vụ (Positions)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS Positions (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            Name TEXT NOT NULL

                        );");

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Positions ADD COLUMN DepartmentName TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Positions ADD COLUMN GroupType TEXT"); } catch { }



                    // Đảm bảo các chức danh lãnh đạo & các tổ cơ bản có trong bảng Positions

                    try

                    {

                        var existingPositions = context.Positions.Where(p => p.DepartmentName != "__ĐẢNG__").ToList();

                        

                        // Sửa Phó tổ trưởng nếu đang bị gán nhầm vào Ban lãnh đạo

                        var wrongViceTeamLeaders = existingPositions.Where(p => p.Name.Equals("Phó tổ trưởng", StringComparison.OrdinalIgnoreCase) && p.GroupType == "Ban lãnh đạo").ToList();

                        foreach (var p in wrongViceTeamLeaders)

                        {

                            p.GroupType = "Các Tổ";

                        }



                        // Danh sách chức vụ mặc định theo nhóm chuẩn của ngành thuế

                        var defaultPositions = new (string Name, string GroupType)[]

                        {

                            ("Chi cục trưởng", "Ban lãnh đạo"),

                            ("Phó Chi cục trưởng", "Ban lãnh đạo"),

                            ("Tổ trưởng", "Các Tổ"),

                            ("Phó Tổ trưởng", "Các Tổ"),

                            ("Công chức", "Các Tổ"),

                            ("Kiểm tra viên chính", "Các Tổ"),

                            ("Kiểm tra viên", "Các Tổ"),

                            ("Chuyên viên", "Các Tổ"),

                            ("Nhân viên", "Các Tổ")

                        };



                        foreach (var def in defaultPositions)

                        {

                            if (!existingPositions.Any(p => p.Name.Equals(def.Name, StringComparison.OrdinalIgnoreCase)))

                            {

                                context.Positions.Add(new Position { Name = def.Name, GroupType = def.GroupType });

                            }

                        }



                        context.SaveChanges();

                    }

                    catch { }



                    // Cập nhật cấu trúc bảng Chức danh quy hoạch (PlanningPositions)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS PlanningPositions (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            Name TEXT NOT NULL

                        );");



                    // Cập nhật cấu trúc bảng Ngạch công chức (Ranks)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS Ranks (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            Code TEXT NOT NULL,

                            Name TEXT NOT NULL

                        );");



                    // Manual Migration for AvatarBase64 (Try-Catch to ignore if exists)

                    try

                    {

                        context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN AvatarBase64 TEXT");

                    }

                    catch { /* Column likely exists */ }



                    // Manual Migration for Hometown and CurrentResidence

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN Hometown TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN CurrentResidence TEXT"); } catch { }



                    // Manual Migration for TrainingClasses and PersonnelTrainings

                    try

                    {

                        context.Database.ExecuteSqlRaw(@"

                            CREATE TABLE IF NOT EXISTS TrainingClasses (

                                Id INTEGER PRIMARY KEY AUTOINCREMENT,

                                ClassName TEXT NOT NULL,

                                ParticipationDate TEXT,

                                DecisionNumber TEXT,

                                DecisionDate TEXT,

                                DecisionUnit TEXT

                            );");



                        context.Database.ExecuteSqlRaw(@"

                            CREATE TABLE IF NOT EXISTS PersonnelTrainings (

                                Id INTEGER PRIMARY KEY AUTOINCREMENT,

                                PersonnelId INTEGER NOT NULL,

                                TrainingClassId INTEGER NOT NULL,

                                FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE,

                                FOREIGN KEY (TrainingClassId) REFERENCES TrainingClasses(Id) ON DELETE CASCADE

                            );");

                    }

                    catch { }



                    // Manual Migration for Tab 2 Fields (Position History)

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PositionDecisionDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PositionCalculationDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PositionYear TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN DetailedWorkHistory TEXT"); } catch { }



                    // Manual Migration for Tab 3 Fields (Retirement Info)

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN RetirementDate TEXT"); } catch { }



                    // Manual Migration for Status Decision Info (Luân chuyển, điều động, thôi việc, nghỉ hưu...)

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN StatusDecisionNumber TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN StatusDecisionDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN StatusEffectiveDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN StatusDecisionUnit TEXT"); } catch { }



                    // Manual Migration for Tab 4 Fields (Party Info)

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyEntryDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyOfficialDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyCell TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyIntroducer1Name TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyIntroducer1Position TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyIntroducer1Workplace TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyIntroducer2Name TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyIntroducer2Position TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyIntroducer2Workplace TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyIntroducingOrganization TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PartyDecisionDate TEXT"); } catch { }



                    // Manual Migration for Tab 5 Fields (Leave Info)

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN TotalAnnualLeaveDays INTEGER DEFAULT 12"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN LeaveYearsWorked TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN LeaveCalculationDate TEXT"); } catch { }

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS LeaveHistories (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            PersonnelId INTEGER NOT NULL,

                            LeaveType TEXT NOT NULL,

                            StartDate TEXT NOT NULL,

                            EndDate TEXT NOT NULL,

                            DurationDays REAL NOT NULL,

                            Reason TEXT,

                            SystemNote TEXT,

                            FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE



                        );");



                    // Manual Migration for LeaveYear (Feature: Year Selection)

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE LeaveHistories ADD COLUMN LeaveYear INTEGER"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE LeaveHistories ADD COLUMN SystemNote TEXT"); } catch { }



                    // Manual Migration for Tab 6 Fields (Salary Info)

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN CurrentSalaryStep TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN CurrentSalaryCoefficient REAL DEFAULT 0"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN ExceedFramePercent REAL DEFAULT 0"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN PositionAllowance TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN SalaryReservationDeadline TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN NextSalaryStepDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN SalaryIncreaseDelayType TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN ExpectedSalaryIncreaseDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN SalaryHistoryLog TEXT"); } catch { }



                    // Tự động nâng cấp cấu trúc bảng Quá trình lương (SalaryRecords)

                    bool needsMigration = false;

                    try

                    {

                        // Kiểm tra xem có cột lỗi không

                        context.Database.ExecuteSqlRaw("SELECT SalaryLevel FROM SalaryRecords LIMIT 1");

                        needsMigration = true;

                    }

                    catch

                    {

                        try

                        {

                            context.Database.ExecuteSqlRaw("SELECT SalaryLevel_Old FROM SalaryRecords LIMIT 1");

                            needsMigration = true;

                        }

                        catch { }

                    }



                    if (needsMigration)

                    {

                        try

                        {

                            context.Database.ExecuteSqlRaw("ALTER TABLE SalaryRecords RENAME TO SalaryRecords_Backup");



                            // Tạo bảng mới với cấu trúc chuẩn

                            context.Database.ExecuteSqlRaw(@"

                                CREATE TABLE SalaryRecords (

                                    Id INTEGER PRIMARY KEY AUTOINCREMENT,

                                    PersonnelId INTEGER NOT NULL,

                                    StartDate TEXT,

                                    EndDate TEXT,

                                    SalaryCalculationDate TEXT,

                                    RankCode TEXT,

                                    SalaryStep TEXT,

                                    Coefficient TEXT,

                                    Percentage REAL NOT NULL DEFAULT 0,

                                    DecisionNumber TEXT,

                                    DecisionDate TEXT,

                                    Note TEXT,

                                    FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE

                                );");



                            // Chép dữ liệu cũ sang (Bỏ qua cột SalaryLevel lỗi)

                            // Lưu ý: Dùng try-catch bên trong nếu có cột nào đó ở bản cực cũ không khớp

                            try

                            {

                                context.Database.ExecuteSqlRaw(@"

                                    INSERT INTO SalaryRecords (Id, PersonnelId, StartDate, EndDate, SalaryCalculationDate, RankCode, SalaryStep, Coefficient, DecisionNumber, DecisionDate, Note)

                                    SELECT Id, PersonnelId, StartDate, EndDate, SalaryCalculationDate, RankCode, SalaryStep, Coefficient, DecisionNumber, DecisionDate, Note 

                                    FROM SalaryRecords_Backup;");

                            }

                            catch { }



                            context.Database.ExecuteSqlRaw("DROP TABLE SalaryRecords_Backup");

                        }

                        catch { }

                    }



                    // Đảm bảo bảng luôn tồn tại (nếu chưa có)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS SalaryRecords (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            PersonnelId INTEGER NOT NULL,

                            StartDate TEXT,

                            EndDate TEXT,

                            SalaryCalculationDate TEXT,

                            RankCode TEXT,

                            SalaryStep TEXT,

                            Coefficient TEXT,

                            Percentage REAL NOT NULL DEFAULT 0,

                            ExceedFramePercent REAL NOT NULL DEFAULT 0,

                            DecisionNumber TEXT,

                            DecisionDate TEXT,

                            Note TEXT,

                            FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE

                        );");



                    // Các lệnh ALTER bổ sung để đảm bảo đủ cột cho các bản version trung gian

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE SalaryRecords ADD COLUMN RankCode TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE SalaryRecords ADD COLUMN SalaryStep TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE SalaryRecords ADD COLUMN DecisionNumber TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE SalaryRecords ADD COLUMN EndDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE SalaryRecords ADD COLUMN Percentage REAL DEFAULT 0"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE SalaryRecords ADD COLUMN SalaryCalculationDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE SalaryRecords ADD COLUMN StartDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE SalaryRecords ADD COLUMN ExceedFramePercent REAL DEFAULT 0"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE SalaryRecords ADD COLUMN RaiseType TEXT"); } catch { }

                    // Dọn dẹp các cột cũ không còn sử dụng



                    // Manual Migration for Tab 7 Fields (Reward Info)

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN EmulationTitles TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN RewardForms TEXT"); } catch { }



                    // Cập nhật cấu trúc bảng Hình thức kỷ luật (DisciplineTypes)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS DisciplineTypes (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            Name TEXT NOT NULL

                        );");



                    // Manual Migration for Tab 8 Fields (Discipline Info)

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN DisciplineType TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN DisciplineDecisionNumber TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN DisciplineDecisionDate TEXT"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE Personnel ADD COLUMN DisciplineReason TEXT"); } catch { }



                    // Manual Migration for Feature: Salary Config Popup

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS RankSalarySpecs (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            RankCode TEXT NOT NULL,

                            SalaryStep TEXT NOT NULL,

                            Coefficient REAL NOT NULL

                        );");



                    // Manual Migration for Salary Delay Reasons

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS SalaryDelayReasons (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            Name TEXT NOT NULL

                        );");



                    // Manual Migration for IncomeRecords

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS IncomeRecords (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            PersonnelId INTEGER NOT NULL,

                            Year INTEGER NOT NULL,

                            Month INTEGER NOT NULL,

                            IncomeType TEXT NOT NULL,

                            Amount TEXT NOT NULL,

                            Note TEXT,

                            FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE

                        );");





                    // Manual Migration for PublicHolidays

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS PublicHolidays (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            Name TEXT NOT NULL,

                            Date TEXT NOT NULL,

                            Note TEXT

                        );");



                    // Manual Migration for EvaluationRecords (Tab 9: Xếp loại)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS EvaluationRecords (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            PersonnelId INTEGER NOT NULL,

                            Year INTEGER NOT NULL,

                            Rating TEXT NOT NULL,

                            DecisionNumber TEXT,

                            DecisionDate TEXT,

                            DecisionAgency TEXT,

                            FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE

                        );");



                    // Manual Migration for PlanningRecords

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS PlanningRecords (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            PersonnelId INTEGER NOT NULL,

                            PlanningType TEXT NOT NULL,

                            Status TEXT NOT NULL,

                            CurrentPosition TEXT,

                            PlannedPosition TEXT,

                            PlannedTransitionPosition TEXT,

                            TrainingLevel TEXT,

                            PoliticalTheoryLevel TEXT,

                            PlanningTerm TEXT,

                            DecisionNumber TEXT,

                            DecisionDate TEXT,

                            DecisionUnit TEXT,

                            Evaluation3Years TEXT,

                            Note TEXT,

                            FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE

                        );");



                    // Manual Migration for PlanningTerms

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS PlanningTerms (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            TermName TEXT NOT NULL UNIQUE

                        );");



                    // Manual Migration for PersonnelDegrees (Văn bằng, chứng chỉ)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS PersonnelDegrees (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            PersonnelId INTEGER NOT NULL,

                            DegreeType TEXT NOT NULL,

                            DegreeName TEXT NOT NULL,

                            Major TEXT,

                            Institution TEXT,

                            Classification TEXT,

                            GraduationYear TEXT,

                            IssueDate TEXT,

                            TrainingForm TEXT,

                            IsPrimary INTEGER NOT NULL DEFAULT 0,

                            Note TEXT,

                            FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE

                        );");



                    // Manual Migration for RotationRecords (Luân chuyển, điều động)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS RotationRecords (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            PersonnelId INTEGER NOT NULL,

                            FromDepartment TEXT,

                            ToDepartment TEXT,

                            RotationType TEXT NOT NULL,

                            PlanType TEXT NOT NULL,

                            IsCompleted INTEGER NOT NULL DEFAULT 0,

                            DecisionNumber TEXT,

                            DecisionDate TEXT,

                            EffectiveDate TEXT,

                            Note TEXT,

                            FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE

                        );");

                    try { context.Database.ExecuteSqlRaw("CREATE INDEX IF NOT EXISTS IX_RotationRecords_PersonnelId ON RotationRecords (PersonnelId);"); } catch { }



                    // Manual Migration for DutyAssignmentRecords (Phân công nhiệm vụ - lưu PDF theo Tổ & tháng)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS DutyAssignmentRecords (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            Department TEXT NOT NULL,

                            Year INTEGER NOT NULL,

                            Month INTEGER NOT NULL,

                            EffectiveDate TEXT NOT NULL,

                            Title TEXT,

                            Note TEXT,

                            FileName TEXT NOT NULL,

                            FileSize INTEGER NOT NULL DEFAULT 0,

                            FileData BLOB NOT NULL,

                            UploadedAt TEXT NOT NULL,

                            UploadedBy TEXT

                        );");

                    try { context.Database.ExecuteSqlRaw("CREATE INDEX IF NOT EXISTS IX_DutyAssignmentRecords_Dept_Year ON DutyAssignmentRecords (Department, Year);"); } catch { }

                    // Manual Migration for DutySchedules (Lịch trực cơ quan: Thứ 7, Ngày lễ, Tết)
                    context.Database.ExecuteSqlRaw(@"
                        CREATE TABLE IF NOT EXISTS DutySchedules (
                            Id INTEGER PRIMARY KEY AUTOINCREMENT,
                            Title TEXT NOT NULL,
                            ScheduleType TEXT NOT NULL DEFAULT 'Thứ 7',
                            Month INTEGER,
                            Year INTEGER NOT NULL,
                            StartDate TEXT,
                            EndDate TEXT,
                            DocumentNumber TEXT,
                            DocumentDate TEXT,
                            IssuingUnit TEXT,
                            SourceFileName TEXT,
                            SourceFileSize INTEGER NOT NULL DEFAULT 0,
                            SourceFileData BLOB,
                            InputSource TEXT NOT NULL DEFAULT 'Manual',
                            Status TEXT NOT NULL DEFAULT 'Draft',
                            Note TEXT,
                            CreatedBy TEXT,
                            CreatedAt TEXT NOT NULL,
                            UpdatedAt TEXT,
                            ConfirmedBy TEXT,
                            ConfirmedAt TEXT
                        );");
                    try { context.Database.ExecuteSqlRaw("CREATE INDEX IF NOT EXISTS IX_DutySchedules_Year_Type ON DutySchedules (Year, ScheduleType);"); } catch { }

                    context.Database.ExecuteSqlRaw(@"
                        CREATE TABLE IF NOT EXISTS DutyDates (
                            Id INTEGER PRIMARY KEY AUTOINCREMENT,
                            DutyScheduleId INTEGER NOT NULL,
                            Date TEXT NOT NULL,
                            DayType TEXT NOT NULL DEFAULT 'Thứ 7',
                            StartTime TEXT,
                            EndTime TEXT,
                            SortOrder INTEGER NOT NULL DEFAULT 0,
                            Note TEXT,
                            UNIQUE (Id, DutyScheduleId),
                            FOREIGN KEY (DutyScheduleId) REFERENCES DutySchedules(Id) ON DELETE CASCADE
                        );");
                    try { context.Database.ExecuteSqlRaw("CREATE INDEX IF NOT EXISTS IX_DutyDates_Schedule_Date ON DutyDates (DutyScheduleId, Date);"); } catch { }

                    context.Database.ExecuteSqlRaw(@"
                        CREATE TABLE IF NOT EXISTS DutyScheduleItems (
                            Id INTEGER PRIMARY KEY AUTOINCREMENT,
                            DutyScheduleId INTEGER NOT NULL,
                            PersonnelId INTEGER,
                            FullName TEXT NOT NULL,
                            Position TEXT,
                            Department TEXT,
                            DutyContent TEXT,
                            MatchStatus TEXT NOT NULL DEFAULT 'Manual',
                            SortOrder INTEGER NOT NULL DEFAULT 0,
                            Note TEXT,
                            UNIQUE (Id, DutyScheduleId),
                            FOREIGN KEY (DutyScheduleId) REFERENCES DutySchedules(Id) ON DELETE CASCADE,
                            FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE SET NULL
                        );");
                    try { context.Database.ExecuteSqlRaw("CREATE INDEX IF NOT EXISTS IX_DutyScheduleItems_ScheduleId ON DutyScheduleItems (DutyScheduleId);"); } catch { }
                    try { context.Database.ExecuteSqlRaw("CREATE INDEX IF NOT EXISTS IX_DutyScheduleItems_PersonnelId ON DutyScheduleItems (PersonnelId);"); } catch { }

                    context.Database.ExecuteSqlRaw(@"
                        CREATE TABLE IF NOT EXISTS DutyScheduleEntries (
                            Id INTEGER PRIMARY KEY AUTOINCREMENT,
                            DutyScheduleId INTEGER NOT NULL,
                            DutyScheduleItemId INTEGER NOT NULL,
                            DutyDateId INTEGER NOT NULL,
                            IsAssigned INTEGER NOT NULL DEFAULT 1,
                            ShiftNote TEXT,
                            UNIQUE (DutyScheduleItemId, DutyDateId),
                            FOREIGN KEY (DutyScheduleId) REFERENCES DutySchedules(Id) ON DELETE CASCADE,
                            FOREIGN KEY (DutyScheduleItemId, DutyScheduleId) REFERENCES DutyScheduleItems(Id, DutyScheduleId) ON DELETE CASCADE,
                            FOREIGN KEY (DutyDateId, DutyScheduleId) REFERENCES DutyDates(Id, DutyScheduleId) ON DELETE CASCADE
                        );");
                    try { context.Database.ExecuteSqlRaw("CREATE INDEX IF NOT EXISTS IX_DutyScheduleEntries_Schedule_Date ON DutyScheduleEntries (DutyScheduleId, DutyDateId);"); } catch { }



                    // Manual Migration for WorkHistoryRecords (Quá trình công tác chi tiết theo giai đoạn)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS WorkHistoryRecords (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            PersonnelId INTEGER NOT NULL,

                            FromDate TEXT,

                            ToDate TEXT,

                            Position TEXT NOT NULL,

                            Department TEXT,

                            OrganizationUnit TEXT,

                            DepartmentOrUnit TEXT,

                            Note TEXT,

                            OrderIndex INTEGER DEFAULT 0,

                            FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE

                        );");

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE WorkHistoryRecords ADD COLUMN Department TEXT;"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE WorkHistoryRecords ADD COLUMN OrganizationUnit TEXT;"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE WorkHistoryRecords ADD COLUMN IsPartyConcurrent INTEGER DEFAULT 0;"); } catch { }

                    try { context.Database.ExecuteSqlRaw("ALTER TABLE WorkHistoryRecords ADD COLUMN PartyPosition TEXT;"); } catch { }

                    try { context.Database.ExecuteSqlRaw("CREATE INDEX IF NOT EXISTS IX_WorkHistoryRecords_PersonnelId ON WorkHistoryRecords (PersonnelId);"); } catch { }



                    // Tự động phân tách Department và OrganizationUnit từ DepartmentOrUnit cho dữ liệu cũ nếu chưa có

                    try

                    {

                        var unmigratedWh = context.WorkHistoryRecords

                            .Where(w => string.IsNullOrEmpty(w.Department) && !string.IsNullOrEmpty(w.DepartmentOrUnit))

                            .ToList();

                        if (unmigratedWh.Any())

                        {

                            foreach (var w in unmigratedWh)

                            {

                                string text = w.DepartmentOrUnit!.Trim();

                                int cIdx = text.IndexOf(',');

                                if (cIdx >= 0)

                                {

                                    w.Department = text.Substring(0, cIdx).Trim();

                                    w.OrganizationUnit = text.Substring(cIdx + 1).Trim();

                                }

                                else

                                {

                                    w.Department = text;

                                }

                            }

                            context.SaveChanges();

                        }

                    }

                    catch { }



                    // Tự động chuẩn hóa Quá trình công tác: Bên Đảng hiện TRƯỚC bên chuyên môn bằng dấu ";" (bỏ ngoặc đơn, bỏ chữ "Kiêm")

                    try

                    {

                        var unnormalizedWh = context.WorkHistoryRecords

                            .Where(w => (!string.IsNullOrEmpty(w.Position) && (w.Position.Contains(";") || w.Position.Contains(",") || w.Position.Contains("(") || w.Position.Contains("Kiêm") || w.Position.Contains("kiêm"))) ||

                                        (!string.IsNullOrEmpty(w.PartyPosition) && (w.PartyPosition.Contains("Kiêm") || w.PartyPosition.Contains("kiêm"))) ||

                                        (string.IsNullOrEmpty(w.Department) && !string.IsNullOrEmpty(w.DepartmentOrUnit)))

                            .ToList();

                        bool changedWh = false;

                        foreach (var w in unnormalizedWh)

                        {

                            string oldPos = w.Position ?? "";

                            string oldParty = w.PartyPosition ?? "";

                            Views.PersonnelDetailView.NormalizeWorkHistoryRecord(w);

                            if (w.Position != oldPos || w.PartyPosition != oldParty)

                            {

                                changedWh = true;

                            }

                        }

                        if (changedWh)

                        {

                            context.SaveChanges();

                        }



                        // Chuẩn hóa văn bản DetailedWorkHistory cũ cho toàn bộ hồ sơ cán bộ:

                        // Đảm bảo định dạng "Chức vụ Đảng; Chức danh chuyên môn - Đơn vị công tác" (không ngoặc đơn, không chữ Kiêm)

                        var allPersonnelWithHistory = context.Personnel

                            .Include(p => p.WorkHistoryRecords)

                            .Where(p => !string.IsNullOrEmpty(p.DetailedWorkHistory) || (p.WorkHistoryRecords != null && p.WorkHistoryRecords.Any()))

                            .ToList();

                        bool changedP = false;

                        foreach (var p in allPersonnelWithHistory)

                        {

                            string newDetailed = "";

                            if (p.WorkHistoryRecords != null && p.WorkHistoryRecords.Count > 0)

                            {

                                newDetailed = Views.PersonnelDetailView.GenerateDetailedWorkHistoryText(p.WorkHistoryRecords);

                            }

                            else if (!string.IsNullOrWhiteSpace(p.DetailedWorkHistory))

                            {

                                var parsed = Views.PersonnelDetailView.ParseWorkHistoryTextToRecords(p.DetailedWorkHistory!);

                                if (parsed.Count > 0)

                                {

                                    newDetailed = Views.PersonnelDetailView.GenerateDetailedWorkHistoryText(parsed);

                                }

                            }



                            if (!string.IsNullOrWhiteSpace(newDetailed) && newDetailed != p.DetailedWorkHistory)

                            {

                                p.DetailedWorkHistory = newDetailed;

                                changedP = true;

                            }

                        }

                        if (changedP)

                        {

                            context.SaveChanges();

                        }

                        // Chuẩn hóa PositionCalculationDate dừng theo StatusEffectiveDate cho các trường hợp không phải Đang công tác

                        var nonWorkingPersonnel = context.Personnel

                            .Where(p => !string.IsNullOrEmpty(p.Status) && p.Status != "Đang công tác" && p.StatusEffectiveDate != null && p.PositionCalculationDate == null)

                            .ToList();

                        if (nonWorkingPersonnel.Count > 0)

                        {

                            foreach (var p in nonWorkingPersonnel)

                            {

                                p.PositionCalculationDate = p.StatusEffectiveDate;

                            }

                            context.SaveChanges();

                        }

                    }

                    catch (Exception ex)

                    {

                        DebugLog($"[App Init] Lỗi chuẩn hóa dữ liệu: {ex.Message}");

                    }



                    // Manual Migration for WorkHistorySuggestions (Danh mục gợi ý quá trình công tác độc lập)

                    context.Database.ExecuteSqlRaw(@"

                        CREATE TABLE IF NOT EXISTS WorkHistorySuggestions (

                            Id INTEGER PRIMARY KEY AUTOINCREMENT,

                            Category TEXT NOT NULL,

                            Name TEXT NOT NULL

                        );");

                    try { context.Database.ExecuteSqlRaw("CREATE UNIQUE INDEX IF NOT EXISTS IX_WorkHistorySuggestions_Cat_Name ON WorkHistorySuggestions (Category, Name);"); } catch { }



                    // Khởi tạo các nhiệm kỳ quy hoạch mặc định nếu bảng trống

                    if (!context.PlanningTerms.Any())

                    {

                        context.PlanningTerms.Add(new PlanningTerm { TermName = "2021-2026" });

                        context.PlanningTerms.Add(new PlanningTerm { TermName = "2026-2031" });

                        context.PlanningTerms.Add(new PlanningTerm { TermName = "2031-2036" });

                        context.SaveChanges();

                    }

                    // Cập nhật nơi cấp CCCD mặc định nếu còn trống

                    var emptyIdentityPersonnel = context.Personnel

                        .Where(p => string.IsNullOrEmpty(p.IdentityCardPlace) || p.IdentityCardPlace == "---")

                        .ToList();



                    if (emptyIdentityPersonnel.Any())

                    {

                        foreach (var p in emptyIdentityPersonnel)

                        {

                            p.IdentityCardPlace = "Cục Cảnh sát quản lý hành chính về trật tự xã hội";

                        }

                        context.SaveChanges();

                        DebugLog($"Updated {emptyIdentityPersonnel.Count} personnel records with default Identity Place.");

                    }



                    // Ensure holidays for current and next year

                    EnsureHolidaysSeeded(context);







                    // Seed Salary Delay Reasons if empty

                    var delayCount = context.Database.ExecuteSqlRaw("SELECT COUNT(*) FROM SalaryDelayReasons"); // This returns -1 for SELECT usually with ExecuteSqlRaw, need scalar

                                                                                                                // Actually, ExecuteSqlRaw returns interactions.

                                                                                                                // Let's just try insert ignoring conflicts or check via EF.



                    // Better verify if empty using EF since schema is now ensured

                    if (!context.SalaryDelayReasons.Any())

                    {

                        context.Database.ExecuteSqlRaw("INSERT INTO SalaryDelayReasons (Id, Name) VALUES (1, 'Lùi 3 tháng (Khiển trách)')");

                        context.Database.ExecuteSqlRaw("INSERT INTO SalaryDelayReasons (Id, Name) VALUES (2, 'Lùi 6 tháng (Cảnh cáo)')");

                        context.Database.ExecuteSqlRaw("INSERT INTO SalaryDelayReasons (Id, Name) VALUES (3, 'Lùi 12 tháng (Giáng chức/Cách chức)')");

                        context.Database.ExecuteSqlRaw("INSERT INTO SalaryDelayReasons (Id, Name) VALUES (4, 'Nghỉ không lương')");

                    }



                    // Manual Migration for Nullable Dates (Schema Fix)

                    bool needDateFix = false;

                    using (var command = context.Database.GetDbConnection().CreateCommand())

                    {

                        command.CommandText = "PRAGMA table_info(Personnel)";

                        context.Database.OpenConnection();

                        using (var result = command.ExecuteReader())

                        {

                            while (result.Read())

                            {

                                if (result["name"].ToString() == "DateOfBirth" && Convert.ToInt32(result["notnull"]) == 1)

                                {

                                    needDateFix = true;

                                    break;

                                }

                            }

                        }

                        context.Database.CloseConnection();

                    }



                    // Manual Migration for Nullable EndDate in LeaveHistories

                    bool needLeaveDateFix = false;

                    using (var command = context.Database.GetDbConnection().CreateCommand())

                    {

                        command.CommandText = "PRAGMA table_info(LeaveHistories)";

                        context.Database.OpenConnection();

                        using (var result = command.ExecuteReader())

                        {

                            while (result.Read())

                            {

                                if (result["name"].ToString() == "EndDate" && Convert.ToInt32(result["notnull"]) == 1)

                                {

                                    needLeaveDateFix = true;

                                    break;

                                }

                            }

                        }

                        context.Database.CloseConnection();

                    }



                    if (needLeaveDateFix)

                    {

                        DebugLog("Migrating LeaveHistories table to allow nullable EndDate...");

                        using (var transaction = context.Database.BeginTransaction())

                        {

                            try

                            {

                                context.Database.ExecuteSqlRaw("ALTER TABLE LeaveHistories RENAME TO LeaveHistories_Old");

                                context.Database.ExecuteSqlRaw(@"

                                    CREATE TABLE LeaveHistories (

                                        Id INTEGER PRIMARY KEY AUTOINCREMENT,

                                        PersonnelId INTEGER NOT NULL,

                                        LeaveType TEXT NOT NULL,

                                        StartDate TEXT NOT NULL,

                                        EndDate TEXT, -- NULLABLE NOW

                                        DurationDays REAL NOT NULL,

                                        Reason TEXT,

                                        LeaveYear INTEGER,

                                        SystemNote TEXT,

                                        FOREIGN KEY (PersonnelId) REFERENCES Personnel(Id) ON DELETE CASCADE

                                    );");

                                context.Database.ExecuteSqlRaw(@"

                                    INSERT INTO LeaveHistories (Id, PersonnelId, LeaveType, StartDate, EndDate, DurationDays, Reason, LeaveYear, SystemNote)

                                    SELECT Id, PersonnelId, LeaveType, StartDate, EndDate, DurationDays, Reason, LeaveYear, SystemNote FROM LeaveHistories_Old");

                                context.Database.ExecuteSqlRaw("DROP TABLE LeaveHistories_Old");

                                transaction.Commit();

                                DebugLog("LeaveHistories Migration Successful.");

                            }

                            catch (Exception ex)

                            {

                                transaction.Rollback();

                                DebugLog("LeaveHistories Migration Failed: " + ex.Message);

                                throw;

                            }

                        }

                    }



                    if (needDateFix)



                    {

                        DebugLog("Migrating Personnel table to allow nullable dates...");

                        using (var transaction = context.Database.BeginTransaction())

                        {

                            try

                            {

                                // 1. Đổi tên bảng cũ để sao lưu

                                context.Database.ExecuteSqlRaw("ALTER TABLE Personnel RENAME TO Personnel_Old");



                                // 2. Tạo bảng mới với cấu trúc chuẩn

                                // We use a broad schema that matches current Entity

                                context.Database.ExecuteSqlRaw(@"

                                    CREATE TABLE Personnel (

                                        Id INTEGER PRIMARY KEY AUTOINCREMENT,

                                        StaffId TEXT,

                                        FullName TEXT NOT NULL,

                                        DateOfBirth TEXT, -- Now Nullable

                                        Gender TEXT,

                                        PhoneNumber TEXT,

                                        IdentityCardNumber TEXT,

                                        IdentityCardPlace TEXT,

                                        SocialSecurityNumber TEXT,

                                        Email TEXT,

                                        BirthPlace TEXT,

                                        Hometown TEXT,

                                        CurrentResidence TEXT,

                                        Ethnicity TEXT,

                                        Religion TEXT,

                                        Department TEXT,

                                        Position TEXT,

                                        RankCode TEXT,

                                        RankName TEXT,

                                        TaxAuthorityStartDate TEXT, -- Now Nullable

                                        StartDate TEXT, -- Now Nullable

                                        Status TEXT,

                                        EducationLevel TEXT,

                                        Major TEXT,

                                        University TEXT,

                                        StateManagementLevel TEXT,

                                        PoliticalTheoryLevel TEXT,

                                        ITSkillLevel TEXT,

                                        LanguageSkillLevel TEXT,

                                        AvatarBase64 TEXT,

                                        TotalAnnualLeaveDays INTEGER DEFAULT 12,

                                        LeaveYearsWorked TEXT,

                                        LeaveCalculationDate TEXT,

                                        CurrentSalaryStep TEXT,

                                        CurrentSalaryCoefficient REAL DEFAULT 0,

                                        ExceedFramePercent REAL DEFAULT 0,

                                        PositionAllowance TEXT,

                                        SalaryReservationDeadline TEXT,

                                        NextSalaryStepDate TEXT,

                                        SalaryIncreaseDelayType TEXT,

                                        ExpectedSalaryIncreaseDate TEXT,

                                        SalaryHistoryLog TEXT,

                                        EmulationTitles TEXT,

                                        RewardForms TEXT,

                                        DisciplineType TEXT,

                                        DisciplineDecisionNumber TEXT,

                                        DisciplineDecisionDate TEXT,

                                        DisciplineReason TEXT,

                                        PositionDecisionDate TEXT,

                                        PositionCalculationDate TEXT,

                                        PositionYear TEXT,

                                        DetailedWorkHistory TEXT,

                                        RetirementDate TEXT,

                                        PartyEntryDate TEXT,

                                        PartyOfficialDate TEXT,

                                        PartyCell TEXT,

                                        PartyIntroducer1Name TEXT,

                                        PartyIntroducer1Position TEXT,

                                        PartyIntroducer1Workplace TEXT,

                                        PartyIntroducer2Name TEXT,

                                        PartyIntroducer2Position TEXT,

                                        PartyIntroducer2Workplace TEXT,

                                        PartyIntroducingOrganization TEXT,

                                        PartyDecisionDate TEXT

                                    )");



                                // 3. Copy Data

                                context.Database.ExecuteSqlRaw(@"

                                    INSERT INTO Personnel (

                                        Id, StaffId, FullName, DateOfBirth, Gender, PhoneNumber, IdentityCardNumber, IdentityCardPlace,

                                        SocialSecurityNumber, Email, BirthPlace, Hometown, CurrentResidence, Ethnicity, Religion, Department, Position,

                                        RankCode, RankName, TaxAuthorityStartDate, StartDate, Status, EducationLevel, Major,

                                        University, StateManagementLevel, PoliticalTheoryLevel, ITSkillLevel, LanguageSkillLevel, AvatarBase64,

                                        TotalAnnualLeaveDays, LeaveYearsWorked, LeaveCalculationDate, CurrentSalaryStep, CurrentSalaryCoefficient, ExceedFramePercent,

                                        PositionAllowance, SalaryReservationDeadline, NextSalaryStepDate, SalaryIncreaseDelayType,

                                        ExpectedSalaryIncreaseDate, SalaryHistoryLog, EmulationTitles, RewardForms,

                                        DisciplineType, DisciplineDecisionNumber, DisciplineDecisionDate, DisciplineReason,

                                        PositionDecisionDate, PositionCalculationDate, PositionYear, DetailedWorkHistory,

                                        RetirementDate, PartyEntryDate, PartyOfficialDate,

                                        PartyCell, PartyIntroducer1Name, PartyIntroducer1Position, PartyIntroducer1Workplace,

                                        PartyIntroducer2Name, PartyIntroducer2Position, PartyIntroducer2Workplace,

                                        PartyIntroducingOrganization, PartyDecisionDate

                                    )

                                    SELECT 

                                        Id, StaffId, FullName, DateOfBirth, Gender, PhoneNumber, IdentityCardNumber, IdentityCardPlace,

                                        SocialSecurityNumber, Email, BirthPlace, Hometown, CurrentResidence, Ethnicity, Religion, Department, Position,

                                        RankCode, RankName, TaxAuthorityStartDate, StartDate, Status, EducationLevel, Major,

                                        University, StateManagementLevel, PoliticalTheoryLevel, ITSkillLevel, LanguageSkillLevel, AvatarBase64,

                                        TotalAnnualLeaveDays, LeaveYearsWorked, LeaveCalculationDate, CurrentSalaryStep, CurrentSalaryCoefficient, ExceedFramePercent,

                                        PositionAllowance, SalaryReservationDeadline, NextSalaryStepDate, SalaryIncreaseDelayType,

                                        ExpectedSalaryIncreaseDate, SalaryHistoryLog, EmulationTitles, RewardForms,

                                        DisciplineType, DisciplineDecisionNumber, DisciplineDecisionDate, DisciplineReason,

                                        PositionDecisionDate, PositionCalculationDate, PositionYear, DetailedWorkHistory,

                                        RetirementDate, PartyEntryDate, PartyOfficialDate,

                                        PartyCell, PartyIntroducer1Name, PartyIntroducer1Position, PartyIntroducer1Workplace,

                                        PartyIntroducer2Name, PartyIntroducer2Position, PartyIntroducer2Workplace,

                                        PartyIntroducingOrganization, PartyDecisionDate

                                    FROM Personnel_Old");



                                // 4. Xóa bảng tạm cũ

                                context.Database.ExecuteSqlRaw("DROP TABLE Personnel_Old");



                                transaction.Commit();

                                DebugLog("Migration Successful.");

                            }

                            catch (Exception ex)

                            {

                                transaction.Rollback();

                                DebugLog("Migration Failed: " + ex.Message);

                                throw;

                            }

                        }

                    }



                    DebugLog("Database Created/Updated.");



                    // Tự động đồng bộ chuẩn hóa ngày dự kiến nâng lương và thời gian lùi lương theo TT 03/2021/TT-BNV

                    try

                    {

                        SalaryHelper.SyncAllPersonnelSalaryIncreases(context);

                    }

                    catch (Exception exSync)

                    {

                        DebugLog("SalaryHelper.SyncAllPersonnelSalaryIncreases error: " + exSync.Message);

                    }

                }



                // Xác minh và khôi phục trạng thái Dirty bền vững (không block UI thread) trước khi mở màn hình chính
                await RestorePersistentDirtyStateAsync().ConfigureAwait(true);

                // Show Login View

                DebugLog("Showing LoginView...");

                var loginView = new LoginView();

                loginView.Show();

                DebugLog("LoginView Shown.");

            }

            catch (System.Exception ex)
            {
                DebugLog($"Error: {ex.Message}\n{ex.StackTrace}");
                MessageBox.Show($"Lỗi khởi động: {ex.Message}\n{ex.StackTrace}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                await RequestCoordinatedShutdownAsync(ShutdownReason.StartupError, exitCode: 1);
            }

        }



        public static void DebugLog(string message)

        {

            try

            {

                System.IO.File.AppendAllText("debug.log", $"{System.DateTime.Now}: {message}\n");

            }

            catch { }

        }



        /// <summary>

        /// Thực hiện sao lưu cơ sở dữ liệu vào thư mục backup.

        /// </summary>

        /// <param name="reason">Lý do sao lưu để gắn vào tên file.</param>

        public static void PerformBackup(string reason = "manual")

        {

            try

            {

                GoogleDriveSyncService.CheckpointDatabase();

                string dbPath = Path.Combine(System.AppContext.BaseDirectory, "tax_personnel.db");

                if (!File.Exists(dbPath))

                {

                    DebugLog($"Backup skipped: DB file not found at {dbPath}");

                    return;

                }



                string backupDir = Path.Combine(System.AppContext.BaseDirectory, "backup");

                if (!Directory.Exists(backupDir))

                {

                    Directory.CreateDirectory(backupDir);

                }



                string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");

                string backupPath = Path.Combine(backupDir, $"tax_personnel_{reason}_{timestamp}.db");



                File.Copy(dbPath, backupPath, true);

                DebugLog($"Backup successful: {backupPath} (Reason: {reason})");



                // Tự động dọn dẹp: Chỉ giữ lại 5 bản sao lưu gần nhất

                try

                {

                    int maxBackups = 5;

                    var directory = new DirectoryInfo(backupDir);

                    var files = directory.GetFiles("tax_personnel_*.db")

                                         .OrderByDescending(f => f.CreationTime)

                                         .ToList();



                    if (files.Count > maxBackups)

                    {

                        for (int i = maxBackups; i < files.Count; i++)

                        {

                            files[i].Delete();

                            DebugLog($"Auto-cleanup: Deleted old backup {files[i].Name}");

                        }

                    }

                }

                catch (Exception ex)

                {

                    DebugLog($"Auto-cleanup failed: {ex.Message}");

                }



            }

            catch (Exception ex)

            {

                DebugLog($"Backup failed: {ex.Message}");

            }

        }

        internal sealed class UpdateBackupResult
        {
            public bool Succeeded { get; init; }
            public string? BackupPath { get; init; }
            public string Message { get; init; } = string.Empty;
        }

        /// <summary>
        /// Sao lưu an toàn dành riêng cho luồng Update: giữ Exclusive DB Barrier xuyên suốt checkpoint, copy và xác minh integrity/MD5.
        /// </summary>
        internal static async System.Threading.Tasks.Task<UpdateBackupResult> TryCreateSafeUpdateBackupAsync(
            string reason = "auto_update",
            string? dbPathOverride = null,
            Func<string, bool>? checkpointFunc = null,
            TimeSpan? barrierTimeout = null,
            System.Threading.CancellationToken cancellationToken = default,
            Func<string, string, bool>? copyFunc = null)
        {
            try
            {
                cancellationToken.ThrowIfCancellationRequested();

                if (DbSyncCoordinator.IsFailClosed)
                    return new UpdateBackupResult { Succeeded = false, Message = "Hệ thống đang ở trạng thái Fail-Closed." };

                string dbPath = string.IsNullOrWhiteSpace(dbPathOverride)
                    ? Path.Combine(System.AppContext.BaseDirectory, "tax_personnel.db")
                    : dbPathOverride;

                if (!File.Exists(dbPath))
                    return new UpdateBackupResult { Succeeded = false, Message = $"Không tìm thấy file cơ sở dữ liệu tại {dbPath}." };

                var barrier = await DbSyncCoordinator.TryAcquireExclusiveBarrierAsync(
                    barrierTimeout ?? TimeSpan.FromSeconds(15),
                    cancellationToken).ConfigureAwait(false);

                if (!barrier.IsQuiesced || barrier.ExclusiveLease == null)
                    return new UpdateBackupResult { Succeeded = false, Message = "Không thể khóa cơ sở dữ liệu để sao lưu an toàn trước khi cập nhật." };

                string backupDir = Path.Combine(Path.GetDirectoryName(dbPath)!, "backup");
                string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                string backupPath = Path.Combine(backupDir, $"tax_personnel_{reason}_{timestamp}.db");

                await using (barrier.ExclusiveLease)
                {
                    bool checkpointOk = (checkpointFunc ?? GoogleDriveSyncService.CheckpointDatabaseStrict)(dbPath);
                    if (!checkpointOk)
                        return new UpdateBackupResult { Succeeded = false, Message = "Checkpoint WAL thất bại, không thể tạo bản sao lưu nhất quán." };

                    string? srcMd5 = GoogleDriveSyncService.ComputeFileMd5(dbPath);
                    long srcLength = new FileInfo(dbPath).Length;
                    if (string.IsNullOrWhiteSpace(srcMd5) || srcLength <= 0)
                        return new UpdateBackupResult { Succeeded = false, Message = "Không thể xác minh dữ liệu nguồn trước khi sao lưu." };

                    if (!Directory.Exists(backupDir))
                        Directory.CreateDirectory(backupDir);

                    if (!(copyFunc ?? GoogleDriveSyncService.CopyAndFlushToDisk)(dbPath, backupPath))
                        return new UpdateBackupResult { Succeeded = false, Message = "Không thể sao chép và flush bản sao lưu xuống đĩa." };

                    if (!File.Exists(backupPath))
                        return new UpdateBackupResult { Succeeded = false, Message = "File sao lưu không tồn tại sau khi sao chép." };

                    long dstLength = new FileInfo(backupPath).Length;
                    string? dstMd5 = GoogleDriveSyncService.ComputeFileMd5(backupPath);
                    if (dstLength != srcLength ||
                        !string.Equals(dstMd5, srcMd5, StringComparison.OrdinalIgnoreCase) ||
                        !GoogleDriveSyncService.VerifySqliteSnapshotFile(backupPath))
                    {
                        try { File.Delete(backupPath); } catch { }
                        return new UpdateBackupResult { Succeeded = false, Message = "Bản sao lưu không đạt kiểm tra toàn vẹn hoặc sai MD5." };
                    }
                }

                try
                {
                    int maxBackups = 5;
                    var directory = new DirectoryInfo(backupDir);
                    var files = directory.GetFiles("tax_personnel_*.db")
                                         .OrderByDescending(f => f.CreationTime)
                                         .ToList();

                    if (files.Count > maxBackups)
                    {
                        for (int i = maxBackups; i < files.Count; i++)
                        {
                            files[i].Delete();
                            DebugLog($"Auto-cleanup: Deleted old backup {files[i].Name}");
                        }
                    }
                }
                catch (Exception ex)
                {
                    DebugLog($"Auto-cleanup failed: {ex.Message}");
                }

                DebugLog($"Safe update backup successful: {backupPath} (Reason: {reason})");
                return new UpdateBackupResult
                {
                    Succeeded = true,
                    BackupPath = backupPath,
                    Message = "Sao lưu trước cập nhật thành công."
                };
            }
            catch (OperationCanceledException)
            {
                return new UpdateBackupResult { Succeeded = false, Message = "Sao lưu trước cập nhật đã bị hủy." };
            }
            catch (Exception ex)
            {
                DebugLog($"Safe update backup failed: {ex.Message}");
                return new UpdateBackupResult { Succeeded = false, Message = ex.Message };
            }
        }

        internal static bool IsPullReadyForRestart(PullResult? pullResult)
            => pullResult != null && pullResult.IsSuccess && pullResult.RestartGateSealed;



        private bool IsSchemaUpdatePending(AppDbContext context)

        {

            try

            {

                using (var command = context.Database.GetDbConnection().CreateCommand())

                {

                    // 1. Kiểm tra cột EndDate trong LeaveHistories (đã đổi thành nullable chưa?)

                    command.CommandText = "PRAGMA table_info(LeaveHistories)";

                    context.Database.OpenConnection();

                    using (var reader = command.ExecuteReader())

                    {

                        while (reader.Read())

                        {

                            if (reader["name"].ToString() == "EndDate" && Convert.ToInt32(reader["notnull"]) == 1)

                                return true;

                        }

                    }

                    context.Database.CloseConnection();



                    // 2. Kiểm tra xem bảng IncomeRecords đã tồn tại chưa

                    command.CommandText = "SELECT name FROM sqlite_master WHERE type='table' AND name='IncomeRecords'";

                    context.Database.OpenConnection();

                    var result = command.ExecuteScalar();

                    context.Database.CloseConnection();

                    if (result == null) return true;

                }

            }

            catch (Exception ex)

            {

                DebugLog($"CheckSchemaUpdate failed: {ex.Message}");

            }

            return false;

        }



        private void EnsureHolidaysSeeded(AppDbContext context)

        {

            int currentYear = DateTime.Now.Year;

            SeedHolidaysForYear(context, currentYear - 1); // Ensure last year

            SeedHolidaysForYear(context, currentYear);

            SeedHolidaysForYear(context, currentYear + 1);

        }



        private void SeedHolidaysForYear(AppDbContext context, int year)

        {

            // Kiểm tra dữ liệu mẫu của năm này đã được tạo chưa

            if (context.PublicHolidays.Any(h => h.Date.Year == year)) return;



            var holidays = new System.Collections.Generic.List<PublicHoliday>();



            // Solar Fixed

            holidays.Add(new PublicHoliday { Name = "Tết Dương lịch", Date = new DateTime(year, 1, 1) });

            holidays.Add(new PublicHoliday { Name = "Ngày Giải phóng", Date = new DateTime(year, 4, 30) });

            holidays.Add(new PublicHoliday { Name = "Ngày Quốc tế Lao động", Date = new DateTime(year, 5, 1) });

            holidays.Add(new PublicHoliday { Name = "Ngày Quốc khánh", Date = new DateTime(year, 9, 2) });

            holidays.Add(new PublicHoliday { Name = "Ngày Quốc khánh (bổ sung)", Date = new DateTime(year, 9, 1) });



            // Lunar Holidays using ChineseLunisolarCalendar

            ChineseLunisolarCalendar lunar = new ChineseLunisolarCalendar();



            // 1. Giỗ tổ Hùng Vương (10/03 Âm lịch)

            try

            {

                DateTime hungKings = GetSolarFromLunar(lunar, year, 3, 10);

                holidays.Add(new PublicHoliday { Name = "Giỗ tổ Hùng Vương", Date = hungKings });

            }

            catch { }



            // 2. Tết Nguyên Đán (Từ 29/12 hoặc 30/12 đến mùng 4 Tết)

            try

            {

                // Mùng 1, 2, 3, 4 Tết

                holidays.Add(new PublicHoliday { Name = "Tết Nguyên Đán", Date = GetSolarFromLunar(lunar, year, 1, 1) });

                holidays.Add(new PublicHoliday { Name = "Tết Nguyên Đán", Date = GetSolarFromLunar(lunar, year, 1, 2) });

                holidays.Add(new PublicHoliday { Name = "Tết Nguyên Đán", Date = GetSolarFromLunar(lunar, year, 1, 3) });

                holidays.Add(new PublicHoliday { Name = "Tết Nguyên Đán", Date = GetSolarFromLunar(lunar, year, 1, 4) });



                // Đêm Giao thừa (Ngày cuối cùng của năm trước)

                // Phải tính dựa trên năm hiện tại trừ 1 để ra ngày cuối cùng

                DateTime firstDayOfNewYear = GetSolarFromLunar(lunar, year, 1, 1);

                holidays.Add(new PublicHoliday { Name = "Tết Nguyên Đán (Giao thừa)", Date = firstDayOfNewYear.AddDays(-1) });

            }

            catch { }



            context.PublicHolidays.AddRange(holidays);

            context.SaveChanges();

            DebugLog($"Auto-seeded holidays for year {year}.");

        }



        private DateTime GetSolarFromLunar(ChineseLunisolarCalendar lunar, int year, int lMonth, int lDay)

        {

            try

            {

                DateTime date1 = lunar.ToDateTime(year, lMonth, lDay, 0, 0, 0, 0);

                if (date1.Year == year || (lMonth == 1 && date1.Year == year)) return date1;

            }

            catch { }



            try

            {

                DateTime date2 = lunar.ToDateTime(year - 1, lMonth, lDay, 0, 0, 0, 0);

                return date2;

            }

            catch { }



            return new DateTime(year, lMonth, lDay);

        }



        /// <summary>
        /// Khôi phục trạng thái IsDataDirty từ sync_state.json và đối chiếu MD5 sau khi checkpoint WAL.
        /// Nguyên tắc fail-safe: mọi trường hợp thiếu baseline, lỗi đọc, checkpoint busy hoặc sai MD5 đều đặt IsDataDirty = true.
        /// Không tăng DataVersion khi chỉ đọc và đối chiếu trạng thái.
        /// </summary>
        internal static async System.Threading.Tasks.Task RestorePersistentDirtyStateAsync(
            string? dbPathOverride = null,
            string? syncStatePathOverride = null,
            TimeSpan? lockTimeout = null)
        {
            string targetDbPath = string.IsNullOrWhiteSpace(dbPathOverride)
                ? Path.Combine(System.AppContext.BaseDirectory, "tax_personnel.db")
                : dbPathOverride;

            try
            {
                await using var syncLock = await DbSyncCoordinator
                    .AcquireSyncLockAsync(lockTimeout ?? TimeSpan.FromSeconds(10))
                    .ConfigureAwait(false);

                var readStatus = GoogleDriveSyncService.TryReadSyncState(
                    syncStatePathOverride,
                    out var syncState,
                    out var corruptBackupPath,
                    out var readError);

                if (readStatus == GoogleDriveSyncService.SyncStateReadStatus.Corrupted)
                {
                    IsDataDirty = true;
                    DebugLog($"RestorePersistentDirtyState: sync_state.json bị hỏng ({readError}). Đã giữ bản gốc tại '{corruptBackupPath}'. Đặt IsDataDirty = true.");
                    return;
                }

                if (readStatus == GoogleDriveSyncService.SyncStateReadStatus.Missing || syncState == null)
                {
                    if (File.Exists(targetDbPath))
                    {
                        IsDataDirty = true;
                        DebugLog("RestorePersistentDirtyState: Chưa có sync_state.json nhưng đã có DB local. Đặt IsDataDirty = true.");
                    }
                    return;
                }

                if (syncState.HasUnpushedChanges == true)
                {
                    IsDataDirty = true;
                    DebugLog("RestorePersistentDirtyState: HasUnpushedChanges = true. Giữ IsDataDirty = true.");
                    return;
                }

                if (string.IsNullOrWhiteSpace(syncState.LastLocalDbMd5))
                {
                    if (File.Exists(targetDbPath))
                    {
                        IsDataDirty = true;
                        DebugLog("RestorePersistentDirtyState: LastLocalDbMd5 rỗng. Đặt IsDataDirty = true.");
                    }
                    return;
                }

                if (!File.Exists(targetDbPath))
                {
                    IsDataDirty = true;
                    DebugLog("RestorePersistentDirtyState: Không tìm thấy file database local. Đặt IsDataDirty = true.");
                    return;
                }

                bool checkpointOk = GoogleDriveSyncService.CheckpointDatabaseStrict(targetDbPath);
                if (!checkpointOk)
                {
                    IsDataDirty = true;
                    DebugLog("RestorePersistentDirtyState: Checkpoint WAL không thành công (busy hoặc lỗi). Đặt IsDataDirty = true.");
                    return;
                }

                string? currentMd5 = GoogleDriveSyncService.ComputeFileMd5(targetDbPath);
                if (string.IsNullOrWhiteSpace(currentMd5))
                {
                    IsDataDirty = true;
                    DebugLog("RestorePersistentDirtyState: Không tính được MD5 database local. Đặt IsDataDirty = true.");
                    return;
                }

                if (!string.Equals(currentMd5, syncState.LastLocalDbMd5.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    IsDataDirty = true;
                    DebugLog($"RestorePersistentDirtyState: MD5 local ({currentMd5}) khác baseline ({syncState.LastLocalDbMd5}). Đặt IsDataDirty = true.");
                    return;
                }

                // Chỉ xác nhận sạch khi tất cả điều kiện đều hợp lệ và nhất quán
                IsDataDirty = false;
                DebugLog("RestorePersistentDirtyState: Baseline MD5 trùng khớp và hợp lệ. IsDataDirty = false.");
            }
            catch (Exception ex)
            {
                IsDataDirty = true;
                DebugLog($"RestorePersistentDirtyState error: {ex.Message}. Đặt IsDataDirty = true.");
            }
        }

        internal static bool CanCurrentUserUploadToDrive()
        {
            if (CurrentUser == null)
                return true;
            if (CurrentUser.Role == Models.UserRole.Admin)
                return true;
            return Services.PermissionService.HasPermission(Models.PermissionRegistry.BackupRestore_Manage);
        }

        public enum AppLifecycleState
        {
            Running,
            DrainingForLogout,
            ShuttingDown,
            RestartPending,
            Exited
        }

        public enum ShutdownReason
        {
            NormalClose,
            NormalCloseWithoutPush,
            RestartAfterPull,
            RestartAfterRestore,
            LoginExit,
            UpdateExit,
            StartupError,
            SessionEnding
        }

        public sealed class RestartRequest
        {
            public string ExecutablePath { get; init; } = string.Empty;
            public string? Arguments { get; init; }

            public static RestartRequest CurrentExecutable()
            {
                string? exePath = Environment.ProcessPath ?? System.Diagnostics.Process.GetCurrentProcess().MainModule?.FileName;
                return new RestartRequest { ExecutablePath = exePath ?? string.Empty };
            }
        }

        public sealed class ShutdownResult
        {
            public bool Succeeded { get; init; }
            public bool UpgradedFromLogout { get; init; }
            public bool FinalPushAttempted { get; init; }
            public bool FinalPushSucceeded { get; init; }
            public bool SkippedPushBecauseFailClosed { get; init; }
            public bool SkippedPushBecauseClean { get; init; }
            public bool SkippedPushBecauseUserDeclined { get; init; }
            public bool SkippedPushBecauseRestart { get; init; }
            public bool SkippedPushBecauseNotConnected { get; init; }
            public bool SkippedPushBecauseAlreadyPushed { get; init; }
            public bool RestartStarted { get; init; }
            public string Message { get; init; } = string.Empty;
        }

        internal sealed class LifecycleCoordinatorHooks
        {
            public Func<FinalSyncOperationLease, CancellationToken, Task<PushResult>>? FinalPushExecutor { get; set; }
            public Func<TimeSpan, CancellationToken, Task<DbQuiesceResult>>? DbBarrierExecutor { get; set; }
            public Func<bool>? HasDriveConnectionOrToken { get; set; }
            public Func<bool>? IsDriveConnected { get; set; }
            public Func<CancellationToken, Task<bool>>? EnsureDriveConnected { get; set; }
            public Action<int>? ShutdownAppAction { get; set; }
            public Action<RestartRequest>? StartRestartProcessAction { get; set; }
            public TimeSpan? FinalPushTimeout { get; set; }
            public TimeSpan? DbBarrierAttemptTimeout { get; set; }
        }

        private static readonly object _lifecycleLock = new();
        private static AppLifecycleState _lifecycleState = AppLifecycleState.Running;
        private static Task<ShutdownResult>? _activeShutdownTask;
        private static Task<bool>? _activeLogoutTask;
        private static bool _finalPushExecutedInSession = false;
        private static bool _finalPushSucceededInSession = false;
        private static bool _upgradedFromLogout = false;
        private static Task? _startupTokenTask;
        private static CancellationTokenSource? _startupTokenCts;
        private static Task? _startupSyncTask;
        private static CancellationTokenSource? _startupSyncCts;

        internal static bool IsShutdownCommitted { get; private set; }
        internal static AppLifecycleState LifecycleState { get { lock (_lifecycleLock) return _lifecycleState; } }
        internal static bool WasUpgradedFromLogout { get { lock (_lifecycleLock) return _upgradedFromLogout; } }

        internal static bool TryRegisterStartupSyncTask(Func<CancellationToken, Task> taskFactory)
        {
            if (taskFactory == null) throw new ArgumentNullException(nameof(taskFactory));

            lock (_lifecycleLock)
            {
                if (_lifecycleState != AppLifecycleState.Running ||
                    _activeShutdownTask != null ||
                    DbSyncCoordinator.IsShutdownSharedSealed ||
                    SyncOperationMutex.IsShutdownOrDraining)
                {
                    return false;
                }

                var cts = new CancellationTokenSource();
                _startupSyncCts = cts;
                _startupSyncTask = taskFactory(cts.Token);
                return true;
            }
        }

        internal static void ClearStartupSyncTaskOnCompletion()
        {
            lock (_lifecycleLock)
            {
                _startupSyncTask = null;
                _startupSyncCts = null;
            }
        }

        internal static void RegisterStartupSyncTask(Task task, CancellationTokenSource cts)
        {
            lock (_lifecycleLock)
            {
                _startupSyncTask = task;
                _startupSyncCts = cts;
            }
        }

        public static Task<ShutdownResult> RequestCoordinatedRestartAsync(
            ShutdownReason reason,
            RestartRequest? restart = null,
            CancellationToken cancellationToken = default)
        {
            return RequestCoordinatedShutdownAsync(
                reason,
                exitCode: 0,
                restart: restart ?? RestartRequest.CurrentExecutable(),
                hooks: null,
                cancellationToken: cancellationToken);
        }

        public static Task<ShutdownResult> RequestCoordinatedShutdownAsync(
            ShutdownReason reason,
            int exitCode = 0,
            RestartRequest? restart = null,
            CancellationToken cancellationToken = default)
        {
            return RequestCoordinatedShutdownAsync(reason, exitCode, restart, hooks: null, cancellationToken: cancellationToken);
        }

        internal static Task<ShutdownResult> RequestCoordinatedShutdownAsync(
            ShutdownReason reason,
            int exitCode,
            RestartRequest? restart,
            LifecycleCoordinatorHooks? hooks,
            CancellationToken cancellationToken = default)
        {
            // Cho phép hủy TRƯỚC khi đóng bất kỳ Gate nào
            cancellationToken.ThrowIfCancellationRequested();

            Task<ShutdownResult>? existingTask = null;
            Task<ShutdownResult>? ownedTask = null;

            lock (_lifecycleLock)
            {
                if (_activeShutdownTask != null)
                {
                    existingTask = _activeShutdownTask;
                }
                else
                {
                    bool wasLogout = _lifecycleState == AppLifecycleState.DrainingForLogout || _activeLogoutTask != null;
                    _upgradedFromLogout = wasLogout;
                    _lifecycleState = restart != null ? AppLifecycleState.RestartPending : AppLifecycleState.ShuttingDown;

                    // Đóng Shared Access Gate ngay trước mọi await
                    DbSyncCoordinator.SealSharedAccessForShutdown();

                    var tokenCts = _startupTokenCts;
                    var syncCts = _startupSyncCts;
                    var tokenTask = _startupTokenTask;
                    var syncTask = _startupSyncTask;
                    var logoutTask = _activeLogoutTask;

                    ownedTask = ExecuteCoordinatedShutdownCoreAsync(
                        reason,
                        exitCode,
                        restart,
                        wasLogout,
                        tokenCts,
                        syncCts,
                        tokenTask,
                        syncTask,
                        logoutTask,
                        hooks);
                    _activeShutdownTask = ownedTask;
                }
            }

            if (existingTask != null)
                return existingTask;

            return ownedTask!;
        }

        private static async Task<ShutdownResult> ExecuteCoordinatedShutdownCoreAsync(
            ShutdownReason reason,
            int exitCode,
            RestartRequest? restart,
            bool wasUpgradedFromLogout,
            CancellationTokenSource? tokenCts,
            CancellationTokenSource? syncCts,
            Task? tokenTask,
            Task? syncTask,
            Task<bool>? priorLogoutTask,
            LifecycleCoordinatorHooks? hooks)
        {
            bool finalPushAttempted = false;
            bool finalPushSucceeded = false;
            bool skippedFailClosed = false;
            bool skippedClean = false;
            bool skippedUserDeclined = false;
            bool skippedRestart = false;
            bool skippedNotConnected = false;
            bool skippedAlreadyPushed = false;
            bool restartStarted = false;
            bool dbBarrierQuiescedOrFailClosed = false;
            string? failureReason = null;

            try
            {
                try { tokenCts?.Cancel(); } catch { }
                try { syncCts?.Cancel(); } catch { }

                // Đóng Sync Gate (hoặc nâng cấp Logout Drain), chờ Sync cũ (bao gồm Pull Phase 2) và nhận Final Lease duy nhất
                await using var finalLease = await SyncOperationMutex.BeginShutdownDrainAndAcquireFinalLeaseAsync(CancellationToken.None).ConfigureAwait(false);

                if (tokenTask != null)
                {
                    try { await tokenTask.ConfigureAwait(false); } catch { }
                }
                if (syncTask != null)
                {
                    try { await syncTask.ConfigureAwait(false); } catch { }
                }
                if (priorLogoutTask != null)
                {
                    try { await priorLogoutTask.ConfigureAwait(false); } catch { }
                }

                if (DbSyncCoordinator.IsFailClosed)
                {
                    skippedFailClosed = true;
                    dbBarrierQuiescedOrFailClosed = true;
                    DebugLog($"CoordinatedShutdown: System is Fail-Closed ({DbSyncCoordinator.FailClosedReason}). Skipping DB barrier and Final Push; preserving rescue files.");
                }
                else
                {
                    // Chờ DB quiescence qua Exclusive Barrier (có giới hạn số lần thử để tránh treo vô hạn khi tắt app)
                    TimeSpan attemptTimeout = hooks?.DbBarrierAttemptTimeout ?? TimeSpan.FromSeconds(5);
                    var barrierExecutor = hooks?.DbBarrierExecutor ?? DbSyncCoordinator.TryAcquireExclusiveBarrierAsync;
                    DbQuiesceResult? barrier = null;
                    int maxAttempts = hooks?.DbBarrierExecutor != null ? 10 : 3;

                    for (int attempt = 0; attempt < maxAttempts && !DbSyncCoordinator.IsFailClosed; attempt++)
                    {
                        barrier = await barrierExecutor(attemptTimeout, CancellationToken.None).ConfigureAwait(false);
                        if (barrier.Status == DbQuiesceStatus.Quiesced || barrier.Status == DbQuiesceStatus.FailClosed)
                            break;

                        // Giải phóng finalizer / SQLite pool nếu còn lease chưa kịp đóng
                        try
                        {
                            GC.Collect();
                            GC.WaitForPendingFinalizers();
                            Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
                        }
                        catch { }

                        await Task.Delay(50).ConfigureAwait(false);
                    }

                    if (DbSyncCoordinator.IsFailClosed || barrier?.Status == DbQuiesceStatus.FailClosed)
                    {
                        skippedFailClosed = true;
                        dbBarrierQuiescedOrFailClosed = true;
                    }
                    else if (barrier?.Status == DbQuiesceStatus.Quiesced && barrier.ExclusiveLease != null)
                    {
                        bool isDirtyAfterQuiesce;
                        long versionAfterQuiesce;

                        // Chỉ đọc Dirty và DataVersion sau khi DB đã quiesce, rồi nhả Exclusive Lease trước khi PushFinalAsync
                        await using (barrier.ExclusiveLease)
                        {
                            isDirtyAfterQuiesce = IsDataDirty;
                            versionAfterQuiesce = GetDataVersion();
                        }

                        dbBarrierQuiescedOrFailClosed = true;

                        bool alreadyPushed;
                        lock (_lifecycleLock)
                        {
                            alreadyPushed = _finalPushExecutedInSession && _finalPushSucceededInSession;
                        }

                        if (reason == ShutdownReason.RestartAfterPull || reason == ShutdownReason.RestartAfterRestore)
                        {
                            skippedRestart = true;
                        }
                        else if (reason == ShutdownReason.NormalCloseWithoutPush || !CanCurrentUserUploadToDrive())
                        {
                            skippedUserDeclined = true;
                        }
                        else if (alreadyPushed)
                        {
                            skippedAlreadyPushed = true;
                        }
                        else if (!isDirtyAfterQuiesce)
                        {
                            skippedClean = true;
                        }
                        else
                        {
                            bool hasConnOrToken = hooks?.HasDriveConnectionOrToken?.Invoke()
                                ?? (DriveSync.IsConnected || DriveSync.HasSavedToken());

                            if (!hasConnOrToken)
                            {
                                skippedNotConnected = true;
                            }
                            else
                            {
                                bool isConnected = hooks?.IsDriveConnected?.Invoke() ?? DriveSync.IsConnected;
                                if (!isConnected)
                                {
                                    try
                                    {
                                        using var connCts = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                                        isConnected = hooks?.EnsureDriveConnected != null
                                            ? await hooks.EnsureDriveConnected(connCts.Token).ConfigureAwait(false)
                                            : await DriveSync.TryLoadSavedTokenAsync(connCts.Token).ConfigureAwait(false);
                                    }
                                    catch
                                    {
                                        isConnected = false;
                                    }
                                }

                                if (!isConnected)
                                {
                                    skippedNotConnected = true;
                                }
                                else if (finalLease != null)
                                {
                                    finalPushAttempted = true;
                                    try
                                    {
                                        TimeSpan pushTimeout = hooks?.FinalPushTimeout ?? TimeSpan.FromSeconds(30);
                                        using var pushCts = new CancellationTokenSource(pushTimeout);

                                        var pushRes = hooks?.FinalPushExecutor != null
                                            ? await hooks.FinalPushExecutor(finalLease, pushCts.Token).ConfigureAwait(false)
                                            : await DriveSync.PushFinalAsync(finalLease, pushCts.Token).ConfigureAwait(false);

                                        finalPushSucceeded = pushRes.IsSuccess;
                                        if (finalPushSucceeded)
                                        {
                                            lock (_lifecycleLock)
                                            {
                                                _finalPushExecutedInSession = true;
                                                _finalPushSucceededInSession = true;
                                            }
                                        }
                                        DebugLog($"CoordinatedShutdown FinalPush (v{versionAfterQuiesce}): Status={pushRes.Status}, Success={finalPushSucceeded}");
                                    }
                                    catch (Exception pushEx)
                                    {
                                        // DB đã quiesce; Final Push thất bại vẫn giữ IsDataDirty=true và tiếp tục đóng ứng dụng an toàn
                                        finalPushSucceeded = false;
                                        DebugLog($"CoordinatedShutdown FinalPush error (v{versionAfterQuiesce}): {pushEx.Message}");
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                failureReason = ex.Message;
                DebugLog($"ExecuteCoordinatedShutdownCoreAsync error: {ex.Message}");
            }

            if (!dbBarrierQuiescedOrFailClosed)
            {
                lock (_lifecycleLock)
                {
                    // Tuyệt đối không commit Shutdown/Exited nếu DB chưa quiesce và chưa Fail-Closed; giữ nguyên Gate đóng
                    _activeShutdownTask = null;
                    if (_lifecycleState == AppLifecycleState.Exited)
                        _lifecycleState = AppLifecycleState.ShuttingDown;
                }

                return new ShutdownResult
                {
                    Succeeded = false,
                    UpgradedFromLogout = wasUpgradedFromLogout,
                    FinalPushAttempted = finalPushAttempted,
                    FinalPushSucceeded = finalPushSucceeded,
                    SkippedPushBecauseFailClosed = skippedFailClosed,
                    SkippedPushBecauseClean = skippedClean,
                    SkippedPushBecauseRestart = skippedRestart,
                    SkippedPushBecauseUserDeclined = skippedUserDeclined,
                    SkippedPushBecauseNotConnected = skippedNotConnected,
                    SkippedPushBecauseAlreadyPushed = skippedAlreadyPushed,
                    RestartStarted = false,
                    Message = failureReason ?? "Database barrier did not reach Quiesced or FailClosed."
                };
            }

            lock (_lifecycleLock)
            {
                _lifecycleState = AppLifecycleState.Exited;
                IsShutdownCommitted = true;
            }

            if (restart != null && !string.IsNullOrWhiteSpace(restart.ExecutablePath))
            {
                try
                {
                    if (hooks?.StartRestartProcessAction != null)
                    {
                        hooks.StartRestartProcessAction(restart);
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                        {
                            FileName = restart.ExecutablePath,
                            Arguments = restart.Arguments ?? string.Empty,
                            UseShellExecute = true
                        });
                    }
                    restartStarted = true;
                }
                catch (Exception ex)
                {
                    DebugLog($"Restart Process.Start error: {ex.Message}");
                }
            }

            if (hooks?.ShutdownAppAction != null)
            {
                hooks.ShutdownAppAction(exitCode);
            }
            else if (Current is App app)
            {
                app.Dispatcher.Invoke(() =>
                {
                    try { Current.Shutdown(exitCode); } catch { }
                });
            }

            return new ShutdownResult
            {
                Succeeded = true,
                UpgradedFromLogout = wasUpgradedFromLogout,
                FinalPushAttempted = finalPushAttempted,
                FinalPushSucceeded = finalPushSucceeded,
                SkippedPushBecauseFailClosed = skippedFailClosed,
                SkippedPushBecauseClean = skippedClean,
                SkippedPushBecauseRestart = skippedRestart,
                SkippedPushBecauseUserDeclined = skippedUserDeclined,
                SkippedPushBecauseNotConnected = skippedNotConnected,
                SkippedPushBecauseAlreadyPushed = skippedAlreadyPushed,
                RestartStarted = restartStarted,
                Message = "Coordinated shutdown completed."
            };
        }

        internal static Task<bool> RequestCoordinatedLogoutAsync(
            LifecycleCoordinatorHooks? hooks = null,
            CancellationToken cancellationToken = default,
            bool skipFinalPush = false)
        {
            cancellationToken.ThrowIfCancellationRequested();

            Task<bool>? existingLogout = null;
            TaskCompletionSource<bool>? ownedTcs = null;

            lock (_lifecycleLock)
            {
                if (_lifecycleState != AppLifecycleState.Running || _activeShutdownTask != null)
                {
                    if (_activeLogoutTask != null)
                    {
                        existingLogout = _activeLogoutTask;
                    }
                    else
                    {
                        return Task.FromResult(false);
                    }
                }
                else
                {
                    _lifecycleState = AppLifecycleState.DrainingForLogout;
                    ownedTcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                    _activeLogoutTask = ownedTcs.Task;
                }
            }

            if (existingLogout != null)
                return existingLogout;

            _ = RunLogoutWithTcsAsync(ownedTcs!, hooks, cancellationToken, skipFinalPush);
            return ownedTcs!.Task;
        }

        private static async Task RunLogoutWithTcsAsync(
            TaskCompletionSource<bool> tcs,
            LifecycleCoordinatorHooks? hooks,
            CancellationToken cancellationToken,
            bool skipFinalPush)
        {
            try
            {
                bool ok = await ExecuteCoordinatedLogoutCoreAsync(hooks, cancellationToken, skipFinalPush).ConfigureAwait(false);
                tcs.TrySetResult(ok);
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }
            finally
            {
                lock (_lifecycleLock)
                {
                    if (_activeLogoutTask == tcs.Task)
                        _activeLogoutTask = null;
                }
            }
        }

        private static async Task<bool> ExecuteCoordinatedLogoutCoreAsync(
            LifecycleCoordinatorHooks? hooks,
            CancellationToken cancellationToken,
            bool skipFinalPush)
        {
            try
            {
                if (DbSyncCoordinator.IsFailClosed)
                {
                    // Hệ thống đã Fail-Closed: không chạm DB, không Final Push, giữ nguyên Running để người dùng có thể thoát hoặc xử lý an toàn
                    lock (_lifecycleLock)
                    {
                        if (_lifecycleState == AppLifecycleState.DrainingForLogout)
                            _lifecycleState = AppLifecycleState.Running;
                    }
                    return true;
                }

                FinalSyncOperationLease? finalLease;
                try
                {
                    finalLease = await DbSyncCoordinator.BeginLogoutDrainAsync(cancellationToken).ConfigureAwait(false);
                }
                catch (OperationCanceledException)
                {
                    await RecoverLogoutGatesIfNotUpgradedAsync().ConfigureAwait(false);
                    return false;
                }

                await using (finalLease)
                {
                    if (!DbSyncCoordinator.IsFailClosed &&
                        finalLease != null &&
                        SyncOperationMutex.GateMode == SyncGateMode.DrainingForLogout &&
                        !DbSyncCoordinator.IsShutdownSharedSealed)
                    {
                        TimeSpan attemptTimeout = hooks?.DbBarrierAttemptTimeout ?? TimeSpan.FromSeconds(15);
                        var barrierExecutor = hooks?.DbBarrierExecutor ?? DbSyncCoordinator.TryAcquireExclusiveBarrierAsync;
                        DbQuiesceResult? barrier = null;

                        while (!DbSyncCoordinator.IsFailClosed &&
                               SyncOperationMutex.GateMode == SyncGateMode.DrainingForLogout &&
                               !DbSyncCoordinator.IsShutdownSharedSealed)
                        {
                            barrier = await barrierExecutor(attemptTimeout, CancellationToken.None).ConfigureAwait(false);
                            if (barrier.Status == DbQuiesceStatus.Quiesced || barrier.Status == DbQuiesceStatus.FailClosed)
                                break;

                            await Task.Delay(50).ConfigureAwait(false);
                        }

                        if (!DbSyncCoordinator.IsFailClosed &&
                            barrier?.Status == DbQuiesceStatus.Quiesced &&
                            barrier.ExclusiveLease != null)
                        {
                            bool isDirty;
                            await using (barrier.ExclusiveLease)
                            {
                                isDirty = IsDataDirty;
                            }

                            bool isConnected = hooks?.IsDriveConnected?.Invoke() ?? DriveSync.IsConnected;
                            if (!skipFinalPush &&
                                CanCurrentUserUploadToDrive() &&
                                isDirty &&
                                isConnected &&
                                !DbSyncCoordinator.IsFailClosed &&
                                SyncOperationMutex.GateMode == SyncGateMode.DrainingForLogout &&
                                !DbSyncCoordinator.IsShutdownSharedSealed)
                            {
                                TimeSpan pushTimeout = hooks?.FinalPushTimeout ?? TimeSpan.FromSeconds(90);
                                using var pushCts = new CancellationTokenSource(pushTimeout);
                                var pushRes = hooks?.FinalPushExecutor != null
                                    ? await hooks.FinalPushExecutor(finalLease, pushCts.Token).ConfigureAwait(false)
                                    : await DriveSync.PushFinalAsync(finalLease, pushCts.Token).ConfigureAwait(false);

                                if (pushRes.IsSuccess)
                                {
                                    lock (_lifecycleLock)
                                    {
                                        _finalPushExecutedInSession = true;
                                        _finalPushSucceededInSession = true;
                                    }
                                }
                            }
                        }
                    }
                }

                // Kiểm tra lại: nếu đã bị Shutdown nâng cấp hoặc đã Fail-Closed thì tuyệt đối không mở lại Gate và không đặt Running
                if (SyncOperationMutex.GateMode == SyncGateMode.ShuttingDown ||
                    DbSyncCoordinator.IsShutdownSharedSealed ||
                    DbSyncCoordinator.IsFailClosed)
                    return false;

                bool reopened = DbSyncCoordinator.TryCompleteLogoutAndReopenGates();
                if (reopened)
                {
                    lock (_lifecycleLock)
                    {
                        if (_lifecycleState == AppLifecycleState.DrainingForLogout)
                        {
                            _lifecycleState = AppLifecycleState.Running;
                            _finalPushExecutedInSession = false;
                            _finalPushSucceededInSession = false;
                        }
                    }
                }
                else
                {
                    await RecoverLogoutGatesIfNotUpgradedAsync().ConfigureAwait(false);
                }
                return reopened;
            }
            catch (Exception ex)
            {
                DebugLog($"ExecuteCoordinatedLogoutCoreAsync error: {ex.Message}");
                await RecoverLogoutGatesIfNotUpgradedAsync().ConfigureAwait(false);
                return false;
            }
        }

        private static async Task RecoverLogoutGatesIfNotUpgradedAsync()
        {
            if (SyncOperationMutex.GateMode == SyncGateMode.ShuttingDown ||
                DbSyncCoordinator.IsShutdownSharedSealed ||
                DbSyncCoordinator.IsFailClosed)
                return;

            try
            {
                if (SyncOperationMutex.GateMode == SyncGateMode.Open &&
                    !DbSyncCoordinator.IsShutdownSharedSealed &&
                    !DbSyncCoordinator.IsFailClosed)
                {
                    lock (_lifecycleLock)
                    {
                        if (_lifecycleState == AppLifecycleState.DrainingForLogout)
                            _lifecycleState = AppLifecycleState.Running;
                    }
                    return;
                }

                var waitStatus = await DbSyncCoordinator.WaitUntilLogoutReopenableAsync(CancellationToken.None).ConfigureAwait(false);
                if (waitStatus == LogoutReopenWaitStatus.ReadyToReopen &&
                    SyncOperationMutex.GateMode != SyncGateMode.ShuttingDown &&
                    !DbSyncCoordinator.IsShutdownSharedSealed &&
                    DbSyncCoordinator.TryCompleteLogoutAndReopenGates())
                {
                    lock (_lifecycleLock)
                    {
                        if (_lifecycleState == AppLifecycleState.DrainingForLogout)
                            _lifecycleState = AppLifecycleState.Running;
                    }
                }
            }
            catch (Exception ex)
            {
                DebugLog($"RecoverLogoutGatesIfNotUpgradedAsync error: {ex.Message}");
            }
        }

        internal static void HandleSessionEnding(SessionEndingCancelEventArgs? e)
        {
            // Phương án A: Không hủy Windows session ending, không chờ Cloud Push/mạng;
            // chỉ hủy pre-Pull token nếu có và dựa vào Persistent Dirty State (C1) + Pull Recovery (C3).
            try { _startupTokenCts?.Cancel(); } catch { }
            try { _startupSyncCts?.Cancel(); } catch { }
            DebugLog($"Application SessionEnding (Reason={e?.ReasonSessionEnding}). Allowing OS session end; data protected by Persistent Dirty State and Pull Recovery.");
        }

        private void Application_SessionEnding(object sender, SessionEndingCancelEventArgs e)
        {
            HandleSessionEnding(e);
        }

        protected override void OnExit(ExitEventArgs e)
        {
            try
            {
                DebugLog($"Application OnExit (ExitCode={e.ApplicationExitCode}). Clearing SQLite pools and finalizing process.");
                try
                {
                    Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
                }
                catch { }
            }
            finally
            {
                base.OnExit(e);
            }

            // Đảm bảo tiến trình thoát hẳn, không bị kẹt ngầm bởi thread thư viện ngoài (WebView2 / HttpClient / OAuth)
            Environment.Exit(e.ApplicationExitCode);
        }

    }

}

