using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Microsoft.Win32;
using TaxPersonnelManagement.Services;

namespace TaxPersonnelManagement.Views
{
    public partial class BackupRestoreView : UserControl
    {
        private string _dbPath;
        private string? _selectedRestoreFile;
        private readonly GoogleDriveSyncService _driveService = App.DriveSync;

        public BackupRestoreView()
        {
            InitializeComponent();
            _dbPath = Path.Combine(System.AppContext.BaseDirectory, "tax_personnel.db");
            LoadDbInfo();
            // Tự động tải token đã lưu (không mở trình duyệt)
            _ = TryAutoLoadDriveTokenAsync();
        }

        /// <summary>
        /// Hiển thị thông tin CSDL hiện tại (đường dẫn, kích thước).
        /// </summary>
        private void LoadDbInfo()
        {
            txtDbPath.Text = _dbPath;

            if (File.Exists(_dbPath))
            {
                var fileInfo = new FileInfo(_dbPath);
                double sizeKb = fileInfo.Length / 1024.0;
                if (sizeKb >= 1024)
                {
                    txtDbSize.Text = $"{sizeKb / 1024.0:F2} MB";
                }
                else
                {
                    txtDbSize.Text = $"{sizeKb:F1} KB";
                }
            }
            else
            {
                txtDbSize.Text = "Không tìm thấy file CSDL";
            }
        }

        /// <summary>
        /// Sao lưu CSDL hiện tại ra file do người dùng chọn dưới sự bảo vệ của Exclusive DB Barrier.
        /// </summary>
        private async void btnBackup_Click(object sender, RoutedEventArgs e)
        {
            btnBackup.IsEnabled = false;
            try
            {
                if (DbSyncCoordinator.IsFailClosed)
                {
                    ShowWarning("Hệ thống đang ở trạng thái bảo vệ (Fail-Closed), không thể sao lưu CSDL lúc này.", "Không Thể Sao Lưu");
                    return;
                }

                if (!File.Exists(_dbPath))
                {
                    ShowWarning("Không tìm thấy file cơ sở dữ liệu!", "Lỗi");
                    return;
                }

                var dlg = new SaveFileDialog
                {
                    Title = "Chọn nơi lưu bản sao lưu",
                    FileName = $"QLNS_Backup_{DateTime.Now:yyyyMMdd_HHmmss}.db",
                    DefaultExt = ".db",
                    Filter = "SQLite Database (.db)|*.db"
                };

                if (dlg.ShowDialog() != true)
                    return;

                var barrier = await DbSyncCoordinator.TryAcquireExclusiveBarrierAsync(TimeSpan.FromSeconds(15));
                if (!barrier.IsQuiesced || barrier.ExclusiveLease == null)
                {
                    ShowWarning("Không thể khóa CSDL để tạo bản sao lưu nhất quán. Vui lòng thử lại sau.", "Lỗi Sao Lưu");
                    return;
                }

                await using (barrier.ExclusiveLease)
                {
                    if (!GoogleDriveSyncService.CheckpointDatabaseStrict(_dbPath))
                    {
                        ShowWarning("Không thể checkpoint CSDL để tạo bản sao lưu nhất quán. Vui lòng thử lại sau.", "Lỗi Sao Lưu");
                        return;
                    }
                    File.Copy(_dbPath, dlg.FileName, overwrite: true);
                }

                var success = new SuccessWindow("Sao lưu thành công!", null, dlg.FileName, true);
                success.ShowDialog();
            }
            catch (Exception ex)
            {
                ShowWarning($"Lỗi khi sao lưu: {ex.Message}", "Lỗi Sao Lưu");
            }
            finally
            {
                btnBackup.IsEnabled = true;
            }
        }

        /// <summary>
        /// Chọn file sao lưu để phục hồi.
        /// </summary>
        private void btnSelectFile_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog
            {
                Title = "Chọn file sao lưu để phục hồi",
                DefaultExt = ".db",
                Filter = "SQLite Database (.db)|*.db"
            };

            if (dlg.ShowDialog() == true)
            {
                _selectedRestoreFile = dlg.FileName;
                var fi = new FileInfo(_selectedRestoreFile);
                double sizeKb = fi.Length / 1024.0;
                string sizeText = sizeKb >= 1024 ? $"{sizeKb / 1024.0:F2} MB" : $"{sizeKb:F1} KB";

                txtSelectedFile.Text = $"{fi.Name} ({sizeText}) - {fi.LastWriteTime:dd/MM/yyyy HH:mm}";
                txtSelectedFile.FontStyle = FontStyles.Normal;
                txtSelectedFile.Foreground = System.Windows.Media.Brushes.Black;
                btnRestore.IsEnabled = true;
            }
        }

        /// <summary>
        /// Phục hồi CSDL từ file sao lưu đã chọn thông qua pipeline thay thế an toàn C3 (Journal, Integrity Check, Barrier, Rollback).
        /// </summary>
        private async void btnRestore_Click(object sender, RoutedEventArgs e)
        {
            Window? ownerWin = Window.GetWindow(this);
            btnRestore.IsEnabled = false;
            btnBackup.IsEnabled = false;
            btnSelectFile.IsEnabled = false;
            bool restoreSucceededOrCommitted = false;
            try
            {
                if (DbSyncCoordinator.IsFailClosed)
                {
                    ShowWarning("Hệ thống đang ở trạng thái Fail-Closed, không thể phục hồi CSDL.", "Không Thể Phục Hồi");
                    return;
                }

                if (string.IsNullOrEmpty(_selectedRestoreFile) || !File.Exists(_selectedRestoreFile))
                {
                    ShowWarning("Vui lòng chọn file sao lưu hợp lệ!", "Thông Báo");
                    return;
                }

                var confirm = new ConfirmDialog("⚠ Bạn có chắc muốn phục hồi CSDL?\n\nToàn bộ dữ liệu hiện tại sẽ bị thay thế bằng dữ liệu từ file sao lưu.\nHệ thống sẽ tự động sao lưu CSDL hiện tại trước khi phục hồi.\n\nSau khi phục hồi, ứng dụng sẽ tự khởi động lại.");
                if (confirm.ShowDialog() != true) return;

                // Khóa toàn bộ MainWindow trước khi tạo AutoBackup để ngăn chỉnh sửa dữ liệu giữa AutoBackup và Pull
                if (ownerWin != null)
                    ownerWin.IsEnabled = false;

                string autoBackupPath = Path.Combine(
                    Path.GetDirectoryName(_dbPath)!,
                    $"tax_personnel_auto_backup_{DateTime.Now:yyyyMMdd_HHmmss}.db");

                long? expectedDataVersion = null;
                if (File.Exists(_dbPath))
                {
                    var preBarrier = await DbSyncCoordinator.TryAcquireExclusiveBarrierAsync(TimeSpan.FromSeconds(15));
                    if (!preBarrier.IsQuiesced || preBarrier.ExclusiveLease == null)
                    {
                        ShowWarning("Không thể khóa CSDL để tạo bản sao lưu an toàn trước khi phục hồi.", "Lỗi Phục Hồi");
                        return;
                    }

                    await using (preBarrier.ExclusiveLease)
                    {
                        if (!GoogleDriveSyncService.CheckpointDatabaseStrict(_dbPath))
                        {
                            ShowWarning("Không thể checkpoint CSDL để tạo bản sao lưu an toàn trước khi phục hồi.", "Lỗi Phục Hồi");
                            return;
                        }

                        string? srcMd5 = GoogleDriveSyncService.ComputeFileMd5(_dbPath);
                        long srcLength = new FileInfo(_dbPath).Length;
                        if (string.IsNullOrWhiteSpace(srcMd5) || srcLength <= 0 ||
                            !GoogleDriveSyncService.CopyAndFlushToDisk(_dbPath, autoBackupPath) ||
                            !File.Exists(autoBackupPath) ||
                            new FileInfo(autoBackupPath).Length != srcLength ||
                            !string.Equals(GoogleDriveSyncService.ComputeFileMd5(autoBackupPath), srcMd5, StringComparison.OrdinalIgnoreCase) ||
                            !GoogleDriveSyncService.VerifySqliteSnapshotFile(autoBackupPath))
                        {
                            try { if (File.Exists(autoBackupPath)) File.Delete(autoBackupPath); } catch { }
                            ShowWarning("Không thể tạo và xác minh bản sao lưu tự động xuống đĩa trước khi phục hồi.", "Lỗi Phục Hồi");
                            return;
                        }
                        expectedDataVersion = App.GetDataVersion();
                    }
                }

                var pullRes = await _driveService.RestoreFromLocalFileAndSealForRestartAsync(
                    _selectedRestoreFile,
                    expectedDataVersion: expectedDataVersion);

                if (App.IsPullReadyForRestart(pullRes))
                {
                    restoreSucceededOrCommitted = true;
                    var success = new SuccessWindow("Phục hồi dữ liệu thành công!\nỨng dụng sẽ tự động khởi động lại.", null, autoBackupPath, showActions: false);
                    success.ShowDialog();

                    await App.RequestCoordinatedShutdownAsync(
                        App.ShutdownReason.RestartAfterRestore,
                        exitCode: 0,
                        restart: App.RestartRequest.CurrentExecutable(),
                        hooks: null,
                        cancellationToken: CancellationToken.None);
                    return;
                }

                if (pullRes.IsSuccess && !pullRes.RestartGateSealed)
                {
                    restoreSucceededOrCommitted = true;
                    DbSyncCoordinator.SealSharedAccessForShutdown();
                    ShowWarning("Đã phục hồi CSDL nhưng không thể khóa Restart Gate an toàn. Ứng dụng sẽ đóng lại để bảo vệ dữ liệu.", "Cảnh Báo An Toàn");
                    await App.RequestCoordinatedShutdownAsync(App.ShutdownReason.NormalCloseWithoutPush);
                    return;
                }

                ShowWarning($"Không thể phục hồi dữ liệu: {pullRes.Message}\nDữ liệu hiện tại đã được bảo vệ.", "Lỗi Phục Hồi");
            }
            catch (Exception ex)
            {
                ShowWarning($"Lỗi khi phục hồi: {ex.Message}", "Lỗi Phục Hồi");
            }
            finally
            {
                if (!restoreSucceededOrCommitted)
                {
                    if (ownerWin != null) ownerWin.IsEnabled = true;
                    btnRestore.IsEnabled = !string.IsNullOrEmpty(_selectedRestoreFile) && File.Exists(_selectedRestoreFile);
                    btnBackup.IsEnabled = true;
                    btnSelectFile.IsEnabled = true;
                }
            }
        }

        // ─────────────────────────────────────────────────────────────────────
        // GOOGLE DRIVE SYNC
        // ─────────────────────────────────────────────────────────────────────

        private async Task TryAutoLoadDriveTokenAsync()
        {
            if (_driveService.IsConnected)
            {
                UpdateDriveStatusUI(true);
            }
            bool loaded = await _driveService.TryLoadSavedTokenAsync();
            UpdateDriveStatusUI(loaded);
            if (loaded)
            {
                await RefreshDriveBackupsUIAsync(promptRestoreIfFound: false);
            }
        }

        private sealed class DriveBackupDisplayItem
        {
            public string Name { get; set; } = string.Empty;
            public string MetaText { get; set; } = string.Empty;
        }

        private static string FormatByteSize(long? bytes)
        {
            if (!bytes.HasValue || bytes.Value <= 0) return "0 KB";
            double kb = bytes.Value / 1024.0;
            return kb >= 1024 ? $"{kb / 1024.0:F2} MB" : $"{kb:F0} KB";
        }

        private async Task RefreshDriveBackupsUIAsync(bool promptRestoreIfFound)
        {
            if (!_driveService.IsConnected)
            {
                pnlDriveBackups.Visibility = Visibility.Collapsed;
                icDriveBackups.ItemsSource = null;
                return;
            }

            try
            {
                var backups = await _driveService.ListCloudBackupsAsync();
                pnlDriveBackups.Visibility = Visibility.Visible;

                if (backups.Count == 0)
                {
                    icDriveBackups.ItemsSource = null;
                    txtNoDriveBackups.Visibility = Visibility.Visible;
                    txtLastSync.Text = "Drive: Chưa có bản sao lưu";
                    return;
                }

                txtNoDriveBackups.Visibility = Visibility.Collapsed;
                var latest = backups[0];
                if (latest.ModifiedTime.HasValue)
                    txtLastSync.Text = $"Drive: {latest.ModifiedTime.Value:dd/MM/yyyy HH:mm}";

                icDriveBackups.ItemsSource = backups.Select(b => new DriveBackupDisplayItem
                {
                    Name = b.Name,
                    MetaText = $"{(b.ModifiedTime.HasValue ? b.ModifiedTime.Value.ToString("dd/MM/yyyy HH:mm") : "--")}  •  {FormatByteSize(b.Size)}"
                }).ToList();

                if (promptRestoreIfFound)
                {
                    string timeStr = latest.ModifiedTime.HasValue ? latest.ModifiedTime.Value.ToString("dd/MM/yyyy HH:mm") : "--";
                    string sizeStr = FormatByteSize(latest.Size);
                    var confirm = new ConfirmDialog(
                        $"Đăng nhập Google Drive thành công!\n\n" +
                        $"Hệ thống phát hiện bản sao lưu CSDL trên tài khoản này:\n" +
                        $"• Tệp: {latest.Name}\n" +
                        $"• Dung lượng: {sizeStr}\n" +
                        $"• Cập nhật lúc: {timeStr}\n\n" +
                        $"Bạn có muốn tải về và khôi phục dữ liệu từ bản sao lưu này ngay bây giờ không?");
                    if (Window.GetWindow(this) is Window ownerWin) confirm.Owner = ownerWin;
                    if (confirm.ShowDialog() == true)
                    {
                        await RunDriveSyncAsync(isUpload: false);
                    }
                }
            }
            catch (Exception ex)
            {
                App.DebugLog($"RefreshDriveBackupsUIAsync warning: {ex.Message}");
            }
        }

        private void UpdateDriveStatusUI(bool connected)
        {
            if (connected)
            {
                ellipseStatus.Fill     = new SolidColorBrush(Color.FromRgb(46, 125, 50));
                txtDriveStatus.Text    = "Đã kết nối";
                txtDriveEmail.Text     = _driveService.GetConnectedUserDisplay();
                txtDriveConnect.Text   = "Ngắt kết nối";
                iconDriveConnect.Kind  = MaterialDesignThemes.Wpf.PackIconKind.LinkVariantOff;
                btnDriveConnect.Background = new SolidColorBrush(Color.FromRgb(198, 40, 40));
                btnDrivePush.IsEnabled = true;
                btnDrivePull.IsEnabled = true;
                borderDriveStatus.Background = new SolidColorBrush(Color.FromRgb(232, 245, 233));
            }
            else
            {
                ellipseStatus.Fill     = new SolidColorBrush(Color.FromRgb(158, 158, 158));
                txtDriveStatus.Text    = "Chưa kết nối";
                txtDriveEmail.Text     = "";
                txtLastSync.Text       = "";
                pnlDriveBackups.Visibility = Visibility.Collapsed;
                icDriveBackups.ItemsSource = null;
                txtDriveConnect.Text   = "Kết nối Google Drive";
                iconDriveConnect.Kind  = MaterialDesignThemes.Wpf.PackIconKind.LinkVariant;
                btnDriveConnect.Background = new SolidColorBrush(Color.FromRgb(21, 101, 192));
                btnDrivePush.IsEnabled = false;
                btnDrivePull.IsEnabled = false;
                borderDriveStatus.Background = new SolidColorBrush(Color.FromRgb(236, 239, 241));
            }
        }

        private async void btnDriveConnect_Click(object sender, RoutedEventArgs e)
        {
            if (!_driveService.IsConfigured)
            {
                ShowWarning("Tính năng Google Drive chưa được cấu hình.\nVui lòng liên hệ nhà phát triển để được hỗ trợ.", "Chưa Cấu Hình");
                return;
            }

            if (_driveService.IsConnected)
            {
                // Ngắt kết nối
                var confirm = new ConfirmDialog("Bạn có muốn ngắt kết nối Google Drive?\nToken xác thực sẽ bị xóa khỏi máy này.");
                if (confirm.ShowDialog() != true) return;
                _driveService.Disconnect();
                UpdateDriveStatusUI(false);
                return;
            }

            // Kết nối mới
            try
            {
                btnDriveConnect.IsEnabled = false;
                txtDriveConnect.Text = "Đang mở trình duyệt...";
                await _driveService.ConnectAsync();
                UpdateDriveStatusUI(true);
                await RefreshDriveBackupsUIAsync(promptRestoreIfFound: true);
            }
            catch (Exception ex)
            {
                ShowWarning($"Không thể kết nối Google Drive:\n{ex.Message}", "Lỗi Kết Nối");
                UpdateDriveStatusUI(false);
            }
            finally
            {
                btnDriveConnect.IsEnabled = true;
            }
        }

        private async void btnDrivePush_Click(object sender, RoutedEventArgs e)
        {
            await RunDriveSyncAsync(isUpload: true);
        }

        private async void btnDrivePull_Click(object sender, RoutedEventArgs e)
        {
            // Kiểm tra xem trên Drive đã có bản sao lưu nào chưa
            panelDriveLoading.Visibility = Visibility.Visible;
            txtDriveLoading.Text = "Đang kiểm tra dữ liệu trên Drive...";
            btnDrivePush.IsEnabled = false;
            btnDrivePull.IsEnabled = false;

            bool hasBackup = false;
            try
            {
                hasBackup = await _driveService.HasCloudBackupAsync();
            }
            finally
            {
                panelDriveLoading.Visibility = Visibility.Collapsed;
                btnDrivePush.IsEnabled = _driveService.IsConnected;
                btnDrivePull.IsEnabled = _driveService.IsConnected;
            }

            if (!hasBackup)
            {
                ShowWarning("Không tìm thấy bản sao lưu nào trên Google Drive!\n\nVui lòng bấm nút 'Đẩy lên' trước để tạo bản sao lưu dữ liệu.", "Chưa Có Bản Sao Lưu");
                return;
            }

            var confirm = new ConfirmDialog(
                "Tải dữ liệu từ Google Drive về sẽ GHI ĐÈ CSDL hiện tại.\n" +
                "Bản backup cục bộ sẽ được tự động tạo trước khi ghi đè.\n\nBạn có chắc muốn tiếp tục?");
            if (confirm.ShowDialog() != true) return;

            await RunDriveSyncAsync(isUpload: false);
        }

        private async Task RunDriveSyncAsync(bool isUpload)
        {
            if (isUpload && !App.CanCurrentUserUploadToDrive())
            {
                ShowWarning("Tài khoản nhân viên không có quyền tải dữ liệu lên Google Drive.", "Từ Chối Truy Cập");
                return;
            }

            if (SyncOperationMutex.IsShutdownOrDraining ||
                DbSyncCoordinator.IsShutdownSharedSealed ||
                DbSyncCoordinator.IsFailClosed)
            {
                ShowWarning("Hệ thống đang đóng, đăng xuất hoặc ở trạng thái Fail-Closed nên không thể bắt đầu đồng bộ mới.", "Không Thể Đồng Bộ");
                return;
            }

            panelDriveLoading.Visibility = Visibility.Visible;
            txtDriveLoading.Text = isUpload ? "Đang tải lên Drive..." : "Đang tải về từ Drive...";
            btnDrivePush.IsEnabled = false;
            btnDrivePull.IsEnabled = false;
            btnDriveConnect.IsEnabled = false;

            try
            {
                if (isUpload)
                {
                    var pushRes = await _driveService.PushDetailedAsync();
                    if (pushRes.Status == PushStatus.RemoteMissing)
                    {
                        var confirmNew = new ConfirmWindow(
                            $"{pushRes.Message}\n\n(Có thể file sao lưu cũ trên Google Drive đã bị xóa hoặc bạn vừa đổi tài khoản Google Drive).\n\nBạn có muốn tạo một bản sao lưu mới từ dữ liệu hiện tại trên máy này lên Google Drive không?",
                            "Tạo Bản Sao Lưu Mới Trên Drive");
                        if (Window.GetWindow(this) is Window parentConfirm) confirmNew.Owner = parentConfirm;

                        if (confirmNew.ShowDialog() == true)
                        {
                            pushRes = await _driveService.PushCreateNewBaselineAsync();
                        }
                        else
                        {
                            return;
                        }
                    }
                    else if (pushRes.Status == PushStatus.Conflict || pushRes.Status == PushStatus.UnknownBaseline)
                    {
                        var cloudInfo = await _driveService.GetCloudFileInfoAsync();
                        var localTime = _driveService.GetLocalDbLastWriteTime();
                        long? localBytes = File.Exists(_dbPath) ? new FileInfo(_dbPath).Length : null;

                        var confirmOverwrite = new DriveSyncConfirmDialog(
                            DriveSyncConfirmDialog.DialogMode.UploadConflict,
                            cloudInfo?.ModifiedTime,
                            cloudInfo?.Size,
                            localTime,
                            localBytes);
                        if (Window.GetWindow(this) is Window parentConfirm) confirmOverwrite.Owner = parentConfirm;

                        if (confirmOverwrite.ShowDialog() == true)
                        {
                            pushRes = await _driveService.PushForceOverwriteAsync();
                        }
                        else
                        {
                            return;
                        }
                    }

                    if (pushRes.IsSuccess)
                    {
                        await RefreshDriveBackupsUIAsync(promptRestoreIfFound: false);
                        var cloudTime = await _driveService.GetCloudModifiedTimeAsync();
                        if (cloudTime.HasValue)
                            txtLastSync.Text = $"Đồng bộ lúc: {cloudTime.Value:dd/MM/yyyy HH:mm}";

                        var successWin = new SuccessWindow("Tải lên Google Drive thành công!", "Dữ liệu CSDL đã được sao lưu an toàn trên Google Drive.");
                        if (Window.GetWindow(this) is Window parentWin) successWin.Owner = parentWin;
                        successWin.ShowDialog();
                    }
                    else if (pushRes.Status == PushStatus.Cancelled)
                    {
                        ShowWarning("Tác vụ tải lên Google Drive đã bị hủy.", "Đã Hủy");
                    }
                    else
                    {
                        ShowWarning($"Tải lên thất bại: {pushRes.Message}", "Lỗi Đồng Bộ");
                    }
                }
                else
                {
                    var pullRes = await _driveService.PullAndSealForRestartAsync();
                    if (App.IsPullReadyForRestart(pullRes))
                    {
                        var successWin = new SuccessWindow("Tải về từ Google Drive thành công!", "Ứng dụng sẽ tự động khởi động lại để áp dụng CSDL mới.");
                        if (Window.GetWindow(this) is Window parentWin) successWin.Owner = parentWin;
                        successWin.ShowDialog();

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
                        if (Window.GetWindow(this) is Window parentWin) parentWin.IsEnabled = false;
                        DbSyncCoordinator.SealSharedAccessForShutdown();
                        ShowWarning("Đã tải dữ liệu mới nhưng không thể khóa Restart Gate an toàn. Ứng dụng sẽ đóng lại để bảo vệ dữ liệu.", "Cảnh Báo An Toàn");
                        await App.RequestCoordinatedShutdownAsync(App.ShutdownReason.NormalCloseWithoutPush);
                        return;
                    }
                    else if (pullRes.Status == PullStatus.Cancelled)
                    {
                        ShowWarning("Tác vụ tải về từ Google Drive đã bị hủy.", "Đã Hủy");
                    }
                    else
                    {
                        ShowWarning($"Tải về thất bại: {pullRes.Message}", "Lỗi Đồng Bộ");
                    }
                }
            }
            catch (Exception ex)
            {
                ShowWarning($"Lỗi khi đồng bộ: {ex.Message}", "Lỗi Đồng Bộ");
            }
            finally
            {
                panelDriveLoading.Visibility = Visibility.Collapsed;
                btnDrivePush.IsEnabled = _driveService.IsConnected;
                btnDrivePull.IsEnabled = _driveService.IsConnected;
                btnDriveConnect.IsEnabled = true;
            }
        }

        private void ShowWarning(string message, string title = "Cảnh Báo")
        {
            var win = new WarningWindow(message, title);
            if (Window.GetWindow(this) is Window parentWin) win.Owner = parentWin;
            win.ShowDialog();
        }
    }
}
