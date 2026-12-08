using System.Windows;
using AutoUpdaterDotNET;

namespace TaxPersonnelManagement.Views
{
    public partial class UpdateNotificationWindow : Window
    {
        private readonly UpdateInfoEventArgs _args;
        private bool _isUpdating = false;

        public UpdateNotificationWindow(UpdateInfoEventArgs args)
        {
            InitializeComponent();
            _args = args;

            txtCurrentVersion.Text = args.InstalledVersion.ToString();
            txtNewVersion.Text = args.CurrentVersion.ToString();

            this.Loaded += UpdateNotificationWindow_Loaded;
        }

        private async void UpdateNotificationWindow_Loaded(object sender, RoutedEventArgs e)
        {
            if (!string.IsNullOrEmpty(_args.ChangelogURL))
            {
                try
                {
                    txtChangelog.Text = "Đang tải thông tin bản cập nhật...";
                    using var client = new System.Net.Http.HttpClient();
                    string url = _args.ChangelogURL;
                    if (!url.Contains("?")) url += $"?t={System.DateTime.Now.Ticks}";

                    var changelogText = await client.GetStringAsync(url);
                    if (!string.IsNullOrWhiteSpace(changelogText))
                    {
                        txtChangelog.Text = changelogText;
                    }
                    else
                    {
                        txtChangelog.Text = "Không có thông tin chi tiết cho bản cập nhật này.";
                    }
                }
                catch
                {
                    txtChangelog.Text = "Hệ thống đã sẵn sàng bản cập nhật mới với nhiều cải tiến. Vui lòng cập nhật để trải nghiệm.";
                }
            }
            else
            {
                txtChangelog.Text = "Hệ thống đã sẵn sàng bản cập nhật mới với nhiều cải tiến.";
            }
        }

        private void btnLater_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }

        internal static async System.Threading.Tasks.Task<(bool UpdateShutdownSucceeded, App.UpdateBackupResult BackupResult)> ExecuteUpdateFlowAsync(
            System.Func<System.Threading.Tasks.Task<App.UpdateBackupResult>> backupExecutor,
            System.Func<bool> downloadUpdateExecutor,
            System.Func<System.Threading.Tasks.Task<App.ShutdownResult>> shutdownExecutor)
        {
            // Giữ SynchronizationContext (STA UI thread) khi gọi downloadUpdateExecutor (AutoUpdater.DownloadUpdate)
            var backupRes = await backupExecutor();
            if (!backupRes.Succeeded)
                return (false, backupRes);

            if (downloadUpdateExecutor())
            {
                var res = await shutdownExecutor();
                return (res.Succeeded, backupRes);
            }

            return (false, backupRes);
        }

        private async void btnUpdate_Click(object sender, RoutedEventArgs e)
        {
            if (_isUpdating)
                return;

            _isUpdating = true;
            btnUpdate.IsEnabled = false;
            btnLater.IsEnabled = false;
            bool updateShutdownSucceeded = false;

            try
            {
                var (succeeded, backupRes) = await ExecuteUpdateFlowAsync(
                    () => App.TryCreateSafeUpdateBackupAsync("auto_update"),
                    () => AutoUpdater.DownloadUpdate(_args),
                    () => App.RequestCoordinatedShutdownAsync(App.ShutdownReason.UpdateExit));

                updateShutdownSucceeded = succeeded;

                if (!backupRes.Succeeded)
                {
                    var warn = new WarningWindow(
                        $"Không thể sao lưu dữ liệu an toàn trước khi cập nhật:\n{backupRes.Message}\n\nQuá trình tải cập nhật đã bị hủy để bảo vệ dữ liệu.",
                        "Lỗi Sao Lưu Trước Cập Nhật");
                    warn.Owner = this;
                    warn.ShowDialog();
                }
            }
            catch (System.Exception ex)
            {
                App.DebugLog($"UpdateNotificationWindow error: {ex.Message}");
            }
            finally
            {
                if (!updateShutdownSucceeded)
                {
                    _isUpdating = false;
                    btnUpdate.IsEnabled = true;
                    btnLater.IsEnabled = true;
                }
            }
        }

    }
}
