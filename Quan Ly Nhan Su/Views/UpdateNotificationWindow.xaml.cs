using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using AutoUpdaterDotNET;

namespace TaxPersonnelManagement.Views
{
    public partial class UpdateNotificationWindow : Window
    {
        private readonly UpdateInfoEventArgs _args;
        private bool _isUpdating = false;
        private string _rawChangelog = string.Empty;
        private bool _showAllVersions = false;

        public UpdateNotificationWindow(UpdateInfoEventArgs args)
        {
            InitializeComponent();
            _args = args;

            txtCurrentVersion.Text = $"v{args.InstalledVersion}";
            txtNewVersion.Text = $"v{args.CurrentVersion}";

            this.Loaded += UpdateNotificationWindow_Loaded;
        }

        private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ButtonState == MouseButtonState.Pressed)
                DragMove();
        }

        private void BtnToggleFullHistory_Click(object sender, RoutedEventArgs e)
        {
            _showAllVersions = !_showAllVersions;
            txtToggleFullHistory.Text = _showAllVersions ? "Thu gọn bản gần đây" : "Xem tất cả phiên bản";
            RenderChangelog(_rawChangelog);
        }

        private async void UpdateNotificationWindow_Loaded(object sender, RoutedEventArgs e)
        {
            if (!string.IsNullOrEmpty(_args.ChangelogURL))
            {
                try
                {
                    SetChangelogStatusMessage("Đang tải thông tin bản cập nhật...", "#64748B");
                    string changelogText;
                    if (Uri.TryCreate(_args.ChangelogURL, UriKind.Absolute, out var localUri) && localUri.IsFile && System.IO.File.Exists(localUri.LocalPath))
                    {
                        changelogText = await System.IO.File.ReadAllTextAsync(localUri.LocalPath);
                    }
                    else
                    {
                        using var client = new System.Net.Http.HttpClient();
                        string url = _args.ChangelogURL;
                        if (!url.Contains("?")) url += $"?t={DateTime.Now.Ticks}";
                        changelogText = await client.GetStringAsync(url);
                    }
                    if (!string.IsNullOrWhiteSpace(changelogText))
                    {
                        _rawChangelog = changelogText;
                        RenderChangelog(changelogText);
                    }
                    else
                    {
                        SetChangelogStatusMessage("Không có thông tin chi tiết cho bản cập nhật này.", "#64748B");
                    }
                }
                catch
                {
                    SetChangelogStatusMessage("Hệ thống đã sẵn sàng bản cập nhật mới với nhiều cải tiến. Vui lòng cập nhật để trải nghiệm.", "#475569");
                }
            }
            else
            {
                SetChangelogStatusMessage("Hệ thống đã sẵn sàng bản cập nhật mới với nhiều cải tiến.", "#475569");
            }
        }

        private void SetChangelogStatusMessage(string message, string hexColor)
        {
            pnlChangelog.Children.Clear();
            btnToggleFullHistory.Visibility = Visibility.Collapsed;
            pnlChangelog.Children.Add(new TextBlock
            {
                Text = message,
                FontSize = 13,
                Foreground = (Brush)new BrushConverter().ConvertFromString(hexColor)!,
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(4)
            });
        }

        private sealed class ChangelogSection
        {
            public string VersionTitle { get; set; } = string.Empty;
            public string ReleaseDate { get; set; } = string.Empty;
            public List<string> Lines { get; } = new();
        }

        private void RenderChangelog(string raw)
        {
            pnlChangelog.Children.Clear();
            var sections = ParseChangelogSections(raw);
            if (sections.Count == 0)
            {
                SetChangelogStatusMessage(raw.Trim(), "#334155");
                return;
            }

            const int defaultVisibleCount = 3;
            bool hasMore = sections.Count > defaultVisibleCount;
            btnToggleFullHistory.Visibility = hasMore ? Visibility.Visible : Visibility.Collapsed;

            var visibleSections = _showAllVersions ? sections : sections.Take(defaultVisibleCount).ToList();

            for (int i = 0; i < visibleSections.Count; i++)
            {
                var sec = visibleSections[i];
                var card = new Border
                {
                    Background = Brushes.White,
                    BorderBrush = (Brush)new BrushConverter().ConvertFromString(i == 0 ? "#BFDBFE" : "#E2E8F0")!,
                    BorderThickness = new Thickness(1),
                    CornerRadius = new CornerRadius(10),
                    Padding = new Thickness(14, 12, 14, 12),
                    Margin = new Thickness(0, 0, 0, i == visibleSections.Count - 1 ? 0 : 10)
                };

                var stack = new StackPanel();

                // Header phiên bản
                var headerDock = new DockPanel { LastChildFill = false, Margin = new Thickness(0, 0, 0, 8) };
                var leftHeader = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };

                var verBadge = new Border
                {
                    Background = (Brush)new BrushConverter().ConvertFromString(i == 0 ? "#DBEAFE" : "#F1F5F9")!,
                    CornerRadius = new CornerRadius(6),
                    Padding = new Thickness(9, 3, 9, 3),
                    Margin = new Thickness(0, 0, 8, 0)
                };
                verBadge.Child = new TextBlock
                {
                    Text = sec.VersionTitle,
                    FontSize = 12.5,
                    FontWeight = FontWeights.Bold,
                    Foreground = (Brush)new BrushConverter().ConvertFromString(i == 0 ? "#1D4ED8" : "#334155")!
                };
                leftHeader.Children.Add(verBadge);

                if (i == 0)
                {
                    var latestBadge = new Border
                    {
                        Background = (Brush)new BrushConverter().ConvertFromString("#DCFCE7")!,
                        CornerRadius = new CornerRadius(6),
                        Padding = new Thickness(8, 2, 8, 2),
                        VerticalAlignment = VerticalAlignment.Center
                    };
                    latestBadge.Child = new TextBlock
                    {
                        Text = "Mới nhất",
                        FontSize = 11,
                        FontWeight = FontWeights.Bold,
                        Foreground = (Brush)new BrushConverter().ConvertFromString("#15803D")!
                    };
                    leftHeader.Children.Add(latestBadge);
                }

                headerDock.Children.Add(leftHeader);
                DockPanel.SetDock(leftHeader, Dock.Left);

                if (!string.IsNullOrWhiteSpace(sec.ReleaseDate))
                {
                    var dateTxt = new TextBlock
                    {
                        Text = sec.ReleaseDate,
                        FontSize = 11.5,
                        Foreground = (Brush)new BrushConverter().ConvertFromString("#64748B")!,
                        VerticalAlignment = VerticalAlignment.Center
                    };
                    headerDock.Children.Add(dateTxt);
                    DockPanel.SetDock(dateTxt, Dock.Right);
                }

                stack.Children.Add(headerDock);

                // Nội dung từng dòng
                foreach (var rawLine in sec.Lines)
                {
                    string trimmed = rawLine.Trim();
                    if (string.IsNullOrWhiteSpace(trimmed)) continue;

                    string clean = CleanMarkdownTokens(trimmed);
                    if (trimmed.StartsWith("- ["))
                    {
                        string title = clean.TrimStart('-', ' ').TrimEnd(':');
                        var catPanel = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 6, 0, 3) };
                        catPanel.Children.Add(new Border
                        {
                            Width = 4,
                            Height = 14,
                            CornerRadius = new CornerRadius(2),
                            Background = (Brush)new BrushConverter().ConvertFromString("#2563EB")!,
                            Margin = new Thickness(0, 2, 8, 0),
                            VerticalAlignment = VerticalAlignment.Top
                        });
                        catPanel.Children.Add(new TextBlock
                        {
                            Text = title,
                            FontSize = 13,
                            FontWeight = FontWeights.Bold,
                            Foreground = (Brush)new BrushConverter().ConvertFromString("#0F172A")!,
                            TextWrapping = TextWrapping.Wrap
                        });
                        stack.Children.Add(catPanel);
                    }
                    else
                    {
                        bool isSubItem = trimmed.StartsWith("*");
                        string bullet = isSubItem ? "◦" : "•";
                        string body = Regex.Replace(clean, @"^[-+*]\s*", "");
                        var rowGrid = new Grid { Margin = new Thickness(isSubItem ? 24 : 12, 2, 0, 2) };
                        rowGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(14) });
                        rowGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

                        var bulletTb = new TextBlock
                        {
                            Text = bullet,
                            FontSize = 13,
                            FontWeight = FontWeights.Bold,
                            Foreground = (Brush)new BrushConverter().ConvertFromString(isSubItem ? "#64748B" : "#1D4ED8")!,
                            VerticalAlignment = VerticalAlignment.Top
                        };
                        var bodyTb = new TextBlock
                        {
                            Text = body,
                            FontSize = 12.5,
                            Foreground = (Brush)new BrushConverter().ConvertFromString("#334155")!,
                            TextWrapping = TextWrapping.Wrap,
                            LineHeight = 19
                        };
                        Grid.SetColumn(bulletTb, 0);
                        Grid.SetColumn(bodyTb, 1);
                        rowGrid.Children.Add(bulletTb);
                        rowGrid.Children.Add(bodyTb);
                        stack.Children.Add(rowGrid);
                    }
                }

                card.Child = stack;
                pnlChangelog.Children.Add(card);
            }
        }

        private static List<ChangelogSection> ParseChangelogSections(string raw)
        {
            var sections = new List<ChangelogSection>();
            ChangelogSection? current = null;

            foreach (var line in raw.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None))
            {
                string trimmed = line.Trim();
                if (trimmed.StartsWith("## "))
                {
                    string hdr = trimmed.Substring(3).Trim();
                    var parts = hdr.Split(new[] { "—", " - " }, 2, StringSplitOptions.TrimEntries);
                    current = new ChangelogSection
                    {
                        VersionTitle = parts[0],
                        ReleaseDate = parts.Length > 1 ? parts[1] : string.Empty
                    };
                    sections.Add(current);
                }
                else if (current != null)
                {
                    current.Lines.Add(line);
                }
            }

            return sections;
        }

        private static string CleanMarkdownTokens(string text)
        {
            return text.Replace("`", "").Replace("[", "").Replace("]", "");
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
