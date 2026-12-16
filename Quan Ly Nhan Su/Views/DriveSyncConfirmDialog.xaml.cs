using MaterialDesignThemes.Wpf;
using System;
using System.Windows;
using System.Windows.Media;

namespace TaxPersonnelManagement.Views
{
    public partial class DriveSyncConfirmDialog : Window
    {
        public enum DialogMode
        {
            StartupDownload,
            UploadConflict
        }

        private readonly bool _primaryMeansProceed;

        public DriveSyncConfirmDialog(
            DialogMode mode,
            DateTime? cloudTime,
            long? cloudBytes,
            DateTime? localTime,
            long? localBytes)
        {
            InitializeComponent();

            string cloudSize = FormatSize(cloudBytes);
            string localSize = FormatSize(localBytes);
            string cloudTimeStr = cloudTime.HasValue ? cloudTime.Value.ToString("dd/MM/yyyy HH:mm:ss") : "Không rõ";
            string localTimeStr = localTime.HasValue ? localTime.Value.ToString("dd/MM/yyyy HH:mm:ss") : "Không rõ";

            bool isCloudMuchSmaller = cloudBytes.HasValue && localBytes.HasValue &&
                                      localBytes.Value > 500 * 1024 &&
                                      cloudBytes.Value < localBytes.Value * 0.5;

            if (mode == DialogMode.StartupDownload)
            {
                txtLeftLabel.Text = "TRÊN GOOGLE DRIVE";
                txtLeftSize.Text = cloudSize;
                txtLeftTime.Text = cloudTimeStr;
                iconLeft.Kind = PackIconKind.GoogleDrive;

                txtRightLabel.Text = "TRÊN MÁY NÀY";
                txtRightSize.Text = localSize;
                txtRightTime.Text = localTimeStr;
                iconRight.Kind = PackIconKind.Laptop;

                if (isCloudMuchSmaller)
                {
                    brdHeader.Background = BrushFrom("#D97706");
                    iconHeader.Kind = PackIconKind.AlertOutline;
                    txtTitle.Text = "Bản trên Drive nhỏ hơn nhiều!";
                    txtSubtitle.Text = "Coi chừng CSDL trống hoặc bị ghi đè nhầm";

                    brdWarning.Visibility = Visibility.Visible;
                    txtWarning.Text = $"Bản trên Drive chỉ có {cloudSize} (máy này đang có {localSize}). Kiểm tra kỹ trước khi tải!";

                    // Nút an toàn là giữ dữ liệu trên máy (DialogResult = false), nút phụ mới là tải về
                    _primaryMeansProceed = false;
                    btnPrimary.Content = "Giữ dữ liệu trên máy";
                    btnPrimary.Background = BrushFrom("#0284C7");
                    btnSecondary.Content = "Vẫn tải về";
                    btnSecondary.Foreground = BrushFrom("#B91C1C");
                    btnSecondary.BorderBrush = BrushFrom("#FCA5A5");
                    btnSecondary.Background = BrushFrom("#FEF2F2");
                }
                else
                {
                    brdHeader.Background = BrushFrom("#0284C7");
                    iconHeader.Kind = PackIconKind.CloudDownloadOutline;
                    txtTitle.Text = "Có dữ liệu mới trên Google Drive";
                    txtSubtitle.Text = "Tải bản mới nhất từ Drive về máy này?";

                    _primaryMeansProceed = true;
                    btnPrimary.Content = "Tải về máy";
                    btnSecondary.Content = "Để sau";
                }
            }
            else
            {
                // UploadConflict: Máy này (trái) -> Drive (phải)
                brdHeader.Background = BrushFrom("#DC2626");
                iconHeader.Kind = PackIconKind.AlertCircleOutline;
                txtTitle.Text = "Xung đột dữ liệu Google Drive";
                txtSubtitle.Text = "Drive đang có bản khác từ máy khác";

                txtLeftLabel.Text = "TRÊN MÁY NÀY";
                txtLeftSize.Text = localSize;
                txtLeftTime.Text = localTimeStr;
                iconLeft.Kind = PackIconKind.Laptop;
                brdLeftCard.Background = BrushFrom("#FFF7ED");
                brdLeftCard.BorderBrush = BrushFrom("#FED7AA");
                txtLeftLabel.Foreground = BrushFrom("#C2410C");
                iconLeft.Foreground = BrushFrom("#EA580C");

                txtRightLabel.Text = "ĐANG CÓ TRÊN DRIVE";
                txtRightSize.Text = cloudSize;
                txtRightTime.Text = cloudTimeStr;
                iconRight.Kind = PackIconKind.GoogleDrive;
                brdRightCard.Background = BrushFrom("#F0FDF4");
                brdRightCard.BorderBrush = BrushFrom("#BBF7D0");
                txtRightLabel.Foreground = BrushFrom("#15803D");
                iconRight.Foreground = BrushFrom("#16A34A");

                brdWarning.Visibility = Visibility.Visible;
                txtWarning.Text = "Nếu đẩy lên, dữ liệu đang có trên Google Drive sẽ bị GHI ĐÈ và mất!";

                // Nút an toàn là giữ bản trên Drive (DialogResult = false -> skip push)
                _primaryMeansProceed = false;
                btnPrimary.Content = "Giữ bản trên Drive";
                btnPrimary.Background = BrushFrom("#0284C7");
                btnSecondary.Content = "Vẫn đẩy đè lên";
                btnSecondary.Foreground = BrushFrom("#B91C1C");
                btnSecondary.BorderBrush = BrushFrom("#FCA5A5");
                btnSecondary.Background = BrushFrom("#FEF2F2");
            }
        }

        private static string FormatSize(long? bytes)
        {
            if (!bytes.HasValue || bytes.Value <= 0) return "Không rõ";
            double kb = bytes.Value / 1024.0;
            return kb >= 1024 ? $"{kb / 1024.0:F2} MB" : $"{kb:F0} KB";
        }

        private static Brush BrushFrom(string hex)
        {
            return new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex));
        }

        private void BtnPrimary_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = _primaryMeansProceed;
            Close();
        }

        private void BtnSecondary_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = !_primaryMeansProceed;
            Close();
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }
    }
}
