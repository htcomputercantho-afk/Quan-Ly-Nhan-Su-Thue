using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.EntityFrameworkCore;
using TaxPersonnelManagement.Data;
using TaxPersonnelManagement.Models;
using TaxPersonnelManagement.Services;

namespace TaxPersonnelManagement.Views
{
    /// <summary>
    /// Màn hình Review và hiệu chỉnh toàn bộ dữ liệu trích xuất từ PDF trước khi lưu thành đợt lịch trực Nháp (Draft).
    /// </summary>
    public partial class DutyScheduleImportReviewDialog : Window
    {
        public class ReviewDateModel
        {
            public int TempId { get; set; }
            public int SortOrder { get; set; }
            public DateTime Date { get; set; }
            public string DayType { get; set; } = "Thứ 7";
            public string? StartTime { get; set; }
            public string? EndTime { get; set; }
            public string? Note { get; set; }
            public bool NeedsReview { get; set; }
            public string? Warning { get; set; }

            public string DateText => Date.ToString("dd/MM/yyyy");
            public string DayOfWeekVi => Date.DayOfWeek switch
            {
                DayOfWeek.Monday => "Thứ Hai",
                DayOfWeek.Tuesday => "Thứ Ba",
                DayOfWeek.Wednesday => "Thứ Tư",
                DayOfWeek.Thursday => "Thứ Năm",
                DayOfWeek.Friday => "Thứ Sáu",
                DayOfWeek.Saturday => "Thứ Bảy",
                DayOfWeek.Sunday => "Chủ Nhật",
                _ => ""
            };
        }

        public class ReviewAssignmentModel
        {
            public int? PersonnelId { get; set; }
            public string FullName { get; set; } = string.Empty;
            public string? Position { get; set; }
            public string? Department { get; set; }
            public string? DutyContent { get; set; }
            public string MatchStatus { get; set; } = "Unmatched";
            public double Confidence { get; set; } = 1.0;
            public bool NeedsReview { get; set; }
            public List<string> Warnings { get; set; } = new();
            public HashSet<int> AssignedDateTempIds { get; set; } = new();

            // Gợi ý liên kết hồ sơ (KHÔNG tự động gán PersonnelId)
            public int? SuggestedPersonnelId { get; set; }
            public string? SuggestedFullName { get; set; }
            public string? SuggestedPosition { get; set; }
            public string? SuggestedDepartment { get; set; }
            public string? SuggestionReason { get; set; }
        }

        public class AssignmentGridRow
        {
            public int Index { get; set; }
            public int STT { get; set; }
            public string FullName { get; set; } = string.Empty;
            public string PositionDisplay { get; set; } = "---";
            public string DepartmentDisplay { get; set; } = "---";
            public string DutyContentDisplay { get; set; } = "---";
            public List<string> AssignedDateBadges { get; set; } = new();
            public string AssignedDatesFullTooltip { get; set; } = string.Empty;
            public Brush DatesBadgeBg { get; set; } = Brushes.LightGray;
            public Brush DatesBadgeFg { get; set; } = Brushes.Black;
            public string MatchText { get; set; } = string.Empty;
            public string MatchTooltip { get; set; } = string.Empty;
            public Brush MatchBg { get; set; } = Brushes.LightGray;
            public Brush MatchFg { get; set; } = Brushes.Black;
            public Visibility SuggestionVisibility { get; set; } = Visibility.Collapsed;
            public string SuggestionLabel { get; set; } = string.Empty;
            public string SuggestionSubLabel { get; set; } = string.Empty;
            public string WarningText { get; set; } = "";
            public Visibility UnlinkBtnVisibility { get; set; } = Visibility.Collapsed;
        }

        public class MatrixGridRow
        {
            public int Index { get; set; }
            public int STT { get; set; }
            public string FullName { get; set; } = string.Empty;
            public string PositionDisplay { get; set; } = "---";
            public string DepartmentDisplay { get; set; } = "---";
            public string DutyContentDisplay { get; set; } = "---";
            public int AssignedDaysCount { get; set; }
            public Dictionary<int, bool> AssignedMap { get; set; } = new();
        }

        private enum ReviewTabTarget
        {
            None,
            Info,
            Dates,
            Assignments,
            Matrix
        }

        private class WarningBannerItem
        {
            public bool IsBlocking { get; set; }
            public string DisplayText { get; set; } = string.Empty;
            public Brush TextBrush { get; set; } = Brushes.Black;
            public ReviewTabTarget TargetTab { get; set; } = ReviewTabTarget.None;
            public string? TargetControlName { get; set; }
            public string ActionHint { get; set; } = string.Empty;
        }

        private class MonthOption
        {
            public int Value { get; set; }
            public string Label { get; set; } = string.Empty;
        }

        private readonly byte[] _pdfBytes;
        private readonly string _sourceFileName;
        private readonly string _inputSource;
        private readonly List<string> _parserWarnings;

        private readonly List<ReviewDateModel> _dates = new();
        private readonly List<ReviewAssignmentModel> _items = new();
        private int _nextTempDateId = 1;
        private int? _editingDateTempId;
        private bool _isInitialized = false;

        public int CreatedScheduleId { get; private set; }

        public DutyScheduleImportReviewDialog(
            DutyScheduleParseResult parseResult,
            PdfExtractionResult extractionResult,
            byte[] pdfBytes,
            string sourceFileName)
        {
            InitializeComponent();

            if (!PermissionService.HasPermission(PermissionRegistry.DutySchedule_ImportPdf))
            {
                Loaded += (s, e) =>
                {
                    new WarningWindow("Bạn không có quyền nhập lịch trực từ PDF.", "Từ chối truy cập") { Owner = this }.ShowDialog();
                    Close();
                };
                _pdfBytes = Array.Empty<byte>();
                _sourceFileName = string.Empty;
                _inputSource = "PdfDirect";
                _parserWarnings = new List<string>();
                return;
            }

            _pdfBytes = pdfBytes ?? throw new ArgumentNullException(nameof(pdfBytes));
            _sourceFileName = sourceFileName;
            _inputSource = extractionResult.OcrPageCount > 0 ? "PdfOcr" : "PdfDirect";
            _parserWarnings = parseResult.Warnings.ToList();

            string sizeText = _pdfBytes.Length >= 1024 * 1024
                ? $"{_pdfBytes.Length / 1024.0 / 1024.0:0.00} MB"
                : $"{Math.Max(1, _pdfBytes.Length / 1024)} KB";

            txtFileMeta.Text = $"Tệp: {_sourceFileName} ({sizeText})  •  {extractionResult.TotalPages} trang " +
                               $"(Đọc trực tiếp: {extractionResult.DirectTextPageCount}, OCR: {extractionResult.OcrPageCount})";

            InitCombos();
            LoadFromParseResult(parseResult);
            _isInitialized = true;
            RefreshAllViews();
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

        private void LoadFromParseResult(DutyScheduleParseResult parseResult)
        {
            var info = parseResult.ScheduleInfo;
            txtTitle.Text = info.Title;
            SelectComboByContent(cboScheduleType, info.ScheduleType);
            cboMonth.SelectedValue = info.Month ?? 0;
            txtYear.Text = info.Year?.ToString() ?? "";
            txtDocumentNumber.Text = info.DocumentNumber ?? "";
            dpDocumentDate.SelectedDate = info.DocumentDate;
            txtIssuingUnit.Text = info.IssuingUnit ?? "";

            // Nạp danh sách ngày trực
            var dateIdBySortOrder = new Dictionary<int, int>();
            foreach (var d in parseResult.DutyDates.OrderBy(x => x.SortOrder))
            {
                if (!d.Date.HasValue) continue;
                int tempId = _nextTempDateId++;
                dateIdBySortOrder[d.SortOrder] = tempId;

                _dates.Add(new ReviewDateModel
                {
                    TempId = tempId,
                    SortOrder = d.SortOrder > 0 ? d.SortOrder : tempId,
                    Date = d.Date.Value.Date,
                    DayType = string.IsNullOrWhiteSpace(d.DayType) ? info.ScheduleType : d.DayType,
                    StartTime = d.StartTime,
                    EndTime = d.EndTime,
                    NeedsReview = d.NeedsReview,
                    Warning = d.Warning
                });
            }

            if (_dates.Count > 0)
            {
                dpStartDate.SelectedDate = _dates.Min(x => x.Date);
                dpEndDate.SelectedDate = _dates.Max(x => x.Date);
            }

            txtStartTime.Text = info.StartTime ?? "";
            txtEndTime.Text = info.EndTime ?? "";
            SelectComboByContent(cboDayType, info.ScheduleType);

            // Nạp danh sách dòng phân công (tuyệt đối KHÔNG tự gộp dòng, KHÔNG tự suy đoán PersonnelId)
            foreach (var a in parseResult.Assignments)
            {
                var assignedSet = new HashSet<int>();
                foreach (var e in a.Entries.Where(x => x.IsAssigned))
                {
                    if (dateIdBySortOrder.TryGetValue(e.DutyDateSortOrder, out int tempId))
                        assignedSet.Add(tempId);
                }

                _items.Add(new ReviewAssignmentModel
                {
                    PersonnelId = null,
                    FullName = a.FullName,
                    Position = a.Position,
                    Department = a.Department,
                    DutyContent = a.DutyContent,
                    MatchStatus = "Unmatched",
                    Confidence = a.Confidence,
                    NeedsReview = a.NeedsReview,
                    Warnings = a.Warnings.ToList(),
                    AssignedDateTempIds = assignedSet
                });
            }

            ComputePersonnelSuggestions();
        }

        private void ComputePersonnelSuggestions()
        {
            try
            {
                using var db = new AppDbContext();
                var activePeople = db.Personnel.AsNoTracking()
                    .Where(p => string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác")
                    .Select(p => new { p.Id, p.FullName, p.Position, p.Department })
                    .ToList();

                if (activePeople.Count == 0) return;

                var byExact = activePeople
                    .GroupBy(p => p.FullName.Trim(), StringComparer.OrdinalIgnoreCase)
                    .ToDictionary(g => g.Key, g => g.ToList(), StringComparer.OrdinalIgnoreCase);

                var byUnsigned = activePeople
                    .GroupBy(p => NormalizeUnsigned(p.FullName), StringComparer.OrdinalIgnoreCase)
                    .ToDictionary(g => g.Key, g => g.ToList(), StringComparer.OrdinalIgnoreCase);

                foreach (var item in _items)
                {
                    if (item.PersonnelId.HasValue || string.IsNullOrWhiteSpace(item.FullName)) continue;

                    string rawName = item.FullName.Trim();
                    string unsignedName = NormalizeUnsigned(rawName);

                    List<(int Id, string FullName, string? Position, string? Department)>? candidates = null;
                    string? reason = null;

                    if (byExact.TryGetValue(rawName, out var exactList) && exactList.Count > 0)
                    {
                        candidates = exactList.Select(x => (x.Id, x.FullName, (string?)x.Position, (string?)x.Department)).ToList();
                        reason = candidates.Count == 1 ? "Trùng tên 100%" : "Trùng tên (nhiều hồ sơ)";
                    }
                    else if (byUnsigned.TryGetValue(unsignedName, out var unsignedList) && unsignedList.Count > 0)
                    {
                        candidates = unsignedList.Select(x => (x.Id, x.FullName, (string?)x.Position, (string?)x.Department)).ToList();
                        reason = "Gần giống (không dấu)";
                    }

                    if (candidates != null && candidates.Count > 0)
                    {
                        var best = candidates.FirstOrDefault(c =>
                            !string.IsNullOrWhiteSpace(item.Department) &&
                            !string.IsNullOrWhiteSpace(c.Department) &&
                            c.Department.Contains(item.Department.Trim(), StringComparison.OrdinalIgnoreCase));
                        if (best.Id == 0) best = candidates[0];

                        item.SuggestedPersonnelId = best.Id;
                        item.SuggestedFullName = best.FullName;
                        item.SuggestedPosition = best.Position;
                        item.SuggestedDepartment = best.Department;
                        item.SuggestionReason = reason;
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu chưa kết nối được DB (ví dụ môi trường test cô lập)
            }
        }

        private static string NormalizeUnsigned(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;
            string formD = text.Trim().Normalize(System.Text.NormalizationForm.FormD);
            var sb = new System.Text.StringBuilder(formD.Length);
            foreach (char ch in formD)
            {
                var uc = CharUnicodeInfo.GetUnicodeCategory(ch);
                if (uc != UnicodeCategory.NonSpacingMark)
                    sb.Append(ch == 'đ' ? 'd' : ch == 'Đ' ? 'D' : ch);
            }
            return string.Join(' ', sb.ToString().Normalize(System.Text.NormalizationForm.FormC)
                .Split(' ', StringSplitOptions.RemoveEmptyEntries));
        }

        private void RefreshAllViews()
        {
            BindDates();
            BindAssignments();
            BindMatrix();
            RefreshWarningsAndSummary();
        }

        private void BindDates()
        {
            var ordered = _dates.OrderBy(d => d.SortOrder).ThenBy(d => d.Date).ToList();
            dgDates.ItemsSource = ordered;
            txtTabDatesLabel.Text = $"B. Ngày trực ({ordered.Count})";
        }

        private void BindAssignments()
        {
            var dateMap = _dates.ToDictionary(d => d.TempId, d => d);
            var rows = new List<AssignmentGridRow>();

            for (int i = 0; i < _items.Count; i++)
            {
                var item = _items[i];
                var assignedDates = item.AssignedDateTempIds
                    .Where(id => dateMap.ContainsKey(id))
                    .Select(id => dateMap[id])
                    .OrderBy(d => d.SortOrder)
                    .ThenBy(d => d.Date)
                    .ToList();

                var dateBadges = assignedDates.Count == 0
                    ? new List<string> { "Chưa chọn" }
                    : assignedDates.Select(d => d.Date.ToString("dd/MM")).ToList();

                string dateFullTooltip = assignedDates.Count == 0
                    ? "Chưa gán ngày trực nào"
                    : string.Join("\n", assignedDates.Select(d => $"{d.DateText} ({d.DayOfWeekVi} - {d.DayType})"));

                bool isMatched = item.PersonnelId.HasValue;
                bool hasSuggestion = !isMatched && item.SuggestedPersonnelId.HasValue;

                var rowWarnings = item.Warnings.ToList();
                if (assignedDates.Count == 0 && !rowWarnings.Any(w => w.Contains("ngày trực")))
                    rowWarnings.Add("Chưa có ngày trực");

                string matchTooltip = isMatched
                    ? $"Đã liên kết với hồ sơ Personnel #{item.PersonnelId}"
                    : hasSuggestion
                        ? $"Đề xuất: {item.SuggestedFullName} ({item.SuggestionReason}). Bấm 'Xác nhận liên kết' hoặc tìm thủ công."
                        : "Chưa liên kết với bảng Personnel (sẽ lưu dưới dạng snapshot nếu không liên kết).";

                string subLabel = hasSuggestion
                    ? string.Join(" • ", new[] { item.SuggestedPosition, item.SuggestedDepartment }.Where(s => !string.IsNullOrWhiteSpace(s)))
                    : string.Empty;

                rows.Add(new AssignmentGridRow
                {
                    Index = i,
                    STT = i + 1,
                    FullName = item.FullName,
                    PositionDisplay = string.IsNullOrWhiteSpace(item.Position) ? "---" : item.Position!,
                    DepartmentDisplay = string.IsNullOrWhiteSpace(item.Department) ? "---" : item.Department!,
                    DutyContentDisplay = string.IsNullOrWhiteSpace(item.DutyContent) ? "---" : item.DutyContent!,
                    AssignedDateBadges = dateBadges,
                    AssignedDatesFullTooltip = dateFullTooltip,
                    DatesBadgeBg = new SolidColorBrush(assignedDates.Count > 0 ? Color.FromRgb(224, 242, 254) : Color.FromRgb(254, 243, 199)),
                    DatesBadgeFg = new SolidColorBrush(assignedDates.Count > 0 ? Color.FromRgb(3, 105, 161) : Color.FromRgb(180, 83, 9)),
                    MatchText = isMatched ? $"Đã liên kết #{item.PersonnelId}" : "Chưa liên kết",
                    MatchTooltip = matchTooltip,
                    MatchBg = new SolidColorBrush(isMatched ? Color.FromRgb(220, 252, 231) : Color.FromRgb(254, 243, 199)),
                    MatchFg = new SolidColorBrush(isMatched ? Color.FromRgb(21, 128, 61) : Color.FromRgb(180, 83, 9)),
                    SuggestionVisibility = hasSuggestion ? Visibility.Visible : Visibility.Collapsed,
                    SuggestionLabel = hasSuggestion ? $"Đề xuất: {item.SuggestedFullName}" : string.Empty,
                    SuggestionSubLabel = string.IsNullOrWhiteSpace(subLabel) ? (item.SuggestionReason ?? "") : subLabel,
                    WarningText = string.Join("; ", rowWarnings),
                    UnlinkBtnVisibility = isMatched ? Visibility.Visible : Visibility.Collapsed
                });
            }

            dgAssignments.ItemsSource = rows;
            txtTabAssignLabel.Text = $"C. Phân công cán bộ ({_items.Count})";

            int matchedCount = _items.Count(x => x.PersonnelId.HasValue);
            int totalEntries = _items.Sum(x => x.AssignedDateTempIds.Count(id => _dates.Any(d => d.TempId == id)));
            txtAssignStats.Text = $"Đã liên kết hồ sơ: {matchedCount}/{_items.Count} dòng  •  Tổng lượt trực: {totalEntries}";
            txtFooterSummary.Text = $"Ngày trực: {_dates.Count}  •  Dòng phân công: {_items.Count}  •  Lượt trực (X): {totalEntries}  •  Liên kết hồ sơ: {matchedCount}/{_items.Count}";
        }

        private void BindMatrix()
        {
            dgMatrix.Columns.Clear();
            var orderedDates = _dates.OrderBy(d => d.SortOrder).ThenBy(d => d.Date).ToList();
            if (orderedDates.Count == 0 || _items.Count == 0)
            {
                dgMatrix.ItemsSource = null;
                txtMatrixSummary.Text = "";
                return;
            }

            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "STT",
                Binding = new Binding(nameof(MatrixGridRow.STT)),
                Width = 55,
                ElementStyle = CreateCenteredTextStyle(FontWeights.Normal, "#64748B")
            });
            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "HỌ TÊN CÁN BỘ",
                Binding = new Binding(nameof(MatrixGridRow.FullName)),
                Width = 175,
                ElementStyle = CreateLeftTextStyle(FontWeights.SemiBold, "#0F172A")
            });
            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "CHỨC VỤ",
                Binding = new Binding(nameof(MatrixGridRow.PositionDisplay)),
                Width = 135,
                ElementStyle = CreateLeftTextStyle(FontWeights.Normal, "#334155")
            });
            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "NỘI DUNG CÔNG VIỆC",
                Binding = new Binding(nameof(MatrixGridRow.DutyContentDisplay)),
                Width = 180,
                ElementStyle = CreateLeftTextStyle(FontWeights.Normal, "#334155")
            });

            foreach (var d in orderedDates)
            {
                string shortDay = d.Date.DayOfWeek switch
                {
                    DayOfWeek.Saturday => "T7",
                    DayOfWeek.Sunday => "CN",
                    DayOfWeek.Monday => "T2",
                    DayOfWeek.Tuesday => "T3",
                    DayOfWeek.Wednesday => "T4",
                    DayOfWeek.Thursday => "T5",
                    DayOfWeek.Friday => "T6",
                    _ => ""
                };

                bool isRedundantDayType =
                    (d.Date.DayOfWeek == DayOfWeek.Saturday && d.DayType.Contains("Thứ 7", StringComparison.OrdinalIgnoreCase))
                    || (d.Date.DayOfWeek == DayOfWeek.Sunday && d.DayType.Contains("Chủ nhật", StringComparison.OrdinalIgnoreCase))
                    || string.Equals(d.DayType.Trim(), shortDay, StringComparison.OrdinalIgnoreCase);
                string subHeaderText = isRedundantDayType ? d.DayType : $"{shortDay} • {d.DayType}";

                var hp = new StackPanel { HorizontalAlignment = HorizontalAlignment.Center };
                hp.Children.Add(new TextBlock { Text = d.Date.ToString("dd/MM"), FontWeight = FontWeights.Bold, FontSize = 12, HorizontalAlignment = HorizontalAlignment.Center });
                hp.Children.Add(new TextBlock { Text = subHeaderText, FontSize = 10, Foreground = new SolidColorBrush(Color.FromRgb(100, 116, 139)), HorizontalAlignment = HorizontalAlignment.Center });

                var cellStyle = new Style(typeof(DataGridCell));
                cellStyle.Setters.Add(new Setter(DataGridCell.PaddingProperty, new Thickness(0)));
                cellStyle.Setters.Add(new Setter(DataGridCell.BorderThicknessProperty, new Thickness(0)));
                cellStyle.Setters.Add(new Setter(DataGridCell.VerticalContentAlignmentProperty, VerticalAlignment.Center));
                cellStyle.Setters.Add(new Setter(DataGridCell.HorizontalContentAlignmentProperty, HorizontalAlignment.Center));

                dgMatrix.Columns.Add(new DataGridTemplateColumn
                {
                    Header = hp,
                    Width = 92,
                    CellStyle = cellStyle,
                    CellTemplate = CreateMatrixCellTemplate(d.TempId)
                });
            }

            dgMatrix.Columns.Add(new DataGridTextColumn
            {
                Header = "TỔNG",
                Binding = new Binding(nameof(MatrixGridRow.AssignedDaysCount)),
                Width = 75,
                ElementStyle = CreateCenteredTextStyle(FontWeights.Bold, "#0F766E")
            });

            var rows = new List<MatrixGridRow>();
            int totalMarks = 0;
            for (int i = 0; i < _items.Count; i++)
            {
                var item = _items[i];
                var map = new Dictionary<int, bool>();
                int cnt = 0;
                foreach (var d in orderedDates)
                {
                    bool marked = item.AssignedDateTempIds.Contains(d.TempId);
                    map[d.TempId] = marked;
                    if (marked) cnt++;
                }
                totalMarks += cnt;

                rows.Add(new MatrixGridRow
                {
                    Index = i,
                    STT = i + 1,
                    FullName = item.FullName,
                    PositionDisplay = string.IsNullOrWhiteSpace(item.Position) ? "---" : item.Position!,
                    DepartmentDisplay = string.IsNullOrWhiteSpace(item.Department) ? "---" : item.Department!,
                    DutyContentDisplay = string.IsNullOrWhiteSpace(item.DutyContent) ? "---" : item.DutyContent!,
                    AssignedDaysCount = cnt,
                    AssignedMap = map
                });
            }

            dgMatrix.ItemsSource = rows;
            txtMatrixSummary.Text = $"{rows.Count} dòng × {orderedDates.Count} ngày ({totalMarks} dấu X)";
        }

        private DataTemplate CreateMatrixCellTemplate(int tempDateId)
        {
            var template = new DataTemplate();

            var borderFactory = new FrameworkElementFactory(typeof(Border));
            borderFactory.SetValue(Border.WidthProperty, 34.0);
            borderFactory.SetValue(Border.HeightProperty, 28.0);
            borderFactory.SetValue(Border.CornerRadiusProperty, new CornerRadius(6));
            borderFactory.SetValue(Border.BorderThicknessProperty, new Thickness(1.2));
            borderFactory.SetValue(Border.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            borderFactory.SetValue(Border.VerticalAlignmentProperty, VerticalAlignment.Center);
            borderFactory.SetBinding(Border.BackgroundProperty, new Binding($"AssignedMap[{tempDateId}]") { Converter = new MatrixBoolToBgConverter() });
            borderFactory.SetBinding(Border.BorderBrushProperty, new Binding($"AssignedMap[{tempDateId}]") { Converter = new MatrixBoolToBorderConverter() });

            var textFactory = new FrameworkElementFactory(typeof(TextBlock));
            textFactory.SetValue(TextBlock.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            textFactory.SetValue(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Center);
            textFactory.SetValue(TextBlock.TextAlignmentProperty, TextAlignment.Center);
            textFactory.SetValue(TextBlock.FontWeightProperty, FontWeights.Bold);
            textFactory.SetValue(TextBlock.FontSizeProperty, 13.0);
            textFactory.SetValue(TextBlock.ForegroundProperty, new SolidColorBrush(Color.FromRgb(29, 78, 216)));
            textFactory.SetBinding(TextBlock.TextProperty, new Binding($"AssignedMap[{tempDateId}]") { Converter = new MatrixBoolToXConverter() });
            borderFactory.AppendChild(textFactory);

            var btnControlTemplate = new ControlTemplate(typeof(Button))
            {
                VisualTree = borderFactory
            };

            var btnFactory = new FrameworkElementFactory(typeof(Button));
            btnFactory.SetValue(Button.TemplateProperty, btnControlTemplate);
            btnFactory.SetValue(Button.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            btnFactory.SetValue(Button.VerticalAlignmentProperty, VerticalAlignment.Center);
            btnFactory.SetValue(Button.CursorProperty, Cursors.Hand);
            btnFactory.SetValue(Button.TagProperty, tempDateId);
            btnFactory.SetValue(Button.ToolTipProperty, "Bấm để bật/tắt dấu X");
            btnFactory.AddHandler(Button.ClickEvent, new RoutedEventHandler(BtnMatrixToggle_Click));

            template.VisualTree = btnFactory;
            return template;
        }

        private void BtnMatrixToggle_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.Tag is int tempDateId && btn.DataContext is MatrixGridRow row)
            {
                if (row.Index < 0 || row.Index >= _items.Count) return;
                var item = _items[row.Index];
                if (!item.AssignedDateTempIds.Remove(tempDateId))
                    item.AssignedDateTempIds.Add(tempDateId);

                BindAssignments();
                BindMatrix();
                RefreshWarningsAndSummary();
            }
        }

        private List<WarningBannerItem> CollectValidationAndWarnings(out int blockingCount, out int warningCount)
        {
            var list = new List<WarningBannerItem>();
            var redBrush = new SolidColorBrush(Color.FromRgb(185, 28, 28));
            var amberBrush = new SolidColorBrush(Color.FromRgb(146, 64, 14));

            // 1. Lỗi bắt buộc phải sửa
            if (string.IsNullOrWhiteSpace(txtTitle.Text))
                list.Add(new WarningBannerItem { IsBlocking = true, DisplayText = "[Bắt buộc] Tên đợt lịch trực không được để trống.", TextBrush = redBrush, TargetTab = ReviewTabTarget.Info, TargetControlName = nameof(txtTitle), ActionHint = "Đi tới Tab A →" });

            if (!int.TryParse(txtYear.Text.Trim(), out int yr) || yr < 2000 || yr > 2100)
                list.Add(new WarningBannerItem { IsBlocking = true, DisplayText = "[Bắt buộc] Năm áp dụng phải là số hợp lệ (2000 - 2100).", TextBrush = redBrush, TargetTab = ReviewTabTarget.Info, TargetControlName = nameof(txtYear), ActionHint = "Đi tới Tab A →" });

            if (_dates.Count == 0)
                list.Add(new WarningBannerItem { IsBlocking = true, DisplayText = "[Bắt buộc] Cần có ít nhất 1 ngày trực trong đợt.", TextBrush = redBrush, TargetTab = ReviewTabTarget.Dates, TargetControlName = nameof(dpDutyDate), ActionHint = "Đi tới Tab B →" });

            if (_items.Count == 0)
                list.Add(new WarningBannerItem { IsBlocking = true, DisplayText = "[Bắt buộc] Cần có ít nhất 1 dòng phân công cán bộ.", TextBrush = redBrush, TargetTab = ReviewTabTarget.Assignments, ActionHint = "Đi tới Tab C →" });

            // 2. Cảnh báo từ Parser / Cần xác nhận (không chặn lưu Nháp)
            string docNum = txtDocumentNumber.Text.Trim();
            bool docNumIncomplete = string.IsNullOrWhiteSpace(docNum) || docNum.StartsWith("/");
            txtDocNumWarnTag.Visibility = docNumIncomplete ? Visibility.Visible : Visibility.Collapsed;

            if (docNum.StartsWith("/"))
            {
                list.Add(new WarningBannerItem
                {
                    IsBlocking = false,
                    DisplayText = $"[Cần kiểm tra] Số thông báo '{docNum}' đang thiếu số đầu (ví dụ: 519{docNum}). Hãy kiểm tra và bổ sung ở Tab A.",
                    TextBrush = amberBrush,
                    TargetTab = ReviewTabTarget.Info,
                    TargetControlName = nameof(txtDocumentNumber),
                    ActionHint = "Đi tới Tab A →"
                });
            }
            else if (string.IsNullOrWhiteSpace(docNum))
            {
                list.Add(new WarningBannerItem
                {
                    IsBlocking = false,
                    DisplayText = "[Cần kiểm tra] Số thông báo đang để trống. Hãy kiểm tra và bổ sung ở Tab A nếu có.",
                    TextBrush = amberBrush,
                    TargetTab = ReviewTabTarget.Info,
                    TargetControlName = nameof(txtDocumentNumber),
                    ActionHint = "Đi tới Tab A →"
                });
            }

            int invalidDateCount = _dates.Count(d => d.NeedsReview || !string.IsNullOrWhiteSpace(d.Warning));
            if (invalidDateCount > 0)
            {
                list.Add(new WarningBannerItem
                {
                    IsBlocking = false,
                    DisplayText = $"[Ngày trực] Có {invalidDateCount} ngày trực cần kiểm tra lại định dạng hoặc thông tin.",
                    TextBrush = amberBrush,
                    TargetTab = ReviewTabTarget.Dates,
                    ActionHint = "Đi tới Tab B →"
                });
            }

            foreach (var w in _parserWarnings.Where(x => !x.Contains("Số thông báo")))
            {
                var target = w.Contains("ngày", StringComparison.OrdinalIgnoreCase)
                    ? ReviewTabTarget.Dates
                    : (w.Contains("cán bộ", StringComparison.OrdinalIgnoreCase) || w.Contains("dòng", StringComparison.OrdinalIgnoreCase)
                        ? ReviewTabTarget.Assignments
                        : ReviewTabTarget.Info);
                string hint = target == ReviewTabTarget.Dates ? "Đi tới Tab B →" : target == ReviewTabTarget.Assignments ? "Đi tới Tab C →" : "Đi tới Tab A →";
                list.Add(new WarningBannerItem { IsBlocking = false, DisplayText = $"[Parser] {w}", TextBrush = amberBrush, TargetTab = target, ActionHint = hint });
            }

            int unmatchedCount = _items.Count(i => !i.PersonnelId.HasValue);
            if (unmatchedCount > 0)
            {
                list.Add(new WarningBannerItem
                {
                    IsBlocking = false,
                    DisplayText = $"[Hồ sơ nhân sự] Có {unmatchedCount}/{_items.Count} dòng chưa liên kết với bảng Personnel (sẽ lưu dưới dạng snapshot nếu không liên kết).",
                    TextBrush = amberBrush,
                    TargetTab = ReviewTabTarget.Assignments,
                    ActionHint = "Đi tới Tab C →"
                });
            }

            int noDateRows = _items.Count(i => !i.AssignedDateTempIds.Any(id => _dates.Any(d => d.TempId == id)));
            if (noDateRows > 0)
            {
                list.Add(new WarningBannerItem
                {
                    IsBlocking = false,
                    DisplayText = $"[Ngày trực] Có {noDateRows} dòng phân công chưa được gán ngày trực (dấu X) nào.",
                    TextBrush = amberBrush,
                    TargetTab = ReviewTabTarget.Assignments,
                    ActionHint = "Đi tới Tab C →"
                });
            }

            blockingCount = list.Count(x => x.IsBlocking);
            warningCount = list.Count(x => !x.IsBlocking);
            return list;
        }

        private void RefreshWarningsAndSummary()
        {
            if (!_isInitialized) return;

            var items = CollectValidationAndWarnings(out int blockingCount, out int warningCount);
            if (items.Count == 0)
            {
                bdWarningsBanner.Visibility = Visibility.Collapsed;
                return;
            }

            bdWarningsBanner.Visibility = Visibility.Visible;
            icWarnings.ItemsSource = items.Take(5).ToList();

            if (blockingCount > 0)
            {
                bdWarningsBanner.Background = new SolidColorBrush(Color.FromRgb(254, 242, 242));
                bdWarningsBanner.BorderBrush = new SolidColorBrush(Color.FromRgb(254, 202, 202));
                txtWarningHeader.Foreground = new SolidColorBrush(Color.FromRgb(185, 28, 28));
                txtWarningHeader.Text = $"Phát hiện {blockingCount} lỗi bắt buộc cần sửa và {warningCount} cảnh báo";
                txtBannerSummary.Text = $"{blockingCount} lỗi • {warningCount} cảnh báo";
            }
            else
            {
                bdWarningsBanner.Background = new SolidColorBrush(Color.FromRgb(255, 251, 235));
                bdWarningsBanner.BorderBrush = new SolidColorBrush(Color.FromRgb(253, 230, 138));
                txtWarningHeader.Foreground = new SolidColorBrush(Color.FromRgb(146, 64, 14));
                txtWarningHeader.Text = $"Có {warningCount} lưu ý cần người dùng kiểm tra trước khi lưu (không chặn lưu Nháp)";
                txtBannerSummary.Text = $"{warningCount} cảnh báo";
            }
        }

        private void InfoField_Changed(object sender, TextChangedEventArgs e)
        {
            RefreshWarningsAndSummary();
        }

        private void BtnWarningItem_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.Tag is WarningBannerItem item)
            {
                switch (item.TargetTab)
                {
                    case ReviewTabTarget.Info:
                        rbTabInfo.IsChecked = true;
                        break;
                    case ReviewTabTarget.Dates:
                        rbTabDates.IsChecked = true;
                        break;
                    case ReviewTabTarget.Assignments:
                        rbTabAssignments.IsChecked = true;
                        break;
                    case ReviewTabTarget.Matrix:
                        rbTabMatrix.IsChecked = true;
                        break;
                }

                if (!string.IsNullOrWhiteSpace(item.TargetControlName))
                {
                    Dispatcher.BeginInvoke(new Action(() =>
                    {
                        if (FindName(item.TargetControlName) is Control targetCtrl)
                        {
                            targetCtrl.Focus();
                            if (targetCtrl is TextBox tb) tb.SelectAll();
                        }
                    }), System.Windows.Threading.DispatcherPriority.Loaded);
                }
            }
        }

        private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (e.LeftButton == MouseButtonState.Pressed) DragMove();
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }

        private void Tab_Checked(object sender, RoutedEventArgs e)
        {
            if (panelInfo == null || panelDates == null || panelAssignments == null || panelMatrix == null) return;
            panelInfo.Visibility = rbTabInfo.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            panelDates.Visibility = rbTabDates.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            panelAssignments.Visibility = rbTabAssignments.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            panelMatrix.Visibility = rbTabMatrix.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        }

        #region Tab B: Thêm / Sửa / Xóa Ngày trực trong Review

        private void TimeTextBox_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            e.Handled = e.Text.Any(c => !char.IsDigit(c) && c != ':');
        }

        private void TimeTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (sender is not TextBox tb) return;
            string raw = tb.Text;
            if (raw.Length == 2 && !raw.Contains(':') && raw.All(char.IsDigit))
            {
                tb.Text = raw + ":";
                tb.CaretIndex = tb.Text.Length;
            }
        }

        private void TimeTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (sender is not TextBox tb) return;
            if (TryNormalizeTimeInput(tb.Text, out string formatted))
                tb.Text = formatted;
        }

        private static bool TryNormalizeTimeInput(string? input, out string formatted)
        {
            formatted = string.Empty;
            if (string.IsNullOrWhiteSpace(input)) return true;

            string s = input.Trim();
            if (!s.Contains(':') && s.All(char.IsDigit))
            {
                if (s.Length == 3) s = $"0{s[0]}:{s.Substring(1)}";
                else if (s.Length == 4) s = $"{s.Substring(0, 2)}:{s.Substring(2)}";
            }

            if (TimeSpan.TryParseExact(s, new[] { @"hh\:mm", @"h\:mm" }, CultureInfo.InvariantCulture, out var ts) &&
                ts >= TimeSpan.Zero && ts < TimeSpan.FromHours(24))
            {
                formatted = $"{ts.Hours:00}:{ts.Minutes:00}";
                return true;
            }
            return false;
        }

        private void BtnSaveDate_Click(object sender, RoutedEventArgs e)
        {
            if (!dpDutyDate.SelectedDate.HasValue)
            {
                new WarningWindow("Vui lòng chọn Ngày trực.", "Thiếu thông tin") { Owner = this }.ShowDialog();
                return;
            }

            if (!TryNormalizeTimeInput(txtStartTime.Text, out string normalizedStart))
            {
                new WarningWindow("Giờ bắt đầu không hợp lệ. Vui lòng nhập theo định dạng HH:mm (ví dụ: 07:30).", "Sai định dạng giờ") { Owner = this }.ShowDialog();
                txtStartTime.Focus();
                return;
            }
            if (!TryNormalizeTimeInput(txtEndTime.Text, out string normalizedEnd))
            {
                new WarningWindow("Giờ kết thúc không hợp lệ. Vui lòng nhập theo định dạng HH:mm (ví dụ: 11:30).", "Sai định dạng giờ") { Owner = this }.ShowDialog();
                txtEndTime.Focus();
                return;
            }
            txtStartTime.Text = normalizedStart;
            txtEndTime.Text = normalizedEnd;

            DateTime dt = dpDutyDate.SelectedDate.Value.Date;
            string dayType = (cboDayType.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Thứ 7";

            if (_dates.Any(d => d.Date == dt && d.TempId != (_editingDateTempId ?? -1)))
            {
                var dup = new ConfirmWindow($"Ngày {dt:dd/MM/yyyy} đã có trong danh sách. Bạn có muốn thêm trùng ngày này không?", "Cảnh báo trùng ngày") { Owner = this };
                if (dup.ShowDialog() != true) return;
            }

            if (_editingDateTempId.HasValue)
            {
                var target = _dates.FirstOrDefault(d => d.TempId == _editingDateTempId.Value);
                if (target != null)
                {
                    target.Date = dt;
                    target.DayType = dayType;
                    target.StartTime = txtStartTime.Text.Trim();
                    target.EndTime = txtEndTime.Text.Trim();
                    target.Note = txtDateNote.Text.Trim();
                }
            }
            else
            {
                _dates.Add(new ReviewDateModel
                {
                    TempId = _nextTempDateId++,
                    SortOrder = _dates.Count + 1,
                    Date = dt,
                    DayType = dayType,
                    StartTime = txtStartTime.Text.Trim(),
                    EndTime = txtEndTime.Text.Trim(),
                    Note = txtDateNote.Text.Trim()
                });
            }

            ResetDateEditor();
            RefreshAllViews();
        }

        private void BtnEditDateRow_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.Tag is int tempId)
            {
                var d = _dates.FirstOrDefault(x => x.TempId == tempId);
                if (d == null) return;

                _editingDateTempId = d.TempId;
                dpDutyDate.SelectedDate = d.Date;
                SelectComboByContent(cboDayType, d.DayType);
                txtStartTime.Text = d.StartTime ?? "";
                txtEndTime.Text = d.EndTime ?? "";
                txtDateNote.Text = d.Note ?? "";
                txtSaveDateBtn.Text = "Cập nhật ngày";
                btnCancelEditDate.Visibility = Visibility.Visible;
            }
        }

        private void BtnCancelEditDate_Click(object sender, RoutedEventArgs e) => ResetDateEditor();

        private void ResetDateEditor()
        {
            _editingDateTempId = null;
            dpDutyDate.SelectedDate = null;
            txtDateNote.Text = "";
            txtSaveDateBtn.Text = "Thêm ngày";
            btnCancelEditDate.Visibility = Visibility.Collapsed;
        }

        private void BtnDeleteDateRow_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.Tag is int tempId)
            {
                var d = _dates.FirstOrDefault(x => x.TempId == tempId);
                if (d == null) return;

                int affected = _items.Count(i => i.AssignedDateTempIds.Contains(tempId));
                if (affected > 0)
                {
                    var confirm = new ConfirmWindow($"Ngày {d.Date:dd/MM/yyyy} đang được gán cho {affected} dòng phân công. Xóa ngày này sẽ bỏ đánh dấu trực ngày đó. Tiếp tục?", "Xác nhận xóa") { Owner = this };
                    if (confirm.ShowDialog() != true) return;
                }

                _dates.Remove(d);
                foreach (var item in _items) item.AssignedDateTempIds.Remove(tempId);
                if (_editingDateTempId == tempId) ResetDateEditor();
                RefreshAllViews();
            }
        }

        #endregion

        #region Tab C: Phân công & Liên kết Personnel

        private List<DutyDateDto> ToTempDateDtos() => _dates
            .OrderBy(d => d.SortOrder)
            .ThenBy(d => d.Date)
            .Select(d => new DutyDateDto
            {
                Id = d.TempId,
                Date = d.Date,
                DayType = d.DayType,
                StartTime = d.StartTime,
                EndTime = d.EndTime,
                SortOrder = d.SortOrder,
                Note = d.Note
            })
            .ToList();

        private void BtnAddFromPersonnel_Click(object sender, RoutedEventArgs e)
        {
            var selector = new PersonnelSelectorDialog(new List<int>(), isSingleSelect: false) { Owner = this };
            if (selector.ShowDialog() != true || selector.SelectedPersonnelIds.Count == 0) return;

            using var db = new AppDbContext();
            var people = db.Personnel.Where(p => selector.SelectedPersonnelIds.Contains(p.Id)).ToList();
            foreach (var p in people)
            {
                _items.Add(new ReviewAssignmentModel
                {
                    PersonnelId = p.Id,
                    FullName = p.FullName,
                    Position = p.Position,
                    Department = p.Department,
                    DutyContent = "",
                    MatchStatus = "Matched"
                });
            }
            RefreshAllViews();
        }

        private void BtnAddManualItem_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new DutyScheduleItemDialog(ToTempDateDtos(), null) { Owner = this };
            if (dlg.ShowDialog() == true && dlg.ResultItem != null)
            {
                _items.Add(new ReviewAssignmentModel
                {
                    PersonnelId = dlg.ResultItem.PersonnelId,
                    FullName = dlg.ResultItem.FullName,
                    Position = dlg.ResultItem.Position,
                    Department = dlg.ResultItem.Department,
                    DutyContent = dlg.ResultItem.DutyContent,
                    MatchStatus = dlg.ResultItem.PersonnelId.HasValue ? "Matched" : "Manual",
                    AssignedDateTempIds = dlg.ResultItem.Entries.Where(x => x.IsAssigned).Select(x => x.DutyDateId).ToHashSet()
                });
                RefreshAllViews();
            }
        }

        private void BtnEditAssignment_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.Tag is int idx && idx >= 0 && idx < _items.Count)
            {
                var cur = _items[idx];
                var existingDto = new DutyScheduleItemDto
                {
                    PersonnelId = cur.PersonnelId,
                    FullName = cur.FullName,
                    Position = cur.Position,
                    Department = cur.Department,
                    DutyContent = cur.DutyContent,
                    MatchStatus = cur.MatchStatus,
                    Entries = cur.AssignedDateTempIds.Select(id => new DutyScheduleEntryDto { DutyDateId = id, IsAssigned = true }).ToList()
                };

                var dlg = new DutyScheduleItemDialog(ToTempDateDtos(), existingDto) { Owner = this };
                if (dlg.ShowDialog() == true && dlg.ResultItem != null)
                {
                    cur.PersonnelId = dlg.ResultItem.PersonnelId;
                    cur.FullName = dlg.ResultItem.FullName;
                    cur.Position = dlg.ResultItem.Position;
                    cur.Department = dlg.ResultItem.Department;
                    cur.DutyContent = dlg.ResultItem.DutyContent;
                    cur.MatchStatus = dlg.ResultItem.PersonnelId.HasValue ? "Matched" : "Manual";
                    cur.AssignedDateTempIds = dlg.ResultItem.Entries.Where(x => x.IsAssigned).Select(x => x.DutyDateId).ToHashSet();
                    RefreshAllViews();
                }
            }
        }

        private void BtnLinkPersonnelRow_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.Tag is int idx && idx >= 0 && idx < _items.Count)
            {
                var cur = _items[idx];
                var selector = new PersonnelSelectorDialog(new List<int>(), isSingleSelect: true, initialSearch: cur.FullName) { Owner = this };
                if (selector.ShowDialog() == true && selector.SelectedPersonnelIds.Count > 0)
                {
                    using var db = new AppDbContext();
                    var p = db.Personnel.Find(selector.SelectedPersonnelIds[0]);
                    if (p != null)
                    {
                        cur.PersonnelId = p.Id;
                        cur.FullName = p.FullName;
                        if (string.IsNullOrWhiteSpace(cur.Position)) cur.Position = p.Position;
                        if (string.IsNullOrWhiteSpace(cur.Department)) cur.Department = p.Department;
                        cur.MatchStatus = "Matched";
                        RefreshAllViews();
                    }
                }
            }
        }

        private void BtnConfirmSuggestedPersonnel_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.Tag is int idx && idx >= 0 && idx < _items.Count)
            {
                var cur = _items[idx];
                if (!cur.SuggestedPersonnelId.HasValue) return;

                cur.PersonnelId = cur.SuggestedPersonnelId.Value;
                if (!string.IsNullOrWhiteSpace(cur.SuggestedFullName))
                    cur.FullName = cur.SuggestedFullName;
                if (string.IsNullOrWhiteSpace(cur.Position) && !string.IsNullOrWhiteSpace(cur.SuggestedPosition))
                    cur.Position = cur.SuggestedPosition;
                if (string.IsNullOrWhiteSpace(cur.Department) && !string.IsNullOrWhiteSpace(cur.SuggestedDepartment))
                    cur.Department = cur.SuggestedDepartment;
                cur.MatchStatus = "Matched";
                RefreshAllViews();
            }
        }

        private void BtnUnlinkPersonnelRow_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.Tag is int idx && idx >= 0 && idx < _items.Count)
            {
                _items[idx].PersonnelId = null;
                _items[idx].MatchStatus = "Unmatched";
                RefreshAllViews();
            }
        }

        private void BtnDeleteAssignment_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button btn && btn.Tag is int idx && idx >= 0 && idx < _items.Count)
            {
                _items.RemoveAt(idx);
                RefreshAllViews();
            }
        }

        private void BtnExactMatchPersonnel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                using var db = new AppDbContext();
                var activePeople = db.Personnel.AsNoTracking()
                    .Where(p => string.IsNullOrEmpty(p.Status) || p.Status == "Đang công tác")
                    .Select(p => new { p.Id, p.FullName, p.Position, p.Department })
                    .ToList();

                // Chỉ khớp khi có DUY NHẤT 1 cán bộ trùng chính xác 100% họ tên (không phân biệt hoa thường)
                var uniqueNameMap = activePeople
                    .GroupBy(p => p.FullName.Trim(), StringComparer.OrdinalIgnoreCase)
                    .Where(g => g.Count() == 1)
                    .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);

                int newlyMatched = 0;
                foreach (var item in _items.Where(x => !x.PersonnelId.HasValue && !string.IsNullOrWhiteSpace(x.FullName)))
                {
                    if (uniqueNameMap.TryGetValue(item.FullName.Trim(), out var match))
                    {
                        item.PersonnelId = match.Id;
                        item.MatchStatus = "Matched";
                        if (string.IsNullOrWhiteSpace(item.Position)) item.Position = match.Position;
                        if (string.IsNullOrWhiteSpace(item.Department)) item.Department = match.Department;
                        newlyMatched++;
                    }
                }

                RefreshAllViews();
                new SuccessWindow($"Đã khớp chính xác {newlyMatched} dòng với hồ sơ nhân sự.", "Khớp hồ sơ") { Owner = this }.ShowDialog();
            }
            catch (Exception ex)
            {
                new WarningWindow($"Lỗi khi khớp hồ sơ nhân sự:\n{ex.Message}", "Lỗi") { Owner = this }.ShowDialog();
            }
        }

        #endregion

        private void BtnSaveDraft_Click(object sender, RoutedEventArgs e)
        {
            if (!PermissionService.CheckPermissionOrAlert(this, PermissionRegistry.DutySchedule_ImportPdf, "Lưu đợt lịch trực từ PDF"))
                return;

            var allIssues = CollectValidationAndWarnings(out int blockingCount, out int warningCount);
            if (blockingCount > 0)
            {
                string errText = string.Join("\n", allIssues.Where(x => x.IsBlocking).Select(x => "• " + x.DisplayText));
                new WarningWindow($"Vui lòng sửa các lỗi bắt buộc sau trước khi lưu:\n\n{errText}", "Dữ liệu chưa hợp lệ") { Owner = this }.ShowDialog();
                return;
            }

            DateTime? startDate = dpStartDate.SelectedDate?.Date;
            DateTime? endDate = dpEndDate.SelectedDate?.Date;
            if (startDate.HasValue && endDate.HasValue && endDate.Value < startDate.Value)
            {
                new WarningWindow("Ngày kết thúc không được nhỏ hơn Ngày bắt đầu.", "Dữ liệu không hợp lệ") { Owner = this }.ShowDialog();
                return;
            }

            if (warningCount > 0)
            {
                string warnSummary = string.Join("\n", allIssues.Where(x => !x.IsBlocking).Take(4).Select(x => "• " + x.DisplayText));
                var confirm = new ConfirmWindow(
                    $"Dữ liệu vẫn còn {warningCount} lưu ý:\n\n{warnSummary}\n\nBạn có muốn tiếp tục lưu thành đợt lịch trực ở trạng thái NHÁP (Draft) không?",
                    "Xác nhận lưu nháp") { Owner = this };
                if (confirm.ShowDialog() != true) return;
            }

            try
            {
                string scheduleType = (cboScheduleType.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Thứ 7";
                int? month = cboMonth.SelectedValue is int m && m > 0 ? m : null;
                int year = int.Parse(txtYear.Text.Trim());

                var request = new DutyScheduleUpsertRequest
                {
                    Title = txtTitle.Text.Trim(),
                    ScheduleType = scheduleType,
                    Month = month,
                    Year = year,
                    StartDate = startDate,
                    EndDate = endDate,
                    DocumentNumber = txtDocumentNumber.Text.Trim(),
                    DocumentDate = dpDocumentDate.SelectedDate?.Date,
                    IssuingUnit = txtIssuingUnit.Text.Trim(),
                    SourceFileName = _sourceFileName,
                    SourceFileData = _pdfBytes,
                    InputSource = _inputSource,
                    Note = txtNote.Text.Trim()
                };

                var dateDtos = ToTempDateDtos();
                var validTempIds = dateDtos.Select(d => d.Id).ToHashSet();

                var itemDtos = new List<DutyScheduleItemDto>();
                int order = 0;
                foreach (var item in _items)
                {
                    if (string.IsNullOrWhiteSpace(item.FullName)) continue;
                    order++;
                    itemDtos.Add(new DutyScheduleItemDto
                    {
                        PersonnelId = item.PersonnelId,
                        FullName = item.FullName.Trim(),
                        Position = item.Position?.Trim(),
                        Department = item.Department?.Trim(),
                        DutyContent = item.DutyContent?.Trim(),
                        MatchStatus = item.PersonnelId.HasValue ? "Matched" : "Unmatched",
                        SortOrder = order,
                        Entries = item.AssignedDateTempIds
                            .Where(id => validTempIds.Contains(id))
                            .Select(id => new DutyScheduleEntryDto { DutyDateId = id, IsAssigned = true })
                            .ToList()
                    });
                }

                // Lưu ở trạng thái Draft trong 1 transaction (không tự gọi ConfirmSchedule)
                CreatedScheduleId = DutyScheduleService.CreateSchedule(request, dateDtos, itemDtos, confirmImmediately: false);
                DialogResult = true;
                Close();
            }
            catch (Exception ex)
            {
                new WarningWindow($"Không thể lưu đợt lịch trực:\n{ex.Message}", "Lỗi lưu dữ liệu") { Owner = this }.ShowDialog();
            }
        }

        private static void SelectComboByContent(ComboBox combo, string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) { combo.SelectedIndex = 0; return; }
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

        private static Style CreateCenteredTextStyle(FontWeight weight, string hexColor)
        {
            var st = new Style(typeof(TextBlock));
            st.Setters.Add(new Setter(TextBlock.HorizontalAlignmentProperty, HorizontalAlignment.Center));
            st.Setters.Add(new Setter(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Center));
            st.Setters.Add(new Setter(TextBlock.FontWeightProperty, weight));
            st.Setters.Add(new Setter(TextBlock.ForegroundProperty, (Brush)new BrushConverter().ConvertFromString(hexColor)!));
            return st;
        }

        private static Style CreateLeftTextStyle(FontWeight weight, string hexColor)
        {
            var st = new Style(typeof(TextBlock));
            st.Setters.Add(new Setter(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Center));
            st.Setters.Add(new Setter(TextBlock.TextWrappingProperty, TextWrapping.Wrap));
            st.Setters.Add(new Setter(TextBlock.MarginProperty, new Thickness(6, 6, 6, 6)));
            st.Setters.Add(new Setter(TextBlock.FontWeightProperty, weight));
            st.Setters.Add(new Setter(TextBlock.ForegroundProperty, (Brush)new BrushConverter().ConvertFromString(hexColor)!));
            return st;
        }

        private class MatrixBoolToXConverter : IValueConverter
        {
            public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
                => value is bool b && b ? "X" : "";
            public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
                => throw new NotImplementedException();
        }

        private class MatrixBoolToBgConverter : IValueConverter
        {
            private static readonly Brush MarkedBg = new SolidColorBrush(Color.FromRgb(219, 234, 254));
            private static readonly Brush EmptyBg = new SolidColorBrush(Color.FromRgb(248, 250, 252));
            public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
                => value is bool b && b ? MarkedBg : EmptyBg;
            public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
                => throw new NotImplementedException();
        }

        private class MatrixBoolToBorderConverter : IValueConverter
        {
            private static readonly Brush MarkedBorder = new SolidColorBrush(Color.FromRgb(59, 130, 246));
            private static readonly Brush EmptyBorder = new SolidColorBrush(Color.FromRgb(203, 213, 225));
            public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
                => value is bool b && b ? MarkedBorder : EmptyBorder;
            public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
                => throw new NotImplementedException();
        }
    }
}
