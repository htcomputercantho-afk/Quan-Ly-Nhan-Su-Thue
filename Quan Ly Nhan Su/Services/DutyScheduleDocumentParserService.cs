using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace TaxPersonnelManagement.Services
{
    /// <summary>
    /// Service điều phối toàn bộ quá trình phân tích tài liệu PDF lịch trực cơ quan (Giai đoạn 3B).
    /// Chuyển đổi <see cref="PdfExtractionResult"/> thành <see cref="DutyScheduleParseResult"/> sẵn sàng cho bước Review trước khi lưu DB.
    /// Không tự ghi vào Database và không sử dụng AI bên ngoài.
    /// </summary>
    public static class DutyScheduleDocumentParserService
    {
        private static readonly Regex DocNumberRegex = new(@"(?:Số|So|S6|S[ốo])\s*:?\s*([0-9\s\.]*\/[A-Za-z0-9\-_]+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex StandaloneDocNumberRegex = new(@"(?:^|\s)(\d{1,5})\s*(/[A-Za-z0-9\-_]{2,})", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DocDateRegex = new(@"ngày\s+(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex MonthYearRegex = new(@"tháng\s+(\d{1,2})\s*(?:/|năm)\s*(\d{4})", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex TimeRangeRegex = new(@"(?:từ\s*)?(\d{1,2})\s*[h:]\s*(\d{2})\s*(?:đến|-|–)\s*(\d{1,2})\s*[h:]\s*(\d{2})", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DateTokenRegex = new(@"^(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?$", RegexOptions.Compiled);
        private static readonly Regex StrongMarkerRegex = new(@"^[xX×]$", RegexOptions.Compiled);
        private static readonly Regex WeakMarkerRegex = new(@"^[✓✔\*vV]$", RegexOptions.Compiled);

        public static DutyScheduleParseResult Parse(PdfExtractionResult extraction)
        {
            if (extraction == null) throw new ArgumentNullException(nameof(extraction));

            var result = new DutyScheduleParseResult
            {
                SourceFileName = extraction.FileName,
                TotalPages = extraction.TotalPages
            };

            if (extraction.Status == PdfExtractionStatus.Failed || extraction.Pages.All(p => !p.IsSuccess))
            {
                result.IsSuccess = false;
                result.Warnings.Add(extraction.ErrorMessage ?? "Không thể trích xuất nội dung từ file PDF.");
                return result;
            }

            // 1. Phân tích thông tin chung đầu văn bản
            var docWarnings = new List<string>();
            result.ScheduleInfo = ParseScheduleInfo(extraction, docWarnings);
            result.Warnings.AddRange(docWarnings);

            // 2. Phát hiện & trích xuất cấu trúc các bảng qua các trang (hỗ trợ nhiều bảng: vd Thứ 7 + Tết)
            var tables = DutyScheduleTableParserService.ExtractScheduleTables(extraction, out var tableWarnings);
            result.Warnings.AddRange(tableWarnings);

            if (tables == null || tables.Count == 0 || tables.All(t => t.Rows.Count == 0))
            {
                result.IsSuccess = false;
                result.Warnings.Add("Không phát hiện được bảng phân công lịch trực hợp lệ trong tài liệu.");
                return result;
            }

            result.TableStartPage = tables.Min(t => t.StartPage);
            result.TableEndPage = tables.Max(t => t.EndPage);

            // 3. Phân tích từng bảng với bộ cột & ngày trực riêng, sau đó hợp nhất ngày và danh sách cán bộ
            var sectionOutputs = new List<(List<ParsedDutyDate> Dates, List<ParsedDutyAssignment> Assignments)>();
            string? lastGroupTt = null;

            foreach (var table in tables)
            {
                if (table.Rows.Count == 0) continue;

                string sectionDayType = DetectSectionDayType(extraction, table, result.ScheduleInfo.ScheduleType);
                bool isDutyDateColumnTable = table.Columns.Any(c => c.Role == ParsedColumnRole.DutyDateColumn)
                    && !table.Columns.Any(c => c.Role == ParsedColumnRole.DateColumn);

                if (isDutyDateColumnTable)
                {
                    var (secDates, secAssignments) = ParseDutyDateColumnTable(table, result.ScheduleInfo, sectionDayType);
                    sectionOutputs.Add((secDates, secAssignments));
                    continue;
                }

                var dateColumns = table.Columns
                    .Where(c => c.Role == ParsedColumnRole.DateColumn)
                    .OrderBy(c => c.DateSortOrder)
                    .ToList();

                var sectionDates = new List<ParsedDutyDate>();
                foreach (var col in dateColumns)
                {
                    var parsedDate = BuildParsedDutyDate(col, result.ScheduleInfo, sectionDayType);
                    sectionDates.Add(parsedDate);
                }

                // Tự động sửa lỗi cột ngày Thứ 7 bị sai 1 chữ số trong lớp text PDF (vd: 16/01 -> 12/01 -> 30/01 thì 12/01 thực chất là 23/01)
                RepairCorruptedSaturdaySequence(sectionDates, sectionDayType);

                foreach (var parsedDate in sectionDates)
                {
                    if (parsedDate.NeedsReview && !string.IsNullOrWhiteSpace(parsedDate.Warning))
                        result.UncertainItems.Add(parsedDate.Warning!);
                }

                var sectionAssignments = new List<ParsedDutyAssignment>();
                foreach (var row in table.Rows)
                {
                    var assignment = ParseAssignmentRow(row, table.Columns, sectionDates, ref lastGroupTt);
                    if (string.IsNullOrWhiteSpace(assignment.FullName) && string.IsNullOrWhiteSpace(assignment.DutyContent))
                        continue;

                    sectionAssignments.Add(assignment);
                }

                sectionOutputs.Add((sectionDates, sectionAssignments));
            }

            // Hợp nhất toàn bộ ngày trực từ các bảng (khử trùng và sắp xếp theo ngày tăng dần)
            var unifiedDates = new List<ParsedDutyDate>();
            foreach (var sec in sectionOutputs)
            {
                foreach (var d in sec.Dates)
                {
                    var existing = unifiedDates.FirstOrDefault(u =>
                        (d.Date.HasValue && u.Date.HasValue && u.Date.Value.Date == d.Date.Value.Date) ||
                        (!d.Date.HasValue && !u.Date.HasValue && string.Equals(u.HeaderText, d.HeaderText, StringComparison.OrdinalIgnoreCase)));

                    if (existing == null)
                    {
                        unifiedDates.Add(new ParsedDutyDate
                        {
                            HeaderText = d.HeaderText,
                            Date = d.Date,
                            DayType = d.DayType,
                            StartTime = d.StartTime,
                            EndTime = d.EndTime,
                            Confidence = d.Confidence,
                            NeedsReview = d.NeedsReview,
                            Warning = d.Warning
                        });
                    }
                    else if (existing.DayType != d.DayType && !existing.DayType.Contains(d.DayType, StringComparison.OrdinalIgnoreCase))
                    {
                        existing.DayType = $"{existing.DayType} & {d.DayType}";
                    }
                }
            }

            unifiedDates = unifiedDates
                .OrderBy(d => d.Date ?? DateTime.MaxValue)
                .ThenBy(d => d.HeaderText, StringComparer.OrdinalIgnoreCase)
                .ToList();

            for (int i = 0; i < unifiedDates.Count; i++)
                unifiedDates[i].SortOrder = i + 1;

            result.DutyDates.AddRange(unifiedDates);

            // Hợp nhất các dòng phân công vào cùng ma trận ngày trực thống nhất
            foreach (var sec in sectionOutputs)
            {
                foreach (var src in sec.Assignments)
                {
                    var normalizedName = NormalizePersonKey(src.FullName);
                    var existing = !string.IsNullOrWhiteSpace(normalizedName)
                        ? result.Assignments.FirstOrDefault(a => NormalizePersonKey(a.FullName) == normalizedName)
                        : null;

                    if (existing == null)
                    {
                        var unifiedEntries = BuildUnifiedEntries(result.DutyDates, src.Entries);
                        src.Entries = unifiedEntries;
                        src.AssignedDates = unifiedEntries
                            .Where(e => e.IsAssigned && e.Date.HasValue)
                            .Select(e => e.Date!.Value)
                            .Distinct()
                            .OrderBy(d => d)
                            .ToList();
                        src.RowIndex = result.Assignments.Count + 1;
                        result.Assignments.Add(src);
                    }
                    else
                    {
                        MergeAssignmentIntoExisting(existing, src, result.DutyDates);
                    }
                }
            }

            // Cập nhật lại cảnh báo thiếu dấu X sau khi đã hợp nhất các bảng
            foreach (var assignment in result.Assignments)
            {
                assignment.Warnings.RemoveAll(w => w.StartsWith("Chưa nhận diện được ngày trực (dấu X)", StringComparison.OrdinalIgnoreCase));
                if (!assignment.Entries.Any(e => e.IsAssigned))
                    assignment.Warnings.Add("Chưa nhận diện được ngày trực (dấu X) nào cho dòng này.");

                assignment.NeedsReview = assignment.Warnings.Count > 0 || assignment.Entries.Any(e => e.NeedsReview);
                assignment.MatchStatus = assignment.NeedsReview ? "NeedsReview" : "Unmatched";

                if (assignment.NeedsReview)
                {
                    foreach (var w in assignment.Warnings)
                        result.UncertainItems.Add($"Dòng {assignment.RowIndex} ({assignment.FullName}): {w}");
                }
            }

            result.TotalAssignedEntries = result.Assignments.Sum(a => a.Entries.Count(e => e.IsAssigned));
            result.IsSuccess = result.Assignments.Count > 0;

            return result;
        }

        private static ParsedScheduleInfo ParseScheduleInfo(PdfExtractionResult extraction, List<string> warnings)
        {
            var info = new ParsedScheduleInfo();
            var page1 = extraction.Pages.FirstOrDefault(p => p.PageNumber == 1);
            if (page1 == null)
            {
                warnings.Add("Không có dữ liệu trang 1 để trích xuất thông tin thông báo.");
                return info;
            }

            string page1Text = page1.ExtractedText ?? string.Empty;
            var allText = string.Join("\n", extraction.Pages.Where(p => p.IsSuccess).Select(p => p.ExtractedText));

            // Đơn vị ban hành (lấy ở góc trên bên trái trang 1, trước "Số:")
            double midX = page1.PageWidth > 0 ? page1.PageWidth * 0.52 : 300;
            var leftHeaderBlocks = page1.TextBlocks
                .Where(b => b.X < midX && b.Y < 140)
                .OrderBy(b => b.Y)
                .ThenBy(b => b.X)
                .ToList();

            if (leftHeaderBlocks.Count > 0)
            {
                var headerLines = GroupByLine(leftHeaderBlocks)
                    .Select(l => string.Join(" ", l.Select(x => x.Text)).Trim())
                    .Where(l => !l.StartsWith("Số", StringComparison.OrdinalIgnoreCase) && !l.Contains("/TB-", StringComparison.OrdinalIgnoreCase))
                    .ToList();

                if (headerLines.Count > 0)
                {
                    // Dòng cuối của cụm cơ quan bên trái thường là đơn vị trực tiếp ban hành (vd: THUẾ CƠ SỞ 1 THÀNH PHỐ QUẢNG NINH)
                    info.IssuingUnit = headerLines[^1];
                    info.IssuingUnitConfidence = 0.90;
                }
            }

            // Số thông báo (thử trực tiếp trên page1Text và cụm header trái)
            string leftHeaderText = string.Join(" ", page1.TextBlocks
                .Where(b => b.X < midX && b.Y < 220)
                .OrderBy(b => b.Y)
                .ThenBy(b => b.X)
                .Select(b => b.Text));

            if (TryExtractDocumentNumberFromText(page1Text, out string rawNum) ||
                TryExtractDocumentNumberFromText(leftHeaderText, out rawNum))
            {
                info.DocumentNumber = rawNum;
                if (rawNum.StartsWith("/"))
                {
                    info.DocumentNumberConfidence = 0.45;
                    warnings.Add($"Số thông báo '{rawNum}' bị thiếu phần số đứng trước dấu '/' (có thể do ký/đóng dấu số dạng ảnh). Cần kiểm tra và bổ sung.");
                }
                else
                {
                    info.DocumentNumberConfidence = 0.95;
                }
            }
            else
            {
                info.DocumentNumberConfidence = 0.0;
                warnings.Add("Không nhận diện được Số thông báo.");
            }

            // Ngày ban hành
            var docDateMatch = DocDateRegex.Match(page1Text);
            if (docDateMatch.Success &&
                int.TryParse(docDateMatch.Groups[1].Value, out int d) &&
                int.TryParse(docDateMatch.Groups[2].Value, out int m) &&
                int.TryParse(docDateMatch.Groups[3].Value, out int y))
            {
                if (DateTime.TryParseExact($"{d:00}/{m:00}/{y:0000}", "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
                {
                    info.DocumentDate = dt;
                    info.DocumentDateConfidence = 0.95;
                }
            }

            // Tháng & Năm áp dụng (ưu tiên tìm trong phần Tiêu đề / Nội dung sau "THÔNG BÁO", tránh nhầm với ngày ký "ngày 29 tháng 9 năm 2026")
            string bodyForPeriod = page1Text;
            int thongBaoIdx = page1Text.IndexOf("THÔNG BÁO", StringComparison.OrdinalIgnoreCase);
            if (thongBaoIdx >= 0)
                bodyForPeriod = page1Text.Substring(thongBaoIdx);
            else if (docDateMatch.Success)
                bodyForPeriod = page1Text.Remove(docDateMatch.Index, docDateMatch.Length);

            var periodMatch = MonthYearRegex.Match(bodyForPeriod);
            if (!periodMatch.Success)
                periodMatch = MonthYearRegex.Match(allText);

            if (periodMatch.Success &&
                int.TryParse(periodMatch.Groups[1].Value, out int pMonth) &&
                int.TryParse(periodMatch.Groups[2].Value, out int pYear) &&
                pMonth is >= 1 and <= 12 && pYear is >= 2000 and <= 2100)
            {
                info.Month = pMonth;
                info.Year = pYear;
                info.PeriodConfidence = 0.95;
            }
            else
            {
                info.PeriodConfidence = 0.0;
                warnings.Add("Không xác định rõ Tháng/Năm áp dụng trong nội dung thông báo. Cần người dùng kiểm tra.");
            }

            // Khung giờ trực (từ 7h30 đến 11h30)
            var timeMatch = TimeRangeRegex.Match(page1Text);
            if (timeMatch.Success &&
                int.TryParse(timeMatch.Groups[1].Value, out int sh) &&
                int.TryParse(timeMatch.Groups[2].Value, out int sm) &&
                int.TryParse(timeMatch.Groups[3].Value, out int eh) &&
                int.TryParse(timeMatch.Groups[4].Value, out int em))
            {
                info.StartTime = $"{sh:00}:{sm:00}";
                info.EndTime = $"{eh:00}:{em:00}";
            }

            // Loại lịch trực (kiểm tra cả toàn văn bản để nhận diện lịch gộp Thứ 7 + Tết qua nhiều trang)
            string lowerP1 = page1Text.ToLowerInvariant();
            string lowerAll = allText.ToLowerInvariant();
            string headerP1 = string.Join("\n", lowerP1.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries).Take(18));
            bool hasTet = lowerAll.Contains("tết nguyên đán") || lowerAll.Contains("nghỉ tết") || lowerAll.Contains("trực tết") || lowerAll.Contains("tết dương lịch");
            bool hasHoliday = lowerAll.Contains("ngày lễ") || lowerAll.Contains("nghỉ lễ");
            bool hasExplicitSat = headerP1.Contains("thứ 7") || headerP1.Contains("thứ bảy")
                || lowerAll.Contains("trực thứ 7") || lowerAll.Contains("trực thứ bảy")
                || lowerAll.Contains("các ngày thứ 7") || lowerAll.Contains("các ngày thứ bảy");

            if (hasTet && hasExplicitSat)
            {
                info.ScheduleType = "Thứ 7 & Tết";
                info.ScheduleTypeConfidence = 0.90;
            }
            else if (hasHoliday && hasExplicitSat)
            {
                info.ScheduleType = "Thứ 7 & Ngày lễ";
                info.ScheduleTypeConfidence = 0.90;
            }
            else if (hasTet)
            {
                info.ScheduleType = "Tết";
                info.ScheduleTypeConfidence = 0.90;
            }
            else if (hasHoliday)
            {
                info.ScheduleType = "Ngày lễ";
                info.ScheduleTypeConfidence = 0.90;
            }
            else if (lowerP1.Contains("thứ 7") || lowerP1.Contains("thứ bảy"))
            {
                info.ScheduleType = "Thứ 7";
                info.ScheduleTypeConfidence = 0.95;
            }
            else
            {
                info.ScheduleType = "Khác";
                info.ScheduleTypeConfidence = 0.60;
            }

            // Tiêu đề thông báo ("Về việc ...")
            var lines = page1Text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                .Select(l => l.Trim())
                .ToList();
            int aboutIdx = lines.FindIndex(l => l.StartsWith("Về việc", StringComparison.OrdinalIgnoreCase));
            if (info.Month.HasValue && info.Year.HasValue)
            {
                if (info.ScheduleType == "Thứ 7 & Tết")
                {
                    string tetKind = lowerAll.Contains("tết dương lịch")
                        ? "Tết Dương lịch"
                        : lowerAll.Contains("tết nguyên đán") ? "Tết Nguyên đán" : "Tết";
                    info.Title = $"Lịch trực {tetKind} {info.Year} và trực Thứ 7 tháng {info.Month:00}/{info.Year}";
                }
                else if (info.ScheduleType == "Thứ 7 & Ngày lễ")
                {
                    info.Title = $"Lịch trực Ngày lễ và trực Thứ 7 tháng {info.Month:00}/{info.Year}";
                }
                else if (info.ScheduleType == "Tết")
                {
                    string tetKind = lowerAll.Contains("tết dương lịch")
                        ? "Tết Dương lịch"
                        : lowerAll.Contains("tết nguyên đán") ? "Tết Nguyên đán" : "Tết";
                    info.Title = $"Lịch trực {tetKind} tháng {info.Month:00}/{info.Year}";
                }
                else
                {
                    info.Title = $"Lịch trực {info.ScheduleType} tháng {info.Month:00}/{info.Year}";
                }
                info.TitleConfidence = 0.95;
            }
            else if (aboutIdx >= 0)
            {
                string fullAbout = lines[aboutIdx];
                if (aboutIdx + 1 < lines.Count)
                {
                    string next = lines[aboutIdx + 1];
                    if (!next.StartsWith("Thực hiện", StringComparison.OrdinalIgnoreCase) &&
                        !next.StartsWith("Căn cứ", StringComparison.OrdinalIgnoreCase) &&
                        !next.StartsWith("Theo", StringComparison.OrdinalIgnoreCase) &&
                        !next.StartsWith("Kính", StringComparison.OrdinalIgnoreCase) &&
                        !next.StartsWith("I.", StringComparison.OrdinalIgnoreCase) &&
                        !next.StartsWith("1.", StringComparison.OrdinalIgnoreCase) &&
                        next.Length <= 80)
                    {
                        fullAbout = $"{fullAbout} {next}";
                    }
                }
                info.Title = fullAbout;
                info.TitleConfidence = 0.90;
            }
            else
            {
                info.Title = "Thông báo phân công lịch trực";
                info.TitleConfidence = 0.40;
            }

            return info;
        }

        internal static bool TryExtractDocumentNumberFromText(string? text, out string documentNumber)
        {
            documentNumber = string.Empty;
            if (string.IsNullOrWhiteSpace(text))
                return false;

            var match = DocNumberRegex.Match(text);
            if (match.Success)
            {
                string cleaned = Regex.Replace(match.Groups[1].Value, @"[\s\.]+", "");
                if (!string.IsNullOrWhiteSpace(cleaned))
                {
                    documentNumber = cleaned;
                    return true;
                }
            }

            var standalone = StandaloneDocNumberRegex.Match(text);
            if (standalone.Success)
            {
                documentNumber = standalone.Groups[1].Value.Trim() + standalone.Groups[2].Value.Trim();
                return true;
            }

            return false;
        }

        private static readonly Regex FullDateInTextRegex = new(@"(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?", RegexOptions.Compiled);

        private static void RepairCorruptedSaturdaySequence(List<ParsedDutyDate> sectionDates, string sectionDayType)
        {
            if (sectionDayType != "Thứ 7" || sectionDates.Count < 3)
                return;

            for (int i = 0; i < sectionDates.Count; i++)
            {
                var cur = sectionDates[i];
                if (!cur.Date.HasValue || cur.Date.Value.DayOfWeek == DayOfWeek.Saturday)
                    continue;

                DateTime? candidate = null;
                if (i > 0 && i + 1 < sectionDates.Count
                    && sectionDates[i - 1].Date is DateTime prevD && prevD.DayOfWeek == DayOfWeek.Saturday
                    && sectionDates[i + 1].Date is DateTime nextD && nextD.DayOfWeek == DayOfWeek.Saturday
                    && (nextD - prevD).TotalDays == 14)
                {
                    candidate = prevD.AddDays(7);
                }
                else if (i > 0 && sectionDates[i - 1].Date is DateTime pD && pD.DayOfWeek == DayOfWeek.Saturday)
                {
                    var c = pD.AddDays(7);
                    if (c.Month == pD.Month) candidate = c;
                }

                if (candidate.HasValue && candidate.Value.DayOfWeek == DayOfWeek.Saturday)
                {
                    cur.Date = candidate.Value;
                    cur.HeaderText = candidate.Value.ToString("dd/MM");
                    cur.DayType = "Thứ 7";
                    cur.NeedsReview = false;
                    cur.Warning = null;
                    cur.Confidence = 0.90;
                }
            }
        }

        private static string ExtractColumnText(List<PdfTextBlock> rowBlocks, ParsedTableColumn? col)
        {
            if (col == null) return string.Empty;
            var blocks = rowBlocks
                .Where(b =>
                {
                    double cx = b.X + b.Width / 2.0;
                    return cx >= col.LeftX && cx < col.RightX;
                })
                .ToList();
            if (blocks.Count == 0) return string.Empty;
            var lines = GroupByLine(blocks);
            return string.Join(" ", lines.Select(l => string.Join(" ", l.Select(x => x.Text.Trim()))));
        }

        private static string NormalizeCellWhitespace(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;
            return Regex.Replace(text.Trim(), @"\s+", " ");
        }

        private static (List<ParsedDutyDate> Dates, List<ParsedDutyAssignment> Assignments) ParseDutyDateColumnTable(
            ParsedTable table,
            ParsedScheduleInfo info,
            string sectionDayType)
        {
            var dutyDateCol = table.Columns.FirstOrDefault(c => c.Role == ParsedColumnRole.DutyDateColumn);
            var nameCol = table.Columns.FirstOrDefault(c => c.Role == ParsedColumnRole.FullName);
            var posCol = table.Columns.FirstOrDefault(c => c.Role == ParsedColumnRole.Position);
            var dutyCol = table.Columns.FirstOrDefault(c => c.Role == ParsedColumnRole.DutyContent);

            var rowDates = new List<DateTime?>();
            foreach (var row in table.Rows)
            {
                DateTime? parsed = null;
                if (dutyDateCol != null)
                {
                    string dateText = ExtractColumnText(row.Blocks, dutyDateCol);
                    var m = FullDateInTextRegex.Match(dateText);
                    if (m.Success &&
                        int.TryParse(m.Groups[1].Value, out int d) &&
                        int.TryParse(m.Groups[2].Value, out int mo))
                    {
                        int y = info.Year ?? DateTime.Now.Year;
                        if (m.Groups[3].Success && int.TryParse(m.Groups[3].Value, out int ey))
                            y = ey < 100 ? 2000 + ey : ey;
                        if (DateTime.TryParseExact($"{d:00}/{mo:00}/{y:0000}", "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
                            parsed = dt;
                    }
                }
                rowDates.Add(parsed);
            }

            // Ô gộp ngày trực có thể nằm ở dòng giữa -> lan truyền ngược lên các dòng trống phía trên và xuôi xuống phía dưới
            DateTime? firstKnown = rowDates.FirstOrDefault(x => x.HasValue);
            DateTime? lastKnown = firstKnown;
            for (int i = 0; i < rowDates.Count; i++)
            {
                if (rowDates[i].HasValue) lastKnown = rowDates[i];
                else rowDates[i] = lastKnown;
            }

            var distinctDates = rowDates
                .Where(x => x.HasValue)
                .Select(x => x!.Value.Date)
                .Distinct()
                .OrderBy(x => x)
                .ToList();

            var sectionDates = new List<ParsedDutyDate>();
            for (int i = 0; i < distinctDates.Count; i++)
            {
                var dt = distinctDates[i];
                string dayType = string.IsNullOrWhiteSpace(sectionDayType) ? "Tết" : sectionDayType;
                if (dayType == "Thứ 7 & Tết")
                    dayType = dt.DayOfWeek == DayOfWeek.Saturday ? "Thứ 7" : "Tết";
                else if (dayType == "Thứ 7 & Ngày lễ")
                    dayType = dt.DayOfWeek == DayOfWeek.Saturday ? "Thứ 7" : "Ngày lễ";

                sectionDates.Add(new ParsedDutyDate
                {
                    SortOrder = i + 1,
                    HeaderText = dt.ToString("dd/MM"),
                    Date = dt,
                    DayType = dayType,
                    StartTime = info.StartTime,
                    EndTime = info.EndTime,
                    Confidence = 0.95
                });
            }

            var assignments = new List<ParsedDutyAssignment>();
            for (int r = 0; r < table.Rows.Count; r++)
            {
                var row = table.Rows[r];
                string fullName = NormalizeCellWhitespace(ExtractColumnText(row.Blocks, nameCol));
                string position = NormalizeCellWhitespace(ExtractColumnText(row.Blocks, posCol));
                string dutyContent = NormalizeCellWhitespace(ExtractColumnText(row.Blocks, dutyCol));

                if (string.IsNullOrWhiteSpace(fullName))
                    continue;

                var rowDate = rowDates[r];
                var matchedDateObj = sectionDates.FirstOrDefault(sd => rowDate.HasValue && sd.Date.HasValue && rowDate.Value.Date == sd.Date.Value.Date);
                if (string.IsNullOrWhiteSpace(dutyContent))
                    dutyContent = $"Trực {(matchedDateObj?.DayType ?? sectionDayType)}";

                string? department = ExtractDepartmentFromPosition(position, out double deptConf);
                var assignment = new ParsedDutyAssignment
                {
                    RowIndex = assignments.Count + 1,
                    SourcePageNumber = row.PageNumber,
                    FullName = fullName,
                    FullNameConfidence = 0.95,
                    Position = position,
                    PositionConfidence = string.IsNullOrWhiteSpace(position) ? 0.5 : 0.95,
                    Department = department,
                    DepartmentConfidence = deptConf,
                    DutyContent = dutyContent,
                    DutyContentConfidence = 0.90
                };

                foreach (var sd in sectionDates)
                {
                    bool isMatch = rowDate.HasValue && sd.Date.HasValue && rowDate.Value.Date == sd.Date.Value.Date;
                    assignment.Entries.Add(new ParsedDutyEntry
                    {
                        DutyDateSortOrder = sd.SortOrder,
                        HeaderText = sd.HeaderText,
                        Date = sd.Date,
                        IsAssigned = isMatch,
                        RawMarker = isMatch ? "x" : null,
                        Confidence = 0.95
                    });
                    if (isMatch && sd.Date.HasValue)
                        assignment.AssignedDates.Add(sd.Date.Value);
                }

                assignment.Confidence = 0.93;
                assignment.MatchStatus = "Unmatched";
                assignments.Add(assignment);
            }

            return (sectionDates, assignments);
        }

        private static string DetectSectionDayType(PdfExtractionResult extraction, ParsedTable table, string fallbackType)
        {
            var startPage = extraction.Pages.FirstOrDefault(p => p.PageNumber == table.StartPage);
            if (startPage == null) return fallbackType;

            double firstRowY = table.Rows.Count > 0 ? table.Rows.Min(r => r.TopY) : double.MaxValue;
            string aboveText = string.Join(" ", startPage.TextBlocks
                .Where(b => b.Y < firstRowY)
                .OrderBy(b => b.Y)
                .ThenBy(b => b.X)
                .Select(b => b.Text))
                .ToLowerInvariant();

            // Lấy phần gần đầu bảng nhất (khoảng 350 ký tự cuối trước dòng dữ liệu đầu tiên)
            if (aboveText.Length > 400)
                aboveText = aboveText[^400..];

            if (aboveText.Contains("tết nguyên đán") || aboveText.Contains("nghỉ tết") || aboveText.Contains("trực tết") || aboveText.Contains("tết dương lịch"))
                return "Tết";
            if (aboveText.Contains("ngày lễ") || aboveText.Contains("nghỉ lễ"))
                return "Ngày lễ";
            if (aboveText.Contains("thứ 7") || aboveText.Contains("thứ bảy"))
                return "Thứ 7";

            return fallbackType;
        }

        private static string NormalizePersonKey(string? fullName)
        {
            if (string.IsNullOrWhiteSpace(fullName)) return string.Empty;
            return Regex.Replace(fullName.Trim().ToLowerInvariant(), @"\s+", " ");
        }

        private static List<ParsedDutyEntry> BuildUnifiedEntries(List<ParsedDutyDate> allDates, List<ParsedDutyEntry> sourceEntries)
        {
            var result = new List<ParsedDutyEntry>();
            foreach (var d in allDates)
            {
                var matched = sourceEntries.FirstOrDefault(e =>
                    (d.Date.HasValue && e.Date.HasValue && e.Date.Value.Date == d.Date.Value.Date) ||
                    (!d.Date.HasValue && !e.Date.HasValue && string.Equals(e.HeaderText, d.HeaderText, StringComparison.OrdinalIgnoreCase)));

                if (matched != null)
                {
                    result.Add(new ParsedDutyEntry
                    {
                        DutyDateSortOrder = d.SortOrder,
                        HeaderText = d.HeaderText,
                        Date = d.Date,
                        IsAssigned = matched.IsAssigned,
                        RawMarker = matched.RawMarker,
                        Confidence = matched.Confidence,
                        NeedsReview = matched.NeedsReview,
                        Warning = matched.Warning
                    });
                }
                else
                {
                    result.Add(new ParsedDutyEntry
                    {
                        DutyDateSortOrder = d.SortOrder,
                        HeaderText = d.HeaderText,
                        Date = d.Date,
                        IsAssigned = false,
                        Confidence = 1.0
                    });
                }
            }
            return result;
        }

        private static void MergeAssignmentIntoExisting(
            ParsedDutyAssignment target,
            ParsedDutyAssignment incoming,
            List<ParsedDutyDate> allDates)
        {
            if (string.IsNullOrWhiteSpace(target.Position) && !string.IsNullOrWhiteSpace(incoming.Position))
                target.Position = incoming.Position;
            if (string.IsNullOrWhiteSpace(target.Department) && !string.IsNullOrWhiteSpace(incoming.Department))
                target.Department = incoming.Department;

            if (!string.IsNullOrWhiteSpace(incoming.DutyContent) &&
                !string.Equals(target.DutyContent?.Trim(), incoming.DutyContent.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                target.DutyContent = string.IsNullOrWhiteSpace(target.DutyContent)
                    ? incoming.DutyContent
                    : $"{target.DutyContent}; {incoming.DutyContent}";
            }

            var incomingUnified = BuildUnifiedEntries(allDates, incoming.Entries);
            for (int i = 0; i < target.Entries.Count && i < incomingUnified.Count; i++)
            {
                var cur = target.Entries[i];
                var inc = incomingUnified[i];
                if (!cur.IsAssigned && inc.IsAssigned)
                {
                    cur.IsAssigned = true;
                    cur.RawMarker = inc.RawMarker;
                    cur.Confidence = inc.Confidence;
                    cur.NeedsReview = inc.NeedsReview;
                    cur.Warning = inc.Warning;
                }
                else if (inc.NeedsReview && !string.IsNullOrWhiteSpace(inc.Warning))
                {
                    cur.NeedsReview = true;
                    cur.Warning = string.IsNullOrWhiteSpace(cur.Warning) ? inc.Warning : $"{cur.Warning}; {inc.Warning}";
                }
            }

            foreach (var w in incoming.Warnings)
            {
                if (!target.Warnings.Contains(w))
                    target.Warnings.Add(w);
            }

            target.AssignedDates = target.Entries
                .Where(e => e.IsAssigned && e.Date.HasValue)
                .Select(e => e.Date!.Value)
                .Distinct()
                .OrderBy(d => d)
                .ToList();
        }

        private static ParsedDutyDate BuildParsedDutyDate(ParsedTableColumn col, ParsedScheduleInfo info, string? sectionDayType = null)
        {
            string dayType = string.IsNullOrWhiteSpace(sectionDayType) ? info.ScheduleType : sectionDayType;
            var result = new ParsedDutyDate
            {
                SortOrder = col.DateSortOrder,
                HeaderText = col.DateHeaderText ?? col.Name,
                DayType = dayType,
                StartTime = info.StartTime,
                EndTime = info.EndTime
            };

            var match = DateTokenRegex.Match(result.HeaderText);
            if (!match.Success ||
                !int.TryParse(match.Groups[1].Value, out int day) ||
                !int.TryParse(match.Groups[2].Value, out int month))
            {
                result.Confidence = 0.0;
                result.NeedsReview = true;
                result.Warning = $"Không phân tích được ngày trực từ tiêu đề cột '{result.HeaderText}'.";
                return result;
            }

            int? year = null;
            if (match.Groups[3].Success && int.TryParse(match.Groups[3].Value, out int explicitYear))
            {
                year = explicitYear < 100 ? 2000 + explicitYear : explicitYear;
            }
            else if (info.Year.HasValue)
            {
                year = info.Year.Value;
                // Xử lý giao năm (ví dụ thông báo tháng 12/2026 nhưng có ngày trực 01/01)
                if (info.Month == 12 && month == 1)
                    year++;
            }

            if (!year.HasValue)
            {
                result.Confidence = 0.40;
                result.NeedsReview = true;
                result.Warning = $"Cột ngày '{result.HeaderText}' chưa xác định được năm áp dụng.";
                return result;
            }

            if (DateTime.TryParseExact($"{day:00}/{month:00}/{year.Value:0000}", "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var fullDate))
            {
                result.Date = fullDate;
                result.Confidence = 0.95;

                // Với lịch gộp ("Thứ 7 & Tết" / "Thứ 7 & Ngày lễ"), phân loại đúng theo từng ngày cụ thể
                if (dayType == "Thứ 7 & Tết")
                    result.DayType = fullDate.DayOfWeek == DayOfWeek.Saturday ? "Thứ 7" : "Tết";
                else if (dayType == "Thứ 7 & Ngày lễ")
                    result.DayType = fullDate.DayOfWeek == DayOfWeek.Saturday ? "Thứ 7" : "Ngày lễ";

                if (result.DayType == "Thứ 7" && fullDate.DayOfWeek != DayOfWeek.Saturday)
                {
                    result.NeedsReview = true;
                    result.Warning = $"Ngày {fullDate:dd/MM/yyyy} không rơi vào Thứ 7 ({fullDate.DayOfWeek}).";
                }
            }
            else
            {
                result.Confidence = 0.0;
                result.NeedsReview = true;
                result.Warning = $"Ngày '{day:00}/{month:00}/{year.Value}' không hợp lệ.";
            }

            return result;
        }

        private static ParsedDutyAssignment ParseAssignmentRow(
            ParsedTableRow row,
            List<ParsedTableColumn> columns,
            List<ParsedDutyDate> dutyDates,
            ref string? lastGroupTt)
        {
            var assignment = new ParsedDutyAssignment
            {
                RowIndex = row.RowIndex,
                SourcePageNumber = row.PageNumber
            };

            string GetColText(ParsedColumnRole role, out double avgConf)
            {
                var col = columns.FirstOrDefault(c => c.Role == role);
                if (col == null)
                {
                    avgConf = 1.0;
                    return string.Empty;
                }

                var blocks = row.Blocks
                    .Where(b =>
                    {
                        double cx = b.X + b.Width / 2.0;
                        return cx >= col.LeftX && cx < col.RightX;
                    })
                    .ToList();

                if (blocks.Count == 0)
                {
                    avgConf = 0.0;
                    return string.Empty;
                }

                avgConf = blocks.Average(b => b.Confidence) / 100.0;
                var lines = GroupByLine(blocks);
                return string.Join(" ", lines.Select(l => string.Join(" ", l.Select(x => x.Text)))).Trim();
            }

            string ttText = GetColText(ParsedColumnRole.TT, out _);
            if (!string.IsNullOrWhiteSpace(ttText))
                lastGroupTt = ttText;
            assignment.GroupTT = lastGroupTt;

            assignment.FullName = GetColText(ParsedColumnRole.FullName, out double nameConf);
            assignment.FullNameConfidence = nameConf;

            assignment.Position = GetColText(ParsedColumnRole.Position, out double posConf);
            assignment.PositionConfidence = posConf;

            string explicitDept = GetColText(ParsedColumnRole.Department, out double deptConf);
            if (!string.IsNullOrWhiteSpace(explicitDept))
            {
                assignment.Department = explicitDept;
                assignment.DepartmentConfidence = deptConf;
            }
            else
            {
                assignment.Department = ExtractDepartmentFromPosition(assignment.Position, out double derivedConf);
                assignment.DepartmentConfidence = derivedConf;
            }

            assignment.DutyContent = GetColText(ParsedColumnRole.DutyContent, out double dutyConf);
            assignment.DutyContentConfidence = dutyConf;

            // Nhận diện dấu X cho từng cột ngày trực dựa trên tọa độ bounding box
            var dateCols = columns
                .Where(c => c.Role == ParsedColumnRole.DateColumn)
                .OrderBy(c => c.DateSortOrder)
                .ToList();

            foreach (var dCol in dateCols)
            {
                var dutyDate = dutyDates.FirstOrDefault(d => d.SortOrder == dCol.DateSortOrder);
                var cellBlocks = row.Blocks
                    .Where(b =>
                    {
                        double cx = b.X + b.Width / 2.0;
                        return cx >= dCol.LeftX && cx < dCol.RightX;
                    })
                    .ToList();

                var entry = new ParsedDutyEntry
                {
                    DutyDateSortOrder = dCol.DateSortOrder,
                    HeaderText = dCol.DateHeaderText ?? dCol.Name,
                    Date = dutyDate?.Date
                };

                if (cellBlocks.Count > 0)
                {
                    string raw = string.Join(" ", cellBlocks.Select(b => b.Text.Trim())).Trim();
                    entry.RawMarker = raw;

                    double avgBlockConf = cellBlocks.Average(b => b.Confidence) / 100.0;
                    double markerCenterX = cellBlocks.Average(b => b.X + b.Width / 2.0);
                    double distToBorder = Math.Min(markerCenterX - dCol.LeftX, dCol.RightX - markerCenterX);
                    bool nearBorder = distToBorder < 4.0;

                    if (StrongMarkerRegex.IsMatch(raw))
                    {
                        entry.IsAssigned = true;
                        entry.Confidence = nearBorder ? Math.Min(avgBlockConf, 0.70) : avgBlockConf;
                        if (nearBorder || avgBlockConf < 0.75)
                        {
                            entry.NeedsReview = true;
                            entry.Warning = $"Dấu X ở cột {entry.HeaderText} nằm sát biên hoặc độ tin cậy OCR thấp ({entry.Confidence:P0}).";
                        }
                    }
                    else if (WeakMarkerRegex.IsMatch(raw))
                    {
                        entry.IsAssigned = true;
                        entry.Confidence = Math.Min(avgBlockConf, 0.65);
                        entry.NeedsReview = true;
                        entry.Warning = $"Ký tự '{raw}' ở cột {entry.HeaderText} không phải X chuẩn (có thể do OCR). Cần kiểm tra.";
                    }
                    else
                    {
                        // Không tự suy đoán gán dấu X nếu ký tự lạ
                        entry.IsAssigned = false;
                        entry.Confidence = 0.25;
                        entry.NeedsReview = true;
                        entry.Warning = $"Phát hiện ký tự lạ '{raw}' trong ô ngày {entry.HeaderText} — chưa tự động gán trực.";
                    }
                }
                else
                {
                    entry.IsAssigned = false;
                    entry.Confidence = 1.0;
                }

                assignment.Entries.Add(entry);
                if (entry.IsAssigned && entry.Date.HasValue)
                    assignment.AssignedDates.Add(entry.Date.Value);

                if (entry.NeedsReview && !string.IsNullOrWhiteSpace(entry.Warning))
                    assignment.Warnings.Add(entry.Warning!);
            }

            // Đánh giá tổng thể dòng phân công
            if (string.IsNullOrWhiteSpace(assignment.FullName))
            {
                assignment.NeedsReview = true;
                assignment.Warnings.Add("Thiếu họ tên cán bộ.");
            }
            if (!assignment.Entries.Any(e => e.IsAssigned))
            {
                assignment.NeedsReview = true;
                assignment.Warnings.Add("Chưa nhận diện được ngày trực (dấu X) nào cho dòng này.");
            }
            if (string.IsNullOrWhiteSpace(assignment.Department))
            {
                assignment.Warnings.Add("Chưa tách được bộ phận công tác cụ thể từ chức vụ.");
            }

            var confs = new List<double> { assignment.FullNameConfidence, assignment.PositionConfidence, assignment.DutyContentConfidence };
            var assignedEntries = assignment.Entries.Where(e => e.IsAssigned).ToList();
            if (assignedEntries.Count > 0)
                confs.Add(assignedEntries.Average(e => e.Confidence));

            assignment.Confidence = confs.Count > 0 ? confs.Average() : 0.0;
            assignment.MatchStatus = assignment.NeedsReview ? "NeedsReview" : "Unmatched";

            return assignment;
        }

        private static string? ExtractDepartmentFromPosition(string? position, out double confidence)
        {
            if (string.IsNullOrWhiteSpace(position))
            {
                confidence = 0.0;
                return null;
            }

            // Ví dụ: "Phó Tổ trưởng Tổ hành chính, tổng hợp" -> "Tổ hành chính, tổng hợp"
            // Dùng LastIndexOf("Tổ ") để tránh khớp nhầm chữ "Tổ" trong "Tổ trưởng" / "Phó Tổ trưởng"
            int orgIdx = position.LastIndexOf("Tổ ", StringComparison.OrdinalIgnoreCase);
            if (orgIdx >= 0)
            {
                string dept = position.Substring(orgIdx).Trim();
                if (!dept.StartsWith("Tổ trưởng", StringComparison.OrdinalIgnoreCase))
                {
                    confidence = 0.90;
                    return dept;
                }
            }

            if (position.Contains("Trưởng Thuế cơ sở", StringComparison.OrdinalIgnoreCase))
            {
                confidence = 0.85;
                return "Ban lãnh đạo";
            }

            confidence = 0.0;
            return null;
        }

        private static List<List<PdfTextBlock>> GroupByLine(List<PdfTextBlock> blocks)
        {
            var ordered = blocks
                .OrderBy(b => b.Y + b.Height / 2.0)
                .ThenBy(b => b.X)
                .ToList();

            var lines = new List<List<PdfTextBlock>>();
            double curY = double.MinValue;
            double tol = 5.0;

            foreach (var b in ordered)
            {
                double cy = b.Y + b.Height / 2.0;
                if (lines.Count == 0 || Math.Abs(cy - curY) > tol)
                {
                    lines.Add(new List<PdfTextBlock>());
                    curY = cy;
                    tol = Math.Max(4.0, b.Height * 0.6);
                }
                lines[^1].Add(b);
            }

            for (int i = 0; i < lines.Count; i++)
                lines[i] = lines[i].OrderBy(b => b.X).ToList();

            return lines;
        }
    }
}
