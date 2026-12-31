using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace TaxPersonnelManagement.Services
{
    /// <summary>
    /// Service phân tích cấu trúc bảng phân công lịch trực dựa trên tọa độ (X, Y, Width, Height) của <see cref="PdfTextBlock"/>.
    /// Hỗ trợ bảng kéo dài nhiều trang, ô gộp cột TT, nội dung xuống nhiều dòng và cột ngày thay đổi.
    /// </summary>
    public static class DutyScheduleTableParserService
    {
        private static readonly Regex DateHeaderRegex = new(@"^\d{1,2}/\d{1,2}(?:/\d{2,4})?$", RegexOptions.Compiled);
        private static readonly Regex MarkerRegex = new(@"^[xX×✓✔\*]$", RegexOptions.Compiled);

        public static ParsedTable? ExtractScheduleTable(PdfExtractionResult extraction, out List<string> warnings)
        {
            var tables = ExtractScheduleTables(extraction, out warnings);
            return tables.FirstOrDefault();
        }

        public static List<ParsedTable> ExtractScheduleTables(PdfExtractionResult extraction, out List<string> warnings)
        {
            warnings = new List<string>();
            var tables = new List<ParsedTable>();
            if (extraction == null || extraction.Pages.Count == 0)
                return tables;

            ParsedTable? currentSection = null;
            List<ParsedTableColumn>? lastColumns = null;

            foreach (var page in extraction.Pages.OrderBy(p => p.PageNumber))
            {
                if (!page.IsSuccess || page.TextBlocks.Count == 0)
                    continue;

                var headers = TryDetectTableHeaders(page);

                if (headers.Count > 0)
                {
                    for (int h = 0; h < headers.Count; h++)
                    {
                        var pageColumns = headers[h].Columns;
                        double bodyStartY = headers[h].HeaderBottomY;
                        double nextHeaderLimitY = (h + 1 < headers.Count) ? headers[h + 1].HeaderTopY - 2.0 : double.MaxValue;
                        double bodyEndY = Math.Min(nextHeaderLimitY, DetectTableBottomY(page, bodyStartY));

                        var bodyBlocks = page.TextBlocks
                            .Where(b => b.Y > bodyStartY + 2.0 && b.Y < bodyEndY)
                            .ToList();

                        if (bodyBlocks.Count == 0)
                            continue;

                        RefineTextColumnBoundaries(pageColumns, bodyBlocks);
                        var pageRows = ExtractRowBands(page, pageColumns, bodyBlocks, bodyStartY, bodyEndY);
                        if (pageRows.Count == 0)
                            continue;

                        var prevDateHeaders = currentSection?.Columns
                            .Where(c => c.Role == ParsedColumnRole.DateColumn)
                            .Select(c => c.DateHeaderText)
                            .ToList();
                        var curDateHeaders = pageColumns
                            .Where(c => c.Role == ParsedColumnRole.DateColumn)
                            .Select(c => c.DateHeaderText)
                            .ToList();

                        bool sameTableStructure = currentSection != null
                            && prevDateHeaders != null
                            && curDateHeaders.Count > 0
                            && prevDateHeaders.SequenceEqual(curDateHeaders);

                        if (sameTableStructure && currentSection != null)
                        {
                            var firstNewRow = pageRows[0];
                            if (IsContinuationRow(firstNewRow, pageColumns) && currentSection.Rows.Count > 0)
                            {
                                currentSection.Rows[^1].Blocks.AddRange(firstNewRow.Blocks);
                                pageRows.RemoveAt(0);
                            }

                            int nextIdx = currentSection.Rows.Count + 1;
                            foreach (var r in pageRows)
                            {
                                r.RowIndex = nextIdx++;
                                currentSection.Rows.Add(r);
                            }
                            currentSection.EndPage = page.PageNumber;
                            lastColumns = pageColumns;
                        }
                        else
                        {
                            currentSection = new ParsedTable
                            {
                                StartPage = page.PageNumber,
                                EndPage = page.PageNumber,
                                Columns = pageColumns,
                                Rows = pageRows
                            };
                            tables.Add(currentSection);
                            lastColumns = pageColumns;
                        }
                    }
                }
                else if (currentSection != null && lastColumns != null && LooksLikeContinuationTablePage(page, lastColumns))
                {
                    // Trang tiếp nối bảng không lặp lại tiêu đề
                    var pageColumns = lastColumns;
                    double bodyStartY = 0;
                    double bodyEndY = DetectTableBottomY(page, bodyStartY);
                    var bodyBlocks = page.TextBlocks
                        .Where(b => b.Y > bodyStartY + 2.0 && b.Y < bodyEndY)
                        .ToList();

                    if (bodyBlocks.Count == 0)
                        continue;

                    RefineTextColumnBoundaries(pageColumns, bodyBlocks);
                    var pageRows = ExtractRowBands(page, pageColumns, bodyBlocks, bodyStartY, bodyEndY);
                    if (pageRows.Count == 0)
                        continue;

                    var firstNewRow = pageRows[0];
                    if (IsContinuationRow(firstNewRow, pageColumns) && currentSection.Rows.Count > 0)
                    {
                        currentSection.Rows[^1].Blocks.AddRange(firstNewRow.Blocks);
                        pageRows.RemoveAt(0);
                    }

                    int nextIdx = currentSection.Rows.Count + 1;
                    foreach (var r in pageRows)
                    {
                        r.RowIndex = nextIdx++;
                        currentSection.Rows.Add(r);
                    }
                    currentSection.EndPage = page.PageNumber;
                }
            }

            return tables;
        }

        private static List<(List<ParsedTableColumn> Columns, double HeaderTopY, double HeaderBottomY)> TryDetectTableHeaders(PdfPageExtractionResult page)
        {
            var results = new List<(List<ParsedTableColumn> Columns, double HeaderTopY, double HeaderBottomY)>();
            var lines = GroupBlocksIntoLines(page.TextBlocks);
            for (int i = 0; i < lines.Count; i++)
            {
                string lineText = string.Join(" ", lines[i].Select(b => b.Text));
                string lower = lineText.ToLowerInvariant();

                bool hasName = lower.Contains("họ và tên") || lower.Contains("họ tên");
                bool hasDutyOrPos = lower.Contains("chức vụ") || lower.Contains("nội dung") || lower.Contains("nhiệm vụ");
                if (!hasName || !hasDutyOrPos)
                    continue;

                double headerTopY = lines[i].Min(b => b.Y);
                double headerBottomY = lines[i].Max(b => b.Y + b.Height);

                var headerBlocks = new List<PdfTextBlock>(lines[i]);

                int consumedTo = i;
                for (int j = i + 1; j < Math.Min(lines.Count, i + 3); j++)
                {
                    double nextY = lines[j].Min(b => b.Y);
                    if (nextY - headerBottomY > 36) break;

                    bool hasDateToken = lines[j].Any(b => DateHeaderRegex.IsMatch(b.Text.Trim()));
                    if (hasDateToken)
                    {
                        headerBlocks.AddRange(lines[j]);
                        headerBottomY = Math.Max(headerBottomY, lines[j].Max(b => b.Y + b.Height));
                        consumedTo = j;
                    }
                }

                var columns = BuildColumnsFromHeaderBlocks(lines[i], headerBlocks);
                if (columns.Any(c => c.Role == ParsedColumnRole.DateColumn || c.Role == ParsedColumnRole.DutyDateColumn))
                {
                    results.Add((columns, headerTopY, headerBottomY));
                    i = consumedTo;
                }
            }

            return results;
        }

        private static List<ParsedTableColumn> BuildColumnsFromHeaderBlocks(
            List<PdfTextBlock> mainHeaderLine,
            List<PdfTextBlock> allHeaderBlocks)
        {
            var anchors = new List<ParsedTableColumn>();

            // Tìm anchor cho từng cột văn bản từ dòng tiêu đề chính
            var ttBlock = mainHeaderLine.FirstOrDefault(b =>
                b.Text.Equals("TT", StringComparison.OrdinalIgnoreCase) ||
                b.Text.Equals("STT", StringComparison.OrdinalIgnoreCase));
            if (ttBlock != null)
            {
                anchors.Add(new ParsedTableColumn
                {
                    Name = ttBlock.Text,
                    Role = ParsedColumnRole.TT,
                    CenterX = ttBlock.X + ttBlock.Width / 2.0
                });
            }

            var nameSpan = FindPhraseBounds(mainHeaderLine, new[] { "họ và tên", "họ tên" });
            if (nameSpan != null)
            {
                anchors.Add(new ParsedTableColumn
                {
                    Name = "Họ và tên",
                    Role = ParsedColumnRole.FullName,
                    CenterX = (nameSpan.Value.Left + nameSpan.Value.Right) / 2.0
                });
            }

            var posSpan = FindPhraseBounds(mainHeaderLine, new[] { "chức vụ" });
            if (posSpan != null)
            {
                anchors.Add(new ParsedTableColumn
                {
                    Name = "Chức vụ",
                    Role = ParsedColumnRole.Position,
                    CenterX = (posSpan.Value.Left + posSpan.Value.Right) / 2.0
                });
            }

            var deptSpan = FindPhraseBounds(mainHeaderLine, new[] { "bộ phận", "đơn vị", "tổ công tác" });
            if (deptSpan != null)
            {
                anchors.Add(new ParsedTableColumn
                {
                    Name = "Bộ phận",
                    Role = ParsedColumnRole.Department,
                    CenterX = (deptSpan.Value.Left + deptSpan.Value.Right) / 2.0
                });
            }

            var dutySpan = FindPhraseBounds(mainHeaderLine, new[] { "nội dung công việc", "nội dung", "nhiệm vụ" });
            if (dutySpan != null)
            {
                anchors.Add(new ParsedTableColumn
                {
                    Name = "Nội dung công việc",
                    Role = ParsedColumnRole.DutyContent,
                    CenterX = (dutySpan.Value.Left + dutySpan.Value.Right) / 2.0
                });
            }

            var dutyDateColSpan = FindPhraseBounds(mainHeaderLine, new[] { "ngày trực" });
            if (dutyDateColSpan != null)
            {
                anchors.Add(new ParsedTableColumn
                {
                    Name = "Ngày trực",
                    Role = ParsedColumnRole.DutyDateColumn,
                    CenterX = (dutyDateColSpan.Value.Left + dutyDateColSpan.Value.Right) / 2.0
                });
            }

            var phoneSpan = FindPhraseBounds(mainHeaderLine, new[] { "điện thoại", "số điện thoại", "sđt", "ghi chú" });
            if (phoneSpan != null)
            {
                anchors.Add(new ParsedTableColumn
                {
                    Name = "Điện thoại",
                    Role = ParsedColumnRole.IgnoreColumn,
                    CenterX = (phoneSpan.Value.Left + phoneSpan.Value.Right) / 2.0
                });
            }

            // Tìm các cột ngày trực (dd/MM hoặc dd/MM/yyyy)
            var dateBlocks = allHeaderBlocks
                .Where(b => DateHeaderRegex.IsMatch(b.Text.Trim()))
                .OrderBy(b => b.X)
                .ToList();

            int dateOrder = 0;
            foreach (var db in dateBlocks)
            {
                dateOrder++;
                anchors.Add(new ParsedTableColumn
                {
                    Name = db.Text.Trim(),
                    DateHeaderText = db.Text.Trim(),
                    DateSortOrder = dateOrder,
                    Role = ParsedColumnRole.DateColumn,
                    CenterX = db.X + db.Width / 2.0
                });
            }

            anchors = anchors.OrderBy(a => a.CenterX).ToList();

            // Tính ranh giới LeftX / RightX ban đầu bằng trung điểm giữa các CenterX liên tiếp
            for (int i = 0; i < anchors.Count; i++)
            {
                anchors[i].LeftX = i == 0
                    ? 0
                    : (anchors[i - 1].CenterX + anchors[i].CenterX) / 2.0;

                anchors[i].RightX = i == anchors.Count - 1
                    ? 10000
                    : (anchors[i].CenterX + anchors[i + 1].CenterX) / 2.0;
            }

            // Thu hẹp LeftX của cột ngày đầu tiên sát với mép trái block ngày đầu tiên
            int firstDateIdx = anchors.FindIndex(c => c.Role == ParsedColumnRole.DateColumn);
            if (firstDateIdx > 0 && dateBlocks.Count > 0)
            {
                double firstDateLeft = dateBlocks[0].X;
                double avgDateWidth = dateBlocks.Count > 1
                    ? (dateBlocks[^1].X - dateBlocks[0].X) / (dateBlocks.Count - 1)
                    : 36.0;
                double estimatedDateLeftBoundary = firstDateLeft - Math.Max(6.0, (avgDateWidth - dateBlocks[0].Width) / 2.0);
                anchors[firstDateIdx].LeftX = estimatedDateLeftBoundary;
                anchors[firstDateIdx - 1].RightX = estimatedDateLeftBoundary;

                // Cập nhật lại RightX của cột ngày cuối cùng
                anchors[^1].RightX = anchors[^1].CenterX + avgDateWidth / 2.0 + 4.0;
            }

            return anchors;
        }

        private static (double Left, double Right)? FindPhraseBounds(List<PdfTextBlock> line, string[] phrases)
        {
            var ordered = line.OrderBy(b => b.X).ToList();
            foreach (var phrase in phrases)
            {
                var tokens = phrase.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                for (int i = 0; i <= ordered.Count - tokens.Length; i++)
                {
                    bool match = true;
                    for (int k = 0; k < tokens.Length; k++)
                    {
                        if (!ordered[i + k].Text.Equals(tokens[k], StringComparison.OrdinalIgnoreCase))
                        {
                            match = false;
                            break;
                        }
                    }
                    if (match)
                    {
                        double left = ordered[i].X;
                        double right = ordered[i + tokens.Length - 1].X + ordered[i + tokens.Length - 1].Width;
                        return (left, right);
                    }
                }
            }
            return null;
        }

        /// <summary>
        /// Tinh chỉnh ranh giới X giữa các cột chữ (TT, Họ tên, Chức vụ, Nội dung) bằng khoảng trống thực tế của các block dữ liệu.
        /// Khắc phục trường hợp tiêu đề căn giữa khiến trung điểm tiêu đề lệch vào phần chữ của cột kế bên.
        /// </summary>
        private static void RefineTextColumnBoundaries(List<ParsedTableColumn> columns, List<PdfTextBlock> bodyBlocks)
        {
            // Thu thập các khoảng [X, X+Width] của các block nằm trong vùng text (bên trái cột ngày đầu tiên)
            var firstDateCol = columns.FirstOrDefault(c => c.Role == ParsedColumnRole.DateColumn);
            double textLimitX = firstDateCol?.LeftX ?? 10000;

            var textBlocks = bodyBlocks
                .Where(b => (b.X + b.Width / 2.0) < textLimitX)
                .OrderBy(b => b.X)
                .ToList();

            if (textBlocks.Count == 0) return;

            // Tìm các khoảng trống (X-gutters) rộng >= 6pt không có bất kỳ ký tự nào đi qua
            var intervals = textBlocks.Select(b => (Start: b.X, End: b.X + b.Width)).OrderBy(x => x.Start).ToList();
            var merged = new List<(double Start, double End)>();
            foreach (var iv in intervals)
            {
                if (merged.Count == 0 || iv.Start > merged[^1].End + 1.0)
                    merged.Add(iv);
                else
                    merged[^1] = (merged[^1].Start, Math.Max(merged[^1].End, iv.End));
            }

            var gutters = new List<(double Start, double End, double Mid)>();
            for (int i = 0; i < merged.Count - 1; i++)
            {
                double gap = merged[i + 1].Start - merged[i].End;
                if (gap >= 5.0)
                {
                    gutters.Add((merged[i].End, merged[i + 1].Start, (merged[i].End + merged[i + 1].Start) / 2.0));
                }
            }

            // Ánh xạ các khoảng trống lớn nhất vào ranh giới giữa các cặp cột văn bản liên tiếp
            var textCols = columns.Where(c => c.Role != ParsedColumnRole.DateColumn).ToList();
            for (int i = 0; i < textCols.Count - 1; i++)
            {
                double currentBoundary = textCols[i].RightX;
                // Tìm gutter nằm gần ranh giới ước lượng ban đầu nhất (trong phạm vi +/- 55pt)
                var bestGutter = gutters
                    .Where(g => Math.Abs(g.Mid - currentBoundary) <= 55.0)
                    .OrderByDescending(g => g.End - g.Start)
                    .ThenBy(g => Math.Abs(g.Mid - currentBoundary))
                    .FirstOrDefault();

                if (bestGutter.End > bestGutter.Start)
                {
                    textCols[i].RightX = bestGutter.Mid;
                    textCols[i + 1].LeftX = bestGutter.Mid;
                }
            }
        }

        private static bool LooksLikeContinuationTablePage(PdfPageExtractionResult page, List<ParsedTableColumn> prevColumns)
        {
            var firstDate = prevColumns.FirstOrDefault(c => c.Role == ParsedColumnRole.DateColumn);
            if (firstDate == null) return false;
            return page.TextBlocks.Any(b => MarkerRegex.IsMatch(b.Text.Trim()) && (b.X + b.Width / 2.0) >= firstDate.LeftX);
        }

        private static double DetectTableBottomY(PdfPageExtractionResult page, double bodyStartY)
        {
            var lines = GroupBlocksIntoLines(page.TextBlocks);
            foreach (var line in lines)
            {
                double y = line.Min(b => b.Y);
                if (y <= bodyStartY + 5) continue;

                string text = string.Join(" ", line.Select(b => b.Text)).ToLowerInvariant();
                if (text.StartsWith("công chức trực") ||
                    text.StartsWith("trong ngày nghỉ") ||
                    text.StartsWith("2. thực hiện") ||
                    text.Contains("làm thêm giờ theo quy định") ||
                    text.StartsWith("nơi nhận") ||
                    text.Contains("thông báo để các tổ"))
                {
                    return y - 2.0;
                }
            }

            return page.PageHeight > 0 ? page.PageHeight : 10000;
        }

        private static List<ParsedTableRow> ExtractRowBands(
            PdfPageExtractionResult page,
            List<ParsedTableColumn> columns,
            List<PdfTextBlock> bodyBlocks,
            double bodyStartY,
            double bodyEndY)
        {
            // Ưu tiên 1: Cắt chính xác từng hàng theo đường kẻ ngang thực tế của bảng trong PDF (nếu có)
            var gridLines = page.HorizontalGridLinesY
                .Where(y => y >= bodyStartY - 4.0 && y <= bodyEndY + 4.0)
                .OrderBy(y => y)
                .ToList();

            if (gridLines.Count >= 1 && gridLines[0] - bodyStartY > 8.0)
                gridLines.Insert(0, bodyStartY);
            double pageLimit = page.PageHeight > 0 ? page.PageHeight - 5.0 : 9000.0;
            if (gridLines.Count >= 1 && bodyEndY < pageLimit && bodyEndY - gridLines[^1] > 8.0)
                gridLines.Add(bodyEndY);

            if (gridLines.Count >= 2)
            {
                var gridRows = new List<ParsedTableRow>();
                int rIdx = 1;
                for (int i = 0; i < gridLines.Count - 1; i++)
                {
                    double yTop = gridLines[i];
                    double yBot = gridLines[i + 1];
                    if (yBot - yTop < 6.0) continue;

                    var cellBlocks = bodyBlocks
                        .Where(b =>
                        {
                            double cy = b.Y + b.Height / 2.0;
                            return cy >= yTop - 1.5 && cy < yBot + 1.5;
                        })
                        .ToList();

                    if (cellBlocks.Count == 0) continue;

                    gridRows.Add(new ParsedTableRow
                    {
                        PageNumber = page.PageNumber,
                        RowIndex = rIdx++,
                        TopY = cellBlocks.Min(b => b.Y),
                        BottomY = cellBlocks.Max(b => b.Y + b.Height),
                        Blocks = cellBlocks
                    });
                }

                // Nếu cắt theo đường kẻ thu được dữ liệu hợp lệ (không bỏ sót phần lớn bodyBlocks) thì dùng luôn
                int assignedBlockCount = gridRows.Sum(r => r.Blocks.Count);
                if (gridRows.Count > 0 && assignedBlockCount >= bodyBlocks.Count * 0.75)
                    return gridRows;
            }

            // Fallback (trang scan/OCR không có đường kẻ vector): gom theo dải tọa độ Y
            int pageNumber = page.PageNumber;
            var ttCol = columns.FirstOrDefault(c => c.Role == ParsedColumnRole.TT);
            var nameCol = columns.FirstOrDefault(c => c.Role == ParsedColumnRole.FullName);
            var firstDateCol = columns.FirstOrDefault(c => c.Role == ParsedColumnRole.DateColumn);

            // Tách các block TT ra khỏi bước gom dải hàng để ô gộp TT không làm dính nhiều dòng cán bộ với nhau
            var nonTtBlocks = bodyBlocks
                .Where(b => ttCol == null || (b.X + b.Width / 2.0) >= ttCol.RightX)
                .OrderBy(b => b.Y)
                .ToList();

            if (nonTtBlocks.Count == 0)
                return new List<ParsedTableRow>();

            var ttBlocks = ttCol == null
                ? new List<PdfTextBlock>()
                : bodyBlocks.Where(b => (b.X + b.Width / 2.0) < ttCol.RightX).ToList();

            // Tính chiều cao chữ trung vị để xác định ngưỡng khoảng cách giữa các hàng
            var heights = nonTtBlocks.Select(b => b.Height).Where(h => h > 2.0).OrderBy(h => h).ToList();
            double medianH = heights.Count > 0 ? heights[heights.Count / 2] : 8.0;
            double interRowGapThreshold = Math.Clamp(medianH * 1.15, 8.0, 13.5);

            var visualLines = GroupBlocksIntoLines(nonTtBlocks);
            var bands = new List<(double TopY, double BottomY, bool HasName, bool HasMarker, List<PdfTextBlock> Blocks)>();
            var usedTtBlocks = new HashSet<PdfTextBlock>();

            foreach (var line in visualLines)
            {
                double lineTop = line.Min(b => b.Y);
                double lineBottom = line.Max(b => b.Y + b.Height);
                double lineCenterY = (lineTop + lineBottom) / 2.0;

                bool lineHasName = nameCol != null && line.Any(b =>
                {
                    double cx = b.X + b.Width / 2.0;
                    return cx >= nameCol.LeftX && cx < nameCol.RightX;
                });

                bool lineHasMarker = firstDateCol != null && line.Any(b =>
                {
                    double cx = b.X + b.Width / 2.0;
                    return cx >= firstDateCol.LeftX && MarkerRegex.IsMatch(b.Text.Trim());
                });

                var alignedTt = ttBlocks.FirstOrDefault(tb =>
                    !usedTtBlocks.Contains(tb) &&
                    Math.Abs((tb.Y + tb.Height / 2.0) - lineCenterY) <= Math.Max(6.0, medianH * 0.8));

                if (bands.Count == 0)
                {
                    if (alignedTt != null) usedTtBlocks.Add(alignedTt);
                    bands.Add((lineTop, lineBottom, lineHasName, lineHasMarker, new List<PdfTextBlock>(line)));
                    continue;
                }

                var last = bands[^1];
                double verticalGap = lineTop - last.BottomY;

                bool startsNewPersonRow =
                    (last.HasName && lineHasName && alignedTt != null) ||
                    (last.HasName && last.HasMarker && lineHasName && lineHasMarker);

                if (verticalGap > interRowGapThreshold || startsNewPersonRow)
                {
                    if (alignedTt != null) usedTtBlocks.Add(alignedTt);
                    bands.Add((lineTop, lineBottom, lineHasName, lineHasMarker, new List<PdfTextBlock>(line)));
                }
                else
                {
                    last.Blocks.AddRange(line);
                    bands[^1] = (
                        Math.Min(last.TopY, lineTop),
                        Math.Max(last.BottomY, lineBottom),
                        last.HasName || lineHasName,
                        last.HasMarker || lineHasMarker,
                        last.Blocks);
                }
            }

            var rows = new List<ParsedTableRow>();
            int rowIdx = 1;
            foreach (var band in bands)
            {
                var rowBlocks = new List<PdfTextBlock>(band.Blocks);
                foreach (var tb in ttBlocks)
                {
                    double tcY = tb.Y + tb.Height / 2.0;
                    if (tcY >= band.TopY - 6.0 && tcY <= band.BottomY + 6.0)
                        rowBlocks.Add(tb);
                }

                rows.Add(new ParsedTableRow
                {
                    PageNumber = pageNumber,
                    RowIndex = rowIdx++,
                    TopY = band.TopY,
                    BottomY = band.BottomY,
                    Blocks = rowBlocks
                });
            }

            return rows;
        }

        private static bool IsContinuationRow(ParsedTableRow row, List<ParsedTableColumn> columns)
        {
            var nameCol = columns.FirstOrDefault(c => c.Role == ParsedColumnRole.FullName);
            if (nameCol == null) return false;

            bool hasName = row.Blocks.Any(b =>
            {
                double cx = b.X + b.Width / 2.0;
                return cx >= nameCol.LeftX && cx < nameCol.RightX;
            });

            return !hasName;
        }

        private static List<List<PdfTextBlock>> GroupBlocksIntoLines(List<PdfTextBlock> blocks)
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
