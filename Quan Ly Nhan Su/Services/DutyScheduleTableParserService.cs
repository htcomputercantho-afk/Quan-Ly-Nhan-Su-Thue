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
            warnings = new List<string>();
            if (extraction == null || extraction.Pages.Count == 0)
                return null;

            ParsedTable? combinedTable = null;
            List<ParsedTableColumn>? lastColumns = null;

            foreach (var page in extraction.Pages.OrderBy(p => p.PageNumber))
            {
                if (!page.IsSuccess || page.TextBlocks.Count == 0)
                    continue;

                var headerInfo = TryDetectTableHeader(page);
                List<ParsedTableColumn> pageColumns;
                double bodyStartY;

                if (headerInfo != null)
                {
                    pageColumns = headerInfo.Value.Columns;
                    bodyStartY = headerInfo.Value.HeaderBottomY;
                    lastColumns = pageColumns;
                }
                else if (combinedTable != null && lastColumns != null && LooksLikeContinuationTablePage(page, lastColumns))
                {
                    // Trang tiếp nối bảng không lặp lại tiêu đề
                    pageColumns = lastColumns;
                    bodyStartY = 0;
                }
                else
                {
                    continue;
                }

                // Lọc các block thuộc phần thân bảng trên trang này
                double bodyEndY = DetectTableBottomY(page, bodyStartY);
                var bodyBlocks = page.TextBlocks
                    .Where(b => b.Y > bodyStartY + 2.0 && b.Y < bodyEndY)
                    .ToList();

                if (bodyBlocks.Count == 0)
                    continue;

                // Tinh chỉnh ranh giới cột văn bản dựa trên khoảng trống thực tế (X-gutter) của dữ liệu
                RefineTextColumnBoundaries(pageColumns, bodyBlocks);

                var pageRows = ExtractRowBands(page.PageNumber, pageColumns, bodyBlocks);
                if (pageRows.Count == 0)
                    continue;

                if (combinedTable == null)
                {
                    combinedTable = new ParsedTable
                    {
                        StartPage = page.PageNumber,
                        EndPage = page.PageNumber,
                        Columns = pageColumns,
                        Rows = pageRows
                    };
                }
                else
                {
                    // Nếu trang mới có tiêu đề cột ngày khác hoàn toàn -> cảnh báo
                    var prevDateHeaders = combinedTable.Columns
                        .Where(c => c.Role == ParsedColumnRole.DateColumn)
                        .Select(c => c.DateHeaderText)
                        .ToList();
                    var curDateHeaders = pageColumns
                        .Where(c => c.Role == ParsedColumnRole.DateColumn)
                        .Select(c => c.DateHeaderText)
                        .ToList();

                    if (curDateHeaders.Count > 0 && prevDateHeaders.Count > 0 &&
                        !prevDateHeaders.SequenceEqual(curDateHeaders))
                    {
                        warnings.Add($"Trang {page.PageNumber} có tiêu đề cột ngày khác với trang {combinedTable.StartPage}; kiểm tra lại khi nối bảng.");
                    }

                    // Kiểm tra dòng đầu tiên của trang mới có phải phần tiếp nối của dòng cuối trang trước không
                    var firstNewRow = pageRows[0];
                    if (IsContinuationRow(firstNewRow, pageColumns) && combinedTable.Rows.Count > 0)
                    {
                        combinedTable.Rows[^1].Blocks.AddRange(firstNewRow.Blocks);
                        pageRows.RemoveAt(0);
                    }

                    int nextIdx = combinedTable.Rows.Count + 1;
                    foreach (var r in pageRows)
                    {
                        r.RowIndex = nextIdx++;
                        combinedTable.Rows.Add(r);
                    }
                    combinedTable.EndPage = page.PageNumber;
                }
            }

            return combinedTable;
        }

        private static (List<ParsedTableColumn> Columns, double HeaderBottomY)? TryDetectTableHeader(PdfPageExtractionResult page)
        {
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

                // Thu thập các dòng tiêu đề liên tiếp (ví dụ: dòng 1 "Ngày trực thứ 7", dòng 2 "TT | Họ và tên | Chức vụ | Nội dung", dòng 3 "03/10 | 10/10...")
                var headerBlocks = new List<PdfTextBlock>(lines[i]);

                // Kiểm tra 1 dòng ngay phía trên (nếu có tiêu đề gộp) và 1-2 dòng ngay phía dưới (chứa cột ngày dd/MM)
                for (int j = i + 1; j < Math.Min(lines.Count, i + 3); j++)
                {
                    double nextY = lines[j].Min(b => b.Y);
                    if (nextY - headerBottomY > 36) break;

                    bool hasDateToken = lines[j].Any(b => DateHeaderRegex.IsMatch(b.Text.Trim()));
                    if (hasDateToken)
                    {
                        headerBlocks.AddRange(lines[j]);
                        headerBottomY = Math.Max(headerBottomY, lines[j].Max(b => b.Y + b.Height));
                    }
                }

                var columns = BuildColumnsFromHeaderBlocks(lines[i], headerBlocks);
                if (columns.Any(c => c.Role == ParsedColumnRole.DateColumn))
                {
                    return (columns, headerBottomY);
                }
            }

            return null;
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
            int pageNumber,
            List<ParsedTableColumn> columns,
            List<PdfTextBlock> bodyBlocks)
        {
            var ttCol = columns.FirstOrDefault(c => c.Role == ParsedColumnRole.TT);

            // Tách các block TT ra khỏi bước gom dải hàng để ô gộp TT không làm dính nhiều dòng cán bộ với nhau
            var nonTtBlocks = bodyBlocks
                .Where(b => ttCol == null || (b.X + b.Width / 2.0) >= ttCol.RightX)
                .OrderBy(b => b.Y)
                .ToList();

            if (nonTtBlocks.Count == 0)
                return new List<ParsedTableRow>();

            // Tính chiều cao chữ trung vị để xác định ngưỡng khoảng cách giữa các hàng
            var heights = nonTtBlocks.Select(b => b.Height).Where(h => h > 2.0).OrderBy(h => h).ToList();
            double medianH = heights.Count > 0 ? heights[heights.Count / 2] : 8.0;
            double interRowGapThreshold = Math.Clamp(medianH * 1.15, 8.5, 14.0);

            var bands = new List<(double TopY, double BottomY, List<PdfTextBlock> Blocks)>();

            foreach (var block in nonTtBlocks)
            {
                double bTop = block.Y;
                double bBottom = block.Y + block.Height;

                if (bands.Count == 0)
                {
                    bands.Add((bTop, bBottom, new List<PdfTextBlock> { block }));
                    continue;
                }

                var last = bands[^1];
                double verticalGap = bTop - last.BottomY;
                if (verticalGap <= interRowGapThreshold)
                {
                    last.Blocks.Add(block);
                    bands[^1] = (Math.Min(last.TopY, bTop), Math.Max(last.BottomY, bBottom), last.Blocks);
                }
                else
                {
                    bands.Add((bTop, bBottom, new List<PdfTextBlock> { block }));
                }
            }

            // Gắn lại các block TT vào dải hàng tương ứng theo tọa độ Y
            var ttBlocks = ttCol == null
                ? new List<PdfTextBlock>()
                : bodyBlocks.Where(b => (b.X + b.Width / 2.0) < ttCol.RightX).ToList();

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
