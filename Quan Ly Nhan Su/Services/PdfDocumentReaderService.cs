using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using PDFtoImage;
using SkiaSharp;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace TaxPersonnelManagement.Services
{
    /// <summary>
    /// Service chuyên trách đọc và trích xuất nội dung PDF (hỗ trợ PDF văn bản trực tiếp và tự động chuyển OCR cho trang scan).
    /// Tách biệt hoàn toàn khỏi giao diện WPF; không làm treo UI và giải phóng tài nguyên theo từng trang.
    /// </summary>
    public static class PdfDocumentReaderService
    {
        /// <summary>
        /// Đọc và trích xuất nội dung từ đường dẫn file PDF (không chỉnh sửa file gốc).
        /// </summary>
        public static async Task<PdfExtractionResult> ExtractFromFileAsync(
            string filePath,
            PdfExtractionOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            options ??= new PdfExtractionOptions();
            string fileName = string.IsNullOrWhiteSpace(filePath) ? string.Empty : Path.GetFileName(filePath);

            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                return FailedResult(fileName, "Không tìm thấy tệp PDF.");
            }

            if (!string.Equals(Path.GetExtension(filePath), ".pdf", StringComparison.OrdinalIgnoreCase))
            {
                return FailedResult(fileName, "Định dạng tệp không hợp lệ. Chỉ chấp nhận tệp .pdf.");
            }

            try
            {
                var fileInfo = new FileInfo(filePath);
                if (fileInfo.Length == 0)
                    return FailedResult(fileName, "Tệp PDF rỗng (0 byte).");

                if (fileInfo.Length > options.MaxFileSizeBytes)
                {
                    return FailedResult(fileName,
                        $"Dung lượng tệp PDF ({fileInfo.Length / (1024.0 * 1024.0):0.1} MB) vượt quá giới hạn cho phép ({options.MaxFileSizeBytes / (1024.0 * 1024.0):0.0} MB).");
                }

                byte[] bytes;
                using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    bytes = new byte[fs.Length];
                    int readTotal = 0;
                    while (readTotal < bytes.Length)
                    {
                        int read = await fs.ReadAsync(bytes.AsMemory(readTotal, bytes.Length - readTotal), cancellationToken)
                                           .ConfigureAwait(false);
                        if (read == 0) break;
                        readTotal += read;
                    }
                }

                return await ExtractFromBytesAsync(bytes, fileName, options, cancellationToken).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                return FailedResult(fileName, $"Không thể đọc tệp PDF: {ex.Message}");
            }
        }

        /// <summary>
        /// Đọc và trích xuất nội dung từ mảng byte của file PDF.
        /// </summary>
        public static Task<PdfExtractionResult> ExtractFromBytesAsync(
            byte[] pdfBytes,
            string fileName = "document.pdf",
            PdfExtractionOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            options ??= new PdfExtractionOptions();
            return Task.Run(() => ExtractInternal(pdfBytes, fileName, options, cancellationToken), cancellationToken);
        }

        private static PdfExtractionResult ExtractInternal(
            byte[]? pdfBytes,
            string fileName,
            PdfExtractionOptions options,
            CancellationToken cancellationToken)
        {
            if (pdfBytes == null || pdfBytes.Length == 0)
                return FailedResult(fileName, "Dữ liệu PDF rỗng.");

            if (pdfBytes.Length > options.MaxFileSizeBytes)
            {
                return FailedResult(fileName,
                    $"Dung lượng PDF vượt quá giới hạn tối đa ({options.MaxFileSizeBytes / (1024.0 * 1024.0):0.0} MB).");
            }

            if (!HasPdfHeader(pdfBytes))
                return FailedResult(fileName, "Tệp không đúng định dạng PDF hợp lệ (thiếu header %PDF-).");

            var result = new PdfExtractionResult
            {
                FileName = fileName
            };

            PdfOcrService? ocrService = null;

            try
            {
                using var ms = new MemoryStream(pdfBytes, writable: false);
                using var document = PdfDocument.Open(ms);

                int pageCount = document.NumberOfPages;
                if (pageCount <= 0)
                    return FailedResult(fileName, "Tài liệu PDF không có trang nào.");

                if (pageCount > options.MaxPageCount)
                {
                    return FailedResult(fileName,
                        $"Tài liệu có {pageCount} trang, vượt quá giới hạn tối đa {options.MaxPageCount} trang.");
                }

                result.TotalPages = pageCount;

                for (int pageNumber = 1; pageNumber <= pageCount; pageNumber++)
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    var pageResult = new PdfPageExtractionResult
                    {
                        PageNumber = pageNumber
                    };

                    try
                    {
                        Page page = document.GetPage(pageNumber);
                        pageResult.PageWidth = page.Width;
                        pageResult.PageHeight = page.Height;

                        // Bước 1: Thử trích xuất văn bản trực tiếp kèm tọa độ
                        var (directText, directBlocks) = ExtractDirectTextWithLayout(page, pageNumber);
                        bool hasImages = false;
                        try { hasImages = page.GetImages().Any(); } catch { }

                        // Bước 2: Đánh giá chất lượng trích xuất để phát hiện trang scan / lỗi font
                        bool needsOcr = ShouldFallbackToOcr(directText, hasImages, options);
                        pageResult.IsScanDetected = needsOcr;

                        if (!needsOcr)
                        {
                            pageResult.ExtractedText = directText;
                            pageResult.TextBlocks = directBlocks;
                            pageResult.HorizontalGridLinesY = ExtractHorizontalGridLines(page);
                            pageResult.Method = PdfReadMethod.DirectText;
                            pageResult.IsSuccess = true;
                            result.DirectTextPageCount++;
                        }
                        else if (options.EnableOcrFallback)
                        {
                            // Bước 3: Render riêng trang hiện tại sang ảnh & OCR (giải phóng ngay Bitmap sau mỗi trang)
                            ocrService ??= new PdfOcrService(
                                options.ResolveTessDataPath(),
                                options.OcrLanguage,
                                options.EnableImagePreprocessing);

                            try
                            {
                                var renderOpts = new RenderOptions
                                {
                                    Dpi = options.OcrDpi,
                                    WithAnnotations = true,
                                    WithFormFill = true
                                };

                                using SKBitmap bitmap = Conversion.ToImage(pdfBytes, pageNumber - 1, password: null, options: renderOpts);
                                pageResult.PageWidth = bitmap.Width;
                                pageResult.PageHeight = bitmap.Height;

                                var (ocrText, ocrBlocks) = ocrService.RecognizeBitmap(bitmap, pageNumber, cancellationToken);
                                pageResult.ExtractedText = ocrText;
                                pageResult.TextBlocks = ocrBlocks;
                                pageResult.Method = PdfReadMethod.OCR;

                                if (!string.IsNullOrWhiteSpace(ocrText))
                                {
                                    pageResult.IsSuccess = true;
                                    result.OcrPageCount++;
                                }
                                else
                                {
                                    pageResult.IsSuccess = false;
                                    pageResult.ErrorMessage = "OCR không nhận diện được văn bản trên trang này.";
                                    result.FailedPageCount++;
                                }
                            }
                            catch (OperationCanceledException)
                            {
                                throw;
                            }
                            catch (Exception ocrEx)
                            {
                                pageResult.Method = PdfReadMethod.OCR;
                                pageResult.IsSuccess = false;
                                pageResult.ErrorMessage = $"Lỗi OCR trang {pageNumber}: {ocrEx.Message}";
                                result.FailedPageCount++;
                            }
                        }
                        else
                        {
                            // OCR bị tắt nhưng trang không đạt chất lượng text
                            pageResult.ExtractedText = directText;
                            pageResult.TextBlocks = directBlocks;
                            pageResult.Method = PdfReadMethod.DirectText;
                            pageResult.IsSuccess = !string.IsNullOrWhiteSpace(directText);
                            if (pageResult.IsSuccess) result.DirectTextPageCount++;
                            else
                            {
                                pageResult.ErrorMessage = "Trang không có văn bản đọc được và OCR đang tắt.";
                                result.FailedPageCount++;
                            }
                        }
                    }
                    catch (OperationCanceledException)
                    {
                        throw;
                    }
                    catch (Exception pageEx)
                    {
                        pageResult.IsSuccess = false;
                        pageResult.Method = PdfReadMethod.None;
                        pageResult.ErrorMessage = $"Lỗi đọc trang {pageNumber}: {pageEx.Message}";
                        result.FailedPageCount++;
                    }

                    result.Pages.Add(pageResult);
                }

                if (result.FailedPageCount == 0)
                    result.Status = PdfExtractionStatus.Success;
                else if (result.DirectTextPageCount + result.OcrPageCount > 0)
                    result.Status = PdfExtractionStatus.PartialSuccess;
                else
                    result.Status = PdfExtractionStatus.Failed;

                return result;
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                return FailedResult(fileName, $"Tệp PDF bị hỏng hoặc không thể giải mã: {ex.Message}");
            }
            finally
            {
                ocrService?.Dispose();
            }
        }

        private static List<double> ExtractHorizontalGridLines(Page page)
        {
            var segments = new List<(double Y, double X1, double X2)>();
            try
            {
                double minSegLen = 15.0;
                double pageHeight = page.Height;

                foreach (var path in page.Paths)
                {
                    var bb = path.GetBoundingRectangle();
                    if (bb.HasValue && bb.Value.Width >= minSegLen && bb.Value.Height <= 3.0)
                    {
                        double centerY = pageHeight - (bb.Value.Bottom + bb.Value.Height / 2.0);
                        segments.Add((centerY, bb.Value.Left, bb.Value.Right));
                    }

                    foreach (var subpath in path)
                    {
                        foreach (var cmd in subpath.Commands)
                        {
                            if (cmd is UglyToad.PdfPig.Core.PdfSubpath.Line lineCmd)
                            {
                                double dx = Math.Abs(lineCmd.From.X - lineCmd.To.X);
                                if (Math.Abs(lineCmd.From.Y - lineCmd.To.Y) <= 1.5 && dx >= minSegLen)
                                {
                                    double y = pageHeight - ((lineCmd.From.Y + lineCmd.To.Y) / 2.0);
                                    double x1 = Math.Min(lineCmd.From.X, lineCmd.To.X);
                                    double x2 = Math.Max(lineCmd.From.X, lineCmd.To.X);
                                    segments.Add((y, x1, x2));
                                }
                            }
                        }
                    }
                }
            }
            catch { }

            if (segments.Count == 0)
                return new List<double>();

            // Gom các đoạn kẻ ngang từng ô có cùng tọa độ Y (sai số <= 2.0pt) và kiểm tra tổng chiều ngang phủ >= 25% trang
            segments.Sort((a, b) => a.Y.CompareTo(b.Y));
            double minTotalSpan = page.Width * 0.25;
            var result = new List<double>();

            int i = 0;
            while (i < segments.Count)
            {
                double baseY = segments[i].Y;
                var intervals = new List<(double X1, double X2)> { (segments[i].X1, segments[i].X2) };
                int j = i + 1;
                while (j < segments.Count && segments[j].Y - baseY <= 2.0)
                {
                    intervals.Add((segments[j].X1, segments[j].X2));
                    j++;
                }

                // Tính tổng độ dài hợp nhất các đoạn ngang trên cùng hàng Y
                intervals.Sort((a, b) => a.X1.CompareTo(b.X1));
                double coveredWidth = 0;
                double curStart = intervals[0].X1;
                double curEnd = intervals[0].X2;
                for (int k = 1; k < intervals.Count; k++)
                {
                    if (intervals[k].X1 <= curEnd + 4.0)
                    {
                        curEnd = Math.Max(curEnd, intervals[k].X2);
                    }
                    else
                    {
                        coveredWidth += (curEnd - curStart);
                        curStart = intervals[k].X1;
                        curEnd = intervals[k].X2;
                    }
                }
                coveredWidth += (curEnd - curStart);

                if (coveredWidth >= minTotalSpan)
                {
                    double avgY = segments.Skip(i).Take(j - i).Average(s => s.Y);
                    if (result.Count == 0 || avgY - result[^1] > 2.5)
                        result.Add(avgY);
                }

                i = j;
            }

            return result;
        }

        /// <summary>
        /// Trích xuất văn bản theo thứ tự đọc từ trên xuống dưới, trái sang phải, giữ nguyên mọi ký tự/dấu câu và tọa độ Top-Down.
        /// </summary>
        private static (string Text, List<PdfTextBlock> Blocks) ExtractDirectTextWithLayout(Page page, int pageNumber)
        {
            var words = page.GetWords().ToList();
            if (words.Count == 0)
                return (string.Empty, new List<PdfTextBlock>());

            double pageHeight = page.Height;

            // Chuẩn hóa tọa độ sang Top-Down (Y = 0 ở mép trên)
            var rawItems = words
                .Where(w => !string.IsNullOrWhiteSpace(w.Text))
                .Select(w =>
                {
                    var bb = w.BoundingBox;
                    double topY = pageHeight - bb.Top;
                    return new
                    {
                        Word = w.Text,
                        X = bb.Left,
                        Y = topY,
                        Width = bb.Width,
                        Height = bb.Height,
                        CenterY = topY + (bb.Height / 2.0)
                    };
                })
                .OrderBy(x => x.CenterY)
                .ThenBy(x => x.X)
                .ToList();

            // Gom các từ vào cùng dòng dựa trên ngưỡng gần nhau theo trục Y
            var lines = new List<List<PdfTextBlock>>();
            double currentLineY = double.MinValue;
            double currentLineTol = 5.0;

            foreach (var item in rawItems)
            {
                if (lines.Count == 0 || Math.Abs(item.CenterY - currentLineY) > currentLineTol)
                {
                    lines.Add(new List<PdfTextBlock>());
                    currentLineY = item.CenterY;
                    currentLineTol = Math.Max(4.0, item.Height * 0.55);
                }

                lines[^1].Add(new PdfTextBlock
                {
                    PageNumber = pageNumber,
                    LineIndex = lines.Count,
                    Text = item.Word,
                    X = item.X,
                    Y = item.Y,
                    Width = item.Width,
                    Height = item.Height,
                    Confidence = 100f
                });
            }

            var sb = new StringBuilder();
            var allBlocks = new List<PdfTextBlock>(rawItems.Count);

            foreach (var line in lines)
            {
                var orderedLine = line.OrderBy(b => b.X).ToList();
                allBlocks.AddRange(orderedLine);

                if (sb.Length > 0) sb.AppendLine();
                sb.Append(string.Join(" ", orderedLine.Select(b => b.Text)));
            }

            return (sb.ToString(), allBlocks);
        }

        /// <summary>
        /// Đánh giá chất lượng văn bản trích xuất trực tiếp để quyết định có cần OCR hay không.
        /// </summary>
        private static bool ShouldFallbackToOcr(string extractedText, bool pageHasImages, PdfExtractionOptions options)
        {
            if (string.IsNullOrWhiteSpace(extractedText))
                return true;

            int nonWhitespace = 0;
            int readableChars = 0;
            int replacementOrControl = 0;

            foreach (char ch in extractedText)
            {
                if (char.IsWhiteSpace(ch)) continue;
                nonWhitespace++;

                if (ch == '\uFFFD' || char.IsControl(ch))
                {
                    replacementOrControl++;
                    continue;
                }

                var cat = CharUnicodeInfo.GetUnicodeCategory(ch);
                bool isReadable = char.IsLetterOrDigit(ch) ||
                                  cat == UnicodeCategory.OtherPunctuation ||
                                  cat == UnicodeCategory.DashPunctuation ||
                                  cat == UnicodeCategory.OpenPunctuation ||
                                  cat == UnicodeCategory.ClosePunctuation ||
                                  cat == UnicodeCategory.MathSymbol ||
                                  ch == '/' || ch == ':' || ch == '.' || ch == ',' || ch == '-' || ch == '+';
                if (isReadable)
                    readableChars++;
            }

            if (nonWhitespace < options.MinValidCharsPerPage)
            {
                // Nếu trang có ảnh hoặc gần như không có text -> cần OCR
                if (pageHasImages || nonWhitespace < 8)
                    return true;
            }

            if (nonWhitespace > 0)
            {
                double readableRatio = (double)readableChars / nonWhitespace;
                double garbageRatio = (double)replacementOrControl / nonWhitespace;
                if (readableRatio < options.MinReadableCharRatio || garbageRatio > 0.10)
                    return true;
            }

            return false;
        }

        /// <summary>
        /// OCR riêng vùng số công văn ở góc trên trái trang 1 ở độ phân giải cao (400 DPI),
        /// ưu tiên cắt đúng khoảng giữa "Số:" và "/TB-..." để tránh nhiễu từ dòng tiêu đề phía trên.
        /// </summary>
        internal static string? TryExtractHeaderDocumentNumberWithOcr(
            byte[] pdfBytes,
            string? existingSuffix = null,
            PdfPageExtractionResult? page1 = null,
            CancellationToken cancellationToken = default)
        {
            if (pdfBytes == null || pdfBytes.Length < 8 || !HasPdfHeader(pdfBytes))
                return null;

            try
            {
                cancellationToken.ThrowIfCancellationRequested();
                var renderOpts = new RenderOptions
                {
                    Dpi = 400,
                    WithAnnotations = true,
                    WithFormFill = true
                };
                using SKBitmap fullPage = Conversion.ToImage(pdfBytes, 0, password: null, options: renderOpts);

                // 1. Nếu có tọa độ text block của "Số:" và "/..." trên trang 1 -> cắt chính xác khoảng trống chứa số
                if (page1 != null && page1.PageWidth > 0 && page1.PageHeight > 0 && page1.TextBlocks.Count > 0)
                {
                    double midX = page1.PageWidth * 0.55;
                    var headerBlocks = page1.TextBlocks.Where(b => b.X < midX && b.Y < 220).ToList();
                    var slashBlock = headerBlocks.FirstOrDefault(b => b.Text.Contains('/') && !b.Text.Contains("http", StringComparison.OrdinalIgnoreCase));
                    var soBlock = headerBlocks.FirstOrDefault(b =>
                        b.Text.StartsWith("Số", StringComparison.OrdinalIgnoreCase) ||
                        b.Text.Equals("So:", StringComparison.OrdinalIgnoreCase) ||
                        b.Text.Equals("Số:", StringComparison.OrdinalIgnoreCase));

                    double scaleX = fullPage.Width / page1.PageWidth;
                    double scaleY = fullPage.Height / page1.PageHeight;

                    if (soBlock != null && slashBlock != null && slashBlock.X > soBlock.X + soBlock.Width)
                    {
                        double minY = Math.Min(soBlock.Y, slashBlock.Y) - 3;
                        double maxY = Math.Max(soBlock.Y + soBlock.Height, slashBlock.Y + slashBlock.Height) + 5;
                        double gapStartX = soBlock.X + soBlock.Width + 1;
                        double gapEndX = slashBlock.X - 1;

                        if (gapEndX > gapStartX + 4)
                        {
                            int rx = Math.Max(0, (int)(gapStartX * scaleX));
                            int ry = Math.Max(0, (int)(minY * scaleY));
                            int rw = Math.Min(fullPage.Width - rx, Math.Max(16, (int)((gapEndX - gapStartX) * scaleX)));
                            int rh = Math.Min(fullPage.Height - ry, Math.Max(16, (int)((maxY - minY) * scaleY)));

                            using var gapBmp = CropBitmap(fullPage, rx, ry, rw, rh, padding: 20);
                            using var engOcr = new PdfOcrService(null, "eng", enablePreprocessing: false);
                            string gapText = engOcr.RecognizeSingleLine(gapBmp, "0123456789", cancellationToken);
                            string digits = System.Text.RegularExpressions.Regex.Replace(gapText ?? string.Empty, @"\D+", "");
                            if (!string.IsNullOrEmpty(digits) && digits.Length <= 6 && !string.IsNullOrWhiteSpace(existingSuffix))
                            {
                                return digits + existingSuffix;
                            }
                        }
                    }

                    // Fallback theo dòng chứa slashBlock / soBlock (tránh dòng "THUẾ CƠ SỞ 1" phía trên)
                    var anchor = slashBlock ?? soBlock;
                    if (anchor != null)
                    {
                        int rx = 0;
                        int ry = Math.Max(0, (int)((anchor.Y - 10) * scaleY));
                        int rw = Math.Min(fullPage.Width, Math.Max(60, (int)(midX * scaleX)));
                        int rh = Math.Min(fullPage.Height - ry, Math.Max(24, (int)((anchor.Height + 20) * scaleY)));

                        using var lineBmp = CropBitmap(fullPage, rx, ry, rw, rh);
                        using var engOcr = new PdfOcrService(null, "eng", enablePreprocessing: false);
                        string lineText = engOcr.RecognizeSingleLine(lineBmp, "0123456789/ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz-So: ", cancellationToken);
                        if (DutyScheduleDocumentParserService.TryExtractDocumentNumberFromText(lineText, out string lineNum) &&
                            !lineNum.StartsWith("/"))
                        {
                            return lineNum;
                        }
                        if (!string.IsNullOrWhiteSpace(existingSuffix) && existingSuffix.StartsWith("/"))
                        {
                            var dm = System.Text.RegularExpressions.Regex.Match(lineText ?? string.Empty, @"(\d{1,5})\s*(?=/)");
                            if (dm.Success)
                                return dm.Groups[1].Value + existingSuffix;
                        }
                    }
                }

                // 2. Fallback chung cho PDF scan toàn trang (không có TextBlocks tọa độ)
                int cropW = Math.Max(100, (int)(fullPage.Width * 0.58));
                int cropH = Math.Max(80, (int)(fullPage.Height * 0.25));
                using var cropped = CropBitmap(fullPage, 0, 0, cropW, cropH);

                using var ocrService = new PdfOcrService(null, "eng", enablePreprocessing: true);
                var (ocrText, _) = ocrService.RecognizeBitmap(cropped, 1, cancellationToken);
                if (string.IsNullOrWhiteSpace(ocrText))
                    return null;

                if (DutyScheduleDocumentParserService.TryExtractDocumentNumberFromText(ocrText, out string fullNum) &&
                    !fullNum.StartsWith("/"))
                {
                    return fullNum;
                }

                if (!string.IsNullOrWhiteSpace(existingSuffix) && existingSuffix.StartsWith("/"))
                {
                    var digitsMatch = System.Text.RegularExpressions.Regex.Match(
                        ocrText,
                        @"(?:So|S6|S[ốo])?\s*:?\s*(\d{1,5})\s*(?=/)",
                        System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                    if (digitsMatch.Success)
                        return digitsMatch.Groups[1].Value + existingSuffix;
                }
            }
            catch (Exception ex)
            {
                App.DebugLog($"TryExtractHeaderDocumentNumberWithOcr error: {ex.Message}");
            }

            return null;
        }

        private static SKBitmap CropBitmap(SKBitmap source, int x, int y, int width, int height, int padding = 0)
        {
            var cropped = new SKBitmap(width + padding * 2, height + padding * 2, SKColorType.Rgba8888, SKAlphaType.Opaque);
            using var canvas = new SKCanvas(cropped);
            using var img = SKImage.FromBitmap(source);
            canvas.Clear(SKColors.White);
            canvas.DrawImage(img, new SKRect(x, y, x + width, y + height), new SKRect(padding, padding, padding + width, padding + height), SKSamplingOptions.Default);
            canvas.Flush();
            return cropped;
        }

        private static bool HasPdfHeader(byte[] bytes)
        {
            // Cho phép khoảng trắng/BOM nhỏ trước "%PDF-"
            int searchLimit = Math.Min(bytes.Length, 1024);
            string head = Encoding.ASCII.GetString(bytes, 0, searchLimit);
            return head.Contains("%PDF-", StringComparison.Ordinal);
        }

        private static PdfExtractionResult FailedResult(string fileName, string error)
        {
            return new PdfExtractionResult
            {
                FileName = fileName,
                Status = PdfExtractionStatus.Failed,
                ErrorMessage = error
            };
        }
    }
}
