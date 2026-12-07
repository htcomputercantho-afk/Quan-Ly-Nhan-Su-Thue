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
                                    WithAnnotations = true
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
