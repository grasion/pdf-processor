using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using PdfiumViewer;

namespace PDFProcessor
{
    internal sealed class PdfEditRegion
    {
        internal PdfTextRun Run;
        internal RectangleF Bounds;
        internal PdfTextSpan Span;
    }

    internal static class PdfEditRegions
    {
        /// <summary>
        /// Device box of a Pdfium text rectangle. Pdfium rounds to whole points, so a "." or "," can come back with
        /// zero height; such boxes are widened to one point so the mark is not dropped as empty.
        /// </summary>
        internal static RectangleF DeviceBox(PdfDocument rendered, int page, RectangleF pdfBounds)
        {
            var device = rendered.RectangleFromPdf(page, pdfBounds);
            float left = Math.Min(device.Left, device.Right), right = Math.Max(device.Left, device.Right);
            float top = Math.Min(device.Top, device.Bottom), bottom = Math.Max(device.Top, device.Bottom);
            if (right - left < 1) right = left + 1;
            if (bottom - top < 1) top = bottom - 1;
            return RectangleF.FromLTRB(left, top, right, bottom);
        }

        internal static List<PdfEditRegion> Build(PdfDocument rendered, int page,
            IEnumerable<PdfTextRun> runs)
        {
            var result = new List<PdfEditRegion>();
            // Character ranges already claimed by earlier runs. A short run such as a single spaced heading
            // character must never be matched inside another run's text, or editing that text would erase it.
            var used = new List<(int Start, int End)>();
            int cursor = 0;
            string pageText = null;
            foreach (var run in runs)
            {
                // Pdfium generates its own spaces, so retry with normalised whitespace before giving up.
                PdfMatch match = null;
                foreach (string query in new[] { run.Text, run.Text.Trim(), System.Text.RegularExpressions.Regex.Replace(run.Text.Trim(), @"\s+", " ") }.Distinct())
                {
                    if (query.Length == 0) continue;
                    var free = rendered.Search(query, true, false, page, page).Items
                        .Where(item => !used.Any(span => item.TextSpan.Offset < span.End && span.Start < item.TextSpan.Offset + item.TextSpan.Length))
                        .OrderBy(item => item.TextSpan.Offset).ToList();
                    // Pdfium extracts text in content order, so prefer the first free match after the previous run.
                    match = free.FirstOrDefault(item => item.TextSpan.Offset >= cursor) ?? free.FirstOrDefault();
                    if (match != null) break;
                }
                PdfTextSpan span;
                if (match != null) span = match.TextSpan;
                else
                {
                    // Pdfium's search skips some lone punctuation (".", "·"). Look for the text right after the previous run.
                    pageText ??= rendered.GetPdfText(page) ?? "";
                    string query = run.Text.Trim();
                    int at = cursor;
                    while (at < pageText.Length && at < cursor + 4 && char.IsWhiteSpace(pageText[at])) at++;
                    if (query.Length == 0 || at + query.Length > pageText.Length ||
                        string.CompareOrdinal(pageText, at, query, 0, query.Length) != 0 ||
                        used.Any(item => at < item.End && item.Start < at + query.Length)) continue;
                    span = new PdfTextSpan(page, at, query.Length);
                }
                used.Add((span.Offset, span.Offset + Math.Max(1, span.Length)));
                cursor = span.Offset + span.Length;
                RectangleF bounds = RectangleF.Empty;
                foreach (var rectangle in rendered.GetTextBounds(span))
                {
                    var normalized = DeviceBox(rendered, page, rectangle.Bounds);
                    bounds = bounds.IsEmpty ? normalized : RectangleF.Union(bounds, normalized);
                }
                if (!bounds.IsEmpty) result.Add(new PdfEditRegion { Run = run, Bounds = bounds, Span = span });
            }
            return result;
        }
    }
}
