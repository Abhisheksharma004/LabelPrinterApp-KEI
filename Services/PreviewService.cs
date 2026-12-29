using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using BinaryKits.Zpl.Viewer;
using BinaryKits.Zpl.Viewer.ElementDrawers;
using SkiaSharp;

namespace LabelPrinterApp.Services
{
    public static class PreviewService
    {
        private static readonly HttpClient SharedClient = CreateHttpClient();

        private static HttpClient CreateHttpClient()
        {
            var client = new HttpClient { Timeout = TimeSpan.FromSeconds(5) };
            client.DefaultRequestHeaders.Add("User-Agent", "LabelPrinterApp/1.0");
            client.DefaultRequestHeaders.Accept.Add(new System.Net.Http.Headers.MediaTypeWithQualityHeaderValue("image/png"));
            return client;
        }

        public static string PrepareZplForRendering(string zpl)
        {
            string clean = (zpl ?? string.Empty).TrimStart('\uFEFF').Trim();
            if (string.IsNullOrEmpty(clean))
                return string.Empty;

            // ZebraDesigner PRNs often start with a reset "^XZ" before "^XA";
            // strip that leading "^XZ" so offline analyzers do not create a blank page first.
            int xaIdx = clean.IndexOf("^XA", StringComparison.OrdinalIgnoreCase);
            if (xaIdx > 0)
            {
                string prefix = clean.Substring(0, xaIdx).Trim();
                if (prefix.Equals("^XZ", StringComparison.OrdinalIgnoreCase))
                    clean = clean.Substring(xaIdx);
            }

            if (!clean.StartsWith("^XA", StringComparison.OrdinalIgnoreCase))
                clean = "^XA\n" + clean;
            if (!clean.EndsWith("^XZ", StringComparison.OrdinalIgnoreCase))
                clean += "\n^XZ";

            return clean;
        }

        public static (double widthInches, double heightInches) GetEffectiveZplDimensions(string prn, double defaultW, double defaultH, int dpmm)
        {
            double dotsPerInch = dpmm > 0 ? dpmm * 25.4 : 203.2;
            double w = defaultW > 0 ? defaultW : 4.0;
            double h = defaultH > 0 ? defaultH : 3.0;

            if (!string.IsNullOrWhiteSpace(prn))
            {
                foreach (var rawLine in prn.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    var line = rawLine.Trim();
                    if (line.StartsWith("^PW", StringComparison.OrdinalIgnoreCase) && int.TryParse(line.Substring(3), out int pwDots) && pwDots > 0)
                    {
                        w = Math.Max(w, Math.Ceiling((pwDots / dotsPerInch) * 10.0) / 10.0);
                    }
                    else if (line.StartsWith("^LL", StringComparison.OrdinalIgnoreCase) && int.TryParse(line.Substring(3), out int llDots) && llDots > 0)
                    {
                        h = Math.Max(h, Math.Ceiling((llDots / dotsPerInch) * 10.0) / 10.0);
                    }
                }
            }

            return (w, h);
        }

        public static Bitmap? RenderZplToImageOffline(string zpl, double widthInches, double heightInches, int dpmm, bool cropMargins = true)
        {
            try
            {
                string prepared = PrepareZplForRendering(zpl);
                if (string.IsNullOrWhiteSpace(prepared))
                    return null;

                int effectiveDpmm = dpmm > 0 ? dpmm : 8;
                var (effW, effH) = GetEffectiveZplDimensions(prepared, widthInches, heightInches, effectiveDpmm);
                double widthMm = effW * 25.4;
                double heightMm = effH * 25.4;

                IPrinterStorage printerStorage = new PrinterStorage();
                var analyzer = new ZplAnalyzer(printerStorage);
                var analyzeInfo = analyzer.Analyze(prepared);

                var labelInfo = analyzeInfo?.LabelInfos?.FirstOrDefault(l => l.ZplElements != null && l.ZplElements.Length > 0)
                    ?? analyzeInfo?.LabelInfos?.FirstOrDefault();

                if (labelInfo == null || labelInfo.ZplElements == null || labelInfo.ZplElements.Length == 0)
                    return null;

                var drawerOptions = new DrawerOptions
                {
                    RenderFormat = SKEncodedImageFormat.Png,
                    RenderQuality = 100,
                    OpaqueBackground = true,
                    Antialias = true
                };

                var drawer = new ZplElementDrawer(printerStorage, drawerOptions);
                byte[] imageBytes = drawer.Draw(labelInfo.ZplElements, widthMm, heightMm, effectiveDpmm);
                if (imageBytes == null || imageBytes.Length == 0)
                    return null;

                using var ms = new MemoryStream(imageBytes);
                using var raw = new Bitmap(ms);

                float dpi = effectiveDpmm * 25.4f;
                if (cropMargins)
                {
                    var cropped = CropBlankMargins(raw, 18);
                    cropped.SetResolution(dpi, dpi);
                    return cropped;
                }

                var fullBitmap = new Bitmap(raw.Width, raw.Height, PixelFormat.Format32bppArgb);
                fullBitmap.SetResolution(dpi, dpi);
                using (var g = Graphics.FromImage(fullBitmap))
                {
                    g.Clear(Color.White);
                    g.DrawImage(raw, 0, 0, raw.Width, raw.Height);
                }
                return fullBitmap;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Offline ZPL render error: {ex.Message}");
                return null;
            }
        }

        public static async Task<Image?> RenderZplToImageAsync(string zpl, double widthInches, double heightInches, int dpmm)
        {
            try
            {
                string prepared = PrepareZplForRendering(zpl);
                if (string.IsNullOrWhiteSpace(prepared))
                    return null;

                int effectiveDpmm = dpmm > 0 ? dpmm : 8;
                var url = $"http://api.labelary.com/v1/printers/{effectiveDpmm}dpmm/labels/{widthInches:F2}x{heightInches:F2}/0/";

                using var content = new StringContent(prepared, Encoding.UTF8, "application/x-www-form-urlencoded");
                var resp = await SharedClient.PostAsync(url, content);

                if (resp.IsSuccessStatusCode)
                {
                    var bytes = await resp.Content.ReadAsByteArrayAsync();
                    if (bytes.Length > 0)
                    {
                        using var ms = new MemoryStream(bytes);
                        using var raw = new Bitmap(ms);
                        return CropBlankMargins(raw, 18);
                    }
                }
                else
                {
                    var errorContent = await resp.Content.ReadAsStringAsync();
                    System.Diagnostics.Debug.WriteLine($"Labelary API Error: {resp.StatusCode} - {errorContent}");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Preview service error: {ex.Message}");
            }

            // Offline fallback so preview still renders without internet access
            return RenderZplToImageOffline(zpl, widthInches, heightInches, dpmm, cropMargins: true);
        }

        public static Bitmap? RenderZplForPrinting(string zpl, double widthInches, double heightInches, int dpmm)
        {
            var offline = RenderZplToImageOffline(zpl, widthInches, heightInches, dpmm, cropMargins: false);
            if (offline != null)
                return offline;

            try
            {
                string prepared = PrepareZplForRendering(zpl);
                int effectiveDpmm = dpmm > 0 ? dpmm : 8;
                var (effW, effH) = GetEffectiveZplDimensions(prepared, widthInches, heightInches, effectiveDpmm);
                var url = $"http://api.labelary.com/v1/printers/{effectiveDpmm}dpmm/labels/{effW:F2}x{effH:F2}/0/";

                using var content = new StringContent(prepared, Encoding.UTF8, "application/x-www-form-urlencoded");
                using var resp = SharedClient.PostAsync(url, content).GetAwaiter().GetResult();
                if (!resp.IsSuccessStatusCode)
                    return null;

                var bytes = resp.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
                if (bytes.Length == 0)
                    return null;

                using var ms = new MemoryStream(bytes);
                using var raw = new Bitmap(ms);
                var bmp = new Bitmap(raw.Width, raw.Height, PixelFormat.Format32bppArgb);
                bmp.SetResolution(effectiveDpmm * 25.4f, effectiveDpmm * 25.4f);
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.White);
                    g.DrawImage(raw, 0, 0, raw.Width, raw.Height);
                }
                return bmp;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// Crops excess empty white space around the rendered label content while preserving clean uniform padding.
        /// </summary>
        public static Bitmap CropBlankMargins(Bitmap source, int padding = 18)
        {
            using var argb = source.PixelFormat == PixelFormat.Format32bppArgb
                ? new Bitmap(source)
                : source.Clone(new Rectangle(0, 0, source.Width, source.Height), PixelFormat.Format32bppArgb);

            var rect = new Rectangle(0, 0, argb.Width, argb.Height);
            var data = argb.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            int stride = Math.Abs(data.Stride);
            byte[] pixels = new byte[stride * argb.Height];
            Marshal.Copy(data.Scan0, pixels, 0, pixels.Length);
            argb.UnlockBits(data);

            int minX = argb.Width;
            int minY = argb.Height;
            int maxX = -1;
            int maxY = -1;

            for (int y = 0; y < argb.Height; y++)
            {
                int rowOffset = y * stride;
                for (int x = 0; x < argb.Width; x++)
                {
                    int idx = rowOffset + (x * 4);
                    byte b = pixels[idx];
                    byte g = pixels[idx + 1];
                    byte r = pixels[idx + 2];
                    byte a = pixels[idx + 3];

                    if (a > 10 && (r < 245 || g < 245 || b < 245))
                    {
                        if (x < minX) minX = x;
                        if (x > maxX) maxX = x;
                        if (y < minY) minY = y;
                        if (y > maxY) maxY = y;
                    }
                }
            }

            if (maxX < minX || maxY < minY)
            {
                return new Bitmap(source);
            }

            var contentRect = Rectangle.FromLTRB(minX, minY, maxX + 1, maxY + 1);
            var cropped = new Bitmap(contentRect.Width + padding * 2, contentRect.Height + padding * 2);
            cropped.SetResolution(source.HorizontalResolution, source.VerticalResolution);

            using (var g = Graphics.FromImage(cropped))
            {
                g.Clear(Color.White);
                g.DrawImage(source,
                    new Rectangle(padding, padding, contentRect.Width, contentRect.Height),
                    contentRect,
                    GraphicsUnit.Pixel);
            }

            return cropped;
        }
    }
}
