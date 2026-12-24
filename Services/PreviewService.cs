using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Net.Http;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;

namespace LabelPrinterApp.Services
{
    public static class PreviewService
    {
        private static readonly HttpClient SharedClient = CreateHttpClient();

        private static HttpClient CreateHttpClient()
        {
            var client = new HttpClient { Timeout = TimeSpan.FromSeconds(15) };
            client.DefaultRequestHeaders.Add("User-Agent", "LabelPrinterApp/1.0");
            client.DefaultRequestHeaders.Accept.Add(new System.Net.Http.Headers.MediaTypeWithQualityHeaderValue("image/png"));
            return client;
        }

        public static async Task<Image?> RenderZplToImageAsync(string zpl, double widthInches, double heightInches, int dpmm)
        {
            try
            {
                if (!zpl.StartsWith("^XA")) zpl = "^XA\n" + zpl;
                if (!zpl.EndsWith("^XZ")) zpl += "\n^XZ";

                int effectiveDpmm = dpmm > 0 ? dpmm : 8;
                var url = $"http://api.labelary.com/v1/printers/{effectiveDpmm}dpmm/labels/{widthInches:F2}x{heightInches:F2}/0/";

                using var content = new StringContent(zpl, Encoding.UTF8, "application/x-www-form-urlencoded");
                var resp = await SharedClient.PostAsync(url, content);

                if (!resp.IsSuccessStatusCode)
                {
                    var errorContent = await resp.Content.ReadAsStringAsync();
                    System.Diagnostics.Debug.WriteLine($"Labelary API Error: {resp.StatusCode} - {errorContent}");
                    return null;
                }

                var bytes = await resp.Content.ReadAsByteArrayAsync();
                if (bytes.Length == 0) return null;

                using var ms = new MemoryStream(bytes);
                using var raw = new Bitmap(ms);
                return CropBlankMargins(raw, 18);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Preview service error: {ex.Message}");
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
