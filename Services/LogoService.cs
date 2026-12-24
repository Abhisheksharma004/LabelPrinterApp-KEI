using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace LabelPrinterApp.Services
{
    public static class LogoService
    {
        private static Image? _cachedLogo;
        private static Icon? _cachedIcon;
        
        // Method to clear cache for testing
        public static void ClearCache()
        {
            _cachedLogo?.Dispose();
            _cachedLogo = null;
            _cachedIcon?.Dispose();
            _cachedIcon = null;
        }
        
        public static Image GetLogo()
        {
            if (_cachedLogo != null) return _cachedLogo;

            string[] candidateFileNames = { "viros_logo_main.png", "viros_logo_main.jpg" };

            try
            {
                // First try to load from embedded resources (.png preferred)
                var assembly = Assembly.GetExecutingAssembly();
                foreach (var fileName in candidateFileNames)
                {
                    var resourceName = $"LabelPrinterApp.Resources.{fileName}";
                    using var stream = assembly.GetManifestResourceStream(resourceName);
                    if (stream != null)
                    {
                        _cachedLogo = Image.FromStream(stream);
                        return _cachedLogo;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Embedded resource failed: {ex.Message}");
            }

            try
            {
                // Try to load from file system (.png preferred)
                var exePath = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                foreach (var fileName in candidateFileNames)
                {
                    if (!string.IsNullOrEmpty(exePath))
                    {
                        var logoPath = Path.Combine(exePath, "Resources", fileName);
                        if (File.Exists(logoPath))
                        {
                            _cachedLogo = Image.FromFile(logoPath);
                            return _cachedLogo;
                        }
                    }

                    var altLogoPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "..", "..", "Resources", fileName);
                    if (File.Exists(altLogoPath))
                    {
                        _cachedLogo = Image.FromFile(altLogoPath);
                        return _cachedLogo;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"File system loading failed: {ex.Message}");
            }

            return CreateFallbackLogo();
        }
        
        public static Image GetResizedLogo(int width, int height)
        {
            var originalLogo = GetLogo();
            var resized = new Bitmap(width, height);

            float scale = Math.Min((float)width / originalLogo.Width, (float)height / originalLogo.Height);
            int drawW = Math.Max(1, (int)Math.Round(originalLogo.Width * scale));
            int drawH = Math.Max(1, (int)Math.Round(originalLogo.Height * scale));
            int offsetX = (width - drawW) / 2;
            int offsetY = (height - drawH) / 2;

            using (var graphics = Graphics.FromImage(resized))
            {
                graphics.Clear(Color.Transparent);
                graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
                graphics.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                graphics.DrawImage(originalLogo, offsetX, offsetY, drawW, drawH);
            }

            return resized;
        }
        
        private static Image CreateFallbackLogo()
        {
            var bitmap = new Bitmap(400, 120);
            using (var graphics = Graphics.FromImage(bitmap))
            {
                graphics.Clear(Color.White);
                graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                graphics.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
                
                // Create gradient background similar to the Viros design
                using (var bgBrush = new System.Drawing.Drawing2D.LinearGradientBrush(
                    new Rectangle(0, 0, bitmap.Width, bitmap.Height),
                    Color.FromArgb(240, 248, 255), // Light blue
                    Color.FromArgb(70, 130, 180),  // Steel blue
                    45))
                {
                    graphics.FillRectangle(bgBrush, 0, 0, bitmap.Width, bitmap.Height);
                }
                
                // Draw main company name
                using (var titleFont = new Font("Arial", 24, FontStyle.Bold))
                using (var titleBrush = new SolidBrush(Color.FromArgb(25, 25, 112))) // Navy blue
                {
                    graphics.DrawString("VIROS ENTREPRENEURS", titleFont, titleBrush, 15, 15);
                }
                
                // Draw subtitle
                using (var subtitleFont = new Font("Arial", 12, FontStyle.Regular))
                using (var subtitleBrush = new SolidBrush(Color.FromArgb(25, 25, 112)))
                {
                    graphics.DrawString("IT Solutions Pvt. Ltd.", subtitleFont, subtitleBrush, 15, 50);
                }
                
                // Draw tagline
                using (var taglineFont = new Font("Arial", 10, FontStyle.Italic))
                using (var taglineBrush = new SolidBrush(Color.FromArgb(70, 70, 70)))
                {
                    graphics.DrawString("Deals in AIDC, IT Hardware Software & Solutions", taglineFont, taglineBrush, 15, 75);
                }
                
                // Draw VE logo on the right side
                using (var logoFont = new Font("Arial", 36, FontStyle.Bold))
                using (var logoBrush = new SolidBrush(Color.FromArgb(0, 150, 136))) // Teal
                {
                    var logoText = "VE";
                    var logoSize = graphics.MeasureString(logoText, logoFont);
                    
                    // Create circular background for VE
                    var circleRect = new Rectangle(
                        bitmap.Width - 90, 
                        (bitmap.Height - 70) / 2, 
                        70, 70);
                    
                    using (var circleBrush = new SolidBrush(Color.White))
                    {
                        graphics.FillEllipse(circleBrush, circleRect);
                        graphics.DrawEllipse(new Pen(Color.FromArgb(0, 150, 136), 3), circleRect);
                    }
                    
                    // Center the VE text in the circle
                    var textX = circleRect.X + (circleRect.Width - logoSize.Width) / 2;
                    var textY = circleRect.Y + (circleRect.Height - logoSize.Height) / 2;
                    graphics.DrawString(logoText, logoFont, logoBrush, textX, textY);
                }
                
                // Add some decorative elements
                using (var accentBrush = new SolidBrush(Color.FromArgb(0, 123, 191)))
                {
                    // Small decorative dots
                    for (int i = 0; i < 3; i++)
                    {
                        graphics.FillEllipse(accentBrush, 15 + (i * 15), 95, 8, 8);
                    }
                }
            }
            
            return bitmap;
        }
        
        public static PictureBox CreateLogoPictureBox(int width, int height, int left, int top)
        {
            var pictureBox = new PictureBox
            {
                Image = GetResizedLogo(width, height),
                SizeMode = PictureBoxSizeMode.Zoom,
                Width = width,
                Height = height,
                Left = left,
                Top = top,
                BackColor = Color.Transparent
            };
            
            return pictureBox;
        }

        public static Icon? GetAppIcon()
        {
            if (_cachedIcon != null) return _cachedIcon;

            try
            {
                var assembly = Assembly.GetExecutingAssembly();
                using var stream = assembly.GetManifestResourceStream("LabelPrinterApp.Resources.app.ico");
                if (stream != null)
                {
                    _cachedIcon = new Icon(stream);
                    return _cachedIcon;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Embedded app icon failed: {ex.Message}");
            }

            try
            {
                var exePath = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                if (!string.IsNullOrEmpty(exePath))
                {
                    var icoPath = Path.Combine(exePath, "Resources", "app.ico");
                    if (File.Exists(icoPath))
                    {
                        _cachedIcon = new Icon(icoPath);
                        return _cachedIcon;
                    }
                }

                var associated = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                if (associated != null)
                {
                    _cachedIcon = associated;
                    return _cachedIcon;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Fallback app icon failed: {ex.Message}");
            }

            return null;
        }
    }
}
