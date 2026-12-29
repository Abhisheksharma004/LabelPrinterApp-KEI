using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Drawing.Printing;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace LabelPrinterApp.Services
{
    public enum PrintOutputMode
    {
        PreviewGraphics = 0,
        RawDirect = 1
    }

    public static class PrintingService
    {
        private const int ERROR_INVALID_DATATYPE = 1804;

        private static readonly string[] VirtualPrinterKeywords =
        {
            "microsoft print to pdf",
            "microsoft xps",
            "onenote",
            "fax",
            "adobe pdf",
            "foxit",
            "cutepdf",
            "nitro pdf"
        };

        private static readonly string[] LabelPrinterKeywords =
        {
            "zdesigner",
            "zebra",
            "tsc",
            "godex",
            "citizen",
            "argox",
            "sato",
            "honeywell",
            "intermec",
            "datamax",
            "brother",
            "thermal",
            "barcode",
            "label",
            "generic / text"
        };

        public static bool PrintLabel(
            string printerName,
            string data,
            double widthInches = 4.0,
            double heightInches = 3.0,
            int dpmm = 8,
            PrintOutputMode mode = PrintOutputMode.PreviewGraphics)
        {
            if (string.IsNullOrWhiteSpace(printerName))
            {
                printerName = GetDefaultPrinter();
                if (string.IsNullOrWhiteSpace(printerName))
                    throw new InvalidOperationException("No printer specified and no default printer found.");
            }

            if (!PrinterExists(printerName))
            {
                throw new InvalidOperationException(
                    $"Printer '{printerName}' not found. Available printers: {string.Join(", ", GetAvailablePrinters())}");
            }

            if (IsPrinterOffline(printerName))
            {
                throw new InvalidOperationException(
                    $"Printer '{printerName}' is currently Offline or Disconnected (Work Offline). Please check the USB/Network cable, power ON the printer, or select an online printer.");
            }

            var prnType = PrnDetector.Detect(data);
            if (mode == PrintOutputMode.PreviewGraphics && prnType == PrnType.ZPL)
            {
                return PrintZplAsGraphics(printerName, data, widthInches, heightInches, dpmm);
            }

            return PrintRaw(printerName, data);
        }

        public static bool IsTscPrinter(string? printerName)
        {
            if (string.IsNullOrWhiteSpace(printerName) || IsVirtualDocumentPrinter(printerName))
                return false;

            var details = GetPrinterDetails(printerName);
            string combined = $"{printerName} {details.DriverName}".ToLowerInvariant();
            return combined.Contains("tsc");
        }

        public static int GetPrinterDpi(string printerName, int fallbackDpi = 203)
        {
            try
            {
                var settings = new PrinterSettings { PrinterName = printerName };
                int x = settings.DefaultPageSettings.PrinterResolution.X;
                if (x >= 150 && x <= 1200)
                    return x;
            }
            catch
            {
                // Ignore and use fallback
            }
            return fallbackDpi;
        }

        public static bool PrintZplAsGraphics(string printerName, string zplData, double widthInches = 4.0, double heightInches = 3.0, int dpmm = 8)
        {
            var (effW, effH) = PreviewService.GetEffectiveZplDimensions(zplData, widthInches, heightInches, dpmm);
            using var bitmap = PreviewService.RenderZplForPrinting(zplData, effW, effH, dpmm);
            if (bitmap == null)
            {
                throw new InvalidOperationException(
                    "Unable to render ZPL label preview to graphics. Verify the PRN syntax is valid ZPL.");
            }

            // TSC thermal printers work reliably with direct RAW TSPL BITMAP commands,
            // avoiding Seagull GDI PaperSize(Kind=0) / XPML port monitor blocks.
            if (IsTscPrinter(printerName))
            {
                try
                {
                    int targetDpi = GetPrinterDpi(printerName, 203);
                    byte[] tsplPayload = BuildTsplBitmapPayload(bitmap, effW, effH, targetDpi);
                    return SendRawBytesWithFallbacks(printerName, tsplPayload);
                }
                catch
                {
                    // Fall back to Windows PrintDocument if RAW TSPL fails
                }
            }

            return PrintImageToPrinter(printerName, bitmap, effW, effH);
        }

        public static byte[] BuildTsplBitmapPayload(Image labelImage, double widthInches, double heightInches, int targetDpi)
        {
            int dpi = targetDpi >= 150 ? targetDpi : 203;
            int rawWidthPx = Math.Max(8, (int)Math.Round(widthInches * dpi));
            int widthBytes = (rawWidthPx + 7) / 8;
            int targetW = widthBytes * 8;
            int targetH = Math.Max(8, (int)Math.Round(heightInches * dpi));

            using var scaled = new Bitmap(targetW, targetH, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(scaled))
            {
                g.Clear(Color.White);
                g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                g.DrawImage(labelImage, 0, 0, rawWidthPx, targetH);
            }

            var rect = new Rectangle(0, 0, targetW, targetH);
            var bmpData = scaled.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            byte[] mono = new byte[widthBytes * targetH];
            Array.Fill(mono, (byte)0xFF); // TSPL BITMAP mode 0: 1 = white, 0 = black dot

            try
            {
                int stride = Math.Abs(bmpData.Stride);
                byte[] argb = new byte[stride * targetH];
                Marshal.Copy(bmpData.Scan0, argb, 0, argb.Length);

                for (int y = 0; y < targetH; y++)
                {
                    int srcRow = y * stride;
                    int dstRow = y * widthBytes;
                    for (int x = 0; x < targetW; x++)
                    {
                        int p = srcRow + (x * 4);
                        byte b = argb[p];
                        byte gVal = argb[p + 1];
                        byte r = argb[p + 2];
                        int luminance = (r * 299 + gVal * 587 + b * 114) / 1000;
                        if (luminance < 160)
                        {
                            mono[dstRow + (x >> 3)] &= (byte)~(0x80 >> (x & 7));
                        }
                    }
                }
            }
            finally
            {
                scaled.UnlockBits(bmpData);
            }

            string header = string.Format(
                CultureInfo.InvariantCulture,
                "SIZE {0:0.###},{1:0.###}\r\nGAP 0.12,0\r\nDIRECTION 1\r\nREFERENCE 0,0\r\nCLS\r\nBITMAP 0,0,{2},{3},0,",
                widthInches, heightInches, widthBytes, targetH);
            string footer = "\r\nPRINT 1,1\r\n";

            byte[] headerBytes = Encoding.ASCII.GetBytes(header);
            byte[] footerBytes = Encoding.ASCII.GetBytes(footer);
            byte[] result = new byte[headerBytes.Length + mono.Length + footerBytes.Length];
            Buffer.BlockCopy(headerBytes, 0, result, 0, headerBytes.Length);
            Buffer.BlockCopy(mono, 0, result, headerBytes.Length, mono.Length);
            Buffer.BlockCopy(footerBytes, 0, result, headerBytes.Length + mono.Length, footerBytes.Length);
            return result;
        }

        public static bool PrintImageToPrinter(string printerName, Image labelImage, double widthInches, double heightInches)
        {
            if (labelImage == null)
                throw new ArgumentNullException(nameof(labelImage));

            int targetWidthHundredths = Math.Max(50, (int)Math.Round(widthInches * 100.0));
            int targetHeightHundredths = Math.Max(50, (int)Math.Round(heightInches * 100.0));

            using var printDoc = new PrintDocument();
            printDoc.DocumentName = "Label Print Job";
            printDoc.PrintController = new StandardPrintController();
            printDoc.OriginAtMargins = false;
            printDoc.PrinterSettings.PrinterName = printerName;

            if (!printDoc.PrinterSettings.IsValid)
                throw new InvalidOperationException($"Printer '{printerName}' is not valid or unavailable.");

            try
            {
                printDoc.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
                // Keep label printers' native PaperSize (Kind=256) so drivers do not reject Custom Kind=0;
                // set custom dimensions only when default driver page is a large sheet (e.g. A4/Letter/PDF).
                var defaultBounds = printDoc.DefaultPageSettings.Bounds;
                if (defaultBounds.Width > 650 && defaultBounds.Height > 750)
                {
                    printDoc.DefaultPageSettings.PaperSize = new PaperSize("Custom Label", targetWidthHundredths, targetHeightHundredths);
                }
            }
            catch
            {
                // Keep driver default PaperSize if driver restricts changes
            }

            printDoc.PrintPage += (_, e) =>
            {
                var g = e.Graphics;
                if (g == null)
                    return;

                g.PageUnit = GraphicsUnit.Display;
                g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;

                var bounds = e.PageBounds;
                float capW = bounds.Width > 0 ? Math.Min(bounds.Width, targetWidthHundredths) : targetWidthHundredths;
                float capH = bounds.Height > 0 ? Math.Min(bounds.Height, targetHeightHundredths) : targetHeightHundredths;

                float scale = Math.Min(capW / labelImage.Width, capH / labelImage.Height);
                float drawW = Math.Max(1f, labelImage.Width * scale);
                float drawH = Math.Max(1f, labelImage.Height * scale);

                g.FillRectangle(Brushes.White, 0f, 0f, drawW, drawH);
                g.DrawImage(labelImage, 0f, 0f, drawW, drawH);
                e.HasMorePages = false;
            };

            printDoc.Print();
            return true;
        }

        public static bool PrintRaw(string printerName, string data)
        {
            if (string.IsNullOrWhiteSpace(printerName))
            {
                printerName = GetDefaultPrinter();
                if (string.IsNullOrWhiteSpace(printerName))
                    throw new InvalidOperationException("No printer specified and no default printer found.");
            }

            if (!PrinterExists(printerName))
            {
                throw new InvalidOperationException(
                    $"Printer '{printerName}' not found. Available printers: {string.Join(", ", GetAvailablePrinters())}");
            }

            string normalizedData = NormalizeRawData(data);
            byte[] rawBytes = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false).GetBytes(normalizedData);

            return SendRawBytesWithFallbacks(printerName, rawBytes);
        }

        private static bool SendRawBytesWithFallbacks(string printerName, byte[] rawBytes)
        {
            try
            {
                return SendRawBytesToPrinter(printerName, rawBytes);
            }
            catch (RawPrintException directEx)
            {
                var info = GetPrinterDetails(printerName);

                if (TryExtractIpAddress(info.PortName, out string ipAddress))
                {
                    try
                    {
                        if (SendRawBytesOverTcp(ipAddress, 9100, rawBytes))
                            return true;
                    }
                    catch
                    {
                        // Continue to UNC/share fallback
                    }
                }

                string? targetUnc = printerName.StartsWith(@"\\", StringComparison.Ordinal)
                    ? printerName
                    : (!string.IsNullOrWhiteSpace(info.ShareName) ? $@"\\localhost\{info.ShareName}" : null);

                if (!string.IsNullOrWhiteSpace(targetUnc))
                {
                    try
                    {
                        if (PrintViaFile(targetUnc, rawBytes))
                            return true;
                    }
                    catch
                    {
                        // Fall through to informative error below
                    }
                }

                if (directEx.Win32Error == ERROR_INVALID_DATATYPE)
                {
                    throw new InvalidOperationException(
                        $"Printer '{printerName}' rejected RAW printing (Win32 Error 1804 - Windows v4 driver).\n" +
                        $"Use 'Graphics (Label Preview)' mode or install a v3/ZDesigner v5 driver.",
                        directEx);
                }

                throw new InvalidOperationException($"Failed to print to '{printerName}': {directEx.Message}", directEx);
            }
        }

        private static string NormalizeRawData(string data)
        {
            if (string.IsNullOrEmpty(data))
                return string.Empty;

            string clean = data.TrimStart('\uFEFF');
            var type = PrnDetector.Detect(clean);
            if (type == PrnType.TSPL || type == PrnType.EPL || type == PrnType.CPCL || type == PrnType.DPL)
            {
                clean = clean.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "\r\n");
            }

            return clean;
        }

        private static bool TryExtractIpAddress(string? portName, out string ipAddress)
        {
            ipAddress = string.Empty;
            if (string.IsNullOrWhiteSpace(portName))
                return false;

            var match = Regex.Match(portName, @"\b(\d{1,3}(?:\.\d{1,3}){3})\b");
            if (match.Success && IPAddress.TryParse(match.Groups[1].Value, out var parsed))
            {
                ipAddress = parsed.ToString();
                return true;
            }
            return false;
        }

        private static bool SendRawBytesOverTcp(string ipAddress, int port, byte[] rawBytes)
        {
            using var client = new TcpClient();
            var connectTask = client.ConnectAsync(ipAddress, port);
            if (!connectTask.Wait(TimeSpan.FromSeconds(5)))
                throw new TimeoutException($"Timed out connecting to printer {ipAddress}:{port}.");

            using var stream = client.GetStream();
            stream.WriteTimeout = 5000;
            stream.Write(rawBytes, 0, rawBytes.Length);
            stream.Flush();
            return true;
        }

        private static bool PrintViaFile(string uncTarget, byte[] rawBytes)
        {
            string tempFile = Path.GetTempFileName();
            try
            {
                File.WriteAllBytes(tempFile, rawBytes);

                var process = new System.Diagnostics.Process();
                process.StartInfo.FileName = "cmd.exe";
                process.StartInfo.Arguments = $"/c copy /b \"{tempFile}\" \"{uncTarget}\"";
                process.StartInfo.UseShellExecute = false;
                process.StartInfo.CreateNoWindow = true;
                process.StartInfo.RedirectStandardOutput = true;
                process.StartInfo.RedirectStandardError = true;

                process.Start();
                if (!process.WaitForExit(10000))
                {
                    try { process.Kill(); } catch { }
                    return false;
                }

                return process.ExitCode == 0;
            }
            finally
            {
                try { File.Delete(tempFile); } catch { }
            }
        }

        public static List<string> GetAvailablePrinters()
        {
            var printers = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (string printerName in PrinterSettings.InstalledPrinters)
            {
                if (!string.IsNullOrWhiteSpace(printerName) && seen.Add(printerName))
                    printers.Add(printerName);
            }

            return printers;
        }

        public static string GetDefaultPrinter()
        {
            try
            {
                var printDocument = new PrintDocument();
                return printDocument.PrinterSettings.PrinterName ?? string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static bool IsVirtualDocumentPrinter(string? printerName)
        {
            if (string.IsNullOrWhiteSpace(printerName))
                return false;

            string lower = printerName.ToLowerInvariant();
            foreach (var kw in VirtualPrinterKeywords)
            {
                if (lower.Contains(kw))
                    return true;
            }
            return false;
        }

        public static bool IsLikelyLabelPrinter(string? printerName)
        {
            if (string.IsNullOrWhiteSpace(printerName))
                return false;

            string lower = printerName.ToLowerInvariant();
            foreach (var kw in LabelPrinterKeywords)
            {
                if (lower.Contains(kw))
                    return true;
            }
            return false;
        }

        public static bool IsPrinterOffline(string? printerName)
        {
            if (string.IsNullOrWhiteSpace(printerName) || IsVirtualDocumentPrinter(printerName))
                return false;

            var details = GetPrinterDetails(printerName);
            if (!details.Opened)
                return false;

            const uint PRINTER_STATUS_OFFLINE = 0x00000080;
            const uint PRINTER_STATUS_NOT_AVAILABLE = 0x00001000;
            const uint PRINTER_ATTRIBUTE_WORK_OFFLINE = 0x00000400;

            return (details.Status & PRINTER_STATUS_OFFLINE) != 0 ||
                   (details.Status & PRINTER_STATUS_NOT_AVAILABLE) != 0 ||
                   (details.Attributes & PRINTER_ATTRIBUTE_WORK_OFFLINE) != 0;
        }

        public static string SelectPreferredPrinter(IReadOnlyList<string> printers)
        {
            if (printers == null || printers.Count == 0)
                return string.Empty;

            string defaultPrinter = GetDefaultPrinter();

            // 1. Use Windows default printer if it is physical and online
            if (!string.IsNullOrWhiteSpace(defaultPrinter) && !IsVirtualDocumentPrinter(defaultPrinter) && !IsPrinterOffline(defaultPrinter))
            {
                foreach (var p in printers)
                {
                    if (string.Equals(p, defaultPrinter, StringComparison.OrdinalIgnoreCase))
                        return p;
                }
            }

            // 2. Prefer an online thermal / barcode label printer
            foreach (var p in printers)
            {
                if (IsLikelyLabelPrinter(p) && !IsPrinterOffline(p))
                    return p;
            }

            // 3. Prefer any known label printer
            foreach (var p in printers)
            {
                if (IsLikelyLabelPrinter(p))
                    return p;
            }

            // 4. Fall back to default printer
            if (!string.IsNullOrWhiteSpace(defaultPrinter))
            {
                foreach (var p in printers)
                {
                    if (string.Equals(p, defaultPrinter, StringComparison.OrdinalIgnoreCase))
                        return p;
                }
            }

            return printers[0];
        }

        public static bool PrinterExists(string printerName)
        {
            foreach (string installedPrinter in PrinterSettings.InstalledPrinters)
            {
                if (string.Equals(installedPrinter, printerName, StringComparison.OrdinalIgnoreCase))
                    return true;
            }

            if (OpenPrinterW(printerName, out IntPtr hPrinter, IntPtr.Zero))
            {
                ClosePrinter(hPrinter);
                return true;
            }

            return false;
        }

        public static bool TestPrinter(string printerName)
        {
            try
            {
                string testData = "^XA^FO50,50^ADN,36,20^FDTest Print^FS^XZ";
                return PrintLabel(printerName, testData, 4.0, 2.0, 8, PrintOutputMode.PreviewGraphics);
            }
            catch
            {
                return false;
            }
        }

        public static string GetPrinterStatus(string printerName)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(printerName))
                    return "No printer selected";

                if (IsVirtualDocumentPrinter(printerName))
                    return "Ready (Virtual PDF/Document Printer — Graphics Mode)";

                var details = GetPrinterDetails(printerName);
                if (!details.Opened)
                {
                    var printerSettings = new PrinterSettings { PrinterName = printerName };
                    if (!printerSettings.IsValid)
                        return "Error: Invalid or unavailable printer";
                    return "Ready";
                }

                const uint PRINTER_STATUS_PAUSED = 0x00000001;
                const uint PRINTER_STATUS_ERROR = 0x00000002;
                const uint PRINTER_STATUS_PAPER_JAM = 0x00000008;
                const uint PRINTER_STATUS_PAPER_OUT = 0x00000010;
                const uint PRINTER_STATUS_OFFLINE = 0x00000080;
                const uint PRINTER_STATUS_DOOR_OPEN = 0x00400000;
                const uint PRINTER_STATUS_NOT_AVAILABLE = 0x00001000;
                const uint PRINTER_ATTRIBUTE_WORK_OFFLINE = 0x00000400;

                uint st = details.Status;
                if ((st & PRINTER_STATUS_OFFLINE) != 0 || (details.Attributes & PRINTER_ATTRIBUTE_WORK_OFFLINE) != 0)
                    return "Offline (Check USB / Network cable & power)";
                if ((st & PRINTER_STATUS_NOT_AVAILABLE) != 0)
                    return "Error: Printer not available";
                if ((st & PRINTER_STATUS_ERROR) != 0)
                    return "Error: Printer error state";
                if ((st & PRINTER_STATUS_PAPER_OUT) != 0)
                    return "Error: Out of labels/paper";
                if ((st & PRINTER_STATUS_PAPER_JAM) != 0)
                    return "Error: Paper/label jam";
                if ((st & PRINTER_STATUS_DOOR_OPEN) != 0)
                    return "Error: Printer cover/door open";
                if ((st & PRINTER_STATUS_PAUSED) != 0)
                    return "Warning: Printer is paused";

                return string.IsNullOrWhiteSpace(details.PortName)
                    ? "Ready"
                    : $"Ready ({details.PortName})";
            }
            catch (Exception ex)
            {
                return $"Error: {ex.Message}";
            }
        }

        public static (string PortName, string DriverName) GetPrinterDeviceInfo(string printerName)
        {
            var details = GetPrinterDetails(printerName);
            return (details.PortName, details.DriverName);
        }

        private sealed record PrinterDetails(
            bool Opened,
            string PortName,
            string DriverName,
            string ShareName,
            uint Status,
            uint Attributes);

        private static PrinterDetails GetPrinterDetails(string printerName)
        {
            if (string.IsNullOrWhiteSpace(printerName))
                return new PrinterDetails(false, string.Empty, string.Empty, string.Empty, 0, 0);

            IntPtr hPrinter = IntPtr.Zero;
            IntPtr pInfo = IntPtr.Zero;

            try
            {
                if (OpenPrinterW(printerName, out hPrinter, IntPtr.Zero))
                {
                    GetPrinterW(hPrinter, 2, IntPtr.Zero, 0, out int needed);
                    if (needed > 0)
                    {
                        pInfo = Marshal.AllocHGlobal(needed);
                        if (GetPrinterW(hPrinter, 2, pInfo, needed, out _))
                        {
                            var info = Marshal.PtrToStructure<PRINTER_INFO_2>(pInfo);
                            return new PrinterDetails(
                                true,
                                info.pPortName ?? string.Empty,
                                info.pDriverName ?? string.Empty,
                                info.pShareName ?? string.Empty,
                                info.Status,
                                info.Attributes);
                        }
                    }
                    return new PrinterDetails(true, string.Empty, string.Empty, string.Empty, 0, 0);
                }
            }
            catch
            {
                // Fall back to registry lookup below
            }
            finally
            {
                if (pInfo != IntPtr.Zero) Marshal.FreeHGlobal(pInfo);
                if (hPrinter != IntPtr.Zero) ClosePrinter(hPrinter);
            }

            try
            {
                using var key = Microsoft.Win32.Registry.LocalMachine
                    .OpenSubKey($@"SYSTEM\CurrentControlSet\Control\Print\Printers\{printerName}");
                if (key != null)
                {
                    string port = key.GetValue("Port")?.ToString() ?? string.Empty;
                    string driver = key.GetValue("Printer Driver")?.ToString() ?? string.Empty;
                    string share = key.GetValue("Share Name")?.ToString() ?? string.Empty;
                    return new PrinterDetails(false, port, driver, share, 0, 0);
                }
            }
            catch
            {
                // Ignore registry errors
            }

            return new PrinterDetails(false, string.Empty, string.Empty, string.Empty, 0, 0);
        }

        private static bool SendRawBytesToPrinter(string printerName, byte[] rawBytes)
        {
            IntPtr hPrinter = IntPtr.Zero;
            var docInfo = new DOCINFOW
            {
                pDocName = "Label Print Job",
                pDataType = "RAW",
                pOutputFile = null
            };

            try
            {
                if (!OpenPrinterW(printerName, out hPrinter, IntPtr.Zero))
                {
                    int err = Marshal.GetLastWin32Error();
                    throw new RawPrintException($"Cannot open printer '{printerName}'. Win32 Error: {err}", err);
                }

                if (!StartDocPrinterW(hPrinter, 1, docInfo))
                {
                    int err = Marshal.GetLastWin32Error();
                    throw new RawPrintException($"Cannot start document on printer '{printerName}'. Win32 Error: {err}", err);
                }

                if (!StartPagePrinter(hPrinter))
                {
                    int err = Marshal.GetLastWin32Error();
                    EndDocPrinter(hPrinter);
                    throw new RawPrintException($"Cannot start page on printer '{printerName}'. Win32 Error: {err}", err);
                }

                IntPtr pBytes = Marshal.AllocHGlobal(rawBytes.Length);
                try
                {
                    Marshal.Copy(rawBytes, 0, pBytes, rawBytes.Length);

                    int totalWritten = 0;
                    while (totalWritten < rawBytes.Length)
                    {
                        IntPtr slicePtr = IntPtr.Add(pBytes, totalWritten);
                        int remaining = rawBytes.Length - totalWritten;
                        if (!WritePrinter(hPrinter, slicePtr, remaining, out int written) || written <= 0)
                        {
                            int err = Marshal.GetLastWin32Error();
                            EndPagePrinter(hPrinter);
                            EndDocPrinter(hPrinter);
                            throw new RawPrintException($"Cannot write to printer '{printerName}'. Win32 Error: {err}", err);
                        }
                        totalWritten += written;
                    }
                }
                finally
                {
                    Marshal.FreeHGlobal(pBytes);
                }

                if (!EndPagePrinter(hPrinter))
                {
                    int err = Marshal.GetLastWin32Error();
                    EndDocPrinter(hPrinter);
                    throw new RawPrintException($"Cannot end page on printer '{printerName}'. Win32 Error: {err}", err);
                }

                if (!EndDocPrinter(hPrinter))
                {
                    int err = Marshal.GetLastWin32Error();
                    throw new RawPrintException($"Cannot end document on printer '{printerName}'. Win32 Error: {err}", err);
                }

                return true;
            }
            finally
            {
                if (hPrinter != IntPtr.Zero)
                    ClosePrinter(hPrinter);
            }
        }

        private sealed class RawPrintException : InvalidOperationException
        {
            public int Win32Error { get; }
            public RawPrintException(string message, int win32Error) : base(message)
            {
                Win32Error = win32Error;
            }
        }

        [DllImport("winspool.drv", EntryPoint = "OpenPrinterW", SetLastError = true, CharSet = CharSet.Unicode, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
        private static extern bool OpenPrinterW([MarshalAs(UnmanagedType.LPWStr)] string szPrinter, out IntPtr hPrinter, IntPtr pd);

        [DllImport("winspool.drv", EntryPoint = "GetPrinterW", SetLastError = true, CharSet = CharSet.Unicode, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
        private static extern bool GetPrinterW(IntPtr hPrinter, int level, IntPtr pPrinter, int cbBuf, out int pcbNeeded);

        [DllImport("winspool.drv", EntryPoint = "ClosePrinter", SetLastError = true, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
        private static extern bool ClosePrinter(IntPtr hPrinter);

        [DllImport("winspool.drv", EntryPoint = "StartDocPrinterW", SetLastError = true, CharSet = CharSet.Unicode, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
        private static extern bool StartDocPrinterW(IntPtr hPrinter, int level, [In, MarshalAs(UnmanagedType.LPStruct)] DOCINFOW di);

        [DllImport("winspool.drv", EntryPoint = "EndDocPrinter", SetLastError = true, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
        private static extern bool EndDocPrinter(IntPtr hPrinter);

        [DllImport("winspool.drv", EntryPoint = "StartPagePrinter", SetLastError = true, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
        private static extern bool StartPagePrinter(IntPtr hPrinter);

        [DllImport("winspool.drv", EntryPoint = "EndPagePrinter", SetLastError = true, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
        private static extern bool EndPagePrinter(IntPtr hPrinter);

        [DllImport("winspool.drv", EntryPoint = "WritePrinter", SetLastError = true, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
        private static extern bool WritePrinter(IntPtr hPrinter, IntPtr pBytes, int dwCount, out int dwWritten);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private sealed class DOCINFOW
        {
            [MarshalAs(UnmanagedType.LPWStr)] public string pDocName = "";
            [MarshalAs(UnmanagedType.LPWStr)] public string? pOutputFile = null;
            [MarshalAs(UnmanagedType.LPWStr)] public string pDataType = "";
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct PRINTER_INFO_2
        {
            public string? pServerName;
            public string? pPrinterName;
            public string? pShareName;
            public string? pPortName;
            public string? pDriverName;
            public string? pComment;
            public string? pLocation;
            public IntPtr pDevMode;
            public string? pSepFile;
            public string? pPrintProcessor;
            public string? pDatatype;
            public string? pParameters;
            public IntPtr pSecurityDescriptor;
            public uint Attributes;
            public uint Priority;
            public uint DefaultPriority;
            public uint StartTime;
            public uint UntilTime;
            public uint Status;
            public uint cJobs;
            public uint AveragePPM;
        }
    }
}
