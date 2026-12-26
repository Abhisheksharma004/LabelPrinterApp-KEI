using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using Microsoft.VisualBasic.FileIO;
using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace LabelPrinterApp.Services
{
    public record ImportedExcelRow(
        string SerialNo,
        string WoNo,
        string Size,
        string Code,
        string Voltage,
        string DrumNo,
        string LengthM,
        string Year,
        string Remark,
        string Barcode);

    public static class ImportService
    {
        static ImportService()
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        }

        private static readonly string[] TemplateHeaders =
        {
            "S.NO", "WO NO", "SIZE", "CODE", "VOLTAGE", "DRUM NO", "LENGTH(M)", "YEAR", "REMARK", "BARCODE"
        };

        /// <summary>
        /// Creates a formatted Excel (.xlsx) or CSV (.csv) import template with the required 10 columns.
        /// </summary>
        public static void CreateImportTemplate(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("Template file path is required.", nameof(filePath));

            var ext = Path.GetExtension(filePath).ToLowerInvariant();
            if (ext == ".csv")
            {
                File.WriteAllText(filePath, string.Join(",", TemplateHeaders) + Environment.NewLine);
                return;
            }

            using var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("Import Template");

            for (int col = 0; col < TemplateHeaders.Length; col++)
            {
                var cell = ws.Cells[1, col + 1];
                cell.Value = TemplateHeaders[col];
                cell.Style.Font.Bold = true;
                cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                cell.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(0, 150, 136));
                cell.Style.Font.Color.SetColor(System.Drawing.Color.White);
                cell.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                cell.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                cell.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                cell.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                cell.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                cell.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                ws.Column(col + 1).Width = col == TemplateHeaders.Length - 1 ? 42 : 15;
            }

            ws.Row(1).Height = 24;
            ws.View.FreezePanes(2, 1);

            package.SaveAs(new FileInfo(filePath));
        }

        /// <summary>
        /// Imports rows with S.NO, WO NO, SIZE, CODE, VOLTAGE, DRUM NO, LENGTH(M), YEAR, REMARK, BARCODE from an Excel (.xlsx) or CSV (.csv) file.
        /// Safe to call even while the file is open in Excel (uses FileShare.ReadWrite snapshot with retry).
        /// </summary>
        public static List<ImportedExcelRow> ImportFromFile(string filePath, bool allowEmpty = false)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                throw new FileNotFoundException("Selected file does not exist.", filePath);

            var ext = Path.GetExtension(filePath).ToLowerInvariant();
            IEnumerable<string[]> rawRows = ext switch
            {
                ".xlsx" => ReadExcelRows(filePath),
                ".csv" => ReadCsvRows(filePath),
                _ => throw new NotSupportedException($"Unsupported file format '{ext}'. Please select an .xlsx or .csv file.")
            };

            var items = ParseRows(rawRows);
            if (!allowEmpty && items.Count == 0)
                throw new InvalidDataException("No valid data rows were found in the selected file.");

            return items;
        }

        private static MemoryStream ReadFileSnapshotWithRetry(string filePath)
        {
            const int maxAttempts = 5;
            for (int attempt = 1; attempt <= maxAttempts; attempt++)
            {
                try
                {
                    using var fs = new FileStream(
                        filePath,
                        FileMode.Open,
                        FileAccess.Read,
                        FileShare.ReadWrite | FileShare.Delete);
                    var ms = new MemoryStream();
                    fs.CopyTo(ms);
                    ms.Position = 0;
                    return ms;
                }
                catch (IOException) when (attempt < maxAttempts)
                {
                    System.Threading.Thread.Sleep(150);
                }
            }

            using var finalStream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            var fallback = new MemoryStream();
            finalStream.CopyTo(fallback);
            fallback.Position = 0;
            return fallback;
        }

        private static List<string[]> ReadExcelRows(string filePath)
        {
            var rows = new List<string[]>();
            using var ms = ReadFileSnapshotWithRetry(filePath);
            using var package = new ExcelPackage(ms);
            var worksheet = package.Workbook.Worksheets.FirstOrDefault()
                ?? throw new InvalidDataException("The Excel workbook does not contain any worksheets.");

            if (worksheet.Dimension == null)
                return rows;

            int startRow = worksheet.Dimension.Start.Row;
            int startCol = worksheet.Dimension.Start.Column;
            int rowCount = worksheet.Dimension.End.Row;
            int colCount = worksheet.Dimension.End.Column - startCol + 1;
            bool calculated = false;

            rows.Capacity = Math.Max(0, rowCount - startRow + 1);

            for (int r = startRow; r <= rowCount; r++)
            {
                var row = new string[colCount];
                for (int offset = 0; offset < colCount; offset++)
                {
                    int c = startCol + offset;
                    object? val = worksheet.GetValue(r, c);

                    if (val == null && !calculated)
                    {
                        var cell = worksheet.Cells[r, c];
                        if (!string.IsNullOrEmpty(cell.Formula))
                        {
                            try
                            {
                                worksheet.Calculate();
                                val = worksheet.GetValue(r, c);
                            }
                            catch
                            {
                                // Ignore formula calculation failures
                            }
                            calculated = true;
                        }
                    }

                    row[offset] = val switch
                    {
                        null => string.Empty,
                        string s => s.Trim(),
                        DateTime dt => dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture),
                        IFormattable fmt => fmt.ToString(null, CultureInfo.InvariantCulture).Trim(),
                        _ => val.ToString()?.Trim() ?? string.Empty
                    };
                }
                rows.Add(row);
            }

            return rows;
        }

        private static List<string[]> ReadCsvRows(string filePath)
        {
            var rows = new List<string[]>();
            using var ms = ReadFileSnapshotWithRetry(filePath);
            using var reader = new StreamReader(ms);
            using var parser = new TextFieldParser(reader);
            parser.TextFieldType = FieldType.Delimited;
            parser.SetDelimiters(",");
            parser.HasFieldsEnclosedInQuotes = true;
            parser.TrimWhiteSpace = true;

            while (!parser.EndOfData)
            {
                var fields = parser.ReadFields();
                if (fields != null)
                    rows.Add(fields.Select(f => f?.Trim() ?? string.Empty).ToArray());
            }

            return rows;
        }

        private static string NormalizeHeader(string value)
        {
            return new string(value.ToLowerInvariant().Where(char.IsLetterOrDigit).ToArray());
        }

        private static List<ImportedExcelRow> ParseRows(IEnumerable<string[]> rawRows)
        {
            var nonEmptyRows = rawRows
                .Where(r => r.Any(cell => !string.IsNullOrWhiteSpace(cell)))
                .ToList();

            if (nonEmptyRows.Count == 0)
                return new List<ImportedExcelRow>();

            int snCol = -1;
            int woCol = -1;
            int sizeCol = -1;
            int codeCol = -1;
            int voltageCol = -1;
            int drumCol = -1;
            int lengthCol = -1;
            int yearCol = -1;
            int remarkCol = -1;
            int barcodeCol = -1;

            int headerRowIndex = -1;
            int maxHeaderScan = Math.Min(5, nonEmptyRows.Count);
            for (int r = 0; r < maxHeaderScan; r++)
            {
                var candidate = nonEmptyRows[r];
                int matched = 0;
                int cSn = -1, cWo = -1, cSize = -1, cCode = -1, cVolt = -1, cDrum = -1, cLen = -1, cYear = -1, cRem = -1, cBar = -1;

                for (int i = 0; i < candidate.Length; i++)
                {
                    var h = NormalizeHeader(candidate[i]);
                    if (string.IsNullOrEmpty(h)) continue;

                    if (cSn < 0 && (h == "sno" || h == "sn" || h == "srno" || h == "slno" || h == "serialno" || h == "serialnumber" || h == "serial"))
                    { cSn = i; matched++; }
                    else if (cWo < 0 && (h == "wono" || h == "wo" || h == "workorder" || h == "workorderno"))
                    { cWo = i; matched++; }
                    else if (cSize < 0 && (h == "size" || h == "cablesize"))
                    { cSize = i; matched++; }
                    else if (cCode < 0 && (h == "code" || h == "itemcode" || h == "materialcode" || h == "type"))
                    { cCode = i; matched++; }
                    else if (cVolt < 0 && (h == "voltage" || h == "volt" || h == "voltagegrade"))
                    { cVolt = i; matched++; }
                    else if (cDrum < 0 && (h == "drumno" || h == "drum" || h == "drumnumber"))
                    { cDrum = i; matched++; }
                    else if (cLen < 0 && (h == "lengthm" || h == "length" || h == "len" || h == "qty"))
                    { cLen = i; matched++; }
                    else if (cYear < 0 && (h == "year" || h == "yom" || h == "yearofmfg" || h == "mfg"))
                    { cYear = i; matched++; }
                    else if (cRem < 0 && (h == "remark" || h == "remarks"))
                    { cRem = i; matched++; }
                    else if (cBar < 0 && (h == "barcode" || h == "barcodeno" || h == "qr" || h == "qrcode"))
                    { cBar = i; matched++; }
                }

                if (matched >= 3)
                {
                    headerRowIndex = r;
                    snCol = cSn;
                    woCol = cWo;
                    sizeCol = cSize;
                    codeCol = cCode;
                    voltageCol = cVolt;
                    drumCol = cDrum;
                    lengthCol = cLen;
                    yearCol = cYear;
                    remarkCol = cRem;
                    barcodeCol = cBar;
                    break;
                }
            }

            int startIndex;
            if (headerRowIndex >= 0)
            {
                startIndex = headerRowIndex + 1;
            }
            else
            {
                // Positional fallback: S.NO, WO NO, SIZE, CODE, VOLTAGE, DRUM NO, LENGTH(M), YEAR, REMARK, BARCODE
                startIndex = 0;
                snCol = 0;
                woCol = 1;
                sizeCol = 2;
                codeCol = 3;
                voltageCol = 4;
                drumCol = 5;
                lengthCol = 6;
                yearCol = 7;
                remarkCol = 8;
                barcodeCol = 9;
            }

            static string CellAt(string[] row, int col) =>
                (col >= 0 && col < row.Length) ? (row[col] ?? string.Empty).Trim() : string.Empty;

            var items = new List<ImportedExcelRow>();
            for (int i = startIndex; i < nonEmptyRows.Count; i++)
            {
                var row = nonEmptyRows[i];
                string serialNo = CellAt(row, snCol);
                string woNo = CellAt(row, woCol);
                string size = CellAt(row, sizeCol);
                string code = CellAt(row, codeCol);
                string voltage = CellAt(row, voltageCol);
                string drumNo = CellAt(row, drumCol);
                string lengthM = CellAt(row, lengthCol);
                string year = CellAt(row, yearCol);
                string remark = CellAt(row, remarkCol);
                string barcode = CellAt(row, barcodeCol);

                if (string.IsNullOrWhiteSpace(serialNo) &&
                    string.IsNullOrWhiteSpace(woNo) &&
                    string.IsNullOrWhiteSpace(size) &&
                    string.IsNullOrWhiteSpace(code) &&
                    string.IsNullOrWhiteSpace(voltage) &&
                    string.IsNullOrWhiteSpace(drumNo) &&
                    string.IsNullOrWhiteSpace(lengthM) &&
                    string.IsNullOrWhiteSpace(year) &&
                    string.IsNullOrWhiteSpace(remark) &&
                    string.IsNullOrWhiteSpace(barcode))
                {
                    continue;
                }

                if (string.IsNullOrWhiteSpace(serialNo))
                    serialNo = (items.Count + 1).ToString();

                items.Add(new ImportedExcelRow(
                    serialNo,
                    woNo,
                    size,
                    code,
                    voltage,
                    drumNo,
                    lengthM,
                    year,
                    remark,
                    barcode));
            }

            return items;
        }
    }
}
