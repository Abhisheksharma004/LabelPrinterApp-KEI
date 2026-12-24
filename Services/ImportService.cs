using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.VisualBasic.FileIO;
using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace LabelPrinterApp.Services
{
    public record ImportedExcelRow(
        string SerialNo,
        string Wo,
        string Type,
        string Size,
        string Voltage,
        string Drum,
        string Length,
        string Yom,
        string Remarks,
        string Code);

    public static class ImportService
    {
        static ImportService()
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        }

        private static readonly string[] TemplateHeaders =
        {
            "S/N", "WO", "Type", "Size", "Voltage", "Drum", "Length", "Yom", "Remarks", "Code"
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
                ws.Column(col + 1).Width = 15;
            }

            ws.Row(1).Height = 24;
            ws.View.FreezePanes(2, 1);

            package.SaveAs(new FileInfo(filePath));
        }

        /// <summary>
        /// Imports rows with S/N, WO, Type, Size, Voltage, Drum, Length, Yom, Remarks, Code from an Excel (.xlsx) or CSV (.csv) file.
        /// </summary>
        public static List<ImportedExcelRow> ImportFromFile(string filePath)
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
            if (items.Count == 0)
                throw new InvalidDataException("No valid data rows were found in the selected file.");

            return items;
        }

        private static List<string[]> ReadExcelRows(string filePath)
        {
            var rows = new List<string[]>();
            using var package = new ExcelPackage(new FileInfo(filePath));
            var worksheet = package.Workbook.Worksheets.FirstOrDefault()
                ?? throw new InvalidDataException("The Excel workbook does not contain any worksheets.");

            if (worksheet.Dimension == null)
                return rows;

            int rowCount = worksheet.Dimension.End.Row;
            int colCount = worksheet.Dimension.End.Column;

            for (int r = worksheet.Dimension.Start.Row; r <= rowCount; r++)
            {
                var row = new string[colCount];
                for (int c = 1; c <= colCount; c++)
                {
                    row[c - 1] = worksheet.Cells[r, c].Text?.Trim() ?? string.Empty;
                }
                rows.Add(row);
            }

            return rows;
        }

        private static List<string[]> ReadCsvRows(string filePath)
        {
            var rows = new List<string[]>();
            using var parser = new TextFieldParser(filePath);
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
            int typeCol = -1;
            int sizeCol = -1;
            int voltageCol = -1;
            int drumCol = -1;
            int lengthCol = -1;
            int yomCol = -1;
            int remarksCol = -1;
            int codeCol = -1;

            int headerRowIndex = -1;
            int maxHeaderScan = Math.Min(5, nonEmptyRows.Count);
            for (int r = 0; r < maxHeaderScan; r++)
            {
                var candidate = nonEmptyRows[r];
                int matched = 0;
                int cSn = -1, cWo = -1, cType = -1, cSize = -1, cVolt = -1, cDrum = -1, cLen = -1, cYom = -1, cRem = -1, cCode = -1;

                for (int i = 0; i < candidate.Length; i++)
                {
                    var h = NormalizeHeader(candidate[i]);
                    if (string.IsNullOrEmpty(h)) continue;

                    if (cSn < 0 && (h == "sn" || h == "srno" || h == "slno" || h == "sno" || h == "serialno" || h == "serialnumber" || h == "serial"))
                    { cSn = i; matched++; }
                    else if (cWo < 0 && (h == "wo" || h == "wono" || h == "workorder" || h == "workorderno"))
                    { cWo = i; matched++; }
                    else if (cType < 0 && (h == "type" || h == "cabletype"))
                    { cType = i; matched++; }
                    else if (cSize < 0 && (h == "size" || h == "cablesize"))
                    { cSize = i; matched++; }
                    else if (cVolt < 0 && (h == "voltage" || h == "volt" || h == "voltagegrade"))
                    { cVolt = i; matched++; }
                    else if (cDrum < 0 && (h == "drum" || h == "drumno" || h == "drumnumber"))
                    { cDrum = i; matched++; }
                    else if (cLen < 0 && (h == "length" || h == "len" || h == "qty" || h == "lengthm"))
                    { cLen = i; matched++; }
                    else if (cYom < 0 && (h == "yom" || h == "year" || h == "yearofmfg" || h == "mfg"))
                    { cYom = i; matched++; }
                    else if (cRem < 0 && (h == "remarks" || h == "remark"))
                    { cRem = i; matched++; }
                    else if (cCode < 0 && (h == "code" || h == "itemcode" || h == "materialcode"))
                    { cCode = i; matched++; }
                }

                if (matched >= 3)
                {
                    headerRowIndex = r;
                    snCol = cSn;
                    woCol = cWo;
                    typeCol = cType;
                    sizeCol = cSize;
                    voltageCol = cVolt;
                    drumCol = cDrum;
                    lengthCol = cLen;
                    yomCol = cYom;
                    remarksCol = cRem;
                    codeCol = cCode;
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
                // Positional fallback: S/N, WO, Type, Size, Voltage, Drum, Length, Yom, Remarks, Code
                startIndex = 0;
                snCol = 0;
                woCol = 1;
                typeCol = 2;
                sizeCol = 3;
                voltageCol = 4;
                drumCol = 5;
                lengthCol = 6;
                yomCol = 7;
                remarksCol = 8;
                codeCol = 9;
            }

            static string CellAt(string[] row, int col) =>
                (col >= 0 && col < row.Length) ? (row[col] ?? string.Empty).Trim() : string.Empty;

            var items = new List<ImportedExcelRow>();
            for (int i = startIndex; i < nonEmptyRows.Count; i++)
            {
                var row = nonEmptyRows[i];
                string serialNo = CellAt(row, snCol);
                string wo = CellAt(row, woCol);
                string type = CellAt(row, typeCol);
                string size = CellAt(row, sizeCol);
                string voltage = CellAt(row, voltageCol);
                string drum = CellAt(row, drumCol);
                string length = CellAt(row, lengthCol);
                string yom = CellAt(row, yomCol);
                string remarks = CellAt(row, remarksCol);
                string code = CellAt(row, codeCol);

                if (string.IsNullOrWhiteSpace(serialNo) &&
                    string.IsNullOrWhiteSpace(wo) &&
                    string.IsNullOrWhiteSpace(type) &&
                    string.IsNullOrWhiteSpace(size) &&
                    string.IsNullOrWhiteSpace(voltage) &&
                    string.IsNullOrWhiteSpace(drum) &&
                    string.IsNullOrWhiteSpace(length) &&
                    string.IsNullOrWhiteSpace(yom) &&
                    string.IsNullOrWhiteSpace(remarks) &&
                    string.IsNullOrWhiteSpace(code))
                {
                    continue;
                }

                if (string.IsNullOrWhiteSpace(serialNo))
                    serialNo = (items.Count + 1).ToString();

                items.Add(new ImportedExcelRow(
                    serialNo,
                    wo,
                    type,
                    size,
                    voltage,
                    drum,
                    length,
                    yom,
                    remarks,
                    code));
            }

            return items;
        }
    }
}
