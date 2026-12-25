using System;
using System.Collections.Generic;
using LabelPrinterApp.Models;

namespace LabelPrinterApp.Services
{
    public static class ShortcutCodeService
    {
        /// <summary>
        /// Gets all available shortcut codes and their descriptions
        /// </summary>
        public static Dictionary<string, string> GetAvailableShortcutCodes()
        {
            return new Dictionary<string, string>
            {
                { "{SERIAL}", "Serial number (e.g., 1, 2, 3...)" },
                { "{SERIAL1}", "Serial number 2-digit format (e.g., 01, 02, 03...)" },
                { "{SERIAL2}", "Serial number 3-digit format (e.g., 001, 002, 003...)" },
                { "{SERIAL3}", "Serial number 4-digit format (e.g., 0001, 0002, 0003...)" },
                { "{SERIAL4}", "Serial number 5-digit format (e.g., 00001, 00002, 00003...)" },
                { "{SERIAL5}", "Serial number 6-digit format (e.g., 000001, 000002, 000003...)" },
                { "{DATE}", "System Date (e.g., 26/08/2025)" },
                { "{DD}", "System Day (e.g., 26)" },
                { "{MM}", "System Month (e.g., 08)" },
                { "{YYYY}", "System Year (e.g., 2025)" },
                { "{YY}", "System Year Last 2 Digits (e.g., 25)" },
                { "{CHAR_MM}", "Month Character (01:A, 02:B, 03:C, 04:D, 05:E, 06:F, 07:G, 08:H, 09:I, 10:J, 11:K, 12:L)" },
                { "{TIME}", "Current Time (e.g., 11:01:25)" },
                { "{CUSTOM_TEXT}", "Custom text entered in Print Form" },
                { "{CUSTOM_TEXT2}", "Second custom text entered in Print Form" },
                { "{S.NO}", "Imported Excel S.NO value" },
                { "{WO NO}", "Imported Excel WO NO value" },
                { "{SIZE}", "Imported Excel SIZE value" },
                { "{CODE}", "Imported Excel CODE value" },
                { "{VOLTAGE}", "Imported Excel VOLTAGE value" },
                { "{DRUM NO}", "Imported Excel DRUM NO value" },
                { "{LENGTH(M)}", "Imported Excel LENGTH(M) value" },
                { "{YEAR}", "Imported Excel YEAR value" },
                { "{REMARK}", "Imported Excel REMARK value" },
                { "{BARCODE}", "Imported Excel BARCODE value" }
            };
        }

        /// <summary>
        /// Replaces all shortcut codes in the PRN content with actual values
        /// </summary>
        public static string ReplaceShortcutCodes(
            string prnContent,
            long serialNumber,
            DateTime? customDateTime = null,
            string? customText = null,
            string? customText2 = null,
            string? serialOverride = null,
            string? slNo = null,
            ImportedSerialItem? importedItem = null)
        {
            if (string.IsNullOrEmpty(prnContent))
                return prnContent;

            var dateTime = customDateTime ?? DateTime.Now;
            var result = prnContent;
            var serialValue = !string.IsNullOrWhiteSpace(importedItem?.SerialNo)
                ? importedItem.SerialNo
                : (!string.IsNullOrWhiteSpace(serialOverride) ? serialOverride : serialNumber.ToString());

            // Replace standard shortcut codes
            result = result.Replace("{SERIAL}", serialValue);
            result = result.Replace("{SERIAL1}", serialNumber.ToString("D2"));    // 2-digit: 01, 02, 03...
            result = result.Replace("{SERIAL2}", serialNumber.ToString("D3"));    // 3-digit: 001, 002, 003...
            result = result.Replace("{SERIAL3}", serialNumber.ToString("D4"));    // 4-digit: 0001, 0002, 0003...
            result = result.Replace("{SERIAL4}", serialNumber.ToString("D5"));    // 5-digit: 00001, 00002, 00003...
            result = result.Replace("{SERIAL5}", serialNumber.ToString("D6"));    // 6-digit: 000001, 000002, 000003...
            result = result.Replace("{DATE}", dateTime.ToString("dd/MM/yyyy"));
            result = result.Replace("{DD}", dateTime.ToString("dd"));
            result = result.Replace("{MM}", dateTime.ToString("MM"));
            result = result.Replace("{YYYY}", dateTime.ToString("yyyy"));
            result = result.Replace("{YY}", dateTime.ToString("yy"));
            result = result.Replace("{CHAR_MM}", GetMonthCharacter(dateTime.Month));
            result = result.Replace("{TIME}", dateTime.ToString("HH:mm:ss"));
            result = result.Replace("{CUSTOM_TEXT}", customText ?? "");
            result = result.Replace("{CUSTOM_TEXT2}", customText2 ?? "");
            result = result.Replace("{SL_NO}", slNo ?? "");
            result = result.Replace("{SERIAL_NO}", serialValue);

            // Replace imported Excel fields (with aliases for convenience)
            result = result.Replace("{S.NO}", serialValue, StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{S/N}", serialValue, StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{SN}", serialValue, StringComparison.OrdinalIgnoreCase);

            result = result.Replace("{WO NO}", importedItem?.WoNo ?? "", StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{WO_NO}", importedItem?.WoNo ?? "", StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{WO}", importedItem?.WoNo ?? "", StringComparison.OrdinalIgnoreCase);

            result = result.Replace("{SIZE}", importedItem?.Size ?? "", StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{CODE}", importedItem?.Code ?? "", StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{VOLTAGE}", importedItem?.Voltage ?? "", StringComparison.OrdinalIgnoreCase);

            result = result.Replace("{DRUM NO}", importedItem?.DrumNo ?? "", StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{DRUM_NO}", importedItem?.DrumNo ?? "", StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{DRUM}", importedItem?.DrumNo ?? "", StringComparison.OrdinalIgnoreCase);

            result = result.Replace("{LENGTH(M)}", importedItem?.LengthM ?? "", StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{LENGTH_M}", importedItem?.LengthM ?? "", StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{LENGTH}", importedItem?.LengthM ?? "", StringComparison.OrdinalIgnoreCase);

            result = result.Replace("{YEAR}", importedItem?.Year ?? "", StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{YOM}", importedItem?.Year ?? "", StringComparison.OrdinalIgnoreCase);

            result = result.Replace("{REMARK}", importedItem?.Remark ?? "", StringComparison.OrdinalIgnoreCase);
            result = result.Replace("{REMARKS}", importedItem?.Remark ?? "", StringComparison.OrdinalIgnoreCase);

            result = result.Replace("{BARCODE}", importedItem?.Barcode ?? "", StringComparison.OrdinalIgnoreCase);

            return result;
        }

        /// <summary>
        /// Replaces only date/time shortcut codes (excludes {SERIAL})
        /// Useful for preview where serial number is not relevant
        /// </summary>
        public static string ReplaceDateTimeShortcutCodes(string prnContent, DateTime? customDateTime = null)
        {
            if (string.IsNullOrEmpty(prnContent))
                return prnContent;

            var dateTime = customDateTime ?? DateTime.Now;
            var result = prnContent;

            result = result.Replace("{DATE}", dateTime.ToString("dd/MM/yyyy"));
            result = result.Replace("{DD}", dateTime.ToString("dd"));
            result = result.Replace("{MM}", dateTime.ToString("MM"));
            result = result.Replace("{YYYY}", dateTime.ToString("yyyy"));
            result = result.Replace("{YY}", dateTime.ToString("yy"));
            result = result.Replace("{CHAR_MM}", GetMonthCharacter(dateTime.Month));
            result = result.Replace("{TIME}", dateTime.ToString("HH:mm:ss"));

            return result;
        }

        /// <summary>
        /// Replaces shortcut codes for preview purposes
        /// </summary>
        public static string ReplaceShortcutCodesForPreview(string prnContent, int sampleSerialNumber = 1, DateTime? customDateTime = null, string? customText = null, string? customText2 = null)
        {
            return ReplaceShortcutCodes(prnContent, sampleSerialNumber, customDateTime, customText, customText2);
        }

        private static string GetMonthCharacter(int month)
        {
            return month switch
            {
                1 => "A",
                2 => "B",
                3 => "C",
                4 => "D",
                5 => "E",
                6 => "F",
                7 => "G",
                8 => "H",
                9 => "I",
                10 => "J",
                11 => "K",
                12 => "L",
                _ => "A"
            };
        }

        public static bool ContainsShortcutCodes(string prnContent)
        {
            if (string.IsNullOrEmpty(prnContent))
                return false;

            var shortcutCodes = GetAvailableShortcutCodes().Keys;
            foreach (var code in shortcutCodes)
            {
                if (prnContent.Contains(code, StringComparison.OrdinalIgnoreCase))
                    return true;
            }

            return false;
        }

        public static string GetShortcutCodesHelpText()
        {
            var dateTime = DateTime.Now;
            var helpText = "Available Shortcut Codes:\n\n";
            
            helpText += "SERIAL NUMBER FORMATS:\n";
            helpText += $"{"{SERIAL}",-12} → Simple serial number (e.g., 1, 2, 3, 123)\n";
            helpText += $"{"{SERIAL1}",-12} → 2-digit format (e.g., 01, 02, 03, 123)\n";
            helpText += $"{"{SERIAL2}",-12} → 3-digit format (e.g., 001, 002, 003, 123)\n";
            helpText += $"{"{SERIAL3}",-12} → 4-digit format (e.g., 0001, 0002, 0003, 0123)\n";
            helpText += $"{"{SERIAL4}",-12} → 5-digit format (e.g., 00001, 00002, 00003, 00123)\n";
            helpText += $"{"{SERIAL5}",-12} → 6-digit format (e.g., 000001, 000002, 000003, 000123)\n\n";
            
            helpText += "DATE & TIME FORMATS:\n";
            helpText += $"{"{DATE}",-12} → System Date (e.g., {dateTime:dd/MM/yyyy})\n";
            helpText += $"{"{DD}",-12} → System Day (e.g., {dateTime:dd})\n";
            helpText += $"{"{MM}",-12} → System Month (e.g., {dateTime:MM})\n";
            helpText += $"{"{YYYY}",-12} → System Year (e.g., {dateTime:yyyy})\n";
            helpText += $"{"{YY}",-12} → Year Last 2 Digits (e.g., {dateTime:yy})\n";
            helpText += $"{"{CHAR_MM}",-12} → Month Character (e.g., {GetMonthCharacter(dateTime.Month)})\n";
            helpText += $"{"{TIME}",-12} → Current Time (e.g., {dateTime:HH:mm:ss})\n\n";
            helpText += "IMPORTED EXCEL FIELDS:\n";
            helpText += $"{"{S.NO} / {SN}",-14} → S.NO\n";
            helpText += $"{"{WO NO} / {WO}",-14} → WO NO\n";
            helpText += $"{"{SIZE}",-14} → SIZE\n";
            helpText += $"{"{CODE}",-14} → CODE\n";
            helpText += $"{"{VOLTAGE}",-14} → VOLTAGE\n";
            helpText += $"{"{DRUM NO}",-14} → DRUM NO\n";
            helpText += $"{"{LENGTH(M)}",-14} → LENGTH(M)\n";
            helpText += $"{"{YEAR}",-14} → YEAR\n";
            helpText += $"{"{REMARK}",-14} → REMARK\n";
            helpText += $"{"{BARCODE}",-14} → BARCODE\n\n";
            helpText += "Month Characters: 01:A, 02:B, 03:C, 04:D, 05:E, 06:F, 07:G, 08:H, 09:I, 10:J, 11:K, 12:L";
            
            return helpText;
        }
    }
}
