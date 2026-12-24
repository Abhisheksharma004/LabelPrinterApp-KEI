using System;

namespace LabelPrinterApp.Models
{
    public class ImportedSerialItem
    {
        public int Id { get; set; }
        public string SerialNo { get; set; } = "";
        public string Wo { get; set; } = "";
        public string Type { get; set; } = "";
        public string Size { get; set; } = "";
        public string Voltage { get; set; } = "";
        public string Drum { get; set; } = "";
        public string Length { get; set; } = "";
        public string Yom { get; set; } = "";
        public string Remarks { get; set; } = "";
        public string Code { get; set; } = "";
        public bool IsPrinted { get; set; }
        public DateTime CreatedAt { get; set; } = DateTime.UtcNow;
    }
}
