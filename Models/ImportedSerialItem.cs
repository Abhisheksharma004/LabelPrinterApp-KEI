using System;

namespace LabelPrinterApp.Models
{
    public class ImportedSerialItem
    {
        public int Id { get; set; }
        public string SerialNo { get; set; } = "";
        public string WoNo { get; set; } = "";
        public string Size { get; set; } = "";
        public string Code { get; set; } = "";
        public string Voltage { get; set; } = "";
        public string DrumNo { get; set; } = "";
        public string LengthM { get; set; } = "";
        public string Year { get; set; } = "";
        public string Remark { get; set; } = "";
        public string Barcode { get; set; } = "";
        public bool IsPrinted { get; set; }
        public DateTime CreatedAt { get; set; } = DateTime.UtcNow;
    }
}
