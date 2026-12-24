using System;
using LabelPrinterApp.Services;

namespace LabelPrinterApp.Tests
{
    public class DatabaseTest
    {
        public static void TestCustomTextStorage()
        {
            Console.WriteLine("Testing Custom Text Storage in Database...");
            
            try
            {
                // Initialize database
                Database.Initialize();
                Console.WriteLine("✓ Database initialized");
                
                // Test logging with custom text
                Database.LogPrintedSerial(1, 12345, false, "Test Custom Text 1", "Test Custom Text 2");
                Console.WriteLine("✓ Logged print with custom text");
                
                // Test retrieving custom text
                var (customText, customText2) = Database.GetCustomTextForPrintLog(1, 12345);
                Console.WriteLine($"✓ Retrieved custom text: '{customText}', '{customText2}'");
                
                // Test with empty custom text
                Database.LogPrintedSerial(1, 12346, false, null, null);
                Console.WriteLine("✓ Logged print without custom text");
                
                var (emptyText1, emptyText2) = Database.GetCustomTextForPrintLog(1, 12346);
                Console.WriteLine($"✓ Retrieved empty custom text: '{emptyText1}', '{emptyText2}'");
                
                // Test print logs retrieval
                var printLogs = Database.GetPrintLogs();
                Console.WriteLine($"✓ Retrieved {printLogs.Rows.Count} print logs");
                
                // Display columns
                Console.WriteLine("Database columns:");
                foreach (System.Data.DataColumn column in printLogs.Columns)
                {
                    Console.WriteLine($"  - {column.ColumnName}");
                }
                
                Console.WriteLine("\nCustom Text Database Storage Test Completed Successfully!");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"❌ Test failed: {ex.Message}");
                Console.WriteLine($"Stack trace: {ex.StackTrace}");
            }
        }
    }
}
