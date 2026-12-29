using Microsoft.Data.Sqlite;
using System;
using System.Data;
using System.IO;
using System.Collections.Generic;
using LabelPrinterApp.Models;

namespace LabelPrinterApp.Services
{
    public static class Database
    {
        private static readonly string DbPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "app.db");
        private static readonly string ConnectionString = $"Data Source={DbPath.Replace("\\\\", "/")}";

        public static void Initialize()
        {
            var firstTime = !File.Exists(DbPath);
            if (firstTime) using (File.Create(DbPath)) { }

            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();

            var cmd = conn.CreateCommand();
            cmd.CommandText = @"
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT UNIQUE NOT NULL,
                    password TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS designs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL,
                    prn_content TEXT NOT NULL,
                    width_inches REAL DEFAULT 4,
                    height_inches REAL DEFAULT 6,
                    dpmm INTEGER DEFAULT 8,
                    preview_path TEXT,
                    created_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS print_logs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    design_id INTEGER NOT NULL,
                    serial_number INTEGER NOT NULL,
                    printed_at TEXT NOT NULL,
                    is_reprint INTEGER DEFAULT 0,
                    custom_text TEXT,
                    custom_text2 TEXT,
                    imported_serial_id INTEGER,
                    FOREIGN KEY (design_id) REFERENCES designs(id)
                );
                CREATE TABLE IF NOT EXISTS imported_serials (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    serial_no TEXT NOT NULL,
                    wo_no TEXT NOT NULL DEFAULT '',
                    size TEXT NOT NULL DEFAULT '',
                    code TEXT NOT NULL DEFAULT '',
                    voltage TEXT NOT NULL DEFAULT '',
                    drum_no TEXT NOT NULL DEFAULT '',
                    length_m TEXT NOT NULL DEFAULT '',
                    year TEXT NOT NULL DEFAULT '',
                    remark TEXT NOT NULL DEFAULT '',
                    barcode TEXT NOT NULL DEFAULT '',
                    is_printed INTEGER DEFAULT 0,
                    created_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS app_settings (
                    key TEXT PRIMARY KEY,
                    value TEXT
                );
            ";
            cmd.ExecuteNonQuery();

            EnsureImportedSerialsSchema(conn);

            // Update existing databases to add is_reprint column if it doesn't exist
            try
            {
                var updateCmd = conn.CreateCommand();
                updateCmd.CommandText = "ALTER TABLE print_logs ADD COLUMN is_reprint INTEGER DEFAULT 0;";
                updateCmd.ExecuteNonQuery();
            }
            catch (SqliteException)
            {
                // Column already exists, ignore the error
            }

            // Add custom text columns if they don't exist (for database upgrades)
            try
            {
                var alterCmd = conn.CreateCommand();
                alterCmd.CommandText = "ALTER TABLE print_logs ADD COLUMN custom_text TEXT;";
                alterCmd.ExecuteNonQuery();
            }
            catch (SqliteException)
            {
                // Column already exists, ignore the error
            }

            try
            {
                var alterCmd2 = conn.CreateCommand();
                alterCmd2.CommandText = "ALTER TABLE print_logs ADD COLUMN custom_text2 TEXT;";
                alterCmd2.ExecuteNonQuery();
            }
            catch (SqliteException)
            {
                // Column already exists, ignore the error
            }

            try
            {
                var alterCmd3 = conn.CreateCommand();
                alterCmd3.CommandText = "ALTER TABLE print_logs ADD COLUMN imported_serial_id INTEGER;";
                alterCmd3.ExecuteNonQuery();
            }
            catch (SqliteException)
            {
                // Column already exists, ignore the error
            }

            // Ensure a recoverable admin login and print-only user login always exist.
            EnsureDefaultAdminUser(conn);
            EnsureDefaultPrintUser(conn);

            if (firstTime)
            {
                var sample = conn.CreateCommand();
                sample.CommandText = "INSERT INTO designs (name, prn_content, width_inches, height_inches, dpmm, created_at) VALUES (@n,@p,@w,@h,@d,@c);";
                sample.Parameters.AddWithValue("@n", "Sample ZPL with All Shortcut Codes");
                sample.Parameters.AddWithValue("@p", "^XA\n^FO50,50^A0N,35,35^FDSerial: {SERIAL}^FS\n^FO50,100^A0N,30,30^FD2-digit: {SERIAL1}^FS\n^FO50,150^A0N,30,30^FD3-digit: {SERIAL2}^FS\n^FO50,200^A0N,30,30^FD4-digit: {SERIAL3}^FS\n^FO50,250^A0N,25,25^FDDate: {DATE}^FS\n^FO50,300^A0N,25,25^FDTime: {TIME} Month: {CHAR_MM}^FS\n^FO50,350^A0N,25,25^FDCustom: {CUSTOM_TEXT}^FS\n^FO50,400^A0N,25,25^FDCustom2: {CUSTOM_TEXT2}^FS\n^XZ");
                sample.Parameters.AddWithValue("@w", 4.0);
                sample.Parameters.AddWithValue("@h", 6.0);
                sample.Parameters.AddWithValue("@d", 8);
                sample.Parameters.AddWithValue("@c", DateTime.UtcNow.ToString("o"));
                sample.ExecuteNonQuery();
            }
        }

        public static bool ValidateUser(string username, string password)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT COUNT(1) FROM users WHERE username=@u COLLATE NOCASE AND password=@p;";
            cmd.Parameters.AddWithValue("@u", username);
            cmd.Parameters.AddWithValue("@p", password);
            var count = Convert.ToInt32(cmd.ExecuteScalar());
            return count > 0;
        }

        private static void EnsureDefaultAdminUser(SqliteConnection conn)
        {
            using var updateCmd = conn.CreateCommand();
            updateCmd.CommandText = "UPDATE users SET password='admin' WHERE LOWER(username)='admin';";
            updateCmd.ExecuteNonQuery();

            using var insertCmd = conn.CreateCommand();
            insertCmd.CommandText = @"
                INSERT INTO users (username, password)
                SELECT 'admin', 'admin'
                WHERE NOT EXISTS (
                    SELECT 1 FROM users WHERE LOWER(username)='admin'
                );";
            insertCmd.ExecuteNonQuery();
        }

        private static void EnsureDefaultPrintUser(SqliteConnection conn)
        {
            using var insertCmd = conn.CreateCommand();
            insertCmd.CommandText = @"
                INSERT INTO users (username, password)
                SELECT 'user', 'user'
                WHERE NOT EXISTS (
                    SELECT 1 FROM users WHERE LOWER(username)='user'
                );";
            insertCmd.ExecuteNonQuery();
        }

        public static List<Design> GetDesigns()
        {
            var list = new List<Design>();
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT id,name,prn_content,width_inches,height_inches,dpmm,preview_path,created_at FROM designs ORDER BY datetime(created_at) DESC;";
            using var r = cmd.ExecuteReader();
            while (r.Read())
            {
                list.Add(new Design
                {
                    Id = r.GetInt32(0),
                    Name = r.GetString(1),
                    PrnContent = r.GetString(2),
                    WidthInches = r.GetDouble(3),
                    HeightInches = r.GetDouble(4),
                    Dpmm = r.GetInt32(5),
                    PreviewPath = r.IsDBNull(6) ? "" : r.GetString(6),
                    CreatedAt = DateTime.Parse(r.GetString(7))
                });
            }
            return list;
        }

        public static int SaveDesign(string name, string prn, double widthInches, double heightInches, int dpmm, int id = 0, string? previewPath = null)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            if (id == 0)
            {
                cmd.CommandText = "INSERT INTO designs (name, prn_content, width_inches, height_inches, dpmm, preview_path, created_at) VALUES (@n,@p,@w,@h,@d,@pp,@c);";
                cmd.Parameters.AddWithValue("@n", name);
                cmd.Parameters.AddWithValue("@p", prn);
                cmd.Parameters.AddWithValue("@w", widthInches);
                cmd.Parameters.AddWithValue("@h", heightInches);
                cmd.Parameters.AddWithValue("@d", dpmm);
                cmd.Parameters.AddWithValue("@pp", (object?)previewPath ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@c", DateTime.UtcNow.ToString("o"));
                cmd.ExecuteNonQuery();
                cmd.CommandText = "SELECT last_insert_rowid();";
                return Convert.ToInt32(cmd.ExecuteScalar());
            }
            else
            {
                cmd.CommandText = "UPDATE designs SET name=@n, prn_content=@p, width_inches=@w, height_inches=@h, dpmm=@d, preview_path=@pp WHERE id=@id;";
                cmd.Parameters.AddWithValue("@n", name);
                cmd.Parameters.AddWithValue("@p", prn);
                cmd.Parameters.AddWithValue("@w", widthInches);
                cmd.Parameters.AddWithValue("@h", heightInches);
                cmd.Parameters.AddWithValue("@d", dpmm);
                cmd.Parameters.AddWithValue("@pp", (object?)previewPath ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@id", id);
                cmd.ExecuteNonQuery();
                return id;
            }
        }

        public static void SaveDesignPreviewPath(int designId, string path)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "UPDATE designs SET preview_path=@p WHERE id=@id;";
            cmd.Parameters.AddWithValue("@p", path);
            cmd.Parameters.AddWithValue("@id", designId);
            cmd.ExecuteNonQuery();
        }

        public static string GetDesignPreviewPath(int designId)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT preview_path FROM designs WHERE id=@id;";
            cmd.Parameters.AddWithValue("@id", designId);
            var res = cmd.ExecuteScalar();
            return res?.ToString() ?? "";
        }

        public static string GetPrnByDesignId(int designId)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT prn_content FROM designs WHERE id=@id;";
            cmd.Parameters.AddWithValue("@id", designId);
            var res = cmd.ExecuteScalar();
            return res?.ToString() ?? "";
        }

        public static (double w, double h, int d) GetDesignSize(int designId)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT width_inches, height_inches, dpmm FROM designs WHERE id=@id;";
            cmd.Parameters.AddWithValue("@id", designId);
            using var r = cmd.ExecuteReader();
            if (r.Read()) return (r.GetDouble(0), r.GetDouble(1), r.GetInt32(2));
            return (4.0, 6.0, 8);
        }

        public static long GetLastPrintedSerial(int designId)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT MAX(serial_number) FROM print_logs WHERE design_id=@id;";
            cmd.Parameters.AddWithValue("@id", designId);
            var res = cmd.ExecuteScalar();
            if (res == DBNull.Value || res == null) return 0;
            return Convert.ToInt64(res);
        }

        public static void LogPrintedSerial(int designId, long serial, bool isReprint = false, string? customText = null, string? customText2 = null, int? importedSerialId = null)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "INSERT INTO print_logs (design_id, serial_number, printed_at, is_reprint, custom_text, custom_text2, imported_serial_id) VALUES (@d,@s,@t,@r,@ct1,@ct2,@iid);";
            cmd.Parameters.AddWithValue("@d", designId);
            cmd.Parameters.AddWithValue("@s", serial);
            cmd.Parameters.AddWithValue("@t", DateTime.UtcNow.ToString("o"));
            cmd.Parameters.AddWithValue("@r", isReprint ? 1 : 0);
            cmd.Parameters.AddWithValue("@ct1", (object?)customText ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@ct2", (object?)customText2 ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@iid", (object?)importedSerialId ?? DBNull.Value);
            cmd.ExecuteNonQuery();
        }

        public static (string? customText, string? customText2) GetCustomTextForPrintLog(int designId, long serialNumber)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT custom_text, custom_text2 FROM print_logs WHERE design_id = @d AND serial_number = @s ORDER BY printed_at DESC LIMIT 1;";
            cmd.Parameters.AddWithValue("@d", designId);
            cmd.Parameters.AddWithValue("@s", serialNumber);
            
            using var reader = cmd.ExecuteReader();
            if (reader.Read())
            {
                var customText = reader.IsDBNull(0) ? null : reader.GetString(0);
                var customText2 = reader.IsDBNull(1) ? null : reader.GetString(1);
                return (customText, customText2);
            }
            
            return (null, null);
        }

        public static void DeleteDesign(int id)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            // Delete associated print logs first to maintain referential integrity
            cmd.CommandText = "DELETE FROM print_logs WHERE design_id = @id;";
            cmd.Parameters.AddWithValue("@id", id);
            cmd.ExecuteNonQuery();
            cmd.Parameters.Clear();
            cmd.CommandText = "DELETE FROM designs WHERE id = @id;";
            cmd.Parameters.AddWithValue("@id", id);
            cmd.ExecuteNonQuery();
        }

        public static bool IsSerialPrintedInLogs(int designId, long serialNumber)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT COUNT(1) FROM print_logs WHERE design_id = @d AND serial_number = @s;";
            cmd.Parameters.AddWithValue("@d", designId);
            cmd.Parameters.AddWithValue("@s", serialNumber);
            return Convert.ToInt32(cmd.ExecuteScalar()) > 0;
        }

        public static DataTable GetPrintLogs(string? designFilter = null, string? serialFilter = null, DateTime? fromDate = null, DateTime? toDate = null)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            var sql = @"SELECT l.id as LogId, d.name as DesignName,
                        l.serial_number as Serial,
                        COALESCE(l.custom_text, '') as CustomText, COALESCE(l.custom_text2, '') as CustomText2,
                        l.printed_at as PrintedAt, CASE WHEN l.is_reprint = 1 THEN 'Reprint' ELSE 'Original' END as PrintType,
                        d.id as DesignId, l.imported_serial_id as ImportedSerialId
                        FROM print_logs l
                        JOIN designs d ON l.design_id = d.id
                        WHERE 1=1 ";
            using var cmd = conn.CreateCommand();
            if (!string.IsNullOrWhiteSpace(designFilter))
            {
                sql += " AND d.name LIKE @df ";
                cmd.Parameters.AddWithValue("@df", $"%{designFilter.Trim()}%");
            }
            if (!string.IsNullOrWhiteSpace(serialFilter))
            {
                sql += " AND CAST(l.serial_number AS TEXT) LIKE @sf ";
                cmd.Parameters.AddWithValue("@sf", $"%{serialFilter.Trim()}%");
            }
            if (fromDate.HasValue)
            {
                var utcStart = DateTime.SpecifyKind(fromDate.Value.Date, DateTimeKind.Local).ToUniversalTime();
                sql += " AND datetime(l.printed_at) >= datetime(@from) ";
                cmd.Parameters.AddWithValue("@from", utcStart.ToString("yyyy-MM-dd HH:mm:ss"));
            }
            if (toDate.HasValue)
            {
                var utcEnd = DateTime.SpecifyKind(toDate.Value.Date.AddDays(1).AddSeconds(-1), DateTimeKind.Local).ToUniversalTime();
                sql += " AND datetime(l.printed_at) <= datetime(@to) ";
                cmd.Parameters.AddWithValue("@to", utcEnd.ToString("yyyy-MM-dd HH:mm:ss"));
            }
            sql += " ORDER BY datetime(l.printed_at) DESC, l.id DESC;";
            cmd.CommandText = sql;
            var dt = new DataTable();
            dt.Columns.Add("LogId", typeof(long));
            dt.Columns.Add("DesignName", typeof(string));
            dt.Columns.Add("Serial", typeof(long));
            dt.Columns.Add("CustomText", typeof(string));
            dt.Columns.Add("CustomText2", typeof(string));
            dt.Columns.Add("PrintedAt", typeof(string));
            dt.Columns.Add("PrintType", typeof(string));
            dt.Columns.Add("DesignId", typeof(int));
            dt.Columns.Add("ImportedSerialId", typeof(int));

            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                dt.Rows.Add(
                    reader.GetInt64(0),
                    reader.IsDBNull(1) ? string.Empty : reader.GetString(1),
                    reader.GetInt64(2),
                    reader.IsDBNull(3) ? string.Empty : reader.GetString(3),
                    reader.IsDBNull(4) ? string.Empty : reader.GetString(4),
                    reader.IsDBNull(5) ? string.Empty : reader.GetString(5),
                    reader.IsDBNull(6) ? string.Empty : reader.GetString(6),
                    reader.GetInt32(7),
                    reader.IsDBNull(8) ? DBNull.Value : reader.GetInt32(8)
                );
            }
            return dt;
        }

        private static void EnsureImportedSerialsSchema(SqliteConnection conn)
        {
            var existingCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var infoCmd = conn.CreateCommand())
            {
                infoCmd.CommandText = "PRAGMA table_info(imported_serials);";
                using var reader = infoCmd.ExecuteReader();
                while (reader.Read())
                {
                    existingCols.Add(reader.GetString(1));
                }
            }

            if (!existingCols.Contains("barcode") || !existingCols.Contains("wo_no"))
            {
                using var countCmd = conn.CreateCommand();
                countCmd.CommandText = "SELECT COUNT(1) FROM imported_serials;";
                int count = Convert.ToInt32(countCmd.ExecuteScalar());
                if (count == 0)
                {
                    using var dropCmd = conn.CreateCommand();
                    dropCmd.CommandText = @"
                        DROP INDEX IF EXISTS idx_imported_serials_unique;
                        DROP INDEX IF EXISTS idx_imported_serials_composite;
                        DROP INDEX IF EXISTS idx_imported_serials_pending;
                        DROP TABLE IF EXISTS imported_serials;
                        CREATE TABLE imported_serials (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            serial_no TEXT NOT NULL,
                            wo_no TEXT NOT NULL DEFAULT '',
                            size TEXT NOT NULL DEFAULT '',
                            code TEXT NOT NULL DEFAULT '',
                            voltage TEXT NOT NULL DEFAULT '',
                            drum_no TEXT NOT NULL DEFAULT '',
                            length_m TEXT NOT NULL DEFAULT '',
                            year TEXT NOT NULL DEFAULT '',
                            remark TEXT NOT NULL DEFAULT '',
                            barcode TEXT NOT NULL DEFAULT '',
                            is_printed INTEGER DEFAULT 0,
                            created_at TEXT NOT NULL
                        );
                        CREATE UNIQUE INDEX IF NOT EXISTS idx_imported_serials_pending ON imported_serials(serial_no, wo_no, drum_no, barcode) WHERE is_printed = 0;";
                    dropCmd.ExecuteNonQuery();
                    return;
                }
            }

            var columnsToAdd = new[]
            {
                ("wo_no", "TEXT NOT NULL DEFAULT ''"),
                ("size", "TEXT NOT NULL DEFAULT ''"),
                ("code", "TEXT NOT NULL DEFAULT ''"),
                ("voltage", "TEXT NOT NULL DEFAULT ''"),
                ("drum_no", "TEXT NOT NULL DEFAULT ''"),
                ("length_m", "TEXT NOT NULL DEFAULT ''"),
                ("year", "TEXT NOT NULL DEFAULT ''"),
                ("remark", "TEXT NOT NULL DEFAULT ''"),
                ("barcode", "TEXT NOT NULL DEFAULT ''")
            };
            foreach (var (colName, colDef) in columnsToAdd)
            {
                if (!existingCols.Contains(colName))
                {
                    using var alter = conn.CreateCommand();
                    alter.CommandText = $"ALTER TABLE imported_serials ADD COLUMN {colName} {colDef};";
                    alter.ExecuteNonQuery();
                }
            }

            // Migrate legacy column values if present
            var legacyCopies = new[]
            {
                ("wo", "wo_no"),
                ("drum", "drum_no"),
                ("length", "length_m"),
                ("yom", "year"),
                ("remarks", "remark")
            };
            foreach (var (oldCol, newCol) in legacyCopies)
            {
                if (existingCols.Contains(oldCol))
                {
                    using var copyCmd = conn.CreateCommand();
                    copyCmd.CommandText = $"UPDATE imported_serials SET {newCol} = COALESCE({oldCol}, '') WHERE COALESCE({newCol}, '') = '';";
                    copyCmd.ExecuteNonQuery();
                }
            }

            using var idxCmd = conn.CreateCommand();
            idxCmd.CommandText = @"
                DROP INDEX IF EXISTS idx_imported_serials_unique;
                DROP INDEX IF EXISTS idx_imported_serials_composite;
                DROP INDEX IF EXISTS idx_imported_serials_pending;
                CREATE UNIQUE INDEX IF NOT EXISTS idx_imported_serials_pending ON imported_serials(serial_no, wo_no, drum_no, barcode) WHERE is_printed = 0;";
            idxCmd.ExecuteNonQuery();
        }

        public static List<ImportedSerialItem> GetImportedSerials(bool onlyPending = false)
        {
            var list = new List<ImportedSerialItem>();
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            var sql = @"SELECT id,
                               COALESCE(serial_no, ''),
                               COALESCE(wo_no, ''),
                               COALESCE(size, ''),
                               COALESCE(code, ''),
                               COALESCE(voltage, ''),
                               COALESCE(drum_no, ''),
                               COALESCE(length_m, ''),
                               COALESCE(year, ''),
                               COALESCE(remark, ''),
                               COALESCE(barcode, ''),
                               COALESCE(is_printed, 0),
                               created_at
                        FROM imported_serials
                        WHERE 1=1 ";
            if (onlyPending)
            {
                sql += " AND COALESCE(is_printed, 0) = 0 ";
            }
            sql += " ORDER BY id ASC;";
            cmd.CommandText = sql;

            using var r = cmd.ExecuteReader();
            while (r.Read())
            {
                list.Add(ReadImportedSerialItem(r));
            }
            return list;
        }

        public static ImportedSerialItem? GetImportedSerialById(int id)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = @"SELECT id,
                                       COALESCE(serial_no, ''),
                                       COALESCE(wo_no, ''),
                                       COALESCE(size, ''),
                                       COALESCE(code, ''),
                                       COALESCE(voltage, ''),
                                       COALESCE(drum_no, ''),
                                       COALESCE(length_m, ''),
                                       COALESCE(year, ''),
                                       COALESCE(remark, ''),
                                       COALESCE(barcode, ''),
                                       COALESCE(is_printed, 0),
                                       created_at
                                FROM imported_serials
                                WHERE id = @id
                                LIMIT 1;";
            cmd.Parameters.AddWithValue("@id", id);

            using var r = cmd.ExecuteReader();
            return r.Read() ? ReadImportedSerialItem(r) : null;
        }

        private static ImportedSerialItem ReadImportedSerialItem(SqliteDataReader r)
        {
            return new ImportedSerialItem
            {
                Id = r.GetInt32(0),
                SerialNo = r.GetString(1),
                WoNo = r.GetString(2),
                Size = r.GetString(3),
                Code = r.GetString(4),
                Voltage = r.GetString(5),
                DrumNo = r.GetString(6),
                LengthM = r.GetString(7),
                Year = r.GetString(8),
                Remark = r.GetString(9),
                Barcode = r.GetString(10),
                IsPrinted = r.GetInt32(11) == 1,
                CreatedAt = DateTime.Parse(r.GetString(12))
            };
        }

        public static bool IsImportedSerialPrinted(int importedSerialId)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT COALESCE(is_printed, 0) FROM imported_serials WHERE id = @id LIMIT 1;";
            cmd.Parameters.AddWithValue("@id", importedSerialId);
            var res = cmd.ExecuteScalar();
            return res != null && res != DBNull.Value && Convert.ToInt32(res) == 1;
        }

        public static bool HasAnyImportedSerials()
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT COUNT(1) FROM imported_serials;";
            return Convert.ToInt32(cmd.ExecuteScalar()) > 0;
        }

        public static (int inserted, int skipped) SaveImportedSerials(IEnumerable<ImportedExcelRow> items, bool replaceExisting = false)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var tx = conn.BeginTransaction();

            if (replaceExisting)
            {
                using var delCmd = conn.CreateCommand();
                delCmd.Transaction = tx;
                delCmd.CommandText = "DELETE FROM imported_serials WHERE COALESCE(is_printed, 0) = 0;";
                delCmd.ExecuteNonQuery();
            }

            int inserted = 0;
            int skipped = 0;
            string now = DateTime.UtcNow.ToString("o");

            using var insertCmd = conn.CreateCommand();
            insertCmd.Transaction = tx;
            insertCmd.CommandText = @"INSERT OR IGNORE INTO imported_serials
                (serial_no, wo_no, size, code, voltage, drum_no, length_m, year, remark, barcode, is_printed, created_at)
                VALUES (@sn, @wo, @sz, @cd, @vt, @dr, @ln, @yr, @rm, @bc, 0, @c);";
            var pSn = insertCmd.Parameters.Add("@sn", SqliteType.Text);
            var pWo = insertCmd.Parameters.Add("@wo", SqliteType.Text);
            var pSz = insertCmd.Parameters.Add("@sz", SqliteType.Text);
            var pCd = insertCmd.Parameters.Add("@cd", SqliteType.Text);
            var pVt = insertCmd.Parameters.Add("@vt", SqliteType.Text);
            var pDr = insertCmd.Parameters.Add("@dr", SqliteType.Text);
            var pLn = insertCmd.Parameters.Add("@ln", SqliteType.Text);
            var pYr = insertCmd.Parameters.Add("@yr", SqliteType.Text);
            var pRm = insertCmd.Parameters.Add("@rm", SqliteType.Text);
            var pBc = insertCmd.Parameters.Add("@bc", SqliteType.Text);
            var pCreated = insertCmd.Parameters.Add("@c", SqliteType.Text);
            insertCmd.Prepare();

            foreach (var item in items)
            {
                pSn.Value = (item.SerialNo ?? string.Empty).Trim();
                pWo.Value = (item.WoNo ?? string.Empty).Trim();
                pSz.Value = (item.Size ?? string.Empty).Trim();
                pCd.Value = (item.Code ?? string.Empty).Trim();
                pVt.Value = (item.Voltage ?? string.Empty).Trim();
                pDr.Value = (item.DrumNo ?? string.Empty).Trim();
                pLn.Value = (item.LengthM ?? string.Empty).Trim();
                pYr.Value = (item.Year ?? string.Empty).Trim();
                pRm.Value = (item.Remark ?? string.Empty).Trim();
                pBc.Value = (item.Barcode ?? string.Empty).Trim();
                pCreated.Value = now;

                int affected = insertCmd.ExecuteNonQuery();
                if (affected > 0) inserted++;
                else skipped++;
            }

            tx.Commit();
            return (inserted, skipped);
        }

        public static string? GetSetting(string key)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT value FROM app_settings WHERE key = @k LIMIT 1;";
            cmd.Parameters.AddWithValue("@k", key);
            var res = cmd.ExecuteScalar();
            return res == null || res == DBNull.Value ? null : res.ToString();
        }

        public static void SetSetting(string key, string? value)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            if (string.IsNullOrWhiteSpace(value))
            {
                cmd.CommandText = "DELETE FROM app_settings WHERE key = @k;";
                cmd.Parameters.AddWithValue("@k", key);
            }
            else
            {
                cmd.CommandText = @"INSERT INTO app_settings (key, value) VALUES (@k, @v)
                                    ON CONFLICT(key) DO UPDATE SET value = excluded.value;";
                cmd.Parameters.AddWithValue("@k", key);
                cmd.Parameters.AddWithValue("@v", value.Trim());
            }
            cmd.ExecuteNonQuery();
        }

        public static (int inserted, int alreadyPrintedSkipped) SyncLinkedExcelRows(IEnumerable<ImportedExcelRow> excelRows)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();

            var printedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var printedCmd = conn.CreateCommand())
            {
                printedCmd.CommandText = @"SELECT COALESCE(serial_no, ''), COALESCE(wo_no, ''), COALESCE(drum_no, ''), COALESCE(barcode, '')
                                           FROM imported_serials
                                           WHERE COALESCE(is_printed, 0) = 1;";
                using var r = printedCmd.ExecuteReader();
                while (r.Read())
                {
                    printedKeys.Add(BuildRowKey(r.GetString(0), r.GetString(1), r.GetString(2), r.GetString(3)));
                }
            }

            using var tx = conn.BeginTransaction();

            using (var delCmd = conn.CreateCommand())
            {
                delCmd.Transaction = tx;
                delCmd.CommandText = "DELETE FROM imported_serials WHERE COALESCE(is_printed, 0) = 0;";
                delCmd.ExecuteNonQuery();
            }

            int inserted = 0;
            int alreadyPrintedSkipped = 0;
            string now = DateTime.UtcNow.ToString("o");

            using var insertCmd = conn.CreateCommand();
            insertCmd.Transaction = tx;
            insertCmd.CommandText = @"INSERT OR IGNORE INTO imported_serials
                (serial_no, wo_no, size, code, voltage, drum_no, length_m, year, remark, barcode, is_printed, created_at)
                VALUES (@sn, @wo, @sz, @cd, @vt, @dr, @ln, @yr, @rm, @bc, 0, @c);";
            var pSn = insertCmd.Parameters.Add("@sn", SqliteType.Text);
            var pWo = insertCmd.Parameters.Add("@wo", SqliteType.Text);
            var pSz = insertCmd.Parameters.Add("@sz", SqliteType.Text);
            var pCd = insertCmd.Parameters.Add("@cd", SqliteType.Text);
            var pVt = insertCmd.Parameters.Add("@vt", SqliteType.Text);
            var pDr = insertCmd.Parameters.Add("@dr", SqliteType.Text);
            var pLn = insertCmd.Parameters.Add("@ln", SqliteType.Text);
            var pYr = insertCmd.Parameters.Add("@yr", SqliteType.Text);
            var pRm = insertCmd.Parameters.Add("@rm", SqliteType.Text);
            var pBc = insertCmd.Parameters.Add("@bc", SqliteType.Text);
            var pCreated = insertCmd.Parameters.Add("@c", SqliteType.Text);
            insertCmd.Prepare();

            foreach (var item in excelRows)
            {
                string sn = (item.SerialNo ?? string.Empty).Trim();
                string wo = (item.WoNo ?? string.Empty).Trim();
                string dr = (item.DrumNo ?? string.Empty).Trim();
                string bc = (item.Barcode ?? string.Empty).Trim();

                if (printedKeys.Contains(BuildRowKey(sn, wo, dr, bc)))
                {
                    alreadyPrintedSkipped++;
                    continue;
                }

                pSn.Value = sn;
                pWo.Value = wo;
                pSz.Value = (item.Size ?? string.Empty).Trim();
                pCd.Value = (item.Code ?? string.Empty).Trim();
                pVt.Value = (item.Voltage ?? string.Empty).Trim();
                pDr.Value = dr;
                pLn.Value = (item.LengthM ?? string.Empty).Trim();
                pYr.Value = (item.Year ?? string.Empty).Trim();
                pRm.Value = (item.Remark ?? string.Empty).Trim();
                pBc.Value = bc;
                pCreated.Value = now;

                if (insertCmd.ExecuteNonQuery() > 0)
                    inserted++;
            }

            tx.Commit();
            return (inserted, alreadyPrintedSkipped);
        }

        private static string BuildRowKey(string serialNo, string woNo, string drumNo, string barcode) =>
            $"{serialNo.Trim()}\u001F{woNo.Trim()}\u001F{drumNo.Trim()}\u001F{barcode.Trim()}";

        public static void ClearImportedSerials()
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "DELETE FROM imported_serials;";
            cmd.ExecuteNonQuery();
        }

        public static void MarkImportedSerialPrinted(int importedSerialId)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "UPDATE imported_serials SET is_printed = 1 WHERE id = @id;";
            cmd.Parameters.AddWithValue("@id", importedSerialId);
            cmd.ExecuteNonQuery();
        }

        public static DataTable GetImportedSerialReport(string? searchText = null, string? statusFilter = null)
        {
            using var conn = new SqliteConnection(ConnectionString);
            conn.Open();
            var sql = @"SELECT id as Id,
                               COALESCE(serial_no, '') as SerialNo,
                               COALESCE(wo_no, '') as WoNo,
                               COALESCE(size, '') as Size,
                               COALESCE(code, '') as Code,
                               COALESCE(voltage, '') as Voltage,
                               COALESCE(drum_no, '') as DrumNo,
                               COALESCE(length_m, '') as LengthM,
                               COALESCE(year, '') as Year,
                               COALESCE(remark, '') as Remark,
                               COALESCE(barcode, '') as Barcode,
                               CASE WHEN is_printed = 1 THEN 'Printed' ELSE 'Pending' END as Status,
                               created_at as ImportedAt
                        FROM imported_serials
                        WHERE 1=1 ";
            using var cmd = conn.CreateCommand();
            if (!string.IsNullOrWhiteSpace(searchText))
            {
                sql += @" AND (COALESCE(serial_no, '') LIKE @q
                            OR COALESCE(wo_no, '') LIKE @q
                            OR COALESCE(size, '') LIKE @q
                            OR COALESCE(code, '') LIKE @q
                            OR COALESCE(voltage, '') LIKE @q
                            OR COALESCE(drum_no, '') LIKE @q
                            OR COALESCE(length_m, '') LIKE @q
                            OR COALESCE(year, '') LIKE @q
                            OR COALESCE(remark, '') LIKE @q
                            OR COALESCE(barcode, '') LIKE @q) ";
                cmd.Parameters.AddWithValue("@q", $"%{searchText.Trim()}%");
            }
            if (string.Equals(statusFilter, "Printed", StringComparison.OrdinalIgnoreCase))
            {
                sql += " AND COALESCE(is_printed, 0) = 1 ";
            }
            else if (string.Equals(statusFilter, "Pending", StringComparison.OrdinalIgnoreCase))
            {
                sql += " AND COALESCE(is_printed, 0) = 0 ";
            }

            sql += " ORDER BY id ASC;";
            cmd.CommandText = sql;
            var dt = new DataTable();
            dt.Columns.Add("Id", typeof(long));
            dt.Columns.Add("SerialNo", typeof(string));
            dt.Columns.Add("WoNo", typeof(string));
            dt.Columns.Add("Size", typeof(string));
            dt.Columns.Add("Code", typeof(string));
            dt.Columns.Add("Voltage", typeof(string));
            dt.Columns.Add("DrumNo", typeof(string));
            dt.Columns.Add("LengthM", typeof(string));
            dt.Columns.Add("Year", typeof(string));
            dt.Columns.Add("Remark", typeof(string));
            dt.Columns.Add("Barcode", typeof(string));
            dt.Columns.Add("Status", typeof(string));
            dt.Columns.Add("ImportedAt", typeof(string));

            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                dt.Rows.Add(
                    reader.GetInt64(0),
                    reader.GetString(1),
                    reader.GetString(2),
                    reader.GetString(3),
                    reader.GetString(4),
                    reader.GetString(5),
                    reader.GetString(6),
                    reader.GetString(7),
                    reader.GetString(8),
                    reader.GetString(9),
                    reader.GetString(10),
                    reader.GetString(11),
                    reader.GetString(12)
                );
            }
            return dt;
        }
    }
}
