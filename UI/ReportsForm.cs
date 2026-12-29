using System;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using LabelPrinterApp.Services;

namespace LabelPrinterApp.UI
{
    public class ReportsForm : UserControl
    {
        public event Action? ReprintCompleted;

        private TabControl reportTabs = new TabControl();
        private TabPage tpPrintLogs = null!;
        private TabPage tpImportedSerials = null!;

        // ── Tab 1: Print Logs controls ────────────────────────────────────────
        private TextBox txtDesignFilter = new TextBox();
        private TextBox txtSerialFilter = new TextBox();
        private DateTimePicker dtpFromDate = new DateTimePicker();
        private DateTimePicker dtpToDate = new DateTimePicker();
        private CheckBox chkEnableDateFilter = new CheckBox();
        private Button btnToday = new Button();
        private Button btnLastWeek = new Button();
        private Button btnLastMonth = new Button();
        private Button btnSearch = new Button();
        private Button btnReprint = new Button();
        private Button btnExportExcel = new Button();
        private Button btnExportStats = new Button();
        private Button btnClearFilters = new Button();
        private ComboBox cboPrinter = new ComboBox();
        private Button btnRefreshPrinters = new Button();
        private Label lblPrinterStatus = new Label();
        private Label lblInfo = new Label();
        private DataGridView grid = new DataGridView();

        // ── Tab 2: Imported Data controls ─────────────────────────────────────
        private TextBox txtImportedSearch = new TextBox();
        private ComboBox cboStatusFilter = new ComboBox();
        private Button btnImportedSearch = new Button();
        private Button btnImportedClear = new Button();
        private Button btnExportImported = new Button();
        private Label lblImportedInfo = new Label();
        private DataGridView gridImported = new DataGridView();

        public ReportsForm()
        {
            Dock = DockStyle.Fill;
            BackColor = Color.FromArgb(244, 246, 249);
            Font = new Font("Segoe UI", 9f, FontStyle.Regular);

            reportTabs.Dock = DockStyle.Fill;
            reportTabs.Padding = new Point(10, 5);

            tpPrintLogs = new TabPage("Print Logs") { Padding = new Padding(6), BackColor = Color.FromArgb(244, 246, 249) };
            tpImportedSerials = new TabPage("Imported Data") { Padding = new Padding(6), BackColor = Color.FromArgb(244, 246, 249) };

            BuildPrintLogsTab();
            BuildImportedSerialsTab();

            reportTabs.TabPages.Add(tpPrintLogs);
            reportTabs.TabPages.Add(tpImportedSerials);
            reportTabs.SelectedIndexChanged += (s, e) => {
                if (reportTabs.SelectedTab == tpImportedSerials)
                {
                    RefreshImportedGrid();
                }
                else if (reportTabs.SelectedTab == tpPrintLogs)
                {
                    RefreshGrid();
                }
            };

            Controls.Add(reportTabs);

            LoadPrinters();
            this.Load += (s, e) => {
                RefreshGrid();
                RefreshImportedGrid();
            };
        }

        private void BuildPrintLogsTab()
        {
            var card = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };

            var topTable = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 175,
                Padding = new Padding(12, 10, 12, 8),
                BackColor = Color.FromArgb(248, 250, 252),
                ColumnCount = 8,
                RowCount = 5,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink
            };
            topTable.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110)); // Col 0: label
            topTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 28f));  // Col 1: input
            topTable.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92));  // Col 2: label
            topTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 28f));  // Col 3: input
            topTable.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 95));  // Col 4: button
            topTable.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 118)); // Col 5: button
            topTable.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130)); // Col 6: action
            topTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 44f));  // Col 7: status/filler
            for (int i = 0; i < 5; i++) topTable.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var lblD = new Label { Text = "Filter Design:", Anchor = AnchorStyles.Left, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText, Margin = new Padding(0, 6, 4, 6) };
            txtDesignFilter.Dock = DockStyle.Fill;
            txtDesignFilter.PlaceholderText = "Enter design name...";
            txtDesignFilter.Margin = new Padding(2, 4, 8, 4);
            txtDesignFilter.KeyDown += (s, e) => {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; RefreshGrid(); }
            };

            var lblS = new Label { Text = "Filter Serial:", Anchor = AnchorStyles.Left, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText, Margin = new Padding(0, 6, 4, 6) };
            txtSerialFilter.Dock = DockStyle.Fill;
            txtSerialFilter.PlaceholderText = "Enter serial number...";
            txtSerialFilter.Margin = new Padding(2, 4, 8, 4);
            txtSerialFilter.KeyDown += (s, e) => {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; RefreshGrid(); }
            };

            btnSearch = new Button { Text = "Search", Dock = DockStyle.Fill, Height = 28, Margin = new Padding(2, 3, 6, 3) };
            StyleAccentButton(btnSearch, AppInfo.BrandColors.SecondaryBlue);
            btnSearch.Click += (s, e) => RefreshGrid();

            btnClearFilters = new Button { Text = "Clear All", Dock = DockStyle.Fill, Height = 28, Margin = new Padding(2, 3, 6, 3) };
            StyleSecondaryButton(btnClearFilters);
            btnClearFilters.Click += (s, e) => ClearAllFilters();

            btnReprint = new Button { Text = "Reprint Selected", Dock = DockStyle.Fill, Height = 28, Margin = new Padding(2, 3, 2, 3) };
            StyleAccentButton(btnReprint, AppInfo.BrandColors.PrimaryTeal);
            btnReprint.Click += (s, e) => ReprintSelected();

            // Row 1: Date filters
            chkEnableDateFilter = new CheckBox { Text = "Date Filter", Anchor = AnchorStyles.Left, AutoSize = true, Checked = false, Margin = new Padding(0, 5, 4, 5) };
            chkEnableDateFilter.CheckedChanged += (s, e) => {
                dtpFromDate.Enabled = chkEnableDateFilter.Checked;
                dtpToDate.Enabled = chkEnableDateFilter.Checked;
                RefreshGrid();
            };

            var lblFromDate = new Label { Text = "From:", Anchor = AnchorStyles.Right, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText, Margin = new Padding(0, 6, 4, 6) };
            dtpFromDate = new DateTimePicker
            {
                Format = DateTimePickerFormat.Short,
                Dock = DockStyle.Fill,
                Value = DateTime.Now.AddDays(-30),
                Enabled = false,
                Margin = new Padding(2, 4, 8, 4)
            };
            dtpFromDate.ValueChanged += (s, e) => { if (chkEnableDateFilter.Checked) RefreshGrid(); };

            var lblToDate = new Label { Text = "To Date:", Anchor = AnchorStyles.Left, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText, Margin = new Padding(0, 6, 4, 6) };
            dtpToDate = new DateTimePicker
            {
                Format = DateTimePickerFormat.Short,
                Dock = DockStyle.Fill,
                Value = DateTime.Now,
                Enabled = false,
                Margin = new Padding(2, 4, 8, 4)
            };
            dtpToDate.ValueChanged += (s, e) => { if (chkEnableDateFilter.Checked) RefreshGrid(); };

            btnToday = new Button { Text = "Today", Dock = DockStyle.Fill, Height = 26, Margin = new Padding(2, 3, 6, 3) };
            StyleSecondaryButton(btnToday);
            btnToday.Click += (s, e) => SetDateFilter(DateTime.Now.Date, DateTime.Now.Date);

            btnLastWeek = new Button { Text = "Last 7 Days", Dock = DockStyle.Fill, Height = 26, Margin = new Padding(2, 3, 6, 3) };
            StyleSecondaryButton(btnLastWeek);
            btnLastWeek.Click += (s, e) => SetDateFilter(DateTime.Now.AddDays(-7).Date, DateTime.Now.Date);

            btnLastMonth = new Button { Text = "Last 30 Days", Dock = DockStyle.Fill, Height = 26, Margin = new Padding(2, 3, 2, 3) };
            StyleSecondaryButton(btnLastMonth);
            btnLastMonth.Click += (s, e) => SetDateFilter(DateTime.Now.AddDays(-30).Date, DateTime.Now.Date);

            // Row 2: Printer & Exports
            var lblPrinter = new Label { Text = "Select Printer:", Anchor = AnchorStyles.Left, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText, Margin = new Padding(0, 6, 4, 6) };
            cboPrinter.DropDownStyle = ComboBoxStyle.DropDownList;
            cboPrinter.Dock = DockStyle.Fill;
            cboPrinter.Margin = new Padding(2, 4, 8, 4);

            btnRefreshPrinters = new Button { Text = "Refresh", Dock = DockStyle.Fill, Height = 28, Margin = new Padding(2, 3, 8, 3) };
            StyleSecondaryButton(btnRefreshPrinters);
            btnRefreshPrinters.Click += (s, e) => LoadPrinters();

            lblPrinterStatus.Text = "Loading printers...";
            lblPrinterStatus.ForeColor = AppInfo.BrandColors.SecondaryBlue;
            lblPrinterStatus.AutoSize = true;
            lblPrinterStatus.Anchor = AnchorStyles.Left;
            lblPrinterStatus.Font = new Font("Segoe UI", 8.25f);

            btnExportExcel = new Button { Text = "Export Excel", Dock = DockStyle.Fill, Height = 28, Margin = new Padding(2, 3, 6, 3) };
            StyleSecondaryButton(btnExportExcel);
            btnExportExcel.Click += (s, e) => ExportToExcel();

            btnExportStats = new Button { Text = "Export w/ Stats", Dock = DockStyle.Fill, Height = 28, Margin = new Padding(2, 3, 6, 3) };
            StyleSecondaryButton(btnExportStats);
            btnExportStats.Click += (s, e) => ExportToExcelWithStats();

            lblInfo = new Label
            {
                Text = "Showing 0 records",
                Anchor = AnchorStyles.Left,
                AutoSize = true,
                ForeColor = AppInfo.BrandColors.LightGray,
                Font = new Font("Segoe UI", 8.5f),
                Margin = new Padding(2, 4, 0, 2)
            };

            var printerToolTip = new ToolTip();
            printerToolTip.SetToolTip(cboPrinter, "Select the printer to use for reprinting labels from the reports");
            printerToolTip.SetToolTip(btnRefreshPrinters, "Refresh the list of available printers");

            // Row 0
            topTable.Controls.Add(lblD, 0, 0);
            topTable.Controls.Add(txtDesignFilter, 1, 0);
            topTable.Controls.Add(lblS, 2, 0);
            topTable.Controls.Add(txtSerialFilter, 3, 0);
            topTable.Controls.Add(btnSearch, 4, 0);
            topTable.Controls.Add(btnClearFilters, 5, 0);
            topTable.Controls.Add(btnReprint, 6, 0);

            // Row 1
            topTable.Controls.Add(chkEnableDateFilter, 0, 1);
            var dateFromRow = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = new Padding(0) };
            dateFromRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            dateFromRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            dateFromRow.Controls.Add(lblFromDate, 0, 0);
            dateFromRow.Controls.Add(dtpFromDate, 1, 0);
            topTable.Controls.Add(dateFromRow, 1, 1);
            topTable.Controls.Add(lblToDate, 2, 1);
            topTable.Controls.Add(dtpToDate, 3, 1);
            topTable.Controls.Add(btnToday, 4, 1);
            topTable.Controls.Add(btnLastWeek, 5, 1);
            topTable.Controls.Add(btnLastMonth, 6, 1);

            // Row 2
            topTable.Controls.Add(lblPrinter, 0, 2);
            topTable.Controls.Add(cboPrinter, 1, 2);
            topTable.Controls.Add(btnRefreshPrinters, 2, 2);
            topTable.Controls.Add(lblPrinterStatus, 3, 2);
            topTable.Controls.Add(btnExportExcel, 4, 2);
            topTable.SetColumnSpan(btnExportStats, 2);
            topTable.Controls.Add(btnExportStats, 5, 2);

            // Row 3: Record count summary
            topTable.SetColumnSpan(lblInfo, 8);
            topTable.Controls.Add(lblInfo, 0, 3);

            var divider = new Panel { Dock = DockStyle.Top, Height = 1, BackColor = Color.FromArgb(226, 232, 240) };

            var gridPanel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(8), BackColor = Color.White };
            ConfigureStyledGrid(grid);
            grid.CellFormatting += GridLogs_CellFormatting;
            grid.DataError += (sender, e) => {
                System.Diagnostics.Debug.WriteLine($"DataGridView error at row {e.RowIndex}, column {e.ColumnIndex}: {e.Exception?.Message}");
                e.Cancel = false;
            };
            gridPanel.Controls.Add(grid);

            card.Controls.Add(gridPanel);
            card.Controls.Add(divider);
            card.Controls.Add(topTable);

            tpPrintLogs.Controls.Add(card);
        }

        private void BuildImportedSerialsTab()
        {
            var card = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };

            var filterBar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 76,
                Padding = new Padding(12, 10, 12, 8),
                BackColor = Color.FromArgb(248, 250, 252),
                ColumnCount = 6,
                RowCount = 2
            };
            filterBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 60));   // Search label
            filterBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));  // Search input
            filterBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 54));   // Status label
            filterBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));  // Status combo
            filterBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 86));   // Search btn
            filterBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));  // Export btn
            filterBar.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            filterBar.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));

            var lblSearch = new Label { Text = "Search:", Anchor = AnchorStyles.Left, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText };
            txtImportedSearch = new TextBox { PlaceholderText = "S.NO, WO NO, SIZE, CODE, DRUM NO, BARCODE...", Dock = DockStyle.Fill, Margin = new Padding(2, 3, 8, 3) };
            txtImportedSearch.KeyDown += (s, e) => {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    RefreshImportedGrid();
                }
            };

            var lblStatus = new Label { Text = "Status:", Anchor = AnchorStyles.Left, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText };
            cboStatusFilter = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Margin = new Padding(2, 3, 8, 3) };
            cboStatusFilter.Items.AddRange(new object[] { "All", "Pending", "Printed" });
            cboStatusFilter.SelectedIndex = 0;
            cboStatusFilter.SelectedIndexChanged += (s, e) => RefreshImportedGrid();

            btnImportedSearch = new Button { Text = "Search", Dock = DockStyle.Fill, Margin = new Padding(2, 2, 6, 2) };
            StyleAccentButton(btnImportedSearch, AppInfo.BrandColors.SecondaryBlue);
            btnImportedSearch.Click += (s, e) => RefreshImportedGrid();

            btnExportImported = new Button { Text = "Export Excel", Dock = DockStyle.Fill, Margin = new Padding(2, 2, 0, 2) };
            StyleAccentButton(btnExportImported, AppInfo.BrandColors.PrimaryTeal);
            btnExportImported.Click += (s, e) => ExportImportedSerialsToExcel();

            btnImportedClear = new Button { Text = "Clear Filters", Dock = DockStyle.Fill, Margin = new Padding(2, 2, 0, 0) };
            StyleSecondaryButton(btnImportedClear);
            btnImportedClear.Click += (s, e) => {
                txtImportedSearch.Clear();
                cboStatusFilter.SelectedIndex = 0;
                RefreshImportedGrid();
            };

            lblImportedInfo = new Label
            {
                Text = "Showing 0 imported rows",
                Anchor = AnchorStyles.Left,
                AutoSize = true,
                ForeColor = AppInfo.BrandColors.LightGray,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular)
            };

            filterBar.Controls.Add(lblSearch, 0, 0);
            filterBar.Controls.Add(txtImportedSearch, 1, 0);
            filterBar.Controls.Add(lblStatus, 2, 0);
            filterBar.Controls.Add(cboStatusFilter, 3, 0);
            filterBar.Controls.Add(btnImportedSearch, 4, 0);
            filterBar.Controls.Add(btnExportImported, 5, 0);

            filterBar.SetColumnSpan(lblImportedInfo, 5);
            filterBar.Controls.Add(lblImportedInfo, 0, 1);
            filterBar.Controls.Add(btnImportedClear, 5, 1);

            var divider = new Panel { Dock = DockStyle.Top, Height = 1, BackColor = Color.FromArgb(226, 232, 240) };

            var gridPanel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(8), BackColor = Color.White };
            ConfigureStyledGrid(gridImported);
            gridImported.CellFormatting += GridImported_CellFormatting;

            gridPanel.Controls.Add(gridImported);

            card.Controls.Add(gridPanel);
            card.Controls.Add(divider);
            card.Controls.Add(filterBar);

            tpImportedSerials.Controls.Add(card);
        }

        private static void ConfigureStyledGrid(DataGridView dgv)
        {
            dgv.Dock = DockStyle.Fill;
            dgv.BackgroundColor = Color.White;
            dgv.BorderStyle = BorderStyle.None;
            dgv.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            dgv.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
            dgv.GridColor = Color.FromArgb(230, 235, 240);
            dgv.AllowUserToAddRows = false;
            dgv.AllowUserToDeleteRows = false;
            dgv.AllowUserToResizeRows = false;
            dgv.ReadOnly = true;
            dgv.RowHeadersVisible = false;
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgv.MultiSelect = false;
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.DisplayedCells;
            dgv.ScrollBars = ScrollBars.Both;
            dgv.EnableHeadersVisualStyles = false;
            dgv.Font = new Font("Segoe UI", 8.75f, FontStyle.Regular);

            dgv.ColumnHeadersDefaultCellStyle.BackColor = AppInfo.BrandColors.PrimaryTeal;
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgv.ColumnHeadersDefaultCellStyle.SelectionBackColor = AppInfo.BrandColors.PrimaryTeal;
            dgv.ColumnHeadersDefaultCellStyle.SelectionForeColor = Color.White;
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            dgv.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False;
            dgv.ColumnHeadersHeight = 34;

            dgv.DefaultCellStyle.ForeColor = AppInfo.BrandColors.DarkText;
            dgv.DefaultCellStyle.SelectionBackColor = Color.FromArgb(224, 242, 241);
            dgv.DefaultCellStyle.SelectionForeColor = AppInfo.BrandColors.DarkText;
            dgv.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            dgv.DefaultCellStyle.Padding = new Padding(4, 5, 4, 5);
            dgv.RowTemplate.MinimumHeight = 28;
            dgv.AlternatingRowsDefaultCellStyle.BackColor = AppInfo.BrandColors.BackgroundLight;
            typeof(DataGridView)
                .GetProperty("DoubleBuffered", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
                ?.SetValue(dgv, true);
            dgv.DataError += (sender, e) => {
                System.Diagnostics.Debug.WriteLine($"DataGridView error at row {e.RowIndex}, column {e.ColumnIndex}: {e.Exception?.Message}");
                e.Cancel = false;
            };
        }

        private static void StyleAccentButton(Button btn, Color backgroundColor)
        {
            btn.FlatStyle = FlatStyle.Flat;
            btn.FlatAppearance.BorderSize = 0;
            btn.BackColor = backgroundColor;
            btn.ForeColor = Color.White;
            btn.Font = new Font("Segoe UI", 8.75f, FontStyle.Bold);
            btn.Cursor = Cursors.Hand;
        }

        private static void StyleSecondaryButton(Button btn)
        {
            btn.FlatStyle = FlatStyle.Flat;
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btn.BackColor = Color.FromArgb(248, 250, 252);
            btn.ForeColor = AppInfo.BrandColors.DarkText;
            btn.Font = new Font("Segoe UI", 8.5f, FontStyle.Regular);
            btn.Cursor = Cursors.Hand;
        }

        private void RefreshImportedGrid()
        {
            string? status = cboStatusFilter.SelectedItem?.ToString();
            if (status == "All") status = null;

            DataTable dt = Database.GetImportedSerialReport(txtImportedSearch.Text, status);
            gridImported.DataSource = null;
            gridImported.Columns.Clear();
            gridImported.DataSource = dt;
            FormatImportedGridColumns();

            int total = dt.Rows.Count;
            int printed = 0;
            int pending = 0;
            foreach (DataRow row in dt.Rows)
            {
                if (string.Equals(row["Status"]?.ToString(), "Printed", StringComparison.OrdinalIgnoreCase))
                    printed++;
                else
                    pending++;
            }

            lblImportedInfo.Text = $"Showing {total} imported rows (Pending: {pending}, Printed: {printed})";
        }

        private static void ConfigureColumn(DataGridViewColumn? col, string header, float fillWeight, int? displayIndex = null, DataGridViewContentAlignment? align = null)
        {
            if (col == null) return;
            col.HeaderText = header;
            col.FillWeight = fillWeight;
            if (displayIndex.HasValue)
                col.DisplayIndex = displayIndex.Value;
            if (align.HasValue)
                col.DefaultCellStyle.Alignment = align.Value;
        }

        private void FormatImportedGridColumns()
        {
            if (gridImported.DataSource == null) return;

            try
            {
                gridImported.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;

                if (gridImported.Columns["Id"] is DataGridViewColumn idCol)
                    idCol.Visible = false;

                ConfigureColumn(gridImported.Columns["SerialNo"], "S.NO", 5, align: DataGridViewContentAlignment.MiddleCenter);
                ConfigureColumn(gridImported.Columns["WoNo"], "WO NO", 7);
                ConfigureColumn(gridImported.Columns["Size"], "SIZE", 8);
                ConfigureColumn(gridImported.Columns["Code"], "CODE", 7);
                ConfigureColumn(gridImported.Columns["Voltage"], "VOLTAGE", 7);
                ConfigureColumn(gridImported.Columns["DrumNo"], "DRUM NO", 9);
                ConfigureColumn(gridImported.Columns["LengthM"], "LENGTH(M)", 7);
                ConfigureColumn(gridImported.Columns["Year"], "YEAR", 6, align: DataGridViewContentAlignment.MiddleCenter);
                ConfigureColumn(gridImported.Columns["Remark"], "REMARK", 11);
                ConfigureColumn(gridImported.Columns["Barcode"], "BARCODE", 18);
                ConfigureColumn(gridImported.Columns["Status"], "Status", 6, align: DataGridViewContentAlignment.MiddleCenter);
                ConfigureColumn(gridImported.Columns["ImportedAt"], "Imported At", 9);

                gridImported.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.DisplayedCells;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error formatting imported grid columns: {ex.Message}");
                gridImported.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
            }
        }

        private static void GridLogs_CellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
        {
            if (sender is not DataGridView dgv || e.RowIndex < 0) return;

            string colName = dgv.Columns[e.ColumnIndex].Name;
            if (colName == "PrintedAt" && e.Value != null && DateTime.TryParse(e.Value.ToString(), out DateTime dt))
            {
                e.Value = dt.ToLocalTime().ToString("dd/MM/yyyy HH:mm:ss");
                e.FormattingApplied = true;
            }
            else if (colName == "PrintType" && e.Value != null)
            {
                string val = e.Value.ToString() ?? "";
                e.CellStyle!.ForeColor = val == "Reprint" ? Color.FromArgb(180, 83, 9) : Color.DarkGreen;
                e.CellStyle.Font = new Font("Segoe UI", 8.75f, FontStyle.Bold);
            }
        }

        private static void GridImported_CellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
        {
            if (sender is not DataGridView dgv || e.RowIndex < 0) return;

            string colName = dgv.Columns[e.ColumnIndex].Name;
            if (colName == "Status" && e.Value != null)
            {
                string val = e.Value.ToString() ?? "";
                if (val == "Printed")
                {
                    e.CellStyle!.ForeColor = Color.DarkGreen;
                    e.CellStyle.Font = new Font("Segoe UI", 8.75f, FontStyle.Bold);
                }
                else
                {
                    e.CellStyle!.ForeColor = Color.FromArgb(180, 83, 9);
                    e.CellStyle.Font = new Font("Segoe UI", 8.75f, FontStyle.Bold);
                }
            }
            else if (colName == "ImportedAt" && e.Value != null && DateTime.TryParse(e.Value.ToString(), out DateTime dt))
            {
                e.Value = dt.ToLocalTime().ToString("dd/MM/yyyy HH:mm");
                e.FormattingApplied = true;
            }
        }

        private void RefreshGrid()
        {
            string? serialFilter = string.IsNullOrWhiteSpace(txtSerialFilter.Text) ? null : txtSerialFilter.Text.Trim();

            DateTime? fromDate = null;
            DateTime? toDate = null;

            if (chkEnableDateFilter.Checked)
            {
                fromDate = dtpFromDate.Value.Date;
                toDate = dtpToDate.Value.Date;

                if (fromDate > toDate)
                {
                    MessageBox.Show("From Date cannot be later than To Date.", "Invalid Date Range",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            DataTable dt = Database.GetPrintLogs(
                string.IsNullOrWhiteSpace(txtDesignFilter.Text) ? null : txtDesignFilter.Text,
                serialFilter,
                fromDate,
                toDate
            );
            grid.DataSource = null;
            grid.Columns.Clear();
            grid.DataSource = dt;

            FormatGridColumns(dt);
            UpdateRecordCountInfo();
        }

        private void UpdateRecordCountInfo()
        {
            var recordCount = (grid.DataSource as DataTable)?.Rows.Count ?? 0;
            var filterStatus = chkEnableDateFilter.Checked
                ? $" (Filtered: {dtpFromDate.Value:dd/MM/yyyy} - {dtpToDate.Value:dd/MM/yyyy})"
                : "";

            lblInfo.Text = $"Showing {recordCount} records{filterStatus}";
        }

        private void ClearAllFilters()
        {
            txtDesignFilter.Clear();
            txtSerialFilter.Clear();
            chkEnableDateFilter.Checked = false;
            dtpFromDate.Value = DateTime.Now.AddDays(-30);
            dtpToDate.Value = DateTime.Now;
            RefreshGrid();
        }

        private void SetDateFilter(DateTime fromDate, DateTime toDate)
        {
            chkEnableDateFilter.Checked = true;
            dtpFromDate.Enabled = true;
            dtpToDate.Enabled = true;
            dtpFromDate.Value = fromDate;
            dtpToDate.Value = toDate;
            RefreshGrid();
        }

        public void RefreshLogs()
        {
            RefreshGrid();
            if (reportTabs.SelectedTab == tpImportedSerials)
                RefreshImportedGrid();
        }

        private void LoadPrinters()
        {
            cboPrinter.Items.Clear();
            lblPrinterStatus.Text = "Loading printers...";
            lblPrinterStatus.ForeColor = AppInfo.BrandColors.SecondaryBlue;

            try
            {
                var printers = PrintingService.GetAvailablePrinters();
                if (printers.Count == 0)
                {
                    cboPrinter.Items.Add("No printers found");
                    cboPrinter.SelectedIndex = 0;
                    lblPrinterStatus.Text = "No printers detected. Install a printer driver.";
                    lblPrinterStatus.ForeColor = Color.Red;
                    return;
                }

                foreach (var printer in printers)
                {
                    cboPrinter.Items.Add(printer);
                }

                string preferred = PrintingService.SelectPreferredPrinter(printers);
                int idx = cboPrinter.Items.IndexOf(preferred);
                cboPrinter.SelectedIndex = idx >= 0 ? idx : 0;

                string activePrinter = cboPrinter.SelectedItem?.ToString() ?? printers[0];
                string status = PrintingService.GetPrinterStatus(activePrinter);
                lblPrinterStatus.Text = $"{printers.Count} printer(s) — {status}";
                lblPrinterStatus.ForeColor = (status.Contains("Error", StringComparison.OrdinalIgnoreCase) || status.Contains("Offline", StringComparison.OrdinalIgnoreCase))
                    ? Color.Red
                    : status.Contains("Warning", StringComparison.OrdinalIgnoreCase)
                        ? Color.FromArgb(180, 83, 9)
                        : Color.DarkGreen;
            }
            catch (Exception ex)
            {
                cboPrinter.Items.Add("Error loading printers");
                cboPrinter.SelectedIndex = 0;
                lblPrinterStatus.Text = $"Error: {ex.Message}";
                lblPrinterStatus.ForeColor = Color.Red;
            }
        }

        private void ReprintSelected()
        {
            if (grid.SelectedRows.Count == 0)
            {
                MessageBox.Show("Please select a row to reprint.");
                return;
            }

            var selectedPrinter = cboPrinter.SelectedItem?.ToString();
            if (string.IsNullOrWhiteSpace(selectedPrinter) || selectedPrinter == "No printers found" || selectedPrinter == "Error loading printers")
            {
                MessageBox.Show("Please select a valid printer before reprinting.");
                return;
            }

            var row = grid.SelectedRows[0];
            var designId = Convert.ToInt32(row.Cells["DesignId"].Value);
            var serial = Convert.ToInt64(row.Cells["Serial"].Value);
            var designName = row.Cells["DesignName"].Value?.ToString() ?? "Unknown";

            var customText = row.Cells["CustomText"].Value?.ToString() ?? "";
            var customText2 = row.Cells["CustomText2"].Value?.ToString() ?? "";

            int? importedSerialId = null;
            if (row.Cells["ImportedSerialId"]?.Value != null && row.Cells["ImportedSerialId"].Value != DBNull.Value)
            {
                importedSerialId = Convert.ToInt32(row.Cells["ImportedSerialId"].Value);
            }
            var importedItem = importedSerialId.HasValue ? Database.GetImportedSerialById(importedSerialId.Value) : null;

            try
            {
                var prnTemplate = Database.GetPrnByDesignId(designId);
                var designSize = Database.GetDesignSize(designId);
                var prn = ShortcutCodeService.ReplaceShortcutCodes(
                    prnTemplate,
                    serial,
                    null,
                    customText,
                    customText2,
                    importedItem?.SerialNo,
                    null,
                    importedItem);

                bool success = PrintingService.PrintLabel(selectedPrinter, prn, designSize.w, designSize.h, designSize.d, PrintOutputMode.PreviewGraphics);
                if (success)
                {
                    Database.LogPrintedSerial(designId, serial, isReprint: true, customText, customText2, importedSerialId);

                    MessageBox.Show($"Successfully reprinted serial {serial} for design '{designName}' to printer '{selectedPrinter}'");

                    RefreshGrid();
                    ReprintCompleted?.Invoke();
                }
                else
                {
                    MessageBox.Show($"Failed to reprint serial {serial} to printer '{selectedPrinter}'. Please check if printer is available.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error during reprint: {ex.Message}");
            }
        }

        private void ExportToExcel()
        {
            var dataTable = grid.DataSource as DataTable;
            if (dataTable == null || dataTable.Rows.Count == 0)
            {
                MessageBox.Show("No data to export. Please run a search first.", "Export Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                var filePath = ExcelExportService.ExportToExcel(dataTable, "PrintReports", "Print Reports");
                PromptOpenExportedFile(filePath, $"Report exported successfully to:\n{filePath}\n\nWould you like to open the file?");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Export failed: {ex.Message}", "Export Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ExportToExcelWithStats()
        {
            var dataTable = grid.DataSource as DataTable;
            if (dataTable == null || dataTable.Rows.Count == 0)
            {
                MessageBox.Show("No data to export. Please run a search first.", "Export Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                var designFilter = string.IsNullOrWhiteSpace(txtDesignFilter.Text) ? null : txtDesignFilter.Text;
                var serialFilter = string.IsNullOrWhiteSpace(txtSerialFilter.Text) ? null : txtSerialFilter.Text.Trim();

                DateTime? fromDate = chkEnableDateFilter.Checked ? dtpFromDate.Value.Date : null;
                DateTime? toDate = chkEnableDateFilter.Checked ? dtpToDate.Value.Date : null;

                var filePath = ExcelExportService.ExportPrintReportsWithStats(dataTable, designFilter, serialFilter, fromDate, toDate);
                PromptOpenExportedFile(filePath, $"Report with statistics exported successfully to:\n{filePath}\n\nThis file contains both the data and statistical analysis.\n\nWould you like to open the file?");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Export failed: {ex.Message}", "Export Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ExportImportedSerialsToExcel()
        {
            var dataTable = gridImported.DataSource as DataTable;
            if (dataTable == null || dataTable.Rows.Count == 0)
            {
                MessageBox.Show("No imported rows to export.", "Export Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                var filePath = ExcelExportService.ExportToExcel(dataTable, $"ImportedData_{DateTime.Now:yyyyMMdd_HHmmss}", "Imported Data");
                PromptOpenExportedFile(filePath, $"Imported Data report exported successfully to:\n{filePath}\n\nWould you like to open the file?");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Export failed: {ex.Message}", "Export Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private static void PromptOpenExportedFile(string? filePath, string promptMessage)
        {
            if (string.IsNullOrEmpty(filePath)) return;

            var result = MessageBox.Show(promptMessage, "Export Successful", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (result == DialogResult.Yes)
            {
                try
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = filePath,
                        UseShellExecute = true
                    });
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Could not open file: {ex.Message}", "File Open Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private void FormatGridColumns(DataTable dt)
        {
            if (grid.DataSource == null) return;

            try
            {
                grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
                bool hasCustomText1 = dt.AsEnumerable().Any(r => !string.IsNullOrWhiteSpace(r["CustomText"]?.ToString()));
                bool hasCustomText2 = dt.AsEnumerable().Any(r => !string.IsNullOrWhiteSpace(r["CustomText2"]?.ToString()));

                ConfigureColumn(grid.Columns["LogId"], "Log ID", 8, 0, DataGridViewContentAlignment.MiddleCenter);
                ConfigureColumn(grid.Columns["DesignName"], "Design", 14, 1);
                ConfigureColumn(grid.Columns["Serial"], "Serial Number", 16, 2);

                if (grid.Columns["CustomText"] is DataGridViewColumn customTextCol)
                {
                    customTextCol.Visible = hasCustomText1;
                    ConfigureColumn(customTextCol, "WO NO", 10, 3);
                }

                if (grid.Columns["CustomText2"] is DataGridViewColumn customText2Col)
                {
                    customText2Col.Visible = hasCustomText2;
                    ConfigureColumn(customText2Col, "BARCODE", 22, 4);
                }

                ConfigureColumn(grid.Columns["PrintedAt"], "Printed At", 18, 5);
                ConfigureColumn(grid.Columns["PrintType"], "Type", 10, 6, DataGridViewContentAlignment.MiddleCenter);

                if (grid.Columns["DesignId"] is DataGridViewColumn designIdCol)
                    designIdCol.Visible = false;

                if (grid.Columns["ImportedSerialId"] is DataGridViewColumn importedIdCol)
                    importedIdCol.Visible = false;

                grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.DisplayedCells;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error formatting grid columns: {ex.Message}");
                grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
            }
        }
    }
}
