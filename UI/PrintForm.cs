using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Drawing;
using LabelPrinterApp.Models;
using LabelPrinterApp.Services;

namespace LabelPrinterApp.UI
{
    public class PrintForm : UserControl
    {
        public event Action? PrintCompleted;
        
        private ComboBox cboDesign;
        private ComboBox cboPrinter;
        private ComboBox cboPrintMode;
        private TextBox txtQuantity;
        private Button btnPreview;
        private Button btnPrint;
        private Button btnRefreshPrinters;
        private Label lblPrinterStatus;
        private HighQualityPreviewBox pbPreview;
        private Button btnRotateLeft;
        private Button btnRotateRight;
        private Button btnResetRotation;
        private Label lblRotationAngle;
        private Label lblLabelSize = new Label();
        private Label lblPrinterDevice = null!;
        private ToolTip _deviceInfoToolTip = new ToolTip();
        private DataGridView dgvLabelTable = null!;
        private Button btnImport = null!;
        private Button btnLinkExcel = null!;
        private Button btnSyncExcel = null!;
        private Button btnUnlinkExcel = null!;
        private Label lblTableStatus = null!;
        private readonly List<ImportedSerialItem> _importedSerials = new List<ImportedSerialItem>();
        private readonly bool _isAdmin;
        private bool _hasImportedSerials => _importedSerials.Count > 0;
        private bool _suppressSelectionPreview = false;
        private FileSystemWatcher? _excelWatcher;
        private readonly System.Windows.Forms.Timer _excelSyncDebounceTimer = new System.Windows.Forms.Timer { Interval = 700 };
        private string? _linkedExcelPath;
        private bool _isSyncingExcel = false;
        private bool _pendingResync = false;
        private const string LINKED_EXCEL_SETTING_KEY = "linked_excel_path";
        private int previewRotationAngle = 0; // Default to 0 degrees (0, 90, 180, 270)
        private bool hasAutoReset = false; // Track if auto-reset has been performed

        public PrintForm(bool isAdmin = true)
        {
            _isAdmin = isAdmin;
            Dock = DockStyle.Fill;
            BackColor = Color.FromArgb(244, 246, 249);
            Font = new Font("Segoe UI", 9f, FontStyle.Regular);
            Padding = new Padding(8);

            // TableLayoutPanel for left panel
            var leftTable = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(12, 10, 12, 10),
                ColumnCount = 3,
                RowCount = 7,
                BackColor = Color.White
            };
            leftTable.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96));  // label col
            leftTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));  // main input col
            leftTable.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 76));  // refresh button col
            for (int i = 0; i < 7; i++) leftTable.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var toolTip = new ToolTip();

            var lblDesign = new Label { Text = "Select Design:", Anchor = AnchorStyles.Left, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText, Margin = new Padding(0, 6, 4, 6) };
            cboDesign = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Margin = new Padding(0, 4, 0, 4) };
            cboDesign.SelectedIndexChanged += async (s,e)=> {
                await UpdatePreviewAsync();
                // Trigger auto-reset when design is selected
                AutoResetRotation();
                FocusQuantity();
            };
            leftTable.Controls.Add(lblDesign, 0, 0);
            leftTable.SetColumnSpan(cboDesign, 2);
            leftTable.Controls.Add(cboDesign, 1, 0);

            var lblPrinter = new Label { Text = "Select Printer:", Anchor = AnchorStyles.Left, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText, Margin = new Padding(0, 6, 4, 6) };
            cboPrinter = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, DropDownWidth = 340, Dock = DockStyle.Fill, Margin = new Padding(0, 4, 6, 4) };
            cboPrinter.SelectedIndexChanged += (s, e) => UpdatePrinterDeviceInfo();
            btnRefreshPrinters = new Button { Text = "Refresh", Dock = DockStyle.Fill, Height = 25, Margin = new Padding(0, 3, 0, 3) };
            StyleSecondaryButton(btnRefreshPrinters);
            btnRefreshPrinters.Click += (s,e) => { LoadPrinters(); FocusQuantity(); };
            leftTable.Controls.Add(lblPrinter, 0, 1);
            leftTable.Controls.Add(cboPrinter, 1, 1);
            leftTable.Controls.Add(btnRefreshPrinters, 2, 1);

            lblPrinterStatus = new Label
            {
                Text = "Loading printers...",
                ForeColor = AppInfo.BrandColors.SecondaryBlue,
                AutoSize = true,
                MaximumSize = new Size(255, 0),
                Anchor = AnchorStyles.Left,
                Font = new Font("Segoe UI", 8f),
                Margin = new Padding(0, 0, 0, 6)
            };
            leftTable.SetColumnSpan(lblPrinterStatus, 2);
            leftTable.Controls.Add(lblPrinterStatus, 1, 2);

            var lblPrintMode = new Label { Text = "Print Mode:", Anchor = AnchorStyles.Left, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText, Margin = new Padding(0, 6, 4, 6) };
            cboPrintMode = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Margin = new Padding(0, 4, 0, 4) };
            cboPrintMode.Items.AddRange(new object[]
            {
                "Label Preview Graphics (All Printers)",
                "RAW Direct (ZPL / TSPL)"
            });
            cboPrintMode.SelectedIndex = 0;
            cboPrintMode.SelectedIndexChanged += (s, e) => UpdatePrinterDeviceInfo();
            toolTip.SetToolTip(cboPrintMode,
                "Label Preview Graphics: Renders the label preview image and sends it as graphics to ANY printer (TSC, Zebra, Epson, HP, PDF).\nRAW Direct: Sends raw PRN code directly.");
            leftTable.Controls.Add(lblPrintMode, 0, 3);
            leftTable.SetColumnSpan(cboPrintMode, 2);
            leftTable.Controls.Add(cboPrintMode, 1, 3);

            var lblQuantity = new Label { Text = "Quantity:", Anchor = AnchorStyles.Left, AutoSize = true, ForeColor = AppInfo.BrandColors.DarkText, Margin = new Padding(0, 7, 4, 6) };
            txtQuantity = new TextBox
            {
                Text = "1",
                PlaceholderText = "Enter quantity (e.g., 10)...",
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 9.5f),
                Margin = new Padding(0, 4, 0, 6)
            };
            txtQuantity.KeyPress += (s, e) => {
                if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
                    e.Handled = true;
            };
            txtQuantity.KeyDown += async (s, e) => {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    await ExecutePrintAsync();
                }
            };
            toolTip.SetToolTip(txtQuantity, "Enter number of labels to print (e.g., 10) and press Enter or click Print.");
            leftTable.Controls.Add(lblQuantity, 0, 4);
            leftTable.SetColumnSpan(txtQuantity, 2);
            leftTable.Controls.Add(txtQuantity, 1, 4);

            var buttonRow = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Height = 36,
                Margin = new Padding(0, 8, 0, 4)
            };
            buttonRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48f));
            buttonRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52f));
            buttonRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            btnPreview = new Button { Text = "Preview", Dock = DockStyle.Fill, Margin = new Padding(0, 0, 5, 0) };
            StyleAccentButton(btnPreview, AppInfo.BrandColors.SecondaryBlue);
            btnPreview.Click += async (s,e)=> {
                await UpdatePreviewAsync();
                AutoResetRotation(); // Auto-reset when preview button is clicked
                FocusQuantity();
            };
            btnPrint = new Button { Text = "Print", Dock = DockStyle.Fill, Margin = new Padding(5, 0, 0, 0) };
            StyleAccentButton(btnPrint, AppInfo.BrandColors.PrimaryTeal);
            btnPrint.Click += BtnPrint_Click;
            buttonRow.Controls.Add(btnPreview, 0, 0);
            buttonRow.Controls.Add(btnPrint, 1, 0);

            leftTable.SetColumnSpan(buttonRow, 3);
            leftTable.Controls.Add(buttonRow, 0, 5);

            lblLabelSize.Text = "Label Size: —";
            lblLabelSize.ForeColor = AppInfo.BrandColors.LightGray;
            lblLabelSize.Font = new Font("Segoe UI", 8.5f, FontStyle.Regular);
            lblLabelSize.AutoSize = true;
            lblLabelSize.Anchor = AnchorStyles.Left;
            lblLabelSize.Margin = new Padding(0, 6, 0, 0);
            leftTable.SetColumnSpan(lblLabelSize, 3);
            leftTable.Controls.Add(lblLabelSize, 0, 6);

            // Create a card container for the left side that contains header, form table, and logo
            var leftContainer = new Panel
            {
                Dock = DockStyle.Left,
                Width = 385,
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };

            var leftHeader = CreateCardHeader("Print Settings");
            
            // Add Viros logo and license/device info to bottom left corner
            var logoPictureBox = new HighQualityPreviewBox
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Cursor = Cursors.Hand,
                ShowCardFrame = false,
                Image = LogoService.GetLogo()
            };

            string deviceSerial = DeviceInfoService.GetDeviceSerialNumber();

            _deviceInfoToolTip.SetToolTip(logoPictureBox,
                $"Viros Label Print Software - KEI Industry Ltd.\nS/N: {AppInfo.LicenseSerialNumber}\nExpiry Date: {AppInfo.LicenseExpiryDate:dd-MM-yyyy}\nDevice S/N: {deviceSerial}");

            var licenseInfoPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 64,
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(8, 4, 8, 4)
            };

            var rowLicense = new Panel
            {
                Dock = DockStyle.Top,
                Height = 19,
                BackColor = Color.Transparent
            };

            var lblLicenseSerial = new Label
            {
                Text = $"S/N: {AppInfo.LicenseSerialNumber}",
                Dock = DockStyle.Left,
                AutoSize = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                ForeColor = AppInfo.BrandColors.DarkText
            };

            var lblLicenseExpiry = new Label
            {
                Text = $"Expiry: {AppInfo.LicenseExpiryDate:dd-MM-yyyy}",
                Dock = DockStyle.Right,
                AutoSize = true,
                TextAlign = ContentAlignment.MiddleRight,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                ForeColor = DateTime.Now.Date > AppInfo.LicenseExpiryDate ? Color.DarkRed : AppInfo.BrandColors.PrimaryTeal
            };

            rowLicense.Controls.Add(lblLicenseSerial);
            rowLicense.Controls.Add(lblLicenseExpiry);

            var lblDeviceSerial = new Label
            {
                Text = $"Device S/N: {deviceSerial}",
                Dock = DockStyle.Top,
                Height = 18,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 8f, FontStyle.Regular),
                ForeColor = AppInfo.BrandColors.DarkText
            };
            _deviceInfoToolTip.SetToolTip(lblDeviceSerial, $"PC Hardware / BIOS Serial Number: {deviceSerial}");

            lblPrinterDevice = new Label
            {
                Text = "Printer: Detecting...",
                Dock = DockStyle.Top,
                Height = 18,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 8f, FontStyle.Regular),
                ForeColor = AppInfo.BrandColors.SecondaryBlue
            };

            licenseInfoPanel.Controls.Add(lblPrinterDevice);
            licenseInfoPanel.Controls.Add(lblDeviceSerial);
            licenseInfoPanel.Controls.Add(rowLicense);

            var licenseTopDivider = new Panel
            {
                Dock = DockStyle.Top,
                Height = 1,
                BackColor = Color.FromArgb(226, 232, 240)
            };

            var logoImageHost = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Padding = new Padding(0, 4, 0, 6)
            };
            logoImageHost.Controls.Add(logoPictureBox);

            // Position license + device + printer info below the logo at bottom of the left container
            var logoPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 146,
                BackColor = Color.White,
                Padding = new Padding(12, 4, 12, 8)
            };
            logoPanel.Controls.Add(logoImageHost);
            logoPanel.Controls.Add(licenseInfoPanel);
            logoPanel.Controls.Add(licenseTopDivider);
            
            leftContainer.Controls.Add(leftTable);
            leftContainer.Controls.Add(leftHeader);
            leftContainer.Controls.Add(logoPanel);

            // Right area containing reduced-width Preview card and 3-column Table card
            var right = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10, 0, 0, 0), BackColor = Color.Transparent };
            
            // Create a toolbar for rotation controls
            var previewToolbar = new Panel 
            { 
                Dock = DockStyle.Top, 
                Height = 40, 
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(10, 5, 10, 5)
            };

            var lblPreviewTitle = new Label
            {
                Text = "Label Preview",
                Left = 10,
                Top = 5,
                Width = 90,
                Height = 30,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = AppInfo.BrandColors.DarkText
            };
            
            // Create rotation buttons
            btnRotateLeft = new Button 
            { 
                Text = "↶ 90°", 
                Width = 58, 
                Height = 28, 
                Left = 102,
                Top = 6
            };
            StyleSecondaryButton(btnRotateLeft);
            btnRotateLeft.Click += (s, e) => RotatePreview(-90);
            
            btnRotateRight = new Button 
            { 
                Text = "↷ 90°", 
                Width = 58, 
                Height = 28, 
                Left = 164,
                Top = 6
            };
            StyleSecondaryButton(btnRotateRight);
            btnRotateRight.Click += (s, e) => RotatePreview(90);
            
            btnResetRotation = new Button 
            { 
                Text = "Reset", 
                Width = 52, 
                Height = 28, 
                Left = 226,
                Top = 6
            };
            StyleSecondaryButton(btnResetRotation);
            btnResetRotation.Click += (s, e) => ResetPreviewRotation();
            
            // Add rotation angle display label
            lblRotationAngle = new Label
            {
                Text = "0°", // Default display shows 0 degrees
                Width = 34,
                Height = 28,
                Left = 282,
                Top = 6,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                ForeColor = AppInfo.BrandColors.PrimaryTeal
            };
            
            // Add tooltip for rotation buttons
            var rotationToolTip = new ToolTip();
            rotationToolTip.SetToolTip(btnRotateLeft, "Rotate preview 90° counter-clockwise");
            rotationToolTip.SetToolTip(btnRotateRight, "Rotate preview 90° clockwise");
            rotationToolTip.SetToolTip(btnResetRotation, "Reset preview rotation to 0° (default)");
            rotationToolTip.SetToolTip(lblRotationAngle, "Current preview rotation angle");
            
            previewToolbar.Controls.Add(lblPreviewTitle);
            previewToolbar.Controls.Add(btnRotateLeft);
            previewToolbar.Controls.Add(btnRotateRight);
            previewToolbar.Controls.Add(btnResetRotation);
            previewToolbar.Controls.Add(lblRotationAngle);
            previewToolbar.Controls.Add(CreateBottomDivider());
            
            var previewPanel = new Panel { 
                Dock = DockStyle.Fill, 
                BackColor = Color.FromArgb(241, 245, 249), 
                Padding = new Padding(8),
                AutoScroll = false
            };
            pbPreview = new HighQualityPreviewBox 
            { 
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(241, 245, 249),
                Cursor = Cursors.Hand
            };
            var previewZoomTip = new ToolTip();
            previewZoomTip.SetToolTip(pbPreview, "Double-click to view full-size label preview");
            pbPreview.DoubleClick += (s, e) => ShowFullSizePreview();
            
            // Add resize handler for better preview fitting
            previewPanel.Resize += (s, e) => pbPreview.Invalidate();
            previewPanel.Controls.Add(pbPreview);
            
            var previewContainer = new Panel
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 5, 0),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };
            previewContainer.Controls.Add(previewPanel);
            previewContainer.Controls.Add(previewToolbar);

            // Create 3-column table container alongside the reduced-width preview
            var tableContainer = new Panel
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(5, 0, 0, 0),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };

            var tableHeader = new Panel
            {
                Dock = DockStyle.Top,
                Height = 40,
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(12, 6, 10, 6)
            };
            var lblTableTitle = new Label
            {
                Text = "Imported Data List",
                Dock = DockStyle.Left,
                Width = 140,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = AppInfo.BrandColors.DarkText
            };

            btnImport = new Button
            {
                Text = "Import",
                Dock = DockStyle.Right,
                Width = 68,
                Visible = _isAdmin,
                Enabled = _isAdmin
            };
            StyleAccentButton(btnImport, AppInfo.BrandColors.PrimaryTeal);
            if (_isAdmin)
                btnImport.Click += BtnImport_Click;

            btnLinkExcel = new Button
            {
                Text = "Link Excel",
                Dock = DockStyle.Right,
                Width = 94,
                Visible = _isAdmin,
                Enabled = _isAdmin
            };
            StyleAccentButton(btnLinkExcel, AppInfo.BrandColors.SecondaryBlue);
            if (_isAdmin)
                btnLinkExcel.Click += BtnLinkExcel_Click;

            btnSyncExcel = new Button
            {
                Text = "Sync",
                Dock = DockStyle.Right,
                Width = 56,
                Enabled = false
            };
            StyleSecondaryButton(btnSyncExcel);
            btnSyncExcel.Click += async (s, e) => await SyncLinkedExcelAsync(isAutoSync: false);

            btnUnlinkExcel = new Button
            {
                Text = "Unlink",
                Dock = DockStyle.Right,
                Width = 60,
                Visible = false
            };
            StyleSecondaryButton(btnUnlinkExcel);
            if (_isAdmin)
                btnUnlinkExcel.Click += BtnUnlinkExcel_Click;

            var tableToolTip = new ToolTip();
            tableToolTip.SetToolTip(btnImport, "Open Import Modal to import Excel / CSV rows");
            tableToolTip.SetToolTip(btnLinkExcel, "Link an Excel/CSV file for automatic loading whenever you save it");
            tableToolTip.SetToolTip(btnSyncExcel, "Sync data from the linked Excel file now");
            tableToolTip.SetToolTip(btnUnlinkExcel, "Remove the linked Excel file");

            var hdrSp1 = new Panel { Dock = DockStyle.Right, Width = 5, Visible = _isAdmin };
            var hdrSp2 = new Panel { Dock = DockStyle.Right, Width = 5, Visible = _isAdmin };
            var hdrSp3 = new Panel { Dock = DockStyle.Right, Width = 5 };

            tableHeader.Controls.Add(lblTableTitle);
            tableHeader.Controls.Add(btnImport);
            tableHeader.Controls.Add(hdrSp1);
            tableHeader.Controls.Add(btnLinkExcel);
            tableHeader.Controls.Add(hdrSp2);
            tableHeader.Controls.Add(btnSyncExcel);
            tableHeader.Controls.Add(hdrSp3);
            tableHeader.Controls.Add(btnUnlinkExcel);
            tableHeader.Controls.Add(CreateBottomDivider());

            var tableFooter = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 28,
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(10, 0, 10, 0)
            };
            var topFooterDivider = new Panel
            {
                Dock = DockStyle.Top,
                Height = 1,
                BackColor = Color.FromArgb(226, 232, 240)
            };
            lblTableStatus = new Label
            {
                Text = "Click Import to load Excel data",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Regular),
                ForeColor = AppInfo.BrandColors.LightGray
            };
            tableFooter.Controls.Add(lblTableStatus);
            tableFooter.Controls.Add(topFooterDivider);

            var tablePanel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Padding = new Padding(8)
            };
            dgvLabelTable = CreateImportedDataTable();
            dgvLabelTable.CellValueNeeded += DgvLabelTable_CellValueNeeded;
            dgvLabelTable.SelectionChanged += async (s, e) => {
                if (!_suppressSelectionPreview && _hasImportedSerials && dgvLabelTable.SelectedRows.Count > 0)
                {
                    await UpdatePreviewAsync();
                    AutoResetRotation();
                }
            };
            tablePanel.Controls.Add(dgvLabelTable);

            tableContainer.Controls.Add(tablePanel);
            tableContainer.Controls.Add(tableHeader);
            tableContainer.Controls.Add(tableFooter);

            var rightSplit = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.Transparent
            };
            rightSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 38f));
            rightSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 62f));
            rightSplit.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            rightSplit.Controls.Add(previewContainer, 0, 0);
            rightSplit.Controls.Add(tableContainer, 1, 0);

            right.Controls.Add(rightSplit);

            Controls.Add(right);
            Controls.Add(leftContainer);

            InitializeLinkedExcel();
            LoadImportedSerials();
            LoadDesigns();
            LoadPrinters();
            
            // Ensure auto-reset is triggered and table starts unselected after initial load
            this.Load += (s, e) => {
                ClearTableSelection();
                if (!string.IsNullOrWhiteSpace(_linkedExcelPath) && File.Exists(_linkedExcelPath))
                {
                    _ = SyncLinkedExcelAsync(isAutoSync: true);
                }
                var timer = new System.Windows.Forms.Timer { Interval = 200 };
                timer.Tick += (ts, te) => {
                    timer.Stop();
                    ClearTableSelection();
                    AutoResetRotation(); // Trigger initial auto-reset
                    FocusQuantity();
                };
                timer.Start();
            };
        }

        private void LoadPrinters()
        {
            string? previousSelection = cboPrinter.SelectedItem?.ToString();
            cboPrinter.Items.Clear();
            lblPrinterStatus.Text = "Loading printers...";
            lblPrinterStatus.ForeColor = Color.Blue;
            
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

                string preferred = !string.IsNullOrWhiteSpace(previousSelection) &&
                                   printers.Any(p => string.Equals(p, previousSelection, StringComparison.OrdinalIgnoreCase))
                    ? printers.First(p => string.Equals(p, previousSelection, StringComparison.OrdinalIgnoreCase))
                    : PrintingService.SelectPreferredPrinter(printers);

                int idx = cboPrinter.Items.IndexOf(preferred);
                cboPrinter.SelectedIndex = idx >= 0 ? idx : 0;
            }
            catch (Exception ex)
            {
                cboPrinter.Items.Clear();
                cboPrinter.Items.Add($"Error loading printers");
                cboPrinter.SelectedIndex = 0;
                lblPrinterStatus.Text = $"Error: {ex.Message}";
                lblPrinterStatus.ForeColor = Color.Red;
            }
            finally
            {
                UpdatePrinterDeviceInfo();
            }
        }

        private PrintOutputMode GetSelectedPrintMode()
        {
            if (cboPrintMode != null && cboPrintMode.SelectedIndex == 1)
                return PrintOutputMode.RawDirect;
            return PrintOutputMode.PreviewGraphics;
        }

        private void UpdatePrinterDeviceInfo()
        {
            if (lblPrinterDevice == null || cboPrinter == null)
                return;

            string selected = cboPrinter.SelectedItem?.ToString() ?? string.Empty;
            if (string.IsNullOrWhiteSpace(selected) ||
                selected.Contains("No printers found", StringComparison.OrdinalIgnoreCase) ||
                selected.Contains("Error loading printers", StringComparison.OrdinalIgnoreCase))
            {
                lblPrinterDevice.Text = "Printer: Not connected";
                lblPrinterDevice.ForeColor = Color.DarkRed;
                _deviceInfoToolTip.SetToolTip(lblPrinterDevice, "No printer selected.");
                return;
            }

            string status = PrintingService.GetPrinterStatus(selected);
            string modeTag = GetSelectedPrintMode() == PrintOutputMode.PreviewGraphics
                ? "Graphics Mode"
                : "RAW Mode";
            lblPrinterStatus.Text = $"{status} • {modeTag}";

            if (status.Contains("Error", StringComparison.OrdinalIgnoreCase) ||
                status.Contains("Offline", StringComparison.OrdinalIgnoreCase))
                lblPrinterStatus.ForeColor = Color.Red;
            else if (status.Contains("Warning", StringComparison.OrdinalIgnoreCase))
                lblPrinterStatus.ForeColor = Color.FromArgb(180, 83, 9);
            else
                lblPrinterStatus.ForeColor = Color.DarkGreen;

            var (portName, driverName) = PrintingService.GetPrinterDeviceInfo(selected);
            string portPart = string.IsNullOrWhiteSpace(portName) ? "Unknown Port" : portName;
            lblPrinterDevice.Text = $"Printer: {selected} ({portPart})";
            lblPrinterDevice.ForeColor = AppInfo.BrandColors.SecondaryBlue;

            string driverLine = string.IsNullOrWhiteSpace(driverName) ? "" : $"\nDriver: {driverName}";
            _deviceInfoToolTip.SetToolTip(lblPrinterDevice, $"Selected Printer: {selected}\nPort / Device: {portPart}{driverLine}\nMode: {modeTag}\nStatus: {status}");
        }

        private void LoadDesigns()
        {
            cboDesign.Items.Clear();
            foreach (var d in Database.GetDesigns())
            {
                cboDesign.Items.Add(new ComboItem { Id = d.Id, Text = $"{d.Name} (#{d.Id})" });
            }
            if (cboDesign.Items.Count > 0) 
            {
                cboDesign.SelectedIndex = 0;
                // Trigger preview update after selection
                _ = UpdatePreviewAsync();
                // Auto-reset when designs are loaded
                AutoResetRotation();
            }
            else
            {
                // Show no design message if no designs available
                pbPreview.Image?.Dispose();
                pbPreview.Image = CreateNoPreviewImage();
            }
        }

        public void RefreshDesigns()
        {
            LoadDesigns();
        }

        private void LoadImportedSerials()
        {
            _importedSerials.Clear();

            _suppressSelectionPreview = true;
            dgvLabelTable.RowCount = 0;

            var rows = Database.GetImportedSerials(onlyPending: true);
            _importedSerials.AddRange(rows);
            dgvLabelTable.RowCount = _importedSerials.Count;
            dgvLabelTable.Invalidate();

            string linkedSuffix = string.IsNullOrWhiteSpace(_linkedExcelPath)
                ? ""
                : $" | Linked: {Path.GetFileName(_linkedExcelPath)}";

            if (_importedSerials.Count > 0)
            {
                dgvLabelTable.ClearSelection();
                if (dgvLabelTable.CurrentCell != null)
                    dgvLabelTable.CurrentCell = null;
                lblTableStatus.Text = $"{_importedSerials.Count:N0} pending rows{linkedSuffix}";
                lblTableStatus.ForeColor = AppInfo.BrandColors.PrimaryTeal;
            }
            else if (Database.HasAnyImportedSerials())
            {
                lblTableStatus.Text = $"All imported rows printed{linkedSuffix}";
                lblTableStatus.ForeColor = AppInfo.BrandColors.PrimaryTeal;
            }
            else
            {
                lblTableStatus.Text = string.IsNullOrWhiteSpace(_linkedExcelPath)
                    ? "Click Link Excel or Import to load data"
                    : $"Linked: {Path.GetFileName(_linkedExcelPath)} (0 rows)";
                lblTableStatus.ForeColor = AppInfo.BrandColors.LightGray;
            }

            _suppressSelectionPreview = false;
            if (IsHandleCreated)
            {
                BeginInvoke(new Action(ClearTableSelection));
            }
        }

        private void DgvLabelTable_CellValueNeeded(object? sender, DataGridViewCellValueEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _importedSerials.Count)
                return;

            var item = _importedSerials[e.RowIndex];
            e.Value = e.ColumnIndex switch
            {
                0 => item.SerialNo,
                1 => item.WoNo,
                2 => item.Size,
                3 => item.Code,
                4 => item.Voltage,
                5 => item.DrumNo,
                6 => item.LengthM,
                7 => item.Year,
                8 => item.Remark,
                9 => item.Barcode,
                _ => string.Empty
            };
        }

        private void ClearTableSelection()
        {
            _suppressSelectionPreview = true;
            dgvLabelTable.ClearSelection();
            if (dgvLabelTable.CurrentCell != null)
                dgvLabelTable.CurrentCell = null;
            _suppressSelectionPreview = false;
        }

        private class ComboItem { public int Id; public string Text=""; public override string ToString()=>Text; }
        private int SelectedDesignId => (cboDesign.SelectedItem as ComboItem)?.Id ?? 0;

        private async Task UpdatePreviewAsync()
        {
            // Reset rotation to default 0 degrees when loading new preview
            previewRotationAngle = 0;
            UpdateRotationLabel();
            
            if (SelectedDesignId == 0) 
            {
                SetPreviewImage(CreateNoPreviewImage());
                lblLabelSize.Text = "Label Size: —";
                lblLabelSize.ForeColor = Color.DarkSlateGray;
                return;
            }
            
            long fallbackStart = Database.GetLastPrintedSerial(SelectedDesignId) + 1;
            var prnTemplate = Database.GetPrnByDesignId(SelectedDesignId);
            
            var customDate = DateTime.Now;
            var activeRow = GetSelectedImportedSerial() ?? (_importedSerials.Count > 0 ? _importedSerials[0] : null);
            string prn;
            if (activeRow != null)
            {
                long rowSerial = ParseSerialNumber(activeRow.SerialNo, fallbackStart);
                int rowIndex = dgvLabelTable.SelectedRows.Count > 0 ? dgvLabelTable.SelectedRows[0].Index + 1 : 1;
                prn = ShortcutCodeService.ReplaceShortcutCodes(
                    prnTemplate,
                    rowSerial,
                    customDate,
                    activeRow.WoNo,
                    activeRow.Barcode,
                    activeRow.SerialNo,
                    rowIndex.ToString(),
                    activeRow);
            }
            else
            {
                prn = ShortcutCodeService.ReplaceShortcutCodes(prnTemplate, fallbackStart, customDate);
            }
            
            await RenderPrnPreviewAsync(prn);
        }

        private async Task RenderPrnPreviewAsync(string prn)
        {
            if (SelectedDesignId == 0) return;

            var size = Database.GetDesignSize(SelectedDesignId);
            var (renderW, renderH) = GetEffectiveZplDimensions(prn, size.w, size.h, size.d);
            double wMm = Math.Round(size.w * 25.4, 1);
            double hMm = Math.Round(size.h * 25.4, 1);
            lblLabelSize.Text = $"Label Size: {wMm} mm × {hMm} mm  ({size.w:F1}\" × {size.h:F1}\")";
            lblLabelSize.ForeColor = Color.DarkGreen;

            // First, try to use uploaded preview image
            var previewPath = Database.GetDesignPreviewPath(SelectedDesignId);
            if (!string.IsNullOrWhiteSpace(previewPath) && System.IO.File.Exists(previewPath))
            {
                SetPreviewImage(FileHelper.LoadImageSafely(previewPath));
                return;
            }

            // Second, try ZPL rendering if it's ZPL format
            var type = PrnDetector.Detect(prn);
            if (type == PrnType.ZPL)
            {
                try
                {
                    var img = await PreviewService.RenderZplToImageAsync(prn, renderW, renderH, size.d);
                    if (img != null)
                    {
                        SetPreviewImage(img);
                        return;
                    }
                }
                catch (Exception ex)
                {
                    // Don't show error message, just fall back to text preview
                    System.Diagnostics.Debug.WriteLine($"ZPL preview failed: {ex.Message}");
                }
            }

            // Fallback: Create a better-formatted text preview
            SetPreviewImage(CreateFormattedPreview(prn, type));
            
            // Apply the default rotation to the newly loaded preview
            ApplyRotationToPreview();
        }

        private Image CreateNoPreviewImage()
        {
            // Create a larger, better proportioned preview
            var bmp = new Bitmap(600, 400);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.White);
            
            // Draw border
            using var borderPen = new Pen(Color.LightGray, 2);
            g.DrawRectangle(borderPen, 1, 1, bmp.Width - 3, bmp.Height - 3);
            
            using var titleFont = new Font("Arial", 20, FontStyle.Bold);
            using var textFont = new Font("Arial", 14);
            
            string message = "No Design Selected";
            string subMessage = "Please select a design to preview the label";
            
            var titleSize = g.MeasureString(message, titleFont);
            var textSize = g.MeasureString(subMessage, textFont);
            
            g.DrawString(message, titleFont, Brushes.DarkGray, 
                (bmp.Width - titleSize.Width) / 2, (bmp.Height - titleSize.Height) / 2 - 30);
            g.DrawString(subMessage, textFont, Brushes.Gray, 
                (bmp.Width - textSize.Width) / 2, (bmp.Height - textSize.Height) / 2 + 20);
                
            return bmp;
        }

        private Image CreateFormattedPreview(string prn, PrnType type)
        {
            // Create a larger, better quality preview
            var bmp = new Bitmap(600, 400);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.White);
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            
            // Draw border
            using var borderPen = new Pen(Color.Black, 2);
            g.DrawRectangle(borderPen, 1, 1, bmp.Width - 3, bmp.Height - 3);
            
            // Draw header with better styling
            using var headerFont = new Font("Arial", 16, FontStyle.Bold);
            using var contentFont = new Font("Consolas", 10);
            
            string header = type == PrnType.ZPL 
                ? "Label Preview - ZPL Format" 
                : $"Label Preview - {type} Format";
            var headerColor = type == PrnType.ZPL ? Brushes.DarkBlue : Brushes.DarkGreen;
            g.DrawString(header, headerFont, headerColor, 15, 15);
            
            // Add serial number info if available
            var serialMatch = System.Text.RegularExpressions.Regex.Match(prn, @"Serial.*?(\d+)");
            if (serialMatch.Success)
            {
                using var serialFont = new Font("Arial", 12, FontStyle.Italic);
                string serialInfo = $"Serial Number: {serialMatch.Groups[1].Value}";
                g.DrawString(serialInfo, serialFont, Brushes.Blue, 15, 45);
            }
            
            // Draw formatted content with better layout
            string content = FormatPrnForDisplay(prn, type);
            var contentRect = new RectangleF(15, 70, bmp.Width - 30, bmp.Height - 85);
            g.DrawString(content, contentFont, Brushes.Black, contentRect);
            
            return bmp;
        }

        private string FormatPrnForDisplay(string prn, PrnType type)
        {
            if (string.IsNullOrWhiteSpace(prn))
                return "No PRN code available";
                
            switch (type)
            {
                case PrnType.ZPL:
                    return FormatZplForDisplay(prn);
                case PrnType.EPL:
                    return "EPL Format Detected\n\nPreview not available for EPL.\nPlease upload a preview image in Design tab.";
                case PrnType.CPCL:
                    return "CPCL Format Detected\n\nPreview not available for CPCL.\nPlease upload a preview image in Design tab.";
                case PrnType.TSPL:
                    return "TSPL Format Detected\n\nPreview not available for TSPL.\nPlease upload a preview image in Design tab.";
                case PrnType.DPL:
                    return "DPL Format Detected\n\nPreview not available for DPL.\nPlease upload a preview image in Design tab.";
                default:
                    return $"Unknown Format\n\nRaw PRN Code:\n{prn.Substring(0, Math.Min(prn.Length, 200))}...";
            }
        }

        private string FormatZplForDisplay(string zpl)
        {
            var lines = zpl.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            var formatted = new System.Text.StringBuilder();
            
            formatted.AppendLine("ZPL Code Preview:");
            formatted.AppendLine("(Live preview via Labelary API failed)");
            formatted.AppendLine();
            
            // Show key ZPL information
            var keyInfo = new System.Text.StringBuilder();
            foreach (var line in lines)
            {
                var trimmedLine = line.Trim();
                if (trimmedLine.StartsWith("^FD") && !trimmedLine.Contains("{"))
                {
                    // Show field data
                    var data = trimmedLine.Substring(3).Replace("^FS", "");
                    keyInfo.AppendLine($"Text: {data}");
                }
                else if (trimmedLine.StartsWith("^FD") && trimmedLine.Contains("Serial"))
                {
                    keyInfo.AppendLine($"Field: {trimmedLine.Substring(3).Replace("^FS", "")}");
                }
                else if (trimmedLine.StartsWith("^PW"))
                {
                    keyInfo.AppendLine($"Print Width: {trimmedLine.Substring(3)} dots");
                }
                else if (trimmedLine.StartsWith("^LL"))
                {
                    keyInfo.AppendLine($"Label Length: {trimmedLine.Substring(3)} dots");
                }
            }
            
            if (keyInfo.Length > 0)
            {
                formatted.AppendLine("Label Information:");
                formatted.Append(keyInfo.ToString());
                formatted.AppendLine();
            }
            
            formatted.AppendLine("ZPL Commands:");
            foreach (var line in lines.Take(8)) // Show first 8 lines
            {
                var trimmedLine = line.Trim();
                if (!string.IsNullOrWhiteSpace(trimmedLine))
                {
                    formatted.AppendLine($"  {trimmedLine}");
                }
            }
            
            if (lines.Length > 8)
            {
                formatted.AppendLine("  ...");
                formatted.AppendLine($"  ({lines.Length - 8} more commands)");
            }
            
            return formatted.ToString();
        }

        private async void BtnPrint_Click(object? sender, EventArgs e)
        {
            await ExecutePrintAsync();
        }

        private async Task ExecutePrintAsync()
        {
            if (SelectedDesignId == 0) { MessageBox.Show("Select a design"); return; }
            long start = Database.GetLastPrintedSerial(SelectedDesignId) + 1;
            
            string selectedPrinter = cboPrinter.SelectedItem?.ToString() ?? "";
            if (string.IsNullOrEmpty(selectedPrinter) || selectedPrinter.Contains("No printers found") || selectedPrinter.Contains("Error loading printers"))
            {
                MessageBox.Show("Please select a valid printer. Click 'Refresh' to reload printers.");
                return;
            }

            if (!int.TryParse(txtQuantity.Text.Trim(), out int quantity) || quantity <= 0)
            {
                MessageBox.Show("Please enter a valid Quantity (1 or more).", "Invalid Quantity", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                FocusQuantity();
                return;
            }

            var prnTemplate = Database.GetPrnByDesignId(SelectedDesignId);
            var designSize = Database.GetDesignSize(SelectedDesignId);
            var printMode = GetSelectedPrintMode();
            var customDate = DateTime.Now;
            string? lastPrintedPrn = null;
            
            try
            {
                if (Database.HasAnyImportedSerials())
                {
                    if (_importedSerials.Count == 0)
                    {
                        lblTableStatus.Text = "All imported rows already printed";
                        lblTableStatus.ForeColor = Color.DarkRed;
                        MessageBox.Show(
                            "All imported rows have already been printed. Duplicate printing is not allowed.\nPlease import new data to continue.",
                            "All Rows Printed", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        FocusQuantity();
                        return;
                    }

                    int startIndex = dgvLabelTable.SelectedRows.Count > 0 ? dgvLabelTable.SelectedRows[0].Index : 0;
                    if (startIndex < 0 || startIndex >= _importedSerials.Count)
                        startIndex = 0;

                    int available = _importedSerials.Count - startIndex;
                    if (quantity > available)
                    {
                        MessageBox.Show(
                            $"Only {available} pending row(s) available from the selected position (requested Quantity: {quantity}).",
                            "Quantity Exceeds Pending Rows", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        FocusQuantity();
                        return;
                    }

                    var rowsToPrint = _importedSerials.Skip(startIndex).Take(quantity).ToList();
                    int printedCount = 0;

                    for (int i = 0; i < rowsToPrint.Count; i++)
                    {
                        var row = rowsToPrint[i];
                        if (Database.IsImportedSerialPrinted(row.Id))
                        {
                            MessageBox.Show(
                                $"Duplicate Print Blocked!\n\nRow S.NO '{row.SerialNo}' (WO NO: {row.WoNo}, DRUM NO: {row.DrumNo}) has already been printed.",
                                "Duplicate Row Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            break;
                        }

                        long serial = ParseSerialNumber(row.SerialNo, start + i);
                        string slNo = (startIndex + i + 1).ToString();

                        var prn = ShortcutCodeService.ReplaceShortcutCodes(
                            prnTemplate,
                            serial,
                            customDate,
                            row.WoNo,
                            row.Barcode,
                            row.SerialNo,
                            slNo,
                            row);

                        var ok = PrintingService.PrintLabel(
                            selectedPrinter,
                            prn,
                            designSize.w,
                            designSize.h,
                            designSize.d,
                            printMode);
                        if (!ok)
                        {
                            MessageBox.Show($"Failed to print S.NO '{row.SerialNo}'. Printed {printedCount} of {rowsToPrint.Count} label(s). Stopping print job.");
                            break;
                        }

                        Database.MarkImportedSerialPrinted(row.Id);
                        Database.LogPrintedSerial(SelectedDesignId, serial, false, row.WoNo, row.Barcode, row.Id);
                        lastPrintedPrn = prn;
                        printedCount++;
                    }

                    LoadImportedSerials();
                    if (printedCount > 0)
                    {
                        txtQuantity.Text = "1";
                        lblTableStatus.Text = $"Printed {printedCount} label(s) ({_importedSerials.Count} pending left)";
                        lblTableStatus.ForeColor = AppInfo.BrandColors.PrimaryTeal;
                        PrintCompleted?.Invoke();
                    }

                    if (!string.IsNullOrEmpty(lastPrintedPrn))
                    {
                        await RenderPrnPreviewAsync(lastPrintedPrn);
                        AutoResetRotation();
                    }
                    else
                    {
                        await UpdatePreviewAsync();
                    }
                    FocusQuantity();
                }
                else
                {
                    int printedCount = 0;
                    for (int i = 0; i < quantity; i++)
                    {
                        long serial = start + i;
                        var prn = ShortcutCodeService.ReplaceShortcutCodes(prnTemplate, serial, customDate);
                        var ok = PrintingService.PrintLabel(
                            selectedPrinter,
                            prn,
                            designSize.w,
                            designSize.h,
                            designSize.d,
                            printMode);
                        if (!ok)
                        {
                            MessageBox.Show($"Failed to print label {serial}. Printed {printedCount} of {quantity}. Stopping print job.");
                            break;
                        }
                        Database.LogPrintedSerial(SelectedDesignId, serial, false, null, null);
                        lastPrintedPrn = prn;
                        printedCount++;
                    }

                    if (printedCount > 0)
                    {
                        txtQuantity.Text = "1";
                        lblTableStatus.Text = $"Printed {printedCount} label(s)";
                        lblTableStatus.ForeColor = AppInfo.BrandColors.PrimaryTeal;
                        PrintCompleted?.Invoke();
                    }

                    if (!string.IsNullOrEmpty(lastPrintedPrn))
                    {
                        await RenderPrnPreviewAsync(lastPrintedPrn);
                        AutoResetRotation();
                    }
                    FocusQuantity();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Printing failed: {ex.Message}\n\nTip: Make sure the printer is online and properly configured for raw/direct printing.");
                FocusQuantity();
            }
        }

        private void RotatePreview(int degrees)
        {
            previewRotationAngle = (previewRotationAngle + degrees) % 360;
            if (previewRotationAngle < 0) previewRotationAngle += 360;
            UpdateRotationLabel();
            ApplyRotationToPreview();
        }

        private void ResetPreviewRotation()
        {
            previewRotationAngle = 0; // Reset to default 0 degrees
            UpdateRotationLabel();
            ApplyRotationToPreview();
        }

        private void UpdateRotationLabel()
        {
            lblRotationAngle.Text = $"{previewRotationAngle}°";
        }

        private void SetPreviewImage(Image? newImage)
        {
            var oldImage = pbPreview.Image;
            var oldTag = pbPreview.Tag as Image;
            pbPreview.Tag = null;
            pbPreview.Image = newImage;

            if (oldImage != null && !ReferenceEquals(oldImage, newImage))
                oldImage.Dispose();
            if (oldTag != null && !ReferenceEquals(oldTag, oldImage) && !ReferenceEquals(oldTag, newImage))
                oldTag.Dispose();
        }

        private static (double widthInches, double heightInches) GetEffectiveZplDimensions(string prn, double defaultW, double defaultH, int dpmm)
        {
            return PreviewService.GetEffectiveZplDimensions(prn, defaultW, defaultH, dpmm);
        }

        private void ShowFullSizePreview()
        {
            if (pbPreview.Image == null) return;

            using var zoomForm = new Form
            {
                Text = "Label Preview (Full Size)",
                Width = Math.Min(1100, Math.Max(600, pbPreview.Image.Width + 60)),
                Height = Math.Min(750, Math.Max(420, pbPreview.Image.Height + 90)),
                StartPosition = FormStartPosition.CenterParent,
                BackColor = Color.FromArgb(241, 245, 249)
            };

            var fullPreview = new HighQualityPreviewBox
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(241, 245, 249),
                Image = pbPreview.Image
            };
            zoomForm.Controls.Add(fullPreview);
            zoomForm.ShowDialog(this);
        }

        private void ApplyRotationToPreview()
        {
            if (pbPreview.Image == null) return;

            try
            {
                // Store original image in Tag if not already stored
                if (pbPreview.Tag == null)
                {
                    pbPreview.Tag = new Bitmap(pbPreview.Image);
                }

                // Get the original image (without rotation)
                var originalImage = (Image)pbPreview.Tag;

                if (previewRotationAngle == 0)
                {
                    if (!ReferenceEquals(pbPreview.Image, originalImage))
                    {
                        var oldImg = pbPreview.Image;
                        pbPreview.Image = new Bitmap(originalImage);
                        oldImg?.Dispose();
                    }
                    return;
                }

                // Create rotated image
                var rotatedImage = RotateImage(originalImage, previewRotationAngle);
                
                // Update preview with rotated image
                var oldImage = pbPreview.Image;
                pbPreview.Image = rotatedImage;
                
                // Dispose old image if it's not the original
                if (!ReferenceEquals(oldImage, originalImage))
                {
                    oldImage?.Dispose();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error rotating preview: {ex.Message}", "Rotation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private sealed class HighQualityPreviewBox : Control
        {
            private Image? _image;

            [System.ComponentModel.Browsable(false)]
            [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
            public bool ShowCardFrame { get; set; } = true;

            [System.ComponentModel.Browsable(false)]
            [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
            public Image? Image
            {
                get => _image;
                set
                {
                    _image = value;
                    Invalidate();
                }
            }

            public HighQualityPreviewBox()
            {
                SetStyle(ControlStyles.AllPaintingInWmPaint |
                         ControlStyles.UserPaint |
                         ControlStyles.OptimizedDoubleBuffer |
                         ControlStyles.ResizeRedraw, true);
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);
                e.Graphics.Clear(BackColor);

                int pad = ShowCardFrame ? 24 : 4;
                if (_image == null || ClientSize.Width <= pad || ClientSize.Height <= pad)
                    return;

                int availW = ClientSize.Width - pad;
                int availH = ClientSize.Height - pad;
                float scale = Math.Min((float)availW / _image.Width, (float)availH / _image.Height);
                int drawW = Math.Max(1, (int)Math.Round(_image.Width * scale));
                int drawH = Math.Max(1, (int)Math.Round(_image.Height * scale));
                int x = (ClientSize.Width - drawW) / 2;
                int y = (ClientSize.Height - drawH) / 2;

                var labelRect = new Rectangle(x, y, drawW, drawH);

                if (ShowCardFrame)
                {
                    var shadowRect = new Rectangle(x + 2, y + 2, drawW, drawH);
                    using (var shadowBrush = new SolidBrush(Color.FromArgb(215, 222, 231)))
                    {
                        e.Graphics.FillRectangle(shadowBrush, shadowRect);
                    }
                    e.Graphics.FillRectangle(Brushes.White, labelRect);
                }

                e.Graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
                e.Graphics.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                e.Graphics.DrawImage(_image, labelRect);

                if (ShowCardFrame)
                {
                    using (var borderPen = new Pen(Color.FromArgb(203, 213, 225), 1))
                    {
                        e.Graphics.DrawRectangle(borderPen, labelRect);
                    }
                }
            }
        }

        private static Image? RotateImage(Image? image, float angle)
        {
            if (image == null) return null;
            
            // Calculate new size after rotation
            var rad = angle * Math.PI / 180;
            var cos = Math.Abs(Math.Cos(rad));
            var sin = Math.Abs(Math.Sin(rad));
            var newWidth = (int)(image.Width * cos + image.Height * sin);
            var newHeight = (int)(image.Width * sin + image.Height * cos);

            // Create new bitmap with calculated size
            var rotatedImage = new Bitmap(newWidth, newHeight);
            rotatedImage.SetResolution(image.HorizontalResolution, image.VerticalResolution);

            using (var graphics = Graphics.FromImage(rotatedImage))
            {
                // Set high quality rendering
                graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
                graphics.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;

                // Move origin to center, rotate, then move back
                graphics.TranslateTransform(newWidth / 2f, newHeight / 2f);
                graphics.RotateTransform(angle);
                graphics.TranslateTransform(-image.Width / 2f, -image.Height / 2f);
                
                // Draw the rotated image
                graphics.DrawImage(image, 0, 0);
            }

            return rotatedImage;
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            
            // Auto-click reset button and focus Quantity when form becomes visible
            if (Visible)
            {
                this.BeginInvoke(new Action(() => {
                    if (!hasAutoReset)
                    {
                        AutoResetRotation();
                    }
                    FocusQuantity();
                }));
            }
        }

        public void FocusQuantity()
        {
            if (txtQuantity != null && !txtQuantity.IsDisposed && Visible && txtQuantity.CanFocus)
            {
                txtQuantity.Focus();
                txtQuantity.SelectAll();
            }
        }

        private void AutoResetRotation()
        {
            try
            {
                // Automatically trigger reset button click
                if (btnResetRotation != null)
                {
                    // Simulate reset button click
                    ResetPreviewRotation();
                    hasAutoReset = true; // Mark that auto-reset has been performed
                }
            }
            catch (Exception ex)
            {
                // Silently handle any errors during auto-reset
                System.Diagnostics.Debug.WriteLine($"Auto-reset error: {ex.Message}");
            }
        }

        public void TriggerAutoReset()
        {
            // Public method to trigger auto-reset when switching pages
            hasAutoReset = false; // Reset the flag
            if (Visible)
            {
                AutoResetRotation();
                this.BeginInvoke(new Action(FocusQuantity));
            }
        }

        private static Panel CreateBottomDivider()
        {
            return new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 1,
                BackColor = Color.FromArgb(226, 232, 240)
            };
        }

        private static Panel CreateCardHeader(string title, string? rightBadgeText = null)
        {
            var header = new Panel
            {
                Dock = DockStyle.Top,
                Height = 40,
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(12, 0, 12, 0)
            };

            var lblTitle = new Label
            {
                Text = title,
                Dock = DockStyle.Left,
                AutoSize = false,
                Width = 220,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = AppInfo.BrandColors.DarkText
            };
            header.Controls.Add(lblTitle);

            if (!string.IsNullOrEmpty(rightBadgeText))
            {
                var lblBadge = new Label
                {
                    Text = rightBadgeText,
                    Dock = DockStyle.Right,
                    AutoSize = false,
                    Width = 80,
                    TextAlign = ContentAlignment.MiddleRight,
                    Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                    ForeColor = AppInfo.BrandColors.LightGray
                };
                header.Controls.Add(lblBadge);
            }

            header.Controls.Add(CreateBottomDivider());
            return header;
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

        private static DataGridView CreateImportedDataTable()
        {
            var grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None,
                GridColor = Color.FromArgb(230, 235, 240),
                VirtualMode = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                ReadOnly = true,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None,
                ScrollBars = ScrollBars.Both,
                EnableHeadersVisualStyles = false,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular)
            };

            typeof(DataGridView)
                .GetProperty("DoubleBuffered", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
                ?.SetValue(grid, true);

            grid.ColumnHeadersDefaultCellStyle.BackColor = AppInfo.BrandColors.PrimaryTeal;
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = AppInfo.BrandColors.PrimaryTeal;
            grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = Color.White;
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 8.75f, FontStyle.Bold);
            grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            grid.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False;
            grid.ColumnHeadersHeight = 34;

            grid.DefaultCellStyle.ForeColor = AppInfo.BrandColors.DarkText;
            grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(224, 242, 241);
            grid.DefaultCellStyle.SelectionForeColor = AppInfo.BrandColors.DarkText;
            grid.DefaultCellStyle.WrapMode = DataGridViewTriState.False;
            grid.DefaultCellStyle.Padding = new Padding(4, 3, 4, 3);
            grid.RowTemplate.Height = 28;
            grid.RowTemplate.MinimumHeight = 28;
            grid.AlternatingRowsDefaultCellStyle.BackColor = AppInfo.BrandColors.BackgroundLight;

            DataGridViewTextBoxColumn MakeCol(string name, string header, int width, DataGridViewContentAlignment align = DataGridViewContentAlignment.MiddleLeft)
            {
                var col = new DataGridViewTextBoxColumn
                {
                    Name = name,
                    HeaderText = header,
                    Width = width,
                    MinimumWidth = Math.Min(width, 48),
                    SortMode = DataGridViewColumnSortMode.NotSortable
                };
                col.DefaultCellStyle.Alignment = align;
                return col;
            }

            grid.Columns.AddRange(new DataGridViewColumn[]
            {
                MakeCol("SerialNo", "S.NO", 58, DataGridViewContentAlignment.MiddleCenter),
                MakeCol("WoNo", "WO NO", 80),
                MakeCol("Size", "SIZE", 95),
                MakeCol("Code", "CODE", 78),
                MakeCol("Voltage", "VOLTAGE", 78),
                MakeCol("DrumNo", "DRUM NO", 108),
                MakeCol("LengthM", "LENGTH(M)", 84, DataGridViewContentAlignment.MiddleRight),
                MakeCol("Year", "YEAR", 64, DataGridViewContentAlignment.MiddleCenter),
                MakeCol("Remark", "REMARK", 150),
                MakeCol("Barcode", "BARCODE", 340)
            });

            return grid;
        }

        private async void BtnImport_Click(object? sender, EventArgs e)
        {
            using var modal = new ImportSerialModal();
            if (modal.ShowDialog(this) != DialogResult.OK)
                return;

            LoadImportedSerials();
            lblTableStatus.Text = $"{modal.InsertedCount} imported ({modal.SkippedCount} duplicates skipped)";
            lblTableStatus.ForeColor = AppInfo.BrandColors.PrimaryTeal;

            await UpdatePreviewAsync();
            AutoResetRotation();

            MessageBox.Show(
                $"Imported {modal.InsertedCount} rows from '{modal.ImportedFileName}'." +
                (modal.SkippedCount > 0 ? $"\nSkipped duplicates: {modal.SkippedCount}" : ""),
                "Import Successful",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            FocusQuantity();
        }

        private void InitializeLinkedExcel()
        {
            _excelSyncDebounceTimer.Tick += async (s, e) => {
                _excelSyncDebounceTimer.Stop();
                await SyncLinkedExcelAsync(isAutoSync: true);
            };

            _linkedExcelPath = Database.GetSetting(LINKED_EXCEL_SETTING_KEY);
            UpdateLinkedExcelUiAndWatcher();
        }

        private void UpdateLinkedExcelUiAndWatcher()
        {
            bool hasLink = !string.IsNullOrWhiteSpace(_linkedExcelPath);
            btnSyncExcel.Enabled = hasLink;
            btnUnlinkExcel.Visible = hasLink && _isAdmin;
            btnLinkExcel.Text = hasLink ? "Change Link" : "Link Excel";

            if (hasLink)
                _deviceInfoToolTip.SetToolTip(btnLinkExcel, $"Linked file: {_linkedExcelPath}");
            else
                _deviceInfoToolTip.SetToolTip(btnLinkExcel, "Link an Excel/CSV file for automatic loading whenever you save it");

            StartExcelWatcher();
        }

        private void StartExcelWatcher()
        {
            if (_excelWatcher != null)
            {
                _excelWatcher.EnableRaisingEvents = false;
                _excelWatcher.Dispose();
                _excelWatcher = null;
            }

            if (string.IsNullOrWhiteSpace(_linkedExcelPath))
                return;

            string? dir = Path.GetDirectoryName(_linkedExcelPath);
            if (string.IsNullOrWhiteSpace(dir) || !Directory.Exists(dir))
                return;

            try
            {
                _excelWatcher = new FileSystemWatcher(dir)
                {
                    NotifyFilter = NotifyFilters.LastWrite | NotifyFilters.Size | NotifyFilters.FileName | NotifyFilters.CreationTime,
                    IncludeSubdirectories = false
                };

                _excelWatcher.Changed += OnWatchedFileEvent;
                _excelWatcher.Created += OnWatchedFileEvent;
                _excelWatcher.Renamed += OnWatchedFileRenamed;
                _excelWatcher.EnableRaisingEvents = true;
            }
            catch
            {
                // Ignore watcher setup errors if path is temporarily unavailable
            }
        }

        private void OnWatchedFileEvent(object sender, FileSystemEventArgs e)
        {
            if (!string.IsNullOrWhiteSpace(_linkedExcelPath) &&
                string.Equals(e.FullPath, _linkedExcelPath, StringComparison.OrdinalIgnoreCase))
            {
                ScheduleExcelSync();
            }
        }

        private void OnWatchedFileRenamed(object sender, RenamedEventArgs e)
        {
            if (!string.IsNullOrWhiteSpace(_linkedExcelPath) &&
                string.Equals(e.FullPath, _linkedExcelPath, StringComparison.OrdinalIgnoreCase))
            {
                ScheduleExcelSync();
            }
        }

        private void ScheduleExcelSync()
        {
            if (IsDisposed || !IsHandleCreated)
                return;

            try
            {
                BeginInvoke(new Action(() => {
                    _excelSyncDebounceTimer.Stop();
                    _excelSyncDebounceTimer.Start();
                }));
            }
            catch
            {
                // Ignore if control is disposing
            }
        }

        private async void BtnLinkExcel_Click(object? sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog
            {
                Title = "Select Excel or CSV File to Link",
                Filter = "Excel & CSV Files (*.xlsx;*.csv)|*.xlsx;*.csv|Excel Files (*.xlsx)|*.xlsx|CSV Files (*.csv)|*.csv|All Files (*.*)|*.*"
            };

            if (!string.IsNullOrWhiteSpace(_linkedExcelPath))
            {
                string? existingDir = Path.GetDirectoryName(_linkedExcelPath);
                if (!string.IsNullOrWhiteSpace(existingDir) && Directory.Exists(existingDir))
                    ofd.InitialDirectory = existingDir;
            }

            if (ofd.ShowDialog(this) != DialogResult.OK)
                return;

            _linkedExcelPath = ofd.FileName;
            Database.SetSetting(LINKED_EXCEL_SETTING_KEY, _linkedExcelPath);
            UpdateLinkedExcelUiAndWatcher();

            await SyncLinkedExcelAsync(isAutoSync: false, showPopupOnSuccess: true);
            FocusQuantity();
        }

        private void BtnUnlinkExcel_Click(object? sender, EventArgs e)
        {
            _excelSyncDebounceTimer.Stop();
            _linkedExcelPath = null;
            Database.SetSetting(LINKED_EXCEL_SETTING_KEY, null);
            UpdateLinkedExcelUiAndWatcher();
            LoadImportedSerials();
            FocusQuantity();
        }

        private async Task SyncLinkedExcelAsync(bool isAutoSync, bool showPopupOnSuccess = false)
        {
            if (string.IsNullOrWhiteSpace(_linkedExcelPath))
                return;

            if (_isSyncingExcel)
            {
                _pendingResync = true;
                return;
            }

            string path = _linkedExcelPath;
            string fileName = Path.GetFileName(path);

            if (!File.Exists(path))
            {
                lblTableStatus.Text = $"Linked file not found: {fileName}";
                lblTableStatus.ForeColor = Color.DarkRed;
                if (!isAutoSync)
                {
                    MessageBox.Show($"Linked file not found:\n{path}", "File Missing", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return;
            }

            _isSyncingExcel = true;
            btnSyncExcel.Enabled = false;
            lblTableStatus.Text = $"Syncing '{fileName}'...";
            lblTableStatus.ForeColor = AppInfo.BrandColors.SecondaryBlue;

            try
            {
                var result = await Task.Run(() => {
                    var rows = ImportService.ImportFromFile(path, allowEmpty: true);
                    return Database.SyncLinkedExcelRows(rows);
                });

                LoadImportedSerials();
                await UpdatePreviewAsync();
                AutoResetRotation();

                string skippedInfo = result.alreadyPrintedSkipped > 0
                    ? $", {result.alreadyPrintedSkipped:N0} already printed skipped"
                    : "";
                lblTableStatus.Text = $"Synced '{fileName}': {_importedSerials.Count:N0} pending{skippedInfo}";
                lblTableStatus.ForeColor = AppInfo.BrandColors.PrimaryTeal;

                if (showPopupOnSuccess)
                {
                    MessageBox.Show(
                        $"Excel file linked and synced!\n\nFile: {fileName}\nPending Rows Loaded: {result.inserted:N0}" +
                        (result.alreadyPrintedSkipped > 0 ? $"\nAlready Printed (Skipped): {result.alreadyPrintedSkipped:N0}" : "") +
                        "\n\nAb jab bhi aap is Excel file me data fill karke Save (Ctrl+S) karenge, software me automatic load ho jayega.",
                        "Excel Linked",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                lblTableStatus.Text = $"Sync error ({fileName}): {ex.Message}";
                lblTableStatus.ForeColor = Color.DarkRed;
                if (!isAutoSync)
                {
                    MessageBox.Show($"Failed to sync '{fileName}': {ex.Message}", "Sync Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            finally
            {
                _isSyncingExcel = false;
                btnSyncExcel.Enabled = !string.IsNullOrWhiteSpace(_linkedExcelPath);

                if (_pendingResync)
                {
                    _pendingResync = false;
                    await SyncLinkedExcelAsync(isAutoSync: true);
                }
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _excelSyncDebounceTimer.Stop();
                _excelSyncDebounceTimer.Dispose();
                if (_excelWatcher != null)
                {
                    _excelWatcher.EnableRaisingEvents = false;
                    _excelWatcher.Dispose();
                    _excelWatcher = null;
                }
                _deviceInfoToolTip?.Dispose();
            }
            base.Dispose(disposing);
        }

        private ImportedSerialItem? GetSelectedImportedSerial()
        {
            if (!_hasImportedSerials || dgvLabelTable.SelectedRows.Count == 0)
                return null;

            int index = dgvLabelTable.SelectedRows[0].Index;
            if (index < 0 || index >= _importedSerials.Count)
                return null;

            return _importedSerials[index];
        }

        private static long ParseSerialNumber(string serialText, long fallbackSerial)
        {
            if (long.TryParse(serialText, out long direct))
                return direct;

            var digits = new string(serialText.Where(char.IsDigit).ToArray());
            if (!string.IsNullOrEmpty(digits) && long.TryParse(digits, out long extracted))
                return extracted;

            return fallbackSerial;
        }
    }
}
