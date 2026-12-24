using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using LabelPrinterApp.Services;

namespace LabelPrinterApp.UI
{
    public class DesignForm : UserControl
    {
        public event Action? DesignSaved;

        // Design selector
        private ComboBox cboDesigns = new ComboBox();
        private Button btnNew = new Button();
        private Button btnDelete = new Button();
        private int _currentDesignId = 0;

        TextBox txtName = new TextBox();
        TextBox txtPrnEditor = new TextBox();
        Button btnBrowse = new Button();
        Button btnPreview = new Button();
        Button btnSave = new Button();
        Button btnUploadPreview = new Button();
        Button btnShortcutHelp = new Button();

        PictureBox previewBox = new PictureBox();
        Label lblDetectedSize = new Label();

        System.Windows.Forms.Timer debounce = new System.Windows.Forms.Timer();

        // Nested helper so ComboBox displays design names
        private class DesignItem
        {
            public int Id { get; }
            public string Name { get; }
            public DesignItem(int id, string name) { Id = id; Name = name; }
            public override string ToString() => Name;
        }

        public DesignForm()
        {
            Dock = DockStyle.Fill;
            var left = new Panel { Dock = DockStyle.Left, Width = 480, Padding = new Padding(10) };
            var right = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10) };

            // ── Design selector row ──────────────────────────────────────────
            var lblSelect = new Label { Text = "Select Design:", Left = 10, Top = 7, Width = 100, AutoSize = true };
            cboDesigns.SetBounds(10, 28, 305, 26);
            cboDesigns.DropDownStyle = ComboBoxStyle.DropDownList;
            cboDesigns.SelectedIndexChanged += OnDesignSelected;

            btnNew.Text = "New";
            btnNew.SetBounds(322, 27, 52, 27);
            btnNew.Click += (s, e) => NewDesign();

            btnDelete.Text = "Delete";
            btnDelete.SetBounds(380, 27, 65, 27);
            btnDelete.ForeColor = Color.DarkRed;
            btnDelete.Click += (s, e) => DeleteDesign();

            // ── Design name + PRN editor (shifted down 62px) ─────────────────
            var lblName = new Label { Text = "Design Name", Left = 10, Top = 68, Width = 120 };
            txtName.SetBounds(10, 90, 440, 24);

            var lblPrn = new Label { Text = "PRN Code", Left = 10, Top = 126, Width = 100 };
            txtPrnEditor.Multiline = true; txtPrnEditor.ScrollBars = ScrollBars.Both; txtPrnEditor.AcceptsReturn = true;
            txtPrnEditor.SetBounds(10, 148, 440, 300);
            txtPrnEditor.TextChanged += (s, e) => { debounce.Stop(); debounce.Start(); };

            btnBrowse.Text = "Browse PRN"; btnBrowse.SetBounds(10, 460, 100, 30);
            btnBrowse.Click += async (s, e) => await BrowsePrnAsync();

            btnPreview.Text = "Refresh Preview"; btnPreview.SetBounds(120, 460, 110, 30);
            btnPreview.Click += async (s, e) => await RenderPreviewAsync(txtPrnEditor.Text);

            btnUploadPreview.Text = "Upload Preview"; btnUploadPreview.SetBounds(240, 460, 120, 30);
            btnUploadPreview.Click += (s, e) => UploadPreviewImage();

            btnShortcutHelp.Text = "Shortcut Codes"; btnShortcutHelp.SetBounds(10, 500, 120, 30);
            btnShortcutHelp.Click += (s, e) => ShowShortcutHelp();

            btnSave.Text = "Save Design"; btnSave.SetBounds(140, 500, 100, 30);
            btnSave.Click += (s, e) => SaveDesign();

            lblDetectedSize.SetBounds(10, 538, 440, 22);
            lblDetectedSize.Text = "Label Size: —";
            lblDetectedSize.ForeColor = Color.DarkSlateGray;
            lblDetectedSize.Font = new System.Drawing.Font("Arial", 9f, System.Drawing.FontStyle.Regular);

            left.Controls.AddRange(new Control[] {
                lblSelect, cboDesigns, btnNew, btnDelete,
                lblName, txtName, lblPrn, txtPrnEditor,
                btnBrowse, btnPreview, btnUploadPreview,
                btnShortcutHelp, btnSave, lblDetectedSize
            });

            // Create a preview panel that properly fits the image to screen
            var previewPanel = new Panel { 
                Dock = DockStyle.Fill, 
                BackColor = Color.LightGray, 
                Padding = new Padding(10),
                AutoScroll = false  // Ensure no scrollbars appear
            };
            
            previewBox = new PictureBox 
            { 
                Dock = DockStyle.Fill,
                SizeMode = PictureBoxSizeMode.Zoom,  // Maintains aspect ratio while fitting to container
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom
            };
            
            // Add resize handler to ensure preview always fits properly
            previewPanel.Resize += (s, e) => {
                if (previewBox.Image != null)
                {
                    // Force refresh of zoom calculation to fit new size
                    previewBox.Refresh();
                    previewBox.Invalidate();
                }
            };
            
            previewPanel.Controls.Add(previewBox);
            right.Controls.Add(previewPanel);

            Controls.Add(right);
            Controls.Add(left);

            debounce.Interval = 700;
            debounce.Tick += async (s, e) => { debounce.Stop(); UpdateDetectedSizeLabel(txtPrnEditor.Text); await RenderPreviewAsync(txtPrnEditor.Text); };

            // Load saved designs into the dropdown after UI is built
            this.Load += (s, e) => LoadDesigns();
        }

        // ── Dropdown helpers ────────────────────────────────────────────────

        public void LoadDesigns()
        {
            var designs = Database.GetDesigns();
            cboDesigns.SelectedIndexChanged -= OnDesignSelected;
            cboDesigns.Items.Clear();
            cboDesigns.Items.Add(new DesignItem(0, "── New Design ──"));
            foreach (var d in designs)
                cboDesigns.Items.Add(new DesignItem(d.Id, d.Name));

            // Re-select current design if it still exists
            int selectIndex = 0;
            if (_currentDesignId > 0)
            {
                for (int i = 1; i < cboDesigns.Items.Count; i++)
                {
                    if (cboDesigns.Items[i] is DesignItem di && di.Id == _currentDesignId)
                    {
                        selectIndex = i;
                        break;
                    }
                }
            }
            cboDesigns.SelectedIndex = selectIndex;
            cboDesigns.SelectedIndexChanged += OnDesignSelected;
        }

        private void OnDesignSelected(object? sender, EventArgs e)
        {
            if (cboDesigns.SelectedItem is not DesignItem item) return;

            if (item.Id == 0)
            {
                // "New Design" placeholder chosen
                _currentDesignId = 0;
                txtName.Text = "";
                txtPrnEditor.Text = "";
                previewBox.Image?.Dispose();
                previewBox.Image = CreateEmptyPreview();
                return;
            }

            // Load the selected design
            var all = Database.GetDesigns();
            var design = all.FirstOrDefault(d => d.Id == item.Id);
            if (design == null) return;

            _currentDesignId = design.Id;
            txtName.Text = design.Name;
            txtPrnEditor.Text = design.PrnContent;
            UpdateDetectedSizeLabel(design.PrnContent);
            // Trigger preview
            debounce.Stop();
            debounce.Start();
        }

        private void NewDesign()
        {
            _currentDesignId = 0;
            txtName.Text = "";
            txtPrnEditor.Text = "";
            previewBox.Image?.Dispose();
            previewBox.Image = CreateEmptyPreview();
            cboDesigns.SelectedIndexChanged -= OnDesignSelected;
            cboDesigns.SelectedIndex = 0;
            cboDesigns.SelectedIndexChanged += OnDesignSelected;
        }

        private void DeleteDesign()
        {
            if (_currentDesignId == 0)
            {
                MessageBox.Show("Please select a saved design to delete.", "Delete", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            var name = txtName.Text;
            if (MessageBox.Show($"Delete design '{name}' and all its print logs?\nThis cannot be undone.",
                "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                return;

            Database.DeleteDesign(_currentDesignId);
            _currentDesignId = 0;
            txtName.Text = "";
            txtPrnEditor.Text = "";
            previewBox.Image?.Dispose();
            previewBox.Image = CreateEmptyPreview();
            LoadDesigns();
            DesignSaved?.Invoke();
            MessageBox.Show($"Design '{name}' deleted.", "Deleted", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private async Task BrowsePrnAsync()
        {
            using var ofd = new OpenFileDialog();
            ofd.Filter = "PRN files (*.prn)|*.prn|All files (*.*)|*.*";
            ofd.Title = "Select PRN File";
            if (ofd.ShowDialog() == DialogResult.OK)
            {
                var content = File.ReadAllText(ofd.FileName);
                txtPrnEditor.Text = content;
                await RenderPreviewAsync(content);
            }
        }

        private async Task RenderPreviewAsync(string prn)
        {
            if (string.IsNullOrWhiteSpace(prn))
            {
                previewBox.Image?.Dispose();
                previewBox.Image = CreateEmptyPreview();
                return;
            }

            // Replace shortcut codes for preview (use sample values)
            var previewPrn = ShortcutCodeService.ReplaceShortcutCodesForPreview(prn, 1);

            // Extract label dimensions from PRN code or use defaults
            var (width, height) = ExtractLabelDimensions(previewPrn);
            
            // Use default values if not found in PRN
            double w = width > 0 ? width : 4.0; // Default width in inches
            double h = height > 0 ? height : 6.0; // Default height in inches
            int d = 8; // Default DPMM

            var type = PrnDetector.Detect(previewPrn);
            if (type == PrnType.ZPL)
            {
                try
                {
                    System.Diagnostics.Debug.WriteLine($"Attempting ZPL preview render for {w}\" x {h}\" label...");
                    System.Diagnostics.Debug.WriteLine($"ZPL Content: {previewPrn.Substring(0, Math.Min(200, previewPrn.Length))}...");
                    
                    var img = await PreviewService.RenderZplToImageAsync(previewPrn, w, h, d);
                    if (img != null)
                    {
                        if (previewBox.Image != null) previewBox.Image.Dispose();
                        previewBox.Image = img;
                        System.Diagnostics.Debug.WriteLine($"ZPL preview rendered successfully! Image size: {img.Width}x{img.Height}");
                        return;
                    }
                    else
                    {
                        System.Diagnostics.Debug.WriteLine("ZPL preview returned null - API failed, will show fallback");
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"ZPL preview failed with exception: {ex.Message}");
                    System.Diagnostics.Debug.WriteLine($"Exception details: {ex}");
                }
            }
            
            // Fallback: create formatted preview
            previewBox.Image?.Dispose();
            previewBox.Image = CreateFormattedPreview(previewPrn, type);
        }

        private (double width, double height) ExtractLabelDimensions(string prn)
        {
            try
            {
                // Look for common ZPL dimension commands
                double width = 4.0, height = 6.0; // defaults
                
                var lines = prn.Split('\n');
                foreach (var line in lines)
                {
                    var trimmed = line.Trim();
                    
                    // ^PWnnn - Print Width in dots
                    if (trimmed.StartsWith("^PW"))
                    {
                        var pwValue = trimmed.Substring(3);
                        if (int.TryParse(pwValue, out var dots))
                        {
                            width = dots / 203.0; // Convert dots to inches (203 DPI)
                        }
                    }
                    
                    // ^LLnnn - Label Length in dots
                    if (trimmed.StartsWith("^LL"))
                    {
                        var llValue = trimmed.Substring(3);
                        if (int.TryParse(llValue, out var dots))
                        {
                            height = dots / 203.0; // Convert dots to inches (203 DPI)
                        }
                    }
                    
                    // Look for maximum field coordinates to estimate label size
                    if (trimmed.StartsWith("^FO"))
                    {
                        var coords = trimmed.Substring(3).Split(',');
                        if (coords.Length >= 2)
                        {
                            if (int.TryParse(coords[0], out var x) && int.TryParse(coords[1], out var y))
                            {
                                // Add some margin to the maximum coordinates
                                var estimatedWidth = (x + 100) / 203.0; // Add 100 dots margin
                                var estimatedHeight = (y + 100) / 203.0; // Add 100 dots margin
                                
                                if (estimatedWidth > width) width = estimatedWidth;
                                if (estimatedHeight > height) height = estimatedHeight;
                            }
                        }
                    }
                }
                
                // Round to reasonable values
                width = Math.Max(1.0, Math.Round(width * 2) / 2); // Round to nearest 0.5 inch, min 1 inch
                height = Math.Max(1.0, Math.Round(height * 2) / 2); // Round to nearest 0.5 inch, min 1 inch
                
                System.Diagnostics.Debug.WriteLine($"Extracted label dimensions: {width}\" x {height}\"");
                return (width, height);
            }
            catch
            {
                // Return defaults if parsing fails
                return (4.0, 6.0);
            }
        }

        private Image CreateEmptyPreview()
        {
            // Create a standard preview size that fits well in most screens
            int width = 500;
            int height = 300;
            var bmp = new Bitmap(width, height);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.White);
            
            using var font = new Font("Arial", 20, FontStyle.Bold);
            string message = "Enter PRN Code to Preview";
            var size = g.MeasureString(message, font);
            g.DrawString(message, font, Brushes.Gray, 
                (bmp.Width - size.Width) / 2, (bmp.Height - size.Height) / 2);
                
            return bmp;
        }

        private Image CreateFormattedPreview(string prn, PrnType type)
        {
            // Create a reasonable preview size that fits on screen
            int width = 500;
            int height = 350;
            var bmp = new Bitmap(width, height);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.White);
            
            // Draw header
            using var headerFont = new Font("Arial", 14, FontStyle.Bold);
            using var contentFont = new Font("Consolas", 8);
            
            string header = type == PrnType.ZPL 
                ? "ZPL Preview (API unavailable - showing code preview)" 
                : $"Design Preview - {type} Format";
            var headerColor = type == PrnType.ZPL ? Brushes.Orange : Brushes.DarkBlue;
            g.DrawString(header, headerFont, headerColor, 20, 20);
            
            // Draw content preview
            string content = FormatContentForPreview(prn, type);
            var contentRect = new RectangleF(20, 45, bmp.Width - 40, bmp.Height - 65);
            g.DrawString(content, contentFont, Brushes.Black, contentRect);
            
            return bmp;
        }

        private string FormatContentForPreview(string prn, PrnType type)
        {
            if (string.IsNullOrWhiteSpace(prn))
                return "No PRN code entered";
                
            switch (type)
            {
                case PrnType.ZPL:
                    return "ZPL Format Detected\n\nAPI preview failed.\nShowing code preview:\n\n" + 
                           FormatZplCode(prn);
                case PrnType.EPL:
                    return "EPL Format Detected\n\nPreview not available.\nConsider uploading a preview image.";
                case PrnType.CPCL:
                    return "CPCL Format Detected\n\nPreview not available.\nConsider uploading a preview image.";
                case PrnType.TSPL:
                    return "TSPL Format Detected\n\nPreview not available.\nConsider uploading a preview image.";
                case PrnType.DPL:
                    return "DPL Format Detected\n\nPreview not available.\nConsider uploading a preview image.";
                default:
                    return $"Unknown Format\n\nFirst 200 characters:\n{prn.Substring(0, Math.Min(prn.Length, 200))}...";
            }
        }

        private string FormatZplCode(string zpl)
        {
            var lines = zpl.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            var formatted = new System.Text.StringBuilder();
            
            foreach (var line in lines.Take(8)) // Show first 8 lines
            {
                var trimmedLine = line.Trim();
                if (!string.IsNullOrWhiteSpace(trimmedLine))
                {
                    formatted.AppendLine(trimmedLine);
                }
            }
            
            if (lines.Length > 8)
            {
                formatted.AppendLine("...");
                formatted.AppendLine($"({lines.Length - 8} more lines)");
            }
            
            return formatted.ToString();
        }

        private void UploadPreviewImage()
        {
            using var ofd = new OpenFileDialog();
            ofd.Filter = "Image files (*.png;*.jpg)|*.png;*.jpg|All files (*.*)|*.*";
            if (ofd.ShowDialog() == DialogResult.OK)
            {
                var img = FileHelper.LoadImageSafely(ofd.FileName);
                if (img != null) previewBox.Image = img;
            }
        }

        private void UpdateDetectedSizeLabel(string prn)
        {
            if (string.IsNullOrWhiteSpace(prn))
            {
                lblDetectedSize.Text = "Label Size: —";
                return;
            }
            var (w, h) = ExtractLabelDimensions(prn);
            double wMm = Math.Round(w * 25.4, 1);
            double hMm = Math.Round(h * 25.4, 1);
            lblDetectedSize.Text = $"Label Size: {wMm} mm × {hMm} mm  ({w:F1}\" × {h:F1}\")";
            lblDetectedSize.ForeColor = Color.DarkGreen;
        }

        private void SaveDesign()
        {
            var name = string.IsNullOrWhiteSpace(txtName.Text) ? "Untitled" : txtName.Text.Trim();
            var prn = txtPrnEditor.Text;

            // Extract label dimensions from PRN code or use defaults
            var (width, height) = ExtractLabelDimensions(prn);
            double w = width > 0 ? width : 4.0;
            double h = height > 0 ? height : 6.0;
            int d = 8;

            double wMm = Math.Round(w * 25.4, 1);
            double hMm = Math.Round(h * 25.4, 1);

            // Pass _currentDesignId: 0 = insert new, >0 = update existing
            var id = Database.SaveDesign(name, prn, w, h, d, _currentDesignId, null);
            _currentDesignId = id;

            UpdateDetectedSizeLabel(prn);

            var action = _currentDesignId == id && id > 0 ? "Updated" : "Saved";
            MessageBox.Show($"{action} design '{name}' (ID {id}).\n\nDetected Label Size: {wMm} mm × {hMm} mm", "Saved",
                MessageBoxButtons.OK, MessageBoxIcon.Information);

            // Refresh dropdown and re-select the saved design
            LoadDesigns();
            DesignSaved?.Invoke();
        }

        private void ShowShortcutHelp()
        {
            var helpText = ShortcutCodeService.GetShortcutCodesHelpText();
            var helpForm = new Form
            {
                Text = "Shortcut Codes Help",
                Width = 600,
                Height = 500,
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false
            };

            var helpTextBox = new TextBox
            {
                Text = helpText,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                Dock = DockStyle.Fill,
                Font = new Font("Consolas", 10),
                BackColor = Color.White
            };

            var panel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10) };
            panel.Controls.Add(helpTextBox);

            var buttonPanel = new Panel { Dock = DockStyle.Bottom, Height = 50, Padding = new Padding(10) };
            var insertButton = new Button 
            { 
                Text = "Insert Sample", 
                Width = 100, 
                Height = 30, 
                Anchor = AnchorStyles.Right 
            };
            insertButton.Left = buttonPanel.Width - insertButton.Width - 20;
            insertButton.Top = 10;
            insertButton.Click += (s, e) => {
                InsertSampleShortcutCodes();
                helpForm.Close();
            };

            var closeButton = new Button 
            { 
                Text = "Close", 
                Width = 80, 
                Height = 30, 
                Anchor = AnchorStyles.Right 
            };
            closeButton.Left = insertButton.Left - closeButton.Width - 10;
            closeButton.Top = 10;
            closeButton.Click += (s, e) => helpForm.Close();

            buttonPanel.Controls.Add(insertButton);
            buttonPanel.Controls.Add(closeButton);

            helpForm.Controls.Add(panel);
            helpForm.Controls.Add(buttonPanel);
            helpForm.ShowDialog();
        }

        private void InsertSampleShortcutCodes()
        {
            var sampleCode = @"^XA
^PW600
^FO50,50^A0N,30,30^FDSerial: {SERIAL}^FS
^FO50,100^A0N,25,25^FD2-digit: {SERIAL1}^FS
^FO50,150^A0N,25,25^FD3-digit: {SERIAL2}^FS
^FO50,200^A0N,25,25^FD4-digit: {SERIAL3}^FS
^FO50,250^A0N,20,20^FDDate: {DATE} Time: {TIME}^FS
^FO50,300^A0N,20,20^FDMonth: {CHAR_MM} Year: {YYYY}^FS
^XZ";

            txtPrnEditor.Text = sampleCode;
        }
    }
}
