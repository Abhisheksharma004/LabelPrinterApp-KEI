using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using LabelPrinterApp.Services;

namespace LabelPrinterApp.UI
{
    public class ImportSerialModal : Form
    {
        private readonly TextBox txtFilePath;
        private readonly Button btnBrowse;
        private readonly CheckBox chkReplaceExisting;
        private readonly Label lblFileSummary;
        private readonly Button btnDownloadTemplate;
        private readonly Button btnImportSave;
        private readonly Button btnCancel;

        private List<ImportedExcelRow> _parsedItems = new List<ImportedExcelRow>();

        public string ImportedFileName { get; private set; } = string.Empty;
        public int InsertedCount { get; private set; }
        public int SkippedCount { get; private set; }

        public ImportSerialModal()
        {
            Text = "Import Excel / CSV Data";
            Width = 560;
            Height = 280;
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9f, FontStyle.Regular);

            var header = new Panel
            {
                Dock = DockStyle.Top,
                Height = 46,
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(16, 0, 16, 0)
            };
            var lblHeader = new Label
            {
                Text = "Import Excel Data (S.NO, WO NO, SIZE, CODE, VOLTAGE, DRUM NO, LENGTH(M), YEAR, REMARK, BARCODE)",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 8.75f, FontStyle.Bold),
                ForeColor = AppInfo.BrandColors.DarkText
            };
            var divider = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 1,
                BackColor = Color.FromArgb(226, 232, 240)
            };
            header.Controls.Add(lblHeader);
            header.Controls.Add(divider);

            var body = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(16, 14, 16, 10),
                ColumnCount = 3,
                RowCount = 4,
                BackColor = Color.White
            };
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112));
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 86));
            for (int i = 0; i < 3; i++) body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            var lblFile = new Label
            {
                Text = "Excel / CSV File*:",
                Anchor = AnchorStyles.Left,
                AutoSize = true,
                ForeColor = AppInfo.BrandColors.DarkText,
                Margin = new Padding(0, 8, 4, 8)
            };
            txtFilePath = new TextBox
            {
                ReadOnly = true,
                PlaceholderText = "Select .xlsx or .csv file...",
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(248, 250, 252),
                Margin = new Padding(2, 5, 6, 5)
            };
            btnBrowse = new Button
            {
                Text = "Browse...",
                Dock = DockStyle.Fill,
                Height = 28,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(248, 250, 252),
                ForeColor = AppInfo.BrandColors.DarkText,
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 4, 0, 4)
            };
            btnBrowse.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btnBrowse.Click += BtnBrowse_Click;

            body.Controls.Add(lblFile, 0, 0);
            body.Controls.Add(txtFilePath, 1, 0);
            body.Controls.Add(btnBrowse, 2, 0);

            chkReplaceExisting = new CheckBox
            {
                Text = "Replace existing pending (unprinted) list",
                AutoSize = true,
                ForeColor = AppInfo.BrandColors.DarkText,
                Margin = new Padding(2, 8, 2, 4)
            };
            body.SetColumnSpan(chkReplaceExisting, 2);
            body.Controls.Add(chkReplaceExisting, 1, 1);

            lblFileSummary = new Label
            {
                Text = "Columns: S.NO, WO NO, SIZE, CODE, VOLTAGE, DRUM NO, LENGTH(M), YEAR, REMARK, BARCODE",
                AutoSize = true,
                ForeColor = AppInfo.BrandColors.LightGray,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Regular),
                Margin = new Padding(2, 6, 2, 4)
            };
            body.SetColumnSpan(lblFileSummary, 3);
            body.Controls.Add(lblFileSummary, 0, 2);

            var footer = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 52,
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(16, 10, 16, 10)
            };
            var footerTopLine = new Panel
            {
                Dock = DockStyle.Top,
                Height = 1,
                BackColor = Color.FromArgb(226, 232, 240)
            };

            btnDownloadTemplate = new Button
            {
                Text = "Download Template",
                Dock = DockStyle.Left,
                Width = 138,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = AppInfo.BrandColors.SecondaryBlue,
                Font = new Font("Segoe UI", 8.75f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnDownloadTemplate.FlatAppearance.BorderColor = AppInfo.BrandColors.SecondaryBlue;
            btnDownloadTemplate.Click += BtnDownloadTemplate_Click;

            btnImportSave = new Button
            {
                Text = "Import && Save",
                Dock = DockStyle.Right,
                Width = 120,
                FlatStyle = FlatStyle.Flat,
                BackColor = AppInfo.BrandColors.PrimaryTeal,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnImportSave.FlatAppearance.BorderSize = 0;
            btnImportSave.Click += BtnImportSave_Click;

            btnCancel = new Button
            {
                Text = "Cancel",
                Dock = DockStyle.Right,
                Width = 86,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = AppInfo.BrandColors.DarkText,
                Cursor = Cursors.Hand,
                DialogResult = DialogResult.Cancel
            };
            btnCancel.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);

            var footerSpacer = new Panel { Dock = DockStyle.Right, Width = 8 };

            footer.Controls.Add(btnDownloadTemplate);
            footer.Controls.Add(btnCancel);
            footer.Controls.Add(footerSpacer);
            footer.Controls.Add(btnImportSave);
            footer.Controls.Add(footerTopLine);
            AcceptButton = btnImportSave;
            CancelButton = btnCancel;

            Controls.Add(body);
            Controls.Add(header);
            Controls.Add(footer);
        }

        private void BtnDownloadTemplate_Click(object? sender, EventArgs e)
        {
            using var sfd = new SaveFileDialog
            {
                Title = "Save Import Template",
                Filter = "Excel Workbook (*.xlsx)|*.xlsx|CSV File (*.csv)|*.csv",
                FileName = "LabelImportTemplate.xlsx",
                DefaultExt = "xlsx"
            };

            if (sfd.ShowDialog(this) != DialogResult.OK)
                return;

            try
            {
                ImportService.CreateImportTemplate(sfd.FileName);
                var openResult = MessageBox.Show(
                    $"Template downloaded successfully to:\n{sfd.FileName}\n\nWould you like to open it now?",
                    "Template Downloaded",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Information);

                if (openResult == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = sfd.FileName,
                        UseShellExecute = true
                    });
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Failed to create template: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private async void BtnBrowse_Click(object? sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog
            {
                Title = "Select Excel or CSV File",
                Filter = "Excel & CSV Files (*.xlsx;*.csv)|*.xlsx;*.csv|Excel Files (*.xlsx)|*.xlsx|CSV Files (*.csv)|*.csv|All Files (*.*)|*.*"
            };

            if (ofd.ShowDialog(this) != DialogResult.OK)
                return;

            string selectedPath = ofd.FileName;
            SetBusyState(true, $"Reading '{Path.GetFileName(selectedPath)}', please wait...");

            try
            {
                var items = await Task.Run(() => ImportService.ImportFromFile(selectedPath));
                _parsedItems = items;
                txtFilePath.Text = selectedPath;
                ImportedFileName = Path.GetFileName(selectedPath);
                lblFileSummary.Text = $"{_parsedItems.Count:N0} valid rows ready to import from '{ImportedFileName}'.";
                lblFileSummary.ForeColor = AppInfo.BrandColors.PrimaryTeal;
            }
            catch (Exception ex)
            {
                _parsedItems = new List<ImportedExcelRow>();
                txtFilePath.Clear();
                ImportedFileName = string.Empty;
                lblFileSummary.Text = $"File error: {ex.Message}";
                lblFileSummary.ForeColor = Color.DarkRed;
            }
            finally
            {
                SetBusyState(false);
            }
        }

        private async void BtnImportSave_Click(object? sender, EventArgs e)
        {
            if (_parsedItems.Count == 0)
            {
                MessageBox.Show("Please select a valid Excel (.xlsx) or CSV (.csv) file first.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                btnBrowse.Focus();
                return;
            }

            bool replaceExisting = chkReplaceExisting.Checked;
            var itemsToSave = _parsedItems;
            SetBusyState(true, $"Saving {itemsToSave.Count:N0} rows to database, please wait...");

            try
            {
                var (inserted, skipped) = await Task.Run(() => Database.SaveImportedSerials(
                    itemsToSave,
                    replaceExisting));

                InsertedCount = inserted;
                SkippedCount = skipped;

                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            {
                SetBusyState(false);
                MessageBox.Show($"Failed to save imported data: {ex.Message}", "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void SetBusyState(bool busy, string? statusMessage = null)
        {
            UseWaitCursor = busy;
            btnBrowse.Enabled = !busy;
            btnImportSave.Enabled = !busy;
            btnDownloadTemplate.Enabled = !busy;
            chkReplaceExisting.Enabled = !busy;
            btnCancel.Enabled = !busy;

            if (!string.IsNullOrEmpty(statusMessage))
            {
                lblFileSummary.Text = statusMessage;
                lblFileSummary.ForeColor = AppInfo.BrandColors.SecondaryBlue;
            }
        }
    }
}
