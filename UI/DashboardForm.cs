   using System.Windows.Forms;

namespace LabelPrinterApp.UI
{
    public class DashboardForm : Form
    {
        TabControl tabs = new TabControl();
        DesignForm designForm;
        PrintForm printForm;
        ReportsForm reportsForm;
        private const string DESIGN_TAB_PASSWORD = "NewViros##9141";
        private bool isDesignTabAuthenticated = false;
        private TabPage tpDesign = null!;
        private TabPage tpPrint = null!;
        private TabPage tpReports = null!;

        public DashboardForm(string username = "")
        {
            Text = string.IsNullOrWhiteSpace(username) 
                ? "Label Printer - Dashboard - Viros Label Print Software - KEI Industry Ltd." 
                : $"Label Printer - Dashboard - Viros Label Print Software - KEI Industry Ltd. (Logged in as: {username})";
            Width = 1200; Height = 800;
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new System.Drawing.Size(1000, 600);
            WindowState = FormWindowState.Maximized;
            var appIcon = LabelPrinterApp.Services.LogoService.GetAppIcon();
            if (appIcon != null) Icon = appIcon;

            tabs.Dock = DockStyle.Fill;
            tabs.Padding = new System.Drawing.Point(10, 5);
            
            tpDesign = new TabPage("Design Label");
            tpPrint = new TabPage("Print Label");
            tpReports = new TabPage("Reports");

            tpDesign.Padding = new Padding(5);
            tpPrint.Padding = new Padding(5);
            tpReports.Padding = new Padding(5);

            bool isAdmin = string.Equals(username?.Trim(), "admin", StringComparison.OrdinalIgnoreCase);

            // Create form instances and keep references
            printForm = new PrintForm(isAdmin){ Dock = DockStyle.Fill };
            tpPrint.Controls.Add(printForm);

            if (isAdmin)
            {
                designForm = new DesignForm(){ Dock = DockStyle.Fill };
                reportsForm = new ReportsForm(){ Dock = DockStyle.Fill };

                // Set up communication between forms
                designForm.DesignSaved += () => printForm.RefreshDesigns();
                printForm.PrintCompleted += () => reportsForm.RefreshLogs();

                tpDesign.Controls.Add(designForm);
                tpReports.Controls.Add(reportsForm);

                tabs.TabPages.Add(tpDesign);
                tabs.TabPages.Add(tpPrint);
                tabs.TabPages.Add(tpReports);

                // Add password protection for Design Label tab (applies to admin)
                tabs.Selecting += OnTabSelecting;
            }
            else
            {
                designForm = null!;
                reportsForm = null!;

                // Non-admin (e.g., "user") only sees the Print Label tab
                tabs.TabPages.Add(tpPrint);
            }
            
            // Add auto-reset when switching to Print Label tab
            tabs.SelectedIndexChanged += (s, e) => {
                if (tabs.SelectedTab == tpPrint)
                {
                    // Trigger auto-reset when switching to Print Label page
                    printForm.TriggerAutoReset();
                }
                else if (isAdmin && tabs.SelectedTab == tpReports)
                {
                    reportsForm.RefreshLogs();
                }
            };

            Controls.Add(tabs);

            // Open Print Label tab by default for all users
            tabs.SelectedTab = tpPrint;
            this.Load += (s, e) => {
                var timer = new System.Windows.Forms.Timer { Interval = 100 };
                timer.Tick += (ts, te) => {
                    timer.Stop();
                    printForm.RefreshDesigns();
                    printForm.FocusQuantity();
                };
                timer.Start();
            };
        }

        private void OnTabSelecting(object? sender, TabControlCancelEventArgs e)
        {
            // Check if user is trying to access Design Label tab
            if (e.TabPage == tpDesign && !isDesignTabAuthenticated)
            {
                // Cancel the tab selection temporarily
                e.Cancel = true;
                
                // Show password dialog
                if (ShowDesignTabPasswordDialog())
                {
                    isDesignTabAuthenticated = true;
                    // Now allow access to the Design tab
                    tabs.SelectedTab = tpDesign;
                }
                // If password is wrong, stay on current tab
            }
        }

        private bool ShowDesignTabPasswordDialog()
        {
            var passwordForm = new Form
            {
                Text = "Design Label Access",
                Width = 400,
                Height = 200,
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false
            };

            var lblMessage = new Label
            {
                Text = "Enter password to access Design Label:",
                Left = 20,
                Top = 20,
                Width = 350,
                Height = 20
            };

            var txtPassword = new TextBox
            {
                Left = 20,
                Top = 50,
                Width = 340,
                Height = 25,
                PasswordChar = '•',
                Font = new System.Drawing.Font("Arial", 10)
            };

            var btnOK = new Button
            {
                Text = "OK",
                Left = 200,
                Top = 100,
                Width = 80,
                Height = 30,
                DialogResult = DialogResult.OK
            };

            var btnCancel = new Button
            {
                Text = "Cancel",
                Left = 290,
                Top = 100,
                Width = 80,
                Height = 30,
                DialogResult = DialogResult.Cancel
            };

            passwordForm.Controls.AddRange(new Control[] { lblMessage, txtPassword, btnOK, btnCancel });
            passwordForm.AcceptButton = btnOK;
            passwordForm.CancelButton = btnCancel;

            // Focus on password textbox when form loads
            passwordForm.Load += (s, e) => txtPassword.Focus();

            var result = passwordForm.ShowDialog(this);
            
            if (result == DialogResult.OK)
            {
                if (txtPassword.Text == DESIGN_TAB_PASSWORD)
                {
                    MessageBox.Show("Access granted to Design Label tab.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return true;
                }
                else
                {
                    MessageBox.Show("Incorrect password. Access denied.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
            }
            
            return false;
        }
    }
}
