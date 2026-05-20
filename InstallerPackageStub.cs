using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyCompany("PT. Sankyu Indonesia")]
[assembly: AssemblyProduct("Timesheet Re Formatter to Spissy Template Installer")]
[assembly: AssemblyDescription("Aplikasi ini hanya dipakai secara internal di PT. Sankyu Indonesia, untuk bantuan support hubungi rifki@sankyu.co.id atau rifkyawalulhuda@gmail.com")]
[assembly: AssemblyTitle("Timesheet Attendance Tool Installer")]

internal static class Program
{
    [STAThread]
    private static int Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        try
        {
            using (var form = new InstallerForm())
            {
                Application.Run(form);
                return form.ExitCode;
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                ex.Message,
                "Installer Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return 1;
        }
    }
}

internal enum InstallerStep
{
    Welcome = 0,
    Installing = 1,
    Finished = 2
}

internal sealed class InstallerForm : Form
{
    private const string ProductDisplayName = "Timesheet Re Formatter to Spissy Template";
    private const string ProductPublisher = "PT. Sankyu Indonesia";
    private const string ProductDisplayVersion = "1.0.0";
    private const string UninstallRegistryKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\TimesheetAttendanceTool";

    private readonly string _defaultInstallDir;
    private readonly string _desktopShortcutPath;
    private readonly string _startMenuShortcutPath;
    private readonly Panel _contentPanel;
    private readonly Panel _footerPanel;
    private readonly Button _backButton;
    private readonly Button _nextButton;
    private readonly Button _cancelButton;
    private readonly CheckBox _launchCheckBox;
    private readonly FolderBrowserDialog _folderBrowserDialog;

    private Panel _welcomePanel;
    private Panel _installPanel;
    private Panel _finishPanel;
    private TextBox _installLocationTextBox;
    private Label _installTargetLabel;
    private ProgressBar _progressBar;
    private Label _installStatusLabel;
    private Label _finishStatusLabel;
    private bool _installCompleted;
    private InstallerStep _currentStep;
    private string _selectedInstallDir;

    public int ExitCode { get; private set; }

    public InstallerForm()
    {
        Text = "Timesheet Attendance Tool Setup";
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ClientSize = new Size(700, 440);
        Font = new Font("Segoe UI", 9F, FontStyle.Regular, GraphicsUnit.Point);

        _defaultInstallDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Programs",
            "TimesheetAttendanceTool");
        _selectedInstallDir = _defaultInstallDir;

        _desktopShortcutPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
            "Timesheet Attendance Tool.lnk");
        _startMenuShortcutPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Programs),
            "Timesheet Attendance Tool.lnk");

        _folderBrowserDialog = new FolderBrowserDialog
        {
            Description = "Choose installation folder",
            SelectedPath = _selectedInstallDir,
            ShowNewFolderButton = true
        };

        var headerPanel = new Panel
        {
            Location = new Point(0, 0),
            Size = new Size(700, 84),
            BackColor = Color.White
        };
        Controls.Add(headerPanel);

        var headerTitle = new Label
        {
            Text = "Timesheet Attendance Tool Setup Wizard",
            Location = new Point(24, 18),
            Size = new Size(430, 26),
            Font = new Font("Segoe UI Semibold", 14F, FontStyle.Regular, GraphicsUnit.Point)
        };
        headerPanel.Controls.Add(headerTitle);

        var headerSubtitle = new Label
        {
            Text = "This wizard will install Timesheet Attendance Tool on your computer.",
            Location = new Point(24, 46),
            Size = new Size(500, 20),
            ForeColor = Color.DimGray
        };
        headerPanel.Controls.Add(headerSubtitle);

        _contentPanel = new Panel
        {
            Location = new Point(0, 84),
            Size = new Size(700, 300),
            BackColor = Color.FromArgb(248, 248, 248)
        };
        Controls.Add(_contentPanel);

        _footerPanel = new Panel
        {
            Location = new Point(0, 384),
            Size = new Size(700, 56),
            BackColor = Color.White
        };
        Controls.Add(_footerPanel);

        var topLine = new Panel
        {
            Location = new Point(0, 0),
            Size = new Size(700, 1),
            BackColor = Color.Gainsboro
        };
        _footerPanel.Controls.Add(topLine);

        _launchCheckBox = new CheckBox
        {
            Text = "Launch Timesheet Attendance Tool",
            Location = new Point(24, 18),
            Size = new Size(250, 24),
            Visible = false,
            Checked = true
        };
        _footerPanel.Controls.Add(_launchCheckBox);

        _backButton = new Button
        {
            Text = "< Back",
            Location = new Point(382, 14),
            Size = new Size(90, 28)
        };
        _backButton.Click += BackButton_Click;
        _footerPanel.Controls.Add(_backButton);

        _nextButton = new Button
        {
            Text = "Next >",
            Location = new Point(478, 14),
            Size = new Size(90, 28)
        };
        _nextButton.Click += NextButton_Click;
        _footerPanel.Controls.Add(_nextButton);

        _cancelButton = new Button
        {
            Text = "Cancel",
            Location = new Point(574, 14),
            Size = new Size(90, 28)
        };
        _cancelButton.Click += CancelButton_Click;
        _footerPanel.Controls.Add(_cancelButton);

        BuildWelcomePanel();
        BuildInstallPanel();
        BuildFinishPanel();
        ShowStep(InstallerStep.Welcome);
    }

    private void BuildWelcomePanel()
    {
        _welcomePanel = new Panel { Dock = DockStyle.Fill };

        var titleLabel = new Label
        {
            Text = "Welcome to the Timesheet Attendance Tool Setup Wizard",
            Location = new Point(24, 24),
            Size = new Size(620, 26),
            Font = new Font("Segoe UI Semibold", 12F, FontStyle.Regular, GraphicsUnit.Point)
        };
        _welcomePanel.Controls.Add(titleLabel);

        var bodyLabel = new Label
        {
            Text = "Setup will install Timesheet Re Formatter to Spissy Template for the current Windows user." +
                   Environment.NewLine + Environment.NewLine +
                   "Company: PT. Sankyu Indonesia" + Environment.NewLine +
                   "Product: Timesheet Re Formatter to Spissy Template" + Environment.NewLine + Environment.NewLine +
                   "Click Next to continue.",
            Location = new Point(24, 68),
            Size = new Size(620, 120)
        };
        _welcomePanel.Controls.Add(bodyLabel);

        var locationCaption = new Label
        {
            Text = "Install location:",
            Location = new Point(24, 204),
            Size = new Size(120, 22)
        };
        _welcomePanel.Controls.Add(locationCaption);

        _installLocationTextBox = new TextBox
        {
            Location = new Point(24, 228),
            Size = new Size(520, 24),
            Text = _selectedInstallDir
        };
        _welcomePanel.Controls.Add(_installLocationTextBox);

        var browseButton = new Button
        {
            Text = "Browse...",
            Location = new Point(550, 226),
            Size = new Size(94, 28)
        };
        browseButton.Click += BrowseInstallLocation_Click;
        _welcomePanel.Controls.Add(browseButton);

        var hintLabel = new Label
        {
            Text = "Tip: the application will also create Start Menu and Desktop shortcuts.",
            Location = new Point(24, 262),
            Size = new Size(620, 22),
            ForeColor = Color.DimGray
        };
        _welcomePanel.Controls.Add(hintLabel);

        _contentPanel.Controls.Add(_welcomePanel);
    }

    private void BuildInstallPanel()
    {
        _installPanel = new Panel { Dock = DockStyle.Fill };

        var titleLabel = new Label
        {
            Text = "Ready to Install",
            Location = new Point(24, 24),
            Size = new Size(260, 26),
            Font = new Font("Segoe UI Semibold", 12F, FontStyle.Regular, GraphicsUnit.Point)
        };
        _installPanel.Controls.Add(titleLabel);

        _installTargetLabel = new Label
        {
            Text = "Install location: " + _selectedInstallDir,
            Location = new Point(24, 64),
            Size = new Size(620, 40)
        };
        _installPanel.Controls.Add(_installTargetLabel);

        _progressBar = new ProgressBar
        {
            Location = new Point(24, 124),
            Size = new Size(620, 20),
            Style = ProgressBarStyle.Continuous,
            Minimum = 0,
            Maximum = 100,
            Value = 0
        };
        _installPanel.Controls.Add(_progressBar);

        _installStatusLabel = new Label
        {
            Text = "Waiting for installation to start.",
            Location = new Point(24, 156),
            Size = new Size(620, 22)
        };
        _installPanel.Controls.Add(_installStatusLabel);

        _contentPanel.Controls.Add(_installPanel);
    }

    private void BuildFinishPanel()
    {
        _finishPanel = new Panel { Dock = DockStyle.Fill };

        var titleLabel = new Label
        {
            Text = "Completing the Timesheet Attendance Tool Setup Wizard",
            Location = new Point(24, 24),
            Size = new Size(620, 26),
            Font = new Font("Segoe UI Semibold", 12F, FontStyle.Regular, GraphicsUnit.Point)
        };
        _finishPanel.Controls.Add(titleLabel);

        _finishStatusLabel = new Label
        {
            Text = "Timesheet Attendance Tool has been installed on your computer.",
            Location = new Point(24, 68),
            Size = new Size(620, 44)
        };
        _finishPanel.Controls.Add(_finishStatusLabel);

        var supportLabel = new Label
        {
            Text = "Support: rifki@sankyu.co.id / rifkyawalulhuda@gmail.com",
            Location = new Point(24, 124),
            Size = new Size(620, 22),
            ForeColor = Color.DimGray
        };
        _finishPanel.Controls.Add(supportLabel);

        _contentPanel.Controls.Add(_finishPanel);
    }

    private void BrowseInstallLocation_Click(object sender, EventArgs e)
    {
        _folderBrowserDialog.SelectedPath = _installLocationTextBox.Text;
        if (_folderBrowserDialog.ShowDialog(this) == DialogResult.OK)
        {
            _installLocationTextBox.Text = _folderBrowserDialog.SelectedPath;
        }
    }

    private void ShowStep(InstallerStep step)
    {
        _currentStep = step;
        _welcomePanel.Visible = step == InstallerStep.Welcome;
        _installPanel.Visible = step == InstallerStep.Installing;
        _finishPanel.Visible = step == InstallerStep.Finished;

        _backButton.Visible = step == InstallerStep.Installing && !_installCompleted;
        _backButton.Enabled = step == InstallerStep.Installing && !_installCompleted;

        _launchCheckBox.Visible = step == InstallerStep.Finished;

        switch (step)
        {
            case InstallerStep.Welcome:
                _nextButton.Text = "Next >";
                _nextButton.Enabled = true;
                _cancelButton.Text = "Cancel";
                _cancelButton.Enabled = true;
                break;
            case InstallerStep.Installing:
                _nextButton.Text = _installCompleted ? "Next >" : "Install";
                _nextButton.Enabled = true;
                _cancelButton.Text = "Cancel";
                _cancelButton.Enabled = !_installCompleted;
                _installTargetLabel.Text = "Install location: " + _selectedInstallDir;
                break;
            case InstallerStep.Finished:
                _nextButton.Text = "Finish";
                _nextButton.Enabled = true;
                _cancelButton.Visible = false;
                break;
        }

        if (step != InstallerStep.Finished)
        {
            _cancelButton.Visible = true;
        }
    }

    private void BackButton_Click(object sender, EventArgs e)
    {
        if (_currentStep == InstallerStep.Installing && !_installCompleted)
        {
            ShowStep(InstallerStep.Welcome);
        }
    }

    private void NextButton_Click(object sender, EventArgs e)
    {
        if (_currentStep == InstallerStep.Welcome)
        {
            if (!ResolveInstallLocation())
            {
                return;
            }

            ShowStep(InstallerStep.Installing);
            return;
        }

        if (_currentStep == InstallerStep.Installing)
        {
            if (!_installCompleted)
            {
                RunInstallation();
            }
            else
            {
                ShowStep(InstallerStep.Finished);
            }

            return;
        }

        if (_currentStep == InstallerStep.Finished)
        {
            if (_launchCheckBox.Checked)
            {
                LaunchApplication();
            }

            ExitCode = 0;
            Close();
        }
    }

    private void CancelButton_Click(object sender, EventArgs e)
    {
        ExitCode = 0;
        Close();
    }

    private bool ResolveInstallLocation()
    {
        var requestedPath = _installLocationTextBox.Text.Trim();
        if (string.IsNullOrWhiteSpace(requestedPath))
        {
            MessageBox.Show(this, "Please choose an install location.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        try
        {
            _selectedInstallDir = Path.GetFullPath(requestedPath);
            return true;
        }
        catch
        {
            MessageBox.Show(this, "Install location is not valid.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }
    }

    private void RunInstallation()
    {
        try
        {
            ToggleBusyState(true);
            UpdateInstallStatus("Preparing installation...", 8);

            Directory.CreateDirectory(_selectedInstallDir);
            ExtractResources();

            var appExePath = Path.Combine(_selectedInstallDir, "TimesheetAttendanceTool.exe");
            var uninstallExePath = Path.Combine(_selectedInstallDir, "TimesheetAttendanceToolUninstall.exe");

            UpdateInstallStatus("Creating shortcuts...", 82);
            CreateShortcut(_desktopShortcutPath, appExePath, _selectedInstallDir);
            CreateShortcut(_startMenuShortcutPath, appExePath, _selectedInstallDir);

            UpdateInstallStatus("Registering uninstall information...", 92);
            WriteUninstallRegistration(appExePath, uninstallExePath);

            UpdateInstallStatus("Installation completed successfully.", 100);
            _finishStatusLabel.Text = "Timesheet Attendance Tool has been installed successfully." +
                                      Environment.NewLine +
                                      "Click Finish to exit Setup.";
            _installCompleted = true;
            ToggleBusyState(false);
            ShowStep(InstallerStep.Finished);
        }
        catch (Exception ex)
        {
            ToggleBusyState(false);
            UpdateInstallStatus("Installation failed.", 0);
            MessageBox.Show(
                ex.Message,
                "Installation Failed",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            ExitCode = 1;
        }
    }

    private void ExtractResources()
    {
        var resources = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "PayloadToolExe", "TimesheetAttendanceTool.exe" },
            { "PayloadToolScript", "TimesheetAttendanceTool.ps1" },
            { "PayloadContext", "TimesheetAttendanceTool.context.json" },
            { "PayloadGuide", "TimesheetAttendanceTool-Guide.md" },
            { "PayloadSingleConvertScript", Path.Combine("scripts", "convert-timesheet-upload.ps1") },
            { "PayloadBatchConvertScript", Path.Combine("scripts", "convert-timesheet-upload-batch.ps1") },
            { "PayloadPreviewScript", Path.Combine("scripts", "list-timesheet-employees.ps1") },
            { "PayloadUninstallerExe", "TimesheetAttendanceToolUninstall.exe" }
        };

        int index = 0;
        foreach (var item in resources)
        {
            index++;
            int percent = 10 + (index * 64 / resources.Count);
            UpdateInstallStatus("Installing " + item.Value + "...", percent);

            using (var input = Assembly.GetExecutingAssembly().GetManifestResourceStream(item.Key))
            {
                if (input == null)
                {
                    throw new InvalidOperationException("Embedded resource not found: " + item.Key);
                }

                var destinationPath = Path.Combine(_selectedInstallDir, item.Value);
                var destinationDirectory = Path.GetDirectoryName(destinationPath);
                if (!string.IsNullOrWhiteSpace(destinationDirectory))
                {
                    Directory.CreateDirectory(destinationDirectory);
                }

                using (var output = File.Create(destinationPath))
                {
                    input.CopyTo(output);
                }
            }
        }
    }

    private void WriteUninstallRegistration(string appExePath, string uninstallExePath)
    {
        using (var key = Registry.CurrentUser.CreateSubKey(UninstallRegistryKey))
        {
            if (key == null)
            {
                throw new InvalidOperationException("Unable to create uninstall registry entry.");
            }

            key.SetValue("DisplayName", ProductDisplayName);
            key.SetValue("Publisher", ProductPublisher);
            key.SetValue("DisplayVersion", ProductDisplayVersion);
            key.SetValue("InstallLocation", _selectedInstallDir);
            key.SetValue("DisplayIcon", appExePath);
            key.SetValue("UninstallString", "\"" + uninstallExePath + "\"");
            key.SetValue("QuietUninstallString", "\"" + uninstallExePath + "\"");
            key.SetValue("NoModify", 1, RegistryValueKind.DWord);
            key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
        }
    }

    private void LaunchApplication()
    {
        var appExePath = Path.Combine(_selectedInstallDir, "TimesheetAttendanceTool.exe");
        if (!File.Exists(appExePath))
        {
            return;
        }

        Process.Start(new ProcessStartInfo
        {
            FileName = appExePath,
            WorkingDirectory = _selectedInstallDir,
            UseShellExecute = true
        });
    }

    private void CreateShortcut(string shortcutPath, string targetPath, string workingDirectory)
    {
        Type shellType = Type.GetTypeFromProgID("WScript.Shell");
        if (shellType == null)
        {
            return;
        }

        object shell = Activator.CreateInstance(shellType);
        try
        {
            object shortcut = shellType.InvokeMember(
                "CreateShortcut",
                BindingFlags.InvokeMethod,
                null,
                shell,
                new object[] { shortcutPath });

            Type shortcutType = shortcut.GetType();
            shortcutType.InvokeMember("TargetPath", BindingFlags.SetProperty, null, shortcut, new object[] { targetPath });
            shortcutType.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, shortcut, new object[] { workingDirectory });
            shortcutType.InvokeMember("IconLocation", BindingFlags.SetProperty, null, shortcut, new object[] { targetPath + ",0" });
            shortcutType.InvokeMember("Description", BindingFlags.SetProperty, null, shortcut, new object[] { "Timesheet Attendance Tool" });
            shortcutType.InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
        }
        finally
        {
            try
            {
                System.Runtime.InteropServices.Marshal.FinalReleaseComObject(shell);
            }
            catch
            {
            }
        }
    }

    private void ToggleBusyState(bool isBusy)
    {
        _backButton.Enabled = !isBusy && _currentStep == InstallerStep.Installing && !_installCompleted;
        _nextButton.Enabled = !isBusy;
        _cancelButton.Enabled = !isBusy;
        _installLocationTextBox.Enabled = !isBusy;
        Cursor = isBusy ? Cursors.WaitCursor : Cursors.Default;
    }

    private void UpdateInstallStatus(string text, int progressValue)
    {
        _installStatusLabel.Text = text;
        _progressBar.Value = Math.Max(_progressBar.Minimum, Math.Min(_progressBar.Maximum, progressValue));
        _installStatusLabel.Refresh();
        _progressBar.Refresh();
        Application.DoEvents();
    }
}
