using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyCompany("PT. Sankyu Indonesia")]
[assembly: AssemblyProduct("Timesheet Re Formatter to Spissy Template Uninstaller")]
[assembly: AssemblyDescription("Aplikasi ini hanya dipakai secara internal di PT. Sankyu Indonesia, untuk bantuan support hubungi rifki@sankyu.co.id atau rifkyawalulhuda@gmail.com")]
[assembly: AssemblyTitle("Timesheet Attendance Tool Uninstaller")]

internal static class Program
{
    private const string UninstallRegistryKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\TimesheetAttendanceTool";

    [STAThread]
    private static int Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        try
        {
            string exePath = Assembly.GetExecutingAssembly().Location;
            string installDir = Path.GetDirectoryName(exePath);
            if (string.IsNullOrWhiteSpace(installDir) || !Directory.Exists(installDir))
            {
                MessageBox.Show("Install directory could not be resolved.", "Uninstall Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return 1;
            }

            var confirm = MessageBox.Show(
                "This will remove Timesheet Attendance Tool from your computer. Do you want to continue?",
                "Confirm Uninstall",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes)
            {
                return 0;
            }

            RemoveShortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "Timesheet Attendance Tool.lnk"));
            RemoveShortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), "Timesheet Attendance Tool.lnk"));

            Registry.CurrentUser.DeleteSubKeyTree(UninstallRegistryKey, false);

            string cleanupScriptPath = Path.Combine(Path.GetTempPath(), "TimesheetAttendanceTool-Uninstall-" + Guid.NewGuid().ToString("N") + ".cmd");
            File.WriteAllText(
                cleanupScriptPath,
                "@echo off\r\n" +
                "ping 127.0.0.1 -n 3 > nul\r\n" +
                "rmdir /s /q \"" + installDir + "\"\r\n" +
                "del /f /q \"%~f0\"\r\n");

            Process.Start(new ProcessStartInfo
            {
                FileName = "cmd.exe",
                Arguments = "/c \"" + cleanupScriptPath + "\"",
                WindowStyle = ProcessWindowStyle.Hidden,
                CreateNoWindow = true,
                UseShellExecute = false
            });

            MessageBox.Show(
                "Timesheet Attendance Tool has been removed.",
                "Uninstall Complete",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            return 0;
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "Uninstall Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }

    private static void RemoveShortcut(string shortcutPath)
    {
        if (File.Exists(shortcutPath))
        {
            File.Delete(shortcutPath);
        }
    }
}
