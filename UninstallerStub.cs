using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Animation;
using Microsoft.Win32;

[assembly: AssemblyCompany("PT. Sankyu Indonesia")]
[assembly: AssemblyProduct("Timesheet Re Formatter to Spissy Template Uninstaller")]
[assembly: AssemblyDescription("Aplikasi ini hanya dipakai secara internal di PT. Sankyu Indonesia, untuk bantuan support hubungi rifki@sankyu.co.id atau rifkyawalulhuda@gmail.com")]
[assembly: AssemblyTitle("Timesheet Attendance Tool Uninstaller")]

namespace TimesheetAttendanceToolUninstall
{
    internal static class Program
    {
        private const string UninstallRegistryKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\TimesheetAttendanceTool";

        [STAThread]
        private static int Main()
        {
            var app = new Application();
            app.ShutdownMode = ShutdownMode.OnMainWindowClose;

            try
            {
                var window = new UninstallWindow(UninstallRegistryKey);
                app.Run(window);
                return window.ExitCode;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Uninstall Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return 1;
            }
        }
    }

    internal sealed class Palette
    {
        public Color Background;
        public Color Surface;
        public Color Border;
        public Color Text;
        public Color Muted;
        public Color Primary;
        public Color Success;
        public Color Danger;

        public static Palette For(bool dark)
        {
            var palette = new Palette();

            if (dark)
            {
                palette.Background = Color.FromRgb(0x0B, 0x12, 0x20);
                palette.Surface = Color.FromRgb(0x11, 0x1A, 0x2B);
                palette.Border = Color.FromRgb(0x1E, 0x29, 0x3B);
                palette.Text = Color.FromRgb(0xE2, 0xE8, 0xF0);
                palette.Muted = Color.FromRgb(0x94, 0xA3, 0xB8);
                palette.Primary = Color.FromRgb(0x3B, 0x82, 0xF6);
                palette.Success = Color.FromRgb(0x22, 0xC5, 0x5E);
                palette.Danger = Color.FromRgb(0xEF, 0x44, 0x44);
            }
            else
            {
                palette.Background = Color.FromRgb(0xF1, 0xF5, 0xF9);
                palette.Surface = Color.FromRgb(0xFF, 0xFF, 0xFF);
                palette.Border = Color.FromRgb(0xE2, 0xE8, 0xF0);
                palette.Text = Color.FromRgb(0x0F, 0x17, 0x2A);
                palette.Muted = Color.FromRgb(0x64, 0x74, 0x8B);
                palette.Primary = Color.FromRgb(0x25, 0x63, 0xEB);
                palette.Success = Color.FromRgb(0x16, 0xA3, 0x4A);
                palette.Danger = Color.FromRgb(0xDC, 0x26, 0x26);
            }

            return palette;
        }

        public SolidColorBrush Brush(Color color)
        {
            var brush = new SolidColorBrush(color);
            brush.Freeze();
            return brush;
        }
    }

    internal sealed class UninstallWindow : Window
    {
        private readonly string _registryKey;
        private readonly Palette _palette;
        private readonly string _installDir;
        private readonly ContentControl _host;
        private readonly Grid _footer;
        private readonly Button _primaryButton;
        private readonly Button _cancelButton;
        private readonly Button _doneButton;
        private readonly TextBlock _footerHint;

        private CheckBox _removeSettingsCheck;
        private Border _progressTrack;
        private Border _progressFill;
        private TextBlock _progressPercent;
        private TextBlock _statusText;
        private double _progressValue;
        private bool _removed;
        private int _step;
        private bool _dragging;
        private Point _dragOffset;

        public int ExitCode { get; private set; }

        public UninstallWindow(string registryKey)
        {
            _registryKey = registryKey;
            bool dark = ReadPreferredDark();
            _palette = Palette.For(dark);

            var exePath = Assembly.GetExecutingAssembly().Location;
            _installDir = Path.GetDirectoryName(exePath);

            Title = "Timesheet Attendance Tool Uninstall";
            Width = 640;
            Height = 430;
            WindowStyle = WindowStyle.None;
            ResizeMode = ResizeMode.NoResize;
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
            Background = _palette.Brush(_palette.Background);
            FontFamily = new FontFamily("Segoe UI");
            FontSize = 13;
            UseLayoutRounding = true;

            var root = new Grid();
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(52) });
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(68) });
            Content = root;

            root.Children.Add(BuildTitleBar());

            _host = new ContentControl();
            Grid.SetRow(_host, 1);
            root.Children.Add(_host);

            _footer = new Grid();
            _footer.Background = _palette.Brush(_palette.Surface);
            Grid.SetRow(_footer, 2);
            root.Children.Add(_footer);

            var footerLine = new Border();
            footerLine.BorderBrush = _palette.Brush(_palette.Border);
            footerLine.BorderThickness = new Thickness(0, 1, 0, 0);
            Grid.SetRow(footerLine, 2);
            root.Children.Add(footerLine);

            var footerContent = new Grid();
            footerContent.Margin = new Thickness(28, 0, 28, 0);
            _footer.Children.Add(footerContent);

            _footerHint = new TextBlock();
            _footerHint.Text = "Pengaturan tetap disimpan kecuali dipilih untuk dihapus.";
            _footerHint.FontSize = 11.5;
            _footerHint.Foreground = _palette.Brush(_palette.Muted);
            _footerHint.VerticalAlignment = VerticalAlignment.Center;
            _footerHint.TextWrapping = TextWrapping.Wrap;
            _footerHint.Margin = new Thickness(0, 0, 320, 0);
            footerContent.Children.Add(_footerHint);

            var buttons = new StackPanel();
            buttons.Orientation = Orientation.Horizontal;
            buttons.HorizontalAlignment = HorizontalAlignment.Right;
            buttons.VerticalAlignment = VerticalAlignment.Center;
            footerContent.Children.Add(buttons);

            _cancelButton = CreateButton("Batal", false, _palette.Danger);
            _cancelButton.Margin = new Thickness(0, 0, 8, 0);
            _cancelButton.Click += CancelClicked;
            buttons.Children.Add(_cancelButton);

            _primaryButton = CreateButton("Hapus", true, _palette.Danger);
            _primaryButton.Click += PrimaryClicked;
            buttons.Children.Add(_primaryButton);

            _doneButton = CreateButton("Tutup", true, _palette.Primary);
            _doneButton.Visibility = Visibility.Collapsed;
            _doneButton.Click += CloseClicked;
            buttons.Children.Add(_doneButton);

            if (string.IsNullOrWhiteSpace(_installDir) || !Directory.Exists(_installDir))
            {
                ShowStep(3);
            }
            else
            {
                ShowStep(0);
            }
        }

        private static bool ReadPreferredDark()
        {
            try
            {
                var statePath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "TimesheetAttendanceTool",
                    "user-state.json");

                if (!File.Exists(statePath))
                {
                    return false;
                }

                return File.ReadAllText(statePath).IndexOf("\"Dark\"", StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch
            {
                return false;
            }
        }

        private UIElement BuildTitleBar()
        {
            var bar = new Grid();
            bar.Background = _palette.Brush(_palette.Surface);
            bar.MouseLeftButtonDown += TitleBarMouseDown;

            var topLine = new Border();
            topLine.BorderBrush = _palette.Brush(_palette.Border);
            topLine.BorderThickness = new Thickness(0, 0, 0, 1);
            bar.Children.Add(topLine);

            var left = new StackPanel();
            left.Orientation = Orientation.Horizontal;
            left.Margin = new Thickness(28, 0, 0, 0);
            left.VerticalAlignment = VerticalAlignment.Center;
            bar.Children.Add(left);

            var mark = new Border();
            mark.Width = 26;
            mark.Height = 26;
            mark.CornerRadius = new CornerRadius(7);
            mark.Background = _palette.Brush(_palette.Danger);
            mark.VerticalAlignment = VerticalAlignment.Center;
            left.Children.Add(mark);

            var markText = new TextBlock();
            markText.Text = "TA";
            markText.FontSize = 11;
            markText.FontWeight = FontWeights.Bold;
            markText.Foreground = Brushes.White;
            markText.HorizontalAlignment = HorizontalAlignment.Center;
            markText.VerticalAlignment = VerticalAlignment.Center;
            mark.Child = markText;

            var title = new TextBlock();
            title.Text = "Timesheet Attendance Tool Uninstall";
            title.FontSize = 13;
            title.FontWeight = FontWeights.SemiBold;
            title.Foreground = _palette.Brush(_palette.Text);
            title.Margin = new Thickness(10, 0, 0, 0);
            title.VerticalAlignment = VerticalAlignment.Center;
            left.Children.Add(title);

            var close = new Button();
            close.Content = "\u2715";
            close.Width = 40;
            close.Height = 30;
            close.Margin = new Thickness(0, 0, 14, 0);
            close.HorizontalAlignment = HorizontalAlignment.Right;
            close.VerticalAlignment = VerticalAlignment.Center;
            close.Cursor = Cursors.Hand;
            close.Focusable = false;
            close.Foreground = _palette.Brush(_palette.Muted);
            close.Background = Brushes.Transparent;
            close.BorderThickness = new Thickness(0);
            close.Template = CreateFlatTemplate();
            close.Click += CancelClicked;
            bar.Children.Add(close);

            return bar;
        }

        private void TitleBarMouseDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ClickCount == 1)
            {
                _dragging = true;
                _dragOffset = e.GetPosition(this);
                CaptureMouse();
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);

            if (_dragging && e.LeftButton == MouseButtonState.Pressed)
            {
                var current = e.GetPosition(this);
                Left += current.X - _dragOffset.X;
                Top += current.Y - _dragOffset.Y;
            }
        }

        protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
        {
            base.OnMouseLeftButtonUp(e);
            _dragging = false;
            ReleaseMouseCapture();
        }

        private Button CreateButton(string text, bool primary, Color primaryColor)
        {
            var button = new Button();
            button.Content = text;
            button.Height = 38;
            button.MinWidth = 108;
            button.Padding = new Thickness(20, 0, 20, 0);
            button.Cursor = Cursors.Hand;
            button.FontSize = 13;
            button.FontWeight = primary ? FontWeights.SemiBold : FontWeights.Normal;
            button.Foreground = primary ? Brushes.White : _palette.Brush(_palette.Text);
            button.Background = primary ? _palette.Brush(primaryColor) : _palette.Brush(_palette.Surface);
            button.BorderBrush = _palette.Brush(_palette.Border);
            button.BorderThickness = primary ? new Thickness(0) : new Thickness(1);
            button.Template = CreateFlatTemplate();
            return button;
        }

        private static ControlTemplate CreateFlatTemplate()
        {
            var template = new ControlTemplate(typeof(Button));

            var border = new FrameworkElementFactory(typeof(Border));
            border.Name = "Bd";
            border.SetValue(Border.CornerRadiusProperty, new CornerRadius(8));
            border.SetBinding(Border.BackgroundProperty, CreateBinding("Background"));
            border.SetBinding(Border.BorderBrushProperty, CreateBinding("BorderBrush"));
            border.SetBinding(Border.BorderThicknessProperty, CreateBinding("BorderThickness"));
            border.SetBinding(Border.PaddingProperty, CreateBinding("Padding"));

            var presenter = new FrameworkElementFactory(typeof(ContentPresenter));
            presenter.SetValue(ContentPresenter.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            presenter.SetValue(ContentPresenter.VerticalAlignmentProperty, VerticalAlignment.Center);
            border.AppendChild(presenter);

            template.VisualTree = border;

            var hover = new Trigger();
            hover.Property = UIElement.IsMouseOverProperty;
            hover.Value = true;
            hover.Setters.Add(new Setter(Border.OpacityProperty, 0.86, "Bd"));
            template.Triggers.Add(hover);

            var pressed = new Trigger();
            pressed.Property = ButtonBase.IsPressedProperty;
            pressed.Value = true;
            pressed.Setters.Add(new Setter(Border.OpacityProperty, 0.7, "Bd"));
            template.Triggers.Add(pressed);

            var disabled = new Trigger();
            disabled.Property = UIElement.IsEnabledProperty;
            disabled.Value = false;
            disabled.Setters.Add(new Setter(Border.OpacityProperty, 0.45, "Bd"));
            template.Triggers.Add(disabled);

            return template;
        }

        private static Binding CreateBinding(string path)
        {
            var binding = new Binding(path);
            binding.RelativeSource = RelativeSource.TemplatedParent;
            return binding;
        }

        private TextBlock Label(string text, double size, Color color, bool semiBold)
        {
            var block = new TextBlock();
            block.Text = text;
            block.FontSize = size;
            block.Foreground = _palette.Brush(color);
            if (semiBold)
            {
                block.FontWeight = FontWeights.SemiBold;
            }
            block.TextWrapping = TextWrapping.Wrap;
            return block;
        }

        private Border Card()
        {
            var card = new Border();
            card.Background = _palette.Brush(_palette.Surface);
            card.BorderBrush = _palette.Brush(_palette.Border);
            card.BorderThickness = new Thickness(1);
            card.CornerRadius = new CornerRadius(12);
            card.Padding = new Thickness(20);
            return card;
        }

        private void ShowStep(int step)
        {
            _step = step;
            _host.Content = step == 0 ? (object)BuildConfirm() : step == 1 ? (object)BuildProgress() : (object)BuildDone();

            _cancelButton.Visibility = step == 2 || step == 3 ? Visibility.Collapsed : Visibility.Visible;
            _primaryButton.Visibility = step == 2 || step == 3 ? Visibility.Collapsed : Visibility.Visible;
            _doneButton.Visibility = step == 2 || step == 3 ? Visibility.Visible : Visibility.Collapsed;
            _footerHint.Visibility = step == 2 || step == 3 ? Visibility.Collapsed : Visibility.Visible;

            FadeIn(_host);
        }

        private static void FadeIn(UIElement element)
        {
            element.Opacity = 0;
            var animation = new DoubleAnimation(0, 1, TimeSpan.FromMilliseconds(180));
            animation.EasingFunction = new CubicEase { EasingMode = EasingMode.EaseOut };
            element.BeginAnimation(UIElement.OpacityProperty, animation);
        }

        private UIElement BuildConfirm()
        {
            var scroll = new ScrollViewer();
            scroll.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
            scroll.Padding = new Thickness(28, 22, 28, 22);

            var stack = new StackPanel();
            scroll.Content = stack;

            stack.Children.Add(Label("Hapus aplikasi ini?", 20, _palette.Text, true));

            var body = Label("Timesheet Attendance Tool akan dihapus dari komputer ini, termasuk shortcut Desktop dan Start Menu.", 13, _palette.Muted, false);
            body.Margin = new Thickness(0, 6, 0, 0);
            stack.Children.Add(body);

            var locationCard = Card();
            locationCard.Margin = new Thickness(0, 16, 0, 0);
            var locationStack = new StackPanel();
            locationCard.Child = locationStack;
            locationStack.Children.Add(Label("LOKASI TERPASANG", 11, _palette.Muted, true));
            var pathText = Label(_installDir, 12.5, _palette.Text, false);
            pathText.Margin = new Thickness(0, 6, 0, 0);
            locationStack.Children.Add(pathText);
            stack.Children.Add(locationCard);

            _removeSettingsCheck = new CheckBox();
            _removeSettingsCheck.Content = "Hapus juga pengaturan dan riwayat file terakhir";
            _removeSettingsCheck.Foreground = _palette.Brush(_palette.Text);
            _removeSettingsCheck.FontSize = 12.5;
            _removeSettingsCheck.Margin = new Thickness(0, 16, 0, 0);
            stack.Children.Add(_removeSettingsCheck);

            return scroll;
        }

        private UIElement BuildProgress()
        {
            var scroll = new ScrollViewer();
            scroll.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
            scroll.Padding = new Thickness(28, 22, 28, 22);

            var stack = new StackPanel();
            scroll.Content = stack;

            stack.Children.Add(Label("Menghapus aplikasi", 20, _palette.Text, true));

            var card = Card();
            card.Margin = new Thickness(0, 16, 0, 0);
            var cardStack = new StackPanel();
            card.Child = cardStack;
            stack.Children.Add(card);

            var percentRow = new Grid();
            cardStack.Children.Add(percentRow);

            var progressLabel = Label("PROGRES", 11, _palette.Muted, true);
            progressLabel.VerticalAlignment = VerticalAlignment.Center;
            percentRow.Children.Add(progressLabel);

            _progressPercent = Label("0%", 12, _palette.Text, true);
            _progressPercent.HorizontalAlignment = HorizontalAlignment.Right;
            _progressPercent.VerticalAlignment = VerticalAlignment.Center;
            percentRow.Children.Add(_progressPercent);

            _progressTrack = new Border();
            _progressTrack.Height = 8;
            _progressTrack.CornerRadius = new CornerRadius(4);
            _progressTrack.Margin = new Thickness(0, 10, 0, 0);
            _progressTrack.Background = _palette.Brush(_palette.Background);
            _progressTrack.SizeChanged += TrackSizeChanged;
            cardStack.Children.Add(_progressTrack);

            _progressFill = new Border();
            _progressFill.Height = 8;
            _progressFill.CornerRadius = new CornerRadius(4);
            _progressFill.HorizontalAlignment = HorizontalAlignment.Left;
            _progressFill.Background = _palette.Brush(_palette.Danger);
            _progressFill.Width = 0;
            _progressTrack.Child = _progressFill;

            _statusText = Label("Menyiapkan...", 12, _palette.Muted, false);
            _statusText.Margin = new Thickness(0, 14, 0, 0);
            cardStack.Children.Add(_statusText);

            return scroll;
        }

        private UIElement BuildDone()
        {
            var scroll = new ScrollViewer();
            scroll.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
            scroll.Padding = new Thickness(28, 22, 28, 22);

            var stack = new StackPanel();
            scroll.Content = stack;

            var badge = new Border();
            badge.Width = 46;
            badge.Height = 46;
            badge.CornerRadius = new CornerRadius(23);
            badge.Background = _palette.Brush(_palette.Success);
            badge.HorizontalAlignment = HorizontalAlignment.Left;
            stack.Children.Add(badge);

            var tick = new TextBlock();
            tick.Text = "\u2713";
            tick.FontSize = 22;
            tick.FontWeight = FontWeights.Bold;
            tick.Foreground = Brushes.White;
            tick.HorizontalAlignment = HorizontalAlignment.Center;
            tick.VerticalAlignment = VerticalAlignment.Center;
            badge.Child = tick;

            var heading = Label(_removed ? "Aplikasi sudah dihapus" : "Tidak ada yang perlu dihapus", 20, _palette.Text, true);
            heading.Margin = new Thickness(0, 14, 0, 0);
            stack.Children.Add(heading);

            var body = Label(
                _removed
                    ? "Timesheet Attendance Tool sudah dihapus dari komputer ini. Terima kasih telah memakai aplikasi ini."
                    : "Folder instalasi tidak ditemukan. Aplikasi mungkin sudah dihapus sebelumnya.",
                13,
                _palette.Muted,
                false);
            body.Margin = new Thickness(0, 6, 0, 0);
            stack.Children.Add(body);

            var support = Card();
            support.Margin = new Thickness(0, 16, 0, 0);
            var supportStack = new StackPanel();
            support.Child = supportStack;
            supportStack.Children.Add(Label("BUTUH BANTUAN?", 11, _palette.Muted, true));
            var email = Label("rifki@sankyu.co.id  /  rifkyawalulhuda@gmail.com", 13, _palette.Text, false);
            email.Margin = new Thickness(0, 6, 0, 0);
            supportStack.Children.Add(email);
            stack.Children.Add(support);

            return scroll;
        }

        private void CloseClicked(object sender, RoutedEventArgs e)
        {
            ExitCode = 0;
            Close();
        }

        private void CancelClicked(object sender, RoutedEventArgs e)
        {
            ExitCode = 0;
            Close();
        }

        private void PrimaryClicked(object sender, RoutedEventArgs e)
        {
            if (_step == 0)
            {
                ShowStep(1);
                RunRemoval();
            }
        }

        private void TrackSizeChanged(object sender, SizeChangedEventArgs e)
        {
            if (_progressTrack == null || _progressFill == null || _progressTrack.ActualWidth <= 0)
            {
                return;
            }

            _progressFill.Width = Math.Max(0, Math.Min(_progressTrack.ActualWidth, _progressTrack.ActualWidth * (_progressValue / 100.0)));
        }

        private void Report(string status, double percent)
        {
            if (_statusText != null)
            {
                _statusText.Text = status;
            }

            if (_progressPercent != null)
            {
                _progressPercent.Text = ((int)Math.Round(percent)) + "%";
            }

            _progressValue = percent;
            TrackSizeChanged(null, null);
            Pump();
        }

        private static void Pump()
        {
            var frame = new System.Windows.Threading.DispatcherFrame();
            System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(
                System.Windows.Threading.DispatcherPriority.Background,
                new Action(delegate { frame.Continue = false; }));
            System.Windows.Threading.Dispatcher.PushFrame(frame);
        }

        private void RunRemoval()
        {
            _primaryButton.IsEnabled = false;
            _cancelButton.IsEnabled = false;
            Cursor = Cursors.Wait;

            try
            {
                Report("Menghapus shortcut...", 18);
                RemoveShortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "Timesheet Attendance Tool.lnk"));
                RemoveShortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), "Timesheet Attendance Tool.lnk"));

                Report("Menghapus entri uninstaller...", 38);
                Registry.CurrentUser.DeleteSubKeyTree(_registryKey, false);

                if (_removeSettingsCheck != null && _removeSettingsCheck.IsChecked == true)
                {
                    Report("Menghapus pengaturan dan riwayat...", 54);
                    RemoveUserState();
                }

                Report("Menghapus file aplikasi...", 70);

                var cleanupScriptPath = Path.Combine(Path.GetTempPath(), "TimesheetAttendanceTool-Uninstall-" + Guid.NewGuid().ToString("N") + ".cmd");
                File.WriteAllText(
                    cleanupScriptPath,
                    "@echo off\r\n" +
                    "ping 127.0.0.1 -n 3 > nul\r\n" +
                    "for /l %%i in (1,1,30) do (\r\n" +
                    "  if not exist \"" + _installDir + "\" goto done\r\n" +
                    "  rmdir /s /q \"" + _installDir + "\" 2>nul\r\n" +
                    "  if not exist \"" + _installDir + "\" goto done\r\n" +
                    "  ping 127.0.0.1 -n 2 > nul\r\n" +
                    ")\r\n" +
                    ":done\r\n" +
                    "del /f /q \"%~f0\"\r\n");

                Process.Start(new ProcessStartInfo
                {
                    FileName = "cmd.exe",
                    Arguments = "/c \"" + cleanupScriptPath + "\"",
                    WindowStyle = ProcessWindowStyle.Hidden,
                    CreateNoWindow = true,
                    UseShellExecute = false
                });

                Report("Selesai.", 100);
                _removed = true;
                ShowStep(2);
            }
            catch (Exception ex)
            {
                Cursor = Cursors.Arrow;
                _primaryButton.IsEnabled = true;
                _cancelButton.IsEnabled = true;
                MessageBox.Show(ex.Message, "Uninstall Error", MessageBoxButton.OK, MessageBoxImage.Error);
                ExitCode = 1;
                ShowStep(0);
            }
        }

        private static void RemoveUserState()
        {
            var stateDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "TimesheetAttendanceTool");

            if (Directory.Exists(stateDir))
            {
                Directory.Delete(stateDir, true);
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
}
