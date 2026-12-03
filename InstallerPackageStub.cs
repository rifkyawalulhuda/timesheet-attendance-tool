using System;
using System.Collections.Generic;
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
[assembly: AssemblyProduct("Timesheet Re Formatter to Spissy Template Installer")]
[assembly: AssemblyDescription("Aplikasi ini hanya dipakai secara internal di PT. Sankyu Indonesia, untuk bantuan support hubungi rifki@sankyu.co.id atau rifkyawalulhuda@gmail.com")]
[assembly: AssemblyTitle("Timesheet Attendance Tool Installer")]

namespace TimesheetAttendanceToolSetup
{
    internal static class Program
    {
        [STAThread]
        private static int Main()
        {
            var app = new Application();
            app.ShutdownMode = ShutdownMode.OnMainWindowClose;

            try
            {
                var window = new InstallerWindow();
                app.Run(window);
                return window.ExitCode;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.Message,
                    "Installer Error",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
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

    internal sealed class InstallerWindow : Window
    {
        private const string ProductDisplayName = "Timesheet Re Formatter to Spissy Template";
        private const string ProductPublisher = "PT. Sankyu Indonesia";
        private const string ProductDisplayVersion = "1.0.2";
        private const string UninstallRegistryKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\TimesheetAttendanceTool";

        private readonly Palette _palette;
        private readonly string _defaultInstallDir;
        private readonly string _desktopShortcutPath;
        private readonly string _startMenuShortcutPath;

        private readonly Grid _root;
        private readonly ContentControl _host;
        private readonly Grid _footer;
        private readonly TextBlock _footerHint;
        private readonly Button _backButton;
        private readonly Button _nextButton;
        private readonly Button _cancelButton;
        private readonly CheckBox _launchCheckBox;

        private TextBox _installLocationBox;
        private TextBlock _locationError;
        private TextBlock _installTargetText;
        private Border _progressFill;
        private Border _progressTrack;
        private TextBlock _progressPercent;
        private TextBlock _installStatusText;
        private TextBlock _finishHeadline;
        private StackPanel _stepList;

        private bool _installCompleted;
        private int _step;
        private string _selectedInstallDir;
        private bool _dragging;
        private Point _dragOffset;

        public int ExitCode { get; private set; }

        public InstallerWindow()
        {
            bool dark = ReadPreferredDark();
            _palette = Palette.For(dark);

            Title = "Timesheet Attendance Tool Setup";
            Width = 780;
            Height = 640;
            WindowStyle = WindowStyle.None;
            ResizeMode = ResizeMode.NoResize;
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
            Background = _palette.Brush(_palette.Background);
            FontFamily = new FontFamily("Segoe UI");
            FontSize = 13;
            UseLayoutRounding = true;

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

            _root = new Grid();
            _root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(52) });
            _root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            _root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(72) });
            Content = _root;

            _root.Children.Add(BuildTitleBar());

            _host = new ContentControl();
            Grid.SetRow(_host, 1);
            _root.Children.Add(_host);

            _footer = new Grid();
            Grid.SetRow(_footer, 2);
            _footer.Background = _palette.Brush(_palette.Surface);
            _root.Children.Add(_footer);

            var footerTopLine = new Border();
            footerTopLine.BorderBrush = _palette.Brush(_palette.Border);
            footerTopLine.BorderThickness = new Thickness(0, 1, 0, 0);
            Grid.SetRow(_footer, 2);
            _root.Children.Add(footerTopLine);

            var footerContent = new Grid();
            footerContent.Margin = new Thickness(28, 0, 28, 0);
            _footer.Children.Add(footerContent);

            _launchCheckBox = new CheckBox();
            _launchCheckBox.Content = "Buka aplikasi setelah selesai";
            _launchCheckBox.Foreground = _palette.Brush(_palette.Text);
            _launchCheckBox.VerticalAlignment = VerticalAlignment.Center;
            _launchCheckBox.HorizontalAlignment = HorizontalAlignment.Left;
            _launchCheckBox.Visibility = Visibility.Collapsed;
            _launchCheckBox.IsChecked = true;
            footerContent.Children.Add(_launchCheckBox);

            _footerHint = new TextBlock();
            _footerHint.Text = "Butuh bantuan? rifki@sankyu.co.id";
            _footerHint.FontSize = 11.5;
            _footerHint.Foreground = _palette.Brush(_palette.Muted);
            _footerHint.VerticalAlignment = VerticalAlignment.Center;
            _footerHint.HorizontalAlignment = HorizontalAlignment.Left;
            footerContent.Children.Add(_footerHint);

            var buttonRow = new StackPanel();
            buttonRow.Orientation = Orientation.Horizontal;
            buttonRow.HorizontalAlignment = HorizontalAlignment.Right;
            buttonRow.VerticalAlignment = VerticalAlignment.Center;
            footerContent.Children.Add(buttonRow);

            _backButton = CreateButton("Kembali", false);
            _backButton.Margin = new Thickness(0, 0, 8, 0);
            _backButton.Click += BackClicked;
            buttonRow.Children.Add(_backButton);

            _nextButton = CreateButton("Lanjut", true);
            _nextButton.Margin = new Thickness(0, 0, 8, 0);
            _nextButton.Click += NextClicked;
            buttonRow.Children.Add(_nextButton);

            _cancelButton = CreateButton("Batal", false);
            _cancelButton.Click += CancelClicked;
            buttonRow.Children.Add(_cancelButton);

            ShowStep(0);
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

                var text = File.ReadAllText(statePath);
                return text.IndexOf("\"Dark\"", StringComparison.OrdinalIgnoreCase) >= 0;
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
            mark.Background = _palette.Brush(_palette.Primary);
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
            title.Text = "Timesheet Attendance Tool Setup";
            title.FontSize = 13;
            title.FontWeight = FontWeights.SemiBold;
            title.Foreground = _palette.Brush(_palette.Text);
            title.Margin = new Thickness(10, 0, 0, 0);
            title.VerticalAlignment = VerticalAlignment.Center;
            left.Children.Add(title);

            var badge = new Border();
            badge.CornerRadius = new CornerRadius(5);
            badge.Padding = new Thickness(7, 2, 7, 2);
            badge.Margin = new Thickness(10, 0, 0, 0);
            badge.VerticalAlignment = VerticalAlignment.Center;
            badge.Background = _palette.Brush(_palette.Background);
            left.Children.Add(badge);

            var badgeText = new TextBlock();
            badgeText.Text = "v" + ProductDisplayVersion;
            badgeText.FontSize = 10.5;
            badgeText.Foreground = _palette.Brush(_palette.Muted);
            badge.Child = badgeText;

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
            close.Template = CreateFlatButtonTemplate(_palette, false);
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

        private Button CreateButton(string text, bool primary)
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
            button.Background = primary ? _palette.Brush(_palette.Primary) : _palette.Brush(_palette.Surface);
            button.BorderBrush = _palette.Brush(_palette.Border);
            button.BorderThickness = primary ? new Thickness(0) : new Thickness(1);
            button.Template = CreateFlatButtonTemplate(_palette, primary);
            return button;
        }

        private static ControlTemplate CreateFlatButtonTemplate(Palette palette, bool primary)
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

        private void ShowStep(int step)
        {
            _step = step;
            _host.Content = step == 0 ? (object)BuildWelcome() : step == 1 ? (object)BuildInstall() : (object)BuildFinish();

            _launchCheckBox.Visibility = step == 2 ? Visibility.Visible : Visibility.Collapsed;
            _footerHint.Visibility = step == 2 ? Visibility.Collapsed : Visibility.Visible;

            _backButton.Visibility = step == 0 ? Visibility.Collapsed : Visibility.Visible;
            _backButton.IsEnabled = step == 1 && !_installCompleted;

            if (step == 0)
            {
                _nextButton.Content = "Lanjut";
                _cancelButton.Content = "Batal";
                _cancelButton.Visibility = Visibility.Visible;
                _footerHint.Text = "Butuh bantuan? rifki@sankyu.co.id";
            }
            else if (step == 1)
            {
                _nextButton.Content = _installCompleted ? "Lanjut" : "Pasang";
                _cancelButton.Content = "Batal";
                _cancelButton.Visibility = _installCompleted ? Visibility.Collapsed : Visibility.Visible;
                _footerHint.Text = "Semua file dipasang untuk pengguna Windows ini.";
            }
            else
            {
                _nextButton.Content = "Selesai";
                _cancelButton.Visibility = Visibility.Collapsed;
            }

            FadeIn(_host);
        }

        private static void FadeIn(UIElement element)
        {
            element.Opacity = 0;
            var animation = new DoubleAnimation(0, 1, TimeSpan.FromMilliseconds(180));
            animation.EasingFunction = new CubicEase { EasingMode = EasingMode.EaseOut };
            element.BeginAnimation(UIElement.OpacityProperty, animation);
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

        private UIElement BuildWelcome()
        {
            var scroll = new ScrollViewer();
            scroll.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
            scroll.Padding = new Thickness(28, 22, 28, 22);

            var stack = new StackPanel();
            scroll.Content = stack;

            stack.Children.Add(Label("Selamat datang", 21, _palette.Text, true));
            var intro = Label("Setup akan memasang Timesheet Re Formatter to Spissy Template untuk pengguna Windows ini.", 13, _palette.Muted, false);
            intro.Margin = new Thickness(0, 6, 0, 0);
            stack.Children.Add(intro);

            var info = Card();
            info.Margin = new Thickness(0, 18, 0, 0);
            var infoStack = new StackPanel();
            info.Child = infoStack;
            infoStack.Children.Add(InfoRow("Perusahaan", ProductPublisher));
            var productRow = InfoRow("Produk", ProductDisplayName);
            productRow.Margin = new Thickness(0, 10, 0, 0);
            infoStack.Children.Add(productRow);
            var versionRow = InfoRow("Versi", ProductDisplayVersion);
            versionRow.Margin = new Thickness(0, 10, 0, 0);
            infoStack.Children.Add(versionRow);
            stack.Children.Add(info);

            var locationLabel = Label("Lokasi instalasi", 12, _palette.Muted, true);
            locationLabel.Margin = new Thickness(0, 20, 0, 8);
            stack.Children.Add(locationLabel);

            var locationRow = new Grid();
            locationRow.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            locationRow.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            stack.Children.Add(locationRow);

            var boxBorder = new Border();
            boxBorder.Background = _palette.Brush(_palette.Surface);
            boxBorder.BorderBrush = _palette.Brush(_palette.Border);
            boxBorder.BorderThickness = new Thickness(1);
            boxBorder.CornerRadius = new CornerRadius(8);
            boxBorder.Padding = new Thickness(10, 0, 10, 0);
            boxBorder.Height = 40;
            locationRow.Children.Add(boxBorder);

            _installLocationBox = new TextBox();
            _installLocationBox.Text = _selectedInstallDir;
            _installLocationBox.FontSize = 13;
            _installLocationBox.VerticalContentAlignment = VerticalAlignment.Center;
            _installLocationBox.Background = Brushes.Transparent;
            _installLocationBox.BorderThickness = new Thickness(0);
            _installLocationBox.Foreground = _palette.Brush(_palette.Text);
            _installLocationBox.CaretBrush = _palette.Brush(_palette.Text);
            boxBorder.Child = _installLocationBox;

            var browse = CreateButton("Pilih folder", false);
            browse.MinWidth = 118;
            browse.Height = 40;
            browse.Margin = new Thickness(8, 0, 0, 0);
            Grid.SetColumn(browse, 1);
            browse.Click += BrowseClicked;
            locationRow.Children.Add(browse);

            _locationError = Label("", 11.5, _palette.Danger, false);
            _locationError.Margin = new Thickness(0, 8, 0, 0);
            _locationError.Visibility = Visibility.Collapsed;
            stack.Children.Add(_locationError);

            var tip = Label("Microsoft Excel desktop harus terpasang pada perangkat ini.", 11.5, _palette.Muted, false);
            tip.Margin = new Thickness(0, 14, 0, 0);
            stack.Children.Add(tip);

            var bundle = Card();
            bundle.Margin = new Thickness(0, 18, 0, 0);
            var bundleStack = new StackPanel();
            bundle.Child = bundleStack;
            var bundleTitle = Label("YANG AKAN DIPASANG", 10.5, _palette.Muted, true);
            bundleTitle.Margin = new Thickness(0, 0, 0, 8);
            bundleStack.Children.Add(bundleTitle);
            bundleStack.Children.Add(ChecklistRow("Aplikasi desktop dan worker script Excel"));
            var row2 = ChecklistRow("Shortcut Desktop dan Start Menu");
            row2.Margin = new Thickness(0, 8, 0, 0);
            bundleStack.Children.Add(row2);
            var row3 = ChecklistRow("Entri uninstall di Windows Settings");
            row3.Margin = new Thickness(0, 8, 0, 0);
            bundleStack.Children.Add(row3);
            stack.Children.Add(bundle);

            return scroll;
        }

        private Grid ChecklistRow(string text)
        {
            var row = new Grid();
            row.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            row.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

            var dot = new Border();
            dot.Width = 6;
            dot.Height = 6;
            dot.CornerRadius = new CornerRadius(3);
            dot.Background = _palette.Brush(_palette.Primary);
            dot.VerticalAlignment = VerticalAlignment.Center;
            dot.Margin = new Thickness(0, 0, 10, 0);
            row.Children.Add(dot);

            var label = Label(text, 12.5, _palette.Text, false);
            label.VerticalAlignment = VerticalAlignment.Center;
            Grid.SetColumn(label, 1);
            row.Children.Add(label);

            return row;
        }

        private Grid InfoRow(string label, string value)
        {
            var row = new Grid();
            row.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            row.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

            var left = Label(label, 12, _palette.Muted, false);
            left.VerticalAlignment = VerticalAlignment.Center;
            row.Children.Add(left);

            var right = Label(value, 13, _palette.Text, false);
            right.HorizontalAlignment = HorizontalAlignment.Right;
            right.TextAlignment = TextAlignment.Right;
            right.VerticalAlignment = VerticalAlignment.Center;
            Grid.SetColumn(right, 1);
            row.Children.Add(right);

            return row;
        }

        private UIElement BuildInstall()
        {
            var scroll = new ScrollViewer();
            scroll.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
            scroll.Padding = new Thickness(28, 22, 28, 22);

            var stack = new StackPanel();
            scroll.Content = stack;

            stack.Children.Add(Label("Siap memasang", 21, _palette.Text, true));

            _installTargetText = Label("Tujuan: " + _selectedInstallDir, 12, _palette.Muted, false);
            _installTargetText.Margin = new Thickness(0, 6, 0, 0);
            stack.Children.Add(_installTargetText);

            var progressCard = Card();
            progressCard.Margin = new Thickness(0, 18, 0, 0);
            var progressStack = new StackPanel();
            progressCard.Child = progressStack;
            stack.Children.Add(progressCard);

            var percentRow = new Grid();
            progressStack.Children.Add(percentRow);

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
            progressStack.Children.Add(_progressTrack);

            _progressFill = new Border();
            _progressFill.Height = 8;
            _progressFill.CornerRadius = new CornerRadius(4);
            _progressFill.HorizontalAlignment = HorizontalAlignment.Left;
            _progressFill.Background = _palette.Brush(_palette.Primary);
            _progressFill.Width = 0;
            _progressTrack.Child = _progressFill;

            _installStatusText = Label("Menunggu proses instalasi dimulai.", 12, _palette.Muted, false);
            _installStatusText.Margin = new Thickness(0, 14, 0, 0);
            stack.Children.Add(_installStatusText);

            _stepList = new StackPanel();
            _stepList.Margin = new Thickness(0, 16, 0, 0);
            stack.Children.Add(_stepList);

            AddStepRow("Menyiapkan folder instalasi");
            AddStepRow("Menyalin file aplikasi");
            AddStepRow("Membuat shortcut");
            AddStepRow("Mendaftarkan uninstaller");

            _progressTrack.SizeChanged += ProgressTrackSizeChanged;

            return scroll;
        }

        private void AddStepRow(string text)
        {
            var row = new StackPanel();
            row.Orientation = Orientation.Horizontal;
            row.Margin = new Thickness(0, 0, 0, 7);

            var dot = new System.Windows.Shapes.Ellipse();
            dot.Width = 7;
            dot.Height = 7;
            dot.Fill = _palette.Brush(_palette.Border);
            dot.VerticalAlignment = VerticalAlignment.Center;
            row.Children.Add(dot);

            var label = Label(text, 12, _palette.Muted, false);
            label.Margin = new Thickness(9, 0, 0, 0);
            label.VerticalAlignment = VerticalAlignment.Center;
            row.Children.Add(label);

            _stepList.Children.Add(row);
        }

        private void MarkStep(int index, bool done)
        {
            if (_stepList == null || index < 0 || index >= _stepList.Children.Count)
            {
                return;
            }

            var row = (StackPanel)_stepList.Children[index];
            var dot = (System.Windows.Shapes.Ellipse)row.Children[0];
            var label = (TextBlock)row.Children[1];

            if (done)
            {
                dot.Fill = _palette.Brush(_palette.Success);
                label.Foreground = _palette.Brush(_palette.Text);
            }
            else
            {
                dot.Fill = _palette.Brush(_palette.Primary);
            }
        }

        private void ProgressTrackSizeChanged(object sender, SizeChangedEventArgs e)
        {
            UpdateProgressWidth();
        }

        private void UpdateProgressWidth()
        {
            if (_progressTrack == null || _progressFill == null)
            {
                return;
            }

            double available = _progressTrack.ActualWidth;
            if (available <= 0)
            {
                return;
            }

            _progressFill.Width = Math.Max(0, Math.Min(available, available * (_progressValue / 100.0)));
        }

        private double _progressValue;

        private UIElement BuildFinish()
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

            var heading = Label("Instalasi selesai", 21, _palette.Text, true);
            heading.Margin = new Thickness(0, 14, 0, 0);
            stack.Children.Add(heading);

            _finishHeadline = Label("Timesheet Attendance Tool sudah terpasang dan siap dipakai.", 13, _palette.Muted, false);
            _finishHeadline.Margin = new Thickness(0, 6, 0, 0);
            stack.Children.Add(_finishHeadline);

            var support = Card();
            support.Margin = new Thickness(0, 18, 0, 0);
            var supportStack = new StackPanel();
            support.Child = supportStack;

            var supportLabel = Label("SUPPORT", 11, _palette.Muted, true);
            supportStack.Children.Add(supportLabel);

            var email = Label("rifki@sankyu.co.id  /  rifkyawalulhuda@gmail.com", 13, _palette.Text, false);
            email.Margin = new Thickness(0, 6, 0, 0);
            supportStack.Children.Add(email);

            var whatsapp = Label("wa.me/6281385368629", 13, _palette.Text, false);
            whatsapp.Margin = new Thickness(0, 4, 0, 0);
            supportStack.Children.Add(whatsapp);

            stack.Children.Add(support);

            var next = Card();
            next.Margin = new Thickness(0, 14, 0, 0);
            var nextStack = new StackPanel();
            next.Child = nextStack;
            var nextLabel = Label("LANGKAH BERIKUTNYA", 11, _palette.Muted, true);
            nextStack.Children.Add(nextLabel);

            var step1 = Label("1.  Buka aplikasi dari shortcut Desktop.", 12.5, _palette.Text, false);
            step1.Margin = new Thickness(0, 6, 0, 0);
            nextStack.Children.Add(step1);

            var step2 = Label("2.  Pilih source timesheet (.xls) dan template upload (.xlsx).", 12.5, _palette.Text, false);
            step2.Margin = new Thickness(0, 4, 0, 0);
            nextStack.Children.Add(step2);

            var step3 = Label("3.  Tekan Convert, hasil ditulis ke file atau folder pilihan Anda.", 12.5, _palette.Text, false);
            step3.Margin = new Thickness(0, 4, 0, 0);
            nextStack.Children.Add(step3);

            stack.Children.Add(next);

            var location = Label("Terpasang di: " + _selectedInstallDir, 11.5, _palette.Muted, false);
            location.Margin = new Thickness(0, 16, 0, 0);
            stack.Children.Add(location);

            return scroll;
        }

        private void BrowseClicked(object sender, RoutedEventArgs e)
        {
            var dialog = new System.Windows.Forms.FolderBrowserDialog();
            dialog.Description = "Pilih folder instalasi";
            dialog.SelectedPath = _installLocationBox.Text;
            dialog.ShowNewFolderButton = true;

            if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                _installLocationBox.Text = dialog.SelectedPath;
                _locationError.Visibility = Visibility.Collapsed;
            }
        }

        private void BackClicked(object sender, RoutedEventArgs e)
        {
            if (_step == 1 && !_installCompleted)
            {
                ShowStep(0);
            }
        }

        private void CancelClicked(object sender, RoutedEventArgs e)
        {
            ExitCode = 0;
            Close();
        }

        private void NextClicked(object sender, RoutedEventArgs e)
        {
            if (_step == 0)
            {
                if (!ResolveInstallLocation())
                {
                    return;
                }

                ShowStep(1);
                return;
            }

            if (_step == 1)
            {
                if (!_installCompleted)
                {
                    RunInstallation();
                }
                else
                {
                    ShowStep(2);
                }

                return;
            }

            if (_step == 2)
            {
                if (_launchCheckBox.IsChecked == true)
                {
                    LaunchApplication();
                }

                ExitCode = 0;
                Close();
            }
        }

        private bool ResolveInstallLocation()
        {
            var requested = _installLocationBox.Text.Trim();
            if (string.IsNullOrWhiteSpace(requested))
            {
                _locationError.Text = "Pilih folder instalasi terlebih dahulu.";
                _locationError.Visibility = Visibility.Visible;
                _installLocationBox.Focus();
                return false;
            }

            try
            {
                _selectedInstallDir = Path.GetFullPath(requested);
                _locationError.Visibility = Visibility.Collapsed;
                return true;
            }
            catch
            {
                _locationError.Text = "Lokasi instalasi tidak valid.";
                _locationError.Visibility = Visibility.Visible;
                _installLocationBox.Focus();
                return false;
            }
        }

        private void SetBusy(bool busy)
        {
            _backButton.IsEnabled = !busy && _step == 1 && !_installCompleted;
            _nextButton.IsEnabled = !busy;
            _cancelButton.IsEnabled = !busy;
            if (_installLocationBox != null)
            {
                _installLocationBox.IsEnabled = !busy;
            }

            Cursor = busy ? Cursors.Wait : Cursors.Arrow;
        }

        private void Report(string status, double percent, int stepIndex, bool stepDone)
        {
            if (_installStatusText != null)
            {
                _installStatusText.Text = status;
            }

            if (_progressPercent != null)
            {
                _progressPercent.Text = ((int)Math.Round(percent)) + "%";
            }

            _progressValue = percent;
            UpdateProgressWidth();

            if (stepIndex >= 0)
            {
                MarkStep(stepIndex, stepDone);
            }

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

        private void RunInstallation()
        {
            try
            {
                SetBusy(true);
                Report("Menyiapkan folder instalasi...", 4, 0, false);

                Directory.CreateDirectory(_selectedInstallDir);
                Report("Folder instalasi siap.", 8, 0, true);

                ExtractResources();

                var appExePath = Path.Combine(_selectedInstallDir, "TimesheetAttendanceTool.exe");
                var uninstallExePath = Path.Combine(_selectedInstallDir, "TimesheetAttendanceToolUninstall.exe");

                Report("Membuat shortcut...", 82, 2, false);
                CreateShortcut(_desktopShortcutPath, appExePath, _selectedInstallDir);
                CreateShortcut(_startMenuShortcutPath, appExePath, _selectedInstallDir);
                Report("Shortcut dibuat.", 88, 2, true);

                Report("Mendaftarkan uninstaller...", 92, 3, false);
                WriteUninstallRegistration(appExePath, uninstallExePath);
                Report("Uninstaller terdaftar.", 97, 3, true);

                EnsureUserState(appExePath);

                Report("Instalasi selesai.", 100, 3, true);
                _installCompleted = true;
                SetBusy(false);
                ShowStep(2);
            }
            catch (Exception ex)
            {
                SetBusy(false);
                Report("Instalasi gagal.", 0, -1, false);
                MessageBox.Show(
                    ex.Message,
                    "Instalasi Gagal",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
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
                { "PayloadAppIcon", "TimesheetAttendanceTool.ico" },
                { "PayloadAppLogo", "TimesheetAttendanceTool-logo.png" },
                { "PayloadSingleConvertScript", Path.Combine("scripts", "convert-timesheet-upload.ps1") },
                { "PayloadBatchConvertScript", Path.Combine("scripts", "convert-timesheet-upload-batch.ps1") },
                { "PayloadPreviewScript", Path.Combine("scripts", "list-timesheet-employees.ps1") },
                { "PayloadUninstallerExe", "TimesheetAttendanceToolUninstall.exe" }
            };

            int index = 0;
            foreach (var item in resources)
            {
                index++;
                double percent = 10 + (index * 68.0 / resources.Count);
                Report("Menyalin " + item.Value + "...", percent, 1, index == resources.Count);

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

        private void EnsureUserState(string appExePath)
        {
            var stateDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "TimesheetAttendanceTool");

            Directory.CreateDirectory(stateDir);

            var statePath = Path.Combine(stateDir, "user-state.json");
            if (File.Exists(statePath))
            {
                return;
            }

            var theme = _palette.Text.R < 100 ? "Dark" : "Light";
            var content = "{\r\n    \"Theme\": \"" + theme + "\",\r\n    \"RecentSources\": [],\r\n    \"RecentTemplates\": [],\r\n    \"WindowWidth\": 1120,\r\n    \"WindowHeight\": 780\r\n}\r\n";
            File.WriteAllText(statePath, content, new System.Text.UTF8Encoding(true));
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

                // Pakai file .ico multi-resolusi bila tersedia, supaya shortcut tajam
                // di semua ukuran (desktop, Start Menu, taskbar).
                string iconLocation = targetPath + ",0";
                string installedIcon = Path.Combine(workingDirectory, "TimesheetAttendanceTool.ico");
                if (File.Exists(installedIcon))
                {
                    iconLocation = installedIcon + ",0";
                }

                shortcutType.InvokeMember("IconLocation", BindingFlags.SetProperty, null, shortcut, new object[] { iconLocation });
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
    }
}
