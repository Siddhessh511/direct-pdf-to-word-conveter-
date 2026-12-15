using System;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;

namespace PdfConverterUi
{
    public class ProgressPopupApp
    {
        private static Application _app;
        private static Window _window;
        private static TextBlock _badgeText;
        private static TextBlock _pctText;
        private static TextBlock _fileText;
        private static TextBlock _statusText;
        private static ProgressBar _progressBar;
        private static Button _closeBtn;
        private static Border _badgeBorder;
        private static volatile bool _hasError = false;
        private static volatile bool _doneRequested = false;

        [STAThread]
        public static void Main(string[] args)
        {
            string initialFile = args.Length > 0 ? args[0] : "Converting PDF to Word...";

            _app = new Application();
            _app.ShutdownMode = ShutdownMode.OnMainWindowClose;
            _window = BuildWindow(initialFile);

            _window.ContentRendered += (s, e) =>
            {
                if (_doneRequested && !_hasError)
                {
                    CloseAndExit();
                    return;
                }
                var readerThread = new Thread(ReadStdinLoop);
                readerThread.IsBackground = true;
                readerThread.Start();
            };

            _app.Run(_window);
        }

        private static void CloseAndExit()
        {
            try { _window.Close(); } catch { }
            try { _app.Shutdown(0); } catch { }
        }

        private static Color HexColor(string hex)
        {
            return (Color)ColorConverter.ConvertFromString(hex);
        }

        private static SolidColorBrush HexBrush(string hex)
        {
            var b = new SolidColorBrush(HexColor(hex));
            b.Freeze();
            return b;
        }

        private static Window BuildWindow(string initialFile)
        {
            var win = new Window
            {
                Title = "PDF to Word Converter",
                Width = 440,
                SizeToContent = SizeToContent.Height,
                WindowStartupLocation = WindowStartupLocation.CenterScreen,
                WindowStyle = WindowStyle.None,
                AllowsTransparency = true,
                Background = Brushes.Transparent,
                ResizeMode = ResizeMode.NoResize,
                Topmost = true,
                ShowInTaskbar = true
            };

            win.MouseLeftButtonDown += (s, e) =>
            {
                if (e.ButtonState == MouseButtonState.Pressed)
                {
                    try { win.DragMove(); } catch { }
                }
            };

            var cardBg = new LinearGradientBrush(
                HexColor("#1E293B"),
                HexColor("#0F172A"),
                new Point(0, 0),
                new Point(1, 1)
            );

            var card = new Border
            {
                Margin = new Thickness(14),
                Padding = new Thickness(20, 18, 20, 18),
                CornerRadius = new CornerRadius(14),
                Background = cardBg,
                BorderBrush = HexBrush("#334155"),
                BorderThickness = new Thickness(1),
                Effect = new DropShadowEffect
                {
                    Color = Colors.Black,
                    BlurRadius = 18,
                    ShadowDepth = 4,
                    Opacity = 0.55
                }
            };

            var root = new StackPanel();

            var topGrid = new Grid { Margin = new Thickness(0, 0, 0, 12) };
            topGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            topGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            topGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            _badgeText = new TextBlock
            {
                Text = "PDF  \u2192  WORD",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 11,
                FontWeight = FontWeights.Bold,
                Foreground = HexBrush("#38BDF8")
            };

            _badgeBorder = new Border
            {
                CornerRadius = new CornerRadius(6),
                Padding = new Thickness(8, 3, 8, 3),
                Background = HexBrush("#0C4A6E"),
                BorderBrush = HexBrush("#0284C7"),
                BorderThickness = new Thickness(1),
                Child = _badgeText
            };
            Grid.SetColumn(_badgeBorder, 0);

            _pctText = new TextBlock
            {
                Text = "Working...",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                Foreground = HexBrush("#38BDF8"),
                VerticalAlignment = VerticalAlignment.Center
            };
            Grid.SetColumn(_pctText, 2);

            topGrid.Children.Add(_badgeBorder);
            topGrid.Children.Add(_pctText);

            _fileText = new TextBlock
            {
                Text = initialFile,
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 14,
                FontWeight = FontWeights.SemiBold,
                Foreground = HexBrush("#F8FAFC"),
                TextTrimming = TextTrimming.CharacterEllipsis,
                Margin = new Thickness(0, 0, 0, 4)
            };

            _statusText = new TextBlock
            {
                Text = "Preparing local conversion...",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 12,
                Foreground = HexBrush("#94A3B8"),
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(0, 0, 0, 14)
            };

            _progressBar = new ProgressBar
            {
                Height = 8,
                Minimum = 0,
                Maximum = 100,
                IsIndeterminate = true,
                Background = HexBrush("#0B1220"),
                Foreground = HexBrush("#38BDF8"),
                BorderThickness = new Thickness(0)
            };

            _closeBtn = new Button
            {
                Content = "Close",
                Visibility = Visibility.Collapsed,
                Margin = new Thickness(0, 14, 0, 0),
                Padding = new Thickness(16, 6, 16, 6),
                HorizontalAlignment = HorizontalAlignment.Right,
                Background = HexBrush("#334155"),
                Foreground = HexBrush("#F8FAFC"),
                BorderThickness = new Thickness(0),
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                Cursor = Cursors.Hand
            };
            _closeBtn.Click += (s, e) => CloseAndExit();

            root.Children.Add(topGrid);
            root.Children.Add(_fileText);
            root.Children.Add(_statusText);
            root.Children.Add(_progressBar);
            root.Children.Add(_closeBtn);

            card.Child = root;
            win.Content = card;
            return win;
        }

        private static void ReadStdinLoop()
        {
            try
            {
                string line;
                while ((line = Console.In.ReadLine()) != null)
                {
                    int sep = line.IndexOf('|');
                    string cmd = sep >= 0 ? line.Substring(0, sep).Trim().ToUpperInvariant() : line.Trim().ToUpperInvariant();
                    string arg = sep >= 0 ? line.Substring(sep + 1) : "";

                    if (cmd == "TITLE")
                    {
                        Dispatch(() => { _fileText.Text = arg; });
                    }
                    else if (cmd == "STATUS")
                    {
                        Dispatch(() => { _statusText.Text = arg; });
                    }
                    else if (cmd == "PROGRESS")
                    {
                        int pct;
                        if (int.TryParse(arg.Trim(), out pct))
                        {
                            Dispatch(() =>
                            {
                                if (pct < 0)
                                {
                                    _progressBar.IsIndeterminate = true;
                                    _pctText.Text = "Working...";
                                }
                                else
                                {
                                    int clamped = Math.Max(0, Math.Min(100, pct));
                                    _progressBar.IsIndeterminate = false;
                                    _progressBar.Value = clamped;
                                    _pctText.Text = clamped + "%";
                                }
                            });
                        }
                    }
                    else if (cmd == "DONE")
                    {
                        _doneRequested = true;
                        Dispatch(CloseAndExit);
                        Thread.Sleep(150);
                        Environment.Exit(0);
                        return;
                    }
                    else if (cmd == "ERROR")
                    {
                        _hasError = true;
                        Dispatch(() =>
                        {
                            _badgeText.Text = "ERROR";
                            _badgeText.Foreground = HexBrush("#FECACA");
                            _badgeBorder.Background = HexBrush("#7F1D1D");
                            _badgeBorder.BorderBrush = HexBrush("#EF4444");
                            _pctText.Text = "Failed";
                            _pctText.Foreground = HexBrush("#F87171");
                            _progressBar.IsIndeterminate = false;
                            _progressBar.Foreground = HexBrush("#EF4444");
                            _progressBar.Value = 100;
                            _statusText.Text = string.IsNullOrEmpty(arg) ? "Conversion failed." : arg;
                            _statusText.Foreground = HexBrush("#FCA5A5");
                            _closeBtn.Visibility = Visibility.Visible;
                            _window.Topmost = false;
                        });
                        return;
                    }
                }
            }
            catch
            {
            }

            if (!_hasError)
            {
                _doneRequested = true;
                Dispatch(CloseAndExit);
                Thread.Sleep(150);
                Environment.Exit(0);
            }
        }

        private static void Dispatch(Action action)
        {
            if (_window == null) return;
            try
            {
                _window.Dispatcher.BeginInvoke(action);
            }
            catch
            {
            }
        }
    }
}
