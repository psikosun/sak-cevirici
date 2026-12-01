// <copyright file="ChooseWindow.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.Chooser
{
    using System;
    using System.Collections.Generic;
    using System.Diagnostics;
    using System.IO;
    using System.Linq;
    using System.Threading;
    using System.Windows;
    using System.Windows.Controls;
    using System.Windows.Media;
    using System.Windows.Media.Imaging;
    using System.Windows.Shapes;
    using System.Windows.Threading;

    using FileConverter.ConversionJobs;

    using Debug = FileConverter.Diagnostics.Debug;

    /// <summary>
    /// Şak Çevirici ana penceresi: dosya(lar) seçilir, çevrilebilecek biçimler yeşil, çevrilemeyenler kırmızı gösterilir.
    /// </summary>
    public class ChooseWindow : Window
    {
        private static readonly Brush Green = new SolidColorBrush(Color.FromRgb(0x22, 0xB0, 0x4B));
        private static readonly Brush Red = new SolidColorBrush(Color.FromRgb(0xE0, 0x3C, 0x31));
        private static readonly Brush Accent = new SolidColorBrush(Color.FromRgb(0xF2, 0x55, 0x1E));
        private static readonly Brush Muted = new SolidColorBrush(Color.FromRgb(0x66, 0x66, 0x66));

        private readonly List<string> files = new List<string>();
        private readonly StackPanel groupsPanel = new StackPanel();
        private readonly TextBlock filesText = new TextBlock { TextWrapping = TextWrapping.Wrap, FontSize = 13 };
        private readonly TextBlock statusText = new TextBlock { TextWrapping = TextWrapping.Wrap, FontSize = 13, Margin = new Thickness(0, 6, 0, 0) };
        private readonly ProgressBar progressBar = new ProgressBar { Height = 14, Minimum = 0, Maximum = 1, Visibility = Visibility.Collapsed };
        private readonly StackPanel resultsPanel = new StackPanel();
        private readonly Button openFolderButton = new Button { Content = "Klasörü aç", MinWidth = 120, Height = 32, Margin = new Thickness(0, 0, 8, 0), IsEnabled = false };
        private readonly Button pickButton = new Button { Content = "Dosya seç...", MinWidth = 120, Height = 32, Margin = new Thickness(0, 0, 8, 0) };
        private readonly DispatcherTimer progressTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(200) };

        private List<ConversionJob> runningJobs;
        private ConversionJob currentJob;
        private int currentJobIndex;
        private bool busy;
        private string firstOutputPath;

        public ChooseWindow(IEnumerable<string> initialFiles, string autoTargetId)
        {
            this.Title = "Şak Çevirici";
            this.Width = 820;
            this.Height = 720;
            this.MinWidth = 600;
            this.MinHeight = 480;
            this.WindowStartupLocation = WindowStartupLocation.CenterScreen;
            this.AllowDrop = true;
            this.FontFamily = new FontFamily("Segoe UI");
            this.Background = Brushes.White;
            try
            {
                this.Icon = BitmapFrame.Create(new Uri("pack://application:,,,/SakCevirici;component/Resources/ApplicationIcon.ico"));
            }
            catch (Exception exception)
            {
                Debug.Log($"Pencere simgesi yüklenemedi: {exception.Message}");
            }

            this.Content = this.BuildLayout();
            this.Drop += this.OnDrop;
            this.DragOver += (sender, args) =>
            {
                args.Effects = args.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
                args.Handled = true;
            };

            this.pickButton.Click += (sender, args) => this.PickFiles();
            this.openFolderButton.Click += (sender, args) => this.RevealOutput();
            this.progressTimer.Tick += (sender, args) => this.UpdateProgress();

            this.SetFiles(initialFiles);

            if (!string.IsNullOrEmpty(autoTargetId))
            {
                this.Loaded += (sender, args) =>
                {
                    ConversionTarget target = FormatCatalog.Find(autoTargetId);
                    if (target == null)
                    {
                        this.ShowStatus($"Bilinmeyen hedef biçim: {autoTargetId}", Red);
                        return;
                    }

                    this.StartConversion(target);
                };
            }
        }

        private UIElement BuildLayout()
        {
            DockPanel root = new DockPanel { Margin = new Thickness(18) };

            // Başlık
            StackPanel header = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 10) };
            try
            {
                header.Children.Add(new Image
                {
                    Source = new BitmapImage(new Uri("pack://application:,,,/SakCevirici;component/Resources/ApplicationIcon.ico")),
                    Width = 40,
                    Height = 40,
                    Margin = new Thickness(0, 0, 12, 0),
                });
            }
            catch
            {
            }

            StackPanel titles = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
            titles.Children.Add(new TextBlock { Text = "Şak Çevirici", FontSize = 24, FontWeight = FontWeights.SemiBold, Foreground = Accent });
            titles.Children.Add(new TextBlock { Text = "Dosyanı seç, neye çevirmek istediğine tıkla.", FontSize = 13, Foreground = Muted });
            header.Children.Add(titles);
            DockPanel.SetDock(header, Dock.Top);
            root.Children.Add(header);

            // Seçili dosyalar
            Border filesBorder = new Border
            {
                BorderBrush = new SolidColorBrush(Color.FromRgb(0xDD, 0xDD, 0xDD)),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(6),
                Padding = new Thickness(10),
                Margin = new Thickness(0, 0, 0, 10),
                Background = new SolidColorBrush(Color.FromRgb(0xFA, 0xFA, 0xFA)),
            };
            DockPanel filesDock = new DockPanel();
            this.pickButton.Margin = new Thickness(10, 0, 0, 0);
            DockPanel.SetDock(this.pickButton, Dock.Right);
            filesDock.Children.Add(this.pickButton);
            filesDock.Children.Add(this.filesText);
            filesBorder.Child = filesDock;
            DockPanel.SetDock(filesBorder, Dock.Top);
            root.Children.Add(filesBorder);

            // Gösterge açıklaması
            StackPanel legend = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 6) };
            legend.Children.Add(Dot(Green));
            legend.Children.Add(new TextBlock { Text = "çevrilebilir", Margin = new Thickness(4, 0, 16, 0), Foreground = Muted });
            legend.Children.Add(Dot(Red));
            legend.Children.Add(new TextBlock { Text = "çevrilemez (nedeni için üzerine gelin)", Margin = new Thickness(4, 0, 0, 0), Foreground = Muted });
            DockPanel.SetDock(legend, Dock.Top);
            root.Children.Add(legend);

            // Alt bölüm: ilerleme ve sonuç
            StackPanel bottom = new StackPanel { Margin = new Thickness(0, 10, 0, 0) };
            bottom.Children.Add(this.progressBar);
            bottom.Children.Add(this.statusText);
            ScrollViewer resultsScroll = new ScrollViewer { MaxHeight = 120, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Content = this.resultsPanel };
            bottom.Children.Add(resultsScroll);
            DockPanel buttons = new DockPanel { Margin = new Thickness(0, 10, 0, 0) };
            Button settingsButton = new Button { Content = "Ayarlar", MinWidth = 120, Height = 32, ToolTip = "Kayıt yeri, görsel kalitesi ve diğer ayarlar" };
            settingsButton.Click += (sender, args) => this.OpenSettings();
            DockPanel.SetDock(settingsButton, Dock.Left);
            buttons.Children.Add(settingsButton);
            StackPanel rightButtons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
            rightButtons.Children.Add(this.openFolderButton);
            Button closeButton = new Button { Content = "Kapat", MinWidth = 120, Height = 32 };
            closeButton.Click += (sender, args) => this.Close();
            rightButtons.Children.Add(closeButton);
            buttons.Children.Add(rightButtons);
            bottom.Children.Add(buttons);
            DockPanel.SetDock(bottom, Dock.Bottom);
            root.Children.Add(bottom);

            ScrollViewer scroll = new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Content = this.groupsPanel };
            root.Children.Add(scroll);
            return root;
        }

        private static Ellipse Dot(Brush brush)
        {
            return new Ellipse { Width = 12, Height = 12, Fill = brush, VerticalAlignment = VerticalAlignment.Center };
        }

        private void SetFiles(IEnumerable<string> paths)
        {
            this.files.Clear();
            if (paths != null)
            {
                foreach (string path in paths)
                {
                    if (!string.IsNullOrWhiteSpace(path) && File.Exists(path) && !this.files.Contains(path, StringComparer.OrdinalIgnoreCase))
                    {
                        this.files.Add(path);
                    }
                }
            }

            if (this.files.Count == 0)
            {
                this.filesText.Text = "Henüz dosya seçilmedi. \"Dosya seç...\" düğmesine basın ya da dosyaları bu pencereye sürükleyip bırakın.";
            }
            else
            {
                string names = string.Join(", ", this.files.Take(4).Select(System.IO.Path.GetFileName));
                if (this.files.Count > 4)
                {
                    names += $" ve {this.files.Count - 4} dosya daha";
                }

                this.filesText.Text = (this.files.Count == 1 ? "Seçili dosya: " : $"{this.files.Count} dosya seçili: ") + names;
            }

            this.BuildTargets();
        }

        private void BuildTargets()
        {
            this.groupsPanel.Children.Clear();
            StackPanel otherGroups = new StackPanel();
            int otherCount = 0;
            // Dosyanın kendi türünün grubu (ör. PPTX için "Sunum") en üstte gösterilir.
            HashSet<string> extensions = new HashSet<string>(this.files.Select(FormatCatalog.GetExtension));
            List<string> orderedGroups = FormatCatalog.Groups
                .OrderBy(g => FormatCatalog.Targets.Any(t => t.Group == g && t.SameExtensions.Any(extensions.Contains)) ? 0 : 1)
                .ToList();
            foreach (string group in orderedGroups)
            {
                List<Tuple<ConversionTarget, TargetAvailability>> items = FormatCatalog.Targets
                    .Where(t => FormatCatalog.DisplayGroup(t, this.files) == group)
                    .Select(t => Tuple.Create(t, FormatCatalog.Evaluate(t, this.files)))
                    .ToList();
                bool anyAvailable = items.Any(item => item.Item2.Relevant);

                // Dosya seçiliyken hiç uygun hedefi olmayan gruplar alttaki kapalı bölüme taşınır.
                StackPanel host = anyAvailable || this.files.Count == 0 ? this.groupsPanel : otherGroups;
                if (host == otherGroups)
                {
                    otherCount += items.Count;
                }

                host.Children.Add(new TextBlock
                {
                    Text = group,
                    FontSize = 15,
                    FontWeight = FontWeights.SemiBold,
                    Margin = new Thickness(0, 10, 0, 4),
                });

                WrapPanel wrap = new WrapPanel();
                foreach (Tuple<ConversionTarget, TargetAvailability> item in items)
                {
                    wrap.Children.Add(this.CreateTargetButton(item.Item1, item.Item2));
                }

                host.Children.Add(wrap);
            }

            if (otherGroups.Children.Count > 0)
            {
                this.groupsPanel.Children.Add(new Expander
                {
                    Header = new TextBlock { Text = $"Bu dosya için uygun olmayan diğer biçimler ({otherCount})", Foreground = Muted, FontSize = 13 },
                    Content = otherGroups,
                    IsExpanded = false,
                    Margin = new Thickness(0, 14, 0, 0),
                });
            }
        }

        private Button CreateTargetButton(ConversionTarget target, TargetAvailability availability)
        {
            StackPanel content = new StackPanel { Orientation = Orientation.Horizontal };
            content.Children.Add(Dot(availability.Available ? Green : Red));
            StackPanel texts = new StackPanel { Margin = new Thickness(8, 0, 0, 0), VerticalAlignment = VerticalAlignment.Center };
            texts.Children.Add(new TextBlock
            {
                Text = target.Label,
                FontWeight = availability.Available ? FontWeights.SemiBold : FontWeights.Normal,
                Foreground = availability.Available ? Brushes.Black : Muted,
                TextTrimming = TextTrimming.CharacterEllipsis,
                MaxWidth = 150,
            });
            if (!availability.Available && !string.IsNullOrEmpty(availability.Reason))
            {
                texts.Children.Add(new TextBlock
                {
                    Text = availability.Reason,
                    FontSize = 10,
                    Foreground = Red,
                    TextTrimming = TextTrimming.CharacterEllipsis,
                    MaxWidth = 150,
                });
            }

            content.Children.Add(texts);

            Button button = new Button
            {
                Content = content,
                Width = 186,
                Height = 44,
                Margin = new Thickness(0, 0, 8, 8),
                HorizontalContentAlignment = HorizontalAlignment.Left,
                Padding = new Thickness(10, 0, 10, 0),
                IsEnabled = !this.busy,
                BorderBrush = availability.Available ? Green : Red,
                ToolTip = target.Label + ": " + (availability.Reason ?? (availability.Available ? "Çevirmek için tıklayın" : "Çevrilemez")),
                Tag = target,
                Background = availability.Available ? new SolidColorBrush(Color.FromRgb(0xEE, 0xF9, 0xF0)) : new SolidColorBrush(Color.FromRgb(0xFB, 0xEE, 0xED)),
            };
            ToolTipService.SetShowOnDisabled(button, true);
            button.Click += (sender, args) => this.StartConversion(target);
            button.Cursor = availability.Available ? System.Windows.Input.Cursors.Hand : System.Windows.Input.Cursors.No;
            return button;
        }

        /// <summary>PDF'ten sayfa seçmek için küçük soru penceresi.</summary>
        private string AskPageRange()
        {
            Window dialog = new Window
            {
                Title = "Sayfa seç",
                Owner = this,
                Width = 380,
                SizeToContent = SizeToContent.Height,
                ResizeMode = ResizeMode.NoResize,
                WindowStartupLocation = WindowStartupLocation.CenterOwner,
                FontFamily = this.FontFamily,
            };
            StackPanel panel = new StackPanel { Margin = new Thickness(16) };
            panel.Children.Add(new TextBlock { Text = "Hangi sayfalar alınsın? Örnek: 1-3, 5, 8-son", TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 8) });
            TextBox box = new TextBox { Text = "1-3", Height = 26, FontSize = 13 };
            panel.Children.Add(box);
            TextBlock error = new TextBlock { Foreground = Red, Margin = new Thickness(0, 4, 0, 0) };
            panel.Children.Add(error);
            StackPanel buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 10, 0, 0) };
            Button ok = new Button { Content = "Tamam", MinWidth = 90, Height = 28, IsDefault = true, Margin = new Thickness(0, 0, 8, 0) };
            Button cancel = new Button { Content = "Vazgeç", MinWidth = 90, Height = 28, IsCancel = true };
            buttons.Children.Add(ok);
            buttons.Children.Add(cancel);
            panel.Children.Add(buttons);
            dialog.Content = panel;
            string result = null;
            ok.Click += (sender, args) =>
            {
                if (ExtraTools.NormalizePageRange(box.Text) == null)
                {
                    error.Text = "Geçersiz aralık. Örnek: 1-3, 5";
                    return;
                }

                result = box.Text;
                dialog.DialogResult = true;
            };
            dialog.Loaded += (sender, args) => { box.Focus(); box.SelectAll(); };
            dialog.ShowDialog();
            return result;
        }

        private void OpenSettings()
        {
            AppSettingsWindow.Open(this);
        }

        private void PickFiles()
        {
            Microsoft.Win32.OpenFileDialog dialog = new Microsoft.Win32.OpenFileDialog
            {
                Title = "Çevrilecek dosyaları seçin",
                Multiselect = true,
                CheckFileExists = true,
            };

            if (dialog.ShowDialog(this) == true)
            {
                this.SetFiles(dialog.FileNames);
                this.ClearResults();
            }
        }

        private void OnDrop(object sender, DragEventArgs args)
        {
            if (this.busy || !args.Data.GetDataPresent(DataFormats.FileDrop))
            {
                return;
            }

            string[] dropped = args.Data.GetData(DataFormats.FileDrop) as string[];
            this.SetFiles(dropped);
            this.ClearResults();
        }

        private void ClearResults()
        {
            this.resultsPanel.Children.Clear();
            this.statusText.Text = string.Empty;
            this.progressBar.Visibility = Visibility.Collapsed;
            this.openFolderButton.IsEnabled = false;
            this.firstOutputPath = null;
        }

        private void ShowStatus(string text, Brush brush)
        {
            this.statusText.Text = text;
            this.statusText.Foreground = brush ?? Brushes.Black;
        }

        private void StartConversion(ConversionTarget target)
        {
            if (this.busy)
            {
                return;
            }

            TargetAvailability availability = FormatCatalog.Evaluate(target, this.files);
            if (!availability.Available)
            {
                this.ShowStatus($"{target.Label}: çevrilemez. {availability.Reason}.", Red);
                Debug.Log($"Hedef uygun değil: {target.Id} ({availability.Reason})");
                return;
            }

            if (target.NeedsPageRange)
            {
                string range = Environment.GetEnvironmentVariable("SAKCEVIRICI_PAGES");
                if (string.IsNullOrEmpty(range))
                {
                    range = this.AskPageRange();
                }

                if (range == null)
                {
                    return;
                }

                FormatCatalog.PageRange = range;
            }

            this.ClearResults();
            try
            {
                this.runningJobs = FormatCatalog.CreateJobs(target, this.files);
            }
            catch (Exception exception)
            {
                Debug.Log($"İşler oluşturulamadı: {exception}");
                this.ShowStatus($"Dönüştürme başlatılamadı: {exception.Message}", Red);
                return;
            }

            this.busy = true;
            this.BuildTargets();
            this.pickButton.IsEnabled = false;
            this.progressBar.Visibility = Visibility.Visible;
            this.progressBar.Value = 0;
            this.ShowStatus($"{target.Label} biçimine çevriliyor...", Brushes.Black);
            this.progressTimer.Start();

            List<ConversionJob> jobs = this.runningJobs;
            Thread thread = new Thread(() => this.RunJobs(target, jobs)) { IsBackground = true, Name = "Şak Çevirici dönüştürme" };
            thread.SetApartmentState(ApartmentState.STA);
            thread.CurrentCulture = Thread.CurrentThread.CurrentCulture;
            thread.CurrentUICulture = Thread.CurrentThread.CurrentUICulture;
            thread.Start();
        }

        private void RunJobs(ConversionTarget target, List<ConversionJob> jobs)
        {
            List<Tuple<bool, string, string>> results = new List<Tuple<bool, string, string>>();
            for (int index = 0; index < jobs.Count; index++)
            {
                ConversionJob job = jobs[index];
                this.currentJob = job;
                this.currentJobIndex = index;
                string inputName = System.IO.Path.GetFileName(job.InputFilePath);
                try
                {
                    job.PrepareConversion();
                    if (job.State == ConversionState.Ready)
                    {
                        job.StartConversion();
                    }

                    if (job.State == ConversionState.Done)
                    {
                        results.Add(Tuple.Create(true, inputName, job.OutputFilePath));
                    }
                    else
                    {
                        string error = FriendlyError(job.ErrorMessage);
                        Debug.Log($"Dönüştürme başarısız: {job.InputFilePath}: {error}");
                        results.Add(Tuple.Create(false, inputName, error));
                    }
                }
                catch (Exception exception)
                {
                    Debug.Log($"Dönüştürme sırasında hata: {exception}");
                    results.Add(Tuple.Create(false, inputName, exception.Message));
                }
            }

            this.Dispatcher.BeginInvoke((Action)(() => this.OnJobsFinished(target, results)));
        }

        private static string FriendlyError(string error)
        {
            if (string.IsNullOrEmpty(error))
            {
                return "Bilinmeyen hata";
            }

            if (error.IndexOf("does not contain any stream", StringComparison.OrdinalIgnoreCase) >= 0 ||
                error.IndexOf("Error opening output file", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return "Dosyada bu biçime aktarılacak ses/görüntü bulunamadı (" + error + ")";
            }

            return error;
        }

        private void UpdateProgress()
        {
            ConversionJob job = this.currentJob;
            List<ConversionJob> jobs = this.runningJobs;
            if (job == null || jobs == null || jobs.Count == 0)
            {
                return;
            }

            float progress = Math.Max(0f, Math.Min(1f, job.Progress));
            this.progressBar.Value = (this.currentJobIndex + progress) / jobs.Count;
            string state = string.IsNullOrEmpty(job.UserState) ? string.Empty : $" - {job.UserState}";
            this.ShowStatus($"{this.currentJobIndex + 1}/{jobs.Count}: {System.IO.Path.GetFileName(job.InputFilePath)}{state} (%{(int)(progress * 100)})", Brushes.Black);
        }

        private void OnJobsFinished(ConversionTarget target, List<Tuple<bool, string, string>> results)
        {
            this.progressTimer.Stop();
            this.busy = false;
            this.currentJob = null;
            this.pickButton.IsEnabled = true;
            this.progressBar.Value = 1;
            this.BuildTargets();

            int succeeded = results.Count(r => r.Item1);
            int failed = results.Count - succeeded;
            foreach (Tuple<bool, string, string> result in results)
            {
                StackPanel line = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 2, 0, 2) };
                line.Children.Add(new TextBlock { Text = result.Item1 ? "✔" : "✖", Foreground = result.Item1 ? Green : Red, FontWeight = FontWeights.Bold, Margin = new Thickness(0, 0, 6, 0) });
                line.Children.Add(new TextBlock
                {
                    Text = result.Item1 ? $"{result.Item2} → {result.Item3}" : $"{result.Item2}: {result.Item3}",
                    TextWrapping = TextWrapping.Wrap,
                });
                this.resultsPanel.Children.Add(line);

                if (result.Item1 && this.firstOutputPath == null)
                {
                    this.firstOutputPath = result.Item3;
                }
            }

            if (failed == 0)
            {
                string where = AppOptions.CustomOutputFolder != null ? AppOptions.CustomOutputFolder : "orijinalin yanına";
                this.ShowStatus($"Bitti! {succeeded} dosya {target.Label} olarak {where} kaydedildi.", Green);
            }
            else if (succeeded == 0)
            {
                this.ShowStatus("Dönüştürme başarısız oldu. Ayrıntılar aşağıda.", Red);
            }
            else
            {
                this.ShowStatus($"{succeeded} dosya çevrildi, {failed} dosya çevrilemedi.", Red);
            }

            this.openFolderButton.IsEnabled = this.firstOutputPath != null;
            if (succeeded > 0 && AppOptions.OpenFolderAfterConversion)
            {
                this.RevealOutput();
            }

            if (succeeded > 0 && AppOptions.Current?.CopyFilesInClipboardAfterConversion == true)
            {
                try
                {
                    string paths = string.Join(Environment.NewLine, results.Where(r => r.Item1).Select(r => r.Item3));
                    Clipboard.SetText(paths);
                }
                catch (Exception exception)
                {
                    Debug.Log($"Pano güncellenemedi: {exception.Message}");
                }
            }

            Debug.Log($"Pencere dönüştürmesi bitti: {target.Id}, başarılı {succeeded}, başarısız {failed}.");
        }

        private void RevealOutput()
        {
            if (string.IsNullOrEmpty(this.firstOutputPath))
            {
                return;
            }

            try
            {
                if (File.Exists(this.firstOutputPath) || Directory.Exists(this.firstOutputPath))
                {
                    Process.Start("explorer.exe", $"/select,\"{this.firstOutputPath}\"");
                }
                else
                {
                    Process.Start("explorer.exe", $"\"{System.IO.Path.GetDirectoryName(this.firstOutputPath)}\"");
                }
            }
            catch (Exception exception)
            {
                Debug.Log($"Klasör açılamadı: {exception.Message}");
            }
        }

        /// <summary>Test ve tanılama için: seçili dosyalar için tüm hedeflerin durumunu metin olarak verir.</summary>
        public static string BuildReport(IList<string> paths)
        {
            System.Text.StringBuilder builder = new System.Text.StringBuilder();
            builder.AppendLine("Dosyalar: " + string.Join(", ", paths.Select(System.IO.Path.GetFileName)));
            foreach (ConversionTarget target in FormatCatalog.Targets)
            {
                TargetAvailability availability = FormatCatalog.Evaluate(target, paths);
                builder.AppendLine($"{target.Group}|{target.Id}|{target.Label}|{(availability.Available ? "YESIL" : "KIRMIZI")}|{availability.Reason}");
            }

            return builder.ToString();
        }
    }
}
