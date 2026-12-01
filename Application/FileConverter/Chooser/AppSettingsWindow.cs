// <copyright file="AppSettingsWindow.cs" company="Psikosun">License: http://www.gnu.org/licenses/gpl.html GPL version 3.</copyright>

namespace FileConverter.Chooser
{
    using System;
    using System.IO;
    using System.Windows;
    using System.Windows.Controls;
    using System.Windows.Media;

    /// <summary>
    /// Şak Çevirici 1.3.1: sade Türkçe ayarlar (çıktı klasörü, kalite, çevirme sonrası).
    /// Eski ön ayar listesi yeni pencereyi etkilemez; biçimler ana pencereden seçilir.
    /// </summary>
    public class AppSettingsWindow : Window
    {
        private static readonly Brush Accent = new SolidColorBrush(Color.FromRgb(0xF2, 0x55, 0x1E));
        private static readonly Brush Muted = new SolidColorBrush(Color.FromRgb(0x66, 0x66, 0x66));

        private readonly RadioButton besideRadio;
        private readonly RadioButton folderRadio;
        private readonly TextBox folderBox;
        private readonly Button browseButton;
        private readonly CheckBox openFolderBox;
        private readonly Slider qualitySlider;
        private readonly TextBlock qualityValue;
        private readonly CheckBox clipboardBox;
        private readonly ComboBox accelerationBox;

        public AppSettingsWindow()
        {
            this.Title = "Şak Çevirici Ayarları";
            this.Width = 560;
            this.SizeToContent = SizeToContent.Height;
            this.MinWidth = 480;
            this.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            if (this.Owner == null)
            {
                this.WindowStartupLocation = WindowStartupLocation.CenterScreen;
            }

            this.ResizeMode = ResizeMode.NoResize;
            this.FontFamily = new FontFamily("Segoe UI");
            this.Background = Brushes.White;
            try
            {
                this.Icon = System.Windows.Media.Imaging.BitmapFrame.Create(new Uri("pack://application:,,,/SakCevirici;component/Resources/ApplicationIcon.ico"));
            }
            catch
            {
            }

            Settings settings = AppOptions.Current;
            bool custom = settings != null && !string.IsNullOrWhiteSpace(settings.OutputFolder);
            this.besideRadio = new RadioButton { Content = "Dosyanın yanına kaydet", IsChecked = !custom, Margin = new Thickness(0, 0, 0, 6) };
            this.folderRadio = new RadioButton { Content = "Şu klasöre kaydet", IsChecked = custom, Margin = new Thickness(0, 0, 0, 6) };
            this.folderBox = new TextBox { Text = settings?.OutputFolder ?? string.Empty, Height = 26, VerticalContentAlignment = VerticalAlignment.Center, IsEnabled = custom };
            this.browseButton = new Button { Content = "Gözat...", Width = 90, Height = 26, Margin = new Thickness(8, 0, 0, 0), IsEnabled = custom };
            this.openFolderBox = new CheckBox { Content = "Çevirme bitince klasörü aç", IsChecked = settings?.OpenFolderAfterConversion == true, Margin = new Thickness(0, 10, 0, 0) };
            this.qualitySlider = new Slider { Minimum = 40, Maximum = 100, TickFrequency = 5, IsSnapToTickEnabled = true, Value = AppOptions.ImageQuality, Margin = new Thickness(0, 4, 0, 0) };
            this.qualityValue = new TextBlock { FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(8, 0, 0, 0) };
            this.clipboardBox = new CheckBox { Content = "Çevrilen dosyaların yolunu panoya kopyala", IsChecked = settings?.CopyFilesInClipboardAfterConversion == true, Margin = new Thickness(0, 10, 0, 0) };
            this.accelerationBox = new ComboBox { Width = 220, HorizontalAlignment = HorizontalAlignment.Left, Margin = new Thickness(0, 4, 0, 0) };
            this.accelerationBox.Items.Add(new ComboBoxItem { Content = "Kapalı (önerilen)", Tag = Helpers.HardwareAccelerationMode.Off });
            this.accelerationBox.Items.Add(new ComboBoxItem { Content = "NVIDIA (CUDA)", Tag = Helpers.HardwareAccelerationMode.CUDA });
            this.accelerationBox.Items.Add(new ComboBoxItem { Content = "AMD (AMF)", Tag = Helpers.HardwareAccelerationMode.AMF });
            Helpers.HardwareAccelerationMode mode = settings?.HardwareAccelerationMode ?? Helpers.HardwareAccelerationMode.Off;
            foreach (ComboBoxItem item in this.accelerationBox.Items)
            {
                if ((Helpers.HardwareAccelerationMode)item.Tag == mode)
                {
                    this.accelerationBox.SelectedItem = item;
                    break;
                }
            }

            if (this.accelerationBox.SelectedItem == null)
            {
                this.accelerationBox.SelectedIndex = 0;
            }

            this.besideRadio.Checked += (s, e) => this.SetCustomEnabled(false);
            this.folderRadio.Checked += (s, e) => this.SetCustomEnabled(true);
            this.browseButton.Click += (s, e) => this.Browse();
            this.qualitySlider.ValueChanged += (s, e) => this.qualityValue.Text = ((int)this.qualitySlider.Value).ToString();
            this.qualityValue.Text = ((int)this.qualitySlider.Value).ToString();

            this.Content = this.BuildLayout();
        }

        private void SetCustomEnabled(bool enabled)
        {
            this.folderBox.IsEnabled = enabled;
            this.browseButton.IsEnabled = enabled;
        }

        private UIElement BuildLayout()
        {
            StackPanel root = new StackPanel { Margin = new Thickness(20) };
            root.Children.Add(new TextBlock { Text = "Ayarlar", FontSize = 22, FontWeight = FontWeights.SemiBold, Foreground = Accent, Margin = new Thickness(0, 0, 0, 4) });
            root.Children.Add(new TextBlock
            {
                Text = "Bu ayarlar ana penceredeki tüm çevirilere uygulanır. Biçimleri ana pencereden seçersiniz; eski ön ayar listesi artık kullanılmaz.",
                TextWrapping = TextWrapping.Wrap,
                Foreground = Muted,
                Margin = new Thickness(0, 0, 0, 16),
            });

            root.Children.Add(Heading("Kayıt yeri"));
            root.Children.Add(this.besideRadio);
            root.Children.Add(this.folderRadio);
            DockPanel folderRow = new DockPanel { Margin = new Thickness(18, 0, 0, 0) };
            DockPanel.SetDock(this.browseButton, Dock.Right);
            folderRow.Children.Add(this.browseButton);
            folderRow.Children.Add(this.folderBox);
            root.Children.Add(folderRow);
            root.Children.Add(this.openFolderBox);
            root.Children.Add(this.clipboardBox);

            root.Children.Add(Heading("Görsel kalitesi"));
            root.Children.Add(new TextBlock { Text = "JPG, WEBP, AVIF ve yeniden boyutlandırmada kullanılır.", Foreground = Muted, FontSize = 12 });
            DockPanel qualityRow = new DockPanel();
            DockPanel.SetDock(this.qualityValue, Dock.Right);
            qualityRow.Children.Add(this.qualityValue);
            qualityRow.Children.Add(this.qualitySlider);
            root.Children.Add(qualityRow);

            root.Children.Add(Heading("Video hızlandırma"));
            root.Children.Add(new TextBlock { Text = "Yalnızca destekleyen ekran kartında deneyin. Sorun olursa kapalı bırakın.", Foreground = Muted, FontSize = 12 });
            root.Children.Add(this.accelerationBox);

            root.Children.Add(new TextBlock
            {
                Text = "File Converter (Tichau) tabanlıdır, GPL-3",
                FontSize = 11,
                Foreground = Muted,
                Margin = new Thickness(0, 20, 0, 8),
            });

            StackPanel buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
            Button save = new Button { Content = "Kaydet", MinWidth = 110, Height = 32, IsDefault = true, Margin = new Thickness(0, 0, 8, 0) };
            Button cancel = new Button { Content = "Vazgeç", MinWidth = 110, Height = 32, IsCancel = true };
            save.Click += (s, e) => this.SaveAndClose();
            cancel.Click += (s, e) => this.Close();
            buttons.Children.Add(save);
            buttons.Children.Add(cancel);
            root.Children.Add(buttons);
            return root;
        }

        private static TextBlock Heading(string text)
        {
            return new TextBlock { Text = text, FontWeight = FontWeights.SemiBold, FontSize = 14, Margin = new Thickness(0, 16, 0, 6) };
        }

        private void Browse()
        {
            using (System.Windows.Forms.FolderBrowserDialog dialog = new System.Windows.Forms.FolderBrowserDialog())
            {
                dialog.Description = "Çevrilen dosyaların kaydedileceği klasör";
                dialog.ShowNewFolderButton = true;
                if (Directory.Exists(this.folderBox.Text))
                {
                    dialog.SelectedPath = this.folderBox.Text;
                }

                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    this.folderBox.Text = dialog.SelectedPath;
                    this.folderRadio.IsChecked = true;
                }
            }
        }

        private void SaveAndClose()
        {
            Settings settings = AppOptions.Current;
            if (settings == null)
            {
                MessageBox.Show(this, "Ayarlar yüklenemedi.", "Şak Çevirici", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (this.folderRadio.IsChecked == true)
            {
                string folder = (this.folderBox.Text ?? string.Empty).Trim();
                if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder))
                {
                    MessageBox.Show(this, "Geçerli bir klasör seçin ya da \"Dosyanın yanına kaydet\"i işaretleyin.", "Şak Çevirici", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                settings.OutputFolder = folder;
            }
            else
            {
                settings.OutputFolder = string.Empty;
            }

            settings.OpenFolderAfterConversion = this.openFolderBox.IsChecked == true;
            settings.CopyFilesInClipboardAfterConversion = this.clipboardBox.IsChecked == true;
            settings.ImageQuality = (int)this.qualitySlider.Value;
            ComboBoxItem selected = this.accelerationBox.SelectedItem as ComboBoxItem;
            if (selected != null)
            {
                settings.HardwareAccelerationMode = (Helpers.HardwareAccelerationMode)selected.Tag;
            }

            AppOptions.Save();
            if (this.Owner != null)
            {
                this.DialogResult = true;
            }

            this.Close();
        }

        /// <summary>Ana pencereden ya da Başlat menüsündeki Ayarlar kısayolundan açılır.</summary>
        public static void Open(Window owner)
        {
            AppSettingsWindow window = new AppSettingsWindow();
            if (owner != null)
            {
                window.Owner = owner;
                window.ShowDialog();
            }
            else
            {
                window.Show();
            }
        }
    }
}
