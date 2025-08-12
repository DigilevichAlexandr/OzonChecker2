using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using OfficeOpenXml;
using HtmlAgilityPack;
using Microsoft.Win32;

namespace OzonChecker2
{
    public partial class MainWindow : Window
    {
        private ObservableCollection<CheckResult> results;
        private List<string> ozonUrls;
        private CancellationTokenSource cancellationTokenSource;
        private readonly HttpClient httpClient;
        private readonly DispatcherTimer statusTimer;

        public MainWindow()
        {
            InitializeComponent();
            
            results = new ObservableCollection<CheckResult>();
            dataGrid.ItemsSource = results;
            
            ozonUrls = new List<string>();
            
            // Настройка HttpClient для имитации российского IP
            httpClient = new HttpClient();
            httpClient.DefaultRequestHeaders.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36");
            httpClient.DefaultRequestHeaders.Add("Accept-Language", "ru-RU,ru;q=0.9,en;q=0.8");
            httpClient.DefaultRequestHeaders.Add("Accept", "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8");
            
            // Таймер для обновления статуса
            statusTimer = new DispatcherTimer();
            statusTimer.Interval = TimeSpan.FromMilliseconds(100);
            statusTimer.Tick += StatusTimer_Tick;
        }

        private void BtnLoadFile_Click(object sender, RoutedEventArgs e)
        {
            var openFileDialog = new OpenFileDialog
            {
                Filter = "Excel файлы (*.xlsx;*.xls)|*.xlsx;*.xls|Все файлы (*.*)|*.*",
                Title = "Выберите Excel файл с ссылками на Ozon"
            };

            if (openFileDialog.ShowDialog() == true)
            {
                LoadExcelFile(openFileDialog.FileName);
            }
        }

        private void LoadExcelFile(string filePath)
        {
            try
            {
                ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
                
                using var package = new ExcelPackage(new FileInfo(filePath));
                var worksheet = package.Workbook.Worksheets.FirstOrDefault();
                
                if (worksheet == null)
                {
                    MessageBox.Show("Не удалось найти рабочий лист в файле.", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                ozonUrls.Clear();
                var rowCount = worksheet.Dimension?.Rows ?? 0;
                
                for (int row = 1; row <= rowCount; row++)
                {
                    var colCount = worksheet.Dimension?.Columns ?? 0;
                    for (int col = 1; col <= colCount; col++)
                    {
                        var cellValue = worksheet.Cells[row, col].Value?.ToString();
                        if (!string.IsNullOrEmpty(cellValue))
                        {
                            var urls = ExtractOzonUrls(cellValue);
                            ozonUrls.AddRange(urls);
                        }
                    }
                }

                ozonUrls = ozonUrls.Distinct().ToList();
                
                if (ozonUrls.Count > 0)
                {
                    btnStartCheck.IsEnabled = true;
                    txtStatus.Text = $"Загружено {ozonUrls.Count} ссылок на Ozon";
                    MessageBox.Show($"Найдено {ozonUrls.Count} уникальных ссылок на Ozon.", "Информация", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                else
                {
                    txtStatus.Text = "Ссылки на Ozon не найдены";
                    MessageBox.Show("В файле не найдено ссылок на Ozon.", "Предупреждение", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при загрузке файла: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private List<string> ExtractOzonUrls(string text)
        {
            var urls = new List<string>();
            var pattern = @"https?://[^\s]*ozon\.ru[^\s]*";
            var matches = Regex.Matches(text, pattern, RegexOptions.IgnoreCase);
            
            foreach (Match match in matches)
            {
                urls.Add(match.Value);
            }
            
            return urls;
        }

        private async void BtnStartCheck_Click(object sender, RoutedEventArgs e)
        {
            if (ozonUrls.Count == 0)
            {
                MessageBox.Show("Сначала загрузите файл с ссылками.", "Предупреждение", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            results.Clear();
            btnStartCheck.IsEnabled = false;
            btnStopCheck.IsEnabled = true;
            btnLoadFile.IsEnabled = false;
            progressBar.Visibility = Visibility.Visible;
            progressBar.Maximum = ozonUrls.Count;
            progressBar.Value = 0;

            cancellationTokenSource = new CancellationTokenSource();
            statusTimer.Start();

            try
            {
                await CheckUrlsAsync(cancellationTokenSource.Token);
            }
            catch (OperationCanceledException)
            {
                txtStatus.Text = "Проверка остановлена пользователем";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при проверке: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                btnStartCheck.IsEnabled = true;
                btnStopCheck.IsEnabled = false;
                btnLoadFile.IsEnabled = true;
                btnExport.IsEnabled = results.Count > 0;
                progressBar.Visibility = Visibility.Collapsed;
                statusTimer.Stop();
            }
        }

        private void BtnStopCheck_Click(object sender, RoutedEventArgs e)
        {
            cancellationTokenSource?.Cancel();
        }

        private async Task CheckUrlsAsync(CancellationToken cancellationToken)
        {
            var semaphore = new SemaphoreSlim(5, 5); // Максимум 5 одновременных запросов
            var tasks = new List<Task>();

            for (int i = 0; i < ozonUrls.Count; i++)
            {
                if (cancellationToken.IsCancellationRequested)
                    break;

                var url = ozonUrls[i];
                var index = i + 1;

                var task = Task.Run(async () =>
                {
                    await semaphore.WaitAsync(cancellationToken);
                    try
                    {
                        await CheckSingleUrlAsync(url, index, cancellationToken);
                    }
                    finally
                    {
                        semaphore.Release();
                    }
                }, cancellationToken);

                tasks.Add(task);
            }

            await Task.WhenAll(tasks);
        }

        private async Task CheckSingleUrlAsync(string url, int index, CancellationToken cancellationToken)
        {
            var result = new CheckResult
            {
                Index = index,
                Url = url,
                Status = "Проверяется...",
                CheckTime = DateTime.Now
            };

            await Dispatcher.InvokeAsync(() =>
            {
                results.Add(result);
                progressBar.Value = results.Count(r => r.Status != "Проверяется...");
            });

            try
            {
                if (cancellationToken.IsCancellationRequested)
                    return;

                var response = await httpClient.GetAsync(url, cancellationToken);
                var html = await response.Content.ReadAsStringAsync(cancellationToken);

                if (cancellationToken.IsCancellationRequested)
                    return;

                var (inStock, price, error) = ParseOzonPage(html);

                await Dispatcher.InvokeAsync(() =>
                {
                    result.Status = "Завершено";
                    result.InStock = inStock ? "Да" : "Нет";
                    result.Price = price ?? "Не указана";
                    result.Error = error;
                    progressBar.Value = results.Count(r => r.Status == "Завершено");
                });
            }
            catch (Exception ex)
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    result.Status = "Ошибка";
                    result.Error = ex.Message;
                    progressBar.Value = results.Count(r => r.Status != "Проверяется...");
                });
            }
        }

        private (bool inStock, string? price, string? error) ParseOzonPage(string html)
        {
            try
            {
                var doc = new HtmlDocument();
                doc.LoadHtml(html);

                // Проверка наличия товара
                var inStock = false;
                var price = "";

                // Поиск индикатора наличия
                var stockNodes = doc.DocumentNode.SelectNodes("//*[contains(text(), 'В наличии') or contains(text(), 'в наличии') or contains(text(), 'Доступен')]");
                if (stockNodes != null && stockNodes.Count > 0)
                {
                    inStock = true;
                }

                // Поиск цены
                var priceNodes = doc.DocumentNode.SelectNodes("//*[contains(@class, 'price') or contains(@class, 'Price')]//span");
                if (priceNodes != null)
                {
                    foreach (var node in priceNodes)
                    {
                        var text = node.InnerText.Trim();
                        if (Regex.IsMatch(text, @"\d+[\s\.,]?\d*\s*₽"))
                        {
                            price = text;
                            break;
                        }
                    }
                }

                // Если цена не найдена, ищем по тексту
                if (string.IsNullOrEmpty(price))
                {
                    var priceText = doc.DocumentNode.SelectSingleNode("//*[contains(text(), '₽')]");
                    if (priceText != null)
                    {
                        var match = Regex.Match(priceText.InnerText, @"\d+[\s\.,]?\d*\s*₽");
                        if (match.Success)
                        {
                            price = match.Value;
                        }
                    }
                }

                return (inStock, price, null);
            }
            catch (Exception ex)
            {
                return (false, null, $"Ошибка парсинга: {ex.Message}");
            }
        }

        private void StatusTimer_Tick(object? sender, EventArgs e)
        {
            var completed = results.Count(r => r.Status != "Проверяется...");
            var total = ozonUrls.Count;
            
            if (total > 0)
            {
                txtStatus.Text = $"Проверено: {completed}/{total} ({completed * 100 / total}%)";
            }
        }

        private void BtnExport_Click(object sender, RoutedEventArgs e)
        {
            var saveFileDialog = new SaveFileDialog
            {
                Filter = "CSV файлы (*.csv)|*.csv|Все файлы (*.*)|*.*",
                Title = "Сохранить результаты проверки",
                FileName = $"ozon_check_results_{DateTime.Now:yyyyMMdd_HHmmss}.csv"
            };

            if (saveFileDialog.ShowDialog() == true)
            {
                try
                {
                    ExportToCsv(saveFileDialog.FileName);
                    MessageBox.Show("Результаты успешно экспортированы.", "Информация", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка при экспорте: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void OpenUrl_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.Tag is string url)
            {
                try
                {
                    var psi = new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = url,
                        UseShellExecute = true
                    };
                    System.Diagnostics.Process.Start(psi);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка при открытии ссылки: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void ExportToCsv(string filePath)
        {
            var lines = new List<string>
            {
                "№,Ссылка,Статус,В наличии,Цена,Время проверки,Ошибка"
            };

            foreach (var result in results)
            {
                var line = $"{result.Index}," +
                          $"\"{result.Url}\"," +
                          $"\"{result.Status}\"," +
                          $"\"{result.InStock}\"," +
                          $"\"{result.Price}\"," +
                          $"\"{result.CheckTime}\"," +
                          $"\"{result.Error}\"";
                lines.Add(line);
            }

            File.WriteAllLines(filePath, lines);
        }

        protected override void OnClosed(EventArgs e)
        {
            cancellationTokenSource?.Cancel();
            httpClient?.Dispose();
            base.OnClosed(e);
        }
    }

    public class CheckResult
    {
        public int Index { get; set; }
        public string Url { get; set; } = "";
        public string Status { get; set; } = "";
        public string InStock { get; set; } = "";
        public string Price { get; set; } = "";
        public DateTime CheckTime { get; set; }
        public string Error { get; set; } = "";
        
        public bool IsUrlValid => !string.IsNullOrEmpty(Url) && Uri.IsWellFormedUriString(Url, UriKind.Absolute);
    }
}
