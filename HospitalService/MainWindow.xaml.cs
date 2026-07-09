using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using HospitalService.Database;
using HospitalService.Models;
using HospitalService.Views;
using Microsoft.Win32;
using System.IO;
using System.Text;
using Word = Microsoft.Office.Interop.Word;
using System.Runtime.InteropServices;

namespace HospitalService
{
    public partial class MainWindow : Window
    {
        private User currentUser;
        private List<ServiceRecord> allRecords;
        private ServiceRecord selectedRecord;

        // Пустой конструктор для XAML (не используется, но необходим)
        public MainWindow()
        {
            InitializeComponent();
            // Если окно создано без пользователя - закрываем
            this.Close();
        }

        // Основной конструктор с пользователем
        public MainWindow(User user)
        {
            InitializeComponent();
            currentUser = user;
            txtUserInfo.Text = $"{currentUser.FullName} ({currentUser.Position ?? "Сотрудник"})";
            txtFooter.Text = $"© 2026 ГУЗ СО «Самойловская РБ» | Пользователь: {currentUser.FullName} | {DateTime.Now:dd.MM.yyyy HH:mm}";
            LoadRecords();
        }

        private void LoadRecords()
        {
            try
            {
                allRecords = DbHelper.GetAllRecords();
                dgRecords.ItemsSource = allRecords;
                UpdateStatistics();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void UpdateStatistics()
        {
            if (allRecords != null)
            {
                txtAllCount.Text = $"Всего: {allRecords.Count}";
                txtNewCount.Text = $"Записана: {allRecords.Count(r => r.Status == "Записана")}";
                txtQueueCount.Text = $"В очереди: {allRecords.Count(r => r.Status == "В очереди")}";
                txtCompletedCount.Text = $"Выполнена: {allRecords.Count(r => r.Status == "Выполнена")}";
                txtCancelledCount.Text = $"Отменена: {allRecords.Count(r => r.Status == "Отменена")}";
            }
            UpdateDetailedStatistics();
        }

        private void UpdateDetailedStatistics()
        {
            if (allRecords == null || allRecords.Count == 0)
            {
                txtTotalRecords.Text = "0";
                txtActiveRecords.Text = "0";
                txtCompletedRecords.Text = "0";
                txtCompletionRate.Text = "0%";
                txtTotalRevenue.Text = "0 ₽";
                txtAveragePrice.Text = "0 ₽";
                txtMinPrice.Text = "0 ₽";
                txtMaxPrice.Text = "0 ₽";
                txtFirstRecordDate.Text = "-";
                txtLastRecordDate.Text = "-";
                txtTodayRecords.Text = "0";
                txtWeekRecords.Text = "0";
                return;
            }

            int totalRecords = allRecords.Count;
            int activeRecords = allRecords.Count(r => r.Status != "Выполнена" && r.Status != "Отменена");
            int completedRecords = allRecords.Count(r => r.Status == "Выполнена");
            double completionRate = totalRecords > 0 ? (double)completedRecords / totalRecords * 100 : 0;

            txtTotalRecords.Text = totalRecords.ToString();
            txtActiveRecords.Text = activeRecords.ToString();
            txtCompletedRecords.Text = completedRecords.ToString();
            txtCompletionRate.Text = $"{completionRate:F1}%";

            decimal totalRevenue = allRecords.Where(r => r.Price.HasValue).Sum(r => r.Price.Value);
            decimal averagePrice = allRecords.Where(r => r.Price.HasValue).Any() ?
                allRecords.Where(r => r.Price.HasValue).Average(r => r.Price.Value) : 0;
            decimal minPrice = allRecords.Where(r => r.Price.HasValue).Any() ?
                allRecords.Where(r => r.Price.HasValue).Min(r => r.Price.Value) : 0;
            decimal maxPrice = allRecords.Where(r => r.Price.HasValue).Any() ?
                allRecords.Where(r => r.Price.HasValue).Max(r => r.Price.Value) : 0;

            txtTotalRevenue.Text = $"{totalRevenue:F2} ₽";
            txtAveragePrice.Text = $"{averagePrice:F2} ₽";
            txtMinPrice.Text = $"{minPrice:F2} ₽";
            txtMaxPrice.Text = $"{maxPrice:F2} ₽";

            var firstRecord = allRecords.OrderBy(r => r.CreatedDate).FirstOrDefault();
            var lastRecord = allRecords.OrderByDescending(r => r.CreatedDate).FirstOrDefault();
            var today = DateTime.Today;
            var weekStart = today.AddDays(-(int)today.DayOfWeek);

            txtFirstRecordDate.Text = firstRecord?.CreatedDate.ToString("dd.MM.yyyy") ?? "-";
            txtLastRecordDate.Text = lastRecord?.CreatedDate.ToString("dd.MM.yyyy") ?? "-";
            txtTodayRecords.Text = allRecords.Count(r => r.CreatedDate.Date == today).ToString();
            txtWeekRecords.Text = allRecords.Count(r => r.CreatedDate.Date >= weekStart).ToString();

            var popularService = allRecords.GroupBy(r => r.Service?.ServiceName)
                .OrderByDescending(g => g.Count())
                .FirstOrDefault()?.Key ?? "-";
            var popularDoctor = allRecords.GroupBy(r => r.User?.FullName)
                .OrderByDescending(g => g.Count())
                .FirstOrDefault()?.Key ?? "-";
            var popularPatient = allRecords.GroupBy(r => r.Patient?.FullName)
                .OrderByDescending(g => g.Count())
                .FirstOrDefault()?.Key ?? "-";

            txtPopularService.Text = $"Услуга: {popularService}";
            txtPopularDoctor.Text = $"Сотрудник: {popularDoctor}";
            txtPopularPatient.Text = $"Пациент: {popularPatient}";
        }

        private void UpdateSelectedRecordInfo()
        {
            if (selectedRecord != null)
            {
                recordInfoPanel.Visibility = Visibility.Visible;
                txtSelectedRecordInfo.Text = $"№{selectedRecord.RecordNumber} - {selectedRecord.Patient?.FullName} - {selectedRecord.Service?.ServiceName}";
                txtRecordNotes.Text = $"Жалобы: {selectedRecord.Symptoms}";
                if (!string.IsNullOrEmpty(selectedRecord.Notes))
                {
                    txtRecordNotes.Text += $"\nПримечания: {selectedRecord.Notes}";
                }
            }
            else
            {
                recordInfoPanel.Visibility = Visibility.Collapsed;
            }
        }

        private void dgRecords_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            selectedRecord = dgRecords.SelectedItem as ServiceRecord;
            UpdateSelectedRecordInfo();
        }

        private void txtSearchRecords_TextChanged(object sender, TextChangedEventArgs e)
        {
            try
            {
                string searchText = txtSearchRecords.Text.Trim();
                if (string.IsNullOrEmpty(searchText))
                {
                    dgRecords.ItemsSource = allRecords;
                }
                else
                {
                    var searchResults = DbHelper.SearchRecords(searchText);
                    dgRecords.ItemsSource = searchResults;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnClearSearch_Click(object sender, RoutedEventArgs e)
        {
            txtSearchRecords.Text = "";
            dgRecords.ItemsSource = allRecords;
        }

        private void BtnRecords_Click(object sender, RoutedEventArgs e)
        {
            LoadRecords();
        }

        private void BtnPatients_Click(object sender, RoutedEventArgs e)
        {
            PatientsWindow patientsWindow = new PatientsWindow();
            patientsWindow.Owner = this;
            patientsWindow.ShowDialog();
            LoadRecords();
        }

        private void BtnServices_Click(object sender, RoutedEventArgs e)
        {
            ServicesWindow servicesWindow = new ServicesWindow();
            servicesWindow.Owner = this;
            servicesWindow.ShowDialog();
        }
        private void BtnReports_Click(object sender, RoutedEventArgs e)
        {
            ReportsWindow reportsWindow = new ReportsWindow(currentUser);
            reportsWindow.Owner = this;
            reportsWindow.ShowDialog();
        }

        private void BtnNewRecord_Click(object sender, RoutedEventArgs e)
        {
            NewRecordWindow newRecordWindow = new NewRecordWindow(currentUser);
            newRecordWindow.Owner = this;
            if (newRecordWindow.ShowDialog() == true)
            {
                LoadRecords();
            }
        }

        private void BtnDeleteRecord_Click(object sender, RoutedEventArgs e)
        {
            if (selectedRecord == null)
            {
                MessageBox.Show("Выберите запись для удаления", "Информация",
                              MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            MessageBoxResult result = MessageBox.Show(
                $"Вы уверены, что хотите удалить запись №{selectedRecord.RecordNumber}?\n\n" +
                $"Пациент: {selectedRecord.Patient?.FullName}\n" +
                $"Услуга: {selectedRecord.Service?.ServiceName}\n\n" +
                "Это действие нельзя отменить!",
                "Подтверждение удаления",
                MessageBoxButton.YesNo,
                MessageBoxImage.Warning);

            if (result == MessageBoxResult.Yes)
            {
                try
                {
                    if (DbHelper.DeleteRecord(selectedRecord.RecordID))
                    {
                        MessageBox.Show("Запись успешно удалена", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadRecords();
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void BtnChangeStatus_Click(object sender, RoutedEventArgs e)
        {
            if (selectedRecord == null)
            {
                MessageBox.Show("Выберите запись", "Информация",
                              MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            var dialog = new Window
            {
                Title = "Изменение статуса записи",
                Width = 300,
                Height = 200,
                WindowStartupLocation = WindowStartupLocation.CenterOwner,
                Owner = this,
                ResizeMode = ResizeMode.NoResize
            };

            var stackPanel = new StackPanel { Margin = new Thickness(20) };

            stackPanel.Children.Add(new TextBlock
            {
                Text = "Выберите новый статус:",
                Margin = new Thickness(0, 0, 0, 10),
                FontWeight = FontWeights.SemiBold
            });

            var comboBox = new ComboBox
            {
                Margin = new Thickness(0, 0, 0, 20),
                Height = 30,
                SelectedIndex = 0
            };
            comboBox.Items.Add("Записана");
            comboBox.Items.Add("В очереди");
            comboBox.Items.Add("Выполнена");
            comboBox.Items.Add("Отменена");
            stackPanel.Children.Add(comboBox);

            var buttonPanel = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                HorizontalAlignment = HorizontalAlignment.Center
            };

            var btnOk = new Button
            {
                Content = "OK",
                Width = 80,
                Height = 30,
                Margin = new Thickness(5),
                Background = System.Windows.Media.Brushes.LightGreen,
                BorderThickness = new Thickness(0)
            };
            btnOk.Click += (s, args) =>
            {
                try
                {
                    string newStatus = comboBox.SelectedItem.ToString();
                    if (DbHelper.UpdateRecordStatus(selectedRecord.RecordID, newStatus))
                    {
                        MessageBox.Show("Статус успешно обновлён", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadRecords();
                        dialog.Close();
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            };

            var btnCancel = new Button
            {
                Content = "Отмена",
                Width = 80,
                Height = 30,
                Margin = new Thickness(5),
                BorderThickness = new Thickness(0)
            };
            btnCancel.Click += (s, args) => dialog.Close();

            buttonPanel.Children.Add(btnOk);
            buttonPanel.Children.Add(btnCancel);
            stackPanel.Children.Add(buttonPanel);

            dialog.Content = stackPanel;
            dialog.ShowDialog();
        }

        private void BtnSetPrice_Click(object sender, RoutedEventArgs e)
        {
            if (selectedRecord == null)
            {
                MessageBox.Show("Выберите запись", "Информация",
                              MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            var dialog = new Window
            {
                Title = "Указание стоимости",
                Width = 300,
                Height = 180,
                WindowStartupLocation = WindowStartupLocation.CenterOwner,
                Owner = this,
                ResizeMode = ResizeMode.NoResize
            };

            var stackPanel = new StackPanel { Margin = new Thickness(20) };

            stackPanel.Children.Add(new TextBlock
            {
                Text = "Введите стоимость услуги:",
                Margin = new Thickness(0, 0, 0, 10),
                FontWeight = FontWeights.SemiBold
            });

            var textBox = new TextBox
            {
                Margin = new Thickness(0, 0, 0, 20),
                Height = 30
            };
            if (selectedRecord.Price.HasValue)
            {
                textBox.Text = selectedRecord.Price.Value.ToString();
            }
            stackPanel.Children.Add(textBox);

            var buttonPanel = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                HorizontalAlignment = HorizontalAlignment.Center
            };

            var btnOk = new Button
            {
                Content = "OK",
                Width = 80,
                Height = 30,
                Margin = new Thickness(5),
                Background = System.Windows.Media.Brushes.LightGreen,
                BorderThickness = new Thickness(0)
            };
            btnOk.Click += (s, args) =>
            {
                try
                {
                    if (decimal.TryParse(textBox.Text, out decimal price))
                    {
                        if (DbHelper.UpdateRecordStatus(selectedRecord.RecordID, selectedRecord.Status, price))
                        {
                            MessageBox.Show("Стоимость успешно установлена", "Успех",
                                          MessageBoxButton.OK, MessageBoxImage.Information);
                            LoadRecords();
                            dialog.Close();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Введите корректную стоимость", "Ошибка",
                                      MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            };

            var btnCancel = new Button
            {
                Content = "Отмена",
                Width = 80,
                Height = 30,
                Margin = new Thickness(5),
                BorderThickness = new Thickness(0)
            };
            btnCancel.Click += (s, args) => dialog.Close();

            buttonPanel.Children.Add(btnOk);
            buttonPanel.Children.Add(btnCancel);
            stackPanel.Children.Add(buttonPanel);

            dialog.Content = stackPanel;
            dialog.ShowDialog();
        }

        private void BtnExportToExcel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                SaveFileDialog saveFileDialog = new SaveFileDialog
                {
                    Filter = "CSV файл (*.csv)|*.csv|Все файлы (*.*)|*.*",
                    FileName = $"Записи_на_услуги_{DateTime.Now:yyyyMMdd_HHmmss}.csv",
                    DefaultExt = ".csv"
                };

                if (saveFileDialog.ShowDialog() == true)
                {
                    var records = dgRecords.ItemsSource as List<ServiceRecord> ?? allRecords;

                    StringBuilder csv = new StringBuilder();
                    csv.AppendLine("№ записи;Пациент;Телефон;Услуга;Категория;Жалобы;Статус;Стоимость;Дата создания;Сотрудник;Примечания");

                    foreach (var record in records)
                    {
                        csv.AppendLine($"{record.RecordNumber};" +
                                      $"{record.Patient?.FullName};" +
                                      $"{record.Patient?.Phone};" +
                                      $"{record.Service?.ServiceName};" +
                                      $"{record.Service?.Category};" +
                                      $"{record.Symptoms};" +
                                      $"{record.Status};" +
                                      $"{(record.Price?.ToString("F2") ?? "0")};" +
                                      $"{record.CreatedDate:dd.MM.yyyy};" +
                                      $"{record.User?.FullName};" +
                                      $"{record.Notes}");
                    }

                    File.WriteAllText(saveFileDialog.FileName, csv.ToString(), Encoding.UTF8);

                    MessageBox.Show($"Данные успешно экспортированы в файл:\n{saveFileDialog.FileName}",
                                  "Экспорт завершён", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при экспорте: {ex.Message}", "Ошибка",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnExportToWord_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                SaveFileDialog saveFileDialog = new SaveFileDialog
                {
                    Filter = "Word документ (*.docx)|*.docx|Word документ 97-2003 (*.doc)|*.doc|Все файлы (*.*)|*.*",
                    FileName = $"Отчёт_по_записям_{DateTime.Now:yyyyMMdd_HHmmss}.docx",
                    DefaultExt = ".docx"
                };

                if (saveFileDialog.ShowDialog() == true)
                {
                    ExportToWord(saveFileDialog.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при экспорте: {ex.Message}", "Ошибка",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ExportToWord(string filePath)
        {
            Word.Application wordApp = null;
            Word.Document doc = null;

            try
            {
                wordApp = new Word.Application();
                wordApp.Visible = false;
                doc = wordApp.Documents.Add();

                var records = dgRecords.ItemsSource as List<ServiceRecord> ?? allRecords;
                if (records == null || records.Count == 0)
                {
                    MessageBox.Show("Нет данных для экспорта", "Информация", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                doc.PageSetup.Orientation = Word.WdOrientation.wdOrientLandscape;
                doc.PageSetup.LeftMargin = wordApp.CentimetersToPoints(1.5f);
                doc.PageSetup.RightMargin = wordApp.CentimetersToPoints(1.5f);
                doc.PageSetup.TopMargin = wordApp.CentimetersToPoints(1.5f);
                doc.PageSetup.BottomMargin = wordApp.CentimetersToPoints(1.5f);

                Word.Paragraph titlePara = doc.Content.Paragraphs.Add();
                titlePara.Range.Text = "ОТЧЁТ ПО ЗАПИСЯМ НА МЕДИЦИНСКИЕ УСЛУГИ";
                titlePara.Range.Font.Bold = 1;
                titlePara.Range.Font.Size = 16;
                titlePara.Range.Font.Name = "Times New Roman";
                titlePara.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                titlePara.Range.InsertParagraphAfter();

                Word.Paragraph datePara = doc.Content.Paragraphs.Add();
                datePara.Range.Text = $"Дата формирования: {DateTime.Now:dd.MM.yyyy HH:mm}";
                datePara.Range.Font.Size = 11;
                datePara.Range.Font.Name = "Times New Roman";
                datePara.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;
                datePara.Range.InsertParagraphAfter();

                doc.Content.InsertParagraphAfter();

                Word.Paragraph statsTitle = doc.Content.Paragraphs.Add();
                statsTitle.Range.Text = "СТАТИСТИКА ПО СТАТУСАМ:";
                statsTitle.Range.Font.Bold = 1;
                statsTitle.Range.Font.Size = 12;
                statsTitle.Range.Font.Name = "Times New Roman";
                statsTitle.Range.InsertParagraphAfter();

                int[] counts = {
            records.Count(r => r.Status == "Записан" || r.Status == "Записана"),
            records.Count(r => r.Status == "В очереди"),
            records.Count(r => r.Status == "Прошёл" || r.Status == "Прошла"),
            records.Count(r => r.Status == "Отмена"),
            records.Count
        };
                string[] statusNames = { "Записано", "В очереди", "Выполнено", "Отменено", "ВСЕГО" };

                for (int i = 0; i < statusNames.Length; i++)
                {
                    Word.Paragraph statPara = doc.Content.Paragraphs.Add();
                    if (i == statusNames.Length - 1)
                    {
                        statPara.Range.Text = $"{statusNames[i]}: {counts[i]}";
                        statPara.Range.Font.Bold = 1;
                    }
                    else
                    {
                        statPara.Range.Text = $"{statusNames[i]}: {counts[i]}";
                    }
                    statPara.Range.Font.Size = 11;
                    statPara.Range.Font.Name = "Times New Roman";
                }

                doc.Content.InsertParagraphAfter();

                Word.Paragraph detailTitle = doc.Content.Paragraphs.Add();
                detailTitle.Range.Text = "ДЕТАЛЬНЫЙ СПИСОК ЗАПИСЕЙ:";
                detailTitle.Range.Font.Bold = 1;
                detailTitle.Range.Font.Size = 12;
                detailTitle.Range.Font.Name = "Times New Roman";
                detailTitle.Range.InsertParagraphAfter();

                Word.Table recordsTable = doc.Tables.Add(detailTitle.Range, records.Count + 1, 10);
                recordsTable.Borders.Enable = 1;
                recordsTable.Range.Font.Size = 9;
                recordsTable.Range.Font.Name = "Times New Roman";

                string[] headers = { "№ записи", "Пациент", "Телефон", "Врач", "Услуга", "Дата приёма", "Жалобы", "Статус", "Стоимость", "Сотрудник" };
                for (int i = 0; i < headers.Length; i++)
                {
                    recordsTable.Cell(1, i + 1).Range.Text = headers[i];
                    recordsTable.Cell(1, i + 1).Range.Font.Bold = 1;
                    recordsTable.Cell(1, i + 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    recordsTable.Cell(1, i + 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorGray15;
                }

                for (int i = 0; i < records.Count; i++)
                {
                    var record = records[i];
                    int row = i + 2;

                    recordsTable.Cell(row, 1).Range.Text = record.RecordNumber ?? "";
                    recordsTable.Cell(row, 2).Range.Text = record.Patient?.FullName ?? "";
                    recordsTable.Cell(row, 3).Range.Text = record.Patient?.Phone ?? "";
                    recordsTable.Cell(row, 4).Range.Text = record.Doctor?.FullName ?? "";
                    recordsTable.Cell(row, 5).Range.Text = record.Service?.ServiceName ?? "";
                    recordsTable.Cell(row, 6).Range.Text = record.AppointmentDateTime?.ToString("dd.MM.yyyy HH:mm") ?? "";
                    recordsTable.Cell(row, 7).Range.Text = record.Symptoms ?? "";
                    recordsTable.Cell(row, 8).Range.Text = record.Status ?? "";
                    recordsTable.Cell(row, 9).Range.Text = record.Price?.ToString("F2") + " ₽" ?? "0 ₽";
                    recordsTable.Cell(row, 10).Range.Text = record.User?.FullName ?? "";

                    for (int col = 1; col <= 10; col++)
                    {
                        recordsTable.Cell(row, col).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                    }
                    recordsTable.Cell(row, 9).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;
                }

                recordsTable.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);

                doc.Content.InsertParagraphAfter();

                decimal totalSum = records.Where(r => r.Price.HasValue).Sum(r => r.Price.Value);
                decimal averagePrice = records.Count > 0 ? totalSum / records.Count : 0;

                Word.Paragraph totalPara = doc.Content.Paragraphs.Add();
                totalPara.Range.Text = $"Общая сумма: {totalSum:F2} ₽";
                totalPara.Range.Font.Size = 11;
                totalPara.Range.Font.Name = "Times New Roman";

                totalPara = doc.Content.Paragraphs.Add();
                totalPara.Range.Text = $"Выполнено записей: {counts[2]}";
                totalPara.Range.Font.Size = 11;

                totalPara = doc.Content.Paragraphs.Add();
                totalPara.Range.Text = $"Средняя стоимость: {averagePrice:F2} ₽";
                totalPara.Range.Font.Size = 11;

                doc.Content.InsertParagraphAfter();
                Word.Paragraph userPara = doc.Content.Paragraphs.Add();
                userPara.Range.Text = $"Отчёт сформирован пользователем: {currentUser.FullName}";
                userPara.Range.Font.Size = 9;
                userPara.Range.Font.Italic = 1;
                userPara.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;

                doc.SaveAs2(filePath);
                doc.Close();
                wordApp.Quit();

                MessageBox.Show($"Отчёт успешно сохранён в файл:\n{filePath}\n\n" +
                               $"Количество записей: {records.Count}\n" +
                               $"Общая сумма: {totalSum:F2} ₽",
                               "Экспорт завершён", MessageBoxButton.OK, MessageBoxImage.Information);

                MessageBoxResult result = MessageBox.Show("Открыть созданный документ?", "Вопрос",
                                                         MessageBoxButton.YesNo, MessageBoxImage.Question);
                if (result == MessageBoxResult.Yes)
                {
                    System.Diagnostics.Process.Start(filePath);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при создании документа Word: {ex.Message}\n\n" +
                               "Убедитесь, что Microsoft Word установлен и не запущен в данный момент.",
                               "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                // Безопасное освобождение COM-объектов
                if (doc != null)
                {
                    try { doc.Close(false); } catch { }
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
                    doc = null;
                }
                if (wordApp != null)
                {
                    try { wordApp.Quit(false); } catch { }
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);
                    wordApp = null;
                }
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }
        private void BtnDoctors_Click(object sender, RoutedEventArgs e)
        {
            DoctorsWindow doctorsWindow = new DoctorsWindow();
            doctorsWindow.Owner = this;
            doctorsWindow.ShowDialog();
        }

        private void BtnEditRecord_Click(object sender, RoutedEventArgs e)
        {
            if (selectedRecord == null)
            {
                MessageBox.Show("Выберите запись для редактирования", "Информация", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            EditRecordWindow editWindow = new EditRecordWindow(selectedRecord, currentUser);
            editWindow.Owner = this;
            if (editWindow.ShowDialog() == true)
            {
                LoadRecords(); // перезагружаем записи
            }
        }
        private void BtnLogout_Click(object sender, RoutedEventArgs e)
        {
            LoginWindow loginWindow = new LoginWindow();
            loginWindow.Show();
            this.Close();
        }
    }
}