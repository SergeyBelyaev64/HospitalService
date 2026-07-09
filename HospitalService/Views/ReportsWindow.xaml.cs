using System;
using System.Data;
using System.Windows;
using HospitalService.Database;
using HospitalService.Models;
using Microsoft.Win32;
using System.Text;
using System.IO;

namespace HospitalService.Views
{
    public partial class ReportsWindow : Window
    {
        private User currentUser;
        private DataTable currentReport;

        public ReportsWindow(User user)
        {
            InitializeComponent();
            currentUser = user;

            dpStartDate.SelectedDate = DateTime.Today.AddMonths(-1);
            dpEndDate.SelectedDate = DateTime.Today;

            LoadReport();
        }

        private void LoadReport()
        {
            try
            {
                DateTime? startDate = dpStartDate.SelectedDate;
                DateTime? endDate = dpEndDate.SelectedDate;
                DateTime? endDateWithTime = null;
                if (endDate.HasValue)
                    endDateWithTime = endDate.Value.AddDays(1).AddSeconds(-1);

                bool filterByAppointment = rbAppointmentDate.IsChecked == true;

                currentReport = DbHelper.GetFinancialReport(startDate, endDateWithTime, filterByAppointment);
                dgReport.ItemsSource = currentReport.DefaultView;

                var summary = DbHelper.GetFinancialSummary(startDate, endDateWithTime, filterByAppointment);

                txtTotalRecords.Text = summary.ContainsKey("Total") ? summary["Total"].ToString("F0") : "0";
                txtTotalRevenue.Text = summary.ContainsKey("Revenue") ? $"{summary["Revenue"]:F2} ₽" : "0 ₽";
                txtAveragePrice.Text = summary.ContainsKey("AvgPrice") ? $"{summary["AvgPrice"]:F2} ₽" : "0 ₽";
                txtMinPrice.Text = summary.ContainsKey("MinPrice") ? $"{summary["MinPrice"]:F2} ₽" : "0 ₽";
                txtMaxPrice.Text = summary.ContainsKey("MaxPrice") ? $"{summary["MaxPrice"]:F2} ₽" : "0 ₽";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки отчёта: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnGenerateReport_Click(object sender, RoutedEventArgs e)
        {
            LoadReport();
        }

        private void BtnExportToExcel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (currentReport == null || currentReport.Rows.Count == 0)
                {
                    MessageBox.Show("Нет данных для экспорта", "Информация", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                SaveFileDialog saveFileDialog = new SaveFileDialog
                {
                    Filter = "CSV файл (*.csv)|*.csv|Все файлы (*.*)|*.*",
                    FileName = $"Финансовый_отчёт_{DateTime.Now:yyyyMMdd_HHmmss}.csv",
                    DefaultExt = ".csv"
                };

                if (saveFileDialog.ShowDialog() == true)
                {
                    StringBuilder csv = new StringBuilder();

                    // Заголовки
                    string[] columnNames = new string[currentReport.Columns.Count];
                    for (int i = 0; i < currentReport.Columns.Count; i++)
                    {
                        columnNames[i] = currentReport.Columns[i].ColumnName;
                    }
                    csv.AppendLine(string.Join(";", columnNames));

                    // Данные
                    foreach (DataRow row in currentReport.Rows)
                    {
                        string[] fields = new string[currentReport.Columns.Count];
                        for (int i = 0; i < currentReport.Columns.Count; i++)
                        {
                            fields[i] = row[i]?.ToString().Replace(";", ",") ?? "";
                        }
                        csv.AppendLine(string.Join(";", fields));
                    }

                    File.WriteAllText(saveFileDialog.FileName, csv.ToString(), Encoding.UTF8);
                    MessageBox.Show($"Отчёт успешно экспортирован в файл:\n{saveFileDialog.FileName}", "Экспорт завершён", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при экспорте: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnRefresh_Click(object sender, RoutedEventArgs e)
        {
            dpStartDate.SelectedDate = DateTime.Today.AddMonths(-1);
            dpEndDate.SelectedDate = DateTime.Today;
            rbCreatedDate.IsChecked = true;
            LoadReport();
        }
    }
}