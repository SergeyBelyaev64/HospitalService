using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using HospitalService.Database;
using HospitalService.Models;
using Word = Microsoft.Office.Interop.Word;
using System.Runtime.InteropServices;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Controls;

namespace HospitalService.Views
{
    public partial class NewRecordWindow : Window
    {
        private User currentUser;
        private List<Patient> patients;
        private List<MedicalService> services;
        private List<Doctor> doctors;
        private Patient selectedPatient;
        private MedicalService selectedService;
        private Doctor selectedDoctor;

        public NewRecordWindow(User user)
        {
            InitializeComponent();
            currentUser = user;
            LoadData();
            GenerateRecordNumber();
            SetDefaultStatusOptions();
            dpAppointmentDate.SelectedDate = DateTime.Today.AddDays(1);
        }

        private void LoadData()
        {
            try
            {
                patients = DbHelper.GetAllPatients();
                cmbPatients.ItemsSource = patients;
                services = DbHelper.GetAllServices();
                cmbServices.ItemsSource = services;
                doctors = DbHelper.GetAllDoctors();
                cmbDoctors.ItemsSource = doctors;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void GenerateRecordNumber()
        {
            try
            {
                txtRecordNumber.Text = DbHelper.GenerateRecordNumber();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SetDefaultStatusOptions() => cmbStatus.Items.Clear();

        private void UpdateStatusOptionsBasedOnGender()
        {
            cmbStatus.Items.Clear();
            if (selectedPatient == null) return;

            bool isMale = selectedPatient.Gender == "Мужской";
            if (isMale)
            {
                cmbStatus.Items.Add("Записан");
                cmbStatus.Items.Add("В очереди");
                cmbStatus.Items.Add("Прошёл");
                cmbStatus.Items.Add("Отмена");
                cmbStatus.SelectedIndex = 0;
            }
            else
            {
                cmbStatus.Items.Add("Записана");
                cmbStatus.Items.Add("В очереди");
                cmbStatus.Items.Add("Прошла");
                cmbStatus.Items.Add("Отмена");
                cmbStatus.SelectedIndex = 0;
            }
        }

        private void cmbPatients_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (cmbPatients.SelectedItem != null)
            {
                selectedPatient = cmbPatients.SelectedItem as Patient;
                txtPatientInfo.Text = $"Телефон: {selectedPatient.Phone}\nПолис: {selectedPatient.PolicyNumber}\nДата рождения: {selectedPatient.BirthDate:dd.MM.yyyy}\nВозраст: {selectedPatient.Age}\nПол: {selectedPatient.Gender}";
                UpdateStatusOptionsBasedOnGender();
            }
            else
            {
                selectedPatient = null;
                txtPatientInfo.Text = "Пациент не выбран";
            }
        }

        private void cmbDoctors_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (cmbDoctors.SelectedItem != null)
            {
                selectedDoctor = cmbDoctors.SelectedItem as Doctor;
                txtDoctorStatus.Text = selectedDoctor.IsAvailable ? "✅ Может принять" : "❌ Занят";
            }
            else
            {
                selectedDoctor = null;
                txtDoctorStatus.Text = "Врач не выбран";
            }
        }

        private void cmbServices_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (cmbServices.SelectedItem != null)
            {
                selectedService = cmbServices.SelectedItem as MedicalService;
                txtServiceInfo.Text = $"Категория: {selectedService.Category}\nДлительность: {selectedService.DurationMinutes} мин.\nСтоимость: {selectedService.Price:F2} ₽\n{selectedService.Description}";

                if (!chkFreeService.IsChecked.Value && string.IsNullOrEmpty(txtPrice.Text))
                    txtPrice.Text = selectedService.Price.ToString();
                else if (chkFreeService.IsChecked.Value)
                {
                    txtPrice.Text = "0";
                    txtPrice.IsEnabled = false;
                }
            }
        }

        private void ChkFreeService_CheckedChanged(object sender, RoutedEventArgs e)
        {
            if (chkFreeService.IsChecked == true)
            {
                txtPrice.Text = "0";
                txtPrice.IsEnabled = false;
            }
            else
            {
                txtPrice.IsEnabled = true;
                if (selectedService != null)
                    txtPrice.Text = selectedService.Price.ToString();
                else
                    txtPrice.Text = "";
            }
        }

        private void BtnNewPatient_Click(object sender, RoutedEventArgs e)
        {
            new PatientsWindow { Owner = this }.ShowDialog();
            LoadData();
        }

        private void BtnNewService_Click(object sender, RoutedEventArgs e)
        {
            new ServicesWindow { Owner = this }.ShowDialog();
            LoadData();
        }

        // АСИНХРОННАЯ ГЕНЕРАЦИЯ ТАЛОНА (БЕЗ ЗАВИСАНИЯ)
        private async void BtnGenerateTicket_Click(object sender, RoutedEventArgs e)
        {
            if (!ValidateForm()) return;

            // Собираем все данные на UI-потоке, чтобы не обращаться к контролам из фона
            string recordNumber = txtRecordNumber.Text;
            Patient patient = selectedPatient;
            Doctor doctor = selectedDoctor;
            MedicalService service = selectedService;
            DateTime appointmentDateTime = dpAppointmentDate.SelectedDate.Value.Date + TimeSpan.Parse(txtAppointmentTime.Text);
            string symptoms = txtSymptoms.Text;
            string status = (cmbStatus.SelectedItem as string) ?? (patient.Gender == "Мужской" ? "Записан" : "Записана");
            decimal price = 0;
            if (!chkFreeService.IsChecked.Value && !string.IsNullOrEmpty(txtPrice.Text))
                decimal.TryParse(txtPrice.Text, out price);
            string priceText = price > 0 ? $"{price:F2} ₽" : "Бесплатно";
            User user = currentUser;

            // Блокируем кнопку и показываем индикатор
            var btn = sender as Button;
            btn.IsEnabled = false;
            this.Cursor = System.Windows.Input.Cursors.Wait;
            this.Title = "⏳ Формирование талона... Подождите";

            try
            {
                // Запускаем генерацию в отдельном STA-потоке (Word требует STA)
                string filePath = await Task.Run(() => GenerateTicketDocumentStatic(
                    recordNumber, patient, doctor, service, appointmentDateTime,
                    symptoms, status, priceText, user)).ConfigureAwait(true);

                if (!string.IsNullOrEmpty(filePath))
                {
                    MessageBox.Show($"Талон сохранён:\n{filePath}", "Успех",
                        MessageBoxButton.OK, MessageBoxImage.Information);
                    // Открываем папку с выделенным файлом
                    System.Diagnostics.Process.Start("explorer.exe", $"/select,\"{filePath}\"");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при формировании талона: {ex.Message}",
                    "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                btn.IsEnabled = true;
                this.Cursor = System.Windows.Input.Cursors.Arrow;
                this.Title = "Новая запись на медицинскую услугу";
            }
        }

        /// <summary>
        /// Статическая версия генерации талона, безопасная для вызова из фонового потока.
        /// </summary>
        private static string GenerateTicketDocumentStatic(
            string recordNumber, Patient patient, Doctor doctor, MedicalService service,
            DateTime appointmentDateTime, string symptoms, string status, string priceText, User user)
        {
            Word.Application wordApp = null;
            Word.Document doc = null;
            string filePath = null;

            try
            {
                // Создаём папку "Талоны"
                string ticketsFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Талоны");
                if (!Directory.Exists(ticketsFolder))
                    Directory.CreateDirectory(ticketsFolder);

                // Имя файла
                string fileName = $"Талон_{recordNumber}.docx";
                filePath = Path.Combine(ticketsFolder, fileName);
                int counter = 1;
                while (File.Exists(filePath))
                {
                    fileName = $"Талон_{recordNumber}_{counter}.docx";
                    filePath = Path.Combine(ticketsFolder, fileName);
                    counter++;
                }

                wordApp = new Word.Application { Visible = false };
                doc = wordApp.Documents.Add();

                // Настройка страницы
                doc.PageSetup.TopMargin = wordApp.CentimetersToPoints(2);
                doc.PageSetup.BottomMargin = wordApp.CentimetersToPoints(2);
                doc.PageSetup.LeftMargin = wordApp.CentimetersToPoints(2);
                doc.PageSetup.RightMargin = wordApp.CentimetersToPoints(2);

                // Шапка
                Word.Paragraph header = doc.Content.Paragraphs.Add();
                header.Range.Text = "ГУЗ СО «Самойловская РБ»\nТАЛОН НА ПРИЁМ";
                header.Range.Font.Bold = 1;
                header.Range.Font.Size = 16;
                header.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                header.Range.InsertParagraphAfter();
                doc.Content.InsertParagraphAfter();

                // Таблица
                var table = doc.Tables.Add(doc.Content.Paragraphs.Add().Range, 8, 2);
                table.Borders.Enable = 1;
                table.Range.Font.Size = 12;

                AddTableRowStatic(table, 1, "Номер записи:", recordNumber);
                AddTableRowStatic(table, 2, "Пациент:", patient.FullName);
                AddTableRowStatic(table, 3, "Дата и время приёма:", appointmentDateTime.ToString("dd.MM.yyyy HH:mm"));
                AddTableRowStatic(table, 4, "Врач:", $"{doctor.FullName} ({doctor.Specialization}, каб.{doctor.Cabinet})");
                AddTableRowStatic(table, 5, "Услуга:", service.ServiceName);
                AddTableRowStatic(table, 6, "Жалобы:", symptoms);
                AddTableRowStatic(table, 7, "Статус:", status);
                AddTableRowStatic(table, 8, "Стоимость:", priceText);

                doc.Content.InsertParagraphAfter();
                Word.Paragraph footer = doc.Content.Paragraphs.Add();
                footer.Range.Text = $"Талон сформирован: {DateTime.Now:dd.MM.yyyy HH:mm}\nСотрудник: {user.FullName}";
                footer.Range.Font.Italic = 1;
                footer.Range.Font.Size = 10;

                doc.SaveAs2(filePath);
                doc.Close();
                wordApp.Quit();

                return filePath;
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.Close(false); } catch { }
                    Marshal.ReleaseComObject(doc);
                }
                if (wordApp != null)
                {
                    try { wordApp.Quit(false); } catch { }
                    Marshal.ReleaseComObject(wordApp);
                }
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private static void AddTableRowStatic(Word.Table table, int row, string label, string value)
        {
            table.Cell(row, 1).Range.Text = label;
            table.Cell(row, 2).Range.Text = value;
            table.Cell(row, 1).Range.Font.Bold = 1;
        }

        private bool ValidateForm()
        {
            if (selectedPatient == null)
            {
                MessageBox.Show("Выберите пациента", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }
            if (selectedDoctor == null)
            {
                MessageBox.Show("Выберите врача", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }
            if (selectedService == null)
            {
                MessageBox.Show("Выберите услугу", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }
            if (string.IsNullOrWhiteSpace(txtSymptoms.Text))
            {
                MessageBox.Show("Опишите жалобы и симптомы", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }
            if (!dpAppointmentDate.SelectedDate.HasValue)
            {
                MessageBox.Show("Выберите дату приёма", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }
            if (string.IsNullOrWhiteSpace(txtAppointmentTime.Text))
            {
                MessageBox.Show("Укажите время приёма", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }
            return true;
        }

        private void BtnCreateRecord_Click(object sender, RoutedEventArgs e)
        {
            if (!ValidateForm()) return;

            try
            {
                DateTime appointmentDateTime = dpAppointmentDate.SelectedDate.Value.Date + TimeSpan.Parse(txtAppointmentTime.Text);
                decimal? price = null;
                if (!chkFreeService.IsChecked.Value && !string.IsNullOrEmpty(txtPrice.Text))
                {
                    if (!decimal.TryParse(txtPrice.Text, out decimal p))
                    {
                        MessageBox.Show("Введите корректную стоимость", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }
                    price = p;
                }
                else if (chkFreeService.IsChecked.Value) price = 0;

                string status = (cmbStatus.SelectedItem as string) ?? (selectedPatient.Gender == "Мужской" ? "Записан" : "Записана");

                ServiceRecord record = new ServiceRecord
                {
                    RecordNumber = txtRecordNumber.Text,
                    PatientID = selectedPatient.PatientID,
                    ServiceID = selectedService.ServiceID,
                    UserID = currentUser.UserID,
                    DoctorID = selectedDoctor.DoctorID,
                    AppointmentDateTime = appointmentDateTime,
                    Symptoms = txtSymptoms.Text,
                    Status = status,
                    Price = price,
                    Notes = txtNotes.Text
                };

                if (DbHelper.AddRecord(record))
                {
                    txtRecordNumber.Text = record.RecordNumber;
                    MessageBox.Show($"Запись успешно создана!\nНомер записи: {record.RecordNumber}", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
                    DialogResult = true;
                    Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }
    }
}