using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using HospitalService.Database;
using HospitalService.Models;

namespace HospitalService.Views
{
    public partial class EditRecordWindow : Window
    {
        private ServiceRecord originalRecord;
        private User currentUser;
        private List<Patient> patients;
        private List<Doctor> doctors;
        private List<MedicalService> services;
        private Patient selectedPatient;
        private Doctor selectedDoctor;
        private MedicalService selectedService;

        public EditRecordWindow(ServiceRecord record, User user)
        {
            InitializeComponent();
            originalRecord = record;
            currentUser = user;
            LoadData();
            FillForm();
        }

        private void LoadData()
        {
            patients = DbHelper.GetAllPatients();
            doctors = DbHelper.GetAllDoctors();
            services = DbHelper.GetAllServices();
            cmbPatients.ItemsSource = patients;
            cmbDoctors.ItemsSource = doctors;
            cmbServices.ItemsSource = services;
        }

        private void FillForm()
        {
            txtRecordNumber.Text = originalRecord.RecordNumber;
            cmbPatients.SelectedValue = originalRecord.PatientID;
            cmbDoctors.SelectedValue = originalRecord.DoctorID;
            cmbServices.SelectedValue = originalRecord.ServiceID;
            if (originalRecord.AppointmentDateTime.HasValue)
            {
                dpAppointmentDate.SelectedDate = originalRecord.AppointmentDateTime.Value.Date;
                txtAppointmentTime.Text = originalRecord.AppointmentDateTime.Value.ToString("HH:mm");
            }
            txtSymptoms.Text = originalRecord.Symptoms;
            txtNotes.Text = originalRecord.Notes;
            txtPrice.Text = originalRecord.Price?.ToString("F2") ?? "";
            if (originalRecord.Price == 0)
            {
                chkFreeService.IsChecked = true;
                txtPrice.IsEnabled = false;
            }
            // Заполнить статус с учётом пола пациента
            var patient = patients.FirstOrDefault(p => p.PatientID == originalRecord.PatientID);
            if (patient != null)
            {
                bool isMale = patient.Gender == "Мужской";
                cmbStatus.Items.Clear();
                if (isMale)
                {
                    cmbStatus.Items.Add("Записан");
                    cmbStatus.Items.Add("В очереди");
                    cmbStatus.Items.Add("Прошёл");
                    cmbStatus.Items.Add("Отмена");
                }
                else
                {
                    cmbStatus.Items.Add("Записана");
                    cmbStatus.Items.Add("В очереди");
                    cmbStatus.Items.Add("Прошла");
                    cmbStatus.Items.Add("Отмена");
                }
                cmbStatus.SelectedItem = originalRecord.Status;
            }
        }

        private void CmbPatients_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            selectedPatient = cmbPatients.SelectedItem as Patient;
            if (selectedPatient != null)
            {
                bool isMale = selectedPatient.Gender == "Мужской";
                cmbStatus.Items.Clear();
                if (isMale)
                {
                    cmbStatus.Items.Add("Записан");
                    cmbStatus.Items.Add("В очереди");
                    cmbStatus.Items.Add("Прошёл");
                    cmbStatus.Items.Add("Отмена");
                }
                else
                {
                    cmbStatus.Items.Add("Записана");
                    cmbStatus.Items.Add("В очереди");
                    cmbStatus.Items.Add("Прошла");
                    cmbStatus.Items.Add("Отмена");
                }
                cmbStatus.SelectedIndex = 0;
            }
        }

        private void CmbServices_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            selectedService = cmbServices.SelectedItem as MedicalService;
            if (selectedService != null && !chkFreeService.IsChecked.Value)
                txtPrice.Text = selectedService.Price.ToString();
        }

        private void ChkFreeService_Changed(object sender, RoutedEventArgs e)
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
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (cmbPatients.SelectedItem == null || cmbDoctors.SelectedItem == null || cmbServices.SelectedItem == null)
                {
                    MessageBox.Show("Заполните все обязательные поля", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                if (!dpAppointmentDate.SelectedDate.HasValue)
                {
                    MessageBox.Show("Выберите дату приёма", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                DateTime appointment = dpAppointmentDate.SelectedDate.Value.Date + TimeSpan.Parse(txtAppointmentTime.Text);
                decimal? price = null;
                if (!chkFreeService.IsChecked.Value && !string.IsNullOrEmpty(txtPrice.Text))
                {
                    if (!decimal.TryParse(txtPrice.Text, out decimal p))
                    {
                        MessageBox.Show("Некорректная стоимость", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }
                    price = p;
                }
                else if (chkFreeService.IsChecked.Value)
                    price = 0;

                originalRecord.PatientID = (int)cmbPatients.SelectedValue;
                originalRecord.DoctorID = (int?)cmbDoctors.SelectedValue;
                originalRecord.ServiceID = (int)cmbServices.SelectedValue;
                originalRecord.AppointmentDateTime = appointment;
                originalRecord.Symptoms = txtSymptoms.Text;
                originalRecord.Status = cmbStatus.SelectedItem.ToString();
                originalRecord.Price = price;
                originalRecord.Notes = txtNotes.Text;

                if (DbHelper.UpdateRecord(originalRecord))
                {
                    MessageBox.Show("Запись обновлена", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
                    this.DialogResult = true;
                    this.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            this.DialogResult = false;
            this.Close();
        }
    }
}