using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using HospitalService.Database;
using HospitalService.Models;

namespace HospitalService.Views
{
    public partial class PatientsWindow : Window
    {
        private List<Patient> allPatients;
        private Patient selectedPatient;
        private bool isEditMode = false;

        public PatientsWindow()
        {
            InitializeComponent();
            dpBirthDate.SelectedDate = DateTime.Now.AddYears(-30);
            LoadPatients();
            ClearForm();
        }

        private void LoadPatients()
        {
            try
            {
                allPatients = DbHelper.GetAllPatients();
                dgPatients.ItemsSource = allPatients;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки пациентов: {ex.Message}", "Ошибка",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ClearForm()
        {
            txtFullName.Text = "";
            dpBirthDate.SelectedDate = DateTime.Now.AddYears(-30);
            txtAge.Text = CalculateAge(DateTime.Now.AddYears(-30)).ToString();
            cmbGender.SelectedItem = cmbGender.Items.OfType<ComboBoxItem>().FirstOrDefault(i => i.Content.ToString() == "Не указан");
            txtPhone.Text = "";
            txtEmail.Text = "";
            txtPolicyNumber.Text = "";
            txtAddress.Text = "";
            selectedPatient = null;
            isEditMode = false;
        }

        private int CalculateAge(DateTime birthDate)
        {
            var today = DateTime.Today;
            int age = today.Year - birthDate.Year;
            if (birthDate.Date > today.AddYears(-age)) age--;
            return age;
        }

        private void DpBirthDate_SelectedDateChanged(object sender, SelectionChangedEventArgs e)
        {
            if (dpBirthDate.SelectedDate.HasValue)
            {
                int age = CalculateAge(dpBirthDate.SelectedDate.Value);
                txtAge.Text = age.ToString();
            }
            else
            {
                txtAge.Text = "";
            }
        }

        private void dgPatients_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            selectedPatient = dgPatients.SelectedItem as Patient;
            if (selectedPatient != null)
            {
                txtFullName.Text = selectedPatient.FullName;
                dpBirthDate.SelectedDate = selectedPatient.BirthDate;
                txtAge.Text = selectedPatient.Age.ToString();
                var genderItem = cmbGender.Items.OfType<ComboBoxItem>()
                    .FirstOrDefault(i => i.Content.ToString() == selectedPatient.Gender);
                if (genderItem != null) cmbGender.SelectedItem = genderItem;
                txtPhone.Text = selectedPatient.Phone;
                txtEmail.Text = selectedPatient.Email;
                txtPolicyNumber.Text = selectedPatient.PolicyNumber;
                txtAddress.Text = selectedPatient.Address;
                isEditMode = true;
            }
        }

        private void txtSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            try
            {
                string searchText = txtSearch.Text.Trim();
                if (string.IsNullOrEmpty(searchText))
                {
                    dgPatients.ItemsSource = allPatients;
                }
                else
                {
                    var searchResults = DbHelper.SearchPatients(searchText);
                    dgPatients.ItemsSource = searchResults;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnClearSearch_Click(object sender, RoutedEventArgs e)
        {
            txtSearch.Text = "";
            dgPatients.ItemsSource = allPatients;
        }

        private void BtnAdd_Click(object sender, RoutedEventArgs e)
        {
            ClearForm();
            txtFullName.Focus();
            isEditMode = false;
        }

        private void BtnEdit_Click(object sender, RoutedEventArgs e)
        {
            if (selectedPatient == null)
            {
                MessageBox.Show("Выберите пациента для редактирования", "Информация",
                              MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            txtFullName.Focus();
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtFullName.Text))
                {
                    MessageBox.Show("Введите ФИО пациента", "Ошибка",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                if (string.IsNullOrWhiteSpace(txtPhone.Text))
                {
                    MessageBox.Show("Введите телефон пациента", "Ошибка",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                if (!dpBirthDate.SelectedDate.HasValue)
                {
                    MessageBox.Show("Выберите дату рождения", "Ошибка",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                string gender = (cmbGender.SelectedItem as ComboBoxItem)?.Content.ToString() ?? "Не указан";
                int age = CalculateAge(dpBirthDate.SelectedDate.Value);

                if (isEditMode && selectedPatient != null)
                {
                    selectedPatient.FullName = txtFullName.Text;
                    selectedPatient.BirthDate = dpBirthDate.SelectedDate.Value;
                    selectedPatient.Phone = txtPhone.Text;
                    selectedPatient.Email = txtEmail.Text;
                    selectedPatient.PolicyNumber = txtPolicyNumber.Text;
                    selectedPatient.Address = txtAddress.Text;
                    selectedPatient.Gender = gender;
                    selectedPatient.Age = age;

                    if (DbHelper.UpdatePatient(selectedPatient))
                    {
                        MessageBox.Show("Данные пациента обновлены", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadPatients();
                        ClearForm();
                    }
                }
                else
                {
                    Patient newPatient = new Patient
                    {
                        FullName = txtFullName.Text,
                        BirthDate = dpBirthDate.SelectedDate.Value,
                        Phone = txtPhone.Text,
                        Email = txtEmail.Text,
                        PolicyNumber = txtPolicyNumber.Text,
                        Address = txtAddress.Text,
                        Gender = gender,
                        Age = age
                    };

                    if (DbHelper.AddPatient(newPatient))
                    {
                        MessageBox.Show("Пациент добавлен", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadPatients();
                        ClearForm();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnDelete_Click(object sender, RoutedEventArgs e)
        {
            if (selectedPatient == null)
            {
                MessageBox.Show("Выберите пациента для удаления", "Информация",
                              MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            MessageBoxResult result = MessageBox.Show(
                $"Вы уверены, что хотите удалить пациента {selectedPatient.FullName}?\n\nЭто действие нельзя отменить!",
                "Подтверждение удаления",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (result == MessageBoxResult.Yes)
            {
                try
                {
                    if (DbHelper.DeletePatient(selectedPatient.PatientID))
                    {
                        MessageBox.Show("Пациент удалён", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadPatients();
                        ClearForm();
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void BtnRefresh_Click(object sender, RoutedEventArgs e)
        {
            LoadPatients();
            ClearForm();
            txtSearch.Text = "";
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }
    }
}