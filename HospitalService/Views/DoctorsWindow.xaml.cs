using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using HospitalService.Database;
using HospitalService.Models;

namespace HospitalService.Views
{
    public partial class DoctorsWindow : Window
    {
        private List<Doctor> allDoctors;
        private Doctor selectedDoctor;
        private bool isEditMode = false;

        public DoctorsWindow()
        {
            InitializeComponent();
            LoadDoctors();
            ClearForm();
        }

        private void LoadDoctors()
        {
            try
            {
                allDoctors = DbHelper.GetAllDoctors();
                dgDoctors.ItemsSource = allDoctors;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки врачей: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ClearForm()
        {
            txtFullName.Text = "";
            txtSpecialization.Text = "";
            txtCabinet.Text = "";
            txtPhone.Text = "";
            chkIsAvailable.IsChecked = true;
            selectedDoctor = null;
            isEditMode = false;
        }

        private void dgDoctors_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            selectedDoctor = dgDoctors.SelectedItem as Doctor;
            if (selectedDoctor != null)
            {
                txtFullName.Text = selectedDoctor.FullName;
                txtSpecialization.Text = selectedDoctor.Specialization;
                txtCabinet.Text = selectedDoctor.Cabinet;
                txtPhone.Text = selectedDoctor.Phone;
                chkIsAvailable.IsChecked = selectedDoctor.IsAvailable;
                isEditMode = true;
            }
        }

        private void txtSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (allDoctors == null) return;
            string search = txtSearch.Text.Trim().ToLower();
            if (string.IsNullOrEmpty(search))
                dgDoctors.ItemsSource = allDoctors;
            else
                dgDoctors.ItemsSource = allDoctors.Where(d =>
                    d.FullName.ToLower().Contains(search) ||
                    d.Specialization.ToLower().Contains(search) ||
                    d.Cabinet.ToLower().Contains(search)).ToList();
        }

        private void BtnClearSearch_Click(object sender, RoutedEventArgs e)
        {
            txtSearch.Text = "";
            dgDoctors.ItemsSource = allDoctors;
        }

        private void BtnAdd_Click(object sender, RoutedEventArgs e)
        {
            ClearForm();
            txtFullName.Focus();
            isEditMode = false;
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtFullName.Text) ||
                    string.IsNullOrWhiteSpace(txtSpecialization.Text) ||
                    string.IsNullOrWhiteSpace(txtCabinet.Text))
                {
                    MessageBox.Show("Заполните ФИО, специализацию и кабинет", "Ошибка",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                if (isEditMode && selectedDoctor != null)
                {
                    selectedDoctor.FullName = txtFullName.Text;
                    selectedDoctor.Specialization = txtSpecialization.Text;
                    selectedDoctor.Cabinet = txtCabinet.Text;
                    selectedDoctor.Phone = txtPhone.Text;
                    selectedDoctor.IsAvailable = chkIsAvailable.IsChecked == true;

                    if (DbHelper.UpdateDoctor(selectedDoctor))
                    {
                        MessageBox.Show("Данные врача обновлены", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadDoctors();
                        ClearForm();
                    }
                }
                else
                {
                    Doctor newDoctor = new Doctor
                    {
                        FullName = txtFullName.Text,
                        Specialization = txtSpecialization.Text,
                        Cabinet = txtCabinet.Text,
                        Phone = txtPhone.Text,
                        IsAvailable = chkIsAvailable.IsChecked == true
                    };
                    if (DbHelper.AddDoctor(newDoctor))
                    {
                        MessageBox.Show("Врач добавлен", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadDoctors();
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
            if (selectedDoctor == null)
            {
                MessageBox.Show("Выберите врача для удаления", "Информация",
                              MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            MessageBoxResult result = MessageBox.Show(
                $"Вы уверены, что хотите удалить врача {selectedDoctor.FullName}?\n\nЭто действие нельзя отменить!",
                "Подтверждение удаления",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (result == MessageBoxResult.Yes)
            {
                try
                {
                    if (DbHelper.DeleteDoctor(selectedDoctor.DoctorID))
                    {
                        MessageBox.Show("Врач удалён", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadDoctors();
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
            LoadDoctors();
            ClearForm();
            txtSearch.Text = "";
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }
    }

    // Конвертеры для статуса врача
    public class StatusColorConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            if (value is bool isAvailable && isAvailable)
                return "#10B981"; // зелёный
            return "#EF4444"; // красный
        }

        public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }

    public class StatusTextConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            if (value is bool isAvailable && isAvailable)
                return "Может принять";
            return "Занят";
        }

        public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}