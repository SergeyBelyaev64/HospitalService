using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using HospitalService.Database;
using HospitalService.Models;

namespace HospitalService.Views
{
    public partial class ServicesWindow : Window
    {
        private List<MedicalService> allServices;
        private MedicalService selectedService;
        private bool isEditMode = false;

        public ServicesWindow()
        {
            InitializeComponent();
            LoadServices();
            ClearForm();
        }

        private void LoadServices()
        {
            try
            {
                allServices = DbHelper.GetAllServices();
                dgServices.ItemsSource = allServices;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки услуг: {ex.Message}", "Ошибка",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ClearForm()
        {
            txtName.Text = "";
            cmbCategory.SelectedIndex = -1;
            txtPrice.Text = "";
            txtDuration.Text = "";
            txtDescription.Text = "";
            selectedService = null;
            isEditMode = false;
        }

        private void dgServices_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            selectedService = dgServices.SelectedItem as MedicalService;
            if (selectedService != null)
            {
                txtName.Text = selectedService.ServiceName;

                for (int i = 0; i < cmbCategory.Items.Count; i++)
                {
                    var item = cmbCategory.Items[i] as ComboBoxItem;
                    if (item != null && item.Content.ToString() == selectedService.Category)
                    {
                        cmbCategory.SelectedIndex = i;
                        break;
                    }
                }

                txtPrice.Text = selectedService.Price.ToString();
                txtDuration.Text = selectedService.DurationMinutes.ToString();
                txtDescription.Text = selectedService.Description;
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
                    dgServices.ItemsSource = allServices;
                }
                else
                {
                    var searchResults = allServices.Where(s =>
                        s.ServiceName.ToLower().Contains(searchText.ToLower()) ||
                        s.Category.ToLower().Contains(searchText.ToLower()) ||
                        (s.Description != null && s.Description.ToLower().Contains(searchText.ToLower()))
                    ).ToList();
                    dgServices.ItemsSource = searchResults;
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
            dgServices.ItemsSource = allServices;
            cmbFilterByCategory.SelectedIndex = 0;
        }

        private void cmbFilterByCategory_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (allServices == null) return;

            string selectedCategory = (cmbFilterByCategory.SelectedItem as ComboBoxItem)?.Content.ToString();

            if (selectedCategory == "Все категории")
            {
                dgServices.ItemsSource = allServices;
            }
            else
            {
                var filteredServices = allServices.Where(s => s.Category == selectedCategory).ToList();
                dgServices.ItemsSource = filteredServices;
            }
        }

        private void BtnAdd_Click(object sender, RoutedEventArgs e)
        {
            ClearForm();
            txtName.Focus();
            isEditMode = false;
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtName.Text))
                {
                    MessageBox.Show("Введите наименование услуги", "Ошибка",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                if (cmbCategory.SelectedItem == null)
                {
                    MessageBox.Show("Выберите категорию услуги", "Ошибка",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                if (!decimal.TryParse(txtPrice.Text, out decimal price))
                {
                    MessageBox.Show("Введите корректную цену", "Ошибка",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                if (!int.TryParse(txtDuration.Text, out int duration))
                {
                    MessageBox.Show("Введите корректную длительность", "Ошибка",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                string category = (cmbCategory.SelectedItem as ComboBoxItem).Content.ToString();

                if (isEditMode && selectedService != null)
                {
                    selectedService.ServiceName = txtName.Text;
                    selectedService.Category = category;
                    selectedService.Price = price;
                    selectedService.DurationMinutes = duration;
                    selectedService.Description = txtDescription.Text;

                    if (DbHelper.UpdateService(selectedService))
                    {
                        MessageBox.Show("Услуга успешно обновлена", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadServices();
                        ClearForm();
                    }
                }
                else
                {
                    MedicalService newService = new MedicalService
                    {
                        ServiceName = txtName.Text,
                        Category = category,
                        Price = price,
                        DurationMinutes = duration,
                        Description = txtDescription.Text
                    };

                    if (DbHelper.AddService(newService))
                    {
                        MessageBox.Show("Услуга успешно добавлена", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadServices();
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
            if (selectedService == null)
            {
                MessageBox.Show("Выберите услугу для удаления", "Информация",
                              MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            MessageBoxResult result = MessageBox.Show(
                $"Вы уверены, что хотите удалить услугу \"{selectedService.ServiceName}\"?\n\nЭто действие нельзя отменить!",
                "Подтверждение удаления",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (result == MessageBoxResult.Yes)
            {
                try
                {
                    if (DbHelper.DeleteService(selectedService.ServiceID))
                    {
                        MessageBox.Show("Услуга успешно удалена", "Успех",
                                      MessageBoxButton.OK, MessageBoxImage.Information);
                        LoadServices();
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
            LoadServices();
            ClearForm();
            txtSearch.Text = "";
            cmbFilterByCategory.SelectedIndex = 0;
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }
    }
}