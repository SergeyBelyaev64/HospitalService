using System;
using System.Windows;
using HospitalService.Database;
using HospitalService.Models;

namespace HospitalService.Views
{
    public partial class RegisterWindow : Window
    {
        public RegisterWindow() => InitializeComponent();

        private void BtnRegister_Click(object sender, RoutedEventArgs e)
        {
            if (txtPassword.Password != txtConfirm.Password)
            { MessageBox.Show("Пароли не совпадают"); return; }
            if (string.IsNullOrWhiteSpace(txtUsername.Text) || string.IsNullOrWhiteSpace(txtFullName.Text))
            { MessageBox.Show("Заполните логин и ФИО"); return; }
            var user = new User
            {
                Username = txtUsername.Text,
                Password = txtPassword.Password,
                FullName = txtFullName.Text,
                Position = txtPosition.Text,
                Email = txtEmail.Text
            };
            try
            {
                if (DbHelper.Register(user))
                {
                    MessageBox.Show("Регистрация успешна");
                    this.Close();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e) => this.Close();
    }
}