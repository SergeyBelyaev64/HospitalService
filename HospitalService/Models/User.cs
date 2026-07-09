using System;

namespace HospitalService.Models
{
    public class User
    {
        public int UserID { get; set; }
        public string Username { get; set; }
        public string Password { get; set; }
        public string FullName { get; set; }
        public string Email { get; set; }
        public string Phone { get; set; }
        public string Position { get; set; }
        public DateTime CreatedDate { get; set; }

        public string DisplayName => $"{FullName ?? "Сотрудник"} ({Position ?? "должность не указана"})";
    }
}