using System;

namespace HospitalService.Models
{
    public class Patient
    {
        public int PatientID { get; set; }
        public string FullName { get; set; }
        public string Phone { get; set; }
        public string Email { get; set; }
        public string Address { get; set; }
        public string PolicyNumber { get; set; }
        public DateTime BirthDate { get; set; }
        public string Gender { get; set; }
        public int Age { get; set; }

        // Для отображения в комбобоксах (если используется)
        public string DisplayName => $"{FullName ?? "Неизвестный"} (возраст {Age})";
    }
}