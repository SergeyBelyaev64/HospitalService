using System;

namespace HospitalService.Models
{
    public class ServiceRecord
    {
        public int RecordID { get; set; }
        public string RecordNumber { get; set; }
        public int PatientID { get; set; }
        public int ServiceID { get; set; }
        public int UserID { get; set; }
        public int? DoctorID { get; set; }
        public DateTime? AppointmentDateTime { get; set; }
        public string Symptoms { get; set; }
        public string Status { get; set; }
        public decimal? Price { get; set; }
        public DateTime CreatedDate { get; set; }
        public DateTime? CompletionDate { get; set; }
        public string Notes { get; set; }

        // Navigation properties - могут быть null, но для отображения используем безопасный доступ
        public Patient Patient { get; set; }
        public MedicalService Service { get; set; }
        public User User { get; set; }
        public Doctor Doctor { get; set; }

        // Вспомогательные свойства для отображения в DataGrid
        public string PatientName => Patient?.FullName ?? "Не указан";
        public string ServiceName => Service?.ServiceName ?? "Не указана";
        public string UserName => User?.FullName ?? "Неизвестный";
        public string DoctorName => Doctor?.FullName ?? "Не назначен";
    }
}