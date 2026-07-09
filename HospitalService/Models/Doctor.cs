using System;

namespace HospitalService.Models
{
    public class Doctor
    {
        public int DoctorID { get; set; }
        public string FullName { get; set; }
        public string Specialization { get; set; }
        public string Cabinet { get; set; }
        public bool IsAvailable { get; set; }
        public string Phone { get; set; }
        public DateTime CreatedDate { get; set; }

        // Для отображения в комбобоксе - защита от null
        public string DisplayName => $"{FullName ?? "?"} ({Specialization ?? "нет спец."}, каб.{Cabinet ?? "?"})";
    }
}