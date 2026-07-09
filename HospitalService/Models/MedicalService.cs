namespace HospitalService.Models
{
    public class MedicalService
    {
        public int ServiceID { get; set; }
        public string ServiceName { get; set; }
        public string Category { get; set; }
        public decimal Price { get; set; }
        public int DurationMinutes { get; set; }
        public string Description { get; set; }

        // Для отображения в комбобоксах
        public string DisplayName => $"{ServiceName ?? "Без названия"} - {Price:F2} ₽";
    }
}