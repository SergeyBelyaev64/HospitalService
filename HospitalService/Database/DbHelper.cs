using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using HospitalService.Models;

namespace HospitalService.Database
{
    public class DbHelper
    {
        private static string connectionString = ConfigurationManager.ConnectionStrings["HospitalDB"].ConnectionString;

        #region Авторизация и пользователи
        public static User Login(string username, string password)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = "SELECT * FROM Users WHERE Username = @Username AND Password = @Password";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@Username", username);
                cmd.Parameters.AddWithValue("@Password", password);
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        return new User
                        {
                            UserID = (int)reader["UserID"],
                            Username = reader["Username"].ToString(),
                            Password = reader["Password"].ToString(),
                            FullName = reader["FullName"].ToString(),
                            Email = reader["Email"] != DBNull.Value ? reader["Email"].ToString() : null,
                            Phone = reader["Phone"] != DBNull.Value ? reader["Phone"].ToString() : null,
                            Position = reader["Position"] != DBNull.Value ? reader["Position"].ToString() : null,
                            CreatedDate = (DateTime)reader["CreatedDate"]
                        };
                    }
                }
                return null;
            }
        }

        public static bool Register(User user)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"INSERT INTO Users (Username, Password, FullName, Email, Phone, Position, CreatedDate) 
                                 VALUES (@Username, @Password, @FullName, @Email, @Phone, @Position, GETDATE())";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@Username", user.Username);
                cmd.Parameters.AddWithValue("@Password", user.Password);
                cmd.Parameters.AddWithValue("@FullName", user.FullName);
                cmd.Parameters.AddWithValue("@Email", string.IsNullOrEmpty(user.Email) ? (object)DBNull.Value : user.Email);
                cmd.Parameters.AddWithValue("@Phone", string.IsNullOrEmpty(user.Phone) ? (object)DBNull.Value : user.Phone);
                cmd.Parameters.AddWithValue("@Position", string.IsNullOrEmpty(user.Position) ? (object)DBNull.Value : user.Position);
                return cmd.ExecuteNonQuery() > 0;
            }
        }
        #endregion

        #region Пациенты
        public static List<Patient> GetAllPatients()
        {
            var list = new List<Patient>();
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = "SELECT * FROM Patients ORDER BY FullName";
                SqlCommand cmd = new SqlCommand(query, conn);
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        list.Add(new Patient
                        {
                            PatientID = (int)reader["PatientID"],
                            FullName = reader["FullName"].ToString(),
                            Phone = reader["Phone"] != DBNull.Value ? reader["Phone"].ToString() : null,
                            Email = reader["Email"] != DBNull.Value ? reader["Email"].ToString() : null,
                            Address = reader["Address"] != DBNull.Value ? reader["Address"].ToString() : null,
                            PolicyNumber = reader["PolicyNumber"] != DBNull.Value ? reader["PolicyNumber"].ToString() : null,
                            BirthDate = (DateTime)reader["BirthDate"],
                            Gender = reader["Gender"] != DBNull.Value ? reader["Gender"].ToString() : null,
                            Age = reader["Age"] != DBNull.Value ? (int)reader["Age"] : 0
                        });
                    }
                }
            }
            return list;
        }

        public static bool AddPatient(Patient p)
        {
            if (p.Age == 0 && p.BirthDate != DateTime.MinValue)
                p.Age = CalculateAge(p.BirthDate);

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"INSERT INTO Patients (FullName, Phone, Email, Address, PolicyNumber, BirthDate, Gender, Age) 
                                 VALUES (@FullName, @Phone, @Email, @Address, @PolicyNumber, @BirthDate, @Gender, @Age)";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@FullName", p.FullName);
                cmd.Parameters.AddWithValue("@Phone", (object)p.Phone ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@Email", (object)p.Email ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@Address", (object)p.Address ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@PolicyNumber", (object)p.PolicyNumber ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@BirthDate", p.BirthDate);
                cmd.Parameters.AddWithValue("@Gender", (object)p.Gender ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@Age", p.Age);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        public static bool UpdatePatient(Patient p)
        {
            p.Age = CalculateAge(p.BirthDate);
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"UPDATE Patients SET FullName=@FullName, Phone=@Phone, Email=@Email, Address=@Address, 
                                 PolicyNumber=@PolicyNumber, BirthDate=@BirthDate, Gender=@Gender, Age=@Age 
                                 WHERE PatientID=@PatientID";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@PatientID", p.PatientID);
                cmd.Parameters.AddWithValue("@FullName", p.FullName);
                cmd.Parameters.AddWithValue("@Phone", (object)p.Phone ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@Email", (object)p.Email ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@Address", (object)p.Address ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@PolicyNumber", (object)p.PolicyNumber ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@BirthDate", p.BirthDate);
                cmd.Parameters.AddWithValue("@Gender", (object)p.Gender ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@Age", p.Age);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        public static bool DeletePatient(int id)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string check = "SELECT COUNT(*) FROM ServiceRecords WHERE PatientID=@id";
                SqlCommand cmdCheck = new SqlCommand(check, conn);
                cmdCheck.Parameters.AddWithValue("@id", id);
                int count = (int)cmdCheck.ExecuteScalar();
                if (count > 0) throw new Exception("Нельзя удалить пациента с существующими записями.");
                string query = "DELETE FROM Patients WHERE PatientID=@id";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@id", id);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        public static List<Patient> SearchPatients(string text)
        {
            var list = new List<Patient>();
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"SELECT * FROM Patients WHERE FullName LIKE @text OR Phone LIKE @text OR PolicyNumber LIKE @text ORDER BY FullName";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@text", "%" + text + "%");
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        list.Add(new Patient
                        {
                            PatientID = (int)reader["PatientID"],
                            FullName = reader["FullName"].ToString(),
                            Phone = reader["Phone"] != DBNull.Value ? reader["Phone"].ToString() : null,
                            Email = reader["Email"] != DBNull.Value ? reader["Email"].ToString() : null,
                            Address = reader["Address"] != DBNull.Value ? reader["Address"].ToString() : null,
                            PolicyNumber = reader["PolicyNumber"] != DBNull.Value ? reader["PolicyNumber"].ToString() : null,
                            BirthDate = (DateTime)reader["BirthDate"],
                            Gender = reader["Gender"] != DBNull.Value ? reader["Gender"].ToString() : null,
                            Age = reader["Age"] != DBNull.Value ? (int)reader["Age"] : 0
                        });
                    }
                }
            }
            return list;
        }

        private static int CalculateAge(DateTime birthDate)
        {
            var today = DateTime.Today;
            int age = today.Year - birthDate.Year;
            if (birthDate.Date > today.AddYears(-age)) age--;
            return age;
        }
        #endregion

        #region Медицинские услуги
        public static List<MedicalService> GetAllServices()
        {
            var list = new List<MedicalService>();
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = "SELECT * FROM MedicalServices ORDER BY ServiceName";
                SqlCommand cmd = new SqlCommand(query, conn);
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        list.Add(new MedicalService
                        {
                            ServiceID = (int)reader["ServiceID"],
                            ServiceName = reader["ServiceName"].ToString(),
                            Category = reader["Category"].ToString(),
                            Price = (decimal)reader["Price"],
                            DurationMinutes = (int)reader["DurationMinutes"],
                            Description = reader["Description"] != DBNull.Value ? reader["Description"].ToString() : null
                        });
                    }
                }
            }
            return list;
        }

        public static bool AddService(MedicalService s)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"INSERT INTO MedicalServices (ServiceName, Category, Price, DurationMinutes, Description) 
                                 VALUES (@Name, @Cat, @Price, @Dur, @Desc)";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@Name", s.ServiceName);
                cmd.Parameters.AddWithValue("@Cat", s.Category);
                cmd.Parameters.AddWithValue("@Price", s.Price);
                cmd.Parameters.AddWithValue("@Dur", s.DurationMinutes);
                cmd.Parameters.AddWithValue("@Desc", (object)s.Description ?? DBNull.Value);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        public static bool UpdateService(MedicalService s)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"UPDATE MedicalServices SET ServiceName=@Name, Category=@Cat, Price=@Price, DurationMinutes=@Dur, Description=@Desc WHERE ServiceID=@ID";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@ID", s.ServiceID);
                cmd.Parameters.AddWithValue("@Name", s.ServiceName);
                cmd.Parameters.AddWithValue("@Cat", s.Category);
                cmd.Parameters.AddWithValue("@Price", s.Price);
                cmd.Parameters.AddWithValue("@Dur", s.DurationMinutes);
                cmd.Parameters.AddWithValue("@Desc", (object)s.Description ?? DBNull.Value);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        public static bool DeleteService(int id)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string check = "SELECT COUNT(*) FROM ServiceRecords WHERE ServiceID=@id";
                SqlCommand cmdCheck = new SqlCommand(check, conn);
                cmdCheck.Parameters.AddWithValue("@id", id);
                if ((int)cmdCheck.ExecuteScalar() > 0) throw new Exception("Нельзя удалить услугу, есть записи.");
                string query = "DELETE FROM MedicalServices WHERE ServiceID=@id";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@id", id);
                return cmd.ExecuteNonQuery() > 0;
            }
        }
        #endregion

        #region Врачи
        public static List<Doctor> GetAllDoctors()
        {
            var list = new List<Doctor>();
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = "SELECT * FROM Doctors ORDER BY FullName";
                SqlCommand cmd = new SqlCommand(query, conn);
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        list.Add(new Doctor
                        {
                            DoctorID = (int)reader["DoctorID"],
                            FullName = reader["FullName"].ToString(),
                            Specialization = reader["Specialization"].ToString(),
                            Cabinet = reader["Cabinet"].ToString(),
                            IsAvailable = (bool)reader["IsAvailable"],
                            Phone = reader["Phone"] != DBNull.Value ? reader["Phone"].ToString() : null,
                            CreatedDate = (DateTime)reader["CreatedDate"]
                        });
                    }
                }
            }
            return list;
        }

        public static bool AddDoctor(Doctor d)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"INSERT INTO Doctors (FullName, Specialization, Cabinet, IsAvailable, Phone) 
                                 VALUES (@FullName, @Specialization, @Cabinet, @IsAvailable, @Phone)";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@FullName", d.FullName);
                cmd.Parameters.AddWithValue("@Specialization", d.Specialization);
                cmd.Parameters.AddWithValue("@Cabinet", d.Cabinet);
                cmd.Parameters.AddWithValue("@IsAvailable", d.IsAvailable);
                cmd.Parameters.AddWithValue("@Phone", (object)d.Phone ?? DBNull.Value);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        public static bool UpdateDoctor(Doctor d)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"UPDATE Doctors SET FullName=@FullName, Specialization=@Specialization, 
                                 Cabinet=@Cabinet, IsAvailable=@IsAvailable, Phone=@Phone 
                                 WHERE DoctorID=@DoctorID";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@DoctorID", d.DoctorID);
                cmd.Parameters.AddWithValue("@FullName", d.FullName);
                cmd.Parameters.AddWithValue("@Specialization", d.Specialization);
                cmd.Parameters.AddWithValue("@Cabinet", d.Cabinet);
                cmd.Parameters.AddWithValue("@IsAvailable", d.IsAvailable);
                cmd.Parameters.AddWithValue("@Phone", (object)d.Phone ?? DBNull.Value);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        public static bool DeleteDoctor(int id)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string check = "SELECT COUNT(*) FROM ServiceRecords WHERE DoctorID=@id";
                SqlCommand cmdCheck = new SqlCommand(check, conn);
                cmdCheck.Parameters.AddWithValue("@id", id);
                int count = (int)cmdCheck.ExecuteScalar();
                if (count > 0) throw new Exception("Нельзя удалить врача, у него есть записи.");
                string query = "DELETE FROM Doctors WHERE DoctorID=@id";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@id", id);
                return cmd.ExecuteNonQuery() > 0;
            }
        }
        #endregion

        #region Записи на услуги (ServiceRecords)
        public static List<ServiceRecord> GetAllRecords()
        {
            var list = new List<ServiceRecord>();
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"SELECT r.*, 
                                p.FullName as PatientName, p.Phone as PatientPhone, p.BirthDate, p.Gender, p.PolicyNumber, p.Address, p.Email,
                                s.ServiceName, s.Category, s.Price as ServicePrice, s.DurationMinutes, s.Description,
                                u.FullName as UserName, u.Username, u.Position,
                                d.FullName as DoctorName, d.Specialization, d.Cabinet, d.IsAvailable, d.Phone as DoctorPhone
                         FROM ServiceRecords r
                         LEFT JOIN Patients p ON r.PatientID = p.PatientID
                         LEFT JOIN MedicalServices s ON r.ServiceID = s.ServiceID
                         LEFT JOIN Users u ON r.UserID = u.UserID
                         LEFT JOIN Doctors d ON r.DoctorID = d.DoctorID
                         ORDER BY r.CreatedDate DESC";
                SqlCommand cmd = new SqlCommand(query, conn);
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        var rec = new ServiceRecord
                        {
                            RecordID = (int)reader["RecordID"],
                            RecordNumber = reader["RecordNumber"].ToString(),
                            PatientID = reader["PatientID"] != DBNull.Value ? (int)reader["PatientID"] : 0,
                            ServiceID = reader["ServiceID"] != DBNull.Value ? (int)reader["ServiceID"] : 0,
                            UserID = (int)reader["UserID"],
                            DoctorID = reader["DoctorID"] != DBNull.Value ? (int?)reader["DoctorID"] : null,
                            AppointmentDateTime = reader["AppointmentDateTime"] != DBNull.Value ? (DateTime?)reader["AppointmentDateTime"] : null,
                            Symptoms = reader["Symptoms"] != DBNull.Value ? reader["Symptoms"].ToString() : "",
                            Status = reader["Status"].ToString(),
                            Price = reader["Price"] != DBNull.Value ? (decimal?)reader["Price"] : null,
                            CreatedDate = (DateTime)reader["CreatedDate"],
                            CompletionDate = reader["CompletionDate"] != DBNull.Value ? (DateTime?)reader["CompletionDate"] : null,
                            Notes = reader["Notes"] != DBNull.Value ? reader["Notes"].ToString() : "",
                            // Всегда создаём объекты, даже если в БД NULL
                            Patient = new Patient
                            {
                                FullName = reader["PatientName"] != DBNull.Value ? reader["PatientName"].ToString() : "",
                                Phone = reader["PatientPhone"] != DBNull.Value ? reader["PatientPhone"].ToString() : "",
                                BirthDate = reader["BirthDate"] != DBNull.Value ? (DateTime)reader["BirthDate"] : DateTime.MinValue,
                                Gender = reader["Gender"] != DBNull.Value ? reader["Gender"].ToString() : "",
                                PolicyNumber = reader["PolicyNumber"] != DBNull.Value ? reader["PolicyNumber"].ToString() : "",
                                Address = reader["Address"] != DBNull.Value ? reader["Address"].ToString() : "",
                                Email = reader["Email"] != DBNull.Value ? reader["Email"].ToString() : ""
                            },
                            Service = new MedicalService
                            {
                                ServiceName = reader["ServiceName"] != DBNull.Value ? reader["ServiceName"].ToString() : "",
                                Category = reader["Category"] != DBNull.Value ? reader["Category"].ToString() : "",
                                Price = reader["ServicePrice"] != DBNull.Value ? (decimal)reader["ServicePrice"] : 0,
                                DurationMinutes = reader["DurationMinutes"] != DBNull.Value ? (int)reader["DurationMinutes"] : 0,
                                Description = reader["Description"] != DBNull.Value ? reader["Description"].ToString() : ""
                            },
                            User = new User
                            {
                                FullName = reader["UserName"] != DBNull.Value ? reader["UserName"].ToString() : "",
                                Username = reader["Username"] != DBNull.Value ? reader["Username"].ToString() : "",
                                Position = reader["Position"] != DBNull.Value ? reader["Position"].ToString() : ""
                            },
                            Doctor = reader["DoctorName"] != DBNull.Value ? new Doctor
                            {
                                FullName = reader["DoctorName"].ToString(),
                                Specialization = reader["Specialization"] != DBNull.Value ? reader["Specialization"].ToString() : "",
                                Cabinet = reader["Cabinet"] != DBNull.Value ? reader["Cabinet"].ToString() : "",
                                IsAvailable = reader["IsAvailable"] != DBNull.Value ? (bool)reader["IsAvailable"] : false,
                                Phone = reader["DoctorPhone"] != DBNull.Value ? reader["DoctorPhone"].ToString() : ""
                            } : new Doctor { FullName = "", Specialization = "", Cabinet = "" }
                        };
                        list.Add(rec);
                    }
                }
            }
            return list;
        }

        /// <summary>
        /// Генерирует следующий свободный номер записи в формате REC-ГГГГ-XXXX.
        /// </summary>
        public static string GenerateRecordNumber()
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string year = DateTime.Now.Year.ToString();
                string prefix = $"REC-{year}-";

                string query = @"
                    SELECT MAX(RecordNumber) 
                    FROM ServiceRecords 
                    WHERE RecordNumber LIKE @prefix + '%'";

                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@prefix", prefix);
                object result = cmd.ExecuteScalar();

                int nextNumber = 1;
                if (result != DBNull.Value && result != null)
                {
                    string maxNumber = result.ToString();
                    int lastDashIndex = maxNumber.LastIndexOf('-');
                    if (lastDashIndex >= 0 && lastDashIndex < maxNumber.Length - 1)
                    {
                        string numberPart = maxNumber.Substring(lastDashIndex + 1);
                        if (int.TryParse(numberPart, out int num))
                        {
                            nextNumber = num + 1;
                        }
                    }
                }
                return $"{prefix}{nextNumber:D4}";
            }
        }

        private static bool IsRecordNumberExists(string recordNumber)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = "SELECT COUNT(1) FROM ServiceRecords WHERE RecordNumber = @Number";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@Number", recordNumber);
                int count = (int)cmd.ExecuteScalar();
                return count > 0;
            }
        }

        public static bool AddRecord(ServiceRecord rec)
        {
            const int maxAttempts = 5;
            for (int attempt = 0; attempt < maxAttempts; attempt++)
            {
                // Если номер не задан или уже существует – генерируем новый
                if (string.IsNullOrEmpty(rec.RecordNumber) || IsRecordNumberExists(rec.RecordNumber))
                {
                    rec.RecordNumber = GenerateRecordNumber();
                }

                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    string query = @"INSERT INTO ServiceRecords 
                                        (RecordNumber, PatientID, ServiceID, UserID, DoctorID, 
                                         AppointmentDateTime, Symptoms, Status, Price, Notes, CreatedDate)
                                    VALUES 
                                        (@Number, @PatID, @ServID, @UserID, @DoctorID, 
                                         @AppDateTime, @Symptoms, @Status, @Price, @Notes, GETDATE())";
                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@Number", rec.RecordNumber);
                    cmd.Parameters.AddWithValue("@PatID", rec.PatientID);
                    cmd.Parameters.AddWithValue("@ServID", rec.ServiceID);
                    cmd.Parameters.AddWithValue("@UserID", rec.UserID);
                    cmd.Parameters.AddWithValue("@DoctorID", (object)rec.DoctorID ?? DBNull.Value);
                    cmd.Parameters.AddWithValue("@AppDateTime", (object)rec.AppointmentDateTime ?? DBNull.Value);
                    cmd.Parameters.AddWithValue("@Symptoms", (object)rec.Symptoms ?? DBNull.Value);
                    cmd.Parameters.AddWithValue("@Status", rec.Status);
                    cmd.Parameters.AddWithValue("@Price", (object)rec.Price ?? DBNull.Value);
                    cmd.Parameters.AddWithValue("@Notes", (object)rec.Notes ?? DBNull.Value);

                    try
                    {
                        if (cmd.ExecuteNonQuery() > 0)
                            return true;
                    }
                    catch (SqlException ex)
                    {
                        // 2627 = нарушение уникальности
                        if (ex.Number == 2627)
                        {
                            continue; // повторяем попытку с новым номером
                        }
                        throw;
                    }
                }
            }
            throw new Exception("Не удалось создать запись после нескольких попыток. Повторите позже.");
        }

        public static bool UpdateRecord(ServiceRecord rec)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"UPDATE ServiceRecords 
                                 SET PatientID=@PatID, ServiceID=@ServID, DoctorID=@DoctorID,
                                     AppointmentDateTime=@AppDateTime, Symptoms=@Symptoms, Status=@Status,
                                     Price=@Price, Notes=@Notes,
                                     CompletionDate = CASE WHEN @Status IN ('Прошёл', 'Прошла') AND CompletionDate IS NULL 
                                                           THEN GETDATE() ELSE CompletionDate END
                                 WHERE RecordID=@RecordID";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@RecordID", rec.RecordID);
                cmd.Parameters.AddWithValue("@PatID", rec.PatientID);
                cmd.Parameters.AddWithValue("@ServID", rec.ServiceID);
                cmd.Parameters.AddWithValue("@DoctorID", (object)rec.DoctorID ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@AppDateTime", (object)rec.AppointmentDateTime ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@Symptoms", (object)rec.Symptoms ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@Status", rec.Status);
                cmd.Parameters.AddWithValue("@Price", (object)rec.Price ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@Notes", (object)rec.Notes ?? DBNull.Value);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        public static bool UpdateRecordStatus(int recordId, string status, decimal? price = null)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"UPDATE ServiceRecords 
                                 SET Status = @Status,
                                     Price = CASE WHEN @Price IS NOT NULL THEN @Price ELSE Price END,
                                     CompletionDate = CASE WHEN @Status IN ('Прошёл', 'Прошла') AND CompletionDate IS NULL 
                                                           THEN GETDATE() 
                                                           WHEN @Status NOT IN ('Прошёл', 'Прошла') THEN NULL 
                                                           ELSE CompletionDate END
                                 WHERE RecordID = @ID";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@ID", recordId);
                cmd.Parameters.AddWithValue("@Status", status);
                cmd.Parameters.AddWithValue("@Price", (object)price ?? DBNull.Value);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        public static bool DeleteRecord(int id)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = "DELETE FROM ServiceRecords WHERE RecordID=@id";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@id", id);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        public static List<ServiceRecord> SearchRecords(string text)
        {
            var list = new List<ServiceRecord>();
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string query = @"SELECT r.*, p.FullName as PatientName, s.ServiceName, u.FullName as UserName, d.FullName as DoctorName
                                 FROM ServiceRecords r
                                 LEFT JOIN Patients p ON r.PatientID = p.PatientID
                                 LEFT JOIN MedicalServices s ON r.ServiceID = s.ServiceID
                                 LEFT JOIN Users u ON r.UserID = u.UserID
                                 LEFT JOIN Doctors d ON r.DoctorID = d.DoctorID
                                 WHERE r.RecordNumber LIKE @text OR p.FullName LIKE @text OR s.ServiceName LIKE @text OR d.FullName LIKE @text
                                 ORDER BY r.CreatedDate DESC";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@text", "%" + text + "%");
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        list.Add(new ServiceRecord
                        {
                            RecordID = (int)reader["RecordID"],
                            RecordNumber = reader["RecordNumber"].ToString(),
                            Patient = new Patient { FullName = reader["PatientName"].ToString() },
                            Service = new MedicalService { ServiceName = reader["ServiceName"].ToString() },
                            User = new User { FullName = reader["UserName"].ToString() },
                            Doctor = reader["DoctorName"] != DBNull.Value ? new Doctor { FullName = reader["DoctorName"].ToString() } : null,
                            Status = reader["Status"].ToString(),
                            Price = reader["Price"] != DBNull.Value ? (decimal?)reader["Price"] : null,
                            CreatedDate = (DateTime)reader["CreatedDate"],
                            AppointmentDateTime = reader["AppointmentDateTime"] != DBNull.Value ? (DateTime?)reader["AppointmentDateTime"] : null
                        });
                    }
                }
            }
            return list;
        }
        #endregion

        #region Отчёты
        public static DataTable GetFinancialReport(DateTime? start, DateTime? end, bool filterByAppointmentDate = false)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string dateField = filterByAppointmentDate ? "r.AppointmentDateTime" : "r.CreatedDate";
                string query = $@"SELECT 
                            r.RecordNumber as 'Номер', 
                            ISNULL(p.FullName, 'Не указан') as 'Пациент', 
                            ISNULL(s.ServiceName, 'Не указана') as 'Услуга', 
                            ISNULL(r.Status, '') as 'Статус', 
                            ISNULL(r.Price, 0) as 'Стоимость', 
                            r.CreatedDate as 'Дата создания',
                            r.AppointmentDateTime as 'Дата приёма',
                            r.CompletionDate as 'Дата выполнения', 
                            ISNULL(u.FullName, 'Неизвестно') as 'Сотрудник',
                            ISNULL(d.FullName, 'Не назначен') as 'Врач'
                          FROM ServiceRecords r
                          LEFT JOIN Patients p ON r.PatientID = p.PatientID
                          LEFT JOIN MedicalServices s ON r.ServiceID = s.ServiceID
                          LEFT JOIN Users u ON r.UserID = u.UserID
                          LEFT JOIN Doctors d ON r.DoctorID = d.DoctorID
                          WHERE 1=1";
                if (start.HasValue)
                    query += $" AND {dateField} >= @start";
                if (end.HasValue)
                    query += $" AND {dateField} <= @end";
                query += " ORDER BY r.CreatedDate DESC";

                SqlCommand cmd = new SqlCommand(query, conn);
                if (start.HasValue)
                    cmd.Parameters.AddWithValue("@start", start.Value);
                if (end.HasValue)
                    cmd.Parameters.AddWithValue("@end", end.Value);

                SqlDataAdapter da = new SqlDataAdapter(cmd);
                DataTable dt = new DataTable();
                da.Fill(dt);
                return dt;
            }
        }

        public static Dictionary<string, decimal> GetFinancialSummary(DateTime? start, DateTime? end, bool filterByAppointmentDate = false)
        {
            var dict = new Dictionary<string, decimal>();
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                string dateField = filterByAppointmentDate ? "AppointmentDateTime" : "CreatedDate";
                string query = $@"SELECT 
                            COUNT(*) as Total, 
                            SUM(ISNULL(Price,0)) as Revenue, 
                            AVG(CAST(ISNULL(Price,0) as decimal(18,2))) as AvgPrice,
                            MIN(ISNULL(Price,0)) as MinPrice, 
                            MAX(ISNULL(Price,0)) as MaxPrice
                          FROM ServiceRecords 
                          WHERE 1=1";
                if (start.HasValue)
                    query += $" AND {dateField} >= @start";
                if (end.HasValue)
                    query += $" AND {dateField} <= @end";

                SqlCommand cmd = new SqlCommand(query, conn);
                if (start.HasValue)
                    cmd.Parameters.AddWithValue("@start", start.Value);
                if (end.HasValue)
                    cmd.Parameters.AddWithValue("@end", end.Value);

                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        // Проверяем на DBNull перед преобразованием
                        dict["Total"] = reader["Total"] == DBNull.Value ? 0 : Convert.ToDecimal(reader["Total"]);
                        dict["Revenue"] = reader["Revenue"] == DBNull.Value ? 0 : Convert.ToDecimal(reader["Revenue"]);
                        dict["AvgPrice"] = reader["AvgPrice"] == DBNull.Value ? 0 : Convert.ToDecimal(reader["AvgPrice"]);
                        dict["MinPrice"] = reader["MinPrice"] == DBNull.Value ? 0 : Convert.ToDecimal(reader["MinPrice"]);
                        dict["MaxPrice"] = reader["MaxPrice"] == DBNull.Value ? 0 : Convert.ToDecimal(reader["MaxPrice"]);
                    }
                    else
                    {
                        dict["Total"] = 0;
                        dict["Revenue"] = 0;
                        dict["AvgPrice"] = 0;
                        dict["MinPrice"] = 0;
                        dict["MaxPrice"] = 0;
                    }
                }
            }
            return dict;
        }

        public static DataTable GetFinancialReport(DateTime? start, DateTime? end)
        {
            return GetFinancialReport(start, end, false);
        }

        public static Dictionary<string, decimal> GetFinancialSummary(DateTime? start, DateTime? end)
        {
            return GetFinancialSummary(start, end, false);
        }
        #endregion
    }
}