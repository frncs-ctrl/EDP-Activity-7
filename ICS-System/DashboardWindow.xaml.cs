using System;
using System.Data;
using MySql.Data.MySqlClient;
using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.Win32;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using System.IO;
using System.Linq;

namespace ICS_System
{
   
    public partial class DashboardWindow : Window
    {
        private readonly string _username;
        private readonly string _role;
        private Student? _editingStudent = null;
        private Teacher? _editingTeacher = null;
        private Enrollment? _editingEnrollment = null;
        private Classroom? _editingClassroom = null;

       
        public ObservableCollection<Student> StudentsList { get; set; }
        public ObservableCollection<Teacher> TeachersList { get; set; }
        public ObservableCollection<Enrollment> EnrollmentsList { get; set; }
        public ObservableCollection<Classroom> ClassesList { get; set; }

        public DashboardWindow(string username, string role)
        {
            InitializeComponent();
            _username = username;
            _role = role;

       
            UserNameText.Text = username;
            UserRoleText.Text = role;
            UserInitial.Text = username.Length > 0 ? username[0].ToString().ToUpper() : "U";
            WelcomeSubtitle.Text = $"Welcome back, {username}! Here's your overview.";

            
            StudentsList = new ObservableCollection<Student>();
            TeachersList = new ObservableCollection<Teacher>();
            EnrollmentsList = new ObservableCollection<Enrollment>();
            ClassesList = new ObservableCollection<Classroom>();
            LoadDataFromDatabase();

         
            StudentsDataGrid.ItemsSource = StudentsList;
            if (FindName("TeachersDataGrid") != null) 
                TeachersDataGrid.ItemsSource = TeachersList;
            if (FindName("EnrollmentsDataGrid") != null) 
                EnrollmentsDataGrid.ItemsSource = EnrollmentsList;
            if (FindName("ClassesDataGrid") is DataGrid classesGrid) 
                classesGrid.ItemsSource = ClassesList;
        }

        private void LoadDataFromDatabase()
        {
            StudentsList.Clear();
            var dtStudents = DatabaseHelper.ExecuteQuery("SELECT * FROM Students");
            foreach (DataRow row in dtStudents.Rows) { StudentsList.Add(new Student { StudentId = Convert.ToInt32(row["StudentId"]), Name = row["Name"].ToString(), Email = row["Email"].ToString(), Grade = row["Grade"].ToString(), ClassName = row["ClassName"].ToString(), EnrollmentDate = row["EnrollmentDate"] != DBNull.Value ? Convert.ToDateTime(row["EnrollmentDate"]).ToString("yyyy-MM-dd") : "", Status = row["Status"].ToString() }); }

            TeachersList.Clear();
            var dtTeachers = DatabaseHelper.ExecuteQuery("SELECT * FROM Teachers");
            foreach (DataRow row in dtTeachers.Rows) { TeachersList.Add(new Teacher { TeacherId = Convert.ToInt32(row["TeacherId"]), Name = row["Name"].ToString(), Email = row["Email"].ToString(), Subject = row["Subject"].ToString(), Department = row["Department"].ToString(), HireDate = row["HireDate"] != DBNull.Value ? Convert.ToDateTime(row["HireDate"]).ToString("yyyy-MM-dd") : "", Status = row["Status"].ToString() }); }

            EnrollmentsList.Clear();
            var dtEnrollments = DatabaseHelper.ExecuteQuery("SELECT * FROM Enrollments");
            foreach (DataRow row in dtEnrollments.Rows)
            {
                string enrDate = "";
                if (row["EnrollmentDate"] != DBNull.Value && DateTime.TryParse(row["EnrollmentDate"].ToString(), out DateTime edParsed))
                    enrDate = edParsed.ToString("yyyy-MM-dd");

                string dobDate = "";
                if (row["DateOfBirth"] != DBNull.Value && DateTime.TryParse(row["DateOfBirth"].ToString(), out DateTime dobParsed))
                    dobDate = dobParsed.ToString("yyyy-MM-dd");

                EnrollmentsList.Add(new Enrollment
                {
                    EnrollmentId = row["EnrollmentId"].ToString(),
                    StudentName = row["StudentName"].ToString(),
                    Course = row["Course"].ToString(),
                    EnrollmentDate = enrDate,
                    Status = row["Status"].ToString(),
                    SchoolYear = row["SchoolYear"].ToString(),
                    LearnerClassification = row["LearnerClassification"].ToString(),
                    FirstName = row["FirstName"].ToString(),
                    LastName = row["LastName"].ToString(),
                    Lrn = row["Lrn"].ToString(),
                    PsaBirthCertNo = row["PsaBirthCertNo"].ToString(),
                    MiddleName = row["MiddleName"].ToString(),
                    ExtensionName = row["ExtensionName"].ToString(),
                    DateOfBirth = dobDate,
                    Age = row["Age"].ToString(),
                    Sex = row["Sex"].ToString(),
                    IsIndigenous = row["IsIndigenous"].ToString(),
                    MotherTongue = row["MotherTongue"].ToString(),
                    FatherLastName = row["FatherLastName"].ToString(),
                    FatherFirstName = row["FatherFirstName"].ToString(),
                    FatherMiddleName = row["FatherMiddleName"].ToString(),
                    MotherLastName = row["MotherLastName"].ToString(),
                    MotherFirstName = row["MotherFirstName"].ToString(),
                    MotherMiddleName = row["MotherMiddleName"].ToString(),
                    GuardianLastName = row["GuardianLastName"].ToString(),
                    GuardianFirstName = row["GuardianFirstName"].ToString(),
                    GuardianMiddleName = row["GuardianMiddleName"].ToString(),
                    TelephoneNo = row["TelephoneNo"].ToString(),
                    CellphoneNo = row["CellphoneNo"].ToString()
                });
            }

            ClassesList.Clear();
            var dtClasses = DatabaseHelper.ExecuteQuery("SELECT * FROM Classes");
            foreach (DataRow row in dtClasses.Rows) 
            { 
                string secName = row["SectionName"].ToString();
                ClassesList.Add(new Classroom { 
                    ClassId = row["ClassId"].ToString(), 
                    SectionName = secName, 
                    GradeLevel = row["GradeLevel"].ToString(), 
                    AssignedTeacher = row["AssignedTeacher"].ToString(), 
                    StudentsCount = StudentsList.Count(s => s.ClassName == secName) 
                }); 
            }
        }

        

        private void SetActiveMenuButton(Button activeButton)
        {
            
            var normalStyle = (Style)FindResource("SidebarMenuItem");
            BtnDashboard.Style = normalStyle;
            BtnStudents.Style = normalStyle;
            BtnTeachers.Style = normalStyle;
            BtnClasses.Style = normalStyle;
            if (FindName("BtnEnrollments") is Button btnEnr) btnEnr.Style = normalStyle;
            if (FindName("BtnReports") is Button btnRep) btnRep.Style = normalStyle;

           
            activeButton.Style = (Style)FindResource("SidebarMenuItemActive");
        }

        private void BtnDashboard_Click(object sender, RoutedEventArgs e)
        {
            SetActiveMenuButton(BtnDashboard);
            DashboardView.Visibility = Visibility.Visible;
            StudentsView.Visibility = Visibility.Collapsed;
            if (FindName("TeachersView") != null) TeachersView.Visibility = Visibility.Collapsed;
            if (FindName("EnrollmentsView") != null) EnrollmentsView.Visibility = Visibility.Collapsed;
            if (FindName("ReportsView") != null) ReportsView.Visibility = Visibility.Collapsed;
            if (FindName("ClassesView") != null) ClassesView.Visibility = Visibility.Collapsed;
        }

        private void BtnStudents_Click(object sender, RoutedEventArgs e)
        {
            SetActiveMenuButton(BtnStudents);
            DashboardView.Visibility = Visibility.Collapsed;
            StudentsView.Visibility = Visibility.Visible;
            if (FindName("TeachersView") != null) TeachersView.Visibility = Visibility.Collapsed;
            if (FindName("EnrollmentsView") != null) EnrollmentsView.Visibility = Visibility.Collapsed;
            if (FindName("ReportsView") != null) ReportsView.Visibility = Visibility.Collapsed;
            if (FindName("ClassesView") != null) ClassesView.Visibility = Visibility.Collapsed;
        }

        private void BtnTeachers_Click(object sender, RoutedEventArgs e)
        {
            SetActiveMenuButton(BtnTeachers);
            DashboardView.Visibility = Visibility.Collapsed;
            StudentsView.Visibility = Visibility.Collapsed;
            if (FindName("TeachersView") != null) TeachersView.Visibility = Visibility.Visible;
            if (FindName("EnrollmentsView") != null) EnrollmentsView.Visibility = Visibility.Collapsed;
            if (FindName("ReportsView") != null) ReportsView.Visibility = Visibility.Collapsed;
            if (FindName("ClassesView") != null) ClassesView.Visibility = Visibility.Collapsed;
        }

        private void BtnClasses_Click(object sender, RoutedEventArgs e)
        {
            SetActiveMenuButton(BtnClasses);
            DashboardView.Visibility = Visibility.Collapsed;
            StudentsView.Visibility = Visibility.Collapsed;
            if (FindName("TeachersView") != null) TeachersView.Visibility = Visibility.Collapsed;
            if (FindName("EnrollmentsView") != null) EnrollmentsView.Visibility = Visibility.Collapsed;
            if (FindName("ReportsView") != null) ReportsView.Visibility = Visibility.Collapsed;
            if (FindName("ClassesView") != null) ClassesView.Visibility = Visibility.Visible;
        }

        private void BtnEnrollments_Click(object sender, RoutedEventArgs e)
        {
            if (FindName("BtnEnrollments") is Button btnEnrollments)
            {
                SetActiveMenuButton(btnEnrollments);
                DashboardView.Visibility = Visibility.Collapsed;
                StudentsView.Visibility = Visibility.Collapsed;
                if (FindName("TeachersView") != null) TeachersView.Visibility = Visibility.Collapsed;
                if (FindName("EnrollmentsView") != null) EnrollmentsView.Visibility = Visibility.Visible;
                if (FindName("ReportsView") != null) ReportsView.Visibility = Visibility.Collapsed;
                if (FindName("ClassesView") != null) ClassesView.Visibility = Visibility.Collapsed;
            }
        }

        private void BtnReports_Click(object sender, RoutedEventArgs e)
        {
            if (FindName("BtnReports") is Button btnReports)
            {
                SetActiveMenuButton(btnReports);
                DashboardView.Visibility = Visibility.Collapsed;
                StudentsView.Visibility = Visibility.Collapsed;
                if (FindName("TeachersView") != null) TeachersView.Visibility = Visibility.Collapsed;
                if (FindName("EnrollmentsView") != null) EnrollmentsView.Visibility = Visibility.Collapsed;
                if (FindName("ClassesView") != null) ClassesView.Visibility = Visibility.Collapsed;
                
                if (FindName("ReportsView") is ScrollViewer reportsView)
                {
                    reportsView.Visibility = Visibility.Visible;
                    
                  
                    if (FindName("RbReportStudents") is RadioButton rbStu) rbStu.IsChecked = true;
                }
            }
        }

        private void BtnLogout_Click(object sender, RoutedEventArgs e)
        {
            var result = MessageBox.Show("Are you sure you want to logout?", "Logout",
                MessageBoxButton.YesNo, MessageBoxImage.Question);

            if (result == MessageBoxResult.Yes)
            {
                var loginWindow = new MainWindow();
                loginWindow.Show();
                this.Close();
            }
        }

        

        private void OpenAddStudentModal_Click(object sender, RoutedEventArgs e)
        {
            _editingStudent = null;
            if (ModalTitle != null) ModalTitle.Text = "Add New Student";
            if (BtnSubmitStudent != null) BtnSubmitStudent.Content = "Add Student";
            AddStudentModal.Visibility = Visibility.Visible;
        }

        private void CloseModal_Click(object sender, RoutedEventArgs e)
        {
            CloseAddStudentModal();
        }

        private void CloseModal_MouseDown(object sender, MouseButtonEventArgs e)
        {
            CloseAddStudentModal();
        }

        private void CloseAddStudentModal()
        {
            AddStudentModal.Visibility = Visibility.Collapsed;
            _editingStudent = null;
            
            
            TxtFirstName.Text = string.Empty;
            TxtLastName.Text = string.Empty;
            TxtEmail.Text = string.Empty;
            CmbGrade.SelectedIndex = -1;
            CmbClass.SelectedIndex = -1;
            DpEnrollmentDate.SelectedDate = null;
        }

        private void EditStudent_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Student student)
            {
                _editingStudent = student;
                
               
                var nameParts = student.Name.Split(' ', 2);
                TxtFirstName.Text = nameParts.Length > 0 ? nameParts[0] : "";
                TxtLastName.Text = nameParts.Length > 1 ? nameParts[1] : "";
                
                TxtEmail.Text = student.Email;
                
           
                foreach (ComboBoxItem item in CmbGrade.Items)
                    if (item.Content.ToString() == student.Grade) CmbGrade.SelectedItem = item;
                    
                foreach (ComboBoxItem item in CmbClass.Items)
                    if (item.Content.ToString() == student.ClassName) CmbClass.SelectedItem = item;
                    
                if (DateTime.TryParse(student.EnrollmentDate, out DateTime date))
                    DpEnrollmentDate.SelectedDate = date;

                if (ModalTitle != null) ModalTitle.Text = "Edit Student";
                if (BtnSubmitStudent != null) BtnSubmitStudent.Content = "Save Changes";
                AddStudentModal.Visibility = Visibility.Visible;
            }
        }

        private void DeleteStudent_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Student student)
            {
                var result = MessageBox.Show($"Are you sure you want to delete {student.Name}?", "Confirm Delete", 
                    MessageBoxButton.YesNo, MessageBoxImage.Warning);
                    
                if (result == MessageBoxResult.Yes)
                {
                    string query = "DELETE FROM Students WHERE StudentId = @id";
                    DatabaseHelper.ExecuteNonQuery(query, new MySqlParameter("@id", student.StudentId));
                    LoadDataFromDatabase();
                }
            }
        }

        private void SearchBox_GotFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox textBox && textBox.Text.StartsWith("Search"))
            {
                textBox.Text = string.Empty;
                textBox.Foreground = new SolidColorBrush(Color.FromRgb(34, 34, 34)); // #222222
            }
        }

        private void SearchBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox textBox && string.IsNullOrWhiteSpace(textBox.Text))
            {
                if (textBox.Name == "TxtSearchStudent") textBox.Text = "Search students...";
                else if (textBox.Name == "TxtSearchTeacher") textBox.Text = "Search teachers...";
                else if (textBox.Name == "TxtSearchEnrollment") textBox.Text = "Search enrollments...";
                
                textBox.Foreground = new SolidColorBrush(Color.FromRgb(170, 170, 170)); 
            }
        }

        private void SearchStudent_Click(object sender, RoutedEventArgs e)
        {
            string query = "SELECT * FROM Students";
            string searchText = FindName("TxtSearchStudent") is TextBox tb && !tb.Text.StartsWith("Search") ? tb.Text.Trim() : "";
            
            if (!string.IsNullOrEmpty(searchText))
            {
                query += $" WHERE Name LIKE '%{searchText}%' OR Email LIKE '%{searchText}%'";
            }
            
            StudentsList.Clear();
            var dt = DatabaseHelper.ExecuteQuery(query);
            foreach (DataRow row in dt.Rows) 
            { 
                StudentsList.Add(new Student { StudentId = Convert.ToInt32(row["StudentId"]), Name = row["Name"].ToString(), Email = row["Email"].ToString(), Grade = row["Grade"].ToString(), ClassName = row["ClassName"].ToString(), EnrollmentDate = row["EnrollmentDate"] != DBNull.Value ? Convert.ToDateTime(row["EnrollmentDate"]).ToString("yyyy-MM-dd") : "", Status = row["Status"].ToString() }); 
            }
        }

        private void SearchTeacher_Click(object sender, RoutedEventArgs e)
        {
            string query = "SELECT * FROM Teachers";
            string searchText = FindName("TxtSearchTeacher") is TextBox tb && !tb.Text.StartsWith("Search") ? tb.Text.Trim() : "";
            
            if (!string.IsNullOrEmpty(searchText))
            {
                query += $" WHERE Name LIKE '%{searchText}%' OR Email LIKE '%{searchText}%' OR Subject LIKE '%{searchText}%'";
            }
            
            TeachersList.Clear();
            var dt = DatabaseHelper.ExecuteQuery(query);
            foreach (DataRow row in dt.Rows) 
            { 
                TeachersList.Add(new Teacher { TeacherId = Convert.ToInt32(row["TeacherId"]), Name = row["Name"].ToString(), Email = row["Email"].ToString(), Subject = row["Subject"].ToString(), Department = row["Department"].ToString(), HireDate = row["HireDate"] != DBNull.Value ? Convert.ToDateTime(row["HireDate"]).ToString("yyyy-MM-dd") : "", Status = row["Status"].ToString() }); 
            }
        }

        private void SearchEnrollment_Click(object sender, RoutedEventArgs e)
        {
            string query = "SELECT * FROM Enrollments";
            string searchText = FindName("TxtSearchEnrollment") is TextBox tb && !tb.Text.StartsWith("Search") ? tb.Text.Trim() : "";
            
            if (!string.IsNullOrEmpty(searchText))
            {
                query += $" WHERE StudentName LIKE '%{searchText}%' OR Course LIKE '%{searchText}%' OR EnrollmentId LIKE '%{searchText}%'";
            }
            
            EnrollmentsList.Clear();
            var dt = DatabaseHelper.ExecuteQuery(query);
            foreach (DataRow row in dt.Rows) 
            { 
                EnrollmentsList.Add(new Enrollment { EnrollmentId = row["EnrollmentId"].ToString(), StudentName = row["StudentName"].ToString(), Course = row["Course"].ToString(), EnrollmentDate = row["EnrollmentDate"] != DBNull.Value ? Convert.ToDateTime(row["EnrollmentDate"]).ToString("yyyy-MM-dd") : "", Status = row["Status"].ToString() }); 
            }
        }

        private void ToggleStudentStatus_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Student student)
            {
                string newStatus = student.Status == "Active" ? "Inactive" : "Active";
                string query = "UPDATE Students SET Status = @status WHERE StudentId = @id";
                DatabaseHelper.ExecuteNonQuery(query, new MySqlParameter("@status", newStatus), new MySqlParameter("@id", student.StudentId));
                LoadDataFromDatabase();
            }
        }

        private void ViewStudentDetails_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Student student)
            {
                
                string query = "SELECT * FROM Enrollments WHERE StudentName = @name ORDER BY EnrollmentDate DESC LIMIT 1";
                var dt = DatabaseHelper.ExecuteQuery(query, new MySqlParameter("@name", student.Name));
                
                if (dt.Rows.Count > 0)
                {
                    DataRow row = dt.Rows[0];
                    
                    string enrDateStr = "";
                    if (row["EnrollmentDate"] != DBNull.Value && DateTime.TryParse(row["EnrollmentDate"].ToString(), out DateTime edParsed))
                        enrDateStr = edParsed.ToString("yyyy-MM-dd");
                    string dobDateStr = "";
                    if (row["DateOfBirth"] != DBNull.Value && DateTime.TryParse(row["DateOfBirth"].ToString(), out DateTime dobParsed))
                        dobDateStr = dobParsed.ToString("yyyy-MM-dd");
                    
                    string fullDetails = $"STUDENT ENROLLMENT DETAILS\n\n" +
                        $"Name: {row["FirstName"]} {row["MiddleName"]} {row["LastName"]} {row["ExtensionName"]}\n" +
                        $"LRN: {row["Lrn"]}\n" +
                        $"Status: {row["Status"]}\n" +
                        $"Class: {row["Course"]}\n" +
                        $"Enrollment Date: {enrDateStr}\n" +
                        $"School Year: {row["SchoolYear"]}\n" +
                        $"Learner Classification: {row["LearnerClassification"]}\n" +
                        $"PSA Birth Cert: {row["PsaBirthCertNo"]}\n" +
                        $"DOB: {dobDateStr} (Age {row["Age"]})\n" +
                        $"Sex: {row["Sex"]}\n" +
                        $"Indigenous: {row["IsIndigenous"]}\n" +
                        $"Mother Tongue: {row["MotherTongue"]}\n\n" +
                        $"PARENTS/GUARDIAN\n" +
                        $"Father: {row["FatherFirstName"]} {row["FatherMiddleName"]} {row["FatherLastName"]}\n" +
                        $"Mother: {row["MotherFirstName"]} {row["MotherMiddleName"]} {row["MotherLastName"]}\n" +
                        $"Guardian: {row["GuardianFirstName"]} {row["GuardianMiddleName"]} {row["GuardianLastName"]}\n" +
                        $"Contact: {row["CellphoneNo"]} / {row["TelephoneNo"]}";
                        
                    if (FindName("TxtViewFullDetails") is TextBlock txtDetails)
                        txtDetails.Text = fullDetails;
                        
                    if (FindName("ViewEnrollmentModal") is Grid modal)
                        modal.Visibility = Visibility.Visible;
                }
                else
                {
                    MessageBox.Show("No detailed enrollment records found for this student.", "Not Found", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
        }

        private void SubmitAddStudent_Click(object sender, RoutedEventArgs e)
        {
            string firstName = TxtFirstName.Text.Trim();
            string lastName = TxtLastName.Text.Trim();
            string email = TxtEmail.Text.Trim();
            string grade = CmbGrade.SelectedItem is ComboBoxItem gradeItem ? gradeItem.Content.ToString() : "";
            string className = CmbClass.SelectedItem is ComboBoxItem classItem ? classItem.Content.ToString() : "";
            string enrollmentDate = DpEnrollmentDate.SelectedDate.HasValue 
                ? DpEnrollmentDate.SelectedDate.Value.ToString("yyyy-MM-dd") 
                : DateTime.Now.ToString("yyyy-MM-dd");

            if (string.IsNullOrEmpty(firstName) || string.IsNullOrEmpty(lastName))
            {
                MessageBox.Show("Please enter the student's name.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            
            var updatedStudent = new Student
            {
                Name = $"{firstName} {lastName}",
                Email = string.IsNullOrEmpty(email) ? $"{firstName.ToLower()}.{lastName.ToLower()}@email.com" : email,
                Grade = string.IsNullOrEmpty(grade) ? "N/A" : grade,
                ClassName = string.IsNullOrEmpty(className) ? "N/A" : className,
                EnrollmentDate = enrollmentDate,
                Status = "Active"
            };

            if (_editingStudent != null)
            {
                string query = "UPDATE Students SET Name=@n, Email=@e, Grade=@g, ClassName=@c, EnrollmentDate=@d WHERE StudentId=@id";
                DatabaseHelper.ExecuteNonQuery(query, 
                    new MySqlParameter("@n", updatedStudent.Name), new MySqlParameter("@e", updatedStudent.Email),
                    new MySqlParameter("@g", updatedStudent.Grade), new MySqlParameter("@c", updatedStudent.ClassName),
                    new MySqlParameter("@d", updatedStudent.EnrollmentDate), new MySqlParameter("@id", _editingStudent.StudentId));
                MessageBox.Show("Student updated successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            else
            {
                string query = "INSERT INTO Students (Name, Email, Grade, ClassName, EnrollmentDate, Status) VALUES (@n, @e, @g, @c, @d, @s)";
                DatabaseHelper.ExecuteNonQuery(query, 
                    new MySqlParameter("@n", updatedStudent.Name), new MySqlParameter("@e", updatedStudent.Email),
                    new MySqlParameter("@g", updatedStudent.Grade), new MySqlParameter("@c", updatedStudent.ClassName),
                    new MySqlParameter("@d", updatedStudent.EnrollmentDate), new MySqlParameter("@s", "Active"));
                MessageBox.Show("Student added successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            
            LoadDataFromDatabase();
            CloseAddStudentModal();
        }


        private void OpenAddTeacherModal_Click(object sender, RoutedEventArgs e)
        {
            _editingTeacher = null;
            if (TeacherModalTitle != null) TeacherModalTitle.Text = "Add New Teacher";
            if (BtnSubmitTeacher != null) BtnSubmitTeacher.Content = "Add Teacher";
            AddTeacherModal.Visibility = Visibility.Visible;
        }

        private void CloseTeacherModal_Click(object sender, RoutedEventArgs e)
        {
            CloseAddTeacherModal();
        }

        private void CloseTeacherModal_MouseDown(object sender, MouseButtonEventArgs e)
        {
            CloseAddTeacherModal();
        }

        private void CloseAddTeacherModal()
        {
            AddTeacherModal.Visibility = Visibility.Collapsed;
            _editingTeacher = null;
            
         
            TxtTeacherFirstName.Text = string.Empty;
            TxtTeacherLastName.Text = string.Empty;
            TxtTeacherEmail.Text = string.Empty;
            CmbTeacherSubject.SelectedIndex = -1;
            DpTeacherHireDate.SelectedDate = null;
        }

        private void EditTeacher_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Teacher teacher)
            {
                _editingTeacher = teacher;
                
                var nameParts = teacher.Name.Split(' ', 2);
                TxtTeacherFirstName.Text = nameParts.Length > 0 ? nameParts[0] : "";
                TxtTeacherLastName.Text = nameParts.Length > 1 ? nameParts[1] : "";
                
                TxtTeacherEmail.Text = teacher.Email;
                
                foreach (ComboBoxItem item in CmbTeacherSubject.Items)
                    if (item.Content != null && item.Content.ToString() == teacher.Subject) CmbTeacherSubject.SelectedItem = item;
                    
                    
                if (DateTime.TryParse(teacher.HireDate, out DateTime date))
                    DpTeacherHireDate.SelectedDate = date;

                if (TeacherModalTitle != null) TeacherModalTitle.Text = "Edit Teacher";
                if (BtnSubmitTeacher != null) BtnSubmitTeacher.Content = "Save Changes";
                AddTeacherModal.Visibility = Visibility.Visible;
            }
        }

        private void DeleteTeacher_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Teacher teacher)
            {
                var result = MessageBox.Show($"Are you sure you want to delete {teacher.Name}?", "Confirm Delete", 
                    MessageBoxButton.YesNo, MessageBoxImage.Warning);
                    
                if (result == MessageBoxResult.Yes)
                {
                    string query = "DELETE FROM Teachers WHERE TeacherId = @id";
                    DatabaseHelper.ExecuteNonQuery(query, new MySqlParameter("@id", teacher.TeacherId));
                    LoadDataFromDatabase();
                }
            }
        }

        private void ToggleTeacherStatus_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Teacher teacher)
            {
                string newStatus = teacher.Status == "Active" ? "Inactive" : "Active";
                string query = "UPDATE Teachers SET Status = @status WHERE TeacherId = @id";
                DatabaseHelper.ExecuteNonQuery(query, new MySqlParameter("@status", newStatus), new MySqlParameter("@id", teacher.TeacherId));
                LoadDataFromDatabase();
            }
        }

        private void SubmitAddTeacher_Click(object sender, RoutedEventArgs e)
        {
            string firstName = TxtTeacherFirstName.Text.Trim();
            string lastName = TxtTeacherLastName.Text.Trim();
            string email = TxtTeacherEmail.Text.Trim();
            string subject = CmbTeacherSubject.SelectedItem is ComboBoxItem subjectItem && subjectItem.Content != null ? subjectItem.Content.ToString() : "";
            string hireDate = DpTeacherHireDate.SelectedDate.HasValue 
                ? DpTeacherHireDate.SelectedDate.Value.ToString("yyyy-MM-dd") 
                : DateTime.Now.ToString("yyyy-MM-dd");

            if (string.IsNullOrEmpty(firstName) || string.IsNullOrEmpty(lastName))
            {
                MessageBox.Show("Please enter the teacher's name.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var updatedTeacher = new Teacher
            {
                Name = $"{firstName} {lastName}",
                Email = string.IsNullOrEmpty(email) ? $"{firstName.ToLower()}.{lastName.ToLower()}@school.edu" : email,
                Subject = string.IsNullOrEmpty(subject) ? "N/A" : subject,
                HireDate = hireDate,
                Status = "Active"
            };

            if (_editingTeacher != null)
            {
                string query = "UPDATE Teachers SET Name=@n, Email=@e, Subject=@s, HireDate=@h WHERE TeacherId=@id";
                DatabaseHelper.ExecuteNonQuery(query, 
                    new MySqlParameter("@n", updatedTeacher.Name), new MySqlParameter("@e", updatedTeacher.Email),
                    new MySqlParameter("@s", updatedTeacher.Subject),
                    new MySqlParameter("@h", updatedTeacher.HireDate), new MySqlParameter("@id", _editingTeacher.TeacherId));
                MessageBox.Show("Teacher updated successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            else
            {
                string query = "INSERT INTO Teachers (Name, Email, Subject, HireDate, Status) VALUES (@n, @e, @s, @h, @st)";
                DatabaseHelper.ExecuteNonQuery(query, 
                    new MySqlParameter("@n", updatedTeacher.Name), new MySqlParameter("@e", updatedTeacher.Email),
                    new MySqlParameter("@s", updatedTeacher.Subject),
                    new MySqlParameter("@h", updatedTeacher.HireDate), new MySqlParameter("@st", "Active"));
                MessageBox.Show("Teacher added successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            
            LoadDataFromDatabase();
            CloseAddTeacherModal();
        }

        

        private void OpenAddEnrollmentModal_Click(object sender, RoutedEventArgs e)
        {
            _editingEnrollment = null;
            if (FindName("EnrollmentModalTitle") is TextBlock title) title.Text = "Add New Enrollment";
            if (FindName("BtnSubmitEnrollment") is Button btn) btn.Content = "Add Enrollment";
            
            // Clear all textboxes
            if (FindName("TxtSchoolYear") is TextBox tSy) tSy.Text = "2024-2025";
            if (FindName("TxtPsaNo") is TextBox tPsa) tPsa.Text = "";
            if (FindName("TxtLrn") is TextBox tLrn) tLrn.Text = "";
            if (FindName("TxtEnrFirstName") is TextBox tFn) tFn.Text = "";
            if (FindName("TxtEnrLastName") is TextBox tLn) tLn.Text = "";
            if (FindName("TxtEnrMiddleName") is TextBox tMn) tMn.Text = "";
            if (FindName("TxtEnrExtName") is TextBox tEx) tEx.Text = "";
            if (FindName("TxtEnrAge") is TextBox tAge) tAge.Text = "";
            if (FindName("TxtEnrMotherTongue") is TextBox tMt) tMt.Text = "";
            if (FindName("TxtFatherLastName") is TextBox tFl) tFl.Text = "";
            if (FindName("TxtFatherFirstName") is TextBox tFf) tFf.Text = "";
            if (FindName("TxtFatherMiddleName") is TextBox tFm) tFm.Text = "";
            if (FindName("TxtMotherLastName") is TextBox tMl) tMl.Text = "";
            if (FindName("TxtMotherFirstName") is TextBox tMf) tMf.Text = "";
            if (FindName("TxtMotherMiddleName") is TextBox tMm) tMm.Text = "";
            if (FindName("TxtGuardianLastName") is TextBox tGl) tGl.Text = "";
            if (FindName("TxtGuardianFirstName") is TextBox tGf) tGf.Text = "";
            if (FindName("TxtGuardianMiddleName") is TextBox tGm) tGm.Text = "";
            if (FindName("TxtTelNo") is TextBox tTel) tTel.Text = "";
            if (FindName("TxtCellNo") is TextBox tCel) tCel.Text = "";

            // Clear comboboxes
            if (FindName("CmbLearnerClassification") is ComboBox cLc) cLc.SelectedIndex = -1;
            if (FindName("CmbEnrSex") is ComboBox cSex) cSex.SelectedIndex = -1;
            if (FindName("CmbGradeLevel") is ComboBox cGr) cGr.SelectedIndex = -1;

            // Clear datepickers
            if (FindName("DpEnrDob") is DatePicker dpDob) dpDob.SelectedDate = null;
            if (FindName("DpEnrollmentDateModal") is DatePicker dpEnr) dpEnr.SelectedDate = null;

            // Reset radio buttons
            if (FindName("RbIpNo") is RadioButton rbNo) rbNo.IsChecked = true;
            if (FindName("RbIpYes") is RadioButton rbYes) rbYes.IsChecked = false;

            if (FindName("CmbEnrollmentClass") is ComboBox cmbClass)
            {
                cmbClass.Items.Clear();
                foreach (var cls in ClassesList)
                {
                    cmbClass.Items.Add(new ComboBoxItem { Content = cls.SectionName });
                }
            }
            
            if (FindName("AddEnrollmentModal") is Grid modal) modal.Visibility = Visibility.Visible;
        }

        private void CloseEnrollmentModal_Click(object sender, RoutedEventArgs e)
        {
            CloseAddEnrollmentModal();
        }

        private void CloseEnrollmentModal_MouseDown(object sender, MouseButtonEventArgs e)
        {
            CloseAddEnrollmentModal();
        }

        private void CloseAddEnrollmentModal()
        {
            if (FindName("AddEnrollmentModal") is Grid modal) modal.Visibility = Visibility.Collapsed;
            _editingEnrollment = null;
        }

        private void EditEnrollment_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Enrollment enrollment)
            {
                _editingEnrollment = enrollment;
                
                if (FindName("TxtSchoolYear") is TextBox tSy) tSy.Text = enrollment.SchoolYear;
                if (FindName("CmbLearnerClassification") is ComboBox cLc) 
                {
                    foreach (ComboBoxItem item in cLc.Items)
                        if (item.Content?.ToString() == enrollment.LearnerClassification) cLc.SelectedItem = item;
                }
                
                if (FindName("TxtPsaNo") is TextBox tPsa) tPsa.Text = enrollment.PsaBirthCertNo;
                if (FindName("TxtLrn") is TextBox tLrn) tLrn.Text = enrollment.Lrn;
                if (FindName("TxtEnrFirstName") is TextBox tFn) tFn.Text = enrollment.FirstName;
                if (FindName("TxtEnrLastName") is TextBox tLn) tLn.Text = enrollment.LastName;
                if (FindName("TxtEnrMiddleName") is TextBox tMn) tMn.Text = enrollment.MiddleName;
                if (FindName("TxtEnrExtName") is TextBox tEx) tEx.Text = enrollment.ExtensionName;
                if (FindName("DpEnrDob") is DatePicker dpDob && DateTime.TryParse(enrollment.DateOfBirth, out DateTime dob)) dpDob.SelectedDate = dob;
                if (FindName("TxtEnrAge") is TextBox tAge) tAge.Text = enrollment.Age;
                if (FindName("TxtEnrMotherTongue") is TextBox tMt) tMt.Text = enrollment.MotherTongue;
                
                if (FindName("RbIpYes") is RadioButton rbYes && enrollment.IsIndigenous == "Yes") rbYes.IsChecked = true;
                if (FindName("RbIpNo") is RadioButton rbNo && enrollment.IsIndigenous != "Yes") rbNo.IsChecked = true;
                
                if (FindName("CmbEnrSex") is ComboBox cSex) 
                {
                    foreach (ComboBoxItem item in cSex.Items)
                        if (item.Content?.ToString() == enrollment.Sex) cSex.SelectedItem = item;
                }
                
                
                if (FindName("TxtFatherLastName") is TextBox tFl) tFl.Text = enrollment.FatherLastName;
                if (FindName("TxtFatherFirstName") is TextBox tFf) tFf.Text = enrollment.FatherFirstName;
                if (FindName("TxtFatherMiddleName") is TextBox tFm) tFm.Text = enrollment.FatherMiddleName;
                
                if (FindName("TxtMotherLastName") is TextBox tMl) tMl.Text = enrollment.MotherLastName;
                if (FindName("TxtMotherFirstName") is TextBox tMf) tMf.Text = enrollment.MotherFirstName;
                if (FindName("TxtMotherMiddleName") is TextBox tMm) tMm.Text = enrollment.MotherMiddleName;
                
                if (FindName("TxtGuardianLastName") is TextBox tGl) tGl.Text = enrollment.GuardianLastName;
                if (FindName("TxtGuardianFirstName") is TextBox tGf) tGf.Text = enrollment.GuardianFirstName;
                if (FindName("TxtGuardianMiddleName") is TextBox tGm) tGm.Text = enrollment.GuardianMiddleName;
                
                if (FindName("TxtTelNo") is TextBox tTel) tTel.Text = enrollment.TelephoneNo;
                if (FindName("TxtCellNo") is TextBox tCel) tCel.Text = enrollment.CellphoneNo;

               
                if (FindName("CmbGradeLevel") is ComboBox cGr)
                {
                    foreach (ComboBoxItem item in cGr.Items)
                        if (item.Content?.ToString() == enrollment.Course) cGr.SelectedItem = item;
                }
                    
                if (FindName("DpEnrollmentDateModal") is DatePicker dpEnr && DateTime.TryParse(enrollment.EnrollmentDate, out DateTime dEnr))
                    dpEnr.SelectedDate = dEnr;

                if (FindName("EnrollmentModalTitle") is TextBlock title) title.Text = "Edit Enrollment";
                if (FindName("BtnSubmitEnrollment") is Button btn) btn.Content = "Save Changes";
                if (FindName("AddEnrollmentModal") is Grid modal) modal.Visibility = Visibility.Visible;
            }
        }

        private void DeleteEnrollment_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Enrollment enrollment)
            {
                var result = MessageBox.Show($"Are you sure you want to delete {enrollment.StudentName}'s enrollment?", "Confirm Delete", 
                    MessageBoxButton.YesNo, MessageBoxImage.Warning);
                    
                if (result == MessageBoxResult.Yes)
                {
                    string query = "DELETE FROM Enrollments WHERE EnrollmentId = @id";
                    DatabaseHelper.ExecuteNonQuery(query, new MySqlParameter("@id", enrollment.EnrollmentId));
                    LoadDataFromDatabase();
                }
            }
        }

        private void SubmitAddEnrollment_Click(object sender, RoutedEventArgs e)
        {
            string fName = FindName("TxtEnrFirstName") is TextBox tFn ? tFn.Text.Trim() : "";
            string lName = FindName("TxtEnrLastName") is TextBox tLn ? tLn.Text.Trim() : "";
            string lrn = FindName("TxtLrn") is TextBox tLrn ? tLrn.Text.Trim() : "";
            
            if (string.IsNullOrEmpty(fName) || string.IsNullOrEmpty(lName) || string.IsNullOrEmpty(lrn))
            {
                MessageBox.Show("Please enter the learner's First Name, Last Name, and LRN.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var updatedEnrollment = new Enrollment
            {
                EnrollmentId = $"ENR-{DateTime.Now.Year}-{new Random().Next(1000,9999)}",
                StudentName = $"{fName} {lName}",
                FirstName = fName,
                LastName = lName,
                Lrn = lrn,
                Status = "Enrolled"
            };
            
           
            if (_editingEnrollment != null) updatedEnrollment.EnrollmentId = _editingEnrollment.EnrollmentId;

            
            if (FindName("TxtSchoolYear") is TextBox tSy) updatedEnrollment.SchoolYear = tSy.Text;
            if (FindName("CmbLearnerClassification") is ComboBox cLc && cLc.SelectedItem is ComboBoxItem cLcI) updatedEnrollment.LearnerClassification = cLcI.Content?.ToString() ?? "";
            if (FindName("TxtPsaNo") is TextBox tPsa) updatedEnrollment.PsaBirthCertNo = tPsa.Text;
            if (FindName("TxtEnrMiddleName") is TextBox tMn) updatedEnrollment.MiddleName = tMn.Text;
            if (FindName("TxtEnrExtName") is TextBox tEx) updatedEnrollment.ExtensionName = tEx.Text;
            if (FindName("DpEnrDob") is DatePicker dpDob && dpDob.SelectedDate.HasValue) updatedEnrollment.DateOfBirth = dpDob.SelectedDate.Value.ToString("yyyy-MM-dd");
            if (FindName("CmbEnrSex") is ComboBox cSex && cSex.SelectedItem is ComboBoxItem cSexI) updatedEnrollment.Sex = cSexI.Content?.ToString() ?? "";
            if (FindName("TxtEnrAge") is TextBox tAge) updatedEnrollment.Age = tAge.Text;
            if (FindName("RbIpYes") is RadioButton rbYes && rbYes.IsChecked == true) updatedEnrollment.IsIndigenous = "Yes";
            if (FindName("TxtEnrMotherTongue") is TextBox tMt) updatedEnrollment.MotherTongue = tMt.Text;
            
            // Parents
            if (FindName("TxtFatherLastName") is TextBox tFl) updatedEnrollment.FatherLastName = tFl.Text;
            if (FindName("TxtFatherFirstName") is TextBox tFf) updatedEnrollment.FatherFirstName = tFf.Text;
            if (FindName("TxtFatherMiddleName") is TextBox tFm) updatedEnrollment.FatherMiddleName = tFm.Text;
            
            if (FindName("TxtMotherLastName") is TextBox tMl) updatedEnrollment.MotherLastName = tMl.Text;
            if (FindName("TxtMotherFirstName") is TextBox tMf) updatedEnrollment.MotherFirstName = tMf.Text;
            if (FindName("TxtMotherMiddleName") is TextBox tMm) updatedEnrollment.MotherMiddleName = tMm.Text;
            
            if (FindName("TxtGuardianLastName") is TextBox tGl) updatedEnrollment.GuardianLastName = tGl.Text;
            if (FindName("TxtGuardianFirstName") is TextBox tGf) updatedEnrollment.GuardianFirstName = tGf.Text;
            if (FindName("TxtGuardianMiddleName") is TextBox tGm) updatedEnrollment.GuardianMiddleName = tGm.Text;
            
            if (FindName("TxtTelNo") is TextBox tTel) updatedEnrollment.TelephoneNo = tTel.Text;
            if (FindName("TxtCellNo") is TextBox tCel) updatedEnrollment.CellphoneNo = tCel.Text;

            
            string gradeLevel = "";
            if (FindName("CmbGradeLevel") is ComboBox cGr && cGr.SelectedItem is ComboBoxItem cGrI) gradeLevel = cGrI.Content?.ToString() ?? "";
            string selectedClass = "";
            if (FindName("CmbEnrollmentClass") is ComboBox cCls && cCls.SelectedItem is ComboBoxItem cClsI) selectedClass = cClsI.Content?.ToString() ?? "";
            updatedEnrollment.Course = !string.IsNullOrEmpty(selectedClass) ? selectedClass : gradeLevel;
            
            if (FindName("DpEnrollmentDateModal") is DatePicker dpEnr && dpEnr.SelectedDate.HasValue)
                updatedEnrollment.EnrollmentDate = dpEnr.SelectedDate.Value.ToString("yyyy-MM-dd");
            else
                updatedEnrollment.EnrollmentDate = DateTime.Now.ToString("yyyy-MM-dd");

            if (_editingEnrollment != null)
            {
                string query = "UPDATE Enrollments SET StudentName=@sn, Course=@c, EnrollmentDate=@ed, Status=@s, SchoolYear=@sy, LearnerClassification=@lc, FirstName=@fn, LastName=@ln, MiddleName=@mn, ExtensionName=@ex, Lrn=@lrn, PsaBirthCertNo=@psa, DateOfBirth=@dob, Age=@a, Sex=@sex, IsIndigenous=@ip, MotherTongue=@mt, FatherFirstName=@ff, FatherLastName=@fl, FatherMiddleName=@fm, MotherFirstName=@mf, MotherLastName=@ml, MotherMiddleName=@mm, GuardianFirstName=@gf, GuardianLastName=@gl, GuardianMiddleName=@gm, TelephoneNo=@tel, CellphoneNo=@cel WHERE EnrollmentId=@id";
                DatabaseHelper.ExecuteNonQuery(query,
                    new MySqlParameter("@sn", updatedEnrollment.StudentName), new MySqlParameter("@c", updatedEnrollment.Course),
                    new MySqlParameter("@ed", updatedEnrollment.EnrollmentDate), new MySqlParameter("@s", updatedEnrollment.Status),
                    new MySqlParameter("@sy", updatedEnrollment.SchoolYear), new MySqlParameter("@lc", updatedEnrollment.LearnerClassification),
                    new MySqlParameter("@fn", updatedEnrollment.FirstName), new MySqlParameter("@ln", updatedEnrollment.LastName),
                    new MySqlParameter("@mn", updatedEnrollment.MiddleName), new MySqlParameter("@ex", updatedEnrollment.ExtensionName),
                    new MySqlParameter("@lrn", updatedEnrollment.Lrn), new MySqlParameter("@psa", updatedEnrollment.PsaBirthCertNo),
                    new MySqlParameter("@dob", updatedEnrollment.DateOfBirth), new MySqlParameter("@a", updatedEnrollment.Age),
                    new MySqlParameter("@sex", updatedEnrollment.Sex), new MySqlParameter("@ip", updatedEnrollment.IsIndigenous),
                    new MySqlParameter("@mt", updatedEnrollment.MotherTongue), new MySqlParameter("@ff", updatedEnrollment.FatherFirstName),
                    new MySqlParameter("@fl", updatedEnrollment.FatherLastName), new MySqlParameter("@fm", updatedEnrollment.FatherMiddleName),
                    new MySqlParameter("@mf", updatedEnrollment.MotherFirstName), new MySqlParameter("@ml", updatedEnrollment.MotherLastName),
                    new MySqlParameter("@mm", updatedEnrollment.MotherMiddleName), new MySqlParameter("@gf", updatedEnrollment.GuardianFirstName),
                    new MySqlParameter("@gl", updatedEnrollment.GuardianLastName), new MySqlParameter("@gm", updatedEnrollment.GuardianMiddleName),
                    new MySqlParameter("@tel", updatedEnrollment.TelephoneNo), new MySqlParameter("@cel", updatedEnrollment.CellphoneNo),
                    new MySqlParameter("@id", updatedEnrollment.EnrollmentId));
                MessageBox.Show("Enrollment updated successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            else
            {
                string query = "INSERT INTO Enrollments (EnrollmentId, StudentName, Course, EnrollmentDate, Status, SchoolYear, LearnerClassification, FirstName, LastName, MiddleName, ExtensionName, Lrn, PsaBirthCertNo, DateOfBirth, Age, Sex, IsIndigenous, MotherTongue, FatherFirstName, FatherLastName, FatherMiddleName, MotherFirstName, MotherLastName, MotherMiddleName, GuardianFirstName, GuardianLastName, GuardianMiddleName, TelephoneNo, CellphoneNo) VALUES (@id, @sn, @c, @ed, @s, @sy, @lc, @fn, @ln, @mn, @ex, @lrn, @psa, @dob, @a, @sex, @ip, @mt, @ff, @fl, @fm, @mf, @ml, @mm, @gf, @gl, @gm, @tel, @cel)";
                DatabaseHelper.ExecuteNonQuery(query,
                    new MySqlParameter("@id", updatedEnrollment.EnrollmentId), new MySqlParameter("@sn", updatedEnrollment.StudentName),
                    new MySqlParameter("@c", updatedEnrollment.Course), new MySqlParameter("@ed", updatedEnrollment.EnrollmentDate),
                    new MySqlParameter("@s", updatedEnrollment.Status), new MySqlParameter("@sy", updatedEnrollment.SchoolYear),
                    new MySqlParameter("@lc", updatedEnrollment.LearnerClassification), new MySqlParameter("@fn", updatedEnrollment.FirstName),
                    new MySqlParameter("@ln", updatedEnrollment.LastName), new MySqlParameter("@mn", updatedEnrollment.MiddleName),
                    new MySqlParameter("@ex", updatedEnrollment.ExtensionName), new MySqlParameter("@lrn", updatedEnrollment.Lrn),
                    new MySqlParameter("@psa", updatedEnrollment.PsaBirthCertNo), new MySqlParameter("@dob", updatedEnrollment.DateOfBirth),
                    new MySqlParameter("@a", updatedEnrollment.Age), new MySqlParameter("@sex", updatedEnrollment.Sex),
                    new MySqlParameter("@ip", updatedEnrollment.IsIndigenous), new MySqlParameter("@mt", updatedEnrollment.MotherTongue),
                    new MySqlParameter("@ff", updatedEnrollment.FatherFirstName), new MySqlParameter("@fl", updatedEnrollment.FatherLastName),
                    new MySqlParameter("@fm", updatedEnrollment.FatherMiddleName), new MySqlParameter("@mf", updatedEnrollment.MotherFirstName),
                    new MySqlParameter("@ml", updatedEnrollment.MotherLastName), new MySqlParameter("@mm", updatedEnrollment.MotherMiddleName),
                    new MySqlParameter("@gf", updatedEnrollment.GuardianFirstName), new MySqlParameter("@gl", updatedEnrollment.GuardianLastName),
                    new MySqlParameter("@gm", updatedEnrollment.GuardianMiddleName), new MySqlParameter("@tel", updatedEnrollment.TelephoneNo),
                    new MySqlParameter("@cel", updatedEnrollment.CellphoneNo));
                MessageBox.Show("Enrollment added successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            
            
            var existingStudentDt = DatabaseHelper.ExecuteQuery("SELECT * FROM Students WHERE Name = @sn", new MySqlParameter("@sn", updatedEnrollment.StudentName));
            if (existingStudentDt.Rows.Count > 0)
            {
                
                string sQuery = "UPDATE Students SET ClassName=@c, Grade=@g, EnrollmentDate=@ed WHERE Name=@sn";
                DatabaseHelper.ExecuteNonQuery(sQuery, 
                    new MySqlParameter("@c", updatedEnrollment.Course),
                    new MySqlParameter("@g", gradeLevel),
                    new MySqlParameter("@ed", updatedEnrollment.EnrollmentDate),
                    new MySqlParameter("@sn", updatedEnrollment.StudentName));
            }
            else
            {
               
                string sQuery = "INSERT INTO Students (Name, Email, Grade, ClassName, EnrollmentDate, Status) VALUES (@n, @e, @g, @c, @d, @s)";
                DatabaseHelper.ExecuteNonQuery(sQuery, 
                    new MySqlParameter("@n", updatedEnrollment.StudentName), 
                    new MySqlParameter("@e", $"{updatedEnrollment.FirstName.ToLower()}.{updatedEnrollment.LastName.ToLower()}@email.com"),
                    new MySqlParameter("@g", gradeLevel), 
                    new MySqlParameter("@c", updatedEnrollment.Course),
                    new MySqlParameter("@d", updatedEnrollment.EnrollmentDate), 
                    new MySqlParameter("@s", "Active"));
            }

            LoadDataFromDatabase();
            CloseAddEnrollmentModal();
        }
        
        private void ViewEnrollment_Click(object sender, RoutedEventArgs e)
        {
            
        }

        private void CloseViewEnrollmentModal_Click(object sender, RoutedEventArgs e)
        {
            if (FindName("ViewEnrollmentModal") is Grid modal) modal.Visibility = Visibility.Collapsed;
        }

        private void CloseViewEnrollmentModal_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (FindName("ViewEnrollmentModal") is Grid modal) modal.Visibility = Visibility.Collapsed;
        }
        
        private void DpEnrDob_SelectedDateChanged(object sender, SelectionChangedEventArgs e)
        {
            if (FindName("DpEnrDob") is DatePicker dpDob && dpDob.SelectedDate.HasValue)
            {
                var today = DateTime.Today;
                var dob = dpDob.SelectedDate.Value;
                var age = today.Year - dob.Year;
                if (dob.Date > today.AddYears(-age)) age--;
                
                if (FindName("TxtEnrAge") is TextBox txtAge) txtAge.Text = age.ToString();
            }
        }

        
        private void OpenAddClassModal_Click(object sender, RoutedEventArgs e)
        {
            _editingClassroom = null;
            if (FindName("ClassModalTitle") is TextBlock title) title.Text = "Add New Class";
            if (FindName("BtnSubmitClass") is Button btn) btn.Content = "Add Class";
            if (FindName("TxtClassSection") is TextBox txtSec) txtSec.Text = string.Empty;
            if (FindName("CmbClassGrade") is ComboBox cmbGrade) cmbGrade.SelectedIndex = -1;
            
            if (FindName("CmbClassTeacher") is ComboBox cmbTeacher)
            {
                cmbTeacher.Items.Clear();
                foreach (var teacher in TeachersList)
                {
                    cmbTeacher.Items.Add(new ComboBoxItem { Content = teacher.Name });
                }
            }
            
            if (FindName("AddClassModal") is Grid modal) modal.Visibility = Visibility.Visible;
        }

        private void CloseClassModal_Click(object sender, RoutedEventArgs e)
        {
            if (FindName("AddClassModal") is Grid modal) modal.Visibility = Visibility.Collapsed;
        }

        private void CloseClassModal_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (FindName("AddClassModal") is Grid modal) modal.Visibility = Visibility.Collapsed;
        }

        private void EditClass_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Classroom classroom)
            {
                _editingClassroom = classroom;
                
                if (FindName("TxtClassSection") is TextBox txtSec) txtSec.Text = classroom.SectionName;
                
                if (FindName("CmbClassGrade") is ComboBox cmbGrade)
                {
                    foreach (ComboBoxItem item in cmbGrade.Items)
                        if (item.Content?.ToString() == classroom.GradeLevel) cmbGrade.SelectedItem = item;
                }
                
                if (FindName("CmbClassTeacher") is ComboBox cmbTeacher)
                {
                    cmbTeacher.Items.Clear();
                    foreach (var teacher in TeachersList)
                    {
                        var item = new ComboBoxItem { Content = teacher.Name };
                        cmbTeacher.Items.Add(item);
                        if (teacher.Name == classroom.AssignedTeacher) cmbTeacher.SelectedItem = item;
                    }
                }
                
                if (FindName("ClassModalTitle") is TextBlock title) title.Text = "Edit Class";
                if (FindName("BtnSubmitClass") is Button btn) btn.Content = "Save Changes";
                if (FindName("AddClassModal") is Grid modal) modal.Visibility = Visibility.Visible;
            }
        }

        private void DeleteClass_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Classroom classroom)
            {
                var result = MessageBox.Show($"Are you sure you want to delete class {classroom.SectionName}?", "Confirm Delete", 
                    MessageBoxButton.YesNo, MessageBoxImage.Warning);
                    
                if (result == MessageBoxResult.Yes)
                {
                    string query = "DELETE FROM Classes WHERE ClassId = @id";
                    DatabaseHelper.ExecuteNonQuery(query, new MySqlParameter("@id", classroom.ClassId));
                    LoadDataFromDatabase();
                }
            }
        }

        private void SubmitAddClass_Click(object sender, RoutedEventArgs e)
        {
            string sectionName = FindName("TxtClassSection") is TextBox txtSec ? txtSec.Text.Trim() : "";
            
            string gradeLevel = "";
            if (FindName("CmbClassGrade") is ComboBox cmbGrade && cmbGrade.SelectedItem is ComboBoxItem gradeItem)
                gradeLevel = gradeItem.Content?.ToString() ?? "";
                
            string assignedTeacher = "";
            if (FindName("CmbClassTeacher") is ComboBox cmbTeacher && cmbTeacher.SelectedItem is ComboBoxItem teacherItem)
                assignedTeacher = teacherItem.Content?.ToString() ?? "";

            if (string.IsNullOrEmpty(sectionName) || string.IsNullOrEmpty(gradeLevel))
            {
                MessageBox.Show("Please enter the Section Name and Grade Level.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var updatedClassroom = new Classroom
            {
                ClassId = _editingClassroom?.ClassId ?? $"CLS-{DateTime.Now.Ticks.ToString().Substring(10)}",
                SectionName = sectionName,
                GradeLevel = gradeLevel,
                AssignedTeacher = assignedTeacher,
                StudentsCount = StudentsList.Count(s => s.ClassName == sectionName)
            };

            if (_editingClassroom != null)
            {
                string query = "UPDATE Classes SET SectionName=@sec, GradeLevel=@g, AssignedTeacher=@t, StudentsCount=@c WHERE ClassId=@id";
                DatabaseHelper.ExecuteNonQuery(query,
                    new MySqlParameter("@sec", updatedClassroom.SectionName), new MySqlParameter("@g", updatedClassroom.GradeLevel),
                    new MySqlParameter("@t", updatedClassroom.AssignedTeacher), new MySqlParameter("@c", updatedClassroom.StudentsCount),
                    new MySqlParameter("@id", updatedClassroom.ClassId));
                MessageBox.Show("Class updated successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            else
            {
                string query = "INSERT INTO Classes (ClassId, SectionName, GradeLevel, AssignedTeacher, StudentsCount) VALUES (@id, @sec, @g, @t, @c)";
                DatabaseHelper.ExecuteNonQuery(query,
                    new MySqlParameter("@id", updatedClassroom.ClassId), new MySqlParameter("@sec", updatedClassroom.SectionName),
                    new MySqlParameter("@g", updatedClassroom.GradeLevel), new MySqlParameter("@t", updatedClassroom.AssignedTeacher),
                    new MySqlParameter("@c", updatedClassroom.StudentsCount));
                MessageBox.Show("Class added successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            
            LoadDataFromDatabase();
            
            if (FindName("AddClassModal") is Grid modal) modal.Visibility = Visibility.Collapsed;
        }
        
        private void ViewClassStudents_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.DataContext is Classroom classroom)
            {
                if (FindName("TxtViewClassTitle") is TextBlock txtTitle)
                    txtTitle.Text = $"Students in {classroom.GradeLevel} - {classroom.SectionName}";
                    
                if (FindName("ClassStudentsDataGrid") is DataGrid studentsGrid)
                {
                    var classStudents = StudentsList.Where(s => s.ClassName == classroom.SectionName).ToList();
                    studentsGrid.ItemsSource = classStudents;
                }
                
                if (FindName("ViewClassStudentsModal") is Grid modal) modal.Visibility = Visibility.Visible;
            }
        }

        private void CloseViewClassStudentsModal_Click(object sender, RoutedEventArgs e)
        {
            if (FindName("ViewClassStudentsModal") is Grid modal) modal.Visibility = Visibility.Collapsed;
        }

        private void CloseViewClassStudentsModal_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (FindName("ViewClassStudentsModal") is Grid modal) modal.Visibility = Visibility.Collapsed;
        }

       
        private string _currentReportCategory = "Students";

        private void RbReportCategory_Checked(object sender, RoutedEventArgs e)
        {
            if (sender is RadioButton rb && rb.IsChecked == true)
            {
                _currentReportCategory = rb.Content.ToString() ?? "Students";
                
                if (FindName("TxtReportTableTitle") is TextBlock title)
                    title.Text = $"{_currentReportCategory} Data";
                
                if (FindName("ReportsDataGrid") is DataGrid dataGrid)
                {
                    if (_currentReportCategory == "Students") dataGrid.ItemsSource = StudentsList;
                    else if (_currentReportCategory == "Teachers") dataGrid.ItemsSource = TeachersList;
                    else if (_currentReportCategory == "Enrollments") dataGrid.ItemsSource = EnrollmentsList;
                }
            }
        }

        private void ExportToExcel_Click(object sender, RoutedEventArgs e)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog
            {
                Filter = "Excel Files (*.xlsx)|*.xlsx",
                DefaultExt = "xlsx",
                FileName = $"ICS_{_currentReportCategory}_Report_{DateTime.Now:yyyyMMdd}"
            };

            if (saveFileDialog.ShowDialog() == true)
            {
                try
                {
                    using (var package = new ExcelPackage())
                    {
                        var dataSheet = package.Workbook.Worksheets.Add("Data Report");
                        
                        try 
                        {
                            string logoPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Assets", "school-logo.png");
                            if (File.Exists(logoPath))
                            {
                                var picture = dataSheet.Drawings.AddPicture("Logo", new FileInfo(logoPath));
                                picture.SetPosition(0, 5, 0, 5);
                                picture.SetSize(110, 110);
                            }
                        } 
                        catch { /* Ignore if image fails */ }

                        dataSheet.Cells["B2"].Value = "IBALON CENTRAL SCHOOL";
                        dataSheet.Cells["B2"].Style.Font.Bold = true;
                        dataSheet.Cells["B2"].Style.Font.Size = 16;
                        dataSheet.Cells["B2"].Style.Font.Color.SetColor(System.Drawing.ColorTranslator.FromHtml("#800000"));

                        dataSheet.Cells["B3"].Value = $"{_currentReportCategory} Report";
                        dataSheet.Cells["B3"].Style.Font.Italic = true;
                        dataSheet.Cells["B3"].Style.Font.Color.SetColor(System.Drawing.Color.Gray);
                        
                        dataSheet.Cells["B4"].Value = $"Generated on: {DateTime.Now:MMMM dd, yyyy HH:mm}";
                        
                        int startRow = 6;
                        
                        System.Collections.IEnumerable list = null;
                        Type itemType = null;
                        System.Drawing.Color headerColor = System.Drawing.ColorTranslator.FromHtml("#9E2A2B");

                        if (_currentReportCategory == "Students")
                        {
                            list = StudentsList;
                            itemType = typeof(Student);
                        }
                        else if (_currentReportCategory == "Teachers")
                        {
                            list = TeachersList;
                            itemType = typeof(Teacher);
                        }
                        else if (_currentReportCategory == "Enrollments")
                        {
                            list = EnrollmentsList;
                            itemType = typeof(Enrollment);
                        }

                        if (itemType != null && list != null)
                        {
                            var properties = itemType.GetProperties();
                            for (int i = 0; i < properties.Length; i++)
                            {
                                dataSheet.Cells[startRow, i + 1].Value = properties[i].Name;
                            }

                            using (var range = dataSheet.Cells[startRow, 1, startRow, properties.Length])
                            {
                                range.Style.Font.Bold = true;
                                range.Style.Font.Color.SetColor(System.Drawing.Color.White);
                                range.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                                range.Style.Fill.BackgroundColor.SetColor(headerColor);
                                range.AutoFilter = true;
                            }

                            int row = startRow + 1;
                            foreach (var item in list)
                            {
                                for (int i = 0; i < properties.Length; i++)
                                {
                                    dataSheet.Cells[row, i + 1].Value = properties[i].GetValue(item)?.ToString();
                                }
                                
                                if (row % 2 == 0)
                                {
                                    using (var range = dataSheet.Cells[row, 1, row, properties.Length])
                                    {
                                        range.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                                        range.Style.Fill.BackgroundColor.SetColor(System.Drawing.ColorTranslator.FromHtml("#F9EBEA"));
                                    }
                                }
                                row++;
                            }
                        }
                        
                        dataSheet.Cells[dataSheet.Dimension.Address].AutoFitColumns();
                        
                        int endRow = dataSheet.Dimension.End.Row + 2;
                        dataSheet.Cells[endRow, 1].Value = "Prepared by:";
                        dataSheet.Cells[endRow, 1].Style.Font.Bold = true;
                        
                        dataSheet.Cells[endRow + 3, 1].Value = _username;
                        dataSheet.Cells[endRow + 3, 1].Style.Font.Bold = true;
                        dataSheet.Cells[endRow + 4, 1].Value = _role;
                        
                        var graphSheet = package.Workbook.Worksheets.Add("Analytics View");
                        var chart = graphSheet.Drawings.AddChart("DataChart", eChartType.ColumnClustered);
                        chart.Title.Text = $"{_currentReportCategory} Distribution";
                        chart.SetPosition(1, 0, 1, 0);
                        chart.SetSize(600, 400);

                        int dataCount = 0;
                        
                        if (_currentReportCategory == "Students" && StudentsList.Any())
                        {
                            var groups = StudentsList.GroupBy(x => x.Grade).ToList();
                            int r = 1;
                            foreach(var g in groups) { graphSheet.Cells[r, 10].Value = g.Key; graphSheet.Cells[r, 11].Value = g.Count(); r++; }
                            dataCount = groups.Count;
                        }
                        else if (_currentReportCategory == "Teachers" && TeachersList.Any())
                        {
                            var groups = TeachersList.GroupBy(x => x.Subject).ToList();
                            int r = 1;
                            foreach(var g in groups) { graphSheet.Cells[r, 10].Value = g.Key; graphSheet.Cells[r, 11].Value = g.Count(); r++; }
                            dataCount = groups.Count;
                        }
                        else if (_currentReportCategory == "Enrollments" && EnrollmentsList.Any())
                        {
                            var groups = EnrollmentsList.GroupBy(x => x.Course).ToList();
                            int r = 1;
                            foreach(var g in groups) { graphSheet.Cells[r, 10].Value = g.Key; graphSheet.Cells[r, 11].Value = g.Count(); r++; }
                            dataCount = groups.Count;
                        }

                        if (dataCount > 0)
                        {
                            var series = chart.Series.Add(graphSheet.Cells[1, 11, dataCount, 11], graphSheet.Cells[1, 10, dataCount, 10]);
                            series.Header = "Count";
                        }
                        
                        FileInfo fi = new FileInfo(saveFileDialog.FileName);
                        package.SaveAs(fi);
                        
                        MessageBox.Show("Excel Report generated successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"An error occurred while generating the report:\n{ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }
    }

    
    public class Student
    {
        public int StudentId { get; set; }
        public string Name { get; set; } = string.Empty;
        public string Email { get; set; } = string.Empty;
        public string Grade { get; set; } = string.Empty;
        public string ClassName { get; set; } = string.Empty;
        public string EnrollmentDate { get; set; } = string.Empty;
        public string Status { get; set; } = string.Empty;
    }

    public class Teacher
    {
        public int TeacherId { get; set; }
        public string Name { get; set; } = string.Empty;
        public string Email { get; set; } = string.Empty;
        public string Subject { get; set; } = string.Empty;
        public string Department { get; set; } = string.Empty;
        public string HireDate { get; set; } = string.Empty;
        public string Status { get; set; } = string.Empty;
    }

    public class Enrollment
    {
        public string EnrollmentId { get; set; } = string.Empty;
        public string StudentName { get; set; } = string.Empty;
        public string Course { get; set; } = string.Empty;
        public string EnrollmentDate { get; set; } = string.Empty;
        public string Status { get; set; } = string.Empty;

        
        public string SchoolYear { get; set; } = string.Empty;
        public string LearnerClassification { get; set; } = string.Empty;
        public string PsaBirthCertNo { get; set; } = string.Empty;
        public string Lrn { get; set; } = string.Empty;
        
        public string FirstName { get; set; } = string.Empty;
        public string LastName { get; set; } = string.Empty;
        public string MiddleName { get; set; } = string.Empty;
        public string ExtensionName { get; set; } = string.Empty;
        
        public string DateOfBirth { get; set; } = string.Empty;
        public string Sex { get; set; } = string.Empty;
        public string Age { get; set; } = string.Empty;
        public string IsIndigenous { get; set; } = "No";
        public string MotherTongue { get; set; } = string.Empty;
        
        public string FatherLastName { get; set; } = string.Empty;
        public string FatherFirstName { get; set; } = string.Empty;
        public string FatherMiddleName { get; set; } = string.Empty;
        
        public string MotherLastName { get; set; } = string.Empty;
        public string MotherFirstName { get; set; } = string.Empty;
        public string MotherMiddleName { get; set; } = string.Empty;
        
        public string GuardianLastName { get; set; } = string.Empty;
        public string GuardianFirstName { get; set; } = string.Empty;
        public string GuardianMiddleName { get; set; } = string.Empty;
        
        public string TelephoneNo { get; set; } = string.Empty;
        public string CellphoneNo { get; set; } = string.Empty;
    }
    
    public class Classroom
    {
        public string ClassId { get; set; } = string.Empty;
        public string SectionName { get; set; } = string.Empty;
        public string GradeLevel { get; set; } = string.Empty;
        public string AssignedTeacher { get; set; } = string.Empty;
        public int StudentsCount { get; set; } = 0;
    }
}
