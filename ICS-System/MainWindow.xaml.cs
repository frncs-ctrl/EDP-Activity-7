using MySql.Data.MySqlClient;
using System.Data;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace ICS_System
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {

        private bool _isPasswordVisible = false;
        private bool _isSyncingPassword = false;

        public MainWindow()
        {
            InitializeComponent();
        }

        // ============ PLACEHOLDER MANAGEMENT ============
        private void Username_TextChanged(object sender, TextChangedEventArgs e)
        {
            UsernamePlaceholder.Visibility = string.IsNullOrEmpty(UsernameTextBox.Text)
                ? Visibility.Visible : Visibility.Collapsed;
            ClearFieldError(UsernameErrorText);
            HideMessages();
        }

        private void Password_Changed(object sender, RoutedEventArgs e)
        {
            if (_isSyncingPassword) return;
            _isSyncingPassword = true;
            PasswordTextBoxVisible.Text = PasswordBoxInput.Password;
            _isSyncingPassword = false;

            UpdatePasswordPlaceholder();
            ClearFieldError(PasswordErrorText);
            HideMessages();
        }

        private void PasswordVisible_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (_isSyncingPassword) return;
            _isSyncingPassword = true;
            PasswordBoxInput.Password = PasswordTextBoxVisible.Text;
            _isSyncingPassword = false;

            UpdatePasswordPlaceholder();
            ClearFieldError(PasswordErrorText);
            HideMessages();
        }

        private void UpdatePasswordPlaceholder()
        {
            string pw = _isPasswordVisible ? PasswordTextBoxVisible.Text : PasswordBoxInput.Password;
            PasswordPlaceholder.Visibility = string.IsNullOrEmpty(pw)
                ? Visibility.Visible : Visibility.Collapsed;
        }

        private void ResetEmail_TextChanged(object sender, TextChangedEventArgs e)
        {
            ResetEmailPlaceholder.Visibility = string.IsNullOrEmpty(ResetEmailTextBox.Text)
                ? Visibility.Visible : Visibility.Collapsed;
            ResetEmailErrorText.Text = "";
        }

        // ============ INPUT FOCUS (green highlight) ============
        private void Input_GotFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox tb)
                tb.BorderBrush = (SolidColorBrush)FindResource("Green500Brush");
            else if (sender is PasswordBox pb)
                pb.BorderBrush = (SolidColorBrush)FindResource("Green500Brush");
        }

        private void Input_LostFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox tb)
                tb.BorderBrush = (SolidColorBrush)FindResource("Gray300Brush");
            else if (sender is PasswordBox pb)
                pb.BorderBrush = (SolidColorBrush)FindResource("Gray300Brush");
        }

        // ============ TOGGLE PASSWORD VISIBILITY ============
        private void TogglePassword_Click(object sender, RoutedEventArgs e)
        {
            _isPasswordVisible = !_isPasswordVisible;

            if (_isPasswordVisible)
            {
                PasswordTextBoxVisible.Text = PasswordBoxInput.Password;
                PasswordBoxInput.Visibility = Visibility.Collapsed;
                PasswordTextBoxVisible.Visibility = Visibility.Visible;
                TogglePasswordBtn.Content = "🔒";
                PasswordTextBoxVisible.Focus();
            }
            else
            {
                PasswordBoxInput.Password = PasswordTextBoxVisible.Text;
                PasswordTextBoxVisible.Visibility = Visibility.Collapsed;
                PasswordBoxInput.Visibility = Visibility.Visible;
                TogglePasswordBtn.Content = "👁";
                PasswordBoxInput.Focus();
            }
            UpdatePasswordPlaceholder();
        }

        // ============ LOGIN ============
        private void LoginButton_Click(object sender, RoutedEventArgs e)
        {
            HideMessages();

            string username = UsernameTextBox.Text.Trim();
            string password = _isPasswordVisible
                ? PasswordTextBoxVisible.Text.Trim()
                : PasswordBoxInput.Password.Trim();

            // Client-side validation
            bool isValid = true;

            if (string.IsNullOrEmpty(username))
            {
                ShowFieldError(UsernameErrorText, "Please enter your username or email.");
                isValid = false;
            }
            if (string.IsNullOrEmpty(password))
            {
                ShowFieldError(PasswordErrorText, "Please enter your password.");
                isValid = false;
            }
            if (!isValid) return;

            // Disable button (loading state)
            LoginButton.IsEnabled = false;

            // Simulate authentication delay
            var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(1200) };
            timer.Tick += (s, args) =>
            {
                timer.Stop();
                LoginButton.IsEnabled = true;

                var account = AuthenticateUser(username, password);

                if (account != null)
                {
                    SuccessText.Text = $"Login successful! Welcome, {account.Role}. Redirecting...";
                    SuccessBorder.Visibility = Visibility.Visible;
                    ErrorBorder.Visibility = Visibility.Collapsed;

                    // Open Dashboard after short delay
                    var redirectTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(1500) };
                    redirectTimer.Tick += (s2, a2) =>
                    {
                        redirectTimer.Stop();
                        var dashboard = new DashboardWindow(account.Username, account.Role);
                        dashboard.Show();
                        this.Close();
                    };
                    redirectTimer.Start();
                }
                else
                {
                    ErrorText.Text = "Invalid username or password. Please try again.";
                    ErrorBorder.Visibility = Visibility.Visible;
                    SuccessBorder.Visibility = Visibility.Collapsed;
                }
            };
            timer.Start();
        }

        // ============ AUTHENTICATION ============
        private UserAccount? AuthenticateUser(string input, string password)
        {
            string query = "SELECT Username, Email, Password, Role FROM Users WHERE (Username = @input OR Email = @input) AND Password = @password";
            var parameters = new[]
            {
                new MySqlParameter("@input", input),
                new MySqlParameter("@password", password)
            };

            var dataTable = DatabaseHelper.ExecuteQuery(query, parameters);

            if (dataTable != null && dataTable.Rows.Count > 0)
            {
                var row = dataTable.Rows[0];
                return new UserAccount(
                    row["Username"].ToString(),
                    row["Email"].ToString(),
                    row["Password"].ToString(),
                    row["Role"].ToString()
                );
            }
            return null;
        }

        // ============ FIELD ERROR HELPERS ============
        private static void ShowFieldError(TextBlock errorBlock, string message)
        {
            errorBlock.Text = message;
        }

        private static void ClearFieldError(TextBlock errorBlock)
        {
            errorBlock.Text = "";
        }

        private void HideMessages()
        {
            ErrorBorder.Visibility = Visibility.Collapsed;
            SuccessBorder.Visibility = Visibility.Collapsed;
        }

        // ============ FORGOT PASSWORD MODAL ============
        private void ForgotPassword_Click(object sender, RoutedEventArgs e)
        {
            ForgotModal.Visibility = Visibility.Visible;
        }

        private void ModalClose_Click(object sender, RoutedEventArgs e)
        {
            CloseForgotModal();
        }

        private void BackToLogin_Click(object sender, RoutedEventArgs e)
        {
            CloseForgotModal();
        }

        private void ModalOverlay_MouseDown(object sender, MouseButtonEventArgs e)
        {
            CloseForgotModal();
        }

        private void CloseForgotModal()
        {
            ForgotModal.Visibility = Visibility.Collapsed;
            ResetEmailTextBox.Text = "";
            ResetEmailErrorText.Text = "";
        }

        // ============ RESET PASSWORD ============
        private void ResetButton_Click(object sender, RoutedEventArgs e)
        {
            string email = ResetEmailTextBox.Text.Trim();

            if (string.IsNullOrEmpty(email))
            {
                ResetEmailErrorText.Text = "Please enter your email address.";
                return;
            }

            if (!IsValidEmail(email))
            {
                ResetEmailErrorText.Text = "Please enter a valid email address.";
                return;
            }

            ResetEmailErrorText.Text = "";
            ResetButton.IsEnabled = false;

            var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(1500) };
            timer.Tick += (s, args) =>
            {
                timer.Stop();
                ResetButton.IsEnabled = true;

                string query = "SELECT COUNT(1) FROM Users WHERE Email = @email";
                var parameters = new[] { new MySqlParameter("@email", email) };
                var dataTable = DatabaseHelper.ExecuteQuery(query, parameters);
                
                bool exists = dataTable != null && dataTable.Rows.Count > 0 && Convert.ToInt32(dataTable.Rows[0][0]) > 0;

                if (exists)
                {
                    MessageBox.Show(
                        $"Password reset link has been sent to {email}.\nPlease check your inbox.",
                        "Reset Link Sent", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                else
                {
                    MessageBox.Show(
                        "If this email is registered, a password reset link will be sent.",
                        "Reset Link", MessageBoxButton.OK, MessageBoxImage.Information);
                }

                CloseForgotModal();
            };
            timer.Start();
        }

        private static bool IsValidEmail(string email)
        {
            return Regex.IsMatch(email, @"^[^\s@]+@[^\s@]+\.[^\s@]+$");
        }

        // ============ CONTACT ADMIN ============
        private void ContactAdmin_Click(object sender, RoutedEventArgs e)
        {
            MessageBox.Show(
                "Please contact the school administrator for assistance.\n\nEmail: admin@ibalon.edu.ph",
                "Contact Admin", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        // ============ KEYBOARD SHORTCUTS ============
        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);

            if (e.Key == Key.Escape && ForgotModal.Visibility == Visibility.Visible)
            {
                CloseForgotModal();
                e.Handled = true;
            }
            else if (e.Key == Key.Enter && ForgotModal.Visibility != Visibility.Visible)
            {
                LoginButton_Click(this, e);
                e.Handled = true;
            }
        }
    }

    // ============ USER ACCOUNT MODEL ============
    public class UserAccount
    {
        public string Username { get; }
        public string Email { get; }
        public string Password { get; }
        public string Role { get; }

        public UserAccount(string username, string email, string password, string role)
        {
            Username = username;
            Email = email;
            Password = password;
            Role = role;
        }
    }
}