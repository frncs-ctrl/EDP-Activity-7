using System;
using System.Data;
using MySql.Data.MySqlClient;
using System.Windows;

namespace ICS_System
{
    public class DatabaseHelper // This class is responsible for handling all database operations
    {
        
        private static readonly string ConnectionString = "Server=localhost;Database=school_management_system;User ID=root;Password=;";

        public static MySqlConnection GetConnection()
        {
            return new MySqlConnection(ConnectionString);
        }

        public static bool TestConnection()
        {
            try
            {
                using var connection = GetConnection(); //Method that returns a new MYSQL connection object
                connection.Open();
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Database connection failed: {ex.Message}\n\nPlease ensure XAMPP is running and the database 'school_management_system' has been created.", "Database Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return false;
            }
        }

        
        public static int ExecuteNonQuery(string query, params MySqlParameter[] parameters)
        {
            try
            {
                using var connection = GetConnection();//create connection using getconnection method
                using var command = new MySqlCommand(query, connection);
                if (parameters != null)
                {
                    command.Parameters.AddRange(parameters);
                }

                connection.Open();
                return command.ExecuteNonQuery();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error executing query: {ex.Message}", "Database Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return 0;
            }
        }

        
        public static DataTable ExecuteQuery(string query, params MySqlParameter[] parameters)
        {
            var dataTable = new DataTable();
            try
            {
                using var connection = GetConnection();
                using var command = new MySqlCommand(query, connection);
                if (parameters != null)
                {
                    command.Parameters.AddRange(parameters);
                }

                using var adapter = new MySqlDataAdapter(command);
                adapter.Fill(dataTable);//show error message if data retrival fails
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error fetching data: {ex.Message}", "Database Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            return dataTable;//Return the filled DataTable
        }
    }
}
