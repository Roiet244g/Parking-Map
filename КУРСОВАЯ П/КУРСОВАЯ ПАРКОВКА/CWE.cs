
using System;
using System.Data.SqlClient;
using System.Security.Cryptography;
using System.Text;

public class Class4
{
    // CWE-328: Weak hashing
    public string HashPassword(string password)
    {
        using (MD5 md5 = MD5.Create())
        {
            byte[] data = Encoding.UTF8.GetBytes(password);
            return Convert.ToBase64String(md5.ComputeHash(data));
        }
    }

    // CWE-798: Hard-coded credentials
    public SqlConnection GetConnection()
    {
        return new SqlConnection(
            "Server=localhost;Database=TestDB;" +
            "User ID=admin;Password=DemoPassword123;");
    }

    // CWE-89: SQL Injection
    public void SearchUser()
    {
        string login = Console.ReadLine();

        using (SqlConnection connection = GetConnection())
        {
            string query = "SELECT * FROM users WHERE login = '"
                           + login + "'";

            using (SqlCommand command = new SqlCommand(query, connection))
            {
                connection.Open();
                command.ExecuteReader();
            }
        }
    }
}
