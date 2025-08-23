using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace КУРСОВАЯ_ПАРКОВКА
{
    public partial class Form3 : Form
    {
        public Form3()
        {
            InitializeComponent();
        }

        string hash;
        string[,] keepers;
        ExcelWork exc = new ExcelWork();
        public string CurrentKeeperName { get; set; }

        private void button1_Click(object sender, EventArgs e)
        {
            string login = textBox1.Text;
            string password = textBox2.Text;

            if (string.IsNullOrEmpty(login) || string.IsNullOrEmpty(password))
            {
                MessageBox.Show("Введите логин и пароль", "Внимание");
                return;
            }

            HashWork hashWork = new HashWork();
            hash = hashWork.MD5Hash(hashWork.SHA1Hash(login + password));
            string currentKeeperName = null;

            for (int i = 0; i < keepers.GetLength(0); i++)
            {
                if (hash == keepers[i, 2])
                {
                    currentKeeperName = keepers[i, 0];
                    break;
                }
            }

            if (currentKeeperName != null)
            {
                CurrentKeeperName = currentKeeperName;
                this.Close();
            }
            else
            {
                MessageBox.Show("Неверный логин или пароль", "Ошибка");
            }
        }

        private void Form3_Load(object sender, EventArgs e)
        {
            NewLoad();
        }

        private void NewLoad()
        {
            button1.Visible = true;
            button2.Visible = true;
            label2.Visible = false;
            label1.Visible = false;
            button3.Visible = false;
            dateTimePicker1.Visible = false;
            textBox4.Visible = false;
            string filePath = @"C:\Users\tagur\OneDrive\Документы\Кладовщики (курсовая).xlsx";
            keepers = exc.ReadKeeperList(filePath);
            keepers = exc.RemoveRowFromArray(keepers, 0); // Удаление первой строки
        }

        private void button2_Click(object sender, EventArgs e)
        {
            button1.Visible = false;
            button2.Visible = false;
            label2.Visible = false;
            button3.Visible = true;
            textBox4.Visible = true;
            dateTimePicker1.Visible = true;
            label1.Visible = true;

            label1.Text = "ФИО";
            label2.Text = "Приняли на работу";
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(textBox1.Text) || string.IsNullOrEmpty(textBox2.Text) ||
                string.IsNullOrEmpty(textBox4.Text))
            {
                MessageBox.Show("Введите все необходимые данные", "Внимание");
                return;
            }

            HashWork hashWork = new HashWork();
            string nameKeepers = textBox4.Text;
            string newHash = hashWork.MD5Hash(hashWork.SHA1Hash(textBox1.Text + textBox2.Text));
            DateTime dateTime = dateTimePicker1.Value;
            string exp = dateTime.ToString("dd-MM-yyyy");

            Keeper keeper = new Keeper(nameKeepers, exp, newHash);
            string filePath = @"C:\Users\tagur\OneDrive\Документы\Кладовщики (курсовая).xlsx";
            exc.WriteKeepersToExcel(filePath, keeper);

            NewLoad();
        }
        
    }
}
