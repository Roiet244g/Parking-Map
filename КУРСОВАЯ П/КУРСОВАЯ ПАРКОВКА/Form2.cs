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
    public partial class Form2 : Form
    {
        public int InputValue { get; set; }
        public int ReturnedNumberPark { get; set; }
        public Form2()
        {
            InitializeComponent();
        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
           ReturnedNumberPark = (int)dataGridView1.Rows[e.RowIndex].Cells[e.ColumnIndex].Value;
            this.DialogResult = DialogResult.OK;
            this.Close();
        }

        private void Form2_Load(object sender, EventArgs e)
        {
            int colCount = 10;
            int rowCount = InputValue / colCount;

            
            dataGridView1.Columns.Clear();
            dataGridView1.Rows.Clear();
            dataGridView1.ColumnCount = colCount;   
            dataGridView1.RowCount = rowCount;

            for (int i = 0; i < colCount; i++)
            {
                dataGridView1.Columns[i].Width = 60; // Устанавливаем ширину столбцов
            }

            // Устанавливаем фиксированную высоту строк
            for (int i = 0; i < rowCount; i++)
            {
                dataGridView1.Rows[i].Height = 40; // Устанавливаем высоту строк
            }

            int ind = 1;
            for (int i = 0; i < rowCount; i++)
            {
                for (int j = 0; j < colCount; j++)
                {
                    dataGridView1.Rows[i].Cells[j].Value = ind;
                    ind++;
                }
            }
        }
    }
}
