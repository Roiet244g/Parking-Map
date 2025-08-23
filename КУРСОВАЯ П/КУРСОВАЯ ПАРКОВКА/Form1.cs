using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace КУРСОВАЯ_ПАРКОВКА
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
            carsList = new CarsList();

        }
           
        string fpCarOwners;
        string fpKeepers;
        string AutoPark;
        private string[,] owner;
        private string[,] parks;
        int parkSelectedIndex;
        int numberPark = -1;
        string KeeperCurrent;
        DateTime datenow = DateTime.Now;


        string currentDataTable = null;

        string comment = "";

        private void Form1_Load(object sender, EventArgs e)
        {
            NewLoad();
            dateTimePicker2.Format = DateTimePickerFormat.Custom;
            dateTimePicker2.CustomFormat = "dd:MM:yyyy HH:mm";
            dateTimePicker2.ShowUpDown = true;

            FormLoad();
        }
        private void FormLoad() 
        {
            Form3 form3 = new Form3();
            
            form3.ShowDialog();
            KeeperCurrent = form3.CurrentKeeperName;
            labelCurrentKeeper.Text = KeeperCurrent;
            label29.Text = KeeperCurrent;   
            
            if (KeeperCurrent == null)
            {
                tabControl1.Enabled = false;
            }
        }
        private void NewLoad()
        {

            if(!File.Exists(@"Файлы\Владельцы.xlsx") || !File.Exists(@"Файлы\Кладовщики.xlsx") || !File.Exists(@"Файлы\Автостоянки.xlsx"))
            {
                MessageBox.Show("Нет доступа к ним!");
            }
            else
            

            if (!string.IsNullOrEmpty(textBoxCarOwnerExcel.Text) && !string.IsNullOrEmpty(textBoxQuitWord.Text) && !string.IsNullOrEmpty(textBoxAutoParkExcel.Text))
            {
                /*
                fpCarOwners = @"Файлы\Владельцы.xlsx";
                fpKeepers = @"Файлы\Владельцы.xlsx";
                AutoPark = @"Файлы\Автостоянки.xlsx";
                */
                string[] fileNames = { "Файлы\\Автостоянки.xlsx", "Файлы\\Владельцы.xlsx", "Файлы\\Кладовщики.xlsx" };

                // Получает путь к выходной директории
                string baseDirectory = AppDomain.CurrentDomain.BaseDirectory;

                // Создает полные пути к файлам
                 fpCarOwners = Path.Combine(baseDirectory, fileNames[1]);
                 fpKeepers = Path.Combine(baseDirectory, fileNames[2]);
               AutoPark = Path.Combine(baseDirectory, fileNames[0]);
            }
            else
            {
                MessageBox.Show("Не введен путь к файлам");
            }

            //  "panelCreateOwner.Visible = false;"
            //   panelWays.Visible = false;


            ExcelWork exc = new ExcelWork();
            try
            {
                owner = exc.ReadCarOwnersAsArray(fpCarOwners);  //"C:\Users\ADMIN\OneDrive\Документы\Владельцы(курсовая).xlsx"    @"C:\Users\ADMIN\OneDrive\Документы\Владельцы(курсовая).xlsx"
                if (owner != null)
                {
                    exc.DataListString(dataGridViewCarOwner, owner);
                    LoadOwners(owner);
                }
                else
                {
                    MessageBox.Show("Ошибка с фалами владельцев!");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            


            //Открывает файл с автопарковками

            parks = exc.ReadParkingAsArray(AutoPark);
            if (parks != null)
            {
                // Заполнение DataGridView
                exc.DataListString(dataGridViewCarOwner, parks);
                parks = exc.RemoveRowFromArray(parks, 0);

                // Заполнение comboBoxPark
                comboBoxPark.Items.Clear();
                for (int i = 0; i < parks.GetLength(0); i++)
                {
                    comboBoxPark.Items.Add(parks[i, 0]);
                }
                if (comboBoxPark.Items.Count > 0)
                {
                    comboBoxPark.SelectedIndex = 0;
                }
                LoadComboBox(parks, 0);
            }
            else
            {
                MessageBox.Show("Ошибка при загрузке файла с парковками", "Ошибка!");
            }

            //Вывод кладовщиков
            string filePath = fpKeepers;
            string[,] keepers = exc.ReadKeeperList(filePath);
          
            exc.DataListString(dataGridViewCarOwner, keepers);
            keepers = exc.RemoveRowFromArray(keepers, 0);

            LoadComboBox(keepers, 0);

        }
        private void button4_Click(object sender, EventArgs e)
        {
            ExcelWork exc = new ExcelWork();
            exc.DataListString(dataGridViewCarOwner, parks);
            currentDataTable = "park";
            LoadComboBox(parks, 0);
        }
        private void LoadOwners(string[,] carOwnersData)
        {
            for (int i = 1; i < carOwnersData.GetLength(0); i++)
            {
                string ownerName = carOwnersData[i, 1];
                if (!comboBoxCarOwners.Items.Contains(ownerName))
                {
                    comboBoxCarOwners.Items.Add(ownerName);
                }
            }
            comboBoxCarOwners.SelectedIndex = 0;
        }
        CarsList carsList = null;


        private void comboBoxCarOwners_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void buttonObnovlenie_Click(object sender, EventArgs e)
        {
            NewLoad();
        }


        private void buttonCreateAuto_Click_1(object sender, EventArgs e)
        {
            string mark = textBoxMark.Text;
            string model = textBoxModel.Text;
            string carNumber = textBoxCarNumber.Text;
             
            if (!string.IsNullOrEmpty(mark) && !string.IsNullOrEmpty(model) && !string.IsNullOrEmpty(carNumber))
            {
                // Создаем новый объект Car с объединенной информацией о марке и модели

                Car newCar = new Car($"{mark} {model}", carNumber);
                carsList.AddCar(newCar);

                // Обновление DataGridView или другого элемента управления для отображения списка машин
                listBox1.Items.Add($"{mark} {model} {carNumber}"); ;


                 textBoxMark.Clear();
                 textBoxModel.Clear();
                 textBoxCarNumber.Clear();
                
                
                
            }
            else
            {
                MessageBox.Show("Введите полную информацию", "Предупреждение!");
            }
        }


        private void buttonCreateOwner_Click_1(object sender, EventArgs e)
        {
            string ownerName = textBoxSecondName.Text + " " + textBoxCarOwnerName.Text + " " + textBoxPatr.Text;
            string ownerPhone = textBoxCarOwnerPhone.Text;
            string ownerAddress = textBoxCarOwnerAddress.Text;

            if (!string.IsNullOrEmpty(ownerName) && !string.IsNullOrEmpty(ownerPhone) && !string.IsNullOrEmpty(ownerAddress))
            {
                List<Car> cars = carsList.GetCars();

                // Проверка, что хотя бы одна машина была создана
                if (cars.Count > 0)
                {
                    CarOwner newOwner = CarOwner.CreateNewOwner(ownerName, ownerPhone, ownerAddress, cars);
                    ExcelWork exc = new ExcelWork();
                    exc.WriteCarOwnerToExcel(fpCarOwners, newOwner);

                    MessageBox.Show("Новый владелец добавлен в файл");
                    listBox1.Items.Clear();
                    NewLoad();
                }
                else
                {
                    MessageBox.Show("Внесите данные об автомобиле прежде чем сохранить!", "Предупреждение");
                }
            }
            else
            {
                MessageBox.Show("Введите все данные о владельце!", "Предупреждение");
            }
        }



        private void buttonOpenCarOwnerExcel_Click_1(object sender, EventArgs e)
        {
            ExcelWork exc = new ExcelWork();
            try
            {
                string[,] owner = exc.ReadCarOwnersAsArray(fpCarOwners);  //"C:\Users\ADMIN\OneDrive\Документы\Владельцы(курсовая).xlsx"    @"C:\Users\ADMIN\OneDrive\Документы\Владельцы(курсовая).xlsx"
                if (owner != null)
                {
                    exc.DataListString(dataGridViewCarOwner, owner);
                    currentDataTable = "owner";
                    LoadComboBox(owner, 0);
                }
                else
                {
                    MessageBox.Show("No data found in the Excel file.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
        }

        private void buttonSaveWays_Click_1(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(textBoxCarOwnerExcel.Text) && !string.IsNullOrEmpty(textBoxQuitWord.Text) && !string.IsNullOrEmpty(textBoxAutoParkExcel.Text))
            {
                fpCarOwners = textBoxCarOwnerExcel.Text;
                fpKeepers = textBoxQuitWord.Text;
                AutoPark = textBoxAutoParkExcel.Text;
            }
            else
            {
                MessageBox.Show("Не введен путь к файлам");
            }
        }

        private void comboBoxCarOwners_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            comboBoxCars.Items.Clear();
            string selectedOwner = comboBoxCarOwners.SelectedItem.ToString();

            for (int i = 1; i < owner.GetLength(0); i++)
            {
                if (owner[i, 1] == selectedOwner)
                {
                    string carModel = owner[i, 5] + " " + owner[i, 6];
                    if (!comboBoxCars.Items.Contains(carModel))
                    {
                        comboBoxCars.Items.Add(carModel);
                    }
                }
            }
            comboBoxCars.SelectedIndex = 0;
        }

        private void comboBoxCars_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
        

        private void button2_Click(object sender, EventArgs e)
        {
            ExcelWork excelWork = new ExcelWork();
            string filePath = fpKeepers;
            string[,] keepers = excelWork.ReadKeeperList(filePath);
            excelWork.DataListString(dataGridViewCarOwner, keepers);
            currentDataTable = "keeper";
            LoadComboBox(keepers, 0);
        }

        private void buttonOpenForm2_Click(object sender, EventArgs e)
        {
            Form2 form2 = new Form2();
            form2.InputValue = int.Parse(parks[parkSelectedIndex, 4]);
            form2.ShowDialog();
            numberPark = form2.ReturnedNumberPark;
            label27.Text = numberPark.ToString();
        }
        string numm = "1";
        private void comboBoxPark_SelectedIndexChanged(object sender, EventArgs e)
        {
            parkSelectedIndex= comboBoxPark.SelectedIndex;
            //label27.Text = parkSelectedIndex.ToString();
            string[] ff = FindInfo(parks, comboBoxPark.SelectedItem.ToString(), 0);
            label30.Text = ff[1];
            numm = ff[1].ToString();
            numberPark = -1;
        }

        private void button3_Click(object sender, EventArgs e)
        {
            FormLoad();
        }

        private void buttonCreateReceipt_Click(object sender, EventArgs e)
        {
            try
            {
                comment = textBoxComment.Text;
                if (int.TryParse(textBoxDayCount.Text, out int daysCount) && numberPark != -1 && numberPark != -1)
                {
                    if (comboBoxCarOwners.SelectedItem != null && comboBoxPark.SelectedItem != null)
                    {
                        string[] currentOwner = null;
                        string[] currentParking = null;
                        try
                        {
                            currentOwner = FindInfo(owner, comboBoxCarOwners.SelectedItem.ToString(), 1);
                            currentParking = FindInfo(parks, comboBoxPark.SelectedItem.ToString(), 0);
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show("Ошибка при поиске информации! " + ex.Message);
                            return; // Выход из метода, если произошла ошибка
                        }

                        // Проверка на null
                        if (currentOwner == null)
                        {
                            MessageBox.Show("Информация о владельце не найдена.");
                            return; // Выход из метода, если информация не найдена
                        }
                        if (currentParking == null)
                        {
                            MessageBox.Show("Информация о парковке не найдена.");
                            return; // Выход из метода, если информация не найдена
                        }

                        int summ = 0;
                        try
                        {
                            summ = int.Parse(currentParking[7]);
                        }
                        catch
                        {
                            MessageBox.Show("Ошибка с индексом 7!");
                            return; // Выход из метода, если произошла ошибка
                        }

                        int SUMM = summ * daysCount;
                        string formattedDateTime = datenow.ToString("dd.MM.yyyy HH:mm");

                        WordWork wordWork = new WordWork("КВИТАНЦИЯШАБЛОН.docx");
                        ExcelWork excelWork = new ExcelWork();

                        Dictionary<string, string> items = new Dictionary<string, string>
                        {
                            {"<OWNERNAME>",  comboBoxCarOwners.SelectedItem.ToString()},
                            {"<OWNERADDRESS>",  currentOwner[3]},
                            { "<PHONENUMBER>",  currentOwner[2]},
                            { "<CAR>",  comboBoxCars.SelectedItem?.ToString() ?? "Не выбрано"}, // Проверка на null
                            {"<SERIES> ",  currentParking[0]},
                            {"<NNN>",   numm},
                            {"<INN>",  currentParking[5]},
                            {"<OTHERINFO>",  currentParking[6]},
                            {"<ADDPLACE>",  currentParking[2]},
                            {"<PPP>",  numberPark.ToString()},
                            {"<DATENOW>",  formattedDateTime.ToString()},
                            {"<DATEIN>",  dateTimePicker2.Value.ToString("dd.MM.yyyy")},
                            {"<DATEOUT>",  dateTimePicker2.Value.AddDays(daysCount).ToString("dd.MM.yyyy")},
                            {"<DAYCOUNT> ",  daysCount.ToString()},
                            {"<SUMM>",  SUMM.ToString()},
                            {"<KEEPERNAME>",  KeeperCurrent ?? "Не указано"}, // Проверка на null
                            {"<COMMENT>",  comment},
                        };

                        List<string> valuesList = new List<string>();
                        foreach (var kv in items)
                        {
                            valuesList.Add(kv.Value);
                        }
                        wordWork.CreateWordDocument(items);
                        excelWork.CreateQuit(valuesList, AutoPark, comboBoxPark.SelectedItem.ToString());

                        
                        numberPark = -1;
                        textBoxDayCount.Clear();
                        textBoxComment.Clear();
                        comboBoxCarOwners.SelectedIndex = 0;  
                        label27.Text = "---";   
                    }
                    else
                    {
                        MessageBox.Show("Пожалуйста, выберите владельца и парковку.");
                    }
                }
                else
                {
                    MessageBox.Show("Пожалуйста, введите корректное количество дней.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка при обработке события: " + ex.Message);
            }
        }
        private string[] FindInfo(string[,] strings, string find, int where)
        {
            string[] results = null;
            try
            {
                int rows = strings.GetLength(0);
                int cols = strings.GetLength(1);

                for (int i = 0; i < rows; i++)
                {
                    if (strings[i, where] == find)
                    {
                        results = new string[cols];
                        for (int j = where; j < cols; j++)
                        {
                            results[j] = strings[i, j];
                        }
                        break;
                    }
                }
            }
            catch (Exception e)
            {
                MessageBox.Show(e.Message);
            }

            return results;
        }

        private void button5_Click(object sender, EventArgs e)
        {
            NewLoad();
        }

        private void LoadComboBox(string[,] Data, int index)
        {
            comboBoxDel.Items.Clear();
            for (int i = 1; i < Data.GetLength(0); i++)
            {
                string Name = Data[i, index];
                if (!comboBoxDel.Items.Contains(Name))
                {
                    comboBoxDel.Items.Add(Name);
                }
            }
            comboBoxDel.SelectedIndex = 0;
        }

        private void buttonDelInfo_Click(object sender, EventArgs e)
        {
            string target = comboBoxDel.SelectedItem.ToString();
            ExcelWork exc = null;
            if (target != null)
            {
                if (currentDataTable == "park")
                {
                    exc = new ExcelWork(AutoPark);
                    exc.DeleteTargetFromExcel(target);
                }
                else if (currentDataTable == "keeper")
                {
                    exc = new ExcelWork(fpKeepers);
                    exc.DeleteTargetFromExcel(target);
                }
                else
                {
                    exc = new ExcelWork(fpCarOwners);
                    exc.DeleteTargetFromExcel(target);
                }
            }
            else
            {
                MessageBox.Show("Не выбрана цель удаления", "Предупреждение");
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            ExcelWork excelWork = new ExcelWork(AutoPark);
            excelWork.OpenAllRec(dataGridViewCarOwner);
            comboBoxDel.Items.Clear();
            comboBoxDel.SelectedItem = null; ;
        }
    }
}
