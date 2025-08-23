using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net.Http.Headers;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using КУРСОВАЯ_ПАРКОВКА;
using Excel = Microsoft.Office.Interop.Excel;
using Word = Microsoft.Office.Interop.Word;


namespace КУРСОВАЯ_ПАРКОВКА
{
    
    public abstract class Document
    {
        public string FilePath { get; set; }

        public Document(string filePath)
        {
            FilePath = filePath;
        }

        public abstract void OpenDocument();
        public abstract void SaveDocument();
        public abstract void CloseDocument();
    }
    public class WordWork : Document
    {
        private FileInfo _fileInfo;
        private Word.Application app = null;
        //private string _filePath;

        public WordWork(string filePath) : base(filePath)
        {
            if (File.Exists(filePath))
            {
                _fileInfo = new FileInfo(filePath);
                //_filePath = filePath;
            }
            else
            {
                throw new ArgumentException("Файл шаблона Word не найден");
            }
        }
        /*
        public bool CreateWordDocument1(Dictionary<string, string> items)
        {
            try
            {
                app = new Word.Application();
                Object missing = Type.Missing;

                // Получаем путь к папке "Мои документы"
                string documentsPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                string targetFilePath = Path.Combine(documentsPath, "Квитанции парковки.docx");

                Word.Document doc;

                // Проверяем существование файла
                if (File.Exists(targetFilePath))
                {
                    doc = app.Documents.Open(targetFilePath);
                }
                else
                {
                    doc = app.Documents.Add();
                }

                foreach (var item in items)
                {
                    // Перемещаем курсор в начало документа
                    app.Selection.HomeKey(Word.WdUnits.wdStory);

                    // Вставляем шаблон в начало документа
                    Word.Range range = doc.Content;
                    range.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                    range.InsertFile(_templateFilePath);

                    // Заменяем поля в шаблоне
                    Word.Find find = app.Selection.Find;
                    find.Text = item.Key;
                    find.Replacement.Text = item.Value;

                    Object wrap = Word.WdFindWrap.wdFindContinue;
                    Object replace = Word.WdReplace.wdReplaceAll;

                    find.Execute(FindText: Type.Missing,
                        MatchCase: false,
                        MatchWholeWord: false,
                        MatchWildcards: false,
                        MatchSoundsLike: missing,
                        MatchAllWordForms: false,
                        Forward: true,
                        Wrap: wrap,
                        Format: false,
                        ReplaceWith: missing,
                        Replace: replace);

                    // Добавляем разрыв страницы после каждой квитанции
                    app.Selection.InsertBreak(Word.WdBreakType.wdPageBreak);
                }

                // Сохраняем изменения в целевой файл
                doc.SaveAs2(targetFilePath);

                doc.Close(false, missing, missing);

                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка в методе класса");
                return false;
            }
            finally
            {
                CloseDocument();
            }
        } */
        public bool CreateWordDocument(Dictionary<string, string> items)
        {
            try
            {
                app = new Word.Application();
                Object _file = _fileInfo.FullName;
                Object missing = Type.Missing;

                app.Documents.Open(_file);

                foreach (var item in items)
                {
                    Word.Find find = app.Selection.Find;
                    find.Text = item.Key;
                    find.Replacement.Text = item.Value;

                    Object wrap = Word.WdFindWrap.wdFindContinue;
                    Object replace = Word.WdReplace.wdReplaceAll;

                    find.Execute(FindText: Type.Missing,
                        MatchCase: false,
                        MatchWholeWord: false,
                        MatchWildcards: false,
                        MatchSoundsLike: missing,
                        MatchAllWordForms: false,
                        Forward: true,
                        Wrap: wrap,
                        Format: false,
                        ReplaceWith: missing,
                        Replace: replace);
                }

                using (SaveFileDialog saveFileDialog = new SaveFileDialog())
                {
                    saveFileDialog.Filter = "Word Documents (*.docx)|*.docx";
                    saveFileDialog.Title = "Сохранение файла";
                    saveFileDialog.FileName = DateTime.Now.ToString("ddMM HHmm") + _fileInfo.Name;

                    if (saveFileDialog.ShowDialog() == DialogResult.OK)
                    {
                        Object newFileName = saveFileDialog.FileName;
                        app.ActiveDocument.SaveAs2(newFileName);
                    }
                }

                app.ActiveDocument.Close();

                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка в методе класса: " + ex.Message);
                // Логирование исключения
                return false;
            }
            finally
            {
                CloseDocument();
            }
        }
        public override void OpenDocument()
        {
            // Реализация метода для открытия документа Word
            MessageBox.Show("");
        }

        public override void SaveDocument()
        {
            // Реализация метода для сохранения документа Word
            MessageBox.Show("");
        }

        public override void CloseDocument()
        {
            if (app != null)
            {
                app.Quit();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(app);
                app = null;
            }
        }
    }

    public class ExcelWork : Document
    {
        private Excel.Application app = null;
        private Excel.Workbook workbook = null;
        private Excel.Worksheet ws = null;
        private FileInfo _fileInfo;
        private string _filePath;

        public ExcelWork(string filePath = null) : base(filePath ?? string.Empty)
        {
            if (!string.IsNullOrEmpty(filePath))
            {
                if (File.Exists(filePath))
                {
                    _fileInfo = new FileInfo(filePath);
                    _filePath = filePath;
                }
                else
                {
                    throw new FileNotFoundException("Файл Excel не найден", filePath);
                }
            }
        }

        public override void OpenDocument()
        {
            if (string.IsNullOrEmpty(FilePath))
            {
                throw new InvalidOperationException("File path is not set.");
            }

            app = new Excel.Application();
            workbook = app.Workbooks.Open(FilePath);
            ws = workbook.Worksheets[1];
            
        }

        public override void SaveDocument()
        {
            if (workbook != null)
            {
                workbook.Save();
                
            }
        }

        public override void CloseDocument()
        {
            if (workbook != null)
            {
                workbook.Close();
                app.Quit();
               
            }
        }
        

        

        public string[,] RemoveRowFromArray(string[,] array, int rowToRemove)
        {
            if (rowToRemove < 0 || rowToRemove >= array.GetLength(0))
            {
                throw new ArgumentOutOfRangeException(nameof(rowToRemove), "Row index is out of range.");
            }

            int newRowCount = array.GetLength(0) - 1;
            int colCount = array.GetLength(1);

            string[,] newArray = new string[newRowCount, colCount];

            int newRowIndex = 0;
            for (int i = 0; i < array.GetLength(0); i++)
            {
                if (i != rowToRemove)
                {
                    for (int j = 0; j < colCount; j++)
                    {
                        newArray[newRowIndex, j] = array[i, j];
                    }
                    newRowIndex++;
                }
            }

            return newArray;
        }

        public void DataListString(DataGridView dataGridView, string[,] list)
        {
            dataGridView.Rows.Clear();
            dataGridView.Columns.Clear();

            if (list != null)
            {
                int rowCount = list.GetLength(0);
                int colCount = list.GetLength(1);

                // Устанавливает количество столбцов
                dataGridView.ColumnCount = colCount;

                // Устанавливает названия столбцов из первой строки массива
                for (int i = 0; i < colCount; i++)
                {
                    dataGridView.Columns[i].Name = list[0, i];
                    dataGridView.Columns[i].HeaderText = list[0, i]; // Устанавливает заголовок столбца
                }

                // Удаляет первую строку, содержащую заголовки
                list = RemoveRowFromArray(list, 0);

                // Добавляет данные в DataGridView
                for (int i = 0; i < rowCount - 1; i++)
                {
                    dataGridView.Rows.Add();
                    for (int j = 0; j < colCount; j++)
                    {
                        dataGridView.Rows[i].Cells[j].Value = list[i, j];
                    }
                }
            }

            
            dataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
        }




        public string[,] ReadParkingAsArray(string way)
        {
            string filePath = way;
            List<string[]> combinedData = new List<string[]>();


            try
            {
               app = new Excel.Application();
                workbook = app.Workbooks.Open(filePath);
                ws = workbook.Worksheets["all"]; 

                Excel.Range usedRange = ws.UsedRange;
                int rows = usedRange.Rows.Count;
                int cols = usedRange.Columns.Count;


                string[,] data = new string[rows, cols];


                for (int row = 1; row <= rows; row++)
                {
                    for (int col = 1; col <= cols; col++)
                    {
                        data[row - 1, col - 1] = usedRange.Cells[row, col].Text;
                    }
                }

                return data;
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
                return null;
            }
            finally
            {
                CloseExcelObjects();
            }
        }



        private void ReleaseComObject(object obj)
        {
            if (obj != null)
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(obj);
                obj = null;
            }
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        private void CloseExcelObjects()
        {
            if (ws != null)
            {
                ReleaseComObject(ws);
                ws = null;
            }
            if (workbook != null)
            {
                workbook.Close(false);
                ReleaseComObject(workbook);
                workbook = null;
            }
            if (app != null)
            {
                app.Quit();
                ReleaseComObject(app);
                app = null;
            }
        }

        public void CloseAllExcelObjects()
        {
            CloseExcelObjects();
        }

        public void WriteCarOwnerToExcel(string filePath, CarOwner carOwner)
        {
            try
            {
                app = new Excel.Application();
                workbook = app.Workbooks.Open(filePath);

                // Определяет максимальный текущий ID владельца
                ws = workbook.Worksheets["owner"];
                Excel.Range ownerUsedRange = ws.UsedRange;
                int ownerRowCount = ownerUsedRange.Rows.Count;
                string maxOwnerId = ownerRowCount > 1 ? ws.Cells[ownerRowCount, 1].Text : "0";
                if (!int.TryParse(maxOwnerId, out int newOwnerId))
                {
                    throw new FormatException($"Invalid owner ID format: {maxOwnerId}");
                }
                newOwnerId++;
                carOwner.Id = newOwnerId.ToString();

                // Записывает данные владельца в лист "owner"
                int ownerRowIndex = ownerRowCount + 1;
                ws.Cells[ownerRowIndex, 1].Value2 = carOwner.Id;
                ws.Cells[ownerRowIndex, 2].Value2 = carOwner.Name;
                ws.Cells[ownerRowIndex, 3].Value2 = carOwner.PhoneNumber;
                ws.Cells[ownerRowIndex, 4].Value2 = carOwner.Address;

                // Записывает данные машин в лист "cars"
                ws = workbook.Worksheets["cars"];
                int carRowIndex = ws.UsedRange.Rows.Count + 1;
                foreach (var car in carOwner.Cars)
                {
                    car.Id = carRowIndex.ToString(); // ID машины равен номеру строки в формате строки
                    car.OwnerId = carOwner.Id; // ID владельца
                    ws.Cells[carRowIndex, 1].Value2 = car.Id;
                    ws.Cells[carRowIndex, 2].Value2 = car.OwnerId;
                    ws.Cells[carRowIndex, 3].Value2 = car.CarInfo;
                    ws.Cells[carRowIndex, 4].Value2 = car.CarNumber;
                    carRowIndex++;
                }

                workbook.Save();
            }
            catch (Exception ex)
            {
                // Логирование ошибки
                System.Diagnostics.Debug.WriteLine($"Error: {ex.Message}");
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                CloseExcelObjects();
            }
        }
        public string[,] ReadCarOwnersAsArray(string way)
        {
            string filePath = way;
            List<string[]> combinedData = new List<string[]>();
            Dictionary<string, string[]> owners = new Dictionary<string, string[]>();

            try
            {
                app = new Excel.Application();
                workbook = app.Workbooks.Open(filePath);

                // Читает данные владельцев из листа "owner"
                Worksheet ownerSheet = workbook.Worksheets["owner"];
                Range ownerUsedRange = ownerSheet.UsedRange;
                int ownerRowCount = ownerUsedRange.Rows.Count;

                // Читает данные владельцев
                for (int i = 2; i <= ownerRowCount; i++)
                {
                    string ownerId = ownerSheet.Cells[i, 1].Text;
                    string ownerName = ownerSheet.Cells[i, 2].Text;
                    string phoneNumber = ownerSheet.Cells[i, 3].Text;
                    string address = ownerSheet.Cells[i, 4].Text;

                    string[] ownerInfo = new string[] { ownerId, ownerName, phoneNumber, address };
                    owners[ownerId] = ownerInfo;
                }

                // Читает данные машин из листа "cars"
                Excel.Worksheet carSheet = workbook.Worksheets["cars"];
                Excel.Range carUsedRange = carSheet.UsedRange;
                int carRowCount = carUsedRange.Rows.Count;

                // Добавляет заголовки
                string[] headers = new string[] { "Owner ID", "Name", "Phone Number", "Address", "Car ID", "Car" };
                combinedData.Add(headers);

                // Читает данные машин и объединяем с данными владельцев
                for (int i = 2; i <= carRowCount; i++)
                {
                    string carId = carSheet.Cells[i, 1].Text;
                    string ownerId = carSheet.Cells[i, 2].Text;
                    string mark = carSheet.Cells[i, 3].Text;
                    string model = carSheet.Cells[i, 4].Text;
                    string carNumber = carSheet.Cells[i, 5].Text;

                    if (owners.TryGetValue(ownerId, out string[] ownerInfo))
                    {
                        string carInfo = $"{mark} {model}";
                        string[] combinedInfo = new string[] { ownerId, ownerInfo[1], ownerInfo[2], ownerInfo[3], carId, carInfo, carNumber };
                        combinedData.Add(combinedInfo);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка!");
            }
            finally
            {
                CloseExcelObjects();
            }

            // Преобразуем список массивов строк в двумерный массив
            string[,] result = new string[combinedData.Count, 7];
            for (int i = 0; i < combinedData.Count; i++)
            {
                for (int j = 0; j < combinedData[i].Length; j++)
                {
                    result[i, j] = combinedData[i][j];
                }
            }

            return result;
        }
        public string[,] ReadKeeperList(string filePath)
        {
            string[,] result = null;
            try
            {
                app = new Excel.Application();
                workbook = app.Workbooks.Open(filePath);
                Worksheet worksheetKeepers = workbook.Worksheets[1];
                Range usedRange = worksheetKeepers.UsedRange;

                int colCount = usedRange.Columns.Count;
                int rowCount = usedRange.Rows.Count;
                
                result = new string[rowCount, colCount];

                for (int i = 0; i < rowCount; i++)
                {
                    for (int j = 0; j < colCount; j++)
                    {
                        result[i, j] = worksheetKeepers.Cells[i+1, j+1].Text;
                    }
                }

            }
            catch (Exception ex) 
            {
                MessageBox.Show(ex.Message, "Ошибка!");
            }
             
            finally
            {

                CloseExcelObjects();
            }
            return result;
        }
        public void WriteKeepersToExcel(string filePath, Keeper keeper)
        {
            try
            {
                app = new Excel.Application();
                workbook = app.Workbooks.Open(filePath);

              
                ws = workbook.Worksheets[1];
                Excel.Range ownerUsedRange = ws.UsedRange;
                int keeperRowCount = ownerUsedRange.Rows.Count;
                
              
                // Записывает данные keeper в лист "owner"
                int ownerRowIndex = keeperRowCount + 1;
                ws.Cells[ownerRowIndex, 1].Value2 = keeper.Name;
                ws.Cells[ownerRowIndex, 2].Value2 = keeper.Experience;
                ws.Cells[ownerRowIndex, 3].Value2 = keeper.Hash;
                

                

                workbook.Save();
            }
            catch (Exception ex)
            {
               
                System.Diagnostics.Debug.WriteLine($"Error: {ex.Message}");
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                CloseExcelObjects();
            }
        }

        public void CreateQuit(List<string> valuesList, string filePath, string park)
        {
            try
            {
                app = new Excel.Application();
                workbook = app.Workbooks.Open(filePath);
                ws = workbook.Worksheets[park];

                Excel.Range usedRange = ws.UsedRange;
                int newRow = usedRange.Rows.Count + 1;

                // Вставить данные из списка в новую строку
                for (int i = 0; i < valuesList.Count; i++)
                {
                    ws.Cells[newRow, i + 1].Value2 = valuesList[i];
                }

                // Переприсвоить ws для работы с листом "all"
                ws = workbook.Worksheets["all"];
                Excel.Range uRange = ws.UsedRange;
                int rowCountAll = uRange.Rows.Count;
                for (int i = 1; i <= rowCountAll; i++) // Индексация начинается с 1
                {
                    if (ws.Cells[i, 1].Value2?.ToString() == park) // Используем Value2 и проверяем на null
                    {
                        if (int.TryParse(ws.Cells[i, 2].Value2?.ToString(), out int num))
                        {
                            ws.Cells[i, 2].Value2 = num + 1;
                        }
                        else
                        {
                            throw new FormatException("Значение в ячейке не является целым числом.");
                        }
                        break; // Выход из цикла после нахождения и увеличения значения
                    }
                }

                // Сохранение изменений
                workbook.Save();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка при сохранении квитанции");
            }
            finally
            {
                CloseExcelObjects();
            }
        }

        public bool DeleteTargetFromExcel(string target)
        {
            try
            {
                app = new Excel.Application();
                workbook = app.Workbooks.Open(_filePath);
                ws = workbook.Worksheets[1];

                try
                {
                    Excel.Range usedRange = ws.UsedRange;
                    for (int i = 1; i <= usedRange.Rows.Count; i++)
                    {
                        for (int j = 1; j <= usedRange.Columns.Count; j++)
                        {
                            if (usedRange.Cells[i, j].Value2 != null && usedRange.Cells[i, j].Value2.ToString().Contains(target))
                            {
                                usedRange.Cells[i, 1].EntireRow.Delete(Type.Missing);
                                break;
                            }
                        }
                    }
                }
                catch (Exception ex) { MessageBox.Show("Error with method " + ex.Message, "Ошибка в методе DeleteTargetFromExcel"); }
               workbook.Save();
                return true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка в методе DeleteTargetFromExcel");
                return false;
            }
            finally
            {
                CloseExcelObjects();
            }
        }

        public void OpenAllRec(DataGridView dgv)
        {
            app = new Excel.Application();
            workbook = app.Workbooks.Open(_filePath);
            List<string> list = new List<string>();

            try
            {
                // Обработка листа 2
                ws = workbook.Worksheets[2];
                Excel.Range usedRange = ws.UsedRange;
                int rowCount = usedRange.Rows.Count;
                int columnCount = usedRange.Columns.Count;
                for (int i = 1; i <= rowCount; i++)
                {
                    string rowData = "";
                    for (int j = 1; j <= columnCount; j++)
                    {
                        if (usedRange.Cells[i, j].Value2 != null)
                        {
                            rowData += usedRange.Cells[i, j].Value2.ToString() + "\t";
                        }
                        else
                        {
                            rowData += "\t";
                        }
                    }
                    list.Add(rowData.TrimEnd('\t'));
                }

                // Обработка листа 3
                ws = workbook.Worksheets[3];
                usedRange = ws.UsedRange;
                rowCount = usedRange.Rows.Count;
                columnCount = usedRange.Columns.Count;
                for (int i = 1; i <= rowCount; i++)
                {
                    string rowData = "";
                    for (int j = 1; j <= columnCount; j++)
                    {
                        if (usedRange.Cells[i, j].Value2 != null)
                        {
                            rowData += usedRange.Cells[i, j].Value2.ToString() + "\t";
                        }
                        else
                        {
                            rowData += "\t";
                        }
                    }
                    list.Add(rowData.TrimEnd('\t'));
                }

                // Обработка листа 4
                ws = workbook.Worksheets[4];
                usedRange = ws.UsedRange;
                rowCount = usedRange.Rows.Count;
                columnCount = usedRange.Columns.Count;
                for (int i = 1; i <= rowCount; i++)
                {
                    string rowData = "";
                    for (int j = 1; j <= columnCount; j++)
                    {
                        if (usedRange.Cells[i, j].Value2 != null)
                        {
                            rowData += usedRange.Cells[i, j].Value2.ToString() + "\t";
                        }
                        else
                        {
                            rowData += "\t";
                        }
                    }
                    list.Add(rowData.TrimEnd('\t'));
                }

                
                int totalRows = list.Count;
                int maxColumns = list.Select(row => row.Split('\t').Length).Max();
                string[,] strings = new string[totalRows, maxColumns];

                for (int i = 0; i < totalRows; i++)
                {
                    string[] cells = list[i].Split('\t');
                    for (int j = 0; j < cells.Length; j++)
                    {
                        strings[i, j] = cells[j];
                    }
                }

                DataListString(dgv, strings);


            }
            catch (Exception e) 
            {
                MessageBox.Show(e.Message, "Ошибка вывода квитанций");
            }
            finally
            {

                CloseExcelObjects();
            }

            

        }
    }
    

}




