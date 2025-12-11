using Microsoft.Office.Tools.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using System.Xml.Linq;
using System.Drawing;
using System.IO;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace Planken
{
    [ComVisible(true)]
    public partial class ThisAddIn : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI _ribbon;
        private Ribbon1 _ribbon1;
        private Office.CommandBarButton _menuButton;
        
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            System.Diagnostics.Debug.WriteLine("=== ThisAddIn_Startup CALLED ===");
            System.Diagnostics.Debug.WriteLine("Add-in is starting...");
            
            // Создаем экземпляр Ribbon1 для использования его методов
            _ribbon1 = new Ribbon1();
            
            // Добавляем кнопку в меню Excel
            AddMenuButton();
        }
        
        private void AddMenuButton()
        {
            try
            {
                var app = this.Application as Excel.Application;
                if (app == null) return;
                
                // Получаем меню "Данные" (или создаём своё)
                Office.CommandBar menuBar = app.CommandBars.ActiveMenuBar;
                Office.CommandBarPopup dataMenu = null;
                
                // Ищем меню "Данные"
                foreach (Office.CommandBarControl control in menuBar.Controls)
                {
                    string caption = control.Caption;
                    if (caption.Contains("Данные") || caption.Contains("Data"))
                    {
                        dataMenu = control as Office.CommandBarPopup;
                        break;
                    }
                }
                
                // Если нашли меню "Данные", добавляем туда кнопку
                if (dataMenu != null)
                {
                    // Удаляем старую кнопку, если есть
                    try
                    {
                        foreach (Office.CommandBarControl ctrl in dataMenu.Controls)
                        {
                            if (ctrl.Tag == "PlankenReport")
                            {
                                ctrl.Delete();
                                break;
                            }
                        }
                    }
                    catch { }
                    
                    // Добавляем новую кнопку
                    _menuButton = (Office.CommandBarButton)dataMenu.Controls.Add(
                        Office.MsoControlType.msoControlButton, 
                        Type.Missing, Type.Missing, Type.Missing, true);
                    _menuButton.Caption = "  Отчёт по пиломатериалу"; // Добавляем пробелы для увеличения размера
                    _menuButton.Tag = "PlankenReport";
                    _menuButton.OnAction = "!<Planken>";
                    _menuButton.Style = Office.MsoButtonStyle.msoButtonIconAndCaption;
                    _menuButton.BeginGroup = true; // Визуальное разделение
                    _menuButton.Width = 200; // Увеличиваем ширину кнопки
                    
                    // Устанавливаем изображение на кнопку
                    SetButtonImage(_menuButton);
                    
                    _menuButton.Click += (Office._CommandBarButtonEvents_ClickEventHandler)((Office.CommandBarButton btn, ref bool cancel) =>
                    {
                        Planken_GenerateReport();
                    });
                    
                    System.Diagnostics.Debug.WriteLine("Button added to Data menu");
                }
                else
                {
                    // Если меню "Данные" не найдено, создаём своё меню
                    Office.CommandBarPopup customMenu = (Office.CommandBarPopup)menuBar.Controls.Add(
                        Office.MsoControlType.msoControlPopup, Type.Missing, Type.Missing, Type.Missing, true);
                    customMenu.Caption = "227 Tools";
                    
                    _menuButton = (Office.CommandBarButton)customMenu.Controls.Add(
                        Office.MsoControlType.msoControlButton);
                    _menuButton.Caption = "  Отчёт по пиломатериалу"; // Добавляем пробелы для увеличения размера
                    _menuButton.Tag = "PlankenReport";
                    _menuButton.OnAction = "!<Planken>";
                    _menuButton.Style = Office.MsoButtonStyle.msoButtonIconAndCaption;
                    _menuButton.BeginGroup = true; // Визуальное разделение
                    _menuButton.Width = 200; // Увеличиваем ширину кнопки
                    
                    // Устанавливаем изображение на кнопку
                    SetButtonImage(_menuButton);
                    
                    _menuButton.Click += (Office._CommandBarButtonEvents_ClickEventHandler)((Office.CommandBarButton btn, ref bool cancel) =>
                    {
                        Planken_GenerateReport();
                    });
                    
                    System.Diagnostics.Debug.WriteLine("Custom menu '227 Tools' created");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Error adding menu button: " + ex.Message);
            }
        }

        private void SetButtonImage(Office.CommandBarButton button)
        {
            try
            {
                // Пробуем разные пути к изображению
                string[] possiblePaths = new[]
                {
                    @"D:\Planken\photo\plnk.png",
                    Path.Combine(Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location), "..", "..", "photo", "plnk.png"),
                    Path.Combine(Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location), "photo", "plnk.png"),
                    Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "photo", "plnk.png")
                };
                
                string imagePath = null;
                foreach (string path in possiblePaths)
                {
                    if (File.Exists(path))
                    {
                        imagePath = path;
                        break;
                    }
                }
                
                if (imagePath != null && File.Exists(imagePath))
                {
                    // Загружаем изображение
                    Image img = Image.FromFile(imagePath);
                    
                    // Изменяем размер для кнопки (делаем побольше - 48x48 для большей видимости)
                    int buttonSize = 48; // Увеличенный размер иконки
                    Image resizedImg = new Bitmap(img, buttonSize, buttonSize);
                    
                    // Копируем в буфер обмена и используем PasteFace
                    Clipboard.SetImage(resizedImg);
                    button.PasteFace();
                    
                    // Очищаем буфер обмена
                    Clipboard.Clear();
                    
                    // Освобождаем ресурсы
                    resizedImg.Dispose();
                    img.Dispose();
                    
                    System.Diagnostics.Debug.WriteLine("Button image set successfully from: " + imagePath);
                }
                else
                {
                    System.Diagnostics.Debug.WriteLine("Image file not found. Tried paths: " + string.Join(", ", possiblePaths));
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Error setting button image: " + ex.Message);
            }
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            // Удаляем кнопку при выключении
            try
            {
                if (_menuButton != null)
                {
                    _menuButton.Delete();
                }
            }
            catch { }
        }

        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion

        // ----- RIBBON -----

        public string GetCustomUI(string ribbonID)
        {
            System.Diagnostics.Debug.WriteLine("=== ThisAddIn.GetCustomUI CALLED ===");
            System.Diagnostics.Debug.WriteLine("RibbonID: " + ribbonID);
            
            // Делегируем вызов в Ribbon1
            if (_ribbon1 != null)
            {
                return _ribbon1.GetCustomUI(ribbonID);
            }
            
            // Fallback - возвращаем XML напрямую
            return
                "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"Ribbon_Load\">" +
                "  <ribbon>" +
                "    <tabs>" +
                "      <tab id=\"tab227\" label=\"227 Tools\">" +
                "        <group id=\"groupReports\" label=\"Отчёты\">" +
                "          <button id=\"btnLumberReport\"" +
                "                  label=\"Отчёт по пиломатериалу\"" +
                "                  size=\"large\"" +
                "                  imageMso=\"HappyFace\"" +
                "                  onAction=\"OnLumberReportClick\" />" +
                "        </group>" +
                "      </tab>" +
                "    </tabs>" +
                "  </ribbon>" +
                "</customUI>";
        }

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            System.Diagnostics.Debug.WriteLine("=== ThisAddIn.Ribbon_Load CALLED ===");
            _ribbon = ribbonUI;
            
            // Делегируем в Ribbon1
            if (_ribbon1 != null)
            {
                _ribbon1.Ribbon_Load(ribbonUI);
            }
        }

        public void OnLumberReportClick(Office.IRibbonControl control)
        {
            System.Diagnostics.Debug.WriteLine("=== ThisAddIn.OnLumberReportClick CALLED ===");
            
            // Делегируем в Ribbon1
            if (_ribbon1 != null)
            {
                _ribbon1.OnLumberReportClick(control);
            }
            else
            {
                // Fallback - вызываем напрямую
                try
                {
                    GenerateLumberReport();
                    MessageBox.Show("Отчёт сформирован на Лист2.", "Готово",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ошибка при формировании отчёта:\r\n" + ex.Message,
                        "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
        
        // Публичный метод для вызова из VBA (работает без Ribbon!)
        [ComVisible(true)]
        public void Planken_GenerateReport()
        {
            try
            {
                GenerateLumberReport();
                MessageBox.Show("Отчёт сформирован на Лист2.", "Готово",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка при формировании отчёта:\r\n" + ex.Message,
                    "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ----- ЛОГИКА ОТЧЁТА -----

        private class LumberRow
        {
            public double Length { get; set; }
            public double Quantity { get; set; }
            public string Material { get; set; } = "";
        }

        public void GenerateLumberReport()
        {
            var app = this.Application as Excel.Application;
            if (app == null || app.ActiveWorkbook == null)
                throw new InvalidOperationException("Нет активной книги Excel.");

            Excel.Workbook wb = app.ActiveWorkbook;

            Excel.Worksheet wsSrc;
            Excel.Worksheet wsDst;

            // Проверяем и создаём Лист1, если его нет
            try
            {
                wsSrc = wb.Worksheets["Лист1"] as Excel.Worksheet;
            }
            catch
            {
                // Создаём Лист1
                wsSrc = wb.Worksheets.Add() as Excel.Worksheet;
                wsSrc.Name = "Лист1";
            }

            // Проверяем и создаём Лист2, если его нет
            try
            {
                wsDst = wb.Worksheets["Лист2"] as Excel.Worksheet;
            }
            catch
            {
                // Создаём Лист2
                wsDst = wb.Worksheets.Add() as Excel.Worksheet;
                wsDst.Name = "Лист2";
            }

            int lastRow = wsSrc.Cells[wsSrc.Rows.Count, "A"]
                                .End(Excel.XlDirection.xlUp).Row;

            if (lastRow < 2)
                throw new InvalidOperationException("На Лист1 нет данных (ожидается минимум одна строка с A2).");

            var rows = new List<LumberRow>();

            for (int r = 2; r <= lastRow; r++)
            {
                object lenObj = (wsSrc.Cells[r, "A"] as Excel.Range)?.Value2;
                object qtyObj = (wsSrc.Cells[r, "B"] as Excel.Range)?.Value2;
                object matObj = (wsSrc.Cells[r, "C"] as Excel.Range)?.Value2;

                if (lenObj == null && qtyObj == null && matObj == null)
                    continue;

                if (lenObj == null || qtyObj == null)
                    continue;

                if (!TryToDouble(lenObj, out double length))
                    continue;
                if (!TryToDouble(qtyObj, out double quantity))
                    continue;

                if (quantity <= 0)
                    continue;

                string material = matObj?.ToString() ?? string.Empty;

                rows.Add(new LumberRow
                {
                    Length = length,
                    Quantity = quantity,
                    Material = material
                });
            }

            if (rows.Count == 0)
                throw new InvalidOperationException("Не удалось прочитать ни одной корректной строки с данными.");

            // 1. Самый массовый и длинный
            double maxQty = rows.Max(r => r.Quantity);
            var candidates = rows.Where(r => r.Quantity == maxQty);
            var baseRow = candidates.OrderByDescending(r => r.Length).First();

            double baseLen = baseRow.Length;
            double baseQty = baseRow.Quantity;
            string baseMat = baseRow.Material;

            // 2. Короче базового: L+50 и группировка
            var groupedShorter = rows
                .Where(r => r.Length < baseLen)
                .Select(r => new { NewLength = r.Length + 50.0, r.Quantity })
                .GroupBy(x => x.NewLength)
                .OrderBy(g => g.Key)
                .Select(g => new
                {
                    LengthPlus50 = g.Key,
                    TotalQty = g.Sum(x => x.Quantity)
                })
                .ToList();

            // 3. Длиннее базового
            var longer = rows
                .Where(r => r.Length > baseLen)
                .OrderBy(r => r.Length)
                .ThenBy(r => r.Material)
                .ToList();

            // 4. Записываем на Лист2
            wsDst.Cells.Clear();

            // Заголовок
            wsDst.Cells[1, "A"].Value2 = "Отчёт по пиломатериалу";

            // Блок 1: самый массовый и длинный
            wsDst.Cells[3, "A"].Value2 = "Материал";
            wsDst.Cells[3, "B"].Value2 = "Длина";
            wsDst.Cells[3, "C"].Value2 = "Количество";

            wsDst.Cells[4, "A"].Value2 = baseMat;
            wsDst.Cells[4, "B"].Value2 = baseLen;
            wsDst.Cells[4, "C"].Value2 = baseQty;

            // Блок 2: короче, L+50, группировка
            int startRowShort = 7;
            wsDst.Cells[startRowShort, "A"].Value2 = "Длина+50 (для коротких)";
            wsDst.Cells[startRowShort, "B"].Value2 = "Суммарное количество";

            int row = startRowShort + 1;
            foreach (var g in groupedShorter)
            {
                wsDst.Cells[row, "A"].Value2 = g.LengthPlus50;
                wsDst.Cells[row, "B"].Value2 = g.TotalQty;
                row++;
            }

            // Блок 3: длиннее базового
            int startRowLong = row + 2;
            wsDst.Cells[startRowLong, "A"].Value2 = "Длина (длиннее базовой)";
            wsDst.Cells[startRowLong, "B"].Value2 = "Количество";
            wsDst.Cells[startRowLong, "C"].Value2 = "Материал";

            int rLong = startRowLong + 1;
            foreach (var r in longer)
            {
                wsDst.Cells[rLong, "A"].Value2 = r.Length;
                wsDst.Cells[rLong, "B"].Value2 = r.Quantity;
                wsDst.Cells[rLong, "C"].Value2 = r.Material;
                rLong++;
            }

            wsDst.Columns["A:C"].AutoFit();
        }

        private bool TryToDouble(object value, out double result)
        {
            if (value == null)
            {
                result = 0;
                return false;
            }

            try
            {
                if (value is double d)
                {
                    result = d;
                    return true;
                }

                result = Convert.ToDouble(value);
                return true;
            }
            catch
            {
                result = 0;
                return false;
            }
        }

    }
}

