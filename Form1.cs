using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using OfficeOpenXml;
using System.IO;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Button;
using System.Reflection.Emit;
using static OfficeOpenXml.ExcelErrorValue;
using OfficeOpenXml.Drawing.Slicer.Style;
using static System.Net.WebRequestMethods;
using System.Diagnostics;

namespace XenCell
{  
    public partial class Form1 : Form
    {
        bool men = false;
        bool women = false;
        bool kids = false;

        bool new_file = false;
        bool exesting_file = false;

        private bool _isChanging = false;
        private bool _isChangingCheckBox4And5 = false;
        string styleFile;
        string styleName;
        string[] filePaths;
        string commonFolderPath = "";
        string lastFolderName = "";
        string output_folder = "";
        public Form1()
        {
            InitializeComponent();
            btnSaveExport.Enabled = false;
            checkBox4.Enabled = false;
            checkBox5.Enabled = false;
            checkBox6.Enabled = false;
            checkBox7.Enabled = false;
            btnBrowse.Enabled = false;
            Open_Button.Visible = false;

        }
        List<SizeCategoryInfo> allSizeCategoryData = new List<SizeCategoryInfo>();
        Dictionary<string, Dictionary<string, Dictionary<string, double>>> XenCell_data = new Dictionary<string, Dictionary<string, Dictionary<string, double>>>();
        
        Dictionary<string, Dictionary<string, string>> allFileData = new Dictionary<string, Dictionary<string, string>>();

        List<string> uniqueHeaders = new List<string>();
        List<string> uniqueHeaders_exists = new List<string>();
        List<string> staticHeaders = new List<string>
        {
            "Garment_ID",
            "Style_Name",
            "File_Name",
            "Size_Category",
            "Garment_Type",
            "Gender"
        };
        private void btnBrowse_Click(object sender, EventArgs e)
        {
            uniqueHeaders.Clear();
            if (checkBox1.Checked)
            {
                men = true;
            }
            else if (checkBox2.Checked)
            {
                women = true;
            }
            else if (checkBox3.Checked)
            {
                kids = true;
            }
            else
            {
                MessageBox.Show("Please select at least one checkbox: Men, Women, or Kids.", "Selection Required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }            
           
            OpenFileDialog ofd = new OpenFileDialog();
            ofd.Filter = "Excel Files|*.xlsx;*.xls";
            ofd.Multiselect = true;
            uniqueHeaders.AddRange(staticHeaders);       
            
            if (ofd.ShowDialog() == DialogResult.OK)
            {
               
                filePaths = ofd.FileNames;
                allSizeCategoryData.Clear();
                XenCell_data.Clear();              
                
                checkBox6.Enabled = true;   
                checkBox7.Enabled = true;
               

                bool read_one_time = false;
                commonFolderPath = "";
                lastFolderName = "";
                

                foreach (string filePath in ofd.FileNames)
                {
                    string styleFileName = string.Empty;
                    string excelFileName = string.Empty;
                    List<string> temp = new List<string>();
                    if (!read_one_time)
                    {
                        commonFolderPath = Path.GetDirectoryName(filePath);
                        if (!string.IsNullOrEmpty(commonFolderPath))
                        {
                            lastFolderName = new DirectoryInfo(commonFolderPath).Name;
                            txtFilePath.Text = commonFolderPath;
                        }

                        read_one_time = true; 
                    }
                    try
                    {


                        using (var package = new ExcelPackage(new FileInfo(filePath)))
                        {
                            ExcelWorksheet worksheet = package.Workbook.Worksheets[0];


                            for (int row = 2; row <= 10; row++)
                            {
                                string cellValue = worksheet.Cells[row, 1].Text.Trim();
                                if (cellValue.Equals("Style File", StringComparison.OrdinalIgnoreCase))
                                {
                                    string rawPath = worksheet.Cells[row, 3].Text.Trim(); // Column C
                                    if (!string.IsNullOrEmpty(rawPath))
                                    {
                                        styleFileName = Path.GetFileName(rawPath); // gets "ABC123.STY"
                                    }


                                }
                                if (cellValue.Equals("Style Name", StringComparison.OrdinalIgnoreCase))
                                {
                                    string fileNameValue = worksheet.Cells[row, 3].Text.Trim(); // Column C
                                    if (!string.IsNullOrEmpty(fileNameValue))
                                    {
                                        excelFileName = Path.GetFileName(fileNameValue); // In case it has path structure
                                    }
                                    break;
                                }
                            }
                            int possibleHeaderStart = -1;
                            int scanStartRow = 10;
                            int scanEndRow = 30;
                            for (int row = scanStartRow; row <= scanEndRow; row++)
                            {
                                string cellValue = worksheet.Cells[row, 1].Text.Trim();
                                if (!string.IsNullOrEmpty(cellValue))
                                {
                                    string nextCellValue = worksheet.Cells[row + 1, 1].Text.Trim();
                                    if (!string.IsNullOrEmpty(nextCellValue))
                                    {
                                        possibleHeaderStart = row;
                                        break;
                                    }
                                }
                            }

                            if (possibleHeaderStart == -1)
                            {
                                MessageBox.Show("Please contact Developer Team", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                return;
                            }
                            // Now use that detected header row
                            int headerStartRow = possibleHeaderStart;
                            int rowIndex = headerStartRow;
                            int headerCol = 1;

                            while (!string.IsNullOrEmpty(worksheet.Cells[rowIndex, headerCol].Text))
                            {
                                string header = worksheet.Cells[rowIndex, headerCol].Text.Trim();
                                if (!uniqueHeaders.Contains(header))
                                {
                                    uniqueHeaders.Add(header);
                                    temp.Add(header);
                                }
                                else
                                {
                                    temp.Add(header);
                                }
                                rowIndex++;
                            }
                            Dictionary<string, string> piecePosition = new Dictionary<string, string>();
                            int PiecesColm = 2;
                            int PiecesRow = headerStartRow;
                            while (!string.IsNullOrEmpty(worksheet.Cells[PiecesRow, PiecesColm].Text))
                            {
                                string key = worksheet.Cells[PiecesRow, 1].Text.Trim();     // Column 1
                                string value = worksheet.Cells[PiecesRow, PiecesColm].Text.Trim();  // Column 2

                                if (!string.IsNullOrEmpty(key))
                                {
                                    piecePosition[key] = value;
                                }

                                PiecesRow++;

                            }
                            allFileData[styleFileName] = piecePosition;
                            int sizeCategoryRow = headerStartRow - 1;
                            int sizeCategoryCol = 3; // Starting from column B
                            List<string> sizeCategories = new List<string>();

                            while (!string.IsNullOrEmpty(worksheet.Cells[sizeCategoryRow, sizeCategoryCol].Text))
                            {
                                string size = worksheet.Cells[sizeCategoryRow, sizeCategoryCol].Text.Trim();
                                sizeCategories.Add(size);
                                sizeCategoryCol++;
                            }


                            rowIndex = headerStartRow;

                            if (!XenCell_data.ContainsKey(styleFileName))
                            {
                                XenCell_data[styleFileName] = new Dictionary<string, Dictionary<string, double>>();
                            }
                            while (!string.IsNullOrEmpty(worksheet.Cells[rowIndex, headerCol].Text))
                            {
                                sizeCategoryCol = 2;
                                string header = worksheet.Cells[rowIndex, headerCol].Text.Trim();
                                if (!XenCell_data[styleFileName].ContainsKey(header))
                                {
                                    XenCell_data[styleFileName][header] = new Dictionary<string, double>();
                                }

                                while (!string.IsNullOrEmpty(worksheet.Cells[sizeCategoryRow, sizeCategoryCol].Text))
                                {
                                    string size_category = worksheet.Cells[sizeCategoryRow, sizeCategoryCol].Text.Trim();
                                    object cellValueObj = worksheet.Cells[rowIndex, sizeCategoryCol].Value;

                                    if (cellValueObj != null && double.TryParse(cellValueObj.ToString(), out double value))
                                    {
                                        XenCell_data[styleFileName][header][size_category] = value;
                                    }

                                    sizeCategoryCol++;
                                }
                                rowIndex++;
                                sizeCategoryRow = headerStartRow - 1;
                                sizeCategoryCol = 2;
                            }
                            // Store the data with filename
                            allSizeCategoryData.Add(new SizeCategoryInfo
                            {
                                FileName = excelFileName,
                                SizeCategories = sizeCategories,
                                Header = temp,
                                StyleFileName = styleFileName
                            });

                        }
                        checkBox4.Enabled = true;
                        checkBox5.Enabled = true;
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("The file is already open. Please close it before proceeding.\n\n" + ex.Message,
                        "File In Use", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                   
                }

            }                       
        }
        private void btnSaveExport_Click(object sender, EventArgs e)
        {           
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Filter = "Excel Files|*.xlsx";

            if (!new_file && !exesting_file)
            {
                MessageBox.Show("You must select at least one option: either 'New File' or 'Existing File'.", "Action Required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Determine the selected gender
            string gender_ = "";
            if (checkBox1.Checked) gender_ = "Men";
            else if (checkBox2.Checked) gender_ = "Women";
            else if (checkBox3.Checked) gender_ = "Kids";

            string garment_type = "";
            if (checkBox6.Checked) garment_type = "Top";
            else if (checkBox7.Checked) garment_type = "Bottom"; 

            if (new_file)
            {
                // Make sure commonFolderPath is set
                if (string.IsNullOrEmpty(commonFolderPath))
                {
                    MessageBox.Show("No folder path available to save the file. Please select input files first.", "Path Missing", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                // Construct subfolder path
                string subFolderPath = Path.Combine(commonFolderPath, gender_, garment_type);

                // Ensure directory exists
                Directory.CreateDirectory(subFolderPath);

                // File name and full path
                gender_ = "_" + gender_ + "_";
                string newFileName = "TailorByte" + gender_ + garment_type + ".xlsx";
                string newFilePath = Path.Combine(subFolderPath, newFileName);

                using (var package = new ExcelPackage())
                {
                    ExcelWorksheet worksheet = package.Workbook.Worksheets.Add("MeasurementData");
                    
                    output_folder = newFilePath;
                    // Define the headers for the Excel file
                    List<string> allHeaders = uniqueHeaders;
                    for (int col = 0; col < allHeaders.Count; col++)
                    {
                        string header = allHeaders[col];
                        worksheet.Cells[1, col + 1].Value = header;
                        worksheet.Cells[1, col + 1].Style.Font.Bold = true;
                        worksheet.Cells[1, col + 1].AutoFitColumns();
                    }
                    worksheet.Column(2).Width = 45;  
                    worksheet.Column(3).Width = 40;  

                    int rowIndex = 2; // Start from row 2 (data starts below headers)

                       
                    string gender = "";
                    if (checkBox1.Checked) gender = "Men";
                    else if (checkBox2.Checked) gender = "Women";
                    else if (checkBox3.Checked) gender = "Kids";


                    worksheet.Column(4).Style.Numberformat.Format = "@";//snm
                    foreach (var sizeCategoryInfo in allSizeCategoryData)
                    {
                        string fileName = sizeCategoryInfo.FileName;
                        string styleFileName = sizeCategoryInfo.StyleFileName;
                        int snm = 0;
                        foreach (var sizeCategory in sizeCategoryInfo.SizeCategories)
                        {
                            worksheet.Cells[rowIndex, 1].Value = rowIndex - 1;    
                            worksheet.Cells[rowIndex, 2].Value = styleFileName;   
                            worksheet.Cells[rowIndex, 3].Value = fileName;
                            // worksheet.Cells[rowIndex, 4].Value = sizeCategory;     
                            worksheet.Cells[rowIndex, 4].Value = " " + sizeCategory;
                            worksheet.Cells[rowIndex, 5].Value = garment_type;   
                            worksheet.Cells[rowIndex, 6].Value = gender;          

                            snm = 0;
                            foreach (var header in sizeCategoryInfo.Header)
                            {
                                int headerIndex = uniqueHeaders.IndexOf(header);

                                if (XenCell_data.ContainsKey(styleFileName))
                                {
                                    var sizeData = XenCell_data[styleFileName];

                                    if (sizeData.Count > 0)
                                    {
                                        var firstSizeEntry = sizeData.ElementAt(snm);
                                        string sizeCategoryKey = firstSizeEntry.Key;
                                        var measurementDict = firstSizeEntry.Value;

                                        //var data = measurementDict[sizeCategory];

                                        //worksheet.Cells[rowIndex, headerIndex + 1].Value = data;

                                        if (measurementDict.ContainsKey(sizeCategory))
                                        {
                                            string data = measurementDict[sizeCategory].ToString("0.00");

                                            // Append piece info from allFileData if it exists
                                            if (allFileData.ContainsKey(styleFileName) &&
                                                allFileData[styleFileName].ContainsKey(header))
                                            {
                                                string pieceInfo = allFileData[styleFileName][header];
                                                data += $" ({pieceInfo})";  // Example: 29.30 (BACK)
                                            }

                                            worksheet.Cells[rowIndex, headerIndex + 1].Value = data;
                                        } 
                                    }
                                }
                                snm++;
                            }
                            rowIndex++;
                        }
                    }


                    FileInfo file = new FileInfo(newFilePath);
                    package.SaveAs(file);
                    txtFilePath.Text = output_folder;
                    MessageBox.Show("File saved successfully at:\n" + output_folder,
                                         "Save Successful",
                                         MessageBoxButtons.OK,
                                         MessageBoxIcon.Information);
                    Open_Button.Visible = true;
                    
                    new_file = false;
                    exesting_file = false;
                }
            }
            
            else if (exesting_file)
            {
                if (string.IsNullOrEmpty(commonFolderPath))
                {
                    MessageBox.Show("No folder path available. Please select input files first.", "Path Missing", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
               
                string gender1 = "";
                if (checkBox1.Checked) gender1 = "Men";
                else if (checkBox2.Checked) gender1 = "Women";
                else if (checkBox3.Checked) gender1 = "Kids";

                if (checkBox6.Checked) garment_type = "Top";
                else if (checkBox7.Checked) garment_type = "Bottom";

                // Construct subfolder path
                string subFolderPath = Path.Combine(commonFolderPath, gender1, garment_type);

                // Construct expected filename (same logic as "new_file")
                gender1 = "_" + gender1 + "_";
                string expectedFileName = "TailorByte" + gender1 + garment_type + ".xlsx";
                string expectedFilePath = Path.Combine(subFolderPath, expectedFileName);
                output_folder = expectedFilePath;
                FileInfo existingFile = new FileInfo(expectedFilePath);

                if (existingFile.Exists)
                {
                    try
                    {
                        using (var package = new ExcelPackage(existingFile))
                        {
                            ExcelWorksheet worksheet = package.Workbook.Worksheets.FirstOrDefault();

                            if (worksheet != null)
                            {
                                int headerCount = worksheet.Dimension.End.Column;
                                int lastRow = worksheet.Dimension.End.Row;
                                for (int col = 1; col <= headerCount; col++)
                                {
                                    string header = worksheet.Cells[1, col].Text.Trim();

                                    if (!string.IsNullOrEmpty(header) && !uniqueHeaders_exists.Contains(header))
                                    {
                                        uniqueHeaders_exists.Add(header);
                                    }
                                }

                                List<string> missingHeaders = new List<string>();
                                foreach (var header in uniqueHeaders)
                                {
                                    if (!uniqueHeaders_exists.Contains(header))
                                    {
                                        uniqueHeaders_exists.Add(header);
                                        missingHeaders.Add(header);
                                    }
                                }

                                if (missingHeaders.Count > 0)
                                {
                                    int startColumn = headerCount + 1;

                                    for (int i = 0; i < missingHeaders.Count; i++)
                                    {
                                        string newHeader = missingHeaders[i];
                                        worksheet.Cells[1, startColumn + i].Value = newHeader;
                                        worksheet.Cells[1, startColumn + i].Style.Font.Bold = true;
                                    }
                                    // AutoFit the columns after adding the new headers
                                    worksheet.Cells[1, startColumn, 1, startColumn + missingHeaders.Count - 1].AutoFitColumns();
                                    package.Save();
                                }

                                // Find the last value in the first column (Garment_ID)
                                string lastGarmentID = worksheet.Cells[lastRow, 1].Text.Trim();
                                int nextGarmentID = 1;  // Default to 1 if no data is found

                                if (!string.IsNullOrEmpty(lastGarmentID) && int.TryParse(lastGarmentID, out nextGarmentID))
                                {
                                    nextGarmentID++;
                                }
                                int newRowIndex = lastRow + 1;

                                string gender = "";
                                if (checkBox1.Checked) gender = "Men";
                                else if (checkBox2.Checked) gender = "Women";
                                else if (checkBox3.Checked) gender = "Kids";

                                foreach (var sizeCategoryInfo in allSizeCategoryData)
                                {
                                    string fileName = sizeCategoryInfo.FileName;
                                    string styleFileName = sizeCategoryInfo.StyleFileName;
                                    int snm = 0;
                                    foreach (var sizeCategory in sizeCategoryInfo.SizeCategories)
                                    {
                                        worksheet.Cells[newRowIndex, 1].Value = newRowIndex - 1;    
                                        worksheet.Cells[newRowIndex, 2].Value = styleFileName;    
                                        worksheet.Cells[newRowIndex, 3].Value = fileName;         
                                        worksheet.Cells[newRowIndex, 4].Value = sizeCategory;    
                                        worksheet.Cells[newRowIndex, 5].Value = lastFolderName;     
                                        worksheet.Cells[newRowIndex, 6].Value = gender;          

                                        snm = 0;
                                        foreach (var header in sizeCategoryInfo.Header)
                                        {
                                            int headerIndex = uniqueHeaders_exists.IndexOf(header);

                                            if (XenCell_data.ContainsKey(styleFileName))
                                            {
                                                var sizeData = XenCell_data[styleFileName];

                                                if (sizeData.Count > 0)
                                                {
                                                    var firstSizeEntry = sizeData.ElementAt(snm);
                                                    //string sizeCategoryKey = firstSizeEntry.Key;
                                                     var measurementDict = firstSizeEntry.Value;


                                                    //var data = measurementDict[sizeCategory];

                                                    // worksheet.Cells[newRowIndex, headerIndex + 1].Value = data;
                                                    if (measurementDict.ContainsKey(sizeCategory))
                                                    {
                                                        string value = measurementDict[sizeCategory].ToString("0.00");

                                                        // Append piece info if found
                                                        if (allFileData.ContainsKey(styleFileName) &&
                                                            allFileData[styleFileName].ContainsKey(header))
                                                        {
                                                            string pieceInfo = allFileData[styleFileName][header];
                                                            value += $" ({pieceInfo})";
                                                        }

                                                        worksheet.Cells[newRowIndex, headerIndex + 1].Value = value;
                                                    }
                                                }
                                            }
                                            package.Save();
                                            snm++;
                                        }
                                        newRowIndex++;
                                    }
                                }

                            }
                            txtFilePath.Text = expectedFilePath;
                            MessageBox.Show("File saved successfully at:\n" + expectedFilePath,
                                        "Save Successful",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Information);

                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("The file is already open. Please close it before proceeding.\n\n" + ex.Message,
                        "File In Use", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    Open_Button.Visible = true;
                }
                else
                {
                    MessageBox.Show($"File '{expectedFileName}' not found in folder:\n{commonFolderPath}", "File Not Found", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }
        }

        private void checkBox3_CheckedChanged(object sender, EventArgs e)
        {
            if (_isChanging) return;

            _isChanging = true;

            if (checkBox3.Checked)
            {
                checkBox1.Checked = false;
                checkBox2.Checked = false;
                checkBox6.Enabled = true;
                checkBox7.Enabled = true;

            }
            else
            {
               checkBox7.Enabled = false;
               checkBox6.Enabled = false;
               checkBox6.Checked = false;
               checkBox7.Checked = false;
            }
            _isChanging = false;
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (_isChanging) return;

            _isChanging = true;

            if (checkBox1.Checked)
            {
                checkBox2.Checked = false;
                checkBox3.Checked = false;
                checkBox6.Enabled = true;
                checkBox7.Enabled = true;

            }
            else
            {
                checkBox6.Enabled = false;
                checkBox7.Enabled = false;
                checkBox6.Checked = false;
                checkBox7.Checked = false;
            }              

            _isChanging = false;
        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            if (_isChanging) return;

            _isChanging = true;

            if (checkBox2.Checked)
            {
                checkBox1.Checked = false;
                checkBox3.Checked = false;
                checkBox6.Enabled = true;
                checkBox7.Enabled = true;

            }
            else
            {
                checkBox6.Enabled = false;
                checkBox7.Enabled = false;
                checkBox6.Checked = false;
                checkBox7.Checked = false;
            }
           
            _isChanging = false;
        }

        private void checkBox4_CheckedChanged(object sender, EventArgs e)
        {
            if (_isChangingCheckBox4And5) return;

            _isChangingCheckBox4And5 = true;

            if (checkBox4.Checked)
            {
                checkBox5.Checked = false;
                btnSaveExport.Enabled = true;                
            }
            else
            {
                btnSaveExport.Enabled = false;               
            }          

            _isChangingCheckBox4And5 = false;
            new_file = false;
            exesting_file = true;
        }

        private void checkBox5_CheckedChanged(object sender, EventArgs e)
        {
            if (_isChangingCheckBox4And5) return;

            _isChangingCheckBox4And5 = true;

            if (checkBox5.Checked)
            {
                checkBox4.Checked = false;
                btnSaveExport.Enabled = true;
                
            }
            else
            {
                btnSaveExport.Enabled = false;               
            }          

            _isChangingCheckBox4And5 = false;
            new_file = true;
            exesting_file = false;
        }

        private void btnCombinedFile_Click(object sender, EventArgs e)
        {

        }

        private void Form1_Load(object sender, EventArgs e)
        {

        }

        private void checkBox6_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox6.Checked)
            {
                checkBox7.Checked = false;
                lastFolderName = "Top";
                btnBrowse.Enabled = true;
            }
            else
            {
                lastFolderName = "";
                btnBrowse.Enabled = false;
                if (checkBox4.Enabled || checkBox5.Enabled)
                {
                    btnSaveExport.Enabled = false;
                    checkBox4.Enabled = false;
                    checkBox5.Enabled = false;
                    checkBox4.Checked = false;
                    checkBox5.Checked = false;
                }

            }
        }

        private void checkBox7_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox7.Checked)
            {
                checkBox6.Checked = false;
                lastFolderName = "Bottom";
                btnBrowse.Enabled = true;
            }
            else
            {
                lastFolderName = "";
                btnBrowse.Enabled = false;
                if (checkBox4.Enabled || checkBox5.Enabled)
                {
                    btnSaveExport.Enabled = false;
                    checkBox4.Enabled = false;
                    checkBox5.Enabled = false;
                    checkBox4.Checked = false;
                    checkBox5.Checked = false;
                }
            }
        }

        private void txtFilePath_TextChanged(object sender, EventArgs e)
        {

        }

        private void Open_Button_Click(object sender, EventArgs e)
        {
            string filePath = output_folder; // This should be the full path to your Excel file

            if (System.IO.File.Exists(filePath))
            {
                try
                {
                    Process.Start(new ProcessStartInfo(filePath) { UseShellExecute = true });
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Failed to open the file:\n" + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                MessageBox.Show("File not found at:\n" + filePath, "Missing File", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void Resest_button_Click(object sender, EventArgs e)
        {
            uniqueHeaders.Clear();
            allSizeCategoryData.Clear();
            XenCell_data.Clear();
            checkBox1.Checked = false;
            checkBox2.Checked = false;
            checkBox3.Checked = false;
            checkBox4.Checked = false;
            checkBox5.Checked = false;
            checkBox6.Checked = false;
            checkBox7.Checked = false;
            checkBox4.Enabled = false;
            checkBox5.Enabled = false;
            checkBox6.Enabled = false;
            checkBox7.Enabled = false;
            btnSaveExport.Enabled = false;
            btnBrowse.Enabled = false;
            Open_Button.Visible = false;
        }
    }
    public class SizeCategoryInfo
    {
        public string FileName { get; set; }
        public List<string> SizeCategories { get; set; } = new List<string>();
        public List<string> Header { get; set; } = new List<string>();
        public string StyleFileName { get; set; }
    }

}
