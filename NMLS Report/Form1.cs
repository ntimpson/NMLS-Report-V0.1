using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using ClosedXML.Excel;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;
using System.Threading;

namespace NMLS_Report
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void goBtn_Click(object sender, EventArgs e)
        {
            if (AuthorizeClick() == true)
            {
                DataSet dataTables = DataManagement();
                if (dataTables == null)
                    return;
                UploadData(dataTables);
                pBarText.Text = "Done";
                progressBar1.Value = 1;
            }
        }

        private void VilBtn_Click(object sender, EventArgs e)
        {
            openFileDialog1.FileName = string.Empty;
            openFileDialog1.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            openFileDialog1.Filter = "Village data (Excel or tab)|*.xlsx;*.tsv|Excel workbook|*.xlsx|Tab delimited|*.tsv|All files (*.*)|*.*";
            openFileDialog1.RestoreDirectory = true;
            openFileDialog1.Title = "Select Village Data File";

            if(openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                VillageTB.Text = openFileDialog1.FileName;
            }
        }

        private void McrBrowseBtn_Click(object sender, EventArgs e)
        {
            openFileDialog1.FileName = string.Empty;
            openFileDialog1.InitialDirectory = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");
            openFileDialog1.Filter = "Excel files (*.xlsx;*.xls)|*.xlsx;*.xls|All files (*.*)|*.*";
            openFileDialog1.RestoreDirectory = true;
            openFileDialog1.Title = "Select MCR Report Excel file";

            if (openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                McrExcelTB.Text = openFileDialog1.FileName;
            }
        }

        private static readonly HashSet<string> WhollyOwnedIndicatorIds = new HashSet<string>(StringComparer.Ordinal)
        {
            "001", "002", "004", "010", "C01"
        };

        private static string NormalizeIndicatorIdForLookup(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
                return string.Empty;
            string s = raw.Trim();
            if (s.Length > 0 && (s[0] == 'C' || s[0] == 'c'))
                return "C" + s.Substring(1).Trim().ToUpperInvariant();
            if (int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n))
                return n.ToString("D3", CultureInfo.InvariantCulture);
            return s;
        }

        private static bool IsWhollyOwnedIndicator(string raw)
        {
            return WhollyOwnedIndicatorIds.Contains(NormalizeIndicatorIdForLookup(raw));
        }

        private void McrClassifyBtn_Click(object sender, EventArgs e)
        {
            string path = McrExcelTB.Text.Trim();
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                MessageBox.Show("Select a valid MCR Excel file.");
                return;
            }

            string ext = Path.GetExtension(path);
            if (string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show(
                    "This tool can only process Excel 2007+ workbooks (.xlsx). " +
                    "Please open your .xls file in Excel and use Save As to create an .xlsx copy, then choose that file.");
                return;
            }

            try
            {
                // ClosedXML reads/writes .xlsx directly (no Excel). Event-tracking ctor was removed in ClosedXML 0.100+.
                using (var wb = new XLWorkbook(path))
                {
                    var ws = wb.Worksheet(1);
                    var used = ws.RangeUsed();
                    if (used == null)
                    {
                        MessageBox.Show("The worksheet appears to be empty.");
                        return;
                    }

                    int headerRow = used.FirstRow().RowNumber();
                    int colStart = used.FirstColumn().ColumnNumber();
                    int baseLastCol = used.LastColumn().ColumnNumber();
                    int lastRow = used.LastRow().RowNumber();

                    int indicatorCol = FindMcrHeaderColumn(ws, headerRow, "Indicator ID");
                    if (indicatorCol < 1)
                    {
                        MessageBox.Show("Could not find an \"Indicator ID\" column in the header row of the first worksheet.");
                        return;
                    }

                    if (lastRow <= headerRow)
                    {
                        MessageBox.Show("No data rows found below the header.");
                        return;
                    }

                    int categoryCol = FindMcrHeaderColumn(ws, headerRow, "Servicing (MCR)");
                    int sortKeyCol = FindMcrHeaderColumn(ws, headerRow, "SortKey_MCR");
                    if (categoryCol < 1 || sortKeyCol < 1 || sortKeyCol != categoryCol - 1)
                    {
                        sortKeyCol = baseLastCol + 1;
                        categoryCol = baseLastCol + 2;
                        ws.Cell(headerRow, sortKeyCol).Value = "SortKey_MCR";
                        ws.Cell(headerRow, categoryCol).Value = "Servicing (MCR)";
                    }

                    for (int r = headerRow + 1; r <= lastRow; r++)
                    {
                        object v = ws.Cell(r, indicatorCol).Value;
                        string raw = v == null ? string.Empty : Convert.ToString(v, CultureInfo.InvariantCulture);
                        bool wholly = IsWhollyOwnedIndicator(raw);
                        ws.Cell(r, sortKeyCol).Value = wholly ? 0 : 1;
                        ws.Cell(r, categoryCol).Value = wholly ? "Wholly owned" : "Serviced under MSR";
                    }

                    int lastColForSort = ws.RangeUsed().LastColumn().ColumnNumber();
                    var dataRange = ws.Range(headerRow + 1, colStart, lastRow, lastColForSort);
                    int sortKeyRel = sortKeyCol - colStart + 1;
                    int indicatorRel = indicatorCol - colStart + 1;
                    dataRange.Sort(string.Format(CultureInfo.InvariantCulture, "{0} ASC, {1} ASC", sortKeyRel, indicatorRel));

                    wb.Save();
                }

                MessageBox.Show("Updated \"" + Path.GetFileName(path) +
                    "\": Servicing (MCR) column set, rows sorted with Wholly owned first, then by Indicator ID.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not process the workbook: " + ex.Message);
            }
        }

        private static int FindMcrHeaderColumn(IXLWorksheet ws, int headerRow, string headerName)
        {
            var row = ws.Row(headerRow);
            if (row.IsEmpty())
                return -1;
            foreach (var cell in row.CellsUsed())
            {
                string h = cell.GetString().Trim();
                if (string.Equals(h, headerName, StringComparison.OrdinalIgnoreCase))
                    return cell.Address.ColumnNumber;
            }
            return -1;
        }

        private bool AuthorizeClick()
        {
            if (!String.IsNullOrWhiteSpace(VillageTB.Text))
            {
                if (File.Exists(VillageTB.Text))
                {
                    return true;
                }
                else
                {
                    MessageBox.Show("one of your selected files doesnt exsist");
                    return false;
                }
            }
            else
            {
                MessageBox.Show("Please select a Dovenmuhle and Village File");
                return false;
            }
        }

        private static void EnsureVillageDataColumns(DataTable table)
        {
            if (table.Columns.Count > 0)
                return;
            table.Columns.Add("Investor ID", typeof(String));
            table.Columns.Add("ARM", typeof(Char));
            table.Columns.Add("Type", typeof(String));
            table.Columns.Add("Unpaid Balance", typeof(Double));
            table.Columns.Add("Original Balance", typeof(Double));
            table.Columns.Add("Garbage1", typeof(String));
            table.Columns.Add("Garbage2", typeof(String));
            table.Columns.Add("Garbage3", typeof(String));
            table.Columns.Add("Garbage4", typeof(String));
            table.Columns.Add("Garbage5", typeof(String));
            table.Columns.Add("Pool Number", typeof(String));
            table.Columns.Add("State", typeof(String));
        }

        /// <summary>Maps logical Village columns to alternate header spellings in an Excel export.</summary>
        private static readonly (string ColumnName, string[] HeaderAliases)[] VillageExcelHeaderMap =
        {
            ("Investor ID", new[] { "Investor ID", "Investor" }),
            ("ARM", new[] { "ARM" }),
            ("Type", new[] { "Type", "Loan Type", "Product Type" }),
            ("Unpaid Balance", new[] { "Unpaid Balance", "Unpaid Principal Balance", "UPB", "Principal Balance" }),
            ("Original Balance", new[] { "Original Balance", "Original Loan Amount", "Orig Bal", "Original Principal Balance" }),
            ("Garbage1", new[] { "Garbage1", "G1" }),
            ("Garbage2", new[] { "Garbage2", "G2" }),
            ("Garbage3", new[] { "Garbage3", "G3" }),
            ("Garbage4", new[] { "Garbage4", "G4" }),
            ("Garbage5", new[] { "Garbage5", "G5" }),
            ("Pool Number", new[] { "Pool Number", "POOL NUMBER", "Pool #", "Pool", "Pool Num" }),
            ("State", new[] { "State", "ST", "Property State" }),
        };

        private static Dictionary<string, int> BuildVillageExcelColumnMap(IXLWorksheet ws, int headerRow, out string headerSummary)
        {
            var seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var cell in ws.Row(headerRow).CellsUsed())
            {
                string raw = cell.GetString().Trim();
                if (raw.Length == 0)
                    continue;
                if (!seen.ContainsKey(raw))
                    seen[raw] = cell.Address.ColumnNumber;
            }

            headerSummary = string.Join(", ", seen.Keys.OrderBy(k => k, StringComparer.OrdinalIgnoreCase));

            var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var (columnName, aliases) in VillageExcelHeaderMap)
            {
                int col = -1;
                foreach (string alias in aliases)
                {
                    if (seen.TryGetValue(alias.Trim(), out int c))
                    {
                        col = c;
                        break;
                    }
                }
                map[columnName] = col;
            }
            return map;
        }

        private static string VillageExcelCellString(IXLWorksheet ws, int row, IReadOnlyDictionary<string, int> map, string columnName)
        {
            if (!map.TryGetValue(columnName, out int col) || col < 1)
                return string.Empty;
            IXLCell c = ws.Cell(row, col);
            if (c.IsEmpty())
                return string.Empty;
            return Convert.ToString(c.Value, CultureInfo.InvariantCulture).Trim();
        }

        private static double VillageExcelCellDouble(IXLWorksheet ws, int row, IReadOnlyDictionary<string, int> map, string columnName)
        {
            if (!map.TryGetValue(columnName, out int col) || col < 1)
                return 0;
            IXLCell c = ws.Cell(row, col);
            try
            {
                if (c.DataType == XLDataType.Number)
                    return c.GetDouble();
            }
            catch
            {
                // fall through to parse text
            }
            string s = c.GetString().Replace("\"", string.Empty).Replace(",", string.Empty).Trim();
            return double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out double d) ? d : 0;
        }

        private static char VillageExcelCellArmChar(IXLWorksheet ws, int row, IReadOnlyDictionary<string, int> map)
        {
            string s = VillageExcelCellString(ws, row, map, "ARM");
            return s.Length == 0 ? 'N' : s[0];
        }

        private void PopulateVillageFromTsv(DataTable table, string path)
        {
            using (StreamReader sr = new StreamReader(path))
            {
                sr.ReadLine(); // skip header line (same as original TSV behavior)

                while (!sr.EndOfStream)
                {
                    string[] rows = sr.ReadLine().Split('\t');
                    if (rows.Length < 12)
                        continue;

                    DataRow dr = table.NewRow();

                    for (int i = 0; i < 12; i++)
                    {
                        rows[i] = rows[i].Replace("\"", string.Empty);
                        rows[i] = rows[i].Replace(",", string.Empty);

                        if (rows[11] == "")
                            rows[11] = "AK";
                        dr[i] = rows[i];
                    }

                    table.Rows.Add(dr);
                }
            }
        }

        private void PopulateVillageFromXlsx(DataTable table, string path)
        {
            using (var wb = new XLWorkbook(path))
            {
                IXLWorksheet ws = wb.Worksheet(1);
                IXLRange used = ws.RangeUsed();
                if (used == null)
                    throw new InvalidOperationException("The first worksheet is empty.");

                int headerRow = used.FirstRow().RowNumber();
                int lastRow = used.LastRow().RowNumber();
                if (lastRow <= headerRow)
                    throw new InvalidOperationException("No data rows below the header row.");

                Dictionary<string, int> map = BuildVillageExcelColumnMap(ws, headerRow, out string headerSummary);

                var required = new[] { "Investor ID", "ARM", "Type", "Unpaid Balance", "Original Balance", "Pool Number", "State" };
                var missing = new List<string>();
                foreach (string col in required)
                {
                    if (!map.TryGetValue(col, out int idx) || idx < 1)
                        missing.Add(col);
                }
                if (missing.Count > 0)
                {
                    throw new InvalidOperationException(
                        "Could not find required column(s): " + string.Join(", ", missing) +
                        ". Headers on row " + headerRow + ": " + headerSummary +
                        ". Rename columns to match (or use synonyms in code), or export as TSV.");
                }

                for (int r = headerRow + 1; r <= lastRow; r++)
                {
                    string investor = VillageExcelCellString(ws, r, map, "Investor ID");
                    string state = VillageExcelCellString(ws, r, map, "State");
                    if (investor.Length == 0 && state.Length == 0 &&
                        VillageExcelCellDouble(ws, r, map, "Unpaid Balance") == 0)
                    {
                        continue;
                    }

                    DataRow dr = table.NewRow();
                    dr["Investor ID"] = investor;
                    dr["ARM"] = VillageExcelCellArmChar(ws, r, map);
                    dr["Type"] = VillageExcelCellString(ws, r, map, "Type");
                    dr["Unpaid Balance"] = VillageExcelCellDouble(ws, r, map, "Unpaid Balance");
                    dr["Original Balance"] = VillageExcelCellDouble(ws, r, map, "Original Balance");
                    dr["Garbage1"] = VillageExcelCellString(ws, r, map, "Garbage1");
                    dr["Garbage2"] = VillageExcelCellString(ws, r, map, "Garbage2");
                    dr["Garbage3"] = VillageExcelCellString(ws, r, map, "Garbage3");
                    dr["Garbage4"] = VillageExcelCellString(ws, r, map, "Garbage4");
                    dr["Garbage5"] = VillageExcelCellString(ws, r, map, "Garbage5");
                    dr["Pool Number"] = VillageExcelCellString(ws, r, map, "Pool Number");
                    dr["State"] = state.Length == 0 ? "AK" : state;

                    table.Rows.Add(dr);
                }
            }
        }

        private DataSet DataManagement()
        {
            DataSet data = new DataSet();
            data.Tables.Add("Village Data");
            EnsureVillageDataColumns(data.Tables["Village Data"]);

            string path = VillageTB.Text;
            string ext = Path.GetExtension(path) ?? string.Empty;

            try
            {
                if (string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase))
                    PopulateVillageFromXlsx(data.Tables["Village Data"], path);
                else if (string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show("Village Excel must be .xlsx (Excel 2007+). Save As .xlsx and try again.");
                    return null;
                }
                else
                    PopulateVillageFromTsv(data.Tables["Village Data"], path);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not read the Village file: " + ex.Message);
                return null;
            }

            if (data.Tables["Village Data"].Rows.Count == 0)
            {
                MessageBox.Show("No data rows were loaded from the Village file.");
                return null;
            }

            dataGridView1.DataSource = data.Tables["Village Data"];
            
            data.Tables.Add(CreateVillageP3Data(data.Tables["Village Data"]));
            data.Tables.Add(CombineVillagePools(data.Tables["Village Data"]));
            if (!SkipCB.Checked)
            {
                MakeCSV(data.Tables["Village Pools"], "Vil");
            }

            return data;
        }

        private void UploadData(DataSet data)
        {
            ChromeOptions options = new ChromeOptions();
            options.BinaryLocation = "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";
            ChromeDriver chrome = new ChromeDriver(options);
            ChromeBrowse(chrome, data.Tables["Vil Page 3"]);
        }

        private DataTable CreateVillageP3Data (DataTable vilData)
        {
            DataView view = new DataView(vilData);
            view.Sort = "State ASC, Pool Number ASC";
            vilData = view.ToTable();

            pBarText.Text = "Making Village Page 1";
            progressBar1.Minimum = 1;
            progressBar1.Maximum = vilData.Rows.Count;
            progressBar1.Value = 1;
            progressBar1.Step = 1;

            DataTable villageP3 = new DataTable("Vil Page 3");

            villageP3.Columns.Add("State", typeof(String));
            villageP3.Columns.Add("s510a", typeof(Double));
            villageP3.Columns.Add("s510b", typeof(Int32));
            villageP3.Columns.Add("s520a", typeof(Double));
            villageP3.Columns.Add("s520b", typeof(Int32));
            villageP3.Columns.Add("s530a", typeof(Double));
            villageP3.Columns.Add("s530b", typeof(Int32));
            villageP3.Columns.Add("s540a", typeof(Double));
            villageP3.Columns.Add("s540b", typeof(Int32));

            villageP3.Columns.Add("s600a", typeof(Double));
            villageP3.Columns.Add("s600b", typeof(Int32));
            villageP3.Columns.Add("s610a", typeof(Double));
            villageP3.Columns.Add("s610b", typeof(Int32));

            villageP3.Columns.Add("s700a", typeof(Double));
            villageP3.Columns.Add("s700b", typeof(Int32));
            villageP3.Columns.Add("s710a", typeof(Double));
            villageP3.Columns.Add("s710b", typeof(Int32));
            villageP3.Columns.Add("s720a", typeof(Double));
            villageP3.Columns.Add("s720b", typeof(Int32));
            villageP3.Columns.Add("s730a", typeof(Double));
            villageP3.Columns.Add("s730b", typeof(Int32));

            villageP3.Columns.Add("s800a", typeof(Double));
            villageP3.Columns.Add("s800b", typeof(Int32));
            villageP3.Columns.Add("s810a", typeof(Double));
            villageP3.Columns.Add("s810b", typeof(Int32));
            villageP3.Columns.Add("s820a", typeof(Double));
            villageP3.Columns.Add("s820b", typeof(Int32));
            villageP3.Columns.Add("s840a", typeof(Double));
            villageP3.Columns.Add("s840b", typeof(Int32));

            villageP3.Columns.Add("s1000a", typeof(Double));
            villageP3.Columns.Add("s1000b", typeof(Int32));
            villageP3.Columns.Add("s1010a", typeof(Double));
            villageP3.Columns.Add("s1010b", typeof(Int32));
            villageP3.Columns.Add("s1020a", typeof(Double));
            villageP3.Columns.Add("s1020b", typeof(Int32));
            villageP3.Columns.Add("s1030a", typeof(Double));
            villageP3.Columns.Add("s1030b", typeof(Int32));
            villageP3.Columns.Add("s1040a", typeof(Double));
            villageP3.Columns.Add("s1040b", typeof(Int32));
            villageP3.Columns.Add("s1050a", typeof(Double));
            villageP3.Columns.Add("s1050b", typeof(Int32));

            foreach (DataRow row in vilData.Rows)
            {
                double LTV = ((Double)row["Unpaid Balance"] / (Double)row["Original Balance"]);

                if (villageP3.Select("State = '" + (string)row["state"] +"'").Count() != 0)
                {
                    DataRow selectedRow = villageP3.Select("State = '" + (string)row["state"] + "'").First();

                    if ((string)row["Investor ID"] != "MSR")
                    {
                        selectedRow["s510a"] = (Double)selectedRow["s510a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s510b"] = (Int32)selectedRow["s510b"] + 1;
                    }
                    else
                    {
                        selectedRow["s520a"] = (Double)selectedRow["s520a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s520b"] = (Int32)selectedRow["s520b"] + 1;
                    }



                    if ((char)row["ARM"] == 'N')
                    {
                        selectedRow["s600a"] = (Double)selectedRow["s600a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s600b"] = (Int32)selectedRow["s600b"] + 1;
                    }
                    else
                    {
                        selectedRow["s610a"] = (Double)selectedRow["s610a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s610b"] = (Int32)selectedRow["s610b"] + 1;
                    }


                    if((string)row["Type"] == "VA RESIDENTIAL" || (string)row["Type"] == "FHA RESIDENTIAL" || (string)row["Type"] == "RHS")
                    {
                        selectedRow["s700a"] = (Double)selectedRow["s700a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s700b"] = (Int32)selectedRow["s700b"] + 1;
                    }
                    else if((string)row["Type"] == "CONVENTIONAL RES WITHOUT PMI")
                    {
                        selectedRow["s710a"] = (Double)selectedRow["s710a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s710b"] = (Int32)selectedRow["s710b"] + 1;
                    }
                    else if ((string)row["Type"] == "CONVENTIONAL NON CONFORMING")
                    {
                        selectedRow["s720a"] = (Double)selectedRow["s710a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s720b"] = (Int32)selectedRow["s710b"] + 1;
                    }
                    else
                    {
                        selectedRow["s730a"] = (Double)selectedRow["s730a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s730b"] = (Int32)selectedRow["s730b"] + 1;
                    }

                    if(LTV <= 0.6)
                    {
                        selectedRow["s1000a"] = (Double)selectedRow["s1000a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s1000b"] = (Int32)selectedRow["s1000b"] + 1;
                    }
                    else if(0.7 >= LTV && LTV > 0.6)
                    {
                        selectedRow["s1010a"] = (Double)selectedRow["s1010a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s1010b"] = (Int32)selectedRow["s1010b"] + 1;
                    }
                    else if(0.8 >= LTV && LTV > 0.7)
                    {
                        selectedRow["s1020a"] = (Double)selectedRow["s1020a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s1020b"] = (Int32)selectedRow["s1020b"] + 1;
                    }
                    else if(0.9 >= LTV && LTV > 0.8)
                    {
                        selectedRow["s1030a"] = (Double)selectedRow["s1030a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s1030b"] = (Int32)selectedRow["s1030b"] + 1;
                    }
                    else if(1 >= LTV && LTV > 0.9)
                    {
                        selectedRow["s1040a"] = (Double)selectedRow["s1040a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s1040b"] = (Int32)selectedRow["s1040b"] + 1;
                    }
                    else
                    {
                        selectedRow["s1050a"] = (Double)selectedRow["s1050a"] + (Double)Math.Round((double)row["Unpaid Balance"]);
                        selectedRow["s1050b"] = (Int32)selectedRow["s1050b"] + 1;
                    }
                }
                else
                {
                    DataRow newRow = villageP3.NewRow();
                    newRow["State"] = (String)row["State"];
                    
                    if ((string)row["Investor ID"] != "MSR")
                    {
                        newRow["s510a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s510b"] = 1;
                        newRow["s520a"] = 0;
                        newRow["s520b"] = 0;
                    }
                    else
                    {
                        newRow["s510a"] = 0;
                        newRow["s510b"] = 0;
                        newRow["s520a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s520b"] = 1;
                    }


                    newRow["s530a"] = 0;
                    newRow["s530b"] = 0;
                    newRow["s540a"] = 0;
                    newRow["s540b"] = 0;

                    if ((char)row["ARM"] == 'N')
                    {
                        newRow["s600a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s600b"] = 1;
                        newRow["s610a"] = 0;
                        newRow["s610b"] = 0;
                    }
                    else
                    {
                        newRow["s600a"] = 0;
                        newRow["s600b"] = 0;
                        newRow["s610a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s610b"] = 1;
                    }

                    if ((string)row["Type"] == "VA RESIDENTIAL" || (string)row["Type"] == "FHA RESIDENTIAL" || (string)row["Type"] == "RHS")
                    {
                        newRow["s700a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s700b"] = 1;
                        newRow["s710a"] = 0;
                        newRow["s710b"] = 0;
                        newRow["s720a"] = 0;
                        newRow["s720b"] = 0;
                        newRow["s730a"] = 0;
                        newRow["s730b"] = 0;
                    }
                    else if ((string)row["Type"] == "CONVENTIONAL RES WITHOUT PMI")
                    {
                        newRow["s700a"] = 0;
                        newRow["s700b"] = 0;
                        newRow["s710a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s710b"] = 1;
                        newRow["s720a"] = 0;
                        newRow["s720b"] = 0;
                        newRow["s730a"] = 0;
                        newRow["s730b"] = 0;
                    }
                    else if ((string)row["Type"] == "CONVENTIONAL NON CONFORMING")
                    {
                        newRow["s700a"] = 0;
                        newRow["s700b"] = 0;
                        newRow["s710a"] = 0;
                        newRow["s710b"] = 0;
                        newRow["s720a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s720b"] = 1;
                        newRow["s730a"] = 0;
                        newRow["s730b"] = 0;
                    }
                    else
                    {
                        newRow["s700a"] = 0;
                        newRow["s700b"] = 0;
                        newRow["s710a"] = 0;
                        newRow["s710b"] = 0;
                        newRow["s720a"] = 0;
                        newRow["s720b"] = 0;
                        newRow["s730a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s730b"] = 1;
                    }


                    newRow["s800a"] = 0;
                    newRow["s800b"] = 0;
                    newRow["s810a"] = 0;
                    newRow["s810b"] = 0;
                    newRow["s820a"] = 0;
                    newRow["s820b"] = 0;
                    newRow["s840a"] = 0;
                    newRow["s840b"] = 0;

                    if (LTV <= 0.6)
                    {
                        newRow["s1000a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s1000b"] = 1;
                        newRow["s1010a"] = 0;
                        newRow["s1010b"] = 0;
                        newRow["s1020a"] = 0;
                        newRow["s1020b"] = 0;
                        newRow["s1030a"] = 0;
                        newRow["s1030b"] = 0;
                        newRow["s1040a"] = 0;
                        newRow["s1040b"] = 0;
                        newRow["s1050a"] = 0;
                        newRow["s1050b"] = 0;
                    }
                    else if (0.7 >= LTV && LTV > 0.6)
                    {
                        newRow["s1000a"] = 0;
                        newRow["s1000b"] = 0;
                        newRow["s1010a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s1010b"] = 1;
                        newRow["s1020a"] = 0;
                        newRow["s1020b"] = 0;
                        newRow["s1030a"] = 0;
                        newRow["s1030b"] = 0;
                        newRow["s1040a"] = 0;
                        newRow["s1040b"] = 0;
                        newRow["s1050a"] = 0;
                        newRow["s1050b"] = 0;
                    }
                    else if (0.8 >= LTV && LTV > 0.7)
                    {
                        newRow["s1000a"] = 0;
                        newRow["s1000b"] = 0;
                        newRow["s1010a"] = 0;
                        newRow["s1010b"] = 0;
                        newRow["s1020a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s1020b"] = 1;
                        newRow["s1030a"] = 0;
                        newRow["s1030b"] = 0;
                        newRow["s1040a"] = 0;
                        newRow["s1040b"] = 0;
                        newRow["s1050a"] = 0;
                        newRow["s1050b"] = 0;
                    }
                    else if (0.9 >= LTV && LTV > 0.8)
                    {
                        newRow["s1000a"] = 0;
                        newRow["s1000b"] = 0;
                        newRow["s1010a"] = 0;
                        newRow["s1010b"] = 0;
                        newRow["s1020a"] = 0;
                        newRow["s1020b"] = 0;
                        newRow["s1030a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s1030b"] = 1;
                        newRow["s1040a"] = 0;
                        newRow["s1040b"] = 0;
                        newRow["s1050a"] = 0;
                        newRow["s1050b"] = 0;
                    }
                    else if (1 >= LTV && LTV > 0.9)
                    {
                        newRow["s1000a"] = 0;
                        newRow["s1000b"] = 0;
                        newRow["s1010a"] = 0;
                        newRow["s1010b"] = 0;
                        newRow["s1020a"] = 0;
                        newRow["s1020b"] = 0;
                        newRow["s1030a"] = 0;
                        newRow["s1030b"] = 0;
                        newRow["s1040a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s1040b"] = 1;
                        newRow["s1050a"] = 0;
                        newRow["s1050b"] = 0;
                    }
                    else
                    {
                        newRow["s1000a"] = 0;
                        newRow["s1000b"] = 0;
                        newRow["s1010a"] = 0;
                        newRow["s1010b"] = 0;
                        newRow["s1020a"] = 0;
                        newRow["s1020b"] = 0;
                        newRow["s1030a"] = 0;
                        newRow["s1030b"] = 0;
                        newRow["s1040a"] = 0;
                        newRow["s1040b"] = 0;
                        newRow["s1050a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s1050b"] = 1;
                    }

                    villageP3.Rows.Add(newRow);
                }

                progressBar1.PerformStep();
            }

            return villageP3;
        }

        private DataTable CombineVillagePools(DataTable table)
        {
            string lastPool = "";
            DataTable poolList = new DataTable("Village Pools");
            poolList.Columns.Add("State", typeof(string));
            poolList.Columns.Add("Pool Number", typeof(string));
            poolList.Columns.Add("Unpaid Balance", typeof(double));
            poolList.Columns.Add("Loan Count", typeof(int));

            DataView view = table.AsDataView();
            view.Sort = "State ASC, Pool Number ASC";
            table = view.ToTable();

            foreach (DataRow row in table.Rows)
            {
                if ((string)row["Investor ID"] == "MSR")
                {
                    string poolNumber = row["Pool Number"].ToString();
                    if (String.IsNullOrWhiteSpace(poolNumber))
                    {
                        row["Pool Number"] = "2";
                    }
                    if (poolNumber != lastPool)
                    {
                        DataRow newRow = poolList.NewRow();
                        newRow["State"] = row["State"];
                        newRow["Pool Number"] = row["Pool Number"];
                        newRow["Unpaid Balance"] = row["Unpaid Balance"];
                        newRow["Loan Count"] = 1;
                        poolList.Rows.Add(newRow);
                        lastPool = (string)newRow["Pool Number"];
                    }
                    else
                    {
                        DataRow previousRow = poolList.Rows[poolList.Rows.Count - 1];
                        previousRow["Unpaid Balance"] = (double)previousRow["Unpaid Balance"] + (double)row["Unpaid Balance"];
                        previousRow["Loan Count"] = (int)previousRow["Loan Count"] + 1;
                    }

                }
            }

            return poolList;
        }

        private void MakeCSV(DataTable table, string Owner)
        {
            string folderName = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            string currentState = "";
            string ownerString;
            string nmlsID;
            StreamWriter writer = new StreamWriter(folderName + "\\fake.csv");

            if (table.TableName == "Village Pools")
            {
                folderName = folderName + "\\Village Folder";
            }
            else
            {
                folderName = folderName + "\\Dovenmuhle Folder";
            }

            if (!Directory.Exists(folderName))
            {
                Directory.CreateDirectory(folderName);
            }
            else
            {
                Directory.Delete(folderName, true);
                Directory.CreateDirectory(folderName);
            }
            
            if (Owner == "Vil")
            {
                ownerString = "Owner Name";
                nmlsID = "3317,Village Capital & Investment LLC";
            }
            else
            {
                ownerString = "Servicer Name";
                nmlsID = "2481,Dovenmuehle Mortgage Inc.";
            }

            for(int i = 0; i < table.Rows.Count; i++)
            {
                DataRow ammon = table.Rows[i];

                
                if ((string)ammon["State"] != currentState)
                {
                    writer.Close();
                    writer = new StreamWriter(folderName + "\\" + ammon["State"] + ".csv");
                    writer.WriteLine("NMLS ID," + ownerString + ",Pool #,UPB,Loan Count");
                    writer.WriteLine(nmlsID + "," + ammon["Pool Number"] + "," + Math.Round((double)ammon["Unpaid Balance"]).ToString() +
                        "," + ammon["Loan Count"].ToString());
                    currentState = (String)ammon["State"];
                }
                else
                {
                    writer.WriteLine(nmlsID + "," + ammon["Pool Number"] + "," + Math.Round((double)ammon["Unpaid Balance"]).ToString() +
                       "," + ammon["Loan Count"].ToString());
                    currentState = (String)ammon["State"];
                }

                if ((i + 1) < table.Rows.Count)
                {
                    DataRow ammonP1 = table.Rows[i + 1];

                    if ((string)ammonP1["State"] != currentState)
                    {
                        writer.Close();
                    }
                }
            
            }
            writer.Close();
            File.Delete(Environment.GetFolderPath(Environment.SpecialFolder.Desktop) + "\\fake.csv");
        }

        private void ChromeBrowse (ChromeDriver driver, DataTable table)
        {
            string state;
            WebDriverWait wait = new WebDriverWait(driver, timeout: TimeSpan.FromSeconds(30));

            //Login page
            driver.Navigate().GoToUrl("https://www.statemortgageregistry.com/Public/Login.aspx");
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));
            MessageBox.Show("Login to NMLS");
            //MCR Quarter selection page
            driver.Navigate().GoToUrl("https://www.statemortgageregistry.com/FormFiling/MCR/MCRFilings.aspx");
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[2]/div[3]/div/table/tbody/tr[1]/td[1]/a/img").Click();
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));

            //State selection table
            var tnmlsTable = driver.FindElementByXPath("/html/body/form/div[6]/span/div[2]/div[3]/div[1]/table");
            int totalRows = tnmlsTable.FindElements(By.TagName("tr")).Count();

            for (int i = 1; i < totalRows; i++)
            {
                Thread.Sleep(3000);
                var nmlsTable = driver.FindElementByXPath("/html/body/form/div[6]/span/div[2]/div[3]/div[1]/table");
                List<IWebElement> tableRows = new List<IWebElement>(nmlsTable.FindElements(By.TagName("tr")));
                List<IWebElement> columns = new List<IWebElement>(tableRows[i].FindElements(By.TagName("td")));
                List<IWebElement> buttons = new List<IWebElement>(columns[0].FindElements(By.TagName("input")));
                state = ReturnAbbreviation(columns[1].Text);
                buttons[0].Click();
                wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));
                BrowsePage(driver, state, table, wait);
            }
        }

        private string ReturnAbbreviation(string state)
        {
            state = state.ToLower();
            string abbreviation = "";

            switch (state)
            {
                case "alabama": 
                    abbreviation = "AL";
                    break;
                case "alaska":
                    abbreviation = "AK";
                    break;
                case "american samoa":
                    abbreviation = "AS";
                    break;
                case "arizona":
                    abbreviation = "AZ";
                    break;
                case "arkansas":
                    abbreviation = "AR";
                    break;
                case "california":
                    abbreviation = "CA";
                    break;
                case "colorado":
                    abbreviation = "CO";
                    break;
                case "connecticut":
                    abbreviation = "CT";
                    break;
                case "delaware":
                    abbreviation = "DE";
                    break;
                case "district of columbia":
                    abbreviation = "DC";
                    break;
                case "florida":
                    abbreviation = "FL";
                    break;
                case "georgia":
                    abbreviation = "GA";
                    break;
                case "guam":
                    abbreviation = "GU";
                    break;
                case "hawaii":
                    abbreviation = "HI";
                    break;
                case "idaho":
                    abbreviation = "ID";
                    break;
                case "illinois":
                    abbreviation = "IL";
                    break;
                case "indiana":
                    abbreviation = "IN";
                    break;
                case "iowa":
                    abbreviation = "IA";
                    break;
                case "kansas":
                    abbreviation = "KS";
                    break;
                case "kentucky":
                    abbreviation = "KY";
                    break;
                case "louisiana":
                    abbreviation = "LA";
                    break;
                case "maine":
                    abbreviation = "ME";
                    break;
                case "maryland":
                    abbreviation = "MD";
                    break;
                case "massachusetts":
                    abbreviation = "MA";
                    break;
                case "michigan":
                    abbreviation = "MI";
                    break;
                case "minnesota":
                    abbreviation = "MN";
                    break;
                case "mississippi":
                    abbreviation = "MS";
                    break;
                case "missouri":
                    abbreviation = "MO";
                    break;
                case "montana":
                    abbreviation = "MT";
                    break;
                case "nebraska":
                    abbreviation = "NE";
                    break;
                case "nevada":
                    abbreviation = "NV";
                    break;
                case "new hampshire":
                    abbreviation = "NH";
                    break;
                case "new jersey":
                    abbreviation = "NJ";
                    break;
                case "new mexico":
                    abbreviation = "NM";
                    break;
                case "new york":
                    abbreviation = "NY";
                    break;
                case "north carolina":
                    abbreviation = "NC";
                    break;
                case "north dakota":
                    abbreviation = "ND";
                    break;
                case "northern mariana island":
                    abbreviation = "MI";
                    break;
                case "ohio":
                    abbreviation = "OH";
                    break;
                case "oklahoma":
                    abbreviation = "OK";
                    break;
                case "oregon":
                    abbreviation = "OR";
                    break;
                case "pennsylvania":
                    abbreviation = "PA";
                    break;
                case "puerto rico":
                    abbreviation = "PR";
                    break;
                case "rhode island":
                    abbreviation = "RI";
                    break;
                case "south carolina":
                    abbreviation = "SC";
                    break;
                case "south dakota":
                    abbreviation = "SD";
                    break;
                case "tennessee":
                    abbreviation = "TN";
                    break;
                case "texas":
                    abbreviation = "TX";
                    break;
                case "utah":
                    abbreviation = "UT";
                    break;
                case "vermont":
                    abbreviation = "VT";
                    break;
                case "virginia":
                    abbreviation = "VA";
                    break;
                case "virgin island":
                    abbreviation = "VI";
                    break;
                case "washington":
                    abbreviation = "WA";
                    break;
                case "west virginia":
                    abbreviation = "WV";
                    break;
                case "wisconsin":
                    abbreviation = "WI";
                    break;
                case "wyoming":
                    abbreviation = "WY";
                    break;
            }

            return abbreviation;
        }

        private void BrowsePage(ChromeDriver driver, string state, DataTable table, WebDriverWait wait)
        {
            DataRow selectedRow = table.Select("State = '" + state + "'").First();

            Thread.Sleep(3000);
            driver.FindElementByXPath("/html/body/form/ul/li[5]/a").Click();
            try
            {
                driver.SwitchTo().Alert().Accept();
            }
            catch
            {

            }
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));
            Thread.Sleep(3000);

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[50]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[50]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s510a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[50]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[50]/td[4]/input").SendKeys(selectedRow["s510b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[51]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[51]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s520a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[51]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[51]/td[4]/input").SendKeys(selectedRow["s520b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[52]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[52]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s530a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[52]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[52]/td[4]/input").SendKeys(selectedRow["s530b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[53]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[53]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s540a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[53]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[53]/td[4]/input").SendKeys(selectedRow["s540b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[57]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[57]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s600a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[57]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[57]/td[4]/input").SendKeys(selectedRow["s600b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[58]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[58]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s610a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[58]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[58]/td[4]/input").SendKeys(selectedRow["s610b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[2]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[2]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s700a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[2]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[2]/td[4]/input").SendKeys(selectedRow["s700b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[3]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[3]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s710a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[3]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[3]/td[4]/input").SendKeys(selectedRow["s710b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[4]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[4]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s720a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[4]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[4]/td[4]/input").SendKeys(selectedRow["s720b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[5]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[5]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s730a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[5]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[5]/td[4]/input").SendKeys(selectedRow["s730b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[9]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[9]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s800a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[9]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[9]/td[4]/input").SendKeys(selectedRow["s800b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[10]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[10]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s810a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[10]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[10]/td[4]/input").SendKeys(selectedRow["s810b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[11]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[11]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s820a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[11]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[11]/td[4]/input").SendKeys(selectedRow["s820b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[12]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[12]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s840a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[12]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[12]/td[4]/input").SendKeys(selectedRow["s840b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[2]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[2]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s1000a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[2]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[2]/td[4]/input").SendKeys(selectedRow["s1000b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[3]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[3]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s1010a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[3]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[3]/td[4]/input").SendKeys(selectedRow["s1010b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[4]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[4]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s1020a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[4]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[4]/td[4]/input").SendKeys(selectedRow["s1020b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[5]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[5]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s1030a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[5]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[5]/td[4]/input").SendKeys(selectedRow["s1030b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[6]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[6]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s1040a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[6]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[6]/td[4]/input").SendKeys(selectedRow["s1040b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[7]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[7]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s1050a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[7]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[3]/tbody/tr[7]/td[4]/input").SendKeys(selectedRow["s1050b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[3]/div/input").Submit();
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));
            if (!SkipCB.Checked)
            {
                try
                {
                    driver.FindElementByXPath("/html/body/form/ul/li[6]/a").Click();
                }
                catch
                {
                    Thread.Sleep(3000);
                    driver.FindElementByXPath("/html/body/form/ul/li[6]/a").Click();
                }
            }
            try
            {
                driver.SwitchTo().Alert().Accept();
            }
            catch
            {

            }
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));

            if (!SkipCB.Checked)
            {
                driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/p[1]/a[2]").Click();
                wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));
                try
                {
                    IWebElement button = driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/table/tbody/tr/td[2]/input");
                }
                catch
                {
                    Thread.Sleep(3000);
                    IWebElement button = driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/table/tbody/tr/td[2]/input");
                }

                if (File.Exists(Environment.GetFolderPath(Environment.SpecialFolder.Desktop) + "\\Village Folder\\" + state + ".csv"))
                {
                    MessageBox.Show("upload Village " + state + " File");
                }

                driver.FindElementByXPath("/html/body/form/div[6]/span/div[4]/input[1]").Submit();
            }
            try
            {
                driver.FindElementByXPath("/html/body/form/ul/li[1]/a").Click();
            }
            catch
            {
                Thread.Sleep(3000);
                driver.FindElementByXPath("/html/body/form/ul/li[1]/a").Click();
            }
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));
        }

    }
}
