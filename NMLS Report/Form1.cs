using System;
using System.Data;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using System.Collections.Generic;
using ex = Microsoft.Office.Interop.Excel;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;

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
                DataSet dataTables = UploadData();
                dataTables = DataManagement(dataTables);
                UploadData(dataTables);
                pBarText.Text = "Done";
                progressBar1.Value = 1;
            }
        }

        private void VilBtn_Click(object sender, EventArgs e)
        {
            openFileDialog1.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            openFileDialog1.Filter = "Excel file | *.xls; *.xlsx";
            openFileDialog1.RestoreDirectory = true;
            openFileDialog1.Title = "Select Village Data File";

            if(openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                VillageTB.Text = openFileDialog1.FileName;
            }
        }

        private void DovBtn_Click(object sender, EventArgs e)
        {
            openFileDialog1.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            openFileDialog1.Filter = "Excel file | *.xls; *.xlsx";
            openFileDialog1.RestoreDirectory = true;
            openFileDialog1.Title = "Select Dovenmule Data File";

            if (openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                dovTB.Text = openFileDialog1.FileName;
            }
        }
        
        private bool AuthorizeClick()
        {
            if (!String.IsNullOrWhiteSpace(dovTB.Text) && !String.IsNullOrWhiteSpace(VillageTB.Text))
            {
                if (File.Exists(dovTB.Text) && File.Exists(VillageTB.Text))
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

        private DataSet UploadData()
        {
            DataSet dataTables = new DataSet();
            ex.Application xApp = new ex.Application();
            dataTables.Tables.Add(VillageData(xApp));
            dataTables.Tables.Add(DovenmuhleData1(xApp));
            dataTables.Tables.Add(DovenmuhleData2(xApp));
            xApp.Quit();
            
            return dataTables;
        }

        private DataSet DataManagement(DataSet data)
        {
            ex.Application xApp = new ex.Application();
            data.Tables.Add(CreateVillageP3Data(data.Tables["Village Data"], xApp));
            data.Tables.Add(CombineVillagePools(data.Tables["Village Data"]));
            MakeCSV(data.Tables["Village Pools"], "Vil");
            MakeCSV(data.Tables["Dov Pools"], "Dov");
            data.Tables.Add(MergePage3Totals(data.Tables["Dov Data1"], data.Tables["Vil Page 3"]));
            xApp.Quit();

            return data;
        }

        private void UploadData(DataSet data)
        {
            ChromeOptions options = new ChromeOptions();
            options.BinaryLocation = "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";
            ChromeDriver chrome = new ChromeDriver(options);
            ChromeBrowse(chrome, data.Tables["Combined Table"]);
        }

        private DataTable VillageData(ex.Application xApp)
        {
            ex.Workbook xBook = xApp.Workbooks.Open(VillageTB.Text, 0, true, 5, "");
            ex.Worksheet xSheet = xBook.Worksheets[1];
            xSheet.Rows[1].Delete();
            ex.Range xRange = xSheet.UsedRange;

            pBarText.Text = "Uploading Village Data";
            progressBar1.Minimum = 1;
            progressBar1.Maximum = xRange.Rows.Count;
            progressBar1.Value = 1;
            progressBar1.Step = 1;

            DataTable vilData = new DataTable("Village Data");
            vilData.Columns.Add("Pool Number", typeof(string));
            vilData.Columns.Add("Unpaid Balance",typeof(double));
            vilData.Columns.Add("Original Balance", typeof(double));
            vilData.Columns.Add("State", typeof(string));
            vilData.Columns.Add("Type", typeof(string));
            vilData.Columns.Add("ARM", typeof(char));
            vilData.Columns.Add("Investor ID", typeof(string));

            foreach(ex.Range row in xRange.Rows)
            {
                DataRow tRow = vilData.NewRow();

                if (row.Columns[11].Value2() == null)
                {
                    tRow["Pool Number"] = "2";
                }
                else
                {
                    tRow["Pool Number"] = row.Columns[11].Value2();
                }
                if (row.Columns[4].Value2() == null)
                {
                    tRow["Unpaid Balance"] = 0.00;
                }
                else
                {
                    tRow["Unpaid Balance"] = row.Columns[4].Value2();
                }
                if (row.Columns[5].Value2() == null)
                {
                    tRow["Original Balance"] = 0.00;
                }
                else
                {
                    tRow["Original Balance"] = row.Columns[5].Value2();
                }
                tRow["State"] = row.Columns[12].Value2();
                tRow["ARM"] = row.Columns[2].Value2();
                tRow["Type"] = row.Columns[3].Value2();
                tRow["Investor ID"] = row.Columns[1].Value2();
                vilData.Rows.Add(tRow);
                progressBar1.PerformStep();
            }

            xBook.Close(false, Missing.Value, Missing.Value);
            return vilData;
        }

        private DataTable DovenmuhleData1(ex.Application xApp)
        {
            ex.Workbook xBook = xApp.Workbooks.Open(dovTB.Text, 0, true, 5, "");
            ex.Worksheet xSheet = xBook.Worksheets[3];
            ex.Range xRange = xSheet.UsedRange;

            pBarText.Text = "Uploading Dovenmuhle Page 3";
            progressBar1.Minimum = 1;
            progressBar1.Maximum = xRange.Rows.Count;
            progressBar1.Value = 1;
            progressBar1.Step = 1;

            DataTable dovTable = new DataTable("Dov Pools");
            dovTable.Columns.Add("State", typeof(string));
            dovTable.Columns.Add("Pool Number", typeof(string));
            dovTable.Columns.Add("Unpaid Balance", typeof(double));
            dovTable.Columns.Add("Loan Count", typeof(Int32));

            for(int i = 5; i <= xRange.Rows.Count; i++)
            {
                DataRow tRow = dovTable.NewRow();
                tRow["State"] = xRange.Cells[i,1].Value2;
                tRow["Pool Number"] = xRange.Cells[i,5].Value2;
                tRow["Unpaid Balance"] = xRange.Cells[i,6].Value2;
                tRow["Loan Count"] = xRange.Cells[i,7].Value2;
                dovTable.Rows.Add(tRow);
                progressBar1.PerformStep();
            }

            xBook.Close(false, Missing.Value, Missing.Value);
            return dovTable;
        }

        private DataTable DovenmuhleData2(ex.Application xApp)
        {
            ex.Workbook xBook = xApp.Workbooks.Open(dovTB.Text, 0, false, 5, "");
            ex.Worksheet xSheet = xBook.Worksheets[1];
            ex.Range xRange = xSheet.UsedRange;

            pBarText.Text = "Uploading Dovenmuhle Page 1";
            progressBar1.Minimum = 1;
            progressBar1.Maximum = xRange.Columns.Count;
            progressBar1.Step = 3;
            progressBar1.Value = 1;

            DataTable dovTable = new DataTable("Dov Data1");
            dovTable.Columns.Add("State", typeof(string));
            dovTable.Columns.Add("s100a", typeof(double));
            dovTable.Columns.Add("s100b", typeof(Int32));
            dovTable.Columns.Add("s110a", typeof(double));
            dovTable.Columns.Add("s110b", typeof(Int32));
            dovTable.Columns.Add("s115a", typeof(double));
            dovTable.Columns.Add("s115b", typeof(Int32));
            dovTable.Columns.Add("s120a", typeof(double));
            dovTable.Columns.Add("s120b", typeof(Int32));
            dovTable.Columns.Add("s130a", typeof(double));
            dovTable.Columns.Add("s130b", typeof(Int32));
            dovTable.Columns.Add("s140a", typeof(double));
            dovTable.Columns.Add("s140b", typeof(Int32));
            dovTable.Columns.Add("s150a", typeof(double));
            dovTable.Columns.Add("s150b", typeof(Int32));
            dovTable.Columns.Add("s160a", typeof(double));
            dovTable.Columns.Add("s160b", typeof(Int32));

            dovTable.Columns.Add("s200a", typeof(double));
            dovTable.Columns.Add("s200b", typeof(Int32));
            dovTable.Columns.Add("s210a", typeof(double));
            dovTable.Columns.Add("s210b", typeof(Int32));
            dovTable.Columns.Add("s220a", typeof(double));
            dovTable.Columns.Add("s220b", typeof(Int32));
            dovTable.Columns.Add("s230a", typeof(double));
            dovTable.Columns.Add("s230b", typeof(Int32));
            dovTable.Columns.Add("s240a", typeof(double));
            dovTable.Columns.Add("s240b", typeof(Int32));

            dovTable.Columns.Add("s300a", typeof(double));
            dovTable.Columns.Add("s300b", typeof(Int32));
            dovTable.Columns.Add("s305a", typeof(double));
            dovTable.Columns.Add("s305b", typeof(Int32)); 
            dovTable.Columns.Add("s310a", typeof(double));
            dovTable.Columns.Add("s310b", typeof(Int32));
            dovTable.Columns.Add("s315a", typeof(double));
            dovTable.Columns.Add("s315b", typeof(Int32));

            dovTable.Columns.Add("s320a", typeof(double));
            dovTable.Columns.Add("s320b", typeof(Int32));
            dovTable.Columns.Add("s325a", typeof(double));
            dovTable.Columns.Add("s325b", typeof(Int32));
            dovTable.Columns.Add("s330a", typeof(double));
            dovTable.Columns.Add("s330b", typeof(Int32));
            dovTable.Columns.Add("s335a", typeof(double));
            dovTable.Columns.Add("s335b", typeof(Int32));

            dovTable.Columns.Add("s340a", typeof(double));
            dovTable.Columns.Add("s340b", typeof(Int32));
            dovTable.Columns.Add("s345a", typeof(double));
            dovTable.Columns.Add("s345b", typeof(Int32));
            dovTable.Columns.Add("s350a", typeof(double));
            dovTable.Columns.Add("s350b", typeof(Int32));
            dovTable.Columns.Add("s355a", typeof(double));
            dovTable.Columns.Add("s355b", typeof(Int32));

            dovTable.Columns.Add("s400a", typeof(double));
            dovTable.Columns.Add("s400b", typeof(Int32));
            dovTable.Columns.Add("s410a", typeof(double));
            dovTable.Columns.Add("s410b", typeof(Int32));
            dovTable.Columns.Add("s420a", typeof(double));
            dovTable.Columns.Add("s420b", typeof(Int32));
            dovTable.Columns.Add("s430a", typeof(double));
            dovTable.Columns.Add("s430b", typeof(Int32));
            dovTable.Columns.Add("s440a", typeof(double));
            dovTable.Columns.Add("s440b", typeof(Int32));
            dovTable.Columns.Add("s450a", typeof(double));
            dovTable.Columns.Add("s450b", typeof(Int32));
            dovTable.Columns.Add("s460a", typeof(double));
            dovTable.Columns.Add("s460b", typeof(Int32));

            dovTable.Columns.Add("s510a", typeof(double));
            dovTable.Columns.Add("s510b", typeof(Int32));
            dovTable.Columns.Add("s520a", typeof(double));
            dovTable.Columns.Add("s520b", typeof(Int32));
            dovTable.Columns.Add("s530a", typeof(double));
            dovTable.Columns.Add("s530b", typeof(Int32));
            dovTable.Columns.Add("s540a", typeof(double));
            dovTable.Columns.Add("s540b", typeof(Int32));

            dovTable.Columns.Add("s600a", typeof(double));
            dovTable.Columns.Add("s600b", typeof(Int32));
            dovTable.Columns.Add("s610a", typeof(double));
            dovTable.Columns.Add("s610b", typeof(Int32));

            dovTable.Columns.Add("s700a", typeof(double));
            dovTable.Columns.Add("s700b", typeof(Int32));
            dovTable.Columns.Add("s710a", typeof(double));
            dovTable.Columns.Add("s710b", typeof(Int32));
            dovTable.Columns.Add("s720a", typeof(double));
            dovTable.Columns.Add("s720b", typeof(Int32));
            dovTable.Columns.Add("s730a", typeof(double));
            dovTable.Columns.Add("s730b", typeof(Int32));

            dovTable.Columns.Add("s800a", typeof(double));
            dovTable.Columns.Add("s800b", typeof(Int32));
            dovTable.Columns.Add("s810a", typeof(double));
            dovTable.Columns.Add("s810b", typeof(Int32));
            dovTable.Columns.Add("s820a", typeof(double));
            dovTable.Columns.Add("s820b", typeof(Int32));
            dovTable.Columns.Add("s830a", typeof(double));
            dovTable.Columns.Add("s830b", typeof(Int32));
            dovTable.Columns.Add("s840a", typeof(double));
            dovTable.Columns.Add("s840b", typeof(Int32));

            dovTable.Columns.Add("s1000a", typeof(double));
            dovTable.Columns.Add("s1000b", typeof(Int32));
            dovTable.Columns.Add("s1010a", typeof(double));
            dovTable.Columns.Add("s1010b", typeof(Int32));
            dovTable.Columns.Add("s1020a", typeof(double));
            dovTable.Columns.Add("s1020b", typeof(Int32));
            dovTable.Columns.Add("s1030a", typeof(double));
            dovTable.Columns.Add("s1030b", typeof(Int32));
            dovTable.Columns.Add("s1040a", typeof(double));
            dovTable.Columns.Add("s1040b", typeof(Int32));
            dovTable.Columns.Add("s1050a", typeof(double));
            dovTable.Columns.Add("s1050b", typeof(Int32));

            for (int i = 3; i < xRange.Columns.Count; i = i + 3)
            {
                DataRow row = dovTable.NewRow();
                row["State"] = xRange.Cells[3, i].Value2;
                row["s100a"] = xRange.Cells[26, i].Value2;
                row["s100b"] = xRange.Cells[26, (i + 1)].Value2;
                row["s110a"] = xRange.Cells[27, i].Value2;
                row["s110b"] = xRange.Cells[27, (i + 1)].Value2;
                row["s115a"] = xRange.Cells[28, i].Value2;
                row["s115b"] = xRange.Cells[28, (i + 1)].Value2;
                row["s120a"] = xRange.Cells[29, i].Value2;
                row["s120b"] = xRange.Cells[29, (i + 1)].Value2;
                row["s130a"] = xRange.Cells[30, i].Value2;
                row["s130b"] = xRange.Cells[30, (i + 1)].Value2;
                row["s140a"] = xRange.Cells[31, i].Value2;
                row["s140b"] = xRange.Cells[31, (i + 1)].Value2;
                row["s150a"] = xRange.Cells[32, i].Value2;
                row["s150b"] = xRange.Cells[32, (i + 1)].Value2;
                row["s160a"] = xRange.Cells[33, i].Value2;
                row["s160b"] = xRange.Cells[33, (i + 1)].Value2;
                row["s200a"] = xRange.Cells[37, i].Value2;
                row["s200b"] = xRange.Cells[37, (i + 1)].Value2;
                row["s210a"] = xRange.Cells[38, i].Value2;
                row["s210b"] = xRange.Cells[38, (i + 1)].Value2;
                row["s220a"] = xRange.Cells[39, i].Value2;
                row["s220b"] = xRange.Cells[39, (i + 1)].Value2;
                row["s230a"] = xRange.Cells[40, i].Value2;
                row["s230b"] = xRange.Cells[40, (i + 1)].Value2;
                row["s240a"] = xRange.Cells[41, i].Value2;
                row["s240b"] = xRange.Cells[41, (i + 1)].Value2;
                row["s300a"] = xRange.Cells[45, i].Value2;
                row["s300b"] = xRange.Cells[45, (i + 1)].Value2;
                row["s305a"] = xRange.Cells[46, i].Value2;
                row["s305b"] = xRange.Cells[46, (i + 1)].Value2;
                row["s310a"] = xRange.Cells[47, i].Value2;
                row["s310b"] = xRange.Cells[47, (i + 1)].Value2;
                row["s315a"] = xRange.Cells[48, i].Value2;
                row["s315b"] = xRange.Cells[48, (i + 1)].Value2;
                row["s320a"] = xRange.Cells[52, i].Value2;
                row["s320b"] = xRange.Cells[52, (i + 1)].Value2;
                row["s325a"] = xRange.Cells[53, i].Value2;
                row["s325b"] = xRange.Cells[53, (i + 1)].Value2;
                row["s330a"] = xRange.Cells[54, i].Value2;
                row["s330b"] = xRange.Cells[54, (i + 1)].Value2;
                row["s335a"] = xRange.Cells[55, i].Value2;
                row["s335b"] = xRange.Cells[55, (i + 1)].Value2;
                row["s340a"] = xRange.Cells[59, i].Value2;
                row["s340b"] = xRange.Cells[59, (i + 1)].Value2;
                row["s345a"] = xRange.Cells[60, i].Value2;
                row["s345b"] = xRange.Cells[60, (i + 1)].Value2;
                row["s350a"] = xRange.Cells[61, i].Value2;
                row["s350b"] = xRange.Cells[61, (i + 1)].Value2;
                row["s355a"] = xRange.Cells[62, i].Value2;
                row["s355b"] = xRange.Cells[62, (i + 1)].Value2;
                row["s400a"] = xRange.Cells[66, i].Value2;
                row["s400b"] = xRange.Cells[66, (i + 1)].Value2;
                row["s410a"] = xRange.Cells[67, i].Value2;
                row["s410b"] = xRange.Cells[67, (i + 1)].Value2;
                row["s420a"] = xRange.Cells[68, i].Value2;
                row["s420b"] = xRange.Cells[68, (i + 1)].Value2;
                row["s430a"] = xRange.Cells[69, i].Value2;
                row["s430b"] = xRange.Cells[69, (i + 1)].Value2;
                row["s440a"] = xRange.Cells[70, i].Value2;
                row["s440b"] = xRange.Cells[70, (i + 1)].Value2;
                row["s450a"] = xRange.Cells[71, i].Value2;
                row["s450b"] = xRange.Cells[71, (i + 1)].Value2;
                row["s460a"] = xRange.Cells[72, i].Value2;
                row["s460b"] = xRange.Cells[72, (i + 1)].Value2;
                row["s510a"] = xRange.Cells[76, i].Value2;
                row["s510b"] = xRange.Cells[76, (i + 1)].Value2;
                row["s520a"] = xRange.Cells[77, i].Value2;
                row["s520b"] = xRange.Cells[77, (i + 1)].Value2;
                row["s530a"] = xRange.Cells[78, i].Value2;
                row["s530b"] = xRange.Cells[78, (i + 1)].Value2;
                row["s540a"] = xRange.Cells[79, i].Value2;
                row["s540b"] = xRange.Cells[79, (i + 1)].Value2;
                row["s600a"] = xRange.Cells[84, i].Value2;
                row["s600b"] = xRange.Cells[84, (i + 1)].Value2;
                row["s610a"] = xRange.Cells[85, i].Value2;
                row["s610b"] = xRange.Cells[85, (i + 1)].Value2;
                row["s700a"] = xRange.Cells[90, i].Value2;
                row["s700b"] = xRange.Cells[90, (i + 1)].Value2;
                row["s710a"] = xRange.Cells[91, i].Value2;
                row["s710b"] = xRange.Cells[91, (i + 1)].Value2;
                row["s720a"] = xRange.Cells[92, i].Value2;
                row["s720b"] = xRange.Cells[92, (i + 1)].Value2;
                row["s730a"] = xRange.Cells[93, i].Value2;
                row["s730b"] = xRange.Cells[93, (i + 1)].Value2;
                row["s800a"] = xRange.Cells[95, i].Value2;
                row["s800b"] = xRange.Cells[95, (i + 1)].Value2;
                row["s810a"] = xRange.Cells[96, i].Value2;
                row["s810b"] = xRange.Cells[96, (i + 1)].Value2;
                row["s820a"] = xRange.Cells[97, i].Value2;
                row["s820b"] = xRange.Cells[97, (i + 1)].Value2;
                row["s830a"] = xRange.Cells[98, i].Value2;
                row["s830b"] = xRange.Cells[98, (i + 1)].Value2;
                row["s840a"] = xRange.Cells[99, i].Value2;
                row["s840b"] = xRange.Cells[99, (i + 1)].Value2;
                row["s1000a"] = xRange.Cells[105, i].Value2;
                row["s1000b"] = xRange.Cells[105, (i + 1)].Value2;
                row["s1010a"] = xRange.Cells[106, i].Value2;
                row["s1010b"] = xRange.Cells[106, (i + 1)].Value2;
                row["s1020a"] = xRange.Cells[107, i].Value2;
                row["s1020b"] = xRange.Cells[107, (i + 1)].Value2;
                row["s1030a"] = xRange.Cells[108, i].Value2;
                row["s1030b"] = xRange.Cells[108, (i + 1)].Value2;
                row["s1040a"] = xRange.Cells[109, i].Value2;
                row["s1040b"] = xRange.Cells[109, (i + 1)].Value2;
                row["s1050a"] = xRange.Cells[110, i].Value2;
                row["s1050b"] = xRange.Cells[110, (i + 1)].Value2;
                dovTable.Rows.Add(row);
                progressBar1.PerformStep();
            }

            xBook.Close(false, Missing.Value, Missing.Value);
            return dovTable;
        }

        private DataTable CreateVillageP3Data (DataTable vilData, ex.Application xApp)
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

            villageP3.Columns.Add("State", typeof(string));
            villageP3.Columns.Add("s100a", typeof(double));
            villageP3.Columns.Add("s100b", typeof(Int32));
            villageP3.Columns.Add("s110a", typeof(double));
            villageP3.Columns.Add("s110b", typeof(Int32));
            villageP3.Columns.Add("s115a", typeof(double));
            villageP3.Columns.Add("s115b", typeof(Int32));
            villageP3.Columns.Add("s120a", typeof(double));
            villageP3.Columns.Add("s120b", typeof(Int32));
            villageP3.Columns.Add("s130a", typeof(double));
            villageP3.Columns.Add("s130b", typeof(Int32));
            villageP3.Columns.Add("s140a", typeof(double));
            villageP3.Columns.Add("s140b", typeof(Int32));
            villageP3.Columns.Add("s150a", typeof(double));
            villageP3.Columns.Add("s150b", typeof(Int32));
            villageP3.Columns.Add("s160a", typeof(double));
            villageP3.Columns.Add("s160b", typeof(Int32));

            villageP3.Columns.Add("s200a", typeof(double));
            villageP3.Columns.Add("s200b", typeof(Int32));
            villageP3.Columns.Add("s210a", typeof(double));
            villageP3.Columns.Add("s210b", typeof(Int32));
            villageP3.Columns.Add("s220a", typeof(double));
            villageP3.Columns.Add("s220b", typeof(Int32));
            villageP3.Columns.Add("s230a", typeof(double));
            villageP3.Columns.Add("s230b", typeof(Int32));
            villageP3.Columns.Add("s240a", typeof(double));
            villageP3.Columns.Add("s240b", typeof(Int32));

            villageP3.Columns.Add("s300a", typeof(double));
            villageP3.Columns.Add("s300b", typeof(Int32));
            villageP3.Columns.Add("s305a", typeof(double));
            villageP3.Columns.Add("s305b", typeof(Int32));
            villageP3.Columns.Add("s310a", typeof(double));
            villageP3.Columns.Add("s310b", typeof(Int32));
            villageP3.Columns.Add("s315a", typeof(double));
            villageP3.Columns.Add("s315b", typeof(Int32));

            villageP3.Columns.Add("s320a", typeof(double));
            villageP3.Columns.Add("s320b", typeof(Int32));
            villageP3.Columns.Add("s325a", typeof(double));
            villageP3.Columns.Add("s325b", typeof(Int32));
            villageP3.Columns.Add("s330a", typeof(double));
            villageP3.Columns.Add("s330b", typeof(Int32));
            villageP3.Columns.Add("s335a", typeof(double));
            villageP3.Columns.Add("s335b", typeof(Int32));

            villageP3.Columns.Add("s340a", typeof(double));
            villageP3.Columns.Add("s340b", typeof(Int32));
            villageP3.Columns.Add("s345a", typeof(double));
            villageP3.Columns.Add("s345b", typeof(Int32));
            villageP3.Columns.Add("s350a", typeof(double));
            villageP3.Columns.Add("s350b", typeof(Int32));
            villageP3.Columns.Add("s355a", typeof(double));
            villageP3.Columns.Add("s355b", typeof(Int32));

            villageP3.Columns.Add("s400a", typeof(double));
            villageP3.Columns.Add("s400b", typeof(Int32));
            villageP3.Columns.Add("s410a", typeof(double));
            villageP3.Columns.Add("s410b", typeof(Int32));
            villageP3.Columns.Add("s420a", typeof(double));
            villageP3.Columns.Add("s420b", typeof(Int32));
            villageP3.Columns.Add("s430a", typeof(double));
            villageP3.Columns.Add("s430b", typeof(Int32));
            villageP3.Columns.Add("s440a", typeof(double));
            villageP3.Columns.Add("s440b", typeof(Int32));
            villageP3.Columns.Add("s450a", typeof(double));
            villageP3.Columns.Add("s450b", typeof(Int32));
            villageP3.Columns.Add("s460a", typeof(double));
            villageP3.Columns.Add("s460b", typeof(Int32));

            villageP3.Columns.Add("s510a", typeof(Double));
            villageP3.Columns.Add("s510b", typeof(Int32));
            villageP3.Columns.Add("s520a", typeof(Double));
            villageP3.Columns.Add("s520b", typeof(Int32));

            villageP3.Columns.Add("s600a", typeof(Double));
            villageP3.Columns.Add("s600b", typeof(Int32));
            villageP3.Columns.Add("s610a", typeof(Double));
            villageP3.Columns.Add("s610b", typeof(Int32));

            villageP3.Columns.Add("s700a", typeof(Double));
            villageP3.Columns.Add("s700b", typeof(Int32));
            villageP3.Columns.Add("s710a", typeof(Double));
            villageP3.Columns.Add("s710b", typeof(Int32));
            villageP3.Columns.Add("s730a", typeof(Double));
            villageP3.Columns.Add("s730b", typeof(Int32));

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
                        newRow["s730a"] = 0;
                        newRow["s730b"] = 0;
                    }
                    else if ((string)row["Type"] == "CONVENTIONAL RES WITHOUT PMI")
                    {
                        newRow["s700a"] = 0;
                        newRow["s700b"] = 0;
                        newRow["s710a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s710b"] = 1;
                        newRow["s730a"] = 0;
                        newRow["s730b"] = 0;
                    }
                    else
                    {
                        newRow["s700a"] = 0;
                        newRow["s700b"] = 0;
                        newRow["s710a"] = 0;
                        newRow["s710b"] = 0;
                        newRow["s730a"] = (Double)Math.Round((double)row["Unpaid Balance"]);
                        newRow["s730b"] = 1;
                    }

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
            if (!String.IsNullOrEmpty(VLoanModTB.Text))
            {
                ex.Workbook xBook = xApp.Workbooks.Open(VLoanModTB.Text, 0, true, 5, "");
                ex.Worksheet xSheet = xBook.Worksheets[1];
                ex.Range xRange = xSheet.UsedRange;

                for (int i = 3; i < xRange.Columns.Count; i = i + 3)
                {
                    if (villageP3.Select("State = '" + xRange.Cells[24, i].Value2() + "'").Count != 0)
                    {
                        DataRow row = villageP3.Select("State = '" + xRange.Cells[24, i].Value2() + "'").First();
                        row["s100a"] = xRange.Cells[26, i].Value2();
                        row["s100b"] = xRange.Cells[26, (i + 1)].Value2();
                        row["s110a"] = xRange.Cells[27, i].Value2();
                        row["s110b"] = xRange.Cells[27, (i + 1)].Value2();
                        row["s115a"] = xRange.Cells[28, i].Value2();
                        row["s115b"] = xRange.Cells[28, (i + 1)].Value2();
                        row["s120a"] = xRange.Cells[29, i].Value2();
                        row["s120b"] = xRange.Cells[29, (i + 1)].Value2();
                        row["s130a"] = xRange.Cells[30, i].Value2();
                        row["s130b"] = xRange.Cells[30, (i + 1)].Value2();
                        row["s140a"] = xRange.Cells[31, i].Value2();
                        row["s140b"] = xRange.Cells[31, (i + 1)].Value2();
                        row["s150a"] = xRange.Cells[32, i].Value2();
                        row["s150b"] = xRange.Cells[32, (i + 1)].Value2();
                        row["s160a"] = xRange.Cells[33, i].Value2();
                        row["s160b"] = xRange.Cells[33, (i + 1)].Value2();
                        row["s200a"] = xRange.Cells[37, i].Value2();
                        row["s200b"] = xRange.Cells[37, (i + 1)].Value2();
                        row["s210a"] = xRange.Cells[38, i].Value2();
                        row["s210b"] = xRange.Cells[38, (i + 1)].Value2();
                        row["s220a"] = xRange.Cells[39, i].Value2();
                        row["s220b"] = xRange.Cells[39, (i + 1)].Value2();
                        row["s230a"] = xRange.Cells[40, i].Value2();
                        row["s230b"] = xRange.Cells[40, (i + 1)].Value2();
                        row["s240a"] = xRange.Cells[41, i].Value2();
                        row["s240b"] = xRange.Cells[41, (i + 1)].Value2();
                        row["s300a"] = xRange.Cells[45, i].Value2();
                        row["s300b"] = xRange.Cells[45, (i + 1)].Value2();
                        row["s305a"] = xRange.Cells[46, i].Value2();
                        row["s305b"] = xRange.Cells[46, (i + 1)].Value2();
                        row["s310a"] = xRange.Cells[47, i].Value2();
                        row["s310b"] = xRange.Cells[47, (i + 1)].Value2();
                        row["s315a"] = xRange.Cells[48, i].Value2();
                        row["s315b"] = xRange.Cells[48, (i + 1)].Value2();
                        row["s320a"] = xRange.Cells[52, i].Value2();
                        row["s320b"] = xRange.Cells[52, (i + 1)].Value2();
                        row["s325a"] = xRange.Cells[53, i].Value2();
                        row["s325b"] = xRange.Cells[53, (i + 1)].Value2();
                        row["s330a"] = xRange.Cells[54, i].Value2();
                        row["s330b"] = xRange.Cells[54, (i + 1)].Value2();
                        row["s335a"] = xRange.Cells[55, i].Value2();
                        row["s335b"] = xRange.Cells[55, (i + 1)].Value2();
                        row["s340a"] = xRange.Cells[59, i].Value2();
                        row["s340b"] = xRange.Cells[59, (i + 1)].Value2();
                        row["s345a"] = xRange.Cells[60, i].Value2();
                        row["s345b"] = xRange.Cells[60, (i + 1)].Value2();
                        row["s350a"] = xRange.Cells[61, i].Value2();
                        row["s350b"] = xRange.Cells[61, (i + 1)].Value2();
                        row["s355a"] = xRange.Cells[62, i].Value2();
                        row["s355b"] = xRange.Cells[62, (i + 1)].Value2();
                        row["s400a"] = xRange.Cells[66, i].Value2();
                        row["s400b"] = xRange.Cells[66, (i + 1)].Value2();
                        row["s410a"] = xRange.Cells[67, i].Value2();
                        row["s410b"] = xRange.Cells[67, (i + 1)].Value2();
                        row["s420a"] = xRange.Cells[68, i].Value2();
                        row["s420b"] = xRange.Cells[68, (i + 1)].Value2();
                        row["s430a"] = xRange.Cells[69, i].Value2();
                        row["s430b"] = xRange.Cells[69, (i + 1)].Value2();
                        row["s440a"] = xRange.Cells[70, i].Value2();
                        row["s440b"] = xRange.Cells[70, (i + 1)].Value2();
                        row["s450a"] = xRange.Cells[71, i].Value2();
                        row["s450b"] = xRange.Cells[71, (i + 1)].Value2();
                        row["s460a"] = xRange.Cells[72, i].Value2();
                        row["s460b"] = xRange.Cells[72, (i + 1)].Value2();
                    }
                }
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

        private DataTable MergePage3Totals(DataTable dovTable, DataTable vilTable)
        {
            DataTable newTable = dovTable.Copy();
            newTable.TableName = "Combined Table";
            
            foreach (DataRow row in vilTable.Rows)
            {
                DataRow selectedRow = newTable.Select("State = '" + (string)row["State"] + "'").First();
                if (!string.IsNullOrEmpty(VLoanModTB.Text))
                {
                    selectedRow["s100a"] = (double)selectedRow["s100a"] + (double)row["s100a"];
                    selectedRow["s100b"] = (int)selectedRow["s100b"] + (int)row["s100b"];
                    selectedRow["s110a"] = (double)selectedRow["s110a"] + (double)row["s110a"];
                    selectedRow["s110b"] = (int)selectedRow["s110b"] + (int)row["s110b"];
                    selectedRow["s115a"] = (double)selectedRow["s115a"] + (double)row["s115a"];
                    selectedRow["s115b"] = (int)selectedRow["s115b"] + (int)row["s115b"];
                    selectedRow["s120a"] = (double)selectedRow["s120a"] + (double)row["s120a"];
                    selectedRow["s120b"] = (int)selectedRow["s120b"] + (int)row["s120b"];
                    selectedRow["s130a"] = (double)selectedRow["s130a"] + (double)row["s130a"];
                    selectedRow["s130b"] = (int)selectedRow["s130b"] + (int)row["s130b"];
                    selectedRow["s140a"] = (double)selectedRow["s140a"] + (double)row["s140a"];
                    selectedRow["s140b"] = (int)selectedRow["s140b"] + (int)row["s140b"];
                    selectedRow["s150a"] = (double)selectedRow["s150a"] + (double)row["s150a"];
                    selectedRow["s150b"] = (int)selectedRow["s150b"] + (int)row["s150b"];
                    selectedRow["s160a"] = (double)selectedRow["s160a"] + (double)row["s160a"];
                    selectedRow["s160b"] = (int)selectedRow["s160b"] + (int)row["s160b"];

                    selectedRow["s200a"] = (double)selectedRow["s200a"] + (double)row["s200a"];
                    selectedRow["s200b"] = (int)selectedRow["s200b"] + (int)row["s200b"];
                    selectedRow["s210a"] = (double)selectedRow["s210a"] + (double)row["s210a"];
                    selectedRow["s210b"] = (int)selectedRow["s210b"] + (int)row["s210b"];
                    selectedRow["s220a"] = (double)selectedRow["s220a"] + (double)row["s220a"];
                    selectedRow["s220b"] = (int)selectedRow["s220b"] + (int)row["s220b"];
                    selectedRow["s230a"] = (double)selectedRow["s230a"] + (double)row["s230a"];
                    selectedRow["s230b"] = (int)selectedRow["s230b"] + (int)row["s230b"];
                    selectedRow["s240a"] = (double)selectedRow["s240a"] + (double)row["s240a"];
                    selectedRow["s240b"] = (int)selectedRow["s240b"] + (int)row["s240b"];

                    selectedRow["s300a"] = (double)selectedRow["s300a"] + (double)row["s300a"];
                    selectedRow["s300b"] = (int)selectedRow["s300b"] + (int)row["s300b"];
                    selectedRow["s305a"] = (double)selectedRow["s305a"] + (double)row["s305a"];
                    selectedRow["s305b"] = (int)selectedRow["s305b"] + (int)row["s305b"];
                    selectedRow["s310a"] = (double)selectedRow["s310a"] + (double)row["s310a"];
                    selectedRow["s310b"] = (int)selectedRow["s310b"] + (int)row["s310b"];
                    selectedRow["s315a"] = (double)selectedRow["s315a"] + (double)row["s315a"];
                    selectedRow["s315b"] = (int)selectedRow["s315b"] + (int)row["s315b"];

                    selectedRow["s320a"] = (double)selectedRow["s320a"] + (double)row["s320a"];
                    selectedRow["s320b"] = (int)selectedRow["s320b"] + (int)row["s320b"];
                    selectedRow["s325a"] = (double)selectedRow["s325a"] + (double)row["s325a"];
                    selectedRow["s325b"] = (int)selectedRow["s325b"] + (int)row["s325b"];
                    selectedRow["s330a"] = (double)selectedRow["s330a"] + (double)row["s330a"];
                    selectedRow["s330b"] = (int)selectedRow["s330b"] + (int)row["s330b"];
                    selectedRow["s335a"] = (double)selectedRow["s335a"] + (double)row["s335a"];
                    selectedRow["s335b"] = (int)selectedRow["s335b"] + (int)row["s335b"];

                    selectedRow["s340a"] = (double)selectedRow["s340a"] + (double)row["s340a"];
                    selectedRow["s340b"] = (int)selectedRow["s340b"] + (int)row["s340b"];
                    selectedRow["s345a"] = (double)selectedRow["s345a"] + (double)row["s345a"];
                    selectedRow["s345b"] = (int)selectedRow["s345b"] + (int)row["s345b"];
                    selectedRow["s350a"] = (double)selectedRow["s350a"] + (double)row["s350a"];
                    selectedRow["s350b"] = (int)selectedRow["s350b"] + (int)row["s350b"];
                    selectedRow["s355a"] = (double)selectedRow["s355a"] + (double)row["s355a"];
                    selectedRow["s355b"] = (int)selectedRow["s355b"] + (int)row["s355b"];

                    selectedRow["s400a"] = (double)selectedRow["s400a"] + (double)row["s400a"];
                    selectedRow["s400b"] = (int)selectedRow["s400b"] + (int)row["s400b"];
                    selectedRow["s410a"] = (double)selectedRow["s410a"] + (double)row["s410a"];
                    selectedRow["s410b"] = (int)selectedRow["s410b"] + (int)row["s410b"];
                    selectedRow["s420a"] = (double)selectedRow["s420a"] + (double)row["s420a"];
                    selectedRow["s420b"] = (int)selectedRow["s420b"] + (int)row["s420b"];
                    selectedRow["s430a"] = (double)selectedRow["s430a"] + (double)row["s430a"];
                    selectedRow["s430b"] = (int)selectedRow["s430b"] + (int)row["s430b"];
                    selectedRow["s440a"] = (double)selectedRow["s440a"] + (double)row["s440a"];
                    selectedRow["s440b"] = (int)selectedRow["s440b"] + (int)row["s440b"];
                    selectedRow["s450a"] = (double)selectedRow["s450a"] + (double)row["s450a"];
                    selectedRow["s450b"] = (int)selectedRow["s450b"] + (int)row["s450b"];
                    selectedRow["s460a"] = (double)selectedRow["s460a"] + (double)row["s460a"];
                    selectedRow["s460b"] = (int)selectedRow["s460b"] + (int)row["s460b"];
                }
                selectedRow["s510a"] = (double)selectedRow["s510a"] + (double)row["s510a"];
                selectedRow["s510b"] = (int)selectedRow["s510b"] + (int)row["s510b"];
                selectedRow["s520a"] = (double)selectedRow["s520a"] + (double)row["s520a"];
                selectedRow["s520b"] = (int)selectedRow["s520b"] + (int)row["s520b"];
                selectedRow["s600a"] = (double)selectedRow["s600a"] + (double)row["s600a"];
                selectedRow["s600b"] = (int)selectedRow["s600b"] + (int)row["s600b"];
                selectedRow["s610a"] = (double)selectedRow["s610a"] + (double)row["s610a"];
                selectedRow["s610b"] = (int)selectedRow["s610b"] + (int)row["s610b"];
                selectedRow["s700a"] = (double)selectedRow["s700a"] + (double)row["s700a"];
                selectedRow["s700b"] = (int)selectedRow["s700b"] + (int)row["s700b"];
                selectedRow["s710a"] = (double)selectedRow["s710a"] + (double)row["s710a"];
                selectedRow["s710b"] = (int)selectedRow["s710b"] + (int)row["s710b"];
                selectedRow["s730a"] = (double)selectedRow["s730a"] + (double)row["s730a"];
                selectedRow["s730b"] = (int)selectedRow["s730b"] + (int)row["s730b"];
                selectedRow["s1000a"] = (double)selectedRow["s1000a"] + (double)row["s1000a"];
                selectedRow["s1000b"] = (int)selectedRow["s1000b"] + (int)row["s1000b"];
                selectedRow["s1010a"] = (double)selectedRow["s1010a"] + (double)row["s1010a"];
                selectedRow["s1010b"] = (int)selectedRow["s1010b"] + (int)row["s1010b"];
                selectedRow["s1020a"] = (double)selectedRow["s1020a"] + (double)row["s1020a"];
                selectedRow["s1020b"] = (int)selectedRow["s1020b"] + (int)row["s1020b"];
                selectedRow["s1030a"] = (double)selectedRow["s1030a"] + (double)row["s1030a"];
                selectedRow["s1030b"] = (int)selectedRow["s1030b"] + (int)row["s1030b"];
                selectedRow["s1040a"] = (double)selectedRow["s1040a"] + (double)row["s1040a"];
                selectedRow["s1040b"] = (int)selectedRow["s1040b"] + (int)row["s1040b"];
                selectedRow["s1050a"] = (double)selectedRow["s1050a"] + (double)row["s1050a"];
                selectedRow["s1050b"] = (int)selectedRow["s1050b"] + (int)row["s1050b"];
            }
            return newTable;
        }

        private void ChromeBrowse (ChromeDriver driver, DataTable table)
        {
            string state;
            WebDriverWait wait = new WebDriverWait(driver, timeout: TimeSpan.FromMilliseconds(100.00));

            //Login page
            driver.Navigate().GoToUrl("https://www.statemortgageregistry.com/Public/Login.aspx");
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[2]/table/tbody/tr[2]/td[2]/input").SendKeys("TimpsonA2");
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[2]/table/tbody/tr[3]/td[2]/input").SendKeys("CapitalVillage12345!");
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/input[1]").Submit();
            //EULA page
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/input[2]").Submit();
            //MCR Quarter selection page
            driver.Navigate().GoToUrl("https://www.statemortgageregistry.com/FormFiling/MCR/MCRFilings.aspx");
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[2]/div[3]/div/table/tbody/tr[1]/td[1]/a/img").Click();
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));

            //State selection table
            var tnmlsTable = driver.FindElementByXPath("/html/body/form/div[6]/span/div[2]/div[3]/div[1]/table");
            int totalRows = tnmlsTable.FindElements(By.TagName("tr")).Count();

            for (int i = 1; i < totalRows; i++)
            {
                wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));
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

            driver.FindElementByXPath("/html/body/form/ul/li[5]/a").Click();
            try
            {
                driver.SwitchTo().Alert().Accept();
            }
            catch
            {

            }
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[2]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[2]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s100a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[2]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[2]/td[4]/input").SendKeys(selectedRow["s100b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[3]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[3]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s110a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[3]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[3]/td[4]/input").SendKeys(selectedRow["s110b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[4]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[4]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s115a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[4]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[4]/td[4]/input").SendKeys(selectedRow["s115b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[5]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[5]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s120a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[5]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[5]/td[4]/input").SendKeys(selectedRow["s120b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[6]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[6]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s130a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[6]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[6]/td[4]/input").SendKeys(selectedRow["s130b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[7]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[7]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s140a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[7]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[7]/td[4]/input").SendKeys(selectedRow["s140b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[8]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[8]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s150a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[8]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[8]/td[4]/input").SendKeys(selectedRow["s150b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[9]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[9]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s160a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[9]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[9]/td[4]/input").SendKeys(selectedRow["s160b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[12]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[12]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s200a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[12]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[12]/td[4]/input").SendKeys(selectedRow["s200b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[13]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[13]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s210a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[13]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[13]/td[4]/input").SendKeys(selectedRow["s210b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[14]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[14]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s220a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[14]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[14]/td[4]/input").SendKeys(selectedRow["s220b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[15]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[15]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s230a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[15]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[15]/td[4]/input").SendKeys(selectedRow["s230b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[16]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[16]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s240a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[16]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[16]/td[4]/input").SendKeys(selectedRow["s240b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[19]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[19]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s300a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[19]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[19]/td[4]/input").SendKeys(selectedRow["s300b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[20]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[20]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s305a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[20]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[20]/td[4]/input").SendKeys(selectedRow["s305b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[21]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[21]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s310a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[21]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[21]/td[4]/input").SendKeys(selectedRow["s310b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[22]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[22]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s315a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[22]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[22]/td[4]/input").SendKeys(selectedRow["s315b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[25]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[25]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s320a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[25]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[25]/td[4]/input").SendKeys(selectedRow["s320b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[26]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[26]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s325a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[26]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[26]/td[4]/input").SendKeys(selectedRow["s325b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[27]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[27]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s330a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[27]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[27]/td[4]/input").SendKeys(selectedRow["s330b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[28]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[28]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s335a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[28]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[28]/td[4]/input").SendKeys(selectedRow["s335b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[31]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[31]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s340a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[31]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[31]/td[4]/input").SendKeys(selectedRow["s340b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[32]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[32]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s345a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[32]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[32]/td[4]/input").SendKeys(selectedRow["s345b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[33]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[33]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s350a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[33]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[33]/td[4]/input").SendKeys(selectedRow["s350b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[34]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[34]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s355a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[34]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[34]/td[4]/input").SendKeys(selectedRow["s355b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[37]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[37]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s400a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[37]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[37]/td[4]/input").SendKeys(selectedRow["s400b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[38]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[38]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s410a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[38]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[38]/td[4]/input").SendKeys(selectedRow["s410b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[39]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[39]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s420a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[39]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[39]/td[4]/input").SendKeys(selectedRow["s420b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[40]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[40]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s430a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[40]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[40]/td[4]/input").SendKeys(selectedRow["s430b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[41]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[41]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s440a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[41]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[41]/td[4]/input").SendKeys(selectedRow["s440b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[42]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[42]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s450a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[42]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[42]/td[4]/input").SendKeys(selectedRow["s450b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[44]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[44]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s460a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[44]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[44]/td[4]/input").SendKeys(selectedRow["s460b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[47]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[47]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s510a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[47]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[47]/td[4]/input").SendKeys(selectedRow["s510b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[48]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[48]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s520a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[48]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[48]/td[4]/input").SendKeys(selectedRow["s520b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[49]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[49]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s530a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[49]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[49]/td[4]/input").SendKeys(selectedRow["s530b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[50]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[50]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s540a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[50]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[50]/td[4]/input").SendKeys(selectedRow["s540b"].ToString());

            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[54]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[54]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s600a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[54]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[54]/td[4]/input").SendKeys(selectedRow["s600b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[55]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[55]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s610a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[55]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[1]/tbody/tr[55]/td[4]/input").SendKeys(selectedRow["s610b"].ToString());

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
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[12]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s830a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[12]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[12]/td[4]/input").SendKeys(selectedRow["s830b"].ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[13]/td[3]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[13]/td[3]/input").SendKeys(Math.Round((double)selectedRow["s840a"]).ToString());
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[13]/td[4]/input").Clear();
            driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/div[2]/table[2]/tbody/tr[13]/td[4]/input").SendKeys(selectedRow["s840b"].ToString());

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
            driver.FindElementByXPath("/html/body/form/ul/li[6]/a").Click();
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
                IWebElement button = driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/table/tbody/tr/td[2]/input");

                if (File.Exists(Environment.GetFolderPath(Environment.SpecialFolder.Desktop) + "\\Village Folder\\" + state + ".csv"))
                {
                    MessageBox.Show("upload Village " + state + " File");
                }

                driver.FindElementByXPath("/html/body/form/div[6]/span/div[4]/input[1]").Submit();
                driver.FindElementByXPath("/html/body/form/ul/li[8]/a").Click();
                wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));

                driver.FindElementByXPath("/html/body/form/div[6]/span/div[3]/p[1]/a[2]").Click();
                wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));

                if (File.Exists(Environment.GetFolderPath(Environment.SpecialFolder.Desktop) + "\\Dovenmuhle Folder\\" + state + ".csv"))
                {
                    MessageBox.Show("upload Dovenmuhle " + state + " File");
                }

                driver.FindElementByXPath("/html/body/form/div[6]/span/div[4]/input[1]").Submit();
            }

            driver.FindElementByXPath("/html/body/form/ul/li[1]/a").Click();
            wait.Until(d => ((IJavaScriptExecutor)d).ExecuteScript("return document.readyState").Equals("complete"));
        }

        private void VLMBrowse_Click(object sender, EventArgs e)
        {
            openFileDialog1.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            openFileDialog1.Filter = "Excel file | *.xls; *.xlsx";
            openFileDialog1.RestoreDirectory = true;
            openFileDialog1.Title = "Select Village Data File";

            if (openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                VLoanModTB.Text = openFileDialog1.FileName;
            }
        }
    }
}
