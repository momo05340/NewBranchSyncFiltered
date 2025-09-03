using System;
using System.IO;
using ICSharpCode.SharpZipLib.Zip;
using System.Data;
using System.Data.OleDb;
using System.Collections.Generic;

using System.ComponentModel;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;
using ICSharpCode.SharpZipLib.Core;

namespace BranchBackupSyncing
{
    public partial class Main : Form
    {
        DataTable
            dtMEMBER,
            dtMEMHIS,
            dtMEMBERSIBLINGS,
            dtMEMBERTRANSFER,
            dtMEMBERADDRESS,
            dtMEMBERTRANSFEROUT,
            dtMEMBERBPH,
            dtMEMBERID,
            dtMEMBERADDRESSHISTORY,
            dtMEMBERPHONEHISTORY,
            dtLoanRegistration,
            dtLoanLedger,
            dtSDLedger,
            dtADLedger,

            dtCARegistration,
            dtCALedger,

            dtCASSISTRegistration,
            dtCASSISTLedger,

            dtBDRegistration,

            dtTSCRegistration,
            dtTSCLedger,
            dtTSCLog,

            dtTSPRegistration,
            dtTSPLedger,
            dtTSPLog,

            dtSSDRegistration,
            dtSSDLedger,

            dtTDRegistration,
            dtTDLedger,

            dtFPlanRegistration,
            dtFPlanLedger,

            dtFPlusRegistration,
            dtFPlusLedger,

            dtEDURegistration,
            dtEDULedger,

            dtPRLedger,
            dtCACLedger,
            dtHEALTHLedger,
            dtICLAIMLedger,
            dtIFIRELedger,
            dtLIBEN,
            dtLIRegistration,
            dtLILedger,
            dtMCCILedger,
            dtMLCLedger,
            dtVHCLLedger,

            dtCOMMONLedger,
            dtPREFERREDLedger
            ;

        String drive = "D:";
        String vdataName = "VDATA";
        String memberName = "\\MEMBER\\MEMMF"; //MEMBER LIST
        String memberSiblingsName = "\\MEMBER\\MEMKN"; //MEMBER SIBLINGS
        String memberAddressName = "\\MEMBER\\MEMBI"; //MEMBI MEMBER ADDRESS
        String memberTransOutName = "\\MEMBER\\MEMDEL"; //TRANS OUT
        String memberBPHName = "\\MEMBER\\MEMBP"; //MEMBP
        String memberIDName = "\\MEMBER\\IDSTAB"; //IDSTAB
        String memberADDRSName = "\\MEMBER\\ADDRS"; //MEMBP
        String memberPhoneName = "\\MEMBER\\PHONE"; //MEMBP
        String member2Name = "\\MEMBER\\MEMBI2"; //MEMBI2
        String memberHistoryName = "\\MEMBER\\MEMHIS"; //MEMBER HISTORY

        String loanRegistrationName = "\\LOANS\\LR1"; //LOAN REG
        String loanLedgerName = "\\LOANS\\LL1"; //LOAN LEDGER

        String sdLedgerName = "\\SD\\SL1"; //SAVING DEPOSIT LEDGER

        String adLedgerName = "\\SCC\\RLED"; //AMORTIZATION DEPOSIT LEDGER

        String caRegistrationName = "\\SD\\CAREG"; //CASH ADVANCE LEDGER

        String caLedgerName = "\\SD\\CALED"; //CASH ADVANCE LEDGER

        String cassistRegistrationName = "\\LOANS\\BFREG"; //COOP ASSIST REG
        String cassistLedgerName = "\\LOANS\\BFLED"; //COOP ASSIST LEDGER

        String bdRegistrationName = "\\SD\\BFDLED"; //BRIDGE DEPOSIT REG

        String tscRegistrationName = "\\SCC\\TSRC";
        String tscLedgerName = "\\SCC\\TSLC";
        String tscLogName = "\\SCC\\TSLOGC";

        String tspRegistrationName = "\\SCC\\TSRP";
        String tspLedgerName = "\\SCC\\TSLP";
        String tspLogName = "\\SCC\\TSLOGP";

        String ssdRegistrationName = "\\SSD\\SDR1"; //SSD REG
        String ssdLedgerName = "\\SSD\\SDL1"; //SSD LEDGER
        String ssdRegistrationHistoryName = "\\SSD\\SDHR1"; //SSD REG HISTORY
        String ssdLedgerHistoryName = "\\SSD\\SDHL1"; //SSD LEDGER HISTORY

        String tdRegistrationName = "\\TD\\TR1"; //TD REG
        String tdLedgerName = "\\TD\\TL1"; //TD LEDGER

        String fplanRegistrationName = "\\FP\\PR1"; //FORTUNE PLAN REG
        String fplanLedgerName = "\\FP\\PL1"; //FORTUNE PLAN LEDGER

        String fplusRegistrationName = "\\FPLUS\\UR1"; //FORTUNE PLUS REG
        String fplusLedgerName = "\\FPLUS\\UL1"; //FORTUNE PLUS LEDGER

        String eduRegistrationName = "\\EDUSECURE\\ESREG"; //EDUSECURE REG
        String eduLedgerName = "\\EDUSECURE\\ESLED"; //EDUSECURE LEDGER

        String prLedgerName = "\\SD\\PRL1"; //PATRO LEDGER

        String cacLedgerName = "\\CAC\\CAC"; //CAC LEDGER
        String healthLedgerName = "\\CAC\\HLTHCR"; //HEALTH
        String iclaimLedgerName = "\\CAC\\ICLAIM"; //ICLAIM
        String ifireLedgerName = "\\CAC\\IFIRE"; //IFIRE

        private void radioButton3_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void radioButton3_CheckedChanged_1(object sender, EventArgs e)
        {
            if (radioButton3.Checked == true)
            {
                radioButton4.Checked = false;
                textBox4.Enabled = false;
                label1.Enabled = false; 
            }
            

        }

        private void radioButton4_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton4.Checked == true)
            {
                radioButton3.Checked = false;
                textBox4.Enabled = true;
                label1.Enabled = true;
            }

        }

        private void checkBox3_CheckedChanged(object sender, EventArgs e)
        {
            checkBox4.Checked = false;
            checkBox5.Checked = true;
            checkBox6.Checked = true;
            checkBox7.Checked = true;
            checkBox8.Checked = true;
            checkBox9.Checked = true;
            checkBox10.Checked = true;
            checkBox11.Checked = true;
            checkBox12.Checked = true;
            checkBox13.Checked = true;
            checkBox14.Checked = true;
        }

        private void checkBox4_CheckedChanged(object sender, EventArgs e)
        {
            checkBox3.Checked = false;
            checkBox5.Checked = false;
            checkBox6.Checked = false;
            checkBox7.Checked = false;
            checkBox8.Checked = false;
            checkBox9.Checked = false;
            checkBox10.Checked = false;
            checkBox11.Checked = false;
            checkBox12.Checked = false;
            checkBox13.Checked = false;
            checkBox14.Checked = false;
        }

        String libenLedgerName = "\\CAC\\LIBEN"; //LIBEN
        String liLedgerName = "\\CAC\\LILED"; //LILED
        String liRegistrationName = "\\CAC\\LIREG"; //LIREG
        String mcciLedgerName = "\\CAC\\MCCI"; //MCCI
        String mlcLedgerName = "\\CAC\\MLC"; //MLC
        String vhclLedgerName = "\\CAC\\VHCL"; //VHCL

        String commonLedgerName = "\\SCC\\S8L1"; //COMMON LEDGER

        String preferredLedgerName = "\\SCC\\S9L1"; //PREFERRED LEDGER





        //string conString = "Data Source=.; Initial Catalog=myDataBase; Integrated Security=SSPI";
        //public IList<DbfFieldDescriptor> FieldDescriptors { get; set; }
        public Main()
        {
            InitializeComponent();

            setupSystemTimer();
        }

        String timeSched;
        bool isStart = false;
        //private void btnStartSchedule_Click(object sender, EventArgs e)
        //{
        //    if (!isStart)
        //    {
        //        dateTimePicker1.Enabled = false;
        //        timeSched = dateTimePicker1.Value.ToString("HH:mm:ss tt");
        //        isStart = true;

        //        MessageBox.Show("SCHEDULED SET TO \n" + timeSched);

        //        btnStartSchedule.ForeColor = Color.White;
        //        btnStartSchedule.BackColor = Color.Red;
        //        btnStartSchedule.Text = "STOP";
        //        labelRunning.Text = "RUNNING";
        //        labelRunning.ForeColor = Color.Green;
        //    }
        //    else
        //    {
        //        dateTimePicker1.Enabled = true;
        //        isStart = false;

        //        btnStartSchedule.ForeColor = Color.White;
        //        btnStartSchedule.BackColor = Color.Green;
        //        btnStartSchedule.Text = "SET AND START";
        //        labelRunning.Text = "STOPPED";
        //        labelRunning.ForeColor = Color.Red;
        //    }
        //}

        private void btnConfiguration_Click(object sender, EventArgs e)
        {
            Setting x = new Setting();
            x.ShowDialog();
        }

        private void btnCheck_Click(object sender, EventArgs e)
        {
            Cursor.Current = Cursors.WaitCursor;
            checkIfExistingInPrimary();
            Cursor.Current = Cursors.Default;
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked)
            {
                /*
                btnStart.Visible = false;
                labelProgress.Visible = false;
                labelProgress2.Visible = false;
                dtBranchList.Visible = false;
                progressBar1.Visible = false;
                progressBar2.Visible = false;
                */
                this.Size = new Size(265, 609);
            }
            else
            {
                /*
                btnStart.Visible = true;
                labelProgress.Visible = true;
                labelProgress2.Visible = true;
                dtBranchList.Visible = true;
                progressBar1.Visible = true;
                progressBar2.Visible = true;
                */
                this.Size = new Size(1171, 609);
            }
        }

        private void btnClear_Click(object sender, EventArgs e)
        {
            SqlConnection.ClearAllPools();
        }

        public void setupSystemTimer()
        {
            systemTimer.Interval = 1000;
            systemTimer.Tick += (obj, args) =>
            {
                DateTime checker = DateTime.Now;
                labelDateTime.Text = checker.ToString("MM/dd/yyyy HH:mm:ss tt");

                if (isStart && checker.ToString("HH:mm:ss tt") == timeSched)
                {
                    DateTime newCal = DateTime.Now;
                    if (checker.DayOfWeek == DayOfWeek.Monday)
                    {
                        newCal = newCal.AddDays(-3);
                    }
                    else if (checker.DayOfWeek == DayOfWeek.Sunday)
                    {
                        newCal = newCal.AddDays(-2);
                    }
                    else
                    {
                        newCal = newCal.AddDays(-1);
                    }

                    monthCalendar.SelectionStart = newCal;
                    btnCheck.PerformClick();

                    System.Threading.Thread.Sleep(3000);
                    status.Text = "Processing";
                    status.Refresh();
                    btnStart.PerformClick();
                    status.Text = "Complete";
                    status.Refresh();
                }
            };
        }

        private void btnDecode_Click(object sender, EventArgs e)
        {
            String test = textBox1.Text.Trim();

            MessageBox.Show(encodingDecoding(test, false));
        }

        public static string Decrypt(string ptxt)
        {
            string result = "";
            char achr;
            for (int i = 0; i <= ptxt.ToString().Length - 1; i++)
            {
                achr = char.Parse(ptxt.ToString().Substring(i, 1));
                int ichr = GetASCII(achr, false);
                char chr = (char)ichr;
                result += chr;
            }
            return result;
        }

        public static string Encrypt(string ptxt)
        {
            string result = "";
            char achr;
            for (int i = 0; i <= ptxt.ToString().Length - 1; i++)
            {
                achr = char.Parse(ptxt.ToString().Substring(i, 1));
                int ichr = GetASCII(achr, true);
                char chr = (char)ichr;
                result += chr;
            }
            return result;
        }

        public static int GetASCII(char Thisch, bool ed)
        {
            int n = 0;
            for (int i = 0; i <= 255; i++)
            {
                if ((char)i == Thisch)
                {
                    if (ed)
                    { n = i - 8; }
                    else
                    { n = i + 8; }
                    break;
                }
            }
            return n;
        }

        public static string ValidString(string ptxt)
        {
            string result = "";
            bool Ischar;
            char achr;
            char chr;

            for (int i = 0; i <= ptxt.ToString().Length - 1; i++)
            {
                achr = char.Parse(ptxt.ToString().Substring(i, 1));
                Ischar = ValidCharacter(achr);
                chr = achr;
                if (Ischar)
                { result += chr; }
            }
            return result;
        }

        public static bool ValidCharacter(char c)
        {
            //if ((c >= (char)65 && c <= (char)90) ||
            //    (c >= (char)97 && c <= (char)122) ||
            //    (c >= (char)48 && c <= (char)57) ||

            if ((c >= (char)65 && c <= (char)90) ||
                (c >= (char)48 && c <= (char)57))
            { return true; }
            return false;
        }

        public static String encodingDecoding(String text2, Boolean isEncrpyt)
        {
            String result = "";

            for (int i = 0; i <= text2.ToString().Length - 1; i++)
            {
                char singleChar = char.Parse(text2.Substring(i, 1));
                int ascChar = (int)singleChar;
                int nLen = 0;

                if (isEncrpyt)
                {
                    nLen = ascChar + 9;
                }
                else
                {
                    nLen = ascChar - 9;
                }

                result = result + (char)nLen;
            }

            return result;
        }

        private void btnEncode_Click(object sender, EventArgs e)
        {
            String test = textBox2.Text.Trim();

            MessageBox.Show(encodingDecoding(test, true));
        }

        public static DataTable getDBFRecord(String path, String sql)
        {
            DataTable dt = new DataTable();

            String directoryName = Path.GetDirectoryName(path);
            OleDbConnection connection = new OleDbConnection("Provider=VFPOLEDB.1;Data Source=" + directoryName + ";");
            connection.Open();

            DataTable tables = connection.GetSchema(OleDbMetaDataCollectionNames.Tables);

            OleDbCommand cmd = new OleDbCommand(sql, connection);
            OleDbDataAdapter DA = new OleDbDataAdapter(cmd);

            DA.Fill(dt);
            connection.Close();
            connection.Dispose();
            tables.Rows.Clear();
            tables.Dispose();
            cmd.Dispose();
            DA.Dispose();

            return dt;
        }

        public static int getDBFRecordCount(String path, String sql)
        {
            String directoryName = Path.GetDirectoryName(path);
            OleDbConnection connection = new OleDbConnection("Provider=VFPOLEDB.1;Data Source=" + directoryName + ";");
            connection.Open();

            OleDbCommand cmd = new OleDbCommand(sql, connection);

            int count = (Int32)cmd.ExecuteScalar();

            connection.Close();
            connection.Dispose();
            cmd.Dispose();

            return count;
        }

        public void checkIfExistingInPrimary()
        {
            String calendarYear = monthCalendar.SelectionRange.Start.ToString("yyyy");
            String calendarYear2 = monthCalendar.SelectionRange.Start.ToString("yy");
            String calendarMonth = monthCalendar.SelectionRange.Start.ToString("MM");
            String calendarDay = monthCalendar.SelectionRange.Start.ToString("dd");
            String yearmonth = textBox4.Text;

            progressBar2.Maximum = dtBranchList.Rows.Count;
            progressBar2.Value = 1;
            progressBar2.Update();

            int rowIndex = 0;
            if (checkBox1.Checked)
            {
               
                foreach (DataRow dr in dtBranch.Rows)
                {
                    bool isCheck = Convert.ToBoolean(dr["isCheck"]);
                    String brCode = dr["BR_CODE"].ToString().Trim();
                    String brName = dr["FULLDESCP"].ToString().Trim();

                    String protectedPassword = Encrypt("ID" + calendarMonth + calendarDay + calendarYear);
                    String path = "";
                    if (radioButton3.Enabled == true)
                    {
                         path = @"Z:\DATABUP\VDATA" + brCode + @"\ID" + calendarYear2 + calendarMonth + calendarDay + @"\VDATA" + brCode + ".ZIP";
                    }
                    else if (radioButton4.Enabled == true)
                    {
                         path = @"Z:\DATABUP\MONTHEND\" + yearmonth + @"\ID" + calendarYear2 + calendarMonth + brCode + @"\VDATA" + brCode + ".ZIP";
                    }
                    //String path = @"Z:\DATABUP\VDATA" + brCode + @"\ID" + calendarYear2 + calendarMonth + calendarDay + @"\VDATA" + brCode + ".ZIP";
                   // String path = @"Z:\DATABUP\MONTHEND\" + yearmonth + @"\ID" + calendarYear2 + calendarMonth + brCode + @"\VDATA" + brCode + ".ZIP";
                    if (File.Exists(path))
                    {
                        dr["isCheck"] = true;
                        dr["isPrimary"] = "YES";
                    }
                    else
                    {
                        dr["isCheck"] = false;
                        dr["isPrimary"] = "NO";
                    }

                    CoreSQL core2 = new CoreSQL("SQL_ACDIMPC");
                    core2.con.Open();
                    SqlCommand command = new SqlCommand("SELECT MAX(dtSync) as dtSyncLast from [DBO].[SYNC_RECORD] where brCode = '" + brCode + "'", core2.con);
                    //command.Parameters.AddWithValue("@zip", "india");
                    // int result = command.ExecuteNonQuery();
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            dr["syncDesc"] = reader["dtSyncLast"].ToString();
                        }
                    }

                    core2.con.Close();
                    core2.con.Dispose();

                    rowIndex++;
                }
            }
            else
            {
                foreach (DataGridViewRow row in dtBranchList.Rows)
                {
                    bool isCheck = Convert.ToBoolean(row.Cells[0].Value);
                    String brCode = row.Cells[1].Value.ToString();
                    String brName = row.Cells[2].Value.ToString();

                    labelProgress2.Text = brName;
                    labelProgress2.Refresh();
                    labelProgress2.Update();

                    progressBar2.Value = rowIndex + 1;
                    progressBar2.Update();

                    String protectedPassword = Encrypt("ID" + calendarMonth + calendarDay + calendarYear);

                    String path = "";
                    if (radioButton3.Enabled == true)
                    {
                        path = @"Z:\DATABUP\VDATA" + brCode + @"\ID" + calendarYear2 + calendarMonth + calendarDay + @"\VDATA" + brCode + ".ZIP";
                    }
                    else if (radioButton4.Enabled == true)
                    {
                        path = @"Z:\DATABUP\MONTHEND\" + yearmonth + @"\ID" + calendarYear2 + calendarMonth + brCode + @"\VDATA" + brCode + ".ZIP";
                    }
                    // String path = @"Z:\DATABUP\VDATA" + brCode + @"\ID" + calendarYear2 + calendarMonth + calendarDay + @"\VDATA" + brCode + ".ZIP";
                    //String path = @"Z:\DATABUP\MONTHEND\" + yearmonth + @"\ID" + calendarYear2 + calendarMonth + brCode + @"\VDATA" + brCode + ".ZIP";
                    if (File.Exists(path))
                    {
                        row.Cells[0].Value = true;
                        row.Cells[3].Value = "YES";
                        row.Cells[3].Style.BackColor = Color.Green;
                        row.Cells[3].Style.ForeColor = Color.White;
                    }
                    else
                    {

                        row.Cells[0].Value = false;
                        row.Cells[3].Value = "NO";
                        row.Cells[3].Style.BackColor = Color.Red;
                        row.Cells[3].Style.ForeColor = Color.White;
                    }

                    row.Cells[4].Value = "";
                    row.Cells[4].Style.BackColor = Color.White;

                    row.Cells[5].Value = "";
                    row.Cells[5].Style.BackColor = Color.White;

                    CoreSQL core2 = new CoreSQL("SQL_ACDIMPC");
                    core2.con.Open();
                    SqlCommand command = new SqlCommand("SELECT MAX(dtSync) as dtSyncLast from [DBO].[SYNC_RECORD] where brCode = '" + brCode + "'", core2.con);
                    //command.Parameters.AddWithValue("@zip", "india");
                    // int result = command.ExecuteNonQuery();
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            row.Cells[6].Value = reader["dtSyncLast"].ToString();

                            try
                            {
                                DateTime dtSyncDesc = DateTime.Parse(reader["dtSyncLast"].ToString());
                                if (dtSyncDesc.Date == DateTime.Today)
                                {
                                    row.Cells[0].Value = false;
                                }
                            }
                            catch (Exception e)
                            {

                            }

                            dtBranchList.FirstDisplayedScrollingRowIndex = rowIndex;
                            dtBranchList.Refresh();
                            dtBranchList.Update();
                        }
                    }

                    core2.con.Close();
                    core2.con.Dispose();

                    dtBranchList.FirstDisplayedScrollingRowIndex = rowIndex;
                    dtBranchList.Refresh();
                    dtBranchList.Update();

                    rowIndex++;
                }
            }

            labelProgress2.Text = "";
            labelProgress2.Refresh();
            labelProgress2.Update();
        }
        int retryCounter = 3;
        bool isOngoing = false;
        public void toProcessRestoration()
        {
            String calendarYear = monthCalendar.SelectionRange.Start.ToString("yyyy");
            String calendarYear2 = monthCalendar.SelectionRange.Start.ToString("yy");
            String calendarMonth = monthCalendar.SelectionRange.Start.ToString("MM");
            String calendarDay = monthCalendar.SelectionRange.Start.ToString("dd");
            String yearmonth = textBox4.Text;
            progressBar2.Maximum = dtBranchList.Rows.Count;
            progressBar2.Value = 1;
            progressBar2.Update();

            int rowIndex = 0;
            if (checkBox1.Checked)
            {
                progressBar2.Maximum = dtBranch.Rows.Count;
                progressBar2.Value = 1;
                progressBar2.Update();

                foreach (DataRow dr in dtBranch.Rows)
                {
                    dr["isRestore"] = "ONGOING";

                    bool isCheck = Convert.ToBoolean(dr["isCheck"]);

                    String brCode = dr["BR_CODE"].ToString();
                    String brName = dr["FULLDESCP"].ToString();

                    labelProgress2.Text = brName;
                    labelProgress2.Refresh();
                    labelProgress2.Update();

                    branchProgress.Text = (rowIndex + 1).ToString() + " / " + dtBranch.Rows.Count.ToString();
                    branchProgress.Refresh();
                    branchProgress.Update();

                    progressBar2.Maximum = dtBranch.Rows.Count;
                    progressBar2.Value = rowIndex + 1;
                    progressBar2.Update();

                    String protectedPassword = Encrypt("ID" + calendarMonth + calendarDay + calendarYear);
                    String path = "";
                    if (radioButton3.Enabled == true)
                    {
                        path = @"Z:\DATABUP\VDATA" + brCode + @"\ID" + calendarYear2 + calendarMonth + calendarDay + @"\VDATA" + brCode + ".ZIP";
                    }
                    else if (radioButton4.Enabled == true)
                    {
                        path = @"Z:\DATABUP\MONTHEND\" + yearmonth + @"\ID" + calendarYear2 + calendarMonth + brCode + @"\VDATA" + brCode + ".ZIP";
                    }
                    //String path = @"Z:\DATABUP\VDATA" + brCode + @"\ID" + calendarYear2 + calendarMonth + calendarDay + @"\VDATA" + brCode + ".ZIP";
                   // String path = @"Z:\DATABUP\MONTHEND\" + yearmonth + @"\ID" + calendarYear2 + calendarMonth + brCode + @"\VDATA" + brCode + ".ZIP";

                    if (isCheck == false)
                    {
                        dr["isRestore"] = "UNABLE TO RESTORE";

                        rowIndex++;
                        continue;
                    }

                    if (File.Exists(path))
                    {
                        dr["isCheck"] = true;
                        dr["isPrimary"] = "YES";

                        //DELETE EXISTING VDATA
                        if (System.IO.Directory.Exists(@"D:\VDATA" + brCode))
                        {
                            try
                            {
                                System.IO.Directory.Delete(@"D:\VDATA" + brCode, true);
                            }
                            catch (Exception e)
                            {
                                dr["isRestore"] = "ERROR";

                                String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                "(" +
                                    "brCode," +
                                    "module," +
                                    "errorMessage," +
                                    "createdOn " +
                                ") " +
                                "VALUES " +
                                "(" +
                                    "@brCode, " +
                                    "@module," +
                                    "@errorMessage, " +
                                    "GETDATE() " +
                                ") ";

                                CoreSQL core2 = new CoreSQL("SQL_ACDIMPC");
                                core2.OpenConnection();
                                SqlParameter[] _params;
                                _params = new SqlParameter[]{
                                    core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                    core2.createParameter("DELETING VDATA", SqlDbType.VarChar,"@module"),
                                    core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                };

                                int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);

                                core2.CloseConnection();
                                core2.Dispose();

                                continue;
                            }

                        }
                        //EXTRACT VDATA

                        var watchRestoring = System.Diagnostics.Stopwatch.StartNew();
                        String restorationStatus = ExtractZipContent(brCode, path, protectedPassword, @"D:\").ToUpper();
                        watchRestoring.Stop();
                        dr["isRestore"] = restorationStatus;

                        if (restorationStatus == "COMPLETED")
                        {
                            dr["isSync"] = "ONGOING";

                            var watch = System.Diagnostics.Stopwatch.StartNew();
                            //START SYNCING DATA
                            String syncStatus = toProcessSync(brCode, brName, Convert.ToDateTime(calendarMonth + "/" + calendarDay + "/" + calendarYear));

                            watch.Stop();

                            dr["isSync"] = syncStatus;

                            long milliseconds2 = watch.ElapsedMilliseconds;
                            long minutes2 = (milliseconds2 / 1000) / 60;
                            // formula for conversion for
                            // milliseconds to seconds
                            long seconds2 = (milliseconds2 / 1000) % 60;

                            long milliseconds = watchRestoring.ElapsedMilliseconds;
                            long minutes = (milliseconds / 1000) / 60;
                            // formula for conversion for
                            // milliseconds to seconds
                            long seconds = (milliseconds / 1000) % 60;

                            CoreSQL core2 = new CoreSQL("SQL_ACDIMPC");
                            core2.OpenConnection();

                            String lastSync = "INSERT INTO dbo.SYNC_RECORD " +
                                            "(" +
                                                "dtSync, brCode, brName, syncDescription, dtBackupRestore, restoreDescription " +
                                                ") " +
                                            " VALUES " +
                                            "(" +
                                                "GETDATE(), @brCode, @brName, @syncDescription, @dtBackupRestore, @restoreDescription" +
                                                ") ";

                            SqlParameter[] _params;
                            _params = new SqlParameter[]{
                                core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                core2.createParameter(brName, SqlDbType.VarChar,"@brName"),
                                core2.createParameter(minutes2 + " mins and " + seconds2 + " sec", SqlDbType.VarChar,"@syncDescription"),
                                core2.createParameter("ID" + calendarYear2 + calendarMonth + calendarDay, SqlDbType.VarChar,"@dtBackupRestore"),
                                core2.createParameter(minutes + " mins and " + seconds + " sec", SqlDbType.VarChar,"@restoreDescription"),
                            };

                            int exe = core2.ExecuteNonQuery_IUD_PARAMS(lastSync, _params);

                            core2.CloseConnection();

                            core2.con.Open();
                            SqlCommand command = new SqlCommand("SELECT MAX(dtSync) as dtSyncLast from [DBO].[SYNC_RECORD] where brCode = '" + brCode + "'", core2.con);
                            //command.Parameters.AddWithValue("@zip", "india");
                            // int result = command.ExecuteNonQuery();
                            using (SqlDataReader reader = command.ExecuteReader())
                            {
                                if (reader.Read())
                                {
                                    dr["syncDesc"] = reader["dtSyncLast"].ToString();
                                }
                            }

                            core2.con.Close();
                            long millisecondsT = watchRestoring.ElapsedMilliseconds + watch.ElapsedMilliseconds;
                            long minutesT = (millisecondsT / 1000) / 60;
                            // formula for conversion for
                            // milliseconds to seconds
                            long secondsT = (millisecondsT / 1000) % 60;

                            dr["remarks"] = "Total Restore and Sync : " + minutesT + " mins and " + secondsT + " sec";
                        }
                    }
                    else
                    {
                        dr["isCheck"] = false;
                        dr["isPrimary"] = "NO";
                    }
                    rowIndex++;
                }
            }
            else
            {
                progressBar2.Maximum = dtBranchList.Rows.Count;
                progressBar2.Value = 1;
                progressBar2.Update();

                foreach (DataGridViewRow row in dtBranchList.Rows)
                {
                    row.Selected = true;

                    row.Cells[4].Value = "ONGOING";
                    row.Cells[4].Style.BackColor = Color.SkyBlue;
                    row.Cells[4].Style.ForeColor = Color.White;

                    dtBranchList.FirstDisplayedScrollingRowIndex = rowIndex;
                    dtBranchList.Refresh();
                    dtBranchList.Update();

                    bool isCheck = Convert.ToBoolean(row.Cells[0].Value);

                    String brCode = row.Cells[1].Value.ToString();
                    String brName = row.Cells[2].Value.ToString();

                    labelProgress2.Text = brName;
                    labelProgress2.Refresh();
                    labelProgress2.Update();

                    branchProgress.Text = (rowIndex + 1).ToString() + " / " + dtBranchList.Rows.Count.ToString();
                    branchProgress.Refresh();
                    branchProgress.Update();

                    progressBar2.Maximum = dtBranchList.Rows.Count;
                    progressBar2.Value = rowIndex + 1;
                    progressBar2.Update();

                    String protectedPassword = Encrypt("ID" + calendarMonth + calendarDay + calendarYear);
                    String path = "";
                    if (radioButton3.Enabled == true)
                    {
                        path = @"Z:\DATABUP\VDATA" + brCode + @"\ID" + calendarYear2 + calendarMonth + calendarDay + @"\VDATA" + brCode + ".ZIP";
                    }
                    else if (radioButton4.Enabled == true)
                    {
                        path = @"Z:\DATABUP\MONTHEND\" + yearmonth + @"\ID" + calendarYear2 + calendarMonth + brCode + @"\VDATA" + brCode + ".ZIP";
                    }
                    // String path = @"Z:\DATABUP\VDATA" + brCode + @"\ID" + calendarYear2 + calendarMonth + calendarDay + @"\VDATA" + brCode + ".ZIP";
                   // String path = @"Z:\DATABUP\MONTHEND\" + yearmonth + @"\ID" + calendarYear2 + calendarMonth + brCode + @"\VDATA" + brCode + ".ZIP";
                    if (isCheck == false)
                    {
                        row.Cells[4].Value = "FAILED";
                        row.Cells[4].Style.BackColor = Color.Red;
                        row.Cells[4].Style.ForeColor = Color.White;

                        dtBranchList.FirstDisplayedScrollingRowIndex = rowIndex;
                        dtBranchList.Refresh();
                        dtBranchList.Update();

                        rowIndex++;
                        continue;
                    }

                    if (File.Exists(path))
                    {
                        row.Cells[0].Value = true;
                        row.Cells[3].Value = "YES";
                        row.Cells[3].Style.BackColor = Color.Green;
                        row.Cells[3].Style.ForeColor = Color.White;

                        //DELETE EXISTING VDATA
                        if (System.IO.Directory.Exists(@"D:\VDATA" + brCode))
                        {
                            try
                            {
                                System.IO.Directory.Delete(@"D:\VDATA" + brCode, true);
                            }
                            catch (Exception e)
                            {
                                row.Cells[4].Value = "ERROR";
                                row.Cells[4].Style.BackColor = Color.Red;
                                row.Cells[4].Style.ForeColor = Color.White;

                                dtBranchList.FirstDisplayedScrollingRowIndex = rowIndex;
                                dtBranchList.Refresh();
                                dtBranchList.Update();

                                String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                "(" +
                                    "brCode," +
                                    "module," +
                                    "errorMessage," +
                                    "createdOn " +
                                ") " +
                                "VALUES " +
                                "(" +
                                    "@brCode, " +
                                    "@module," +
                                    "@errorMessage, " +
                                    "GETDATE() " +
                                ") ";

                                CoreSQL core2 = new CoreSQL("SQL_ACDIMPC");
                                core2.OpenConnection();
                                SqlParameter[] _params;
                                _params = new SqlParameter[]{
                                    core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                    core2.createParameter("DELETING VDATA", SqlDbType.VarChar,"@module"),
                                    core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                };

                                int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);

                                core2.CloseConnection();
                                core2.Dispose();

                                continue;
                            }
                        }

                        //EXTRACT VDATA

                        var watchRestoring = System.Diagnostics.Stopwatch.StartNew();
                        String restorationStatus = ExtractZipContent(brCode, path, protectedPassword, @"D:\").ToUpper();
                        watchRestoring.Stop();
                        row.Cells[4].Value = restorationStatus;

                        if (restorationStatus == "COMPLETED")
                        {
                            row.Cells[4].Style.BackColor = Color.Green;
                            row.Cells[4].Style.ForeColor = Color.White;

                            row.Cells[5].Value = "ONGOING";
                            row.Cells[5].Style.BackColor = Color.SkyBlue;
                            row.Cells[5].Style.ForeColor = Color.White;

                            dtBranchList.FirstDisplayedScrollingRowIndex = rowIndex;
                            dtBranchList.Refresh();
                            dtBranchList.Update();

                            var watch = System.Diagnostics.Stopwatch.StartNew();
                            //START SYNCING DATA
                            String syncStatus = toProcessSync(brCode, brName, Convert.ToDateTime(calendarMonth + "/" + calendarDay + "/" + calendarYear));

                            watch.Stop();

                            row.Cells[5].Value = syncStatus;

                            if (syncStatus != "COMPLETED")
                            {
                                row.Cells[5].Style.BackColor = Color.Red;
                            }
                            else
                            {
                                row.Cells[5].Style.BackColor = Color.Green;
                            }
                            row.Cells[5].Style.ForeColor = Color.White;

                            long milliseconds2 = watch.ElapsedMilliseconds;
                            long minutes2 = (milliseconds2 / 1000) / 60;
                            // formula for conversion for
                            // milliseconds to seconds
                            long seconds2 = (milliseconds2 / 1000) % 60;

                            long milliseconds = watchRestoring.ElapsedMilliseconds;
                            long minutes = (milliseconds / 1000) / 60;
                            // formula for conversion for
                            // milliseconds to seconds
                            long seconds = (milliseconds / 1000) % 60;

                            CoreSQL core2 = new CoreSQL("SQL_ACDIMPC");
                            core2.OpenConnection();

                            String lastSync = "INSERT INTO dbo.SYNC_RECORD " +
                                            "(" +
                                                "dtSync, brCode, brName, syncDescription, dtBackupRestore, restoreDescription " +
                                                ") " +
                                            " VALUES " +
                                            "(" +
                                                "GETDATE(), @brCode, @brName, @syncDescription, @dtBackupRestore, @restoreDescription" +
                                                ") ";

                            SqlParameter[] _params;
                            _params = new SqlParameter[]{
                                core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                core2.createParameter(brName, SqlDbType.VarChar,"@brName"),
                                core2.createParameter(minutes2 + " mins and " + seconds2 + " sec", SqlDbType.VarChar,"@syncDescription"),
                                core2.createParameter("ID" + calendarYear2 + calendarMonth + calendarDay, SqlDbType.VarChar,"@dtBackupRestore"),
                                core2.createParameter(minutes + " mins and " + seconds + " sec", SqlDbType.VarChar,"@restoreDescription"),
                            };

                            int exe = core2.ExecuteNonQuery_IUD_PARAMS(lastSync, _params);

                            core2.CloseConnection();

                            core2 = new CoreSQL("SQL_ACDIMPC");
                            core2.con.Open();
                            SqlCommand command = new SqlCommand("SELECT MAX(dtSync) as dtSyncLast from [DBO].[SYNC_RECORD] where brCode = '" + brCode + "'", core2.con);
                            //command.Parameters.AddWithValue("@zip", "india");
                            // int result = command.ExecuteNonQuery();
                            using (SqlDataReader reader = command.ExecuteReader())
                            {
                                if (reader.Read())
                                {
                                    row.Cells[6].Value = reader["dtSyncLast"].ToString();
                                    //reader["id"]));
                                }
                            }

                            core2.con.Close();
                            long millisecondsT = watchRestoring.ElapsedMilliseconds + watch.ElapsedMilliseconds;
                            long minutesT = (millisecondsT / 1000) / 60;
                            // formula for conversion for
                            // milliseconds to seconds
                            long secondsT = (millisecondsT / 1000) % 60;

                            row.Cells[7].Value = "Total Restore and Sync : " + minutesT + " mins and " + secondsT + " sec";

                            dtBranchList.FirstDisplayedScrollingRowIndex = rowIndex;
                            dtBranchList.Refresh();
                            dtBranchList.Update();

                        }
                        else
                        {
                            row.Cells[4].Style.BackColor = Color.Red;
                            row.Cells[4].Style.ForeColor = Color.White;

                        }

                    }
                    else
                    {
                        row.Cells[0].Value = false;
                        row.Cells[3].Value = "NO";
                        row.Cells[3].Style.BackColor = Color.Red;
                        row.Cells[3].Style.ForeColor = Color.White;
                    }

                    dtBranchList.FirstDisplayedScrollingRowIndex = rowIndex;
                    dtBranchList.Refresh();
                    dtBranchList.Update();

                    rowIndex++;
                }

                if (checkBox2.Checked)
                {
                    retryCounter--;
                    if (retryCounter > 0)
                    {
                        btnCheck.PerformClick();
                        System.Threading.Thread.Sleep(10000);
                        btnStart.PerformClick();
                    }
                    else
                    {
                        retryCounter = 3;
                    }
                }
            }

            labelProgress2.Text = "";
            labelProgress2.Refresh();
            labelProgress2.Update();
        }

        public String toProcessSync(String brCode, String brName, DateTime backupedDate)
        {
            String status = "COMPLETED";
            int errorCounter = 0;

            labelProgress.Text = "Initiating...";
            labelProgress.Update();

            var watch = System.Diagnostics.Stopwatch.StartNew();

            labelProgress.Text = "Reading DBF Files...";
            labelProgress.Update();

            #region DBF DIRECTORY
            String loanRegistrationPath = @"" + drive + "\\" + vdataName + brCode + loanRegistrationName + brCode + ".DBF";
            String loanLedgerPath = @"" + drive + "\\" + vdataName + brCode + loanLedgerName + brCode + ".DBF";

            String sdLedgerPath = @"" + drive + "\\" + vdataName + brCode + sdLedgerName + brCode + ".DBF";

            String adLedgerPath = @"" + drive + "\\" + vdataName + brCode + adLedgerName + brCode + ".DBF";

            String caRegistrationPath = @"" + drive + "\\" + vdataName + brCode + caRegistrationName + brCode + ".DBF";
            String caLedgerPath = @"" + drive + "\\" + vdataName + brCode + caLedgerName + brCode + ".DBF";

            String cassistRegistrationPath = @"" + drive + "\\" + vdataName + brCode + cassistRegistrationName + brCode + ".DBF";
            String cassistLedgerPath = @"" + drive + "\\" + vdataName + brCode + cassistLedgerName + brCode + ".DBF";

            String bdRegistrationPath = @"" + drive + "\\" + vdataName + brCode + bdRegistrationName + brCode + ".DBF";

            String tscRegistrationPath = @"" + drive + "\\" + vdataName + brCode + tscRegistrationName + brCode + ".DBF";
            String tscLedgerPath = @"" + drive + "\\" + vdataName + brCode + tscLedgerName + brCode + ".DBF";
            String tscLogPath = @"" + drive + "\\" + vdataName + brCode + tscLogName + brCode + ".DBF";

            String tspRegistrationPath = @"" + drive + "\\" + vdataName + brCode + tspRegistrationName + brCode + ".DBF";
            String tspLedgerPath = @"" + drive + "\\" + vdataName + brCode + tspLedgerName + brCode + ".DBF";
            String tspLogPath = @"" + drive + "\\" + vdataName + brCode + tspLogName + brCode + ".DBF";

            String memberPath = @"" + drive + "\\" + vdataName + brCode + memberName + brCode + ".DBF";
            String memberSiblingsPath = @"" + drive + "\\" + vdataName + brCode + memberSiblingsName + brCode + ".DBF";
            String memberAddressPath = @"" + drive + "\\" + vdataName + brCode + memberAddressName + brCode + ".DBF";
            String memberTransOutPath = @"" + drive + "\\" + vdataName + brCode + memberTransOutName + brCode + ".DBF";
            String memberBPHPath = @"" + drive + "\\" + vdataName + brCode + memberBPHName + brCode + ".DBF";
            String memberIDPath = @"" + drive + "\\" + vdataName + brCode + memberIDName + brCode + ".DBF";
            String memberAddressHistoryPath = @"" + drive + "\\" + vdataName + brCode + memberADDRSName + brCode + ".DBF";
            String memberPhoneHistoryPath = @"" + drive + "\\" + vdataName + brCode + memberPhoneName + brCode + ".DBF";
            String member2Path = @"" + drive + "\\" + vdataName + brCode + member2Name + brCode + ".DBF";
            String memberHistoryPath = @"" + drive + "\\" + vdataName + brCode + memberHistoryName + brCode + ".DBF";

            String commonLedgerPath = @"" + drive + "\\" + vdataName + brCode + commonLedgerName + brCode + ".DBF";
            String preferredLedgerPath = @"" + drive + "\\" + vdataName + brCode + preferredLedgerName + brCode + ".DBF";

            String ssdRegistrationPath = @"" + drive + "\\" + vdataName + brCode + ssdRegistrationName + brCode + ".DBF";
            String ssdLedgerPath = @"" + drive + "\\" + vdataName + brCode + ssdLedgerName + brCode + ".DBF";
            String ssdRegistrationHistoryPath = @"" + drive + "\\" + vdataName + brCode + ssdRegistrationHistoryName + brCode + ".DBF";
            String ssdLedgerHistoryPath = @"" + drive + "\\" + vdataName + brCode + ssdLedgerHistoryName + brCode + ".DBF";

            String tdRegistrationPath = @"" + drive + "\\" + vdataName + brCode + tdRegistrationName + brCode + ".DBF";
            String tdLedgerPath = @"" + drive + "\\" + vdataName + brCode + tdLedgerName + brCode + ".DBF";

            String fplanRegistrationPath = @"" + drive + "\\" + vdataName + brCode + fplanRegistrationName + brCode + ".DBF";
            String fplanLedgerPath = @"" + drive + "\\" + vdataName + brCode + fplanLedgerName + brCode + ".DBF";

            String fplusRegistrationPath = @"" + drive + "\\" + vdataName + brCode + fplusRegistrationName + brCode + ".DBF";
            String fplusLedgerPath = @"" + drive + "\\" + vdataName + brCode + fplusLedgerName + brCode + ".DBF";

            String eduRegistrationPath = @"" + drive + "\\" + vdataName + brCode + eduRegistrationName + brCode + ".DBF";
            String eduLedgerPath = @"" + drive + "\\" + vdataName + brCode + eduLedgerName + brCode + ".DBF";

            String prLedgerPath = @"" + drive + "\\" + vdataName + brCode + prLedgerName + brCode + ".DBF";

            String cacLedgerPath = @"" + drive + "\\" + vdataName + brCode + cacLedgerName + brCode + ".DBF";
            String healthLedgerPath = @"" + drive + "\\" + vdataName + brCode + healthLedgerName + brCode + ".DBF";
            String iclaimLedgerPath = @"" + drive + "\\" + vdataName + brCode + iclaimLedgerName + brCode + ".DBF";
            String ifireLedgerPath = @"" + drive + "\\" + vdataName + brCode + ifireLedgerName + brCode + ".DBF";
            String libenLedgerPath = @"" + drive + "\\" + vdataName + brCode + libenLedgerName + brCode + ".DBF";
            String liRegistrationPath = @"" + drive + "\\" + vdataName + brCode + liRegistrationName + brCode + ".DBF";
            String liLedgerPath = @"" + drive + "\\" + vdataName + brCode + liLedgerName + brCode + ".DBF";
            String mcciLedgerPath = @"" + drive + "\\" + vdataName + brCode + mcciLedgerName + brCode + ".DBF";
            String mlcLedgerPath = @"" + drive + "\\" + vdataName + brCode + mlcLedgerName + brCode + ".DBF";
            String vhclLedgerPath = @"" + drive + "\\" + vdataName + brCode + vhclLedgerName + brCode + ".DBF";
            #endregion

            String path;
            String tableName;
            String sql;

            labelProgress.Text = "Syncing MEMBER Files...";
            labelProgress.Update();

            progressBar2.Minimum = 1;
            progressBar2.Maximum = 25;
            progressBar2.Step = 1;

            progressBar2.Value = 1;
            progressBar2.Refresh();
            progressBar2.Update();

            CoreSQL core2 = new CoreSQL("SQL_ACDIMPC");
            //SqlConnection.ClearAllPools();

            #region MEMBERLIST 
            //MEMBER INFO AND MEMBER BALANCES
            path = memberPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT SCNO, BR, AFSN, PIN, RNKCD, FN, GN, MN, SX, NETPAY, UNIT, CHLDUNIT, BRSVC, " +
                "DOM, DOB, HELD, UCODE, MT, NM, ATM, CONTROLN, PENIDXDT, PENID, OFFICE, ISPEN," +
                "CONTROLN2, PREMEM, ED, LAT, LON, LDATE, DTYPE, GEN, PERAHUB, PBNO, DOD, MEMSTAT, NFSU, NRANK, " +
                "RDRBAL, RDWBAL, RDTRDATE, RDLUPDTE, RDCTR, RDINTBAL, " +
                "SDRBAL, SDWBAL, SDTRDATE, SDLUPDTE, SDCTR, " +
                "CARBAL, CAWBAL, CATRDATE, CALUPDTE, CACTR, CAINTBAL, " +
                "S8RBAL, S8WBAL, S8TRDATE, S8LUPDTE, S8CTR, " +
                "S9RBAL, S9WBAL, S9TRDATE, S9LUPDTE, S9CTR, " +
                "SRRBAL, PRRBAL, " +
                "INTAMT, " +
                "'' AS ASOFDATA," +
                "'' AS PDATEE," +
                "'' AS BRNAME FROM " + tableName + " WHERE TRIM(SCNO) != ''";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMBER = getDBFRecord(path, sql);

                    if (dtMEMBER.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMEMBER.Rows)
                        {
                            String SCNO = dr["SCNO"].ToString().Trim();
                            dr["SCNO"] = SCNO;
                            String AFSN = dr["AFSN"].ToString().Trim();
                            dr["AFSN"] = AFSN;
                            dr["BR"] = dr["BR"].ToString().Trim();

                            dr["RNKCD"] = dr["RNKCD"].ToString().Trim();

                            dr["FN"] = encodingDecoding(dr["Fn"].ToString().Trim(), false).Trim();
                            dr["GN"] = encodingDecoding(dr["Gn"].ToString().Trim(), false).Trim();
                            dr["MN"] = encodingDecoding(dr["Mn"].ToString().Trim(), false).Trim();

                            dr["NM"] = dr["NM"].ToString().Trim();

                            dr["SX"] = Convert.ToBoolean(dr["SX"]) == true ? 1 : 0;

                            dr["UNIT"] = dr["UNIT"].ToString().Trim();
                            dr["CHLDUNIT"] = dr["CHLDUNIT"].ToString().Trim();
                            dr["BRSVC"] = dr["BRSVC"].ToString().Trim();

                            dr["HELD"] = Convert.ToBoolean(dr["HELD"]) == true ? 1 : 0;

                            dr["UCODE"] = dr["UCODE"].ToString().Trim();

                            dr["MT"] = dr["MT"].ToString().Trim();
                            dr["PIN"] = dr["PIN"].ToString().Trim();
                            dr["ATM"] = dr["ATM"].ToString().Trim();

                            dr["CONTROLN"] = dr["CONTROLN"].ToString().TrimEnd();
                            dr["PENID"] = dr["PENID"].ToString().TrimEnd();
                            dr["OFFICE"] = dr["OFFICE"].ToString().TrimEnd();

                            dr["ISPEN"] = Convert.ToBoolean(dr["ISPEN"]) == true ? 1 : 0;

                            dr["CONTROLN2"] = dr["CONTROLN2"].ToString().TrimEnd();

                            dr["ED"] = Convert.ToBoolean(dr["ED"]) == true ? 1 : 0;

                            if (dr["PIN"].ToString().TrimEnd() == "")
                            {
                                dr["PIN"] = SCNO.Substring(SCNO.Length - 4);
                            }

                            dr["LAT"] = dr["LAT"].ToString().TrimEnd();
                            dr["LON"] = dr["LON"].ToString().TrimEnd();

                            dr["PERAHUB"] = dr["PERAHUB"].ToString().TrimEnd();
                            dr["PBNO"] = dr["PBNO"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                            dr["BRNAME"] = brName;
                            dr["ASOFDATA"] = backupedDate;
                        }

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        List<DataTable> dtMEMBERList = splitTableM(dtMEMBER, 1);

                        //MEMMF
                        String delete = "DELETE FROM [dbo].[MEMMF] WHERE BR = '" + brCode + "'";

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMMF]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("AFSN", "AFSN");
                                sqlbc.ColumnMappings.Add("BR", "BR");
                                sqlbc.ColumnMappings.Add("RNKCD", "RNKCD");
                                sqlbc.ColumnMappings.Add("FN", "FN");
                                sqlbc.ColumnMappings.Add("GN", "GN");
                                sqlbc.ColumnMappings.Add("MN", "MN");
                                sqlbc.ColumnMappings.Add("NM", "NM");
                                sqlbc.ColumnMappings.Add("SX", "GENDER");
                                sqlbc.ColumnMappings.Add("NETPAY", "NETPAY");
                                sqlbc.ColumnMappings.Add("UNIT", "UNIT");
                                sqlbc.ColumnMappings.Add("CHLDUNIT", "CHLDUNIT");

                                sqlbc.ColumnMappings.Add("BRSVC", "BRSVC");

                                sqlbc.ColumnMappings.Add("DOM", "DOM");
                                sqlbc.ColumnMappings.Add("DOB", "DOB");

                                sqlbc.ColumnMappings.Add("HELD", "HELD");

                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                //sqlbc.ColumnMappings.Add("PDATE", "PDATE");

                                sqlbc.ColumnMappings.Add("MT", "MT");
                                sqlbc.ColumnMappings.Add("PIN", "PIN");
                                sqlbc.ColumnMappings.Add("ATM", "ATM");

                                sqlbc.ColumnMappings.Add("CONTROLN", "CONTROLN");
                                sqlbc.ColumnMappings.Add("PENIDXDT", "PENIDXDT");
                                sqlbc.ColumnMappings.Add("PENID", "PENID");
                                sqlbc.ColumnMappings.Add("OFFICE", "OFFICE");
                                sqlbc.ColumnMappings.Add("ISPEN", "ISPEN");
                                sqlbc.ColumnMappings.Add("CONTROLN2", "CONTROLN2");
                                sqlbc.ColumnMappings.Add("PREMEM", "PREMEM");
                                sqlbc.ColumnMappings.Add("ED", "ED");
                                sqlbc.ColumnMappings.Add("GEN", "SUFFIX");
                                sqlbc.ColumnMappings.Add("LAT", "LAT");
                                sqlbc.ColumnMappings.Add("LON", "LON");

                                sqlbc.ColumnMappings.Add("LDATE", "LDATE");
                                sqlbc.ColumnMappings.Add("DTYPE", "DTYPE");
                                sqlbc.ColumnMappings.Add("PERAHUB", "PERAHUB");
                                sqlbc.ColumnMappings.Add("PBNO", "PBNO");
                                sqlbc.ColumnMappings.Add("DOD", "DOD");
                                sqlbc.ColumnMappings.Add("MEMSTAT", "MEMSTAT");
                                sqlbc.ColumnMappings.Add("NFSU", "NFSU");
                                sqlbc.ColumnMappings.Add("NRANK", "NRANK");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER INFO DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //MEMBERS_INFO
                        delete = "DELETE FROM [dbo].[MEMBERS_INFO] WHERE BR = '" + brCode + "'";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_INFO]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("AFSN", "AFSN");
                                sqlbc.ColumnMappings.Add("RNKCD", "RNKCD");
                                //TTL MISSING
                                sqlbc.ColumnMappings.Add("FN", "FN");
                                sqlbc.ColumnMappings.Add("GN", "GN");
                                sqlbc.ColumnMappings.Add("MN", "MN");
                                sqlbc.ColumnMappings.Add("NM", "NM");
                                sqlbc.ColumnMappings.Add("GEN", "SUFFIX");
                                sqlbc.ColumnMappings.Add("SX", "GENDER");
                                sqlbc.ColumnMappings.Add("UNIT", "UNIT");
                                sqlbc.ColumnMappings.Add("CHLDUNIT", "CHLDUNIT");
                                sqlbc.ColumnMappings.Add("BRSVC", "BRSVC");
                                sqlbc.ColumnMappings.Add("DOM", "DOM");
                                sqlbc.ColumnMappings.Add("DOB", "DOB");
                                //BIRTHPLACE MISSING
                                sqlbc.ColumnMappings.Add("BR", "BR");
                                sqlbc.ColumnMappings.Add("OFFICE", "OFFICE");
                                sqlbc.ColumnMappings.Add("HELD", "HELD");
                                sqlbc.ColumnMappings.Add("MT", "MT");
                                sqlbc.ColumnMappings.Add("DTYPE", "DTYPE");
                                sqlbc.ColumnMappings.Add("MEMSTAT", "MEMSTAT");
                                sqlbc.ColumnMappings.Add("DOD", "DOD");
                                sqlbc.ColumnMappings.Add("NFSU", "NFSU");
                                sqlbc.ColumnMappings.Add("NRANK", "NRANK");
                                sqlbc.ColumnMappings.Add("PIN", "PIN");
                                sqlbc.ColumnMappings.Add("BRNAME", "BRNAME");
                                sqlbc.ColumnMappings.Add("ASOFDATA", "ASOFDATA");
                                //STAT - CIVILSTATUS

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER INFO DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //MEMBERS_BALANCES
                        delete = "DELETE FROM [dbo].[MEMBERS_BALANCES] WHERE BR = '" + brCode + "'";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_BALANCES]";
                                //sqlbc.DestinationTableName = "dbo.LOAN_REG_ALL";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("BR", "BR");

                                sqlbc.ColumnMappings.Add("SDRBAL", "SDRBAL");
                                sqlbc.ColumnMappings.Add("SDWBAL", "SDWBAL");
                                sqlbc.ColumnMappings.Add("SDTRDATE", "SDTRDATE");
                                sqlbc.ColumnMappings.Add("SDLUPDTE", "SDLUPDTE");
                                sqlbc.ColumnMappings.Add("SDCTR", "SDCTR");

                                sqlbc.ColumnMappings.Add("RDRBAL", "RDRBAL");
                                sqlbc.ColumnMappings.Add("RDWBAL", "RDWBAL");
                                sqlbc.ColumnMappings.Add("RDTRDATE", "RDTRDATE");
                                sqlbc.ColumnMappings.Add("RDLUPDTE", "RDLUPDTE");
                                sqlbc.ColumnMappings.Add("RDCTR", "RDCTR");
                                sqlbc.ColumnMappings.Add("RDINTBAL", "RDINTBAL");

                                sqlbc.ColumnMappings.Add("S8RBAL", "S8RBAL");
                                sqlbc.ColumnMappings.Add("S8WBAL", "S8WBAL");
                                sqlbc.ColumnMappings.Add("S8TRDATE", "S8TRDATE");
                                sqlbc.ColumnMappings.Add("S8LUPDTE", "S8LUPDTE");
                                sqlbc.ColumnMappings.Add("S8CTR", "S8CTR");

                                sqlbc.ColumnMappings.Add("S9RBAL", "S9RBAL");
                                sqlbc.ColumnMappings.Add("S9WBAL", "S9WBAL");
                                sqlbc.ColumnMappings.Add("S9TRDATE", "S9TRDATE");
                                sqlbc.ColumnMappings.Add("S9LUPDTE", "S9LUPDTE");
                                sqlbc.ColumnMappings.Add("S9CTR", "S9CTR");

                                sqlbc.ColumnMappings.Add("CARBAL", "CARBAL");
                                sqlbc.ColumnMappings.Add("CAWBAL", "CAWBAL");
                                sqlbc.ColumnMappings.Add("CATRDATE", "CATRDATE");
                                sqlbc.ColumnMappings.Add("CALUPDTE", "CALUPDTE");
                                sqlbc.ColumnMappings.Add("CACTR", "CACTR");
                                sqlbc.ColumnMappings.Add("CAINTBAL", "CAINTBAL");

                                sqlbc.ColumnMappings.Add("INTAMT", "INTAMT");
                                sqlbc.ColumnMappings.Add("SRRBAL", "SRRBAL");
                                sqlbc.ColumnMappings.Add("PRRBAL", "PRRBAL");

                                sqlbc.ColumnMappings.Add("PERAHUB", "PERAHUB");
                                sqlbc.ColumnMappings.Add("PBNO", "PBNO");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER BALANCE DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //MEMBERS_PENSIONER_INFO
                        delete = "DELETE FROM [dbo].[MEMBERS_PENSIONER_INFO] WHERE BR = '" + brCode + "'";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_PENSIONER_INFO]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PENID", "PENID");
                                sqlbc.ColumnMappings.Add("PENIDXDT", "PENIDXDT");
                                sqlbc.ColumnMappings.Add("ISPEN", "ISPEN");
                                sqlbc.ColumnMappings.Add("CONTROLN", "CONTROLN");
                                sqlbc.ColumnMappings.Add("CONTROLN2", "CONTROLN2");

                                sqlbc.ColumnMappings.Add("BR", "BR");
                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER PENSIONER INFO DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMEMBERList.Clear();
                        dtMEMBER.Rows.Clear();
                        dtMEMBER.Dispose();
                    }

                    dtMEMBER.Rows.Clear();
                    dtMEMBER.Dispose();
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING MEMMF DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in MEMMF File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping MEMMF File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            //MEMBI MEMBER ADDRESS
            path = memberAddressPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT " +
                " SCNO, POSITION, GROSS_PAY, TIN, EDATE, RDATE, " +
                " STAT, " +
                " CTC, DATE, PLACE, " +
                " RTYPE, ORTYPE, HEIGHT, WEIGHT, " +
                " CELLPHONE, CELLPHONE2, OFFPHONE, LANDPHONE, EMAIL, BIRTHPLACE, RELIGION, " +

                " BLOODTYPE, YRSSERVICE, RESKWELA, SCID, PWDID, " +
                " PENDATE, " +
                " OCCUP, SICHILD, HEA, WUPDATE, MAILADRS, FMODATA, " +
                " GINAME, GIAFSN, GIBR, GIRELATE, GIADDRS, GIPHONE, " +
                " SIGN, SIFN, SIMN, SIDOB, SIMARRIED, " +
                " ECINAME, ECIADDRS, ECIPHONE, ECIIDATE, ECIXDATE, ECISTATUS, ECISN, ECIBR, ECIRELATE, " +
                " GEN, FLN, FGN, FMN, " +
                " FSUFFIX, MLN, MGN, MMN, " +
                " REGION1, PROV1, CITY1, BRGY1, ZIP1, HOUSE1, STREET1, BARANG1, OWNED1, ODATE1, " +
                " REGION2, PROV2, CITY2, BRGY2, ZIP2, HOUSE2, STREET2, BARANG2, OWNED2, ODATE2, " +
                " REGION3, PROV3, CITY3, BRGY3, ZIP3, HOUSE3, STREET3, BARANG3, OWNED3, ODATE3, " +
                " '' AS BR " +
                " FROM " + tableName + " WHERE TRIM(SCNO) != '' AND SICHILD < 99999 AND MAILADRS < 9 ";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMBERADDRESS = getDBFRecord(path, sql);

                    if (dtMEMBERADDRESS.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMEMBERADDRESS.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["POSITION"] = dr["POSITION"].ToString().TrimEnd();
                            dr["STAT"] = dr["STAT"].ToString().TrimEnd();
                            dr["CTC"] = dr["CTC"].ToString().TrimEnd();
                            dr["TIN"] = dr["TIN"].ToString().TrimEnd();

                            dr["PLACE"] = dr["PLACE"].ToString().TrimEnd();
                            dr["CELLPHONE"] = dr["CELLPHONE"].ToString().TrimEnd();

                            dr["RTYPE"] = dr["RTYPE"].ToString().TrimEnd();
                            dr["ORTYPE"] = dr["ORTYPE"].ToString().TrimEnd();

                            dr["CELLPHONE2"] = dr["CELLPHONE2"].ToString().TrimEnd();
                            dr["OFFPHONE"] = dr["OFFPHONE"].ToString().TrimEnd();
                            dr["LANDPHONE"] = dr["LANDPHONE"].ToString().TrimEnd();
                            dr["EMAIL"] = dr["EMAIL"].ToString().TrimEnd();
                            dr["BIRTHPLACE"] = dr["BIRTHPLACE"].ToString().TrimEnd();
                            dr["RELIGION"] = dr["RELIGION"].ToString().TrimEnd();
                            dr["BLOODTYPE"] = dr["BLOODTYPE"].ToString().TrimEnd();

                            dr["ECINAME"] = dr["ECINAME"].ToString().TrimEnd();
                            dr["ECIADDRS"] = dr["ECIADDRS"].ToString().TrimEnd();
                            dr["ECIPHONE"] = dr["ECIPHONE"].ToString().TrimEnd();
                            dr["ECISTATUS"] = dr["ECISTATUS"].ToString().TrimEnd();
                            dr["ECISN"] = dr["ECISN"].ToString().TrimEnd();
                            dr["ECIBR"] = dr["ECIBR"].ToString().TrimEnd();
                            dr["ECIRELATE"] = dr["ECIRELATE"].ToString().TrimEnd();

                            dr["GINAME"] = dr["GINAME"].ToString().TrimEnd();
                            dr["GIAFSN"] = dr["GIAFSN"].ToString().TrimEnd();
                            dr["GIBR"] = dr["GIBR"].ToString().TrimEnd();
                            dr["GIRELATE"] = dr["GIRELATE"].ToString().TrimEnd();
                            dr["GIADDRS"] = dr["GIADDRS"].ToString().TrimEnd();
                            dr["GIPHONE"] = dr["GIPHONE"].ToString().TrimEnd();

                            dr["SIGN"] = dr["SIGN"].ToString().TrimEnd();
                            dr["SIFN"] = dr["SIFN"].ToString().TrimEnd();
                            dr["SIMN"] = dr["SIMN"].ToString().TrimEnd();

                            dr["RESKWELA"] = dr["RESKWELA"].ToString().TrimEnd();
                            dr["SCID"] = dr["SCID"].ToString().TrimEnd();
                            dr["PWDID"] = dr["PWDID"].ToString().TrimEnd();

                            dr["OCCUP"] = dr["OCCUP"].ToString().TrimEnd();
                            dr["HEA"] = dr["HEA"].ToString().TrimEnd();

                            dr["WUPDATE"] = dr["WUPDATE"].ToString().TrimEnd();
                            dr["FMODATA"] = dr["FMODATA"].ToString().TrimEnd();

                            dr["GEN"] = dr["GEN"].ToString().TrimEnd();
                            dr["FLN"] = dr["FLN"].ToString().TrimEnd();
                            dr["FGN"] = dr["FGN"].ToString().TrimEnd();
                            dr["FMN"] = dr["FMN"].ToString().TrimEnd();
                            dr["FSUFFIX"] = dr["FSUFFIX"].ToString().TrimEnd();
                            dr["MLN"] = dr["MLN"].ToString().TrimEnd();
                            dr["MGN"] = dr["MGN"].ToString().TrimEnd();
                            dr["MMN"] = dr["MMN"].ToString().TrimEnd();

                            dr["ZIP1"] = dr["ZIP1"].ToString().TrimEnd();
                            dr["ZIP2"] = dr["ZIP2"].ToString().TrimEnd();
                            dr["ZIP3"] = dr["ZIP3"].ToString().TrimEnd();

                            dr["HOUSE1"] = dr["HOUSE1"].ToString().TrimEnd();
                            dr["HOUSE2"] = dr["HOUSE2"].ToString().TrimEnd();
                            dr["HOUSE3"] = dr["HOUSE3"].ToString().TrimEnd();

                            dr["STREET1"] = dr["STREET1"].ToString().TrimEnd();
                            dr["STREET2"] = dr["STREET2"].ToString().TrimEnd();
                            dr["STREET3"] = dr["STREET3"].ToString().TrimEnd();

                            dr["BARANG1"] = dr["BARANG1"].ToString().TrimEnd();
                            dr["BARANG2"] = dr["BARANG2"].ToString().TrimEnd();
                            dr["BARANG3"] = dr["BARANG3"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        List<DataTable> dtMEMBERADDRESSList = splitTableM(dtMEMBERADDRESS, 1);

                        //MEMBI
                        String delete = "DELETE FROM [dbo].[MEMBI] WHERE BR = '" + brCode + "'";

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERADDRESSList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBI]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");

                                sqlbc.ColumnMappings.Add("POSITION", "POSITION");
                                sqlbc.ColumnMappings.Add("GROSS_PAY", "GROSS_PAY");
                                sqlbc.ColumnMappings.Add("TIN", "TIN");
                                sqlbc.ColumnMappings.Add("EDATE", "EDATE");
                                sqlbc.ColumnMappings.Add("RDATE", "RDATE");
                                sqlbc.ColumnMappings.Add("STAT", "CIVILSTATUS");

                                sqlbc.ColumnMappings.Add("CTC", "CTC");
                                sqlbc.ColumnMappings.Add("DATE", "CTCDATE");
                                sqlbc.ColumnMappings.Add("PLACE", "CTCPLACE");

                                sqlbc.ColumnMappings.Add("RTYPE", "RTYPE");
                                sqlbc.ColumnMappings.Add("ORTYPE", "ORTYPE");

                                sqlbc.ColumnMappings.Add("HEIGHT", "HEIGHT");
                                sqlbc.ColumnMappings.Add("WEIGHT", "WEIGHT");

                                sqlbc.ColumnMappings.Add("CELLPHONE", "CELLPHONE");
                                sqlbc.ColumnMappings.Add("CELLPHONE2", "CELLPHONE2");
                                sqlbc.ColumnMappings.Add("OFFPHONE", "OFFPHONE");
                                sqlbc.ColumnMappings.Add("LANDPHONE", "LANDPHONE");
                                sqlbc.ColumnMappings.Add("EMAIL", "EMAIL");
                                sqlbc.ColumnMappings.Add("BIRTHPLACE", "BIRTHPLACE");
                                sqlbc.ColumnMappings.Add("RELIGION", "RELIGION");
                                sqlbc.ColumnMappings.Add("BLOODTYPE", "BLOODTYPE");
                                sqlbc.ColumnMappings.Add("YRSSERVICE", "YRSSERVICE");

                                sqlbc.ColumnMappings.Add("RESKWELA", "RESKWELA");
                                sqlbc.ColumnMappings.Add("SCID", "SCID");
                                sqlbc.ColumnMappings.Add("PWDID", "PWDID");
                                sqlbc.ColumnMappings.Add("PENDATE", "PENDATE");
                                sqlbc.ColumnMappings.Add("MAILADRS", "MAILADRS");
                                sqlbc.ColumnMappings.Add("OCCUP", "OCCUP");
                                sqlbc.ColumnMappings.Add("SICHILD", "SICHILD");
                                sqlbc.ColumnMappings.Add("HEA", "HEA");
                                sqlbc.ColumnMappings.Add("WUPDATE", "WUPDATE");
                                sqlbc.ColumnMappings.Add("FMODATA", "FMODATA");

                                sqlbc.ColumnMappings.Add("GINAME", "GINAME");
                                sqlbc.ColumnMappings.Add("GIAFSN", "GIAFSN");
                                sqlbc.ColumnMappings.Add("GIBR", "GIBR");
                                sqlbc.ColumnMappings.Add("GIRELATE", "GIRELATE");
                                sqlbc.ColumnMappings.Add("GIADDRS", "GIADDRS");
                                sqlbc.ColumnMappings.Add("GIPHONE", "GIPHONE");

                                sqlbc.ColumnMappings.Add("SIGN", "SIGN");
                                sqlbc.ColumnMappings.Add("SIFN", "SIFN");
                                sqlbc.ColumnMappings.Add("SIMN", "SIMN");
                                sqlbc.ColumnMappings.Add("SIDOB", "SIDOB");
                                sqlbc.ColumnMappings.Add("SIMARRIED", "SIMARRIED");

                                sqlbc.ColumnMappings.Add("ECINAME", "ECINAME");
                                sqlbc.ColumnMappings.Add("ECIADDRS", "ECIADDRS");
                                sqlbc.ColumnMappings.Add("ECIPHONE", "ECIPHONE");
                                sqlbc.ColumnMappings.Add("ECIIDATE", "ECIIDATE");
                                sqlbc.ColumnMappings.Add("ECIXDATE", "ECIXDATE");
                                sqlbc.ColumnMappings.Add("ECISTATUS", "ECISTATUS");
                                sqlbc.ColumnMappings.Add("ECISN", "ECISN");
                                sqlbc.ColumnMappings.Add("ECIBR", "ECIBR");
                                sqlbc.ColumnMappings.Add("ECIRELATE", "ECIRELATE");

                                sqlbc.ColumnMappings.Add("GEN", "FSUFFIX");
                                sqlbc.ColumnMappings.Add("FLN", "FLN");
                                sqlbc.ColumnMappings.Add("FGN", "FGN");
                                sqlbc.ColumnMappings.Add("FMN", "FMN");

                                sqlbc.ColumnMappings.Add("FSUFFIX", "MSUFFIX");
                                sqlbc.ColumnMappings.Add("MLN", "MLN");
                                sqlbc.ColumnMappings.Add("MGN", "MGN");
                                sqlbc.ColumnMappings.Add("MMN", "MMN");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBI DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //MEMBERS OTHER INFO
                        delete = "DELETE FROM [dbo].[MEMBERS_OTHER_INFO] WHERE BR = '" + brCode + "'";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERADDRESSList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_OTHER_INFO]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                //MISSING PDATE
                                //MISSING PREMEM
                                sqlbc.ColumnMappings.Add("TIN", "TIN");
                                sqlbc.ColumnMappings.Add("CTC", "CTC");
                                sqlbc.ColumnMappings.Add("DATE", "CTCDATE");
                                sqlbc.ColumnMappings.Add("PLACE", "CTCPLACE");
                                sqlbc.ColumnMappings.Add("RTYPE", "RTYPE");
                                sqlbc.ColumnMappings.Add("ORTYPE", "ORTYPE");
                                sqlbc.ColumnMappings.Add("HEIGHT", "HEIGHT");
                                sqlbc.ColumnMappings.Add("WEIGHT", "WEIGHT");
                                sqlbc.ColumnMappings.Add("RELIGION", "RELIGION");
                                sqlbc.ColumnMappings.Add("BLOODTYPE", "BLOODTYPE");
                                sqlbc.ColumnMappings.Add("SCID", "SCID");
                                sqlbc.ColumnMappings.Add("PWDID", "PWDID");
                                sqlbc.ColumnMappings.Add("HEA", "HEA");
                                sqlbc.ColumnMappings.Add("FMODATA", "FMODATA");
                                //MISSING CICCODE
                                //MISSING PLN
                                //MISSING COUNTRY
                                //MISSING RESIDENCE
                                //MISSING NTNLTY

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBERS_OTHER_INFO DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //MEMBERS ADDRESS
                        delete = "DELETE FROM [dbo].[MEMBERS_ADDRESS] WHERE BR = '" + brCode + "'";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERADDRESSList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_ADDRESS]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");

                                sqlbc.ColumnMappings.Add("REGION1", "REGION1");
                                sqlbc.ColumnMappings.Add("PROV1", "PROV1");
                                sqlbc.ColumnMappings.Add("CITY1", "CITY1");
                                sqlbc.ColumnMappings.Add("BRGY1", "BRGY1");
                                sqlbc.ColumnMappings.Add("ZIP1", "ZIP1");
                                sqlbc.ColumnMappings.Add("HOUSE1", "HOUSE1");
                                sqlbc.ColumnMappings.Add("STREET1", "STREET1");
                                sqlbc.ColumnMappings.Add("BARANG1", "BARANG1");
                                sqlbc.ColumnMappings.Add("OWNED1", "OWNED1");
                                sqlbc.ColumnMappings.Add("ODATE1", "ODATE1");

                                sqlbc.ColumnMappings.Add("REGION2", "REGION2");
                                sqlbc.ColumnMappings.Add("PROV2", "PROV2");
                                sqlbc.ColumnMappings.Add("CITY2", "CITY2");
                                sqlbc.ColumnMappings.Add("BRGY2", "BRGY2");
                                sqlbc.ColumnMappings.Add("ZIP2", "ZIP2");
                                sqlbc.ColumnMappings.Add("HOUSE2", "HOUSE2");
                                sqlbc.ColumnMappings.Add("STREET2", "STREET2");
                                sqlbc.ColumnMappings.Add("BARANG2", "BARANG2");
                                sqlbc.ColumnMappings.Add("OWNED2", "OWNED2");
                                sqlbc.ColumnMappings.Add("ODATE2", "ODATE2");

                                sqlbc.ColumnMappings.Add("REGION3", "REGION3");
                                sqlbc.ColumnMappings.Add("PROV3", "PROV3");
                                sqlbc.ColumnMappings.Add("CITY3", "CITY3");
                                sqlbc.ColumnMappings.Add("BRGY3", "BRGY3");
                                sqlbc.ColumnMappings.Add("ZIP3", "ZIP3");
                                sqlbc.ColumnMappings.Add("HOUSE3", "HOUSE3");
                                sqlbc.ColumnMappings.Add("STREET3", "STREET3");
                                sqlbc.ColumnMappings.Add("BARANG3", "BARANG3");
                                sqlbc.ColumnMappings.Add("OWNED3", "OWNED3");
                                sqlbc.ColumnMappings.Add("ODATE3", "ODATE3");

                                sqlbc.ColumnMappings.Add("MAILADRS", "MAILADRS");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER ADDRESS DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //MEMBERS CONTACT PERSON
                        delete = "DELETE FROM [dbo].[MEMBERS_CONTACT_PERSON] WHERE BR = '" + brCode + "'";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERADDRESSList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_CONTACT_PERSON]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("BR", "BR");

                                sqlbc.ColumnMappings.Add("ECINAME", "ECINAME");
                                sqlbc.ColumnMappings.Add("ECISN", "ECIAFSN");
                                sqlbc.ColumnMappings.Add("ECIADDRS", "ECIADDRS");
                                sqlbc.ColumnMappings.Add("ECIPHONE", "ECIPHONE");
                                sqlbc.ColumnMappings.Add("ECIBR", "ECIBR");
                                sqlbc.ColumnMappings.Add("ECIRELATE", "ECIRELATE");

                                sqlbc.ColumnMappings.Add("GINAME", "GINAME");
                                sqlbc.ColumnMappings.Add("GIAFSN", "GIAFSN");
                                sqlbc.ColumnMappings.Add("GIADDRS", "GIADDRS");
                                sqlbc.ColumnMappings.Add("GIPHONE", "GIPHONE");
                                sqlbc.ColumnMappings.Add("GIBR", "GIBR");
                                sqlbc.ColumnMappings.Add("GIRELATE", "GIRELATE");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBERS CONTACT PERSON DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //MEMBERS ACDI ID
                        delete = "DELETE FROM [dbo].[MEMBERS_ACDI_ID] WHERE BR = '" + brCode + "'";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERADDRESSList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_ACDI_ID]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("BR", "BR");

                                sqlbc.ColumnMappings.Add("ECIIDATE", "ECIIDATE");
                                sqlbc.ColumnMappings.Add("ECIXDATE", "ECIXDATE");
                                sqlbc.ColumnMappings.Add("ECISTATUS", "ECISTATUS");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBERS ACDI ID DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //MEMBERS SPOUSE
                        delete = "DELETE FROM [dbo].[MEMBERS_SPOUSE] WHERE BR = '" + brCode + "'";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERADDRESSList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_SPOUSE]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("BR", "BR");

                                sqlbc.ColumnMappings.Add("SIGN", "SIGN");
                                sqlbc.ColumnMappings.Add("SIFN", "SIFN");
                                sqlbc.ColumnMappings.Add("SIMN", "SIMN");
                                sqlbc.ColumnMappings.Add("SIDOB", "SIDOB");
                                sqlbc.ColumnMappings.Add("SIMARRIED", "SIMARRIED");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBERS SPOUSE DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //MEMBERS PARENTS
                        delete = "DELETE FROM [dbo].[MEMBERS_PARENTS] WHERE BR = '" + brCode + "'";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERADDRESSList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_PARENTS]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("BR", "BR");

                                sqlbc.ColumnMappings.Add("GEN", "FSUFFIX");
                                sqlbc.ColumnMappings.Add("FLN", "FLN");
                                sqlbc.ColumnMappings.Add("FGN", "FGN");
                                sqlbc.ColumnMappings.Add("FMN", "FMN");

                                sqlbc.ColumnMappings.Add("MLN", "MLN");
                                sqlbc.ColumnMappings.Add("MGN", "MGN");
                                sqlbc.ColumnMappings.Add("MMN", "MMN");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBERS PARENTS DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //MEMBERS CONTACT INFO
                        delete = "DELETE FROM [dbo].[MEMBERS_CONTACT_INFO] WHERE BR = '" + brCode + "'";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERADDRESSList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_CONTACT_INFO]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("BR", "BR");

                                sqlbc.ColumnMappings.Add("CELLPHONE", "CELLPHONE");
                                sqlbc.ColumnMappings.Add("CELLPHONE2", "CELLPHONE2");
                                sqlbc.ColumnMappings.Add("OFFPHONE", "OFFPHONE");
                                sqlbc.ColumnMappings.Add("LANDPHONE", "LANDPHONE");
                                sqlbc.ColumnMappings.Add("EMAIL", "EMAIL");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBERS CONTACT INFO DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMEMBERADDRESSList.Clear();
                        dtMEMBERADDRESS.Rows.Clear();
                        dtMEMBERADDRESS.Dispose();
                    }

                    dtMEMBERADDRESS.Rows.Clear();
                    dtMEMBERADDRESS.Dispose();

                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING MEMBI DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in MEMBI File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping MEMBI File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            //MEMKN MEMBER SIBLINGS
            path = memberSiblingsPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT * " +
                " , '' AS BR " +
                " FROM " + tableName + " WHERE TRIM(SCNO) != ''";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMBERSIBLINGS = getDBFRecord(path, sql);

                    if (dtMEMBERSIBLINGS.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMEMBERSIBLINGS.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["FN"] = dr["FN"].ToString().TrimEnd();
                            dr["GN"] = dr["GN"].ToString().TrimEnd();
                            dr["MN"] = dr["MN"].ToString().TrimEnd();

                            dr["KIN"] = dr["KIN"].ToString().TrimEnd();

                            dr["KNCD"] = dr["KNCD"].ToString().TrimEnd();

                            dr["GENDER"] = Convert.ToBoolean(dr["GENDER"]) == true ? 1 : 0;
                            dr["JSC"] = Convert.ToBoolean(dr["JSC"]) == true ? 1 : 0;

                            dr["BR"] = brCode;
                        }

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        List<DataTable> dtMEMBERSIBLINGSList = splitTableM(dtMEMBERSIBLINGS, 1);

                        String delete = "DELETE FROM [dbo].[MEMBERS_SIBLINGS] WHERE BR = '" + brCode + "'";

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);


                        Parallel.ForEach(dtMEMBERSIBLINGSList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_SIBLINGS]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");

                                sqlbc.ColumnMappings.Add("FN", "FN");
                                sqlbc.ColumnMappings.Add("GN", "GN");
                                sqlbc.ColumnMappings.Add("MN", "MN");
                                sqlbc.ColumnMappings.Add("KIN", "KIN");
                                sqlbc.ColumnMappings.Add("DOB", "DOB");
                                sqlbc.ColumnMappings.Add("KNCD", "KNCD");
                                sqlbc.ColumnMappings.Add("GENDER", "GENDER");
                                sqlbc.ColumnMappings.Add("JSC", "JSC");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER SIBLINGS DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMEMBERSIBLINGSList.Clear();
                        dtMEMBERSIBLINGS.Rows.Clear();
                        dtMEMBERSIBLINGS.Dispose();
                    }

                    dtMEMBERSIBLINGS.Rows.Clear();
                    dtMEMBERSIBLINGS.Dispose();
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING MEMKN DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in MEMKN File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping MEMKN File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            //MEMDEL MEMBER TRANSFER
            path = memberTransOutPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT SCNO, TOBR, TRDATE, UCODE " +
                " , '' AS BR " +
                " FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY TRDATE ASC ";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMBERTRANSFER = getDBFRecord(path, sql);

                    if (dtMEMBERTRANSFER.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMEMBERTRANSFER.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["TOBR"] = dr["TOBR"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();

                            DateTime TRDATE = DateTime.Parse(dr["TRDATE"].ToString());
                            DateTime VALIDDATE = DateTime.Parse("01/01/1753");

                            if (TRDATE > VALIDDATE)
                            {
                                dr["TRDATE"] = dr["TRDATE"];
                            }
                            else
                            {
                                dr["TRDATE"] = DBNull.Value;
                            }

                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[MEMBERS_TRANSFER_HISTORY] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtMEMBERTRANSFERList = splitTableM(dtMEMBERTRANSFER, 1);

                        Parallel.ForEach(dtMEMBERTRANSFERList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_TRANSFER_HISTORY]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");

                                sqlbc.ColumnMappings.Add("TOBR", "TOBR");
                                sqlbc.ColumnMappings.Add("TRDATE", "TRDATE");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER TRANSFER DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMEMBERTRANSFERList.Clear();
                        dtMEMBERTRANSFER.Rows.Clear();
                        dtMEMBERTRANSFER.Dispose();
                    }

                    dtMEMBERTRANSFER.Rows.Clear();
                    dtMEMBERTRANSFER.Dispose();
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING MEMDEL DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in MEMDEL File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping MEMDEL File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            //MEMBP MEMBER BLOOD PRESSURE HISTORY
            path = memberBPHPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT SCNO, TDATE, READ1, READ2, READING, REMARKS " +
                " , '' AS BR " +
                " FROM " + tableName + " WHERE TRIM(SCNO) != ''";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMBERBPH = getDBFRecord(path, sql);

                    if (dtMEMBERBPH.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMEMBERBPH.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["READING"] = dr["READING"].ToString().TrimEnd();
                            dr["REMARKS"] = dr["REMARKS"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[MEMBERS_BPH] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtMEMBERBPHList = splitTableM(dtMEMBERBPH, 1);

                        Parallel.ForEach(dtMEMBERBPHList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_BPH]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");

                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("READ1", "READ1");
                                sqlbc.ColumnMappings.Add("READ2", "READ2");
                                sqlbc.ColumnMappings.Add("READING", "READING");
                                sqlbc.ColumnMappings.Add("REMARKS", "REMARKS");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER BPH DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMEMBERBPHList.Clear();
                        dtMEMBERBPH.Rows.Clear();
                        dtMEMBERBPH.Dispose();
                    }

                    dtMEMBERBPH.Rows.Clear();
                    dtMEMBERBPH.Dispose();
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING MEMBP DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in MEMBP File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping MEMBP File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            //IDSTAB MEMBER ID CISA
            path = memberIDPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT SCNO, IDTYPE, IDNO, IDATE, EDATE, ICOUNTRY, IBY, LDATE, " +
                " '' AS BR " +
                " FROM " + tableName + " WHERE TRIM(SCNO) != ''";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMBERID = getDBFRecord(path, sql);

                    if (dtMEMBERID.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMEMBERID.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["IDTYPE"] = dr["IDTYPE"].ToString().TrimEnd();
                            dr["IDNO"] = dr["IDNO"].ToString().TrimEnd();

                            dr["ICOUNTRY"] = dr["ICOUNTRY"].ToString().TrimEnd();
                            dr["IBY"] = dr["IBY"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[MEMBERS_ID] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtMEMBERIDList = splitTableM(dtMEMBERID, 1);

                        Parallel.ForEach(dtMEMBERIDList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_ID]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");

                                sqlbc.ColumnMappings.Add("IDTYPE", "IDTYPE");
                                sqlbc.ColumnMappings.Add("IDNO", "IDNO");
                                sqlbc.ColumnMappings.Add("IDATE", "IDATE");
                                sqlbc.ColumnMappings.Add("EDATE", "EDATE");
                                sqlbc.ColumnMappings.Add("ICOUNTRY", "ICOUNTRY");
                                sqlbc.ColumnMappings.Add("IBY", "IBY");
                                sqlbc.ColumnMappings.Add("LDATE", "LDATE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER ID DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMEMBERIDList.Clear();
                        dtMEMBERID.Rows.Clear();
                        dtMEMBERID.Dispose();
                    }

                    dtMEMBERID.Rows.Clear();
                    dtMEMBERID.Dispose();
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING IDSTAB DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in IDSTAB File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping IDSTAB File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            //ADDRESS MEMBER CISA
            path = memberAddressHistoryPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT SCNO, MODE, ATYPE, FULLADRS, OWNED, ODATE, LDATE, " +
                " '' AS BR " +
                " FROM " + tableName + " WHERE TRIM(SCNO) != ''";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMBERADDRESSHISTORY = getDBFRecord(path, sql);

                    if (dtMEMBERADDRESSHISTORY.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMEMBERADDRESSHISTORY.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["ATYPE"] = dr["ATYPE"].ToString().TrimEnd();
                            dr["FULLADRS"] = dr["FULLADRS"].ToString().TrimEnd();

                            dr["OWNED"] = dr["OWNED"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[MEMBERS_ADDRESS_HISTORY] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtMEMBERADDRESSHISTORYList = splitTableM(dtMEMBERADDRESSHISTORY, 1);

                        Parallel.ForEach(dtMEMBERADDRESSHISTORYList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_ADDRESS_HISTORY]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");

                                sqlbc.ColumnMappings.Add("MODE", "MODE_");
                                sqlbc.ColumnMappings.Add("ATYPE", "ATYPE");
                                sqlbc.ColumnMappings.Add("FULLADRS", "FULLADRS");
                                sqlbc.ColumnMappings.Add("OWNED", "OWNED");
                                sqlbc.ColumnMappings.Add("ODATE", "ODATE");
                                sqlbc.ColumnMappings.Add("LDATE", "LDATE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER ADDRS DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMEMBERADDRESSHISTORYList.Clear();
                        dtMEMBERADDRESSHISTORY.Rows.Clear();
                        dtMEMBERADDRESSHISTORY.Dispose();
                    }

                    dtMEMBERADDRESSHISTORY.Rows.Clear();
                    dtMEMBERADDRESSHISTORY.Dispose();
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING ADDRS DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in ADDRS File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping ADDRS File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            //PHONE MEMBER CISA
            path = memberPhoneHistoryPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT SCNO, MODE, CTYPE, CNUMBER, LDATE, PSTATUS, " +
                " '' AS BR " +
                " FROM " + tableName + " WHERE TRIM(SCNO) != ''";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMBERPHONEHISTORY = getDBFRecord(path, sql);

                    if (dtMEMBERPHONEHISTORY.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMEMBERPHONEHISTORY.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["CTYPE"] = dr["CTYPE"].ToString().TrimEnd();
                            dr["CNUMBER"] = dr["CNUMBER"].ToString().TrimEnd();

                            dr["PSTATUS"] = dr["PSTATUS"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[MEMBERS_PHONE_HISTORY] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtMEMBERPHONEHISTORYList = splitTableM(dtMEMBERPHONEHISTORY, 1);

                        Parallel.ForEach(dtMEMBERPHONEHISTORYList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_PHONE_HISTORY]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");

                                sqlbc.ColumnMappings.Add("MODE", "MODE_");
                                sqlbc.ColumnMappings.Add("CTYPE", "CTYPE");
                                sqlbc.ColumnMappings.Add("CNUMBER", "CNUMBER");
                                sqlbc.ColumnMappings.Add("LDATE", "LDATE");
                                sqlbc.ColumnMappings.Add("PSTATUS", "PSTATUS");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER PHONE DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMEMBERPHONEHISTORYList.Clear();
                        dtMEMBERPHONEHISTORY.Rows.Clear();
                        dtMEMBERPHONEHISTORY.Dispose();
                    }

                    dtMEMBERPHONEHISTORY.Rows.Clear();
                    dtMEMBERPHONEHISTORY.Dispose();
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING PHONE DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in PHONE File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping PHONE File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            //MEMBi2 CISA

            path = member2Path;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT " +
                "  SCNO, TTL, CICSCODE, PLN, COUNTRY, RESIDENCE, NTNLTY, " +
                "  PCRCY, ANMON, CNAME, TIN, PSIC, PHONE, HFROM, HTO, MYWORK, PSICODE, NMYWORK, DDBASSTNCE, " +
                " '' AS BR " +
                " FROM " + tableName + " WHERE TRIM(SCNO) != ''";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMBER = getDBFRecord(path, sql);

                    if (dtMEMBER.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMEMBER.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["CNAME"] = dr["CNAME"].ToString().TrimEnd();
                            dr["TIN"] = dr["TIN"].ToString().TrimEnd();
                            dr["PSIC"] = dr["PSIC"].ToString().TrimEnd();
                            dr["PHONE"] = dr["PHONE"].ToString().TrimEnd();
                            dr["MYWORK"] = dr["MYWORK"].ToString().TrimEnd();

                            dr["TTL"] = dr["TTL"].ToString().TrimEnd();
                            dr["CICSCODE"] = dr["CICSCODE"].ToString().TrimEnd();
                            dr["PLN"] = dr["PLN"].ToString().TrimEnd();
                            dr["COUNTRY"] = dr["COUNTRY"].ToString().TrimEnd();
                            dr["RESIDENCE"] = dr["RESIDENCE"].ToString().TrimEnd();
                            dr["NTNLTY"] = dr["NTNLTY"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        String delete = "DELETE FROM [dbo].[MEMBERS_EMPLOYMENT_INFO] WHERE BR = '" + brCode + "'";

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtMEMBERList = splitTableM(dtMEMBER, 1);

                        Parallel.ForEach(dtMEMBERList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBERS_EMPLOYMENT_INFO]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");

                                sqlbc.ColumnMappings.Add("PCRCY", "PCRCY");
                                sqlbc.ColumnMappings.Add("ANMON", "ANMON");
                                sqlbc.ColumnMappings.Add("CNAME", "CNAME");
                                sqlbc.ColumnMappings.Add("TIN", "CTIN");
                                sqlbc.ColumnMappings.Add("PSIC", "PSIC");
                                sqlbc.ColumnMappings.Add("PHONE", "CPHONE");
                                sqlbc.ColumnMappings.Add("HFROM", "HFROM");
                                sqlbc.ColumnMappings.Add("HTO", "HTO");
                                sqlbc.ColumnMappings.Add("MYWORK", "MYWORK");
                                sqlbc.ColumnMappings.Add("PSICODE", "PSICODE");
                                sqlbc.ColumnMappings.Add("NMYWORK", "NMYWORK");
                                sqlbc.ColumnMappings.Add("DDBASSTNCE", "DDBASSTNCE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBERS EMPLOYMENT INFO DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        delete = "DELETE FROM [dbo].[MEMBI2] WHERE BR = '" + brCode + "'";
                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMBERList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMBI2]";

                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("BR", "BR");

                                sqlbc.ColumnMappings.Add("TTL", "TTL");
                                sqlbc.ColumnMappings.Add("CICSCODE", "CICSCODE");
                                sqlbc.ColumnMappings.Add("PLN", "PLN");
                                sqlbc.ColumnMappings.Add("COUNTRY", "COUNTRY");
                                sqlbc.ColumnMappings.Add("RESIDENCE", "RESIDENCE");
                                sqlbc.ColumnMappings.Add("NTNLTY", "NTNLTY");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBI2 DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });


                        dtMEMBERList.Clear();
                        dtMEMBER.Rows.Clear();
                        dtMEMBER.Dispose();
                    }

                    dtMEMBERPHONEHISTORY.Rows.Clear();
                    dtMEMBERPHONEHISTORY.Dispose();
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING MEMBI2 DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in MEMBI2 File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping MEMBI2 File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            //MEMBER HISTORY
            path = memberHistoryPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT SCNO, AFSN, RDATE, RNKCD, FN, GN, MN, BR, DOM, DOB, COMMENT, COMMENT2, ED, GEN, NRANK, UCODE FROM " + tableName + " WHERE TRIM(SCNO) != ''";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMHIS = getDBFRecord(path, sql);

                    if (dtMEMHIS.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMEMHIS.Rows)
                        {
                            String SCNO = dr["SCNO"].ToString().Trim();
                            dr["SCNO"] = SCNO;
                            String AFSN = dr["AFSN"].ToString().Trim();
                            dr["AFSN"] = AFSN;
                            dr["BR"] = dr["BR"].ToString().Trim();

                            dr["RNKCD"] = dr["RNKCD"].ToString().Trim();

                            dr["FN"] = encodingDecoding(dr["Fn"].ToString().Trim(), false).Trim();
                            dr["GN"] = encodingDecoding(dr["Gn"].ToString().Trim(), false).Trim();
                            dr["MN"] = encodingDecoding(dr["Mn"].ToString().Trim(), false).Trim();

                            dr["ED"] = Convert.ToBoolean(dr["ED"]) == true ? 1 : 0;


                            dr["BR"] = brCode;
                        }

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        List<DataTable> dtMEMHISList = splitTableM(dtMEMHIS, 1);

                        //MEMMF
                        String delete = "DELETE FROM [dbo].[MEMHIS] WHERE BR = '" + brCode + "'";

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        Parallel.ForEach(dtMEMHISList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[MEMHIS]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("AFSN", "AFSN");

                                sqlbc.ColumnMappings.Add("RDATE", "RDATE");
                                sqlbc.ColumnMappings.Add("RNKCD", "RNKCD");

                                sqlbc.ColumnMappings.Add("FN", "FN");
                                sqlbc.ColumnMappings.Add("GN", "GN");
                                sqlbc.ColumnMappings.Add("MN", "MN");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                sqlbc.ColumnMappings.Add("DOM", "DOM");
                                sqlbc.ColumnMappings.Add("DOB", "DOB");

                                sqlbc.ColumnMappings.Add("COMMENT", "COMMENT");
                                sqlbc.ColumnMappings.Add("COMMENT2", "COMMENT2");

                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("ED", "ED");

                                sqlbc.ColumnMappings.Add("GEN", "GEN");
                                sqlbc.ColumnMappings.Add("NRANK", "NRANK");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MEMBER HISTORY DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMEMHISList.Clear();
                        dtMEMHIS.Rows.Clear();
                        dtMEMHIS.Dispose();
                    }

                    dtMEMHIS.Rows.Clear();
                    dtMEMHIS.Dispose();
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING MEMHIS DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in MEMHIS File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping MEMHIS File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            //COMMENT THIS WHEN USING SQLBULK IN MEMBER INFO ALL AND MEMBER BALANCES
            /*
            path = memberTransOutPath;
            tableName = Path.GetFileNameWithoutExtension(path);

            var lastmonth = DateTime.Today.AddMonths(-2);

            sql = "SELECT SCNO FROM " + tableName + " WHERE TRIM(SCNO) != '' AND TRDATE > CAST('" + lastmonth.ToString("MM/dd/yyyy") + "' AS DATE) ";
            
            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMEMBERTRANSFEROUT = getDBFRecord(path, sql);

                    for (int i = 0; i < dtMEMBERTRANSFEROUT.Rows.Count; i++)
                    {
                        SqlParameter[] _params;

                        labelProgress.Text = "Removing MEMBER Transfer Files..." + (i + 1) + " out of " + dtMEMBERTRANSFEROUT.Rows.Count;
                        labelProgress.Update();

                        String SCNO = dtMEMBERTRANSFEROUT.Rows[i]["SCNO"].ToString().Trim();

                        String removeMEMBERTransOut = "DELETE FROM dbo.MEMBER_INFO SET " +
                              "WHERE SCNO = @SCNO " +
                              "AND BR = @BR ";

                        String removeMEMBERBALTransOut = "DELETE FROM dbo.MEMBER_BALANCES SET " +
                              "WHERE SCNO = @SCNO " +
                              "AND BR = @BR ";

                        _params = new SqlParameter[]{
                            core2.createParameter(SCNO, SqlDbType.VarChar,"@SCNO"),
                            core2.createParameter(brCode, SqlDbType.VarChar,"@BR")
                        };

                        int exe2 = core2.ExecuteNonQuery_IUD_PARAMS(removeMEMBERTransOut, _params);
                        exe2 = core2.ExecuteNonQuery_IUD_PARAMS(removeMEMBERBALTransOut, _params);
                    }

                    dtMEMBERTRANSFEROUT.Rows.Clear();
                    dtMEMBERTRANSFEROUT.Dispose();
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode," +
                        "module," +
                        "errorMessage," +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module," +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING MEMBER TRANSFER OUT DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in MEMBER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping TRANSFER OUT File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            */

            #endregion

            labelProgress.Text = "Syncing LOANS Files...";
            labelProgress.Update();

            progressBar2.Value = 2;
            progressBar2.Refresh();
            progressBar2.Update();

            #region LOAN REGISTRATION
            path = loanRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT " +
                "SCNO, " +
                "PN, " +
                "DATEGRAN, " +
                "CAST(PRINA AS NUMERIC(15,2)) AS PRINA, " +
                "TERM, " +
                "TYPE, " +
                "DEDTYPE, " +
                "CAST(SURBAL AS NUMERIC(15,2)) AS SURBAL, " +
                "CAST(INTBAL AS NUMERIC(15,2)) AS INTBAL, " +
                "CAST(BAL AS NUMERIC(15,2)) AS BAL, " +
                "CAST(ARREAR AS NUMERIC(15,2)) AS ARREAR, " +
                "TDATE, " +
                "CAST(INTRATE AS NUMERIC(8,0)) AS INTRATE, " +
                "CAST(TCTR AS NUMERIC(3,0)) AS TCTR, " +
                "CAST(RNAMT AS NUMERIC(15,2)) AS RNAMT, " +
                "REM, " +
                "UCODE, " +
                "VCODE, " +
                "CAST(MISC AS NUMERIC(3,0)) AS MISC, " +
                "PRIOR, " +
                "CAST(AMORT AS NUMERIC(15,2)) AS AMORT, " +
                "NEW, " +
                "CAST(INSTYPE AS NUMERIC(5,0)) AS INSTYPE, " +
                "CAST(INSAMT AS NUMERIC(15,2)) AS INSAMT, " +
                //"LPF, PTFEE, " +
                "FCNUMBER, " +
                "CAST(GPERIOD AS NUMERIC(5,0)) AS GPERIOD, " +
                "BAPPID, " +
                "BAPPPIN, " +
                "CAST(AMTDUE AS NUMERIC(15,2)) AS AMTDUE, " +
                "BANK, " +
                "PURPOSE, " +
                "PERAHUB, " +
                "CAST(LPAYAMT AS NUMERIC(15,2)) AS LPAYAMT, " +
                "CAST(GROSS_REB AS NUMERIC(15,2)) AS GROSS_REB, " +
                "CAST(NET_REB AS NUMERIC(15,2)) AS NET_REB, " +
                //"CAST(INS_REB AS NUMERIC(15,2)) AS INS_REB, " +
                "CAST(AGGBAL AS NUMERIC(15,2)) AS AGGBAL, " +
                "CAST(GROSS_REB AS NUMERIC(15,2)) AS GROSS_REB, " +
                "CAST(NAI AS NUMERIC(3,0)) AS NAI, " +
                "CAST(ECQ AS NUMERIC(5,0)) AS ECQ, " +
                "CAST(TINT AS NUMERIC(15,2)) AS TINT, " +
                "CAST(ARREAR2 AS NUMERIC(15,2)) AS ARREAR2, " +
                "LASTDT, '' AS BR " +
                " FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC , PN DESC ";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtLoanRegistration = getDBFRecord(path, sql);

                    if (dtLoanRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtLoanRegistration.Rows)
                        {
                            dr["PN"] = dr["PN"].ToString().Trim();
                            dr["TYPE"] = dr["TYPE"].ToString().Trim();
                            dr["DEDTYPE"] = dr["DEDTYPE"].ToString().Trim();
                            dr["REM"] = dr["REM"].ToString().Trim();
                            dr["UCODE"] = dr["UCODE"].ToString().Trim();
                            dr["VCODE"] = dr["VCODE"].ToString().Trim();

                            dr["NEW"] = Convert.ToBoolean(dr["NEW"]) == true ? 1 : 0;

                            dr["FCNUMBER"] = dr["FCNUMBER"].ToString().Trim();

                            dr["BAPPID"] = dr["BAPPID"].ToString().Trim();
                            dr["BAPPPIN"] = dr["BAPPPIN"].ToString().Trim();

                            dr["BANK"] = dr["BANK"].ToString().Trim();
                            dr["PURPOSE"] = dr["PURPOSE"].ToString().Trim();
                            dr["PERAHUB"] = dr["PERAHUB"].ToString().Trim();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[LOAN_REG] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtLoanRegistrationList = splitTableM(dtLoanRegistration, 1);

                        Parallel.ForEach(dtLoanRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[LOAN_REG_" + brCode+ "]";
                                sqlbc.DestinationTableName = "dbo.LOAN_REG";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PN", "PN");
                                sqlbc.ColumnMappings.Add("DATEGRAN", "DATEGRAN");
                                sqlbc.ColumnMappings.Add("PRINA", "PRINA");
                                sqlbc.ColumnMappings.Add("TERM", "TERM");
                                sqlbc.ColumnMappings.Add("TYPE", "TYPE");
                                sqlbc.ColumnMappings.Add("DEDTYPE", "DEDTYPE");
                                sqlbc.ColumnMappings.Add("SURBAL", "SURBAL");
                                sqlbc.ColumnMappings.Add("INTBAL", "INTBAL");
                                sqlbc.ColumnMappings.Add("BAL", "BAL");

                                sqlbc.ColumnMappings.Add("ARREAR", "ARREAR");
                                sqlbc.ColumnMappings.Add("ARREAR2", "ARREAR2");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("INTRATE", "INTRATE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");

                                sqlbc.ColumnMappings.Add("RNAMT", "RNAMT");
                                sqlbc.ColumnMappings.Add("REM", "REM");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");
                                sqlbc.ColumnMappings.Add("MISC", "MISC");
                                sqlbc.ColumnMappings.Add("AMORT", "AMORT");
                                sqlbc.ColumnMappings.Add("NEW", "NEW");
                                sqlbc.ColumnMappings.Add("INSTYPE", "INSTYPE");
                                sqlbc.ColumnMappings.Add("INSAMT", "INSAMT");
                                sqlbc.ColumnMappings.Add("FCNUMBER", "FCNUMBER");
                                sqlbc.ColumnMappings.Add("GPERIOD", "GPERIOD");
                                sqlbc.ColumnMappings.Add("BAPPID", "BAPPID");
                                sqlbc.ColumnMappings.Add("BAPPPIN", "BAPPPIN");
                                sqlbc.ColumnMappings.Add("AMTDUE", "AMTDUE");
                                sqlbc.ColumnMappings.Add("BANK", "BANK");
                                sqlbc.ColumnMappings.Add("PURPOSE", "PURPOSE");
                                sqlbc.ColumnMappings.Add("PERAHUB", "PERAHUB");
                                sqlbc.ColumnMappings.Add("LPAYAMT", "LPAYAMT");
                                sqlbc.ColumnMappings.Add("GROSS_REB", "GROSS_REB");
                                sqlbc.ColumnMappings.Add("NET_REB", "NET_REB");
                                //sqlbc.ColumnMappings.Add("INS_REB", "INS_REB");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode," +
                                        "module," +
                                        "errorMessage," +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module," +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING LOAN REG DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtLoanRegistrationList.Clear();
                        dtLoanRegistration.Rows.Clear();
                        dtLoanRegistration.Dispose();

                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING LOAN REG DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING LOAN REG File " + e.Message.ToString();
                    labelProgress.Update();
                }

            }
            else
            {
                labelProgress.Text = "Skipping LOANS REG File not Found";
                labelProgress.Update();
            }
            #endregion

            #region LOAN LEDGER
            path = loanLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtLoanLedger = getDBFRecord(loanLedgerPath, sql);

                    if (dtLoanLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtLoanLedger.Rows)
                        {
                            dr["OR"] = dr["OR"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().Trim();
                            dr["UCODE"] = dr["UCODE"].ToString().Trim();
                            dr["VCODE"] = dr["VCODE"].ToString().Trim();

                            dr["BR"] = brCode;
                        }

                        //String delete = "DELETE FROM [dbo].[LOAN_LED_" + brCode + "] ";
                        String delete = "DELETE FROM [dbo].[LOAN_LED] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtLoanLedgerList = splitTableM(dtLoanLedger, 6);

                        Parallel.ForEach(dtLoanLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 180;
                                //sqlbc.DestinationTableName = "[dbo].[LOAN_LED_" + brCode + "]";
                                sqlbc.DestinationTableName = "dbo.LOAN_LED";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PN", "PN");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("SURAMT", "SURAMT");
                                sqlbc.ColumnMappings.Add("SURBAL", "SURBAL");
                                sqlbc.ColumnMappings.Add("INTAMT", "INTAMT");
                                sqlbc.ColumnMappings.Add("INTBAL", "INTBAL");
                                sqlbc.ColumnMappings.Add("PRNAMT", "PRNAMT");
                                sqlbc.ColumnMappings.Add("BAL", "BAL");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");

                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("OR", "OR_");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING LOAN LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });
                        /*
                        String deleteALL = "DELETE FROM [dbo].[LOAN_LED_ALL] WHERE BR = '" + brCode + "' ";
                        
                        exe = core2.ExecuteNonQuery_IUD_PARAMS(deleteALL, _params);

                        String insert = "INSERT INTO [dbo].[LOAN_LED_ALL] (SCNO, PN, TDATE, SURAMT, SURBAL, INTAMT, INTBAL, PRNAMT, TAMT, TCODE, UCODE, VCODE, TCTR, OR_, BR) " +
                            "SELECT SCNO, PN, TDATE, SURAMT, SURBAL, INTAMT, INTBAL, PRNAMT, TAMT, TCODE, UCODE, VCODE, TCTR, OR_, BR FROM [dbo].[LOAN_LED_" + brCode + "] ";

                        exe = core2.ExecuteNonQuery_IUD_PARAMS(insert, _params);
                        exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);
                        */
                        dtLoanLedgerList.Clear();
                        dtLoanLedger.Rows.Clear();
                        dtLoanLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING LOAN LEDGER DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in LOANL File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping LOANS LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing SD Files...";
            labelProgress.Update();

            progressBar2.Value = 3;
            progressBar2.Refresh();
            progressBar2.Update();

            #region SD LEDGER
            path = sdLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtSDLedger = getDBFRecord(path, sql);

                    if (dtSDLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtSDLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["CHKNUM"] = dr["CHKNUM"].ToString().TrimEnd();
                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();

                            dr["JSC"] = Convert.ToBoolean(dr["JSC"]) == true ? 1 : 0;
                            dr["PBNO"] = dr["PBNO"].ToString().Trim();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[SD_LED] WHERE BR = '" + brCode + "' ";
                        String deleteBR = "DELETE FROM [dbo].[SD_LED_" + brCode + "] ";

                        SqlParameter[] _params = new SqlParameter[] {

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);
                        exe = core2.ExecuteNonQuery_IUD_PARAMS(deleteBR, _params);

                        List<DataTable> dtSDLedgerList = splitTableM(dtSDLedger, 25);
                        Parallel.ForEach(dtSDLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 180;
                                sqlbc.DestinationTableName = "[dbo].[SD_LED_" + brCode + "]";
                                //sqlbc.DestinationTableName = "[dbo].[SD_LED]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("WBAL", "WBAL");

                                sqlbc.ColumnMappings.Add("CHKNUM", "CHKNUM");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");

                                sqlbc.ColumnMappings.Add("Jsc", "JSC");
                                sqlbc.ColumnMappings.Add("PBNO", "PBNO");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING SD", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        //String deleteALL = "DELETE FROM [dbo].[SD_LED] WHERE BR = '" + brCode + "' ";

                        //exe = core2.ExecuteNonQuery_IUD_PARAMS(deleteALL, _params);

                        String insert = "INSERT INTO [dbo].[SD_LED] (SCNO, TCTR, TDATE, TAMT, RBAL, WBAL, CHKNUM, TCODE, UCODE, VCODE, JSC, PBNO, BR) " +
                            "SELECT SCNO, TCTR, TDATE, TAMT, RBAL, WBAL, CHKNUM, TCODE, UCODE, VCODE, JSC, PBNO, BR FROM [dbo].[SD_LED_" + brCode + "]" +
                            "";


                        try
                        {
                            exe = core2.ExecuteNonQuery_IUD_PARAMS(insert, _params);
                        }
                        catch (Exception e)
                        {
                            String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                              "(" +
                                  "brCode, " +
                                  "module, " +
                                  "errorMessage, " +
                                  "createdOn " +
                              ") " +
                              "VALUES " +
                              "(" +
                                  "@brCode, " +
                                  "@module, " +
                                  "@errorMessage, " +
                                  "GETDATE() " +
                              ") ";

                            //SqlParameter[] _params;
                            _params = new SqlParameter[]{
                                core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                core2.createParameter("SYNCING SD BR TO SD LED", SqlDbType.VarChar,"@module"),
                                core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                            };

                            exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                            errorCounter++;
                        }
                        //exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        dtSDLedgerList.Clear();
                        dtSDLedger.Rows.Clear();
                        dtSDLedger.Dispose();
                    }

                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING SD DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING SD File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping SD File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing AMORTIZATION DEPOSIT Files...";
            labelProgress.Update();

            progressBar2.Value = 4;
            progressBar2.Refresh();
            progressBar2.Update();

            #region AMORTIZATION DEPOSIT LEDGER
            path = adLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtADLedger = getDBFRecord(path, sql);

                    if (dtADLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtADLedger.Rows)
                        {
                            dr["TCODE"] = dr["TCODE"].ToString().Trim();
                            dr["UCODE"] = dr["UCODE"].ToString().Trim();
                            dr["VCODE"] = dr["VCODE"].ToString().Trim();
                            dr["REF"] = dr["REF"].ToString().Trim();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[AD_LED] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtADLedgerList = splitTableM(dtADLedger, 1);
                        Parallel.ForEach(dtADLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[AD_LED_" + brCode + "]";
                                sqlbc.DestinationTableName = "dbo.AD_LED";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");

                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("WBAL", "WBAL");

                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");

                                sqlbc.ColumnMappings.Add("REF", "REF");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING AD DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });
                        dtADLedgerList.Clear();
                        dtADLedger.Rows.Clear();
                        dtADLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING AD DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING AD File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping AMORTIZATION DEPOSIT File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing CASH ADVANCE Files...";
            labelProgress.Update();

            progressBar2.Value = 5;
            progressBar2.Refresh();
            progressBar2.Update();

            #region CASH ADVANCE REGISTRATION
            path = caRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, CAID ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtCARegistration = getDBFRecord(path, sql);

                    if (dtCARegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtCARegistration.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["PN"] = dr["PN"].ToString().Trim();
                            dr["REMARK"] = dr["REMARK"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["CAID"] = dr["CAID"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[CA_REG] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtCARegistrationList = splitTableM(dtCARegistration, 1);
                        Parallel.ForEach(dtCARegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.CA_REG_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[CA_REG]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("DATEGRAN", "DATEGRAN");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("PN", "PN");

                                sqlbc.ColumnMappings.Add("GROSS", "GROSS");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");

                                sqlbc.ColumnMappings.Add("REMARK", "REMARK");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("CAID", "CAID");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING CA REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtCARegistrationList.Clear();
                        dtCARegistration.Rows.Clear();
                        dtCARegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING CA REG DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error READING CA REG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping CASH ADVANCE REG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region CASH ADVANCE LEDGER
            path = caLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, CAID ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtCALedger = getDBFRecord(path, sql);

                    if (dtCALedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtCALedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["TCODE"] = dr["TCODE"].ToString().Trim();
                            dr["UCODE"] = dr["UCODE"].ToString().Trim();
                            dr["VCODE"] = dr["VCODE"].ToString().Trim();
                            dr["REMARK"] = dr["REMARK"].ToString().TrimEnd();
                            dr["CAID"] = dr["CAID"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[CA_LED] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtCALedgerList = splitTableM(dtCALedger, 1);
                        Parallel.ForEach(dtCALedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.CA_LED_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[CA_LED]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");

                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");

                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");

                                sqlbc.ColumnMappings.Add("REMARK", "REMARK");
                                sqlbc.ColumnMappings.Add("CAID", "CAID");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING CA LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });
                        dtCALedgerList.Clear();
                        dtCALedger.Rows.Clear();
                        dtCALedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING CA LEDGER DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error READING CA LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping CA LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing COOP ASSIST Files...";
            labelProgress.Update();

            progressBar2.Value = 6;
            progressBar2.Refresh();
            progressBar2.Update();

            #region COOP ASSIST REGISTRATION
            path = cassistRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, PN ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtCASSISTRegistration = getDBFRecord(path, sql);

                    if (dtCASSISTRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtCASSISTRegistration.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["PN"] = dr["PN"].ToString().Trim();

                            dr["DONE"] = Convert.ToBoolean(dr["DONE"]) == true ? 1 : 0;

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[BF_REG] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtCASSISTRegistrationList = splitTableM(dtCASSISTRegistration, 1);
                        Parallel.ForEach(dtCASSISTRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.BF_REG_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[BF_REG]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PN", "PN");
                                sqlbc.ColumnMappings.Add("RETDATE", "RETDATE");
                                sqlbc.ColumnMappings.Add("RESDATE", "RESDATE");
                                sqlbc.ColumnMappings.Add("PENSION", "PENSION");
                                sqlbc.ColumnMappings.Add("DATEGRAN", "DATEGRAN");
                                sqlbc.ColumnMappings.Add("TERM", "TERM");
                                sqlbc.ColumnMappings.Add("AMORT", "AMORT");
                                sqlbc.ColumnMappings.Add("INSRATE", "INSRATE");
                                sqlbc.ColumnMappings.Add("INTRATE", "INTRATE");

                                sqlbc.ColumnMappings.Add("MATDAT", "MATDAT");
                                sqlbc.ColumnMappings.Add("MATVAL", "MATVAL");

                                sqlbc.ColumnMappings.Add("BAL", "BAL");
                                sqlbc.ColumnMappings.Add("INTBAL", "INTBAL");
                                sqlbc.ColumnMappings.Add("INSBAL", "INSBAL");
                                sqlbc.ColumnMappings.Add("DEPBAL", "DEPBAL");
                                sqlbc.ColumnMappings.Add("DONE", "DONE");
                                sqlbc.ColumnMappings.Add("TCONINT", "TCONINT");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING COOP ASSIST REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtCASSISTRegistrationList.Clear();
                        dtCASSISTRegistration.Rows.Clear();
                        dtCASSISTRegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING COOP ASSIST REG DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error Syncing COOP ASSIST REG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping COOP ASSIST REG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region COOP ASSIST LEDGER
            path = cassistLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, PN ASC, TCTR";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtCASSISTLedger = getDBFRecord(path, sql);

                    if (dtCASSISTLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtCASSISTLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["PN"] = dr["PN"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().Trim();
                            dr["REMARKS"] = dr["REMARKS"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[BF_LED] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtCASSISTLedgerList = splitTableM(dtCASSISTLedger, 1);
                        Parallel.ForEach(dtCASSISTLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.BF_LED_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[BF_LED]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PN", "PN");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");

                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("INSAMT", "INSAMT");
                                sqlbc.ColumnMappings.Add("INTAMT", "INTAMT");
                                sqlbc.ColumnMappings.Add("INTBAL", "INTBAL");
                                sqlbc.ColumnMappings.Add("PRNAMT", "PRNAMT");
                                sqlbc.ColumnMappings.Add("BAL", "BAL");

                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("REMARKS", "REMARKS");

                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING COOP ASSIST LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtCASSISTLedgerList.Clear();
                        dtCASSISTLedger.Rows.Clear();
                        dtCASSISTLedger.Dispose();

                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                            core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                            core2.createParameter("READING COOP ASSIST LEDGER DBF", SqlDbType.VarChar,"@module"),
                            core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                        };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error Syncing COOP ASSIST LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping COOP ASSIST LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing BRIDGE DEPOSIT Files...";
            labelProgress.Update();

            progressBar2.Value = 7;
            progressBar2.Refresh();
            progressBar2.Update();

            #region BRIDGE DEPOSIT REGISTRATION
            path = bdRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtBDRegistration = getDBFRecord(path, sql);

                    if (dtBDRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtBDRegistration.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["REMARKS"] = dr["REMARKS"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[BFD_LED] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtBDRegistrationList = splitTableM(dtBDRegistration, 1);
                        Parallel.ForEach(dtBDRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                sqlbc.DestinationTableName = "[dbo].[BFD_LED]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("BAL", "BAL");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("REMARKS", "REMARKS");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING BRIDGE DEPOSIT REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;

                                }
                            }
                        });

                        dtBDRegistrationList.Clear();
                        dtBDRegistration.Rows.Clear();
                        dtBDRegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING BRIDGE DEPOSIT REG DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error READING BRIDGE DEPOSIT REG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping BRIDGE DEPOSIT REG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing TS COMMON Files...";
            labelProgress.Update();

            progressBar2.Value = 8;
            progressBar2.Refresh();
            progressBar2.Update();

            #region TS COMMON REGISTRATION
            path = tscRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtTSCRegistration = getDBFRecord(path, sql);

                    if (dtTSCRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtTSCRegistration.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[TS_REG_C] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtTSCRegistrationList = splitTableM(dtTSCRegistration, 1);
                        Parallel.ForEach(dtTSCRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[TS_REG_C_" + brCode + "]";
                                sqlbc.DestinationTableName = "[dbo].[TS_REG_C]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("SSBAL", "SSBAL");
                                sqlbc.ColumnMappings.Add("SRBAL", "SRBAL");
                                sqlbc.ColumnMappings.Add("TSBAL", "TSBAL");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING TSC REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtTSCRegistrationList.Clear();
                        dtTSCRegistration.Rows.Clear();
                        dtTSCRegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING TSC REG DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error READING TSC REG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping TS COMMON REG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region TS COMMON LEDGER
            path = tscLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtTSCLedger = getDBFRecord(path, sql);

                    if (dtTSCLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtTSCLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["CERT"] = dr["CERT"].ToString().TrimEnd();
                            dr["REMARKS"] = dr["REMARKS"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();

                            dr["AVAILABLE"] = Convert.ToBoolean(dr["AVAILABLE"]) == true ? 1 : 0;

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[TS_LED_C] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtTSCLedgerList = splitTableM(dtTSCLedger, 10);
                        Parallel.ForEach(dtTSCLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[TS_LED_C_" + brCode + "]";
                                sqlbc.DestinationTableName = "[dbo].[TS_LED_C]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("SSTAMT", "SSTAMT");
                                sqlbc.ColumnMappings.Add("SSBAL", "SSBAL");
                                sqlbc.ColumnMappings.Add("SRTAMT", "SRTAMT");
                                sqlbc.ColumnMappings.Add("SRBAL", "SRBAL");
                                sqlbc.ColumnMappings.Add("TSTAMT", "TSTAMT");
                                sqlbc.ColumnMappings.Add("TSBAL", "TSBAL");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("CERT", "CERT");
                                sqlbc.ColumnMappings.Add("CERTAMT", "CERTAMT");
                                sqlbc.ColumnMappings.Add("REMARKS", "REMARKS");
                                sqlbc.ColumnMappings.Add("AVAILABLE", "AVAILABLE");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING TSC LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtTSCLedgerList.Clear();
                        dtTSCLedger.Rows.Clear();
                        dtTSCLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING TSC LEDGER DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error READING TSC LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping TS COMMON LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region TS COMMON LOG
            path = tscLogPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " ORDER BY stdate ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtTSCLog = getDBFRecord(path, sql);

                    if (dtTSCLog.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtTSCLog.Rows)
                        {
                            dr["SSCNO"] = dr["SSCNO"].ToString().Trim();
                            dr["SNAME"] = dr["SNAME"].ToString().TrimEnd();
                            dr["SSN"] = dr["SSN"].ToString().Trim();
                            dr["SCERTNO"] = dr["SCERTNO"].ToString().TrimEnd();
                            dr["SREM"] = dr["SREM"].ToString().TrimEnd();

                            dr["BSCNO"] = dr["BSCNO"].ToString().Trim();
                            dr["BNAME"] = dr["BNAME"].ToString().TrimEnd();
                            dr["BSN"] = dr["BSN"].ToString().Trim();
                            dr["BCERTNO"] = dr["BCERTNO"].ToString().TrimEnd();
                            dr["BREM"] = dr["BREM"].ToString().TrimEnd();

                            dr["SOLD"] = Convert.ToBoolean(dr["SOLD"]) == true ? 1 : 0;

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[TS_LOG_C] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtTSCLogList = splitTableM(dtTSCLog, 1);
                        Parallel.ForEach(dtTSCLogList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[TS_LED_C_" + brCode + "]";
                                sqlbc.DestinationTableName = "[dbo].[TS_LOG_C]";
                                sqlbc.ColumnMappings.Add("SSCNO", "S_SCNO");
                                sqlbc.ColumnMappings.Add("STDATE", "S_TDATE");
                                sqlbc.ColumnMappings.Add("SNAME", "S_NAME");
                                sqlbc.ColumnMappings.Add("SSN", "S_SN");
                                sqlbc.ColumnMappings.Add("SCERTNO", "S_CERTNO");
                                sqlbc.ColumnMappings.Add("SAMOUNT", "S_AMOUNT");
                                sqlbc.ColumnMappings.Add("SREM", "S_REMARKS");

                                sqlbc.ColumnMappings.Add("BSCNO", "B_SCNO");
                                sqlbc.ColumnMappings.Add("BTDATE", "B_TDATE");
                                sqlbc.ColumnMappings.Add("BNAME", "B_NAME");
                                sqlbc.ColumnMappings.Add("BSN", "B_SN");
                                sqlbc.ColumnMappings.Add("BCERTNO", "B_CERTNO");
                                sqlbc.ColumnMappings.Add("BAMOUNT", "B_AMOUNT");
                                sqlbc.ColumnMappings.Add("BREM", "B_REMARKS");

                                sqlbc.ColumnMappings.Add("SOLD", "IS_SOLD");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING TSC LOG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtTSCLogList.Clear();
                        dtTSCLog.Rows.Clear();
                        dtTSCLog.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING TSC LOG DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error READING TSC LOG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping TS COMMON LOG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing TS PREFERRED Files...";
            labelProgress.Update();

            progressBar2.Value = 9;
            progressBar2.Refresh();
            progressBar2.Update();

            #region TS PREFERRED REGISTRATION
            path = tspRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtTSPRegistration = getDBFRecord(path, sql);

                    if (dtTSPRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtTSPRegistration.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[TS_REG_P] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtTSPRegistrationList = splitTableM(dtTSPRegistration, 10);
                        Parallel.ForEach(dtTSPRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[TS_REG_P_" + brCode + "]";
                                sqlbc.DestinationTableName = "[dbo].[TS_REG_P]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("SSBAL", "SSBAL");
                                sqlbc.ColumnMappings.Add("SRBAL", "SRBAL");
                                sqlbc.ColumnMappings.Add("TSBAL", "TSBAL");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING TSP REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtTSPRegistrationList.Clear();
                        dtTSPRegistration.Rows.Clear();
                        dtTSPRegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING TSP REG DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error READING TSP REG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping TS PREFERRED REG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region TS PREFERRED LEDGER
            path = tspLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtTSPLedger = getDBFRecord(path, sql);

                    if (dtTSPLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtTSPLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["CERT"] = dr["CERT"].ToString().TrimEnd();
                            dr["REMARKS"] = dr["REMARKS"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();

                            dr["AVAILABLE"] = Convert.ToBoolean(dr["AVAILABLE"]) == true ? 1 : 0;

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[TS_LED_P] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtTSPLedgerList = splitTableM(dtTSPLedger, 1);
                        Parallel.ForEach(dtTSPLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[TS_LED_P_" + brCode + "]";
                                sqlbc.DestinationTableName = "[dbo].[TS_LED_P]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("SSTAMT", "SSTAMT");
                                sqlbc.ColumnMappings.Add("SSBAL", "SSBAL");
                                sqlbc.ColumnMappings.Add("SRTAMT", "SRTAMT");
                                sqlbc.ColumnMappings.Add("SRBAL", "SRBAL");
                                sqlbc.ColumnMappings.Add("TSTAMT", "TSTAMT");
                                sqlbc.ColumnMappings.Add("TSBAL", "TSBAL");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("CERT", "CERT");
                                sqlbc.ColumnMappings.Add("CERTAMT", "CERTAMT");
                                sqlbc.ColumnMappings.Add("REMARKS", "REMARKS");
                                sqlbc.ColumnMappings.Add("AVAILABLE", "AVAILABLE");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");
                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING TSP LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtTSPLedgerList.Clear();
                        dtTSPLedger.Rows.Clear();
                        dtTSPLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING TSP LEDGER DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error READING TSP LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping TS PREFERRED LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region TS PREFERRED LOG
            path = tspLogPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " ORDER BY stdate ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtTSPLog = getDBFRecord(path, sql);

                    if (dtTSPLog.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtTSPLog.Rows)
                        {
                            dr["SSCNO"] = dr["SSCNO"].ToString().Trim();
                            dr["SNAME"] = dr["SNAME"].ToString().TrimEnd();
                            dr["SSN"] = dr["SSN"].ToString().Trim();
                            dr["SCERTNO"] = dr["SCERTNO"].ToString().TrimEnd();
                            dr["SREM"] = dr["SREM"].ToString().TrimEnd();

                            dr["BSCNO"] = dr["BSCNO"].ToString().Trim();
                            dr["BNAME"] = dr["BNAME"].ToString().TrimEnd();
                            dr["BSN"] = dr["BSN"].ToString().Trim();
                            dr["BCERTNO"] = dr["BCERTNO"].ToString().TrimEnd();
                            dr["BREM"] = dr["BREM"].ToString().TrimEnd();

                            dr["SOLD"] = Convert.ToBoolean(dr["SOLD"]) == true ? 1 : 0;

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[TS_LOG_P] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtTSPLogList = splitTableM(dtTSPLog, 1);
                        Parallel.ForEach(dtTSPLogList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[TS_LED_C_" + brCode + "]";
                                sqlbc.DestinationTableName = "[dbo].[TS_LOG_P]";
                                sqlbc.ColumnMappings.Add("SSCNO", "S_SCNO");
                                sqlbc.ColumnMappings.Add("STDATE", "S_TDATE");
                                sqlbc.ColumnMappings.Add("SNAME", "S_NAME");
                                sqlbc.ColumnMappings.Add("SSN", "S_SN");
                                sqlbc.ColumnMappings.Add("SCERTNO", "S_CERTNO");
                                sqlbc.ColumnMappings.Add("SAMOUNT", "S_AMOUNT");
                                sqlbc.ColumnMappings.Add("SREM", "S_REMARKS");

                                sqlbc.ColumnMappings.Add("BSCNO", "B_SCNO");
                                sqlbc.ColumnMappings.Add("BTDATE", "B_TDATE");
                                sqlbc.ColumnMappings.Add("BNAME", "B_NAME");
                                sqlbc.ColumnMappings.Add("BSN", "B_SN");
                                sqlbc.ColumnMappings.Add("BCERTNO", "B_CERTNO");
                                sqlbc.ColumnMappings.Add("BAMOUNT", "B_AMOUNT");
                                sqlbc.ColumnMappings.Add("BREM", "B_REMARKS");

                                sqlbc.ColumnMappings.Add("SOLD", "IS_SOLD");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING TSP LOG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtTSPLogList.Clear();
                        dtTSPLog.Rows.Clear();
                        dtTSPLog.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING TSP LOG DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error READING TSP LOG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping TS PREFERRED LOG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing SSD Files...";
            labelProgress.Update();

            progressBar2.Value = 10;
            progressBar2.Refresh();
            progressBar2.Update();

            #region SSD REGISTRATION
            path = ssdRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, SDNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtSSDRegistration = getDBFRecord(path, sql);

                    if (dtSSDRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtSSDRegistration.Rows)
                        {
                            dr["SDNO"] = dr["SDNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[SSD_REG] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtSSDRegistrationList = splitTableM(dtSSDRegistration, 1);
                        Parallel.ForEach(dtSSDRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[SSD_REG_" + brCode + "]";
                                sqlbc.DestinationTableName = "[dbo].[SSD_REG]";
                                sqlbc.ColumnMappings.Add("SDNO", "SDNO");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PLDATE", "PLDATE");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TERM", "TERM");
                                sqlbc.ColumnMappings.Add("RATE", "RATE");
                                sqlbc.ColumnMappings.Add("PRINA", "PRINA");
                                sqlbc.ColumnMappings.Add("LDATE", "LDATE");
                                sqlbc.ColumnMappings.Add("TOTINT", "TOTINT");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING SSD REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtSSDRegistrationList.Clear();
                        dtSSDRegistration.Rows.Clear();
                        dtSSDRegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING SSD REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING SSD REG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping SSD REG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region SSD REGISTRATION HISTORY
            path = ssdRegistrationHistoryPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, SDNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtSSDRegistration = getDBFRecord(path, sql);

                    if (dtSSDRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtSSDRegistration.Rows)
                        {
                            dr["SDNO"] = dr["SDNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[SSD_REG_HISTORY] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtSSDRegistrationList = splitTableM(dtSSDRegistration, 1);
                        Parallel.ForEach(dtSSDRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[SSD_REG_" + brCode + "]";
                                sqlbc.DestinationTableName = "[dbo].[SSD_REG_HISTORY]";
                                sqlbc.ColumnMappings.Add("SDNO", "SDNO");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PLDATE", "PLDATE");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TERM", "TERM");
                                sqlbc.ColumnMappings.Add("RATE", "RATE");
                                sqlbc.ColumnMappings.Add("PRINA", "PRINA");
                                sqlbc.ColumnMappings.Add("LDATE", "LDATE");
                                sqlbc.ColumnMappings.Add("TOTINT", "TOTINT");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING SSD REG HISTORY DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtSSDRegistrationList.Clear();
                        dtSSDRegistration.Rows.Clear();
                        dtSSDRegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING SSD REG HISTORY DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING SSD REG HISTORY File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping SSD REG HISTORY File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region SSD LEDGER
            path = ssdLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != ''  ORDER BY SCNO ASC, SDNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtSSDLedger = getDBFRecord(path, sql);

                    if (dtSSDLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtSSDLedger.Rows)
                        {
                            dr["SDNO"] = dr["SDNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();

                            dr["REFNO"] = dr["REFNO"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[SSD_LED] WHERE BR ='" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtSSDLedgerList = splitTableM(dtSSDLedger, 1);
                        Parallel.ForEach(dtSSDLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[SSD_LED_" + brCode + "]";
                                sqlbc.DestinationTableName = "[dbo].[SSD_LED]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("SDNO", "SDNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("BAL", "BAL");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("REFNO", "REFNO");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING SSD LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtSSDLedgerList.Clear();
                        dtSSDLedger.Rows.Clear();
                        dtSSDLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING SSD LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING SSD LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping SSD LEDGER File not Found";
                labelProgress.Update();
            }

            core2.CloseConnection();
            #endregion

            #region SSD LEDGER HISTORY
            path = ssdLedgerHistoryPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != ''  ORDER BY SCNO ASC, SDNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtSSDLedger = getDBFRecord(path, sql);

                    if (dtSSDLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtSSDLedger.Rows)
                        {
                            dr["SDNO"] = dr["SDNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();

                            dr["REFNO"] = dr["REFNO"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[SSD_LED_HISTORY] WHERE BR ='" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtSSDLedgerList = splitTableM(dtSSDLedger, 1);
                        Parallel.ForEach(dtSSDLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[SSD_LED_" + brCode + "]";
                                sqlbc.DestinationTableName = "[dbo].[SSD_LED_HISTORY]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("SDNO", "SDNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("BAL", "BAL");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("REFNO", "REFNO");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING SSD LEDGER HISTORY DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtSSDLedgerList.Clear();
                        dtSSDLedger.Rows.Clear();
                        dtSSDLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING SSD LEDGER HISTORY DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING SSD LEDGER HISTORY File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping SSD LEDGER HISTORY File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing TD Files...";
            labelProgress.Update();

            progressBar2.Value = 11;
            progressBar2.Refresh();
            progressBar2.Update();

            #region TD REGISTRATION
            path = tdRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != ''  ORDER BY SCNO ASC, TDNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtTDRegistration = getDBFRecord(path, sql);

                    if (dtTDRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtTDRegistration.Rows)
                        {
                            dr["TDNO"] = dr["TDNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["MOP"] = dr["MOP"].ToString().Trim();
                            dr["TYPE"] = dr["TYPE"].ToString().Trim();
                            dr["REFNO"] = dr["REFNO"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[TD_REG] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtTDRegistrationList = splitTableM(dtTDRegistration, 1);
                        Parallel.ForEach(dtTDRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.TD_REG_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[TD_REG]";
                                sqlbc.ColumnMappings.Add("TDNO", "TDNO");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PLDATE", "PLDATE");
                                sqlbc.ColumnMappings.Add("TRDATE", "TRDATE");
                                sqlbc.ColumnMappings.Add("TERM", "TERM");
                                sqlbc.ColumnMappings.Add("RATE", "RATE");
                                sqlbc.ColumnMappings.Add("PRINA", "PRINA");
                                sqlbc.ColumnMappings.Add("MOP", "MOP");
                                sqlbc.ColumnMappings.Add("TYPE", "TYPE");
                                sqlbc.ColumnMappings.Add("REFNO", "REFNO");
                                sqlbc.ColumnMappings.Add("LDATE", "LDATE");
                                sqlbc.ColumnMappings.Add("TOTINT", "TOTINT");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING TD REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtTDRegistrationList.Clear();
                        dtTDRegistration.Rows.Clear();
                        dtTDRegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING TD REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING TD REG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping TD REG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region TD LEDGER
            path = tdLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != ''  ORDER BY SCNO ASC, TDNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtTDLedger = getDBFRecord(path, sql);

                    if (dtTDLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtTDLedger.Rows)
                        {
                            dr["TDNO"] = dr["TDNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[TD_LED] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtTDLedgerList = splitTableM(dtTDLedger, 1);
                        Parallel.ForEach(dtTDLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.TD_LED_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[TD_LED]";
                                sqlbc.ColumnMappings.Add("TDNO", "TDNO");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("INT", "INT");
                                sqlbc.ColumnMappings.Add("BAL", "BAL");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING TD LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtTDLedgerList.Clear();
                        dtTDLedger.Rows.Clear();
                        dtTDLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING TD LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING TD LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping TD LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing FPLAN Files...";
            labelProgress.Update();

            progressBar2.Value = 12;
            progressBar2.Refresh();
            progressBar2.Update();

            #region FPLAN REGISTRATION
            path = fplanRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, FPNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtFPlanRegistration = getDBFRecord(path, sql);

                    if (dtFPlanRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtFPlanRegistration.Rows)
                        {
                            dr["FPNO"] = dr["FPNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["NOP"] = dr["NOP"].ToString().TrimEnd();
                            dr["MOP"] = dr["MOP"].ToString().TrimEnd();

                            dr["CONV"] = dr["CONV"].ToString().TrimEnd();
                            dr["TRFR"] = dr["TRFR"].ToString().TrimEnd();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[FPLAN_REG] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtFPlanRegistrationList = splitTableM(dtFPlanRegistration, 1);
                        Parallel.ForEach(dtFPlanRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.FPLAN_REG_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[FPLAN_REG]";
                                sqlbc.ColumnMappings.Add("FPNO", "FPNO");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TERM", "TERM");
                                sqlbc.ColumnMappings.Add("AMOUNT", "AMOUNT");
                                sqlbc.ColumnMappings.Add("PDATE", "PDATE");
                                sqlbc.ColumnMappings.Add("MATDAT", "MATDAT");
                                sqlbc.ColumnMappings.Add("NOP", "NOP");
                                sqlbc.ColumnMappings.Add("MOP", "MOP");
                                sqlbc.ColumnMappings.Add("RATE", "RATE");
                                sqlbc.ColumnMappings.Add("CONV", "CONV");
                                sqlbc.ColumnMappings.Add("TRFR", "TRFR");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");
                                //sqlbc.ColumnMappings.Add("DATECONV", "DATECONV");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING FPLAN REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtFPlanRegistrationList.Clear();
                        dtFPlanRegistration.Rows.Clear();
                        dtFPlanRegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING FPLAN REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING FPLAN REG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping FPLAN REG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region FPLAN LEDGER
            path = fplanLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, FPNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtFPlanLedger = getDBFRecord(path, sql);

                    if (dtFPlanLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtFPlanLedger.Rows)
                        {
                            dr["FPNO"] = dr["FPNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();

                            dr["BR"] = brCode;

                            //dr["REF"] = dr["REF"].ToString().TrimEnd();
                        }

                        String delete = "DELETE FROM [dbo].[FPLAN_LED] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtFPlanLedgerList = splitTableM(dtFPlanLedger, 1);
                        Parallel.ForEach(dtFPlanLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.FPLAN_LED_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[FPLAN_LED]";
                                sqlbc.ColumnMappings.Add("FPNO", "FPNO");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");
                                //sqlbc.ColumnMappings.Add("REF", "REF");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING FPLAN LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtFPlanLedgerList.Clear();
                        dtFPlanLedger.Rows.Clear();
                        dtFPlanLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING FPLAN LEDGER DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING FPLAN LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping FPLAN LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing FPLUS Files...";
            labelProgress.Update();

            progressBar2.Value = 13;
            progressBar2.Refresh();
            progressBar2.Update();

            #region FPLUS REGISTRATION
            path = fplusRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, FPNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtFPlusRegistration = getDBFRecord(path, sql);

                    if (dtFPlusRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtFPlusRegistration.Rows)
                        {
                            dr["FPNO"] = dr["FPNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["NOP"] = dr["NOP"].ToString().TrimEnd();
                            dr["MOP"] = dr["MOP"].ToString().TrimEnd();

                            dr["CONV"] = dr["CONV"].ToString().TrimEnd();
                            dr["TRFR"] = dr["TRFR"].ToString().TrimEnd();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[FPLUS_REG] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtFPlusRegistrationList = splitTableM(dtFPlusRegistration, 1);
                        Parallel.ForEach(dtFPlusRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.FPLUS_REG_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[FPLUS_REG]";
                                sqlbc.ColumnMappings.Add("FPNO", "FPNO");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TERM", "TERM");
                                sqlbc.ColumnMappings.Add("AMOUNT", "AMOUNT");
                                sqlbc.ColumnMappings.Add("PDATE", "PDATE");
                                sqlbc.ColumnMappings.Add("MATDAT", "MATDAT");
                                sqlbc.ColumnMappings.Add("MATVAL", "MATVAL");
                                sqlbc.ColumnMappings.Add("NOP", "NOP");
                                sqlbc.ColumnMappings.Add("MOP", "MOP");
                                sqlbc.ColumnMappings.Add("RATE", "RATE");
                                sqlbc.ColumnMappings.Add("CONV", "CONV");
                                sqlbc.ColumnMappings.Add("TRFR", "TRFR");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("INSBAL", "INSBAL");
                                sqlbc.ColumnMappings.Add("MIP", "MIP");
                                sqlbc.ColumnMappings.Add("DATECONV", "DATECONV");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING FPLUS REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtFPlusRegistrationList.Clear();
                        dtFPlusRegistration.Rows.Clear();
                        dtFPlusRegistration.Dispose();

                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING FPLUS REG DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING FPLUS REG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping FPLUS REG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region FPLUS LEDGER
            path = fplusLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, FPNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtFPlusLedger = getDBFRecord(path, sql);

                    if (dtFPlusLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtFPlusLedger.Rows)
                        {
                            dr["FPNO"] = dr["FPNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();

                            dr["REF"] = dr["REF"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[FPLUS_LED] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtFPlusLedgerList = splitTableM(dtFPlusLedger, 1);
                        Parallel.ForEach(dtFPlusLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.FPLUS_LED_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[FPLUS_LED]";
                                sqlbc.ColumnMappings.Add("FPNO", "FPNO");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("INSAMT", "INSAMT");
                                sqlbc.ColumnMappings.Add("INSBAL", "INSBAL");
                                sqlbc.ColumnMappings.Add("PRNAMT", "PRNAMT");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");
                                sqlbc.ColumnMappings.Add("REF", "REF");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                                        core2.createParameter("SYNCING FPLUS LEDGER DBF", SqlDbType.VarChar,"@module"),
                                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtFPlusLedgerList.Clear();
                        dtFPlusLedger.Rows.Clear();
                        dtFPlusLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING FPLUS LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING FPLUS LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping FPLUS LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            #endregion

            labelProgress.Text = "Syncing EDUSECURE Files...";
            labelProgress.Update();

            progressBar2.Value = 14;
            progressBar2.Refresh();
            progressBar2.Update();

            #region EDUSECURE REGISTRATION
            path = eduRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, ACCTNO DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtEDURegistration = getDBFRecord(path, sql);

                    if (dtEDURegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtEDURegistration.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["ACCTNO"] = dr["ACCTNO"].ToString().Trim();

                            dr["BNAME"] = dr["BNAME"].ToString().TrimEnd();
                            dr["MOP"] = dr["MOP"].ToString().TrimEnd();
                            dr["NOP"] = dr["NOP"].ToString().TrimEnd();

                            dr["ORECEIPT"] = dr["ORECEIPT"].ToString().TrimEnd();
                            dr["DMEMO"] = dr["DMEMO"].ToString().TrimEnd();
                            dr["IBM"] = dr["IBM"].ToString().TrimEnd();

                            dr["HIS"] = Convert.ToBoolean(dr["HIS"]) == true ? 1 : 0;

                            dr["TERMREASON"] = dr["TERMREASON"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[EDU_REG] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);
                        List<DataTable> dtEDURegistrationList = splitTableM(dtEDURegistration, 1);
                        Parallel.ForEach(dtEDURegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.EDU_REG_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[EDU_REG]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("ACCTNO", "ACCTNO");
                                sqlbc.ColumnMappings.Add("BNAME", "BNAME");
                                sqlbc.ColumnMappings.Add("BDOB", "BDOB");
                                sqlbc.ColumnMappings.Add("MOP", "MOP");
                                sqlbc.ColumnMappings.Add("NOP", "NOP");
                                sqlbc.ColumnMappings.Add("EFFDATE", "EFFDATE");
                                sqlbc.ColumnMappings.Add("AMOUNT", "AMOUNT");
                                sqlbc.ColumnMappings.Add("TERM", "TERM");
                                sqlbc.ColumnMappings.Add("INS", "INS");
                                sqlbc.ColumnMappings.Add("ADBCOVER", "ADBCOVER");
                                sqlbc.ColumnMappings.Add("INTBAL", "INTBAL");
                                sqlbc.ColumnMappings.Add("BAL", "BAL");
                                sqlbc.ColumnMappings.Add("PAYDATE", "PAYDATE");
                                sqlbc.ColumnMappings.Add("MATVAL", "MATVAL");
                                sqlbc.ColumnMappings.Add("ORECEIPT", "ORECEIPT");
                                sqlbc.ColumnMappings.Add("DMEMO", "DMEMO");
                                sqlbc.ColumnMappings.Add("IBM", "IBM");
                                sqlbc.ColumnMappings.Add("LDATE", "LDATE");
                                sqlbc.ColumnMappings.Add("HIS", "HIS");
                                sqlbc.ColumnMappings.Add("STATUS", "STATUS");
                                sqlbc.ColumnMappings.Add("TERMDATE", "TERMDATE");
                                sqlbc.ColumnMappings.Add("TERMVAL", "TERMVAL");
                                sqlbc.ColumnMappings.Add("TERMREASON", "TERMREASON");
                                sqlbc.ColumnMappings.Add("GPPM", "GPPM");

                                sqlbc.ColumnMappings.Add("BR", "BR");
                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                            core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                            core2.createParameter("SYNCING EDU REG DBF", SqlDbType.VarChar,"@module"),
                                            core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                        };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtEDURegistrationList.Clear();
                        dtEDURegistration.Rows.Clear();
                        dtEDURegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING EDU REG DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING EDU REG File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping EDUSECURE REG File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();

            #endregion

            #region EDUSECURE LEDGER
            path = eduLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, ACCTNO ASC, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtEDULedger = getDBFRecord(path, sql);

                    if (dtEDULedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtEDULedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["ACCTNO"] = dr["ACCTNO"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["REMARKS"] = dr["REMARKS"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[EDU_LED] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtEDULedgerList = splitTableM(dtEDULedger, 1);
                        Parallel.ForEach(dtEDULedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.EDU_LED_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[EDU_LED]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("ACCTNO", "ACCTNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("INSAMT", "INSAMT");
                                sqlbc.ColumnMappings.Add("INTAMT", "INTAMT");
                                sqlbc.ColumnMappings.Add("INTBAL", "INTBAL");
                                sqlbc.ColumnMappings.Add("PRNAMT", "PRNAMT");
                                sqlbc.ColumnMappings.Add("BAL", "BAL");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("REMARKS", "REMARKS");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING EDU LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtEDULedgerList.Clear();
                        dtEDULedger.Rows.Clear();
                        dtEDULedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING EDU LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING EDU LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping EDUSECURE LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing PR Files...";
            labelProgress.Update();

            progressBar2.Value = 15;
            progressBar2.Refresh();
            progressBar2.Update();

            #region PR LEDGER
            path = prLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO, TCTR DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtPRLedger = getDBFRecord(path, sql);

                    if (dtPRLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtPRLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();
                            dr["REF"] = dr["REF"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[PR_LED] WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtPRLedgerList = splitTableM(dtPRLedger, 1);
                        Parallel.ForEach(dtPRLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "[dbo].[PR_LED_" + brCode + "]";
                                sqlbc.DestinationTableName = "dbo.PR_LED";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("REF", "REF");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING PR LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtPRLedgerList.Clear();
                        dtPRLedger.Rows.Clear();
                        dtPRLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("READING PR LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING PR LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping PR LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing COMMON Files...";
            labelProgress.Update();

            progressBar2.Value = 16;
            progressBar2.Refresh();
            progressBar2.Update();

            #region COMMON LEDGER
            /*
            path = commonLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *,'' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, TCTR DESC";
            
            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtCOMMONLedger = getDBFRecord(path, sql);

                    if (dtCOMMONLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtCOMMONLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();

                            dr["CHKNUM"] = dr["CHKNUM"].ToString().TrimEnd();

                            dr["CLRD"] = Convert.ToBoolean(dr["CLRD"]) == true ? 1 : 0;
                            dr["JSC"] = Convert.ToBoolean(dr["JSC"]) == true ? 1 : 0;

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM dbo.COMMON_LED_ALL WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtCOMMONLedgerList = splitTable(dtCOMMONLedger, 0);
                        Parallel.ForEach(dtCOMMONLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.COM_LED_" + brCode;
                                sqlbc.DestinationTableName = "dbo.COMMON_LED_ALL";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("WBAL", "WBAL");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");
                                sqlbc.ColumnMappings.Add("CLRDT", "CLRDT");
                                sqlbc.ColumnMappings.Add("CLRD", "CLRD");
                                sqlbc.ColumnMappings.Add("CHKNUM", "CHKNUM");
                                sqlbc.ColumnMappings.Add("JSC", "JSC");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                { 
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING COMMON LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtCOMMONLedgerList.Clear();
                        dtCOMMONLedger.Rows.Clear();
                        dtCOMMONLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING COMMON LEDGER DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING COMMON File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping COMMON LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            */
            #endregion

            labelProgress.Text = "Syncing PREFERRED Files...";
            labelProgress.Update();

            progressBar2.Value = 17;
            progressBar2.Refresh();
            progressBar2.Update();

            #region PREFERRED LEDGER
            /*
            path = preferredLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' AS BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, TCTR DESC";
            
            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtPREFERREDLedger = getDBFRecord(path, sql);

                    if (dtPREFERREDLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtPREFERREDLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();
                            dr["VCODE"] = dr["VCODE"].ToString().TrimEnd();

                            dr["CHKNUM"] = dr["CHKNUM"].ToString().TrimEnd();

                            dr["CLRD"] = Convert.ToBoolean(dr["CLRD"]) == true ? 1 : 0;
                            dr["JSC"] = Convert.ToBoolean(dr["JSC"]) == true ? 1 : 0;

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM dbo.PREFERRED_LED_ALL WHERE BR = '" + brCode + "' ";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtPREFERREDLedgerList = splitTable(dtPREFERREDLedger, 0);
                        Parallel.ForEach(dtPREFERREDLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.PREF_LED_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[PREFERRED_LED_ALL]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("RBAL", "RBAL");
                                sqlbc.ColumnMappings.Add("WBAL", "WBAL");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");
                                sqlbc.ColumnMappings.Add("VCODE", "VCODE");
                                sqlbc.ColumnMappings.Add("CLRDT", "CLRDT");
                                sqlbc.ColumnMappings.Add("CLRD", "CLRD");
                                sqlbc.ColumnMappings.Add("CHKNUM", "CHKNUM");
                                sqlbc.ColumnMappings.Add("JSC", "JSC");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING PREFERRED LEDGER DBF", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtPREFERREDLedgerList.Clear();
                        dtPREFERREDLedger.Rows.Clear();
                        dtPREFERREDLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING PREFERRED LEDGER DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING PREFERRED LEDGER File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping PREFERRED LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            */
            #endregion

            labelProgress.Text = "Syncing CAC Files...";
            labelProgress.Update();

            progressBar2.Value = 18;
            progressBar2.Refresh();
            progressBar2.Update();

            #region CAC LEDGER
            path = cacLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, PLNO ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtCACLedger = getDBFRecord(path, sql);

                    if (dtCACLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtCACLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();

                            dr["PRODUCT"] = dr["PRODUCT"].ToString().TrimEnd();
                            dr["PLNO"] = dr["PLNO"].ToString().TrimEnd();
                            dr["MOP"] = dr["MOP"].ToString().TrimEnd();

                            dr["OR"] = dr["OR"].ToString().TrimEnd();
                            dr["IBM"] = dr["IBM"].ToString().TrimEnd();
                            dr["REFBY"] = dr["REFBY"].ToString().TrimEnd();
                            dr["HEALTHCARD"] = dr["HEALTHCARD"].ToString().TrimEnd();
                            dr["CACPROD"] = dr["CACPROD"].ToString().TrimEnd();

                            dr["CLAIM"] = Convert.ToBoolean(dr["CLAIM"]) == true ? 1 : 0;
                            dr["NEW"] = Convert.ToBoolean(dr["NEW"]) == true ? 1 : 0;
                            dr["BR"] = brCode;
                        }

                        //String delete = "DELETE FROM dbo.CAC_LED_" + brCode + "";
                        String delete = "DELETE FROM [dbo].[CAC_LED] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtCACLedgerList = splitTableM(dtCACLedger, 1);

                        Parallel.ForEach(dtCACLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.CAC_LED_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[CAC_LED]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PRODUCT", "PRODUCT");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("EFFDATE", "EFFDATE");
                                sqlbc.ColumnMappings.Add("MATDATE", "MATDATE");
                                sqlbc.ColumnMappings.Add("DATECLAIM", "DATECLAIM");
                                sqlbc.ColumnMappings.Add("CLAIM", "CLAIM");
                                sqlbc.ColumnMappings.Add("PREMIUM", "PREMIUM");
                                sqlbc.ColumnMappings.Add("MGTFEE", "MGTFEE");
                                sqlbc.ColumnMappings.Add("PLNO", "PLNO");
                                sqlbc.ColumnMappings.Add("MOP", "MOP");
                                sqlbc.ColumnMappings.Add("OR", "OR_");
                                sqlbc.ColumnMappings.Add("IBM", "IBM");
                                sqlbc.ColumnMappings.Add("REFBY", "REFBY");
                                sqlbc.ColumnMappings.Add("HEALTHCARD", "HEALTHCARD");
                                sqlbc.ColumnMappings.Add("IRATE", "IRATE");
                                sqlbc.ColumnMappings.Add("CACPRODID", "CACPRODID");
                                sqlbc.ColumnMappings.Add("NEW", "NEW_");
                                sqlbc.ColumnMappings.Add("INCTYPE", "INCTYPE");
                                sqlbc.ColumnMappings.Add("CACPROD", "CACPROD");
                                // IF ALL
                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        //core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING CAC LEDGER DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtCACLedgerList.Clear();
                        dtCACLedger.Rows.Clear();
                        dtCACLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING CAC DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING CAC File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping CAC LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing HEALTH Files...";
            labelProgress.Update();

            progressBar2.Value = 19;
            progressBar2.Refresh();
            progressBar2.Update();

            #region HEALTH
            path = healthLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtHEALTHLedger = getDBFRecord(path, sql);

                    if (dtHEALTHLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtHEALTHLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["FN"] = dr["FN"].ToString().Trim();
                            dr["GN"] = dr["GN"].ToString().Trim();
                            dr["MN"] = dr["MN"].ToString().Trim();

                            dr["HEALTHCARD"] = dr["HEALTHCARD"].ToString().TrimEnd();
                            dr["PLAN"] = dr["PLAN"].ToString().TrimEnd();

                            dr["DONE"] = Convert.ToBoolean(dr["DONE"]) == true ? 1 : 0;
                            dr["BR"] = brCode;
                        }

                        //String delete = "DELETE FROM dbo.HLTHCR_" + brCode + "";
                        String delete = "DELETE FROM [dbo].[HLTHCR] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtHEALTHLedgerList = splitTableM(dtHEALTHLedger, 1);

                        Parallel.ForEach(dtHEALTHLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.HLTHCR_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[HLTHCR]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("FN", "FN");
                                sqlbc.ColumnMappings.Add("GN", "GN");
                                sqlbc.ColumnMappings.Add("MN", "MN");
                                sqlbc.ColumnMappings.Add("HEALTHCARD", "HEALTHCARD");
                                sqlbc.ColumnMappings.Add("PLAN", "PLAN");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("DONE", "DONE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING HEALTH LEDGER DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtHEALTHLedgerList.Clear();
                        dtHEALTHLedger.Rows.Clear();
                        dtHEALTHLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING HEALTH DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING HEALTH File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping HEALTH LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing ICLAIM Files...";
            labelProgress.Update();

            progressBar2.Value = 20;
            progressBar2.Refresh();
            progressBar2.Update();

            #region ICLAIM
            path = iclaimLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, PLNO DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtICLAIMLedger = getDBFRecord(path, sql);

                    if (dtICLAIMLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtICLAIMLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["PLNO"] = dr["PLNO"].ToString().Trim();

                            dr["REMARKS"] = dr["REMARKS"].ToString().TrimEnd();
                            dr["BR"] = brCode;
                        }

                        //String delete = "DELETE FROM dbo.IFIRE_" + brCode + "";
                        String delete = "DELETE FROM [dbo].[ICLAIM] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtICLAIMLedgerList = splitTableM(dtICLAIMLedger, 1);

                        Parallel.ForEach(dtICLAIMLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.ICLAIM_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[ICLAIM]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("INSTYPE", "INSTYPE");
                                sqlbc.ColumnMappings.Add("PLNO", "PLNO");
                                sqlbc.ColumnMappings.Add("AMOUNT", "AMOUNT");
                                sqlbc.ColumnMappings.Add("REMARKS", "REMARKS");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING ICLAIM DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtICLAIMLedgerList.Clear();
                        dtICLAIMLedger.Rows.Clear();
                        dtICLAIMLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING ICLAIM DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING ICLAIM File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping ICLAIM File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing IFIRE Files...";
            labelProgress.Update();

            progressBar2.Value = 21;
            progressBar2.Refresh();
            progressBar2.Update();

            #region IFIRE LEDGER
            path = ifireLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, PLNO DESC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtIFIRELedger = getDBFRecord(path, sql);

                    if (dtIFIRELedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtIFIRELedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["PLNO"] = dr["PLNO"].ToString().Trim();
                            dr["INVOICE"] = dr["INVOICE"].ToString().Trim();

                            dr["REFNO"] = dr["REFNO"].ToString().TrimEnd();

                            dr["BADRS"] = dr["BADRS"].ToString().TrimEnd();
                            dr["RADRS"] = dr["RADRS"].ToString().TrimEnd();

                            dr["UCODE"] = dr["UCODE"].ToString().Trim();

                            dr["CHK1"] = Convert.ToBoolean(dr["CHK1"]) == true ? 1 : 0;
                            dr["CHK2"] = Convert.ToBoolean(dr["CHK2"]) == true ? 1 : 0;
                            dr["CHK3"] = Convert.ToBoolean(dr["CHK3"]) == true ? 1 : 0;
                            dr["CHK4"] = Convert.ToBoolean(dr["CHK4"]) == true ? 1 : 0;
                            dr["CHK5"] = Convert.ToBoolean(dr["CHK5"]) == true ? 1 : 0;
                            dr["CHK6"] = Convert.ToBoolean(dr["CHK6"]) == true ? 1 : 0;
                            dr["CHK7"] = Convert.ToBoolean(dr["CHK7"]) == true ? 1 : 0;
                            dr["CHK8"] = Convert.ToBoolean(dr["CHK8"]) == true ? 1 : 0;
                            dr["CHK9"] = Convert.ToBoolean(dr["CHK9"]) == true ? 1 : 0;
                            dr["CHK10"] = Convert.ToBoolean(dr["CHK10"]) == true ? 1 : 0;
                            dr["CHK11"] = Convert.ToBoolean(dr["CHK11"]) == true ? 1 : 0;
                            dr["CHK12"] = Convert.ToBoolean(dr["CHK12"]) == true ? 1 : 0;
                            dr["CHK13"] = Convert.ToBoolean(dr["CHK13"]) == true ? 1 : 0;

                            dr["TXT1"] = dr["TXT1"].ToString().TrimEnd();
                            dr["TXT2"] = dr["TXT2"].ToString().TrimEnd();
                            dr["TXT3"] = dr["TXT3"].ToString().TrimEnd();
                            dr["TXT4"] = dr["TXT4"].ToString().TrimEnd();

                            dr["ACTIVE"] = Convert.ToBoolean(dr["ACTIVE"]) == true ? 1 : 0;
                            dr["BR"] = brCode;
                        }

                        //String delete = "DELETE FROM dbo.IFIRE_" + brCode + "";
                        String delete = "DELETE FROM [dbo].[IFIRE] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtIFIRELedgerList = splitTableM(dtIFIRELedger, 1);

                        Parallel.ForEach(dtIFIRELedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.IFIRE_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[IFIRE]";
                                sqlbc.ColumnMappings.Add("ACTIVE", "ACTIVE");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PLNO", "PLNO");
                                sqlbc.ColumnMappings.Add("INVOICE", "INVOICE");
                                sqlbc.ColumnMappings.Add("PLDATE", "PLDATE");
                                sqlbc.ColumnMappings.Add("EDATE", "EDATE");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("REFNO", "REFNO");
                                sqlbc.ColumnMappings.Add("MOP", "MOP");
                                sqlbc.ColumnMappings.Add("TOA", "TOA");
                                sqlbc.ColumnMappings.Add("BADRS", "BADRS");
                                sqlbc.ColumnMappings.Add("RADRS", "RADRS");
                                sqlbc.ColumnMappings.Add("CBLDG", "CBLDG");
                                sqlbc.ColumnMappings.Add("CFF", "CFF");
                                sqlbc.ColumnMappings.Add("CME", "CME");
                                sqlbc.ColumnMappings.Add("CSI", "CSI");
                                sqlbc.ColumnMappings.Add("CEQ", "CEQ");
                                sqlbc.ColumnMappings.Add("CBURG", "CBURG");
                                sqlbc.ColumnMappings.Add("CFT", "CFT");
                                sqlbc.ColumnMappings.Add("CRSMD", "CRSMD");
                                sqlbc.ColumnMappings.Add("CEC", "CEC");
                                sqlbc.ColumnMappings.Add("CLBLDG", "CLBLDG");
                                sqlbc.ColumnMappings.Add("CLFF", "CLFF");
                                sqlbc.ColumnMappings.Add("CLME", "CLME");
                                sqlbc.ColumnMappings.Add("CLSI", "CLSI");
                                sqlbc.ColumnMappings.Add("CLEQ", "CLEQ");
                                sqlbc.ColumnMappings.Add("CLBURG", "CLBURG");
                                sqlbc.ColumnMappings.Add("CLFT", "CLFT");
                                sqlbc.ColumnMappings.Add("CLRSMD", "CLRSMD");
                                sqlbc.ColumnMappings.Add("CLEC", "CLEC");

                                sqlbc.ColumnMappings.Add("CLDST", "CLDST");
                                sqlbc.ColumnMappings.Add("CLVAT", "CLVAT");
                                sqlbc.ColumnMappings.Add("CLLGT", "CLLGT");
                                sqlbc.ColumnMappings.Add("CLPFEE", "CLPFEE");
                                sqlbc.ColumnMappings.Add("GPREM", "GPREM");
                                sqlbc.ColumnMappings.Add("MGMFEE", "MGMFEE");
                                sqlbc.ColumnMappings.Add("NPREM", "NPREM");

                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("CHK1", "CHK1");
                                sqlbc.ColumnMappings.Add("CHK2", "CHK2");
                                sqlbc.ColumnMappings.Add("CHK3", "CHK3");
                                sqlbc.ColumnMappings.Add("CHK4", "CHK4");
                                sqlbc.ColumnMappings.Add("CHK5", "CHK5");
                                sqlbc.ColumnMappings.Add("CHK6", "CHK6");
                                sqlbc.ColumnMappings.Add("CHK7", "CHK7");
                                sqlbc.ColumnMappings.Add("CHK8", "CHK8");
                                sqlbc.ColumnMappings.Add("CHK9", "CHK9");
                                sqlbc.ColumnMappings.Add("CHK10", "CHK10");
                                sqlbc.ColumnMappings.Add("CHK11", "CHK11");
                                sqlbc.ColumnMappings.Add("CHK12", "CHK12");
                                sqlbc.ColumnMappings.Add("CHK13", "CHK13");

                                sqlbc.ColumnMappings.Add("TXT1", "TXT1");
                                sqlbc.ColumnMappings.Add("TXT2", "TXT2");
                                sqlbc.ColumnMappings.Add("TXT3", "TXT3");
                                sqlbc.ColumnMappings.Add("TXT4", "TXT4");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING IFIRE LEDGER DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtIFIRELedgerList.Clear();
                        dtIFIRELedger.Rows.Clear();
                        dtIFIRELedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING IFIRE DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING IFIRE File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping IFIRE LEDGER File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing Life Insurance Files...";
            labelProgress.Update();

            progressBar2.Value = 22;
            progressBar2.Refresh();
            progressBar2.Update();

            #region LIBEN
            path = libenLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, LPAFNO ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtLIBEN = getDBFRecord(path, sql);

                    if (dtLIBEN.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtLIBEN.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["LPAFNO"] = dr["LPAFNO"].ToString().Trim();
                            dr["NAME"] = dr["NAME"].ToString().TrimEnd();
                            dr["ADDRESS"] = dr["ADDRESS"].ToString().TrimEnd();

                            dr["RELATE"] = dr["RELATE"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        //String delete = "DELETE FROM dbo.IFIRE_" + brCode + "";
                        String delete = "DELETE FROM [dbo].[LI_BEN] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtLIBENList = splitTableM(dtLIBEN, 1);

                        Parallel.ForEach(dtLIBENList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.LI_BEN_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[LI_BEN]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("LPAFNO", "LPAFNO");
                                sqlbc.ColumnMappings.Add("NAME", "NAME");
                                sqlbc.ColumnMappings.Add("AGE", "AGE");
                                sqlbc.ColumnMappings.Add("ADDRESS", "ADDRESS");
                                sqlbc.ColumnMappings.Add("RELATE", "RELATE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING LIBEN DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtLIBENList.Clear();
                        dtLIBEN.Rows.Clear();
                        dtLIBEN.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING LIBEN DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING LIBEN File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping LIBEN File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region LI REGISTRATION
            path = liRegistrationPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, LPAFNO ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtLIRegistration = getDBFRecord(path, sql);

                    if (dtLIRegistration.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtLIRegistration.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["LPAFNO"] = dr["LPAFNO"].ToString().Trim();
                            dr["SCODE"] = dr["SCODE"].ToString().Trim();
                            dr["MOP"] = dr["MOP"].ToString().Trim();
                            dr["OR"] = dr["OR"].ToString().Trim();
                            dr["CLREMARKS"] = dr["CLREMARKS"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[LI_REG] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtLIRegistrationList = splitTableM(dtLIRegistration, 1);

                        Parallel.ForEach(dtLIRegistrationList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.LI_BEN_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[LI_REG]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PLDATE", "PLDATE");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TYPE", "TYPE_");
                                sqlbc.ColumnMappings.Add("LPAFNO", "LPAFNO");
                                sqlbc.ColumnMappings.Add("SCODE", "SCODE");
                                sqlbc.ColumnMappings.Add("YTERM", "YTERM");
                                sqlbc.ColumnMappings.Add("MOP", "MOP");
                                sqlbc.ColumnMappings.Add("CPRICE", "CPRICE");
                                sqlbc.ColumnMappings.Add("DDATE", "DDATE");
                                sqlbc.ColumnMappings.Add("DAMT", "DAMT");
                                sqlbc.ColumnMappings.Add("OR", "OR_");
                                sqlbc.ColumnMappings.Add("CLDATE", "CLDATE");
                                sqlbc.ColumnMappings.Add("CLREMARKS", "CLREMARKS");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING LI Registration DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtLIRegistrationList.Clear();
                        dtLIRegistration.Rows.Clear();
                        dtLIRegistration.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING LI Registration DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING LI Registration File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping LI Registration File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            #region LI LEDGER
            path = liLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, LPAFNO ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtLILedger = getDBFRecord(path, sql);

                    if (dtLILedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtLILedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["LPAFNO"] = dr["LPAFNO"].ToString().Trim();
                            dr["TCODE"] = dr["TCODE"].ToString().Trim();
                            dr["REMARKS"] = dr["REMARKS"].ToString().TrimEnd();
                            dr["UCODE"] = dr["UCODE"].ToString().TrimEnd();

                            dr["BR"] = brCode;
                        }

                        String delete = "DELETE FROM [dbo].[LI_LED] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtLILedgerList = splitTableM(dtLILedger, 1);

                        Parallel.ForEach(dtLILedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.LI_BEN_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[LI_LED]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("LPAFNO", "LPAFNO");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("TCTR", "TCTR");
                                sqlbc.ColumnMappings.Add("TAMT", "TAMT");
                                sqlbc.ColumnMappings.Add("BAL", "BAL");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("REMARKS", "REMARKS");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING LI Ledger DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtLILedgerList.Clear();
                        dtLILedger.Rows.Clear();
                        dtLILedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING LI Ledger DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING LI Ledger File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping LI Ledger File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing Motorcycle Comprehensive Insurance Files...";
            labelProgress.Update();

            progressBar2.Value = 23;
            progressBar2.Refresh();
            progressBar2.Update();

            #region MCCI Registration
            path = mcciLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, PLNO ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMCCILedger = getDBFRecord(path, sql);

                    if (dtMCCILedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMCCILedger.Rows)
                        {
                            dr["ACTIVE"] = Convert.ToBoolean(dr["ACTIVE"]) == true ? 1 : 0;
                            dr["CTPL"] = Convert.ToBoolean(dr["CTPL"]) == true ? 1 : 0;
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["PLNO"] = dr["PLNO"].ToString().Trim();
                            dr["INVOICE"] = dr["INVOICE"].ToString().Trim();

                            dr["REFNO"] = dr["REFNO"].ToString().Trim();
                            dr["PLATENO"] = dr["PLATENO"].ToString().Trim();

                            dr["CTHEFT"] = Convert.ToBoolean(dr["CTHEFT"]) == true ? 1 : 0;

                            dr["UCODE"] = dr["UCODE"].ToString().Trim();

                            DateTime VALIDDATE = DateTime.Parse("01/01/1753");
                            DateTime PLDATE = DateTime.Parse(dr["PLDATE"].ToString());
                            if (PLDATE > VALIDDATE)
                            {
                                dr["PLDATE"] = dr["PLDATE"];
                            }
                            else
                            {
                                dr["PLDATE"] = DBNull.Value;
                            }

                            DateTime EDATE = DateTime.Parse(dr["EDATE"].ToString());
                            if (EDATE > VALIDDATE)
                            {
                                dr["EDATE"] = dr["EDATE"];
                            }
                            else
                            {
                                dr["EDATE"] = DBNull.Value;
                            }

                            DateTime TDATE = DateTime.Parse(dr["TDATE"].ToString());
                            if (TDATE > VALIDDATE)
                            {
                                dr["TDATE"] = dr["TDATE"];
                            }
                            else
                            {
                                dr["TDATE"] = DBNull.Value;
                            }

                            dr["BR"] = brCode;
                        }

                        //String delete = "DELETE FROM dbo.IFIRE_" + brCode + "";
                        String delete = "DELETE FROM [dbo].[MCCI] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtMCCILedgerList = splitTableM(dtMCCILedger, 1);

                        Parallel.ForEach(dtMCCILedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.LI_BEN_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[MCCI]";
                                sqlbc.ColumnMappings.Add("ACTIVE", "ACTIVE");
                                sqlbc.ColumnMappings.Add("CTPL", "CTPL");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PLNO", "PLNO");
                                sqlbc.ColumnMappings.Add("INVOICE", "INVOICE");
                                sqlbc.ColumnMappings.Add("PLDATE", "PLDATE");
                                sqlbc.ColumnMappings.Add("EDATE", "EDATE");
                                sqlbc.ColumnMappings.Add("TDATE", "TDATE");
                                sqlbc.ColumnMappings.Add("MOP", "MOP");
                                sqlbc.ColumnMappings.Add("REFNO", "REFNO");
                                sqlbc.ColumnMappings.Add("PLATENO", "PLATENO");
                                sqlbc.ColumnMappings.Add("TOA", "TOA");
                                sqlbc.ColumnMappings.Add("COD", "COD");
                                sqlbc.ColumnMappings.Add("CTHEFT", "CTHEFT");
                                sqlbc.ColumnMappings.Add("CBI", "CBI");
                                sqlbc.ColumnMappings.Add("CPD", "CPD");
                                sqlbc.ColumnMappings.Add("CAON", "CAON");
                                sqlbc.ColumnMappings.Add("CNPERSON", "CNPERSON");
                                sqlbc.ColumnMappings.Add("CADD", "CADD");
                                sqlbc.ColumnMappings.Add("CMR", "CMR");
                                sqlbc.ColumnMappings.Add("CABE", "CABE");
                                sqlbc.ColumnMappings.Add("CAIRCON", "CAIRCON");
                                sqlbc.ColumnMappings.Add("CSTEREO", "CSTEREO");
                                sqlbc.ColumnMappings.Add("CMAGW", "CMAGW");
                                sqlbc.ColumnMappings.Add("CLOD", "CLOD");
                                sqlbc.ColumnMappings.Add("CLBI", "CLBI");
                                sqlbc.ColumnMappings.Add("CLPD", "CLPD");
                                sqlbc.ColumnMappings.Add("CLAON", "CLAON");
                                sqlbc.ColumnMappings.Add("CLADD", "CLADD");
                                sqlbc.ColumnMappings.Add("CLTPRE", "CLTPRE");
                                sqlbc.ColumnMappings.Add("DOCSTAMP", "DOCSTAMP");
                                sqlbc.ColumnMappings.Add("VAT", "VAT");
                                sqlbc.ColumnMappings.Add("CLLGT", "CLLGT");
                                sqlbc.ColumnMappings.Add("CLDTECH", "CLDTECH");
                                sqlbc.ColumnMappings.Add("CLPFEE", "CLPFEE");
                                sqlbc.ColumnMappings.Add("GPREM", "GPREM");
                                sqlbc.ColumnMappings.Add("MGMFEE", "MGMFEE");
                                sqlbc.ColumnMappings.Add("NPREM", "NPREM");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MCCI DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMCCILedgerList.Clear();
                        dtMCCILedger.Rows.Clear();
                        dtMCCILedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING MCCI DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING MCCI File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping MCCI File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing My LabCard Registration Files...";
            labelProgress.Update();

            progressBar2.Value = 24;
            progressBar2.Refresh();
            progressBar2.Update();

            #region MLC Registration
            path = mlcLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC, CARDNO ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtMLCLedger = getDBFRecord(path, sql);

                    if (dtMLCLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtMLCLedger.Rows)
                        {
                            dr["CARDNO"] = dr["CARDNO"].ToString().Trim();
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["IBMNO"] = dr["IBMNO"].ToString().Trim();
                            dr["ORNO"] = dr["ORNO"].ToString().Trim();

                            dr["TCODE"] = dr["TCODE"].ToString().Trim();
                            dr["UCODE"] = dr["UCODE"].ToString().Trim();

                            dr["BR"] = brCode;
                        }

                        //String delete = "DELETE FROM dbo.IFIRE_" + brCode + "";
                        String delete = "DELETE FROM [dbo].[MLC] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtMLCLedgerList = splitTableM(dtMLCLedger, 1);

                        Parallel.ForEach(dtMLCLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.LI_BEN_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[MLC]";
                                sqlbc.ColumnMappings.Add("CARDNO", "CARDNO");
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("PREMIUM", "PREMIUM");
                                sqlbc.ColumnMappings.Add("NETPREM", "NETPREM");
                                sqlbc.ColumnMappings.Add("MGMTFEE", "MGMTFEE");
                                sqlbc.ColumnMappings.Add("IBMNO", "IBMNO");
                                sqlbc.ColumnMappings.Add("ORNO", "ORNO");
                                sqlbc.ColumnMappings.Add("RELDAT", "RELDAT");
                                sqlbc.ColumnMappings.Add("EXPDAT", "EXPDAT");
                                sqlbc.ColumnMappings.Add("TCODE", "TCODE");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING MLC DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtMLCLedgerList.Clear();
                        dtMLCLedger.Rows.Clear();
                        dtMLCLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING MLC DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING MLC File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping MLC File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion

            labelProgress.Text = "Syncing List of Vehicle to Register Files...";
            labelProgress.Update();

            progressBar2.Value = 25;
            progressBar2.Refresh();
            progressBar2.Update();

            #region Vehicle to Register
            path = vhclLedgerPath;
            tableName = Path.GetFileNameWithoutExtension(path);
            sql = "SELECT *, '' as BR FROM " + tableName + " WHERE TRIM(SCNO) != '' ORDER BY SCNO ASC";

            core2.OpenConnectionNoErrorMessage();
            if (File.Exists(path))
            {
                try
                {
                    dtVHCLLedger = getDBFRecord(path, sql);

                    if (dtVHCLLedger.Rows.Count > 0)
                    {
                        foreach (DataRow dr in dtVHCLLedger.Rows)
                        {
                            dr["SCNO"] = dr["SCNO"].ToString().Trim();
                            dr["MAKER"] = dr["MAKER"].ToString().TrimEnd();
                            dr["DESCP"] = dr["DESCP"].ToString().TrimEnd();
                            dr["YMODEL"] = dr["YMODEL"].ToString().TrimEnd();
                            dr["ENGINENO"] = dr["ENGINENO"].ToString().TrimEnd();
                            dr["PLATENO"] = dr["PLATENO"].ToString().TrimEnd();
                            dr["COLOR"] = dr["COLOR"].ToString().TrimEnd();
                            dr["BODYTYPE"] = dr["BODYTYPE"].ToString().TrimEnd();

                            dr["UCODE"] = dr["UCODE"].ToString().Trim();

                            dr["BR"] = brCode;
                        }

                        //String delete = "DELETE FROM dbo.IFIRE_" + brCode + "";
                        String delete = "DELETE FROM [dbo].[VHCL] WHERE BR = '" + brCode + "'";

                        SqlParameter[] _params = new SqlParameter[]{

                        };

                        int exe = core2.ExecuteNonQuery_IUD_PARAMS(delete, _params);

                        List<DataTable> dtVHCLLedgerList = splitTableM(dtVHCLLedger, 1);

                        Parallel.ForEach(dtVHCLLedgerList, tables =>
                        {
                            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
                            using (SqlBulkCopy sqlbc = new SqlBulkCopy(core.con))
                            {
                                sqlbc.BulkCopyTimeout = 120;
                                //sqlbc.DestinationTableName = "dbo.LI_BEN_" + brCode;
                                sqlbc.DestinationTableName = "[dbo].[VHCL]";
                                sqlbc.ColumnMappings.Add("SCNO", "SCNO");
                                sqlbc.ColumnMappings.Add("MAKER", "MAKER");
                                sqlbc.ColumnMappings.Add("DESCP", "DESCP");
                                sqlbc.ColumnMappings.Add("YMODEL", "YMODEL");
                                sqlbc.ColumnMappings.Add("ENGINENO", "ENGINENO");
                                sqlbc.ColumnMappings.Add("CHASSIS", "CHASSIS");
                                sqlbc.ColumnMappings.Add("PLATENO", "PLATENO");
                                sqlbc.ColumnMappings.Add("COLOR", "COLOR");
                                sqlbc.ColumnMappings.Add("BODYTYPE", "BODYTYPE");
                                sqlbc.ColumnMappings.Add("USAGE", "USAGE");
                                sqlbc.ColumnMappings.Add("PDATE", "PDATE");
                                sqlbc.ColumnMappings.Add("LDATE", "LDATE");
                                sqlbc.ColumnMappings.Add("UCODE", "UCODE");

                                sqlbc.ColumnMappings.Add("BR", "BR");

                                try
                                {
                                    core.OpenConnectionNoErrorMessage();
                                    sqlbc.WriteToServer(tables);
                                    sqlbc.Close();
                                    core.CloseConnection();
                                    core.Dispose();
                                }
                                catch (Exception e)
                                {
                                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                                    "(" +
                                        "brCode, " +
                                        "module, " +
                                        "errorMessage, " +
                                        "createdOn " +
                                    ") " +
                                    "VALUES " +
                                    "(" +
                                        "@brCode, " +
                                        "@module, " +
                                        "@errorMessage, " +
                                        "GETDATE() " +
                                    ") ";

                                    //SqlParameter[] _params;
                                    _params = new SqlParameter[]{
                                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                                        core2.createParameter("SYNCING VHCL DBF ", SqlDbType.VarChar,"@module"),
                                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                                    };

                                    exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                                    errorCounter++;
                                }
                            }
                        });

                        dtVHCLLedgerList.Clear();
                        dtVHCLLedger.Rows.Clear();
                        dtVHCLLedger.Dispose();
                    }
                }
                catch (Exception e)
                {
                    String insertSYNCErrorLog = "INSERT INTO dbo.SYNC_ERROR " +
                    "(" +
                        "brCode, " +
                        "module, " +
                        "errorMessage, " +
                        "createdOn " +
                    ") " +
                    "VALUES " +
                    "(" +
                        "@brCode, " +
                        "@module, " +
                        "@errorMessage, " +
                        "GETDATE() " +
                    ") ";

                    SqlParameter[] _params;
                    _params = new SqlParameter[]{
                        core2.createParameter(brCode, SqlDbType.VarChar,"@brCode"),
                        core2.createParameter("READING VHCL DBF", SqlDbType.VarChar,"@module"),
                        core2.createParameter(e.Message.ToString(), SqlDbType.VarChar,"@errorMessage"),
                    };

                    int exe = core2.ExecuteNonQuery_IUD_PARAMS(insertSYNCErrorLog, _params);
                    errorCounter++;

                    labelProgress.Text = "Error in READING VHCL File " + e.Message.ToString();
                    labelProgress.Update();
                }
            }
            else
            {
                labelProgress.Text = "Skipping VHCL File not Found";
                labelProgress.Update();
            }
            core2.CloseConnection();
            #endregion
            //core2.CloseConnection();
            core2.Dispose();

            watch.Stop();

            labelProgress.Text = "";
            labelProgress.Update();

            if (errorCounter > 0)
            {
                return errorCounter + " ERRORS";
            }

            return status;
        }

        /// <summary>
        /// Extracts the content from a .zip file inside an specific folder.
        /// </summary>
        public String ExtractZipContent(string brCode, string FileZipPath, string password, string OutputFolder)
        {
            String status = "Completed";
            ZipFile file = null;
            try
            {
                FileStream fs = File.OpenRead(FileZipPath);
                file = new ZipFile(fs);

                //labelProgress.Text = "Your about to unzip file with size: " + fs.Length + " (" + file.Count.ToString() + " Files)";
                labelProgress.Text = "Extracting file : ";
                labelProgress.Refresh();
                labelProgress.Update();

                progressBar1.Maximum = Convert.ToInt32(file.Count);
                progressBar1.Value = Convert.ToInt32(0);
                progressBar1.Refresh();
                progressBar1.Update();

                if (!String.IsNullOrEmpty(password))
                {
                    // AES encrypted entries are handled automatically
                    file.Password = password;
                }

                int currentFileExtracting = 1;
                foreach (ZipEntry zipEntry in file)
                {
                    if (!zipEntry.IsFile)
                    {
                        // Ignore directories
                        continue;
                    }

                    String entryFileName = zipEntry.Name;

                    String vDataBR = "VDATA" + brCode;
                    List<String> listOfForExtraction = new List<String>();
                    // LIST OF FILE TO EXTRACT
                    if (checkBox5.Checked == true)
                    {
                        listOfForExtraction.Add(vDataBR + "/MEMBER/MEMMF" + brCode + ".DBF");
                        //  listOfForExtraction.Add(vDataBR + "/MEMBER/MEMHIS" + brCode + ".DBF");
                        // listOfForExtraction.Add(vDataBR + "/MEMBER/MEMHIS" + brCode + ".FPT");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/MEMBI" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/MEMBI" + brCode + ".FPT");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/MEMKN" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/MEMDEL" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/MEMBP" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/IDSTAB" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/ADDRS" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/PHONE" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/CMPLNK" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/INFOD" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/MEMBER/MEMBI2" + brCode + ".DBF");
                    } 
                    else
                    {
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/MEMMF" + brCode + ".DBF");
                        ////  listOfForExtraction.Add(vDataBR + "/MEMBER/MEMHIS" + brCode + ".DBF");
                        //// listOfForExtraction.Add(vDataBR + "/MEMBER/MEMHIS" + brCode + ".FPT");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/MEMBI" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/MEMBI" + brCode + ".FPT");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/MEMKN" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/MEMDEL" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/MEMBP" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/IDSTAB" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/ADDRS" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/PHONE" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/CMPLNK" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/INFOD" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/MEMBER/MEMBI2" + brCode + ".DBF");
                    }
                    if (checkBox6.Checked == true)
                    {
                        listOfForExtraction.Add(vDataBR + "/LOANS/LR1" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/LOANS/LL1" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/LOANS/BFREG" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/LOANS/BFLED" + brCode + ".DBF");
                    }
                    else 
                    {
                        //listOfForExtraction.Add(vDataBR + "/LOANS/LR1" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/LOANS/LL1" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/LOANS/BFREG" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/LOANS/BFLED" + brCode + ".DBF");
                    }

                    if (checkBox7.Checked == true)
                    {
                        listOfForExtraction.Add(vDataBR + "/SD/SL1" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SD/BFDLED" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SD/CAREG" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SD/CALED" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SD/PRL1" + brCode + ".DBF");
                    }
                    else
                    {
                        //listOfForExtraction.Add(vDataBR + "/SD/SL1" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SD/BFDLED" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SD/CAREG" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SD/CALED" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SD/PRL1" + brCode + ".DBF");
                    }
                    if (checkBox8.Checked == true)
                    {
                        listOfForExtraction.Add(vDataBR + "/SCC/RLED" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SCC/TSRC" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SCC/TSLC" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SCC/TSLOGC" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SCC/TSRP" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SCC/TSLP" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SCC/TSLOGP" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SCC/S8L1" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SCC/S9L1" + brCode + ".DBF");
                    }
                    else
                    {
                        //listOfForExtraction.Add(vDataBR + "/SCC/RLED" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SCC/TSRC" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SCC/TSLC" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SCC/TSLOGC" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SCC/TSRP" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SCC/TSLP" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SCC/TSLOGP" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SCC/S8L1" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SCC/S9L1" + brCode + ".DBF");
                    }
                    if (checkBox9.Checked == true)
                    {
                        listOfForExtraction.Add(vDataBR + "/SSD/SDR1" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SSD/SDL1" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SSD/SDHR1" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/SSD/SDHL1" + brCode + ".DBF");
                    }
                    else
                    {
                        //listOfForExtraction.Add(vDataBR + "/SSD/SDR1" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SSD/SDL1" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SSD/SDHR1" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/SSD/SDHL1" + brCode + ".DBF");
                    }

                    if (checkBox10.Checked == true)
                    {
                        listOfForExtraction.Add(vDataBR + "/TD/TR1" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/TD/TL1" + brCode + ".DBF");
                    }
                    else
                    {
                        //listOfForExtraction.Add(vDataBR + "/TD/TR1" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/TD/TL1" + brCode + ".DBF");
                    }
                    if (checkBox11.Checked == true)
                    {
                        listOfForExtraction.Add(vDataBR + "/FP/PR1" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/FP/PL1" + brCode + ".DBF");
                    }
                    else
                    {
                        //listOfForExtraction.Add(vDataBR + "/FP/PR1" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/FP/PL1" + brCode + ".DBF");
                    }
                    if (checkBox12.Checked == true)
                    {
                        listOfForExtraction.Add(vDataBR + "/FPLUS/UR1" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/FPLUS/UL1" + brCode + ".DBF");
                    }
                    else
                    {
                        //
                    }
                    if (checkBox13.Checked == true)
                    {
                        listOfForExtraction.Add(vDataBR + "/EDUSECURE/ESREG" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/EDUSECURE/ESLED" + brCode + ".DBF");
                    }
                    else
                    {
                        //listOfForExtraction.Add(vDataBR + "/EDUSECURE/ESREG" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/EDUSECURE/ESLED" + brCode + ".DBF");
                    }
                    if (checkBox14.Checked == true)
                    {
                        listOfForExtraction.Add(vDataBR + "/CAC/CAC" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/CAC/HLTHCR" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/CAC/ICLAIM" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/CAC/IFIRE" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/CAC/IFIRE" + brCode + ".FPT");
                        listOfForExtraction.Add(vDataBR + "/CAC/LIBEN" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/CAC/LILED" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/CAC/LIREG" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/CAC/MCCI" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/CAC/MLC" + brCode + ".DBF");
                        listOfForExtraction.Add(vDataBR + "/CAC/VHCL" + brCode + ".DBF");
                    }
                    else
                    {
                        //listOfForExtraction.Add(vDataBR + "/CAC/CAC" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/CAC/HLTHCR" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/CAC/ICLAIM" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/CAC/IFIRE" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/CAC/IFIRE" + brCode + ".FPT");
                        //listOfForExtraction.Add(vDataBR + "/CAC/LIBEN" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/CAC/LILED" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/CAC/LIREG" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/CAC/MCCI" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/CAC/MLC" + brCode + ".DBF");
                        //listOfForExtraction.Add(vDataBR + "/CAC/VHCL" + brCode + ".DBF");
                    }
                    

                    if (listOfForExtraction.Contains(entryFileName.ToUpper()))
                    {
                        labelProgress.Text = "Extracting file: " + entryFileName;
                        labelProgress.Refresh();
                        labelProgress.Update();

                        // to remove the folder from the entry:- entryFileName = Path.GetFileName(entryFileName);
                        // Optionally match entrynames against a selection list here to skip as desired.
                        // The unpacked length is available in the zipEntry.Size property.

                        // 4K is optimum
                        byte[] buffer = new byte[4096];
                        Stream zipStream = file.GetInputStream(zipEntry);

                        // Manipulate the output filename here as desired.
                        String fullZipToPath = Path.Combine(OutputFolder, entryFileName);
                        string directoryName = Path.GetDirectoryName(fullZipToPath);

                        if (directoryName.Length > 0)
                        {
                            Directory.CreateDirectory(directoryName);
                        }
                        // Unzip file in buffered chunks. This is just as fast as unpacking to a buffer the full size
                        // of the file, but does not waste memory.
                        // The "using" will close the stream even if an exception occurs.
                        using (FileStream streamWriter = File.Create(fullZipToPath))
                        {
                            StreamUtils.Copy(zipStream, streamWriter, buffer);
                        }
                    }

                    progressBar1.Value = Convert.ToInt32(currentFileExtracting);
                    progressBar1.Refresh();
                    progressBar1.Update();

                    currentFileExtracting++;
                }
            }
            catch (ZipException ex)
            {
                status = ex.Message.ToString();
            }
            finally
            {
                if (file != null)
                {
                    file.IsStreamOwner = true; // Makes close also shut the underlying stream
                    file.Close(); // Ensure we release resources
                }
            }

            return status;
        }

        static readonly string[] SizeSuffixes =
                  { "bytes", "KB", "MB", "GB", "TB", "PB", "EB", "ZB", "YB" };

        static string SizeSuffix(Int64 value, int decimalPlaces = 1)
        {
            if (value < 0) { return "-" + SizeSuffix(-value, decimalPlaces); }

            int i = 0;
            decimal dValue = (decimal)value;
            while (Math.Round(dValue, decimalPlaces) >= 1000)
            {
                dValue /= 1024;
                i++;
            }

            return string.Format("{0:n" + decimalPlaces + "} {1}", dValue, SizeSuffixes[i]);
        }

        CheckBox HeaderCheckBox = null;
        bool isHeaderCheckBoxClicked = false;
        private void AddHeaderCheckBox()
        {
            HeaderCheckBox = new CheckBox();

            Point headerCellLocation = dtBranchList.GetCellDisplayRectangle(0, -1, true).Location;

            //Place the Header CheckBox in the Location of the Header Cell.
            HeaderCheckBox.Location = new Point(headerCellLocation.X + 18, headerCellLocation.Y + 2);
            HeaderCheckBox.Size = new Size(18, 18);

            this.dtBranchList.Controls.Add(HeaderCheckBox);
        }

        private void HeaderCheckBox_Click(CheckBox hCheckBox)
        {
            isHeaderCheckBoxClicked = true;

            foreach (DataGridViewRow row in dtBranchList.Rows)
            {
                ((DataGridViewCheckBoxCell)row.Cells[0]).Value = hCheckBox.Checked;
            }

            dtBranchList.RefreshEdit();

            isHeaderCheckBoxClicked = false;
        }

        private void HeaderCheckBox_MouseClick(object sender, MouseEventArgs e)
        {
            HeaderCheckBox_Click((CheckBox)sender);
        }

        Timer systemTimer = new Timer();
        DataTable dtBranch;

        private void Main_Load(object sender, EventArgs e)
        {
            systemTimer.Start();
            textBox4.Enabled = false;
            label1.Enabled = false;
            String path = @"D:\BranchBackupSyncing\iasmfbr.dbf";
            String tableName = Path.GetFileNameWithoutExtension(path);
            String sql = "SELECT 0 AS isCheck, BR_CODE, FULLDESCP, '' as isPrimary, '' AS isRestore, '' as isSync, '' as syncDesc, '' as remarks  FROM " + tableName + " WHERE AREA != 0 AND GBR = BR_CODE ORDER BY FULLDESCP ASC";

            dtBranch = getDBFRecord(path, sql);

            CoreSQL core = new CoreSQL("SQL_ACDIMPC");
            core.con.Open();
            for (int i = 0; i < dtBranch.Rows.Count; i++)
            {
                String brCode = dtBranch.Rows[i]["BR_CODE"].ToString().Trim();
                String brName = dtBranch.Rows[i]["FULLDESCP"].ToString().Trim();

                DataGridViewRow row = new DataGridViewRow();
                row.CreateCells(dtBranchList);

                row.Cells[0].Value = true;
                row.Cells[1].Value = brCode;
                row.Cells[2].Value = brName.ToUpper();

                SqlCommand cmd = new SqlCommand("SELECT MAX(dtSync) as dtSyncLast from [DBO].[SYNC_RECORD] where brCode = '" + brCode + "'", core.con);
                //command.Parameters.AddWithValue("@zip", "india");
                // int result = command.ExecuteNonQuery();
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        row.Cells[6].Value = reader["dtSyncLast"].ToString();
                    }
                }

                dtBranchList.Rows.Add(row);
                dtBranchList.Update();
                dtBranchList.Refresh();
            }
            core.con.Close();

            checkIfExistingInPrimary();

            AddHeaderCheckBox();
            HeaderCheckBox.MouseClick += new MouseEventHandler(HeaderCheckBox_MouseClick);

            core.con.Open();

            SqlCommand command = new SqlCommand("SELECT MAX(dtSync) as dtSyncLast from [DBO].[SYNC_RECORD]", core.con);
            //command.Parameters.AddWithValue("@zip", "india");
            // int result = command.ExecuteNonQuery();
            using (SqlDataReader reader = command.ExecuteReader())
            {
                if (reader.Read())
                {
                    labelLastSync.Text = reader["dtSyncLast"].ToString();
                }
            }

            core.con.Close();
        }

        private void dtBranchList_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            DataGridViewCheckBoxCell ch1 = new DataGridViewCheckBoxCell();
            ch1 = (DataGridViewCheckBoxCell)dtBranchList.Rows[dtBranchList.CurrentRow.Index].Cells[0];

            if (ch1.Value == null)
                ch1.Value = false;
            switch (ch1.Value.ToString())
            {
                case "True":
                    ch1.Value = false;
                    break;
                case "False":
                    ch1.Value = true;
                    break;
            }
        }

        private void btnStart_Click(object sender, EventArgs e)
        {
            //btnStart.Enabled = false;

            Cursor.Current = Cursors.WaitCursor;
            var watch = System.Diagnostics.Stopwatch.StartNew();

            toProcessRestoration();

            watch.Stop();
            long milliseconds2 = watch.ElapsedMilliseconds;
            long minutes2 = (milliseconds2 / 1000) / 60;
            // formula for conversion for
            // milliseconds to seconds
            long seconds2 = (milliseconds2 / 1000) % 60;

            labelProgress2.Text = "Restoration and Syncing Complete";
            labelProgress2.Refresh();
            labelProgress.Text = "Total Execution Time: " + minutes2 + " min / s and " + seconds2 + " second / s";
            labelProgress.Refresh();

            Cursor.Current = Cursors.Default;
            //btnStart.Enabled = true;
        }

        private void monthCalendar_DateChanged(object sender, DateRangeEventArgs e)
        {
        }

        public static List<DataTable> splitTable(DataTable yourDataTableToSplit, int numberOfDatatablesYouWant)
        {
            try
            {


                return yourDataTableToSplit.AsEnumerable()
                    .GroupBy(x => x.Field<String>("SCNO"))
                    .Select(grp => grp.CopyToDataTable())
                    .ToList();
            }
            catch
            {
                List<DataRow> rows = yourDataTableToSplit.AsEnumerable().ToList();
                List<DataTable> result = new List<DataTable>();

                //yourDataTableToSplit.Rows.Clear();
                //yourDataTableToSplit.Clear();
                numberOfDatatablesYouWant = 1;
                int rowsToTake = yourDataTableToSplit.Rows.Count / numberOfDatatablesYouWant;
                while (rows.Count > 0)
                {
                    result.Add(rows.Take(rowsToTake).CopyToDataTable());
                    rows = rows.Skip(rowsToTake).ToList();
                }

                return result;
            }
        }

        public static List<DataTable> splitTableM(DataTable yourDataTableToSplit, int numberOfDatatablesYouWant)
        {
            List<DataRow> rows = yourDataTableToSplit.AsEnumerable().ToList();
            List<DataTable> result = new List<DataTable>();

            //yourDataTableToSplit.Rows.Clear();
            //yourDataTableToSplit.Clear();
            //numberOfDatatablesYouWant = 1;
            int rowsToTake = yourDataTableToSplit.Rows.Count / numberOfDatatablesYouWant;
            while (rows.Count > 0)
            {
                result.Add(rows.Take(rowsToTake).CopyToDataTable());
                rows = rows.Skip(rowsToTake).ToList();
            }

            return result;
        }

    }
}
