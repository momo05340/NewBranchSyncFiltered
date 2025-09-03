using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace BranchBackupSyncing
{
    public partial class Setting : Form
    {
        public Setting()
        {
            InitializeComponent();
            config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);
        }

        Configuration config;

        public SqlConnection con;
        public void sqlConnection(String constr)
        {
            con = new SqlConnection(constr);
        }
        public bool isConnection
        {
            get
            {
                if (con.State == System.Data.ConnectionState.Closed)
                    con.Open();
                return true;
            }
        }
        
        private void Configuration_Load(object sender, EventArgs e)
        {

            string connectionString = getConnectiongString("SQL_ACDIMPC");
            string[] conStrings = connectionString.Split(';');

            textBox1.Text = conStrings[0].Replace("Data Source=", "");
            //txtPort.Text = conStrings[1].Replace("port=", "");
            textBox3.Text = conStrings[1].Replace("Initial Catalog=", "");
            textBox4.Text = conStrings[2].Replace("User Id=", "");
            textBox5.Text = conStrings[3].Replace("password=", "");
            
        }
        public string getConnectiongString(String key)
        {
            return config.ConnectionStrings.ConnectionStrings[key].ConnectionString;
        }
        public string getAppSettingString(String key)
        {
            return config.AppSettings.Settings[key].Value;
        }
        public void saveConnectiongString(String key, String value)
        {
            config.ConnectionStrings.ConnectionStrings[key].ConnectionString = value;
            //config.ConnectionStrings.ConnectionStrings[key].ProviderName = "";
            config.Save(ConfigurationSaveMode.Modified);
        }

        public void saveAppSettingString(String key, String value)
        {
            config.AppSettings.Settings[key].Value = value;
            //config.ConnectionStrings.ConnectionStrings[key].ProviderName = "";
            config.Save(ConfigurationSaveMode.Modified);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            string connectionString = string.Format("Data Source={0};Initial Catalog={1};User Id={2};password={3};", textBox1.Text, textBox3.Text, textBox4.Text, textBox5.Text);
            try
            {
                sqlConnection(connectionString);
                if (isConnection)
                {
                    MessageBox.Show("Test connection succeeded.", "Message", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    con.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            string connectionString = string.Format("Data Source={0};Initial Catalog={1};User Id={2};password={3};", textBox1.Text, textBox3.Text, textBox4.Text, textBox5.Text);
            try
            {
                sqlConnection(connectionString);
                if (isConnection)
                {
                    saveConnectiongString("SQL_ACDIMPC", connectionString);
                    MessageBox.Show("Your connection string has been successfully saved.", "Message", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    con.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {

            }
        }
    }
}
