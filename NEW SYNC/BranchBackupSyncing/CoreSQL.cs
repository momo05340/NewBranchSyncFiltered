using System;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace BranchBackupSyncing
{
    class CoreSQL
    {
        public String constr;
        public SqlConnection con;

        public SqlCommand cmd;
        public SqlTransaction mySqlTransaction;

        public bool isOpenConnection;
        public bool isTransaction;
        public bool isFailed;
        public string errorMessage;

        #region Initiallize
        public CoreSQL(String conString)
        {
            isOpenConnection = false;
            isTransaction = false;
            isFailed = false;

            constr = ConfigurationManager.ConnectionStrings["" + conString + ""].ToString();
            con = new SqlConnection(constr);
        }
        #endregion

        #region DB ConnectionOpen 
        public void OpenConnection()
        {
            if (!isOpenConnection)
            {
                try
                {
                    con.Open();
                    cmd = con.CreateCommand();
                    cmd.Connection = con;
                    cmd.CommandTimeout = 3600;

                    isOpenConnection = true;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
        public void OpenConnectionNoErrorMessage()
        {
            if (!isOpenConnection)
            {
                try
                {
                    con.Open();
                    cmd = con.CreateCommand();
                    cmd.Connection = con;
                    cmd.CommandTimeout = 300;

                    isOpenConnection = true;
                }
                catch (Exception)
                {
                    //MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
        #endregion

        #region DB ConnectionClose
        public void CloseConnection()
        {
            if (isOpenConnection)
            {
                con.Close();
                //con.Dispose();
                isOpenConnection = false;
            }
        }
        #endregion
        #region Dispose
        public void Dispose()
        {
            con.Dispose();
        }
        #endregion

        #region Transaction
        public void TransactionStart()
        {
            if (!isTransaction)
            {
                try
                {
                    mySqlTransaction = con.BeginTransaction();
                    cmd.Transaction = mySqlTransaction;

                    isTransaction = true;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        public void TransactionCommit()
        {
            if (isTransaction && !isFailed)
            {
                try
                {
                    mySqlTransaction.Commit();

                    isTransaction = false;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        public void TransactionRollBack()
        {
            if (isTransaction)
            {
                try
                {
                    mySqlTransaction.Rollback();

                    isTransaction = false;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
        #endregion

        #region ExecuteNonQuery for Insert/Update and Delete 
        //For Insert/Update/Delete 
        public int ExecuteNonQuery_IUD(String Querys)
        {
            int result = 0;

            if (isOpenConnection)
            {
                try
                {
                    cmd.CommandText = Querys;
                    result = cmd.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    TransactionRollBack();
                    CloseConnection();

                    isFailed = true;
                }
            }
            return result;
        }

        public int ExecuteNonQuery_IUD_PARAMS(String Querys, SqlParameter[] _params)
        {
            int result = 0;
            if (isOpenConnection)
            {
                try
                {
                    isFailed = false;
                    cmd.CommandText = Querys;
                    cmd.Parameters.Clear();
                    cmd.Parameters.AddRange(_params);

                    result = cmd.ExecuteNonQuery();
                    //cmd.Dispose();
                }
                catch (Exception ex)
                {
                    //MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    errorMessage = ex.Message.ToString();
                    //TransactionRollBack();
                    //CloseConnection();

                    isFailed = true;
                }
            }

            return result;
        }

        public int ExecuteNonQuery_IUD_PARAMS_LastInsertedID(String Querys, SqlParameter[] _params)
        {
            int result = 0;
            if (isOpenConnection)
            {
                try
                {
                    cmd.CommandText = Querys;
                    cmd.Parameters.Clear();
                    cmd.Parameters.AddRange(_params);

                    //result = cmd.ExecuteNonQuery();
                    result = Convert.ToInt32(cmd.ExecuteScalar());
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    TransactionRollBack();
                    CloseConnection();

                    isFailed = true;
                }
            }

            return result;
        }

        public int sp_ExecuteNonQuery_IUD_PARAMS(String Querys, SqlParameter[] _params)
        {
            int result = 0;
            if (isOpenConnection)
            {
                try
                {
                    cmd.CommandText = Querys;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.Parameters.Clear();
                    cmd.Parameters.AddRange(_params);

                    result = cmd.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    TransactionRollBack();
                    CloseConnection();

                    isFailed = true;
                }
            }

            return result;
        }
        #endregion

        #region DataSet for select result and return as Dataset
        //for select result and return as Dataset 
        public DataSet DataSet_return(String Querys)
        {
            DataSet ds = new DataSet();
            if (isOpenConnection)
            {
                try
                {
                    cmd.CommandText = Querys;
                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    da.Fill(ds);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    TransactionRollBack();
                    CloseConnection();

                    isFailed = true;
                }
            }
            return ds;
        }

        public DataSet DataSet_return_PARAMS(String Querys, SqlParameter[] _params)
        {
            DataSet ds = new DataSet();
            if (isOpenConnection)
            {
                try
                {
                    cmd.CommandText = Querys;
                    cmd.Parameters.Clear();
                    cmd.Parameters.AddRange(_params);

                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    da.Fill(ds);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    TransactionRollBack();
                    CloseConnection();

                    isFailed = true;
                }
            }
            return ds;
        }

        public DataSet sp_DataSet_return(String Querys, SqlParameter[] _params)
        {
            DataSet ds = new DataSet();
            if (isOpenConnection)
            {
                try
                {
                    cmd.CommandText = Querys;
                    cmd.CommandType = CommandType.StoredProcedure;

                    cmd.Parameters.AddRange(_params);
                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    da.Fill(ds);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    TransactionRollBack();
                    CloseConnection();

                    isFailed = true;
                }
            }
            return ds;
        }
        #endregion

        #region DataTable for select result and return as DataTable
        //for select result and return as DataTable 
        public DataTable DataTable_return(String Querys)
        {
            DataTable dt = new DataTable();
            if (isOpenConnection)
            {
                try
                {
                    cmd.CommandText = Querys;
                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    da.Fill(dt);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    TransactionRollBack();
                    CloseConnection();

                    isFailed = true;
                }
            }
            return dt;
        }

        public DataTable DataTable_return_PARAMS(String Querys, SqlParameter[] _params)
        {
            DataTable dt = new DataTable();
            if (isOpenConnection)
            {
                try
                {
                    cmd.CommandText = Querys;
                    cmd.Parameters.Clear();
                    cmd.Parameters.AddRange(_params);

                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    da.Fill(dt);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    TransactionRollBack();
                    CloseConnection();

                    isFailed = true;
                }
            }
            return dt;
        }

        public DataTable sp_DataTable_return(String Querys, SqlParameter[] _params)
        {
            DataTable dt = new DataTable();
            if (isOpenConnection)
            {
                try
                {
                    cmd.CommandText = Querys;
                    cmd.CommandType = CommandType.StoredProcedure;

                    cmd.Parameters.AddRange(_params);
                    SqlDataAdapter da = new SqlDataAdapter(cmd);

                    da.Fill(dt);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    TransactionRollBack();
                    CloseConnection();

                    isFailed = true;
                }
            }
            return dt;
        }
        #endregion 

        #region Create Parameter
        public SqlParameter createParameter(Object _value, SqlDbType _dbType, string _paramName)
        {
            SqlParameter m = new SqlParameter();
            m.Value = _value;
            //if (_dbType != null)
            //{
                m.SqlDbType = _dbType;
            //}
            m.ParameterName = _paramName;
            return m;
        }
        #endregion

        #region Return string
        public String String_return_PARAMS(String Querys, SqlParameter[] _params)
        {
            String str = "";
            if (isOpenConnection)
            {
                try
                {
                    cmd.Parameters.Clear();
                    cmd.Parameters.AddRange(_params);
                    object obj = cmd.ExecuteScalar();
                    if (obj != null)
                        str = obj.ToString();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString(), "Message", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    TransactionRollBack();
                    CloseConnection();

                    isFailed = true;
                }
            }
            return str;
        }
        #endregion
    }
}
