using Oracle.ManagedDataAccess.Client;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class OracleHelper
    {
        public static bool Autenticar(string p_tns, string p_usuario, string p_clave)
        {
            OracleConnection oracleConnection = null;
            try
            {
                oracleConnection = new OracleConnection(string.Concat(new string[]
				{
					"Data Source=",
					p_tns,
					";User ID=",
					p_usuario,
					";Password=",
					p_clave,
					";Pooling=False"
				}));
                oracleConnection.Open();
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (oracleConnection != null)
                {
                    oracleConnection.Close();
                    oracleConnection.Dispose();
                    oracleConnection = null;
                }
            }
            return true;
        }

        public static OracleTransaction BeginTransaction(string connectionString, out OracleConnection con)
        {
            con = new OracleConnection(connectionString);
            OracleTransaction result = null;
            try
            {
                con.Open();
                result = con.BeginTransaction();
            }
            catch (Exception ex)
            {
                throw ex;
            }
            return result;
        }

        public static DataSet ExecuteDataSet(string connectionString, CommandType commandType, string spName, string[,] dataTableNames, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(connectionString))
            {
                throw new ArgumentNullException("connectionString");
            }
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            OracleConnection oracleConnection = new OracleConnection(connectionString);
            DataSet dataSet;
            try
            {
                OracleDataAdapter oracleDataAdapter = new OracleDataAdapter(spName, oracleConnection);
                oracleDataAdapter.SelectCommand.CommandType = commandType;
                if (commandParameters != null)
                {
                    for (int i = 0; i < commandParameters.Length; i++)
                    {
                        oracleDataAdapter.SelectCommand.Parameters.Add(commandParameters[i]);
                    }
                }
                for (int j = 0; j < dataTableNames.GetLength(0); j++)
                {
                    oracleDataAdapter.TableMappings.Add(dataTableNames[j, 0], dataTableNames[j, 1]);
                }
                dataSet = new DataSet();
                oracleDataAdapter.Fill(dataSet);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            return dataSet;
        }
        public static DataSet ExecuteDataSet(OracleConnection oracleConnection, string spName, OracleParameter[] commandParameters)
        {
            DataSet dataSet;
            try
            {
                OracleDataAdapter oracleDataAdapter = new OracleDataAdapter(spName, oracleConnection);
                oracleDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;
                if (commandParameters != null)
                {
                    for (int i = 0; i < commandParameters.Length; i++)
                    {
                        oracleDataAdapter.SelectCommand.Parameters.Add(commandParameters[i]);
                    }
                }
                dataSet = new DataSet();
                oracleDataAdapter.Fill(dataSet);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            return dataSet;
        }

        public static DataSet ExecuteDataSet(string connectionString, string spName, string[,] dataTableNames, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(connectionString))
            {
                throw new ArgumentNullException("connectionString");
            }
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteDataSet(connectionString, CommandType.StoredProcedure, spName, dataTableNames, commandParameters);
        }

        public static DataTable ExecuteDataTable(string connectionString, CommandType commandType, string spName, string dataTableName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(connectionString))
            {
                throw new ArgumentNullException("connectionString");
            }
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            OracleConnection oracleConnection = new OracleConnection(connectionString);
            DataTable dataTable;
            try
            {
                OracleDataAdapter oracleDataAdapter = new OracleDataAdapter(spName, oracleConnection);
                oracleDataAdapter.SelectCommand.CommandType = commandType;
                if (commandParameters != null)
                {
                    for (int i = 0; i < commandParameters.Length; i++)
                    {
                        oracleDataAdapter.SelectCommand.Parameters.Add(commandParameters[i]);
                    }
                }
                dataTable = new DataTable(dataTableName);
                oracleDataAdapter.Fill(dataTable);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            return dataTable;
        }

        public static DataTable ExecuteDataTable(string connectionString, string spName, string dataTableName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(connectionString))
            {
                throw new ArgumentNullException("connectionString");
            }
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteDataTable(connectionString, CommandType.StoredProcedure, spName, dataTableName, commandParameters);
        }

        public static int ExecuteNonQuery(OracleConnection con, CommandType commandType, string commandText, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(commandText))
            {
                throw new ArgumentNullException("commandText");
            }
            int result = 0;
            using (OracleCommand oracleCommand = new OracleCommand(commandText, con))
            {
                try
                {
                    oracleCommand.CommandType = commandType;
                    if (commandParameters != null)
                    {
                        for (int i = 0; i < commandParameters.Length; i++)
                        {
                            oracleCommand.Parameters.Add(commandParameters[i]);
                        }
                    }
                    result = oracleCommand.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    throw ex;
                }
            }
            return result;
        }

        public static int ExecuteNonQuery(OracleConnection con, string spName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteNonQuery(con, CommandType.StoredProcedure, spName, commandParameters);
        }

        public static int ExecuteNonQuery(OracleTransaction transaction, CommandType commandType, string commandText, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(commandText))
            {
                throw new ArgumentNullException("commandText");
            }
            if (transaction == null)
            {
                throw new Exception("La transacción fue anulada o comprometida, provea una transacción abierta.");
            }
            int result = 0;
            using (OracleCommand oracleCommand = new OracleCommand(commandText, transaction.Connection))
            {
                try
                {
                    oracleCommand.Connection = transaction.Connection;
                    oracleCommand.CommandType = commandType;
                    if (commandParameters != null)
                    {
                        for (int i = 0; i < commandParameters.Length; i++)
                        {
                            oracleCommand.Parameters.Add(commandParameters[i]);
                        }
                    }
                    result = oracleCommand.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    throw ex;
                }
            }
            return result;
        }

        public static int ExecuteNonQuery(OracleTransaction transaction, string spName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteNonQuery(transaction, CommandType.StoredProcedure, spName, commandParameters);
        }

        public static int ExecuteNonQuery(string connectionString, CommandType commandType, string commandText, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(connectionString))
            {
                throw new ArgumentNullException("connectionString");
            }
            if (string.IsNullOrEmpty(commandText))
            {
                throw new ArgumentNullException("commandText");
            }
            int result = 0;
            using (OracleConnection oracleConnection = new OracleConnection(connectionString))
            {
                OracleCommand oracleCommand = new OracleCommand(commandText, oracleConnection);
                try
                {
                    oracleCommand.CommandType = commandType;
                    if (commandParameters != null)
                    {
                        for (int i = 0; i < commandParameters.Length; i++)
                        {
                            oracleCommand.Parameters.Add(commandParameters[i]);
                        }
                    }
                    oracleConnection.Open();
                    result = oracleCommand.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    throw ex;
                }
                finally
                {
                    if (oracleConnection != null)
                    {
                        if (oracleConnection.State != ConnectionState.Closed)
                        {
                            oracleConnection.Close();
                        }
                        oracleConnection.Dispose();
                    }
                }
            }
            return result;
        }

        public static int ExecuteNonQuery(string connectionString, string spName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteNonQuery(connectionString, CommandType.StoredProcedure, spName, commandParameters);
        }

        public static OracleDataReader ExecuteReader(OracleConnection connection, CommandType commandType, string commandText, OracleParameter[] commandParameters)
        {
            if (connection == null)
            {
                throw new ArgumentNullException("connection");
            }
            if (string.IsNullOrEmpty(commandText))
            {
                throw new ArgumentNullException("commandText");
            }
            OracleDataReader result;
            using (OracleCommand oracleCommand = new OracleCommand(commandText, connection))
            {
                try
                {
                    oracleCommand.CommandType = commandType;
                    if (commandParameters != null)
                    {
                        for (int i = 0; i < commandParameters.Length; i++)
                        {
                            oracleCommand.Parameters.Add(commandParameters[i]);
                        }
                    }
                    result = oracleCommand.ExecuteReader();
                }
                catch (Exception ex)
                {
                    throw ex;
                }
            }
            return result;
        }

        public static OracleDataReader ExecuteReader(OracleConnection connection, string spName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteReader(connection, CommandType.StoredProcedure, spName, commandParameters);
        }

        public static OracleDataReader ExecuteReader(OracleTransaction transaction, CommandType commandType, string commandText, OracleParameter[] commandParameters)
        {
            if (transaction == null)
            {
                throw new Exception("La transacción fue anulada o comprometida, provea una transacción abierta.");
            }
            if (string.IsNullOrEmpty(commandText))
            {
                throw new ArgumentNullException("commandText");
            }
            OracleDataReader result;
            using (OracleCommand oracleCommand = new OracleCommand(commandText, transaction.Connection))
            {
                try
                {
                    oracleCommand.Connection = transaction.Connection;
                    oracleCommand.CommandType = commandType;
                    if (commandParameters != null)
                    {
                        for (int i = 0; i < commandParameters.Length; i++)
                        {
                            oracleCommand.Parameters.Add(commandParameters[i]);
                        }
                    }
                    result = oracleCommand.ExecuteReader();
                }
                catch (Exception ex)
                {
                    throw ex;
                }
            }
            return result;
        }

        public static OracleDataReader ExecuteReader(OracleTransaction transaction, string spName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteReader(transaction, CommandType.StoredProcedure, spName, commandParameters);
        }

        public static OracleDataReader ExecuteReader(string connectionString, CommandType commandType, string commandText, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(connectionString))
            {
                throw new ArgumentNullException("connectionString");
            }
            if (string.IsNullOrEmpty(commandText))
            {
                throw new ArgumentNullException("commandText");
            }
            OracleDataReader result = null;
            OracleConnection oracleConnection = new OracleConnection(connectionString);
            OracleCommand oracleCommand = new OracleCommand(commandText, oracleConnection);
            try
            {
                oracleCommand.CommandType = commandType;
                if (commandParameters != null)
                {
                    for (int i = 0; i < commandParameters.Length; i++)
                    {
                        oracleCommand.Parameters.Add(commandParameters[i]);
                    }
                }
                oracleConnection.Open();
                result = oracleCommand.ExecuteReader(CommandBehavior.CloseConnection);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            return result;
        }

        public static OracleDataReader ExecuteReader(string connectionString, string spName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteReader(connectionString, CommandType.StoredProcedure, spName, commandParameters);
        }

        public static object ExecuteScalar(OracleConnection connection, CommandType commandType, string commandText, OracleParameter[] commandParameters)
        {
            if (connection == null)
            {
                throw new ArgumentNullException("connection");
            }
            if (string.IsNullOrEmpty(commandText))
            {
                throw new ArgumentNullException("commandText");
            }
            object result = null;
            using (OracleCommand oracleCommand = new OracleCommand(commandText, connection))
            {
                try
                {
                    oracleCommand.CommandType = commandType;
                    if (commandParameters != null)
                    {
                        for (int i = 0; i < commandParameters.Length; i++)
                        {
                            oracleCommand.Parameters.Add(commandParameters[i]);
                        }
                    }
                    result = oracleCommand.ExecuteScalar();
                }
                catch (Exception ex)
                {
                    throw ex;
                }
            }
            return result;
        }

        public static OracleDataReader ExecuteScalar(OracleConnection connection, string spName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteReader(connection, CommandType.StoredProcedure, spName, commandParameters);
        }

        public static object ExecuteScalar(OracleTransaction transaction, CommandType commandType, string commandText, OracleParameter[] commandParameters)
        {
            if (transaction == null)
            {
                throw new Exception("La transacción fue anulada o comprometida, provea una transacción abierta.");
            }
            if (string.IsNullOrEmpty(commandText))
            {
                throw new ArgumentNullException("commandText");
            }
            object result;
            using (OracleCommand oracleCommand = new OracleCommand(commandText, transaction.Connection))
            {
                try
                {
                    oracleCommand.Connection = transaction.Connection;
                    oracleCommand.CommandType = commandType;
                    if (commandParameters != null)
                    {
                        for (int i = 0; i < commandParameters.Length; i++)
                        {
                            oracleCommand.Parameters.Add(commandParameters[i]);
                        }
                    }
                    result = oracleCommand.ExecuteScalar();
                }
                catch (Exception ex)
                {
                    throw ex;
                }
            }
            return result;
        }

        public object ExecuteScalar(OracleTransaction transaction, string spName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteScalar(transaction, CommandType.StoredProcedure, spName, commandParameters);
        }

        public static object ExecuteScalar(string connectionString, CommandType commandType, string commandText, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(connectionString))
            {
                throw new ArgumentNullException("connectionString");
            }
            if (string.IsNullOrEmpty(commandText))
            {
                throw new ArgumentNullException("commandText");
            }
            object result;
            using (OracleConnection oracleConnection = new OracleConnection(connectionString))
            {
                OracleCommand oracleCommand = new OracleCommand(commandText, oracleConnection);
                object obj = null;
                try
                {
                    oracleCommand.CommandType = commandType;
                    if (commandParameters != null)
                    {
                        for (int i = 0; i < commandParameters.Length; i++)
                        {
                            oracleCommand.Parameters.Add(commandParameters[i]);
                        }
                    }
                    oracleConnection.Open();
                    obj = oracleCommand.ExecuteScalar();
                }
                catch (Exception ex)
                {
                    throw ex;
                }
                finally
                {
                    if (oracleConnection != null)
                    {
                        if (oracleConnection.State != ConnectionState.Closed)
                        {
                            oracleConnection.Close();
                        }
                        oracleConnection.Dispose();
                    }
                }
                result = obj;
            }
            return result;
        }

        public static object ExecuteScalar(string connectionString, string spName, OracleParameter[] commandParameters)
        {
            if (string.IsNullOrEmpty(spName))
            {
                throw new ArgumentNullException("spName");
            }
            return OracleHelper.ExecuteScalar(connectionString, CommandType.StoredProcedure, spName, commandParameters);
        }
    }
}