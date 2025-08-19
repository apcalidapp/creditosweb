using FirmaElectronicaService.Models;
using Newtonsoft.Json;
using Oracle.ManagedDataAccess.Client;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Web;

namespace AfiliacionDerramaService.Models
{
    public class DataBaseConfig
    {
        public static string dataSource(string codeKey)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_CODEKEY", OracleDbType.Varchar2);
            par[0].Value = codeKey;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = null;
            WebConfig webConfig = null;
            try
            {
                string datasource = AesCrypto.Decrypt(Constantes.DB_CONEXION, Constantes.DB_KEY);
                con = new OracleConnection(datasource);
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SIO_WEB_CONFIG_SEL, par);
                dt = new DataTable();
                dt.Load(dr);
                string json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                List<WebConfig> webConfigs = JsonConvert.DeserializeObject<List<WebConfig>>(json);
                if (webConfigs != null && webConfigs.Count > 0)
                {
                    webConfig = webConfigs[0];
                }
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                }
            }
            if (webConfig != null)
            {
                return AesCrypto.Decrypt(webConfig.DATASOURCE, webConfig.KEYVALUE);
            }
            return null;
        }
    }
}