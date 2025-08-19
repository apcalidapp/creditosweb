using Newtonsoft.Json;
using Oracle.ManagedDataAccess.Client;
using Oracle.ManagedDataAccess.Types;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Web.Helpers;
using System.Web.Mvc;

namespace DocumentosDigitalesService.Models
{
    public class DataBase
    {
        // Instancia única del Singleton
        private static DataBase instance;
        // Propiedad para acceder a la instancia Singleton
        public static DataBase Instance
        {
            get
            {
                // Si la instancia aún no ha sido creada, la creamos.
                if (instance == null)
                {
                    instance = new DataBase();
                }
                return instance;
            }
        }

        // Constructor privado para evitar instancias desde fuera de la clase
        public DataBase()
        {
            
        }
        public byte[] obtenerSolDocPdf(DocRequisito obj)
        {
            byte[] bytearray = null;
            OracleParameter[] par = new OracleParameter[4];

            par[0] = new OracleParameter("ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_IDEVAL", OracleDbType.Varchar2);
            if (obj.ideval == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.ideval;

            par[2] = new OracleParameter("P_CODTIPDOC", OracleDbType.Varchar2);
            if (obj.codtipdoc == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.codtipdoc;

            par[3] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE_DOC_REQ_EVAL_PDF_SEL, par);
                if (dr.Read())
                {
                    if (dr["ARCDATA"] != null && dr["ARCDATA"] != DBNull.Value)
                    {
                        bytearray = (byte[])dr["ARCDATA"];
                    }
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
                    con = null;
                }
            }

            return bytearray;
        }
        public void SavaError(SIO_CONTROL_ERROR obj)
        {
            OracleParameter[] par = new OracleParameter[9];

            par[0] = new OracleParameter("P_CODAPLI", OracleDbType.Varchar2);
            if (obj.CODAPLI == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODAPLI;
            par[1] = new OracleParameter("P_APLISER", OracleDbType.Varchar2);
            if (obj.APLISER == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.APLISER;
            par[2] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.ASODNI == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.ASODNI;
            par[3] = new OracleParameter("P_IP", OracleDbType.Varchar2);
            if (obj.IP == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.IP;
            par[4] = new OracleParameter("P_HOSTNAME", OracleDbType.Varchar2);
            if (obj.HOSTNAME == null)
                par[4].Value = DBNull.Value;
            else
                par[4].Value = obj.HOSTNAME;
            par[5] = new OracleParameter("P_DESERR", OracleDbType.Varchar2);
            if (obj.DESERR == null)
                par[5].Value = DBNull.Value;
            else
                par[5].Value = obj.DESERR;
            par[6] = new OracleParameter("P_STACKTRACE", OracleDbType.Varchar2);
            if (obj.STACKTRACE == null)
                par[6].Value = DBNull.Value;
            else
                par[6].Value = obj.STACKTRACE;
            par[7] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
            if (obj.USUREG == null)
                par[7].Value = DBNull.Value;
            else
                par[7].Value = obj.USUREG;
            par[8] = new OracleParameter("P_IP_REMOTO", OracleDbType.Varchar2);
            if (obj.IP_REMOTO == null)
                par[8].Value = DBNull.Value;
            else
                par[8].Value = obj.IP_REMOTO;

            OracleConnection con = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_SIO_CONTROL_ERROR_INS, par);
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
                    con = null;
                }
            }
        }
        public int actualizarImagenRequisito(DocRequisito obj)
        {
            int salida = -1;
            OracleParameter[] par = new OracleParameter[28];

            par[0] = new OracleParameter("ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_IDEVAL", OracleDbType.Varchar2);
            if (obj.ideval == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.ideval;

            par[2] = new OracleParameter("P_USUARIO", OracleDbType.Varchar2);
            if (obj.usuario == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.usuario;

            par[3] = new OracleParameter("P_DOC01", OracleDbType.Varchar2);
            if (obj.coddoc01 == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.coddoc01;

            par[4] = new OracleParameter("P_PDF01", OracleDbType.Blob);
            if (obj.imgpdf01 == null)
                par[4].Value = DBNull.Value;
            else
                par[4].Value = obj.imgpdf01;

            par[5] = new OracleParameter("P_DOC02", OracleDbType.Varchar2);
            if (obj.coddoc02 == null)
                par[5].Value = DBNull.Value;
            else
                par[5].Value = obj.coddoc02;

            par[6] = new OracleParameter("P_PDF02", OracleDbType.Blob);
            if (obj.imgpdf02 == null)
                par[6].Value = DBNull.Value;
            else
                par[6].Value = obj.imgpdf02;

            par[7] = new OracleParameter("P_DOC03", OracleDbType.Varchar2);
            if (obj.coddoc03 == null)
                par[7].Value = DBNull.Value;
            else
                par[7].Value = obj.coddoc03;

            par[8] = new OracleParameter("P_PDF03", OracleDbType.Blob);
            if (obj.imgpdf03 == null)
                par[8].Value = DBNull.Value;
            else
                par[8].Value = obj.imgpdf03;

            par[9] = new OracleParameter("P_DOC04", OracleDbType.Varchar2);
            if (obj.coddoc04 == null)
                par[9].Value = DBNull.Value;
            else
                par[9].Value = obj.coddoc04;

            par[10] = new OracleParameter("P_PDF04", OracleDbType.Blob);
            if (obj.imgpdf04 == null)
                par[10].Value = DBNull.Value;
            else
                par[10].Value = obj.imgpdf04;

            par[11] = new OracleParameter("P_DOC05", OracleDbType.Varchar2);
            if (obj.coddoc05 == null)
                par[11].Value = DBNull.Value;
            else
                par[11].Value = obj.coddoc05;

            par[12] = new OracleParameter("P_PDF05", OracleDbType.Blob);
            if (obj.imgpdf05 == null)
                par[12].Value = DBNull.Value;
            else
                par[12].Value = obj.imgpdf05;

            par[13] = new OracleParameter("P_DOC06", OracleDbType.Varchar2);
            if (obj.coddoc06 == null)
                par[13].Value = DBNull.Value;
            else
                par[13].Value = obj.coddoc06;

            par[14] = new OracleParameter("P_PDF06", OracleDbType.Blob);
            if (obj.imgpdf06 == null)
                par[14].Value = DBNull.Value;
            else
                par[14].Value = obj.imgpdf06;

            par[15] = new OracleParameter("P_DOC07", OracleDbType.Varchar2);
            if (obj.coddoc07 == null)
                par[15].Value = DBNull.Value;
            else
                par[15].Value = obj.coddoc07;

            par[16] = new OracleParameter("P_PDF07", OracleDbType.Blob);
            if (obj.imgpdf07 == null)
                par[16].Value = DBNull.Value;
            else
                par[16].Value = obj.imgpdf07;


            par[17] = new OracleParameter("P_DOC08", OracleDbType.Varchar2);
            if (obj.coddoc08 == null)
                par[17].Value = DBNull.Value;
            else
                par[17].Value = obj.coddoc08;

            par[18] = new OracleParameter("P_PDF08", OracleDbType.Blob);
            if (obj.imgpdf08 == null)
                par[18].Value = DBNull.Value;
            else
                par[18].Value = obj.imgpdf08;

            par[19] = new OracleParameter("P_DOC09", OracleDbType.Varchar2);
            if (obj.coddoc09 == null)
                par[19].Value = DBNull.Value;
            else
                par[19].Value = obj.coddoc09;

            par[20] = new OracleParameter("P_PDF09", OracleDbType.Blob);
            if (obj.imgpdf09 == null)
                par[20].Value = DBNull.Value;
            else
                par[20].Value = obj.imgpdf09;


            par[21] = new OracleParameter("P_DOC10", OracleDbType.Varchar2);
            if (obj.coddoc10 == null)
                par[21].Value = DBNull.Value;
            else
                par[21].Value = obj.coddoc10;

            par[22] = new OracleParameter("P_PDF10", OracleDbType.Blob);
            if (obj.imgpdf10 == null)
                par[22].Value = DBNull.Value;
            else
                par[22].Value = obj.imgpdf10;

            par[23] = new OracleParameter("P_DOC11", OracleDbType.Varchar2);
            if (obj.coddoc11 == null)
                par[23].Value = DBNull.Value;
            else
                par[23].Value = obj.coddoc11;

            par[24] = new OracleParameter("P_PDF11", OracleDbType.Blob);
            if (obj.imgpdf11 == null)
                par[24].Value = DBNull.Value;
            else
                par[24].Value = obj.imgpdf11;

            par[25] = new OracleParameter("P_DOC12", OracleDbType.Varchar2);
            if (obj.coddoc12 == null)
                par[25].Value = DBNull.Value;
            else
                par[25].Value = obj.coddoc12;

            par[26] = new OracleParameter("P_PDF12", OracleDbType.Blob);
            if (obj.imgpdf12 == null)
                par[26].Value = DBNull.Value;
            else
                par[26].Value = obj.imgpdf12;

            par[27] = new OracleParameter("P_OUT", OracleDbType.Int32);
            par[27].Direction = ParameterDirection.Output;


            OracleConnection con = null;
            OracleTransaction tan = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                tan = con.BeginTransaction();
                OracleHelper.ExecuteNonQuery(tan, Constantes.SP_CRE_DOC_REQ_EVAL_INS, par);
                tan.Commit();
                tan.Dispose();
                salida = int.Parse(par[27].Value.ToString());
            }
            catch (Exception ex)
            {
                if (tan != null)
                    tan.Rollback();
                throw ex;
            }
            finally
            {
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return salida;
        }
        /// <summary>
        /// Listar los documentos del crédito
        /// {
        ///   "ASOID":"0000001415",
        ///   "CREDID":"012002240002446"
        /// }
        /// </summary>
        /// <param name="obj">RequestAsoidCredid</param>
        /// <returns>Cadena de texto en formato application/json</returns>
        public string obtenerImagenes(RequestAsoidCredid obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOID;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.CREDID == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.CREDID;         

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            string json = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE_SOL_WEB_SEL_IMG, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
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
                    con = null;
                }
            }

            return json;
        }
        /// <summary>
        /// Obtener archivo por tipo de documento del crédito
        /// {
        ///   "ASOID":"0000001415",
        ///   "CREDID":"012002240002446",
        ///   "CODTIPDOC":"07"
        /// }
        /// </summary>
        /// <param name="obj">RequestTipoDocCredito</param>
        /// <returns>FileContentResult</returns>
        public byte[] ObtenerArchivoPorDocumento(RequestTipoDocCredito obj)
        {
            byte[] bytearray = null;
            OracleParameter[] par = new OracleParameter[4];

            par[0] = new OracleParameter("ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOID;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.CREDID == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.CREDID;

            par[2] = new OracleParameter("P_CODTIPDOC", OracleDbType.Varchar2);
            if (obj.CODTIPDOC == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.CODTIPDOC;

            par[3] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE301_DOCUMENTO_SEL_BLOB, par);
                if (dr.Read())
                {
                    if (dr["ARCDATA"] != null && dr["ARCDATA"] != DBNull.Value)
                    {
                        bytearray = (byte[])dr["ARCDATA"];
                    }
                            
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
                    con = null;
                }
            }

            return bytearray;
        }
        public string mensaje_tasa_promocional(RequestCredito obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.credid == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.credid;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE301_TASA_PROM, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }
        /// <summary>
        /// Obtener el crédito
        /// {
        ///   "ASOID":"0000001415",
        ///   "CREDID":"012002240002446
        /// }
        /// </summary>
        /// <param name="obj">RequestAsoidCredid</param>
        /// <returns>Cadena de texto en formato application/json</returns>
        public string obtenercredito(RequestAsoidCredid obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOID;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.CREDID == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.CREDID;


            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE301_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }
        /// <summary>
        /// Obtener cronograma del crédito
        /// </summary>
        /// <param name="obj">RequestCredito</param>
        /// <returns>String</returns>
        public string obtenercronograma(RequestCredito obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.credid == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.credid;


            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE302_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }
        /// <summary>
        /// Obtener solicitud de crédito
        /// </summary>
        /// <param name="obj">RequestCredito</param>
        /// <returns>String</returns>
        public string obtenersolicitud(RequestCredito obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.credid == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.credid;


            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SOLICITUD_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }

        public string obtenerpagosabono(RequestCredito obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_NROOPE", OracleDbType.Varchar2);
            if (obj.nronabo == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.nronabo;


            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE310_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }

        public string obtenerasociado(RequestAsociado obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.asodni == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asodni;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_APO201_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }

        public string cuotasencobranza(RequestCredito obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE302_SEL_14, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }
        public string obtener_cre_par_gen_sis()
        {
            OracleParameter[] par = new OracleParameter[1];
            par[0] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[0].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string result = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE_PAR_GEN_SIS_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                result = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }
            return result;
        }
        public string guardarIntento(RequestAsoidCredid obj)
        {
            OracleParameter[] par = new OracleParameter[3];
            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOID;
            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.CREDID == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.CREDID;
            par[2] = new OracleParameter("P_NROINTENTOFACIAL", OracleDbType.Decimal);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            int codigo = -1;
            ResponseIntento resp = new ResponseIntento();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_CRE301_NROINTENTO_INS, par);
                codigo = int.Parse(par[2].Value.ToString());
                resp.NROINTENTO = codigo;
            }
            catch (Exception ex)
            {
                codigo = -1;
                throw ex;
            }
            finally
            {
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return JsonConvert.SerializeObject(resp, Formatting.Indented);
        }
        public decimal procesardocumentodigital(CRE301_DOCUMENTO obj, List<CRE301_DOCUMENTO> list )
        {
            OracleParameter[] par = new OracleParameter[8];
            par[0] = new OracleParameter("P_OPCION", OracleDbType.Decimal);
            if (obj.OPCION == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.OPCION;
            par[1] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.ASOID;
            par[2] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.CREDID == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.CREDID;
            par[3] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
            if (obj.USUREG == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.USUREG;
            par[4] = new OracleParameter("P_CODBIOFACIAL", OracleDbType.Decimal);
            if (obj.CODBIOFACIAL == null)
                par[4].Value = DBNull.Value;
            else
                par[4].Value = obj.CODBIOFACIAL;
            par[5] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.TOKEN == null)
                par[5].Value = DBNull.Value;
            else
                par[5].Value = obj.TOKEN;
            par[6] = new OracleParameter("P_RECOGERDOC", OracleDbType.Varchar2);
            if (obj.RECOGERDOC == null)
                par[6].Value = DBNull.Value;
            else
                par[6].Value = obj.RECOGERDOC;
            par[7] = new OracleParameter("P_CODRESP", OracleDbType.Decimal);
            par[7].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleTransaction tan = null;
            decimal codigo = -1;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                tan = con.BeginTransaction();
                OracleHelper.ExecuteNonQuery(tan, Constantes.SP_CRE301_DOCUMENTO_SIS_UPD, par);
                OracleDecimal oracleCodigo =(OracleDecimal) par[7].Value;
                bool q = false;
                if (!oracleCodigo.IsNull)
                {
                    codigo = oracleCodigo.Value;
                    if (codigo > 0)
                    {
                        if (list != null && list.Count > 0)
                        {
                            for (int i = 0; i < list.Count; i++)
                            {
                                CRE301_DOCUMENTO a = list[i];
                                par = new OracleParameter[7];
                                par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
                                if (a.ASOID == null)
                                    par[0].Value = DBNull.Value;
                                else
                                    par[0].Value = a.ASOID;

                                par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
                                if (a.CREDID == null)
                                    par[1].Value = DBNull.Value;
                                else
                                    par[1].Value = a.CREDID;

                                par[2] = new OracleParameter("P_NOMARC", OracleDbType.Varchar2);
                                if (a.NOMBREFILE == null)
                                    par[2].Value = DBNull.Value;
                                else
                                    par[2].Value = a.NOMBREFILE;
                                par[3] = new OracleParameter("P_CODTIPDOC", OracleDbType.Varchar2);
                                if (a.TIPODOC == null)
                                    par[3].Value = DBNull.Value;
                                else
                                    par[3].Value = a.TIPODOC;
                                par[4] = new OracleParameter("P_ARCDATA", OracleDbType.Blob);
                                if (a.BYTES == null)
                                    par[4].Value = DBNull.Value;
                                else
                                    par[4].Value = a.BYTES;
                                par[5] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
                                if (a.USUREG == null)
                                    par[5].Value = DBNull.Value;
                                else
                                    par[5].Value = a.USUREG;
                                par[6] = new OracleParameter("P_CODDOC", OracleDbType.Decimal);
                                par[6].Direction = ParameterDirection.Output;

                                OracleHelper.ExecuteNonQuery(tan, Constantes.SP_CRE301_DOCUMENTO_SIS_INS, par);
                                OracleDecimal oracleDecimal = (OracleDecimal)par[6].Value;
                                if (oracleDecimal.IsNull || !oracleDecimal.IsNull && oracleDecimal.Value <= 0)
                                {
                                    codigo = -1;
                                    q = false;
                                    break;
                                }
                                else
                                {
                                    codigo = 1;
                                    q = true;
                                }
                            }
                        }                        
                    }
                }
                if (q)
                {
                    tan.Commit();
                    tan.Dispose();
                }
                else
                {
                    if (tan != null)
                        tan.Rollback();
                }
            }
            catch (Exception ex)
            {
                codigo = -1;
                if (tan != null)
                    tan.Rollback();
                throw ex;
            }
            finally
            {
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return codigo;
        }

        public int actualizardocumentodigital(List<CRE301_DOCUMENTO> list)
        {
            OracleConnection con = null;
            OracleTransaction tan = null;
            int codigo = -1;
            bool q = true;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                tan = con.BeginTransaction();
                if (list != null && list.Count > 0)
                {
                    for (int i = 0; i < list.Count; i++)
                    {
                        CRE301_DOCUMENTO a = list[i];
                        OracleParameter[] par = new OracleParameter[7];
                        par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
                        if (a.ASOID == null)
                            par[0].Value = DBNull.Value;
                        else
                            par[0].Value = a.ASOID;

                        par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
                        if (a.CREDID == null)
                            par[1].Value = DBNull.Value;
                        else
                            par[1].Value = a.CREDID;

                        par[2] = new OracleParameter("P_NOMARC", OracleDbType.Varchar2);
                        if (a.NOMBREFILE == null)
                            par[2].Value = DBNull.Value;
                        else
                            par[2].Value = a.NOMBREFILE;
                        par[3] = new OracleParameter("P_CODTIPDOC", OracleDbType.Varchar2);
                        if (a.TIPODOC == null)
                            par[3].Value = DBNull.Value;
                        else
                            par[3].Value = a.TIPODOC;
                        par[4] = new OracleParameter("P_ARCDATA", OracleDbType.Blob);
                        if (a.BYTES == null)
                            par[4].Value = DBNull.Value;
                        else
                            par[4].Value = a.BYTES;
                        par[5] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
                        if (a.USUREG == null)
                            par[5].Value = DBNull.Value;
                        else
                            par[5].Value = a.USUREG;
                        par[6] = new OracleParameter("P_CODDOC", OracleDbType.Decimal);
                        par[6].Direction = ParameterDirection.Output;

                        OracleHelper.ExecuteNonQuery(tan, Constantes.SP_CRE301_DOCUMENTO_SIS_REM, par);
                        codigo = int.Parse(par[6].Value.ToString());
                        if (codigo <= 0)
                        {
                            q = false;
                            break;
                        }
                        else
                        {
                            q = true;
                        }
                    }
                }
                if (q)
                {
                    tan.Commit();
                    tan.Dispose();
                }
                else
                {
                    if (tan != null)
                        tan.Rollback();
                }
            }
            catch (Exception ex)
            {
                codigo = -1;
                if (tan != null)
                    tan.Rollback();
                throw ex;
            }
            finally
            {
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return codigo;
        }


        public DataTable obtenerToken(Token obj)
        {
            OracleParameter[] par = new OracleParameter[8];

            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.ASODNI == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASODNI;

            par[1] = new OracleParameter("P_CODAREA", OracleDbType.Varchar2);
            if (obj.CODAREA == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.CODAREA;

            par[2] = new OracleParameter("P_CODPRODUCTO", OracleDbType.Varchar2);
            if (obj.CODPRODUCTO == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.CODPRODUCTO;

            par[3] = new OracleParameter("P_USER", OracleDbType.Varchar2);
            if (obj.USER == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.USER;

            par[4] = new OracleParameter("P_CELULAR", OracleDbType.Varchar2);
            if (obj.CELULAR == null)
                par[4].Value = DBNull.Value;
            else
                par[4].Value = obj.CELULAR;

            par[5] = new OracleParameter("P_CORREO", OracleDbType.Varchar2);
            if (obj.CORREO == null)
                par[5].Value = DBNull.Value;
            else
                par[5].Value = obj.CORREO;

            par[6] = new OracleParameter("P_CANAL", OracleDbType.Varchar2);
            if (obj.CANAL == null)
                par[6].Value = DBNull.Value;
            else
                par[6].Value = obj.CANAL;

            par[7] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[7].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_TOKEN, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }

            return dt;
        }

        public DataTable obtenerUrlServicio(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Decimal);
            if (obj.TOKEN == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.TOKEN;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_URLSERVICE, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }

            return dt;
        }


        public DataTable obtenerAsociado(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.ASODNI == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASODNI;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_ASOCIADO, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }

            return dt;
        }
        public int procesardocumentodigitalPrevision(PRESOLWEB obj, List<PRESOLWEBDOC> list)
        {
            OracleParameter[] par = new OracleParameter[21];
            par[0] = new OracleParameter("P_DNI", OracleDbType.Varchar2);
            if (obj.asodni == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asodni;

            par[1] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.token;

            par[2] = new OracleParameter("P_NOMBRES", OracleDbType.Varchar2);
            if (obj.nombres == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.nombres;

            par[3] = new OracleParameter("P_APELLIDOS", OracleDbType.Varchar2);
            if (obj.apellidos == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.apellidos;

            par[4] = new OracleParameter("P_CELULAR", OracleDbType.Varchar2);
            if (obj.celular == null)
                par[4].Value = DBNull.Value;
            else
                par[4].Value = obj.celular;

            par[5] = new OracleParameter("P_CORREO", OracleDbType.Varchar2);
            if (obj.correo == null)
                par[5].Value = DBNull.Value;
            else
                par[5].Value = obj.correo;

            par[6] = new OracleParameter("P_FECEMIDOC", OracleDbType.Varchar2);
            if (obj.fecemidoc == null)
                par[6].Value = DBNull.Value;
            else
                par[6].Value = obj.fecemidoc;

            par[7] = new OracleParameter("P_FECEXPDOC", OracleDbType.Varchar2);
            if (obj.fecexpdoc == null)
                par[7].Value = DBNull.Value;
            else
                par[7].Value = obj.fecexpdoc;

            par[8] = new OracleParameter("P_FLGNOCADUCA", OracleDbType.Varchar2);
            if (obj.flgnocaduca == null)
                par[8].Value = DBNull.Value;
            else
                par[8].Value = obj.flgnocaduca;

            par[9] = new OracleParameter("P_FLGVALIDORENIEC", OracleDbType.Varchar2);
            if (obj.flgvalidoreniec == null)
                par[9].Value = DBNull.Value;
            else
                par[9].Value = obj.flgvalidoreniec;

            par[10] = new OracleParameter("P_PROCESOFINAL", OracleDbType.Varchar2);
            if (obj.procesofinal == null)
                par[10].Value = DBNull.Value;
            else
                par[10].Value = obj.procesofinal;

            par[11] = new OracleParameter("P_USUARIO", OracleDbType.Varchar2);
            if (obj.usuario == null)
                par[11].Value = DBNull.Value;
            else
                par[11].Value = obj.usuario;

            par[12] = new OracleParameter("P_CODBIOFACIAL", OracleDbType.Varchar2);
            if (obj.codbiofacial == null)
                par[12].Value = DBNull.Value;
            else
                par[12].Value = obj.codbiofacial;

            par[13] = new OracleParameter("P_ORIGEN", OracleDbType.Varchar2);
            if (obj.origen == null)
                par[13].Value = DBNull.Value;
            else
                par[13].Value = obj.origen;

            par[14] = new OracleParameter("P_SFE_TOKEN", OracleDbType.Decimal);
            if (ObjectUtil.GetStringOrNull(obj.sfe_token) == null )
                par[14].Value = DBNull.Value;
            else
                par[14].Value = obj.sfe_token;           

            par[15] = new OracleParameter("P_CODAUDIO", OracleDbType.Decimal);
            if (ObjectUtil.GetStringOrNull(obj.codaudio) == null)
                par[15].Value = DBNull.Value;
            else
                par[15].Value = obj.codaudio;

            par[16] = new OracleParameter("P_CANAL", OracleDbType.Decimal);
            if (obj.canal == null)
                par[16].Value = DBNull.Value;
            else
                par[16].Value = obj.canal;

            par[17] = new OracleParameter("P_LATITUDE", OracleDbType.Varchar2);
            if (obj.latitude == null)
                par[17].Value = DBNull.Value;
            else
                par[17].Value = obj.latitude;

            par[18] = new OracleParameter("P_LONGITUDE", OracleDbType.Varchar2);
            if (obj.longitude == null)
                par[18].Value = DBNull.Value;
            else
                par[18].Value = obj.longitude;

            par[19] = new OracleParameter("P_LPDP", OracleDbType.Varchar2);
            if (obj.lpdp == null)
                par[19].Value = DBNull.Value;
            else
                par[19].Value = obj.lpdp;

            par[20] = new OracleParameter("P_OUT", OracleDbType.Decimal);
            par[20].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleTransaction tan = null;
            int codsol = -1;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                tan = con.BeginTransaction();
                OracleHelper.ExecuteNonQuery(tan, Constantes.SP_PRE_SOL_WEB_INS, par);
                codsol = int.Parse(par[20].Value.ToString());
                bool q = false;
                if (codsol > 0)
                {
                    if (list != null && list.Count > 0)
                    {
                        for (int i = 0; i < list.Count; i++)
                        {
                            PRESOLWEBDOC a = list[i];
                            par = new OracleParameter[6];

                            par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
                            par[0].Value = codsol;


                            par[1] = new OracleParameter("P_NOMARC", OracleDbType.Varchar2);
                            if (a.nomarc == null)
                                par[1].Value = DBNull.Value;
                            else
                                par[1].Value = a.nomarc;

                            par[2] = new OracleParameter("P_CODTIPDOC", OracleDbType.Varchar2);
                            if (a.codtipdoc == null)
                                par[2].Value = DBNull.Value;
                            else
                                par[2].Value = a.codtipdoc;

                            par[3] = new OracleParameter("P_ARCDATA", OracleDbType.Blob);
                            if (a.arcdata == null)
                                par[3].Value = DBNull.Value;
                            else
                                par[3].Value = a.arcdata;

                            par[4] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
                            if (a.usuario == null)
                                par[4].Value = DBNull.Value;
                            else
                                par[4].Value = a.usuario;

                            par[5] = new OracleParameter("P_CODDOC", OracleDbType.Decimal);
                            par[5].Direction = ParameterDirection.Output;

                            OracleHelper.ExecuteNonQuery(tan, Constantes.SP_PRE_SOL_WEB_DOC_INS, par);
                            int coddoc = int.Parse(par[5].Value.ToString());
                            if (coddoc <= 0)
                            {
                                q = false;
                                break;
                            }
                            else
                            {
                                q = true;
                            }
                        }
                    }
                }
                if (q)
                {
                    tan.Commit();
                    tan.Dispose();
                }
                else
                {
                    codsol = -1;
                    if (tan != null)
                        tan.Rollback();
                }
            }
            catch (Exception ex)
            {
                codsol = -1;
                if (tan != null)
                    tan.Rollback();
                throw ex;
            }
            finally
            {
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return codsol;
        }       

        public DataTable getDatosToken(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Decimal);

            if (obj.TOKEN == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.TOKEN;


            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_DATOSTOKEN, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }

            return dt;
        }
        public string guardarTokenBioIntento(TokenResponse t)
        {
            OracleParameter[] par = new OracleParameter[2];
            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Decimal);

            if (t.TOKEN == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = t.TOKEN;

            par[1] = new OracleParameter("P_NROINTENTOBIO", OracleDbType.Decimal);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            int codigo = -1;
            ResponseIntento resp = new ResponseIntento();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_TOKEN_BIONROINTENTO_UPD, par);
                codigo = int.Parse(par[1].Value.ToString());
                resp.NROINTENTO = codigo;
            }
            catch (Exception ex)
            {
                codigo = -1;
                throw ex;
            }
            finally
            {
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return JsonConvert.SerializeObject(resp, Formatting.Indented);
        }
        public string listarDocumentosCreditosImpresion(CRE301_IMPRIME_DOC obj)
        {
            OracleParameter[] par = new OracleParameter[4];

            par[0] = new OracleParameter("P_ASOTIPID", OracleDbType.Varchar2);
            if (obj.ASOTIPID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOTIPID;

            par[1] = new OracleParameter("P_REGPENID", OracleDbType.Varchar2);
            if (obj.REGPENID == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.REGPENID;

            par[2] = new OracleParameter("P_PRESENCIAL", OracleDbType.Varchar2);
            if (obj.PRESENCIAL == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.PRESENCIAL;

            par[3] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE301_IMPRIME_DOC_SEL, par);
                dt = new DataTable();
                dt.Load(dr);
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

            return JsonConvert.SerializeObject(dt, Formatting.Indented);
        }
        public string obtenerestadocuenta(RequestCredito obj)
        {
            OracleParameter[] par = new OracleParameter[4];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.credid == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.credid;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            par[3] = new OracleParameter("P_CURSOR2", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            DataSet ds = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                ds = OracleHelper.ExecuteDataSet(con, Constantes.SP_CRE301_ESTADO_CUENTA, par);
                if (ds != null && ds.Tables.Count > 0)
                {
                    ds.Tables[0].TableName = "CABECERA";
                    ds.Tables[1].TableName = "DETALLE";
                }
                json = JsonConvert.SerializeObject(ds, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }

        public string obtenerCompraDeuda(RequestCompraDeuda obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOID;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.CREDID == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.CREDID;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_COMPRA_DEUDA_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }
        public int UpdateSustentoCompraDeuda(string CODCOMDEUDET, string USUREG, byte[] byteArray)
        {
            OracleParameter[] par = new OracleParameter[3];
            par[0] = new OracleParameter("P_CODCOMDEUDET", OracleDbType.Decimal);
            if (CODCOMDEUDET == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = CODCOMDEUDET;

            par[1] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
            if (USUREG == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = USUREG;

            par[2] = new OracleParameter("P_DATAARCH", OracleDbType.Blob);
            if (byteArray == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = byteArray;

            OracleConnection con = null;
            int codigo = -1;
            ResponseIntento resp = new ResponseIntento();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_SIO_COMPRA_DEUDA_DET_ARCH, par);
                codigo = 1;
            }
            catch (Exception ex)
            {
                codigo = -1;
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

            return codigo;
        }
        public byte[] ObtenerSustentoCompraDeuda(SIO_COMPRA_DEUDA_DET obj)
        {
            byte[] bytearray = null;
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_CODCOMDEUDET", OracleDbType.Decimal);
            if (obj.CODCOMDEUDET == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODCOMDEUDET;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SIO_COMPRA_DEUDA_SEL_BLOB, par);
                if (dr.Read())
                {
                    if (dr["DATAARCH"] != null && dr["DATAARCH"] != DBNull.Value)
                    {
                        bytearray = (byte[])dr["DATAARCH"];
                    }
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
                    con = null;
                }
            }

            return bytearray;
        }
        public decimal ActualizarSolicitudBeneficio(SIO_SOLICITUD_BENEFICIO_CAB obj, List<SIO_SOLICITUD_BENEFICIO_ADJ> adjuntos)
        {
            OracleParameter[] par = new OracleParameter[8];
            par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
            if (obj.CODSOL == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODSOL;
            par[1] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
            if (obj.USUREG == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.USUREG;
            par[2] = new OracleParameter("P_FIRMADOC", OracleDbType.Varchar2);
            if (obj.FIRMADOC == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.FIRMADOC;
            par[3] = new OracleParameter("P_CODBIOFACIAL", OracleDbType.Decimal);
            if (obj.CODBIOFACIAL == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.CODBIOFACIAL;

            par[4] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.TOKEN == null)
                par[4].Value = DBNull.Value;
            else
                par[4].Value = obj.TOKEN;

            par[5] = new OracleParameter("P_AUTDATOS", OracleDbType.Varchar2);
            if (obj.AUTDATOS == null)
                par[5].Value = DBNull.Value;
            else
                par[5].Value = obj.AUTDATOS;

            par[6] = new OracleParameter("P_FLG_OBS", OracleDbType.Varchar2);
            if (obj.FLG_OBS == null)
                par[6].Value = DBNull.Value;
            else
                par[6].Value = obj.FLG_OBS;

            par[7] = new OracleParameter("P_RESPUE", OracleDbType.Decimal);
            par[7].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleTransaction tan = null;
            decimal codigo = -1;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                tan = con.BeginTransaction();
                OracleHelper.ExecuteNonQuery(tan, Constantes.SP_SIO_SOL_BENEF_CAB_BIO_UPD, par);
                OracleDecimal oracleNumber = (OracleDecimal)par[7].Value;
                if (!oracleNumber.IsNull)
                    codigo = oracleNumber.Value;
                if (codigo > 0 && adjuntos != null && adjuntos.Count > 0)
                {
                    foreach (SIO_SOLICITUD_BENEFICIO_ADJ adj in adjuntos)
                    {
                        par = new OracleParameter[7];
                        par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
                        par[0].Value = codigo;

                        par[1] = new OracleParameter("P_CODDOC", OracleDbType.Varchar2);
                        if (adj.CODDOC == null)
                            par[1].Value = DBNull.Value;
                        else
                            par[1].Value = adj.CODDOC;
                        par[2] = new OracleParameter("P_NOMARC", OracleDbType.Varchar2);
                        if (adj.NOMARC == null)
                            par[2].Value = DBNull.Value;
                        else
                            par[2].Value = adj.NOMARC;
                        par[3] = new OracleParameter("P_FILEBYTES", OracleDbType.Blob);
                        if (adj.FILEBYTES == null)
                            par[3].Value = DBNull.Value;
                        else
                            par[3].Value = adj.FILEBYTES;

                        par[4] = new OracleParameter("P_ESTARC", OracleDbType.Decimal);
                        if (adj.ESTARC == null)
                            par[4].Value = DBNull.Value;
                        else
                            par[4].Value = adj.ESTARC;

                        par[5] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
                        if (adj.USUREG == null)
                            par[5].Value = DBNull.Value;
                        else
                            par[5].Value = adj.USUREG;

                        par[6] = new OracleParameter("P_CODADJ", OracleDbType.Decimal);
                        par[6].Direction = ParameterDirection.Output;
                        OracleHelper.ExecuteNonQuery(tan, Constantes.SP_SIO_SOL_BENEFICIO_ADJ_INS, par);
                        OracleDecimal oracleDecimal = (OracleDecimal)par[6].Value;
                        decimal codadj = -1;
                        if (!oracleDecimal.IsNull)
                            codadj = oracleDecimal.Value;
                        if (codadj <= 0)
                        {
                            codigo = -1;
                            break;
                        }
                    }
                }
                if (codigo > 0)
                {
                    tan.Commit();
                    tan.Dispose();
                }
                else
                {
                    tan.Rollback();
                    tan.Dispose();
                }
            }
            catch (Exception ex)
            {
                codigo = -1;
                if (tan != null)
                    tan.Rollback();
                throw ex;
            }
            finally
            {
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return codigo;
        } 

        public string ObtenerSolicitudBeneficio(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
            if (obj.CODSOL == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODSOL;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SIO_SOLICITUD_BENEFICIO_GET, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }
        public string ListarArchivosSolicitud(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
            if (obj.CODSOL == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODSOL;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SIO_SOL_BENEFICIO_ADJ_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }

        public string listatipoDocumentosTramite(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
            if (obj.CODSOL == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODSOL;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SOL_DOCU_TRAMITES_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }
        public string listarTipoDocumento(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_OPCION", OracleDbType.Decimal);
            if (obj.OPCION == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.OPCION;

            par[1] = new OracleParameter("P_TIPODOC", OracleDbType.Decimal);
            if (obj.TIPODOC == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.TIPODOC;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SIO_BEN_TIPO_DOCUMENTO_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }
        public FileResultCustom ObtenerFileSolicitud(SIO_SOLICITUD_BENEFICIO_ADJ obj)
        {
            OracleParameter[] par = new OracleParameter[3];
            par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
            if (obj.CODSOL == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODSOL;

            par[1] = new OracleParameter("P_CODDOC", OracleDbType.Varchar2);
            if (obj.CODDOC == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.CODDOC;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SIO_SOL_BENEFICIO_ADJ_FILE, par);
                if (dr.Read())
                {
                    if (dr["FILEBYTES"] != null && dr["FILEBYTES"] != DBNull.Value)
                    {
                        byte[]  bytearray = (byte[])dr["FILEBYTES"];
                        FileResultCustom file = new FileResultCustom();
                        file.fileContents = (byte[])dr["FILEBYTES"];
                        file.fileName = dr["NOMARC"].ToString();
                        return file;
                    }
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
                    con = null;
                }
            }

            return null;
        }
        public string GrabarIntentoSolicitudBeneficio(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            OracleParameter[] par = new OracleParameter[3];
            par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
            if (obj.CODSOL == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODSOL;
            par[1] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
            if (obj.USUREG == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.USUREG;
            par[2] = new OracleParameter("P_RESPUE", OracleDbType.Decimal);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            ResponseIntento resp = new ResponseIntento();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_SIO_SOL_BENEFICIO_CAB_INT, par);
                OracleDecimal oracleDecimal = (OracleDecimal)par[2].Value;
                if(!oracleDecimal.IsNull)
                    resp.NROINTENTO = Convert.ToInt32(oracleDecimal.Value);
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
                    con = null;
                }
            }

            return JsonConvert.SerializeObject(resp, Formatting.Indented);
        }
        public string GrabarIntentoCartaBeneficiarios(SIO_CARTA_BEN_MOV obj)
        {
            OracleParameter[] par = new OracleParameter[3];
            par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
            if (obj.CODCARBEN == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODCARBEN;
            par[1] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
            if (obj.USUREG == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.USUREG;
            par[2] = new OracleParameter("P_RESPUE", OracleDbType.Decimal);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            ResponseIntento resp = new ResponseIntento();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_SIO_CAR_BENEFICIO_CAB_INT, par);
                OracleDecimal oracleDecimal = (OracleDecimal)par[2].Value;
                if (!oracleDecimal.IsNull)
                    resp.NROINTENTO = oracleDecimal.Value;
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
                    con = null;
                }
            }

            return JsonConvert.SerializeObject(resp, Formatting.Indented);
        }
        public DataTable get_EECC_detalle_cab(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);

            if (obj.ASODNI == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASODNI;


            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_PRE_GES_GET_EECCDET_CAB, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }

            return dt;
        }


        public DataTable get_EECC_detalle_det(EECCDetalle obj)
        {
            OracleParameter[] par = new OracleParameter[5];

            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);

            if (obj.ASODNI == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASODNI;           

            par[1] = new OracleParameter("P_ASOFRESNOM", OracleDbType.Varchar2);

            if (obj.ASOFRESNOM == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.ASOFRESNOM;

            par[2] = new OracleParameter("P_ASOFRESCESE", OracleDbType.Varchar2);

            if (obj.ASOFRESCESE == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.ASOFRESCESE;

            par[3] = new OracleParameter("P_PVSLBENNR", OracleDbType.Varchar2);

            if (obj.PVSLBENNR == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.PVSLBENNR;
            
            par[4] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[4].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_PRE_GES_GET_EECCDET_DET, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }

            return dt;
        }
        public string getCartaBenCabecera(SIO_CARTA_BEN_MOV obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_CODCARBEN", OracleDbType.Decimal);
            if (obj.CODCARBEN == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODCARBEN;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            string json = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_PRE_CARTABEN_CAB_GET, par);
                dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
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
                    con = null;
                }
            }

            return json;
        }
        public string getBeneficiarios(SIO_CARTA_BEN_MOV obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_CODCARBEN", OracleDbType.Decimal);
            if (obj.CODCARBEN == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODCARBEN;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            string json = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_PRE_CARTABEN_BENE_GET, par);
                dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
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
                    con = null;
                }
            }

            return json;
        }
        public int actSolCartaBenxFirmaElec_Regular(SIO_CARTA_BEN_MOV obj)
        {
            OracleParameter[] par = new OracleParameter[6];
            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.ASODNI == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASODNI;

            par[1] = new OracleParameter("P_CODCARBEN", OracleDbType.Decimal);
            if (obj.CODCARBEN == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.CODCARBEN;

            par[2] = new OracleParameter("P_CODBIOFACIAL", OracleDbType.Decimal);
            if (obj.CODBIOFACIAL == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.CODBIOFACIAL;

            par[3] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.TOKEN == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.TOKEN;

            par[4] = new OracleParameter("P_PROCESOFINAL", OracleDbType.Varchar2);
            if (obj.PROCESOFINAL == null)
                par[4].Value = DBNull.Value;
            else
                par[4].Value = obj.PROCESOFINAL;

            par[5] = new OracleParameter("P_OUT", OracleDbType.Decimal);
            par[5].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleTransaction tan = null;
            int codigo = -2;
            int codigoData = -2;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                tan = con.BeginTransaction();
                OracleHelper.ExecuteNonQuery(tan, Constantes.SP_PRE_CARTABEN_WEB_UPD, par);
                codigo = Int32.Parse(par[5].Value.ToString());
                if (obj.ARCHIVOS != null && obj.ARCHIVOS.Count > 0 && codigo > 0)
                {
                    foreach (ArchivoEntity arc in obj.ARCHIVOS)
                    {
                        OracleParameter[] parData = new OracleParameter[4];
                        parData[0] = new OracleParameter("P_CODCARBEN", OracleDbType.Decimal);
                            parData[0].Value = codigo;

                        parData[1] = new OracleParameter("P_ARCHIVO", OracleDbType.Blob);
                        if (arc.FILE == null)
                            parData[1].Value = DBNull.Value;
                        else
                            parData[1].Value = arc.FILE;

                        parData[2] = new OracleParameter("P_TIPODOC", OracleDbType.Varchar2);
                        if (arc.TIPODOC == null)
                            parData[2].Value = DBNull.Value;
                        else
                            parData[2].Value = arc.TIPODOC;

                        parData[3] = new OracleParameter("P_OUT", OracleDbType.Decimal);
                        parData[3].Direction = ParameterDirection.Output;

                        OracleHelper.ExecuteNonQuery(tan, Constantes.SP_PRE_CARTABEN_ARCH_INS, parData);
                        codigoData = Int32.Parse(parData[3].Value.ToString());
                    }
                }

                tan.Commit();
                tan.Dispose();
            }
            catch (Exception ex)
            {
                codigo = -1;
                if (tan != null)
                    tan.Rollback();
                throw ex;
            }
            finally
            {
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return codigo;
        }

        public string getDatosCreditos(RequestCredito obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.asodni == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asodni;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.credid == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.credid;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            string json = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SIOP_GET_ASO_CRE, par);
                dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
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
                    con = null;
                }
            }

            return json;
        }

        public byte[] ObtenerArchivoDocuBeneficios(BeneficioRequest obj)
        {
            byte[] bytearray = null;
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
            if (obj.CODSOL == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODSOL;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SIO_SOL_BEN_SEL_BLOB, par);
                if (dr.Read())
                {
                    if (dr["ARCDATA"] != null && dr["ARCDATA"] != DBNull.Value)
                    {
                        bytearray = (byte[])dr["ARCDATA"];
                    }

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
                    con = null;
                }
            }

            return bytearray;
        }

        public byte[] ObtenerArchivoDocuTramites(BeneficioRequest obj)
        {
            byte[] bytearray = null;
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
            if (obj.CODSOL == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODSOL;

            par[1] = new OracleParameter("P_CODDOC", OracleDbType.Varchar2);
            if (obj.CODDOC == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.CODDOC;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SIO_SOL_TRA_SEL_BLOB, par);
                if (dr.Read())
                {
                    if (dr["ARCDATA"] != null && dr["ARCDATA"] != DBNull.Value)
                    {
                        bytearray = (byte[])dr["ARCDATA"];
                    }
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
                    con = null;
                }
            }

            return bytearray;
        }

        public decimal grabarDocumentosTramites(SIO_SOLICITUD_BENEFICIO_CAB obj, List<SIO_SOLICITUD_BENEFICIO_ADJ> adjuntos)
        {
            
            OracleConnection con = null;
            OracleTransaction tan = null;
            decimal codadj = -1;
            con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
            con.Open();
            tan = con.BeginTransaction();

            try
            {   
                if (obj.CODSOL > 0 && adjuntos != null && adjuntos.Count > 0)
                {
                    foreach (SIO_SOLICITUD_BENEFICIO_ADJ adj in adjuntos)
                    {
                        OracleParameter[] par = new OracleParameter[7];
                        
                        par[0] = new OracleParameter("P_CODSOL", OracleDbType.Decimal);
                        par[0].Value = obj.CODSOL;

                        par[1] = new OracleParameter("P_CODDOC", OracleDbType.Varchar2);
                        if (adj.CODDOC == null)
                            par[1].Value = DBNull.Value;
                        else
                            par[1].Value = adj.CODDOC;
                        par[2] = new OracleParameter("P_NOMARC", OracleDbType.Varchar2);
                        if (adj.NOMARC == null)
                            par[2].Value = DBNull.Value;
                        else
                            par[2].Value = adj.NOMARC;
                        par[3] = new OracleParameter("P_FILEBYTES", OracleDbType.Blob);
                        if (adj.FILEBYTES == null)
                            par[3].Value = DBNull.Value;
                        else
                            par[3].Value = adj.FILEBYTES;

                        par[4] = new OracleParameter("P_ESTARC", OracleDbType.Decimal);
                        if (adj.ESTARC == null)
                            par[4].Value = DBNull.Value;
                        else
                            par[4].Value = adj.ESTARC;

                        par[5] = new OracleParameter("P_USUREG", OracleDbType.Varchar2);
                        if (adj.USUREG == null)
                            par[5].Value = DBNull.Value;
                        else
                            par[5].Value = adj.USUREG;

                        par[6] = new OracleParameter("P_CODADJ", OracleDbType.Decimal);
                        par[6].Direction = ParameterDirection.Output;

                        OracleHelper.ExecuteNonQuery(tan, Constantes.SP_SIO_SOL_BENEFICIO_ADJ_INS, par);
                        OracleDecimal oracleDecimal = (OracleDecimal)par[6].Value;                        
                        if (!oracleDecimal.IsNull)
                            codadj = oracleDecimal.Value;
                        if (codadj <= 0)
                        {
                            codadj = -1;
                            break;
                        }
                    }
                }

                if (codadj > 0)
                {
                    tan.Commit();
                    tan.Dispose();
                }
                else
                {
                    tan.Rollback();
                    tan.Dispose();
                }
            }
            catch (Exception ex)
            {
                codadj = -1;
                if (tan != null)
                    tan.Rollback();
                throw ex;
            }
            finally
            {
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return codadj;
        }
        public string listarDocumentosCreditos(Entidad obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.credid == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.credid;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE301_DOC_SEL, par);
                dt = new DataTable();
                dt.Load(dr);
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

            return JsonConvert.SerializeObject(dt, Formatting.Indented);
        }       

        public DataTable obtenerIntentosTabla()
        {
            OracleParameter[] par = new OracleParameter[1];

            par[0] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[0].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_ASO_SOL_AFILI_SEL_INTENTOS, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }

            return dt;
        }

        public int guardarIntento(AsociadoRequest obj)
        {
            int salida = -1;
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_DNI", OracleDbType.Varchar2);
            if (obj.asodni == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asodni;


            par[1] = new OracleParameter("P_OUT", OracleDbType.Int32);
            par[1].Direction = ParameterDirection.Output;


            OracleConnection con = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_ASO_AFILI_UPD_INTENTO, par);
                salida = int.Parse(par[1].Value.ToString());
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
                    con = null;
                }
            }

            return salida;
        }

        public DataTable obtenerAsociado(AsociadoRequest obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.dni == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.dni;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_APO201_AFILIACION_SEL, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }

            return dt;
        }
        public int grabarDocumentosLeadsBio(PRE_SOL_AFILIACION obj)
        {
            int salida = -1;
            OracleParameter[] par = new OracleParameter[10];

            par[0] = new OracleParameter("P_DNI", OracleDbType.Varchar2);
            if (obj.dni == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.dni;

            par[1] = new OracleParameter("P_CADAPS_NOMBRE_PDF", OracleDbType.Varchar2);
            if (obj.cadapsnombre_pdf == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.cadapsnombre_pdf;

            par[2] = new OracleParameter("P_CADAPS_PDF", OracleDbType.Blob);
            if (obj.cadaps_pdf == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.cadaps_pdf;

            par[3] = new OracleParameter("DECLA_ASO_NOMBRE_PDF", OracleDbType.Varchar2);
            if (obj.declanombre1_pdf == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.declanombre1_pdf;

            par[4] = new OracleParameter("DECLA_ASO_PDF", OracleDbType.Blob);
            if (obj.decla1_pdf == null)
                par[4].Value = DBNull.Value;
            else
                par[4].Value = obj.decla1_pdf;

            par[5] = new OracleParameter("LPDP_NOMBRE_PDF", OracleDbType.Varchar2);
            if (obj.lpdpnombre_pdf == null)
                par[5].Value = DBNull.Value;
            else
                par[5].Value = obj.lpdpnombre_pdf;

            par[6] = new OracleParameter("LPDP_PDF", OracleDbType.Blob);
            if (obj.lpdp_pdf == null)
                par[6].Value = DBNull.Value;
            else
                par[6].Value = obj.lpdp_pdf;

            par[7] = new OracleParameter("P_CODIGO", OracleDbType.Double);
            if (obj.codigofacial == null)
                par[7].Value = DBNull.Value;
            else
                par[7].Value = obj.codigofacial;

            par[8] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[8].Value = DBNull.Value;
            else
                par[8].Value = obj.token;


            par[9] = new OracleParameter("P_OUT", OracleDbType.Int32);
            par[9].Direction = ParameterDirection.Output;


            OracleConnection con = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_ASO_SOL_AFILI_DOC_BIO_UPD, par);
                salida = int.Parse(par[9].Value.ToString());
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
                    con = null;
                }
            }

            return salida;
        }

        public string getctaindividual(RequestCuenta obj)
        {
            OracleParameter[] par = new OracleParameter[13];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;          

            par[1] = new OracleParameter("P_USUARIO", OracleDbType.Varchar2);
            if (obj.usuario == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.usuario;

            par[2] = new OracleParameter("P_ISTRIM", OracleDbType.Varchar2);
            if (obj.istrim == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.istrim;

            par[3] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            par[4] = new OracleParameter("P_CURSOR01", OracleDbType.RefCursor);
            par[4].Direction = ParameterDirection.Output;

            par[5] = new OracleParameter("P_CURSOR02", OracleDbType.RefCursor);
            par[5].Direction = ParameterDirection.Output;

            par[6] = new OracleParameter("P_CURSOR03", OracleDbType.RefCursor);
            par[6].Direction = ParameterDirection.Output;
            
            par[7] = new OracleParameter("P_CURSOR04", OracleDbType.RefCursor);
            par[7].Direction = ParameterDirection.Output;

            par[8] = new OracleParameter("P_CURSOR05", OracleDbType.RefCursor);
            par[8].Direction = ParameterDirection.Output;
            
            par[9] = new OracleParameter("P_CURSOR06", OracleDbType.RefCursor);
            par[9].Direction = ParameterDirection.Output;

            par[10] = new OracleParameter("P_CURSOR07", OracleDbType.RefCursor);
            par[10].Direction = ParameterDirection.Output;

            par[11] = new OracleParameter("P_CURSOR08", OracleDbType.RefCursor);
            par[11].Direction = ParameterDirection.Output;

            par[12] = new OracleParameter("P_CURSOR09", OracleDbType.RefCursor);
            par[12].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            DataSet ds = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                ds = OracleHelper.ExecuteDataSet(con, Constantes.SP_CRE_CTA_IND, par);
                if (ds != null && ds.Tables.Count > 0)
                {
                    ds.Tables[0].TableName = "RESULTADO";
                    ds.Tables[1].TableName = "CABECERA";
                    ds.Tables[2].TableName = "DETALLE";
                    ds.Tables[3].TableName = "RESULTOTAL";
                    ds.Tables[4].TableName = "APORTES";
                    ds.Tables[5].TableName = "NOAPORTES";
                    ds.Tables[6].TableName = "DETALLE_ACUM";
                    ds.Tables[7].TableName = "DETALLEXULTANIO";
                    ds.Tables[8].TableName = "APORTESDESPUESCESE";
                    ds.Tables[9].TableName = "APLICACIONCCI";
                }
                json = JsonConvert.SerializeObject(ds, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }

        public string getctaindividualMasivo(RequestCuenta obj)
        {
            OracleParameter[] par = new OracleParameter[6];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_PERIODO", OracleDbType.Varchar2);
            if (obj.periodo == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.periodo;           

            par[2] = new OracleParameter("P_CURSOR01", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            par[3] = new OracleParameter("P_CURSOR02", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            par[4] = new OracleParameter("P_CURSOR03", OracleDbType.RefCursor);
            par[4].Direction = ParameterDirection.Output;

            par[5] = new OracleParameter("P_CURSOR04", OracleDbType.RefCursor);
            par[5].Direction = ParameterDirection.Output;
 

            OracleDataReader dr = null;
            OracleConnection con = null;
            DataSet ds = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_015));
                con.Open();
                ds = OracleHelper.ExecuteDataSet(con, Constantes.SP_CUENTA_INDIVIDUAL_MASIVO, par);
                if (ds != null && ds.Tables.Count > 0)
                {
                    ds.Tables[0].TableName = "CABECERA";
                    ds.Tables[1].TableName = "DETALLE";
                    ds.Tables[2].TableName = "RESULTOTAL";
                    ds.Tables[3].TableName = "APORTES";

                }
                json = JsonConvert.SerializeObject(ds, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }

        public DataTable getconfiguracion()
        {
            OracleParameter[] par = new OracleParameter[1];

            par[0] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[0].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CUENTAIND_CONFIG_GET, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }

            return dt;
        }

        public String listarAgendamientoCompraDeuda(RequestAgendamiento obj)
        {
            OracleParameter[] par = new OracleParameter[3];
            String json = "";

            par[0] = new OracleParameter("P_FECAGE", OracleDbType.Varchar2);
            if (obj.fechaAgendamiento == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.fechaAgendamiento;

            par[1] = new OracleParameter("P_CURSORDAT", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            par[2] = new OracleParameter("P_CURSORAGE", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            DataSet ds = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                ds = OracleHelper.ExecuteDataSet(con, Constantes.SP_CRE_COMDEU_AGENDAMIENTO, par);

                if (ds != null && ds.Tables.Count > 0)
                {
                    ds.Tables[0].TableName = "DATA";
                    ds.Tables[1].TableName = "AGENDAMIENTOS";

                }
                json = JsonConvert.SerializeObject(ds, Formatting.Indented);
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
                    con = null;
                }
            }

            return json;
        }

        public DataTable obtenerValidacionBio(AsociadoRequest obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.asodni == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asodni;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_ASO_SOL_AFILI_VAL_BIO, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }

            return dt;
        }

        public DataTable validaDocuCre(Token obj)
        {
            OracleParameter[] par = new OracleParameter[4];
            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Decimal);
            if (obj.TOKEN == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.TOKEN;
            par[1] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.ASOID;
            par[2] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.CREDID == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.CREDID;
            par[3] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;
            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_VALIDDOCU, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }
            return dt;
        }
        public DataTable validaDocuCartaBenBioFacial(SIO_CARTA_BEN_MOV obj)
        {
            OracleParameter[] par = new OracleParameter[2];
            par[0] = new OracleParameter("P_CODCARBEN", OracleDbType.Varchar2);
            if (obj.CODCARBEN == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODCARBEN;
            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;
            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_VALID_CARTABEN, par);
                dt = new DataTable();
                dt.Load(dr);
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
                    con = null;
                }
            }
            return dt;
        }


        public string getInformeDesembolsoCab (RequestInformeDesembolso obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_CODINF", OracleDbType.Varchar2);
            if (obj.CODINF == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODINF;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            string json = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SEL_CRE_INFO_DESEM_CAB, par);
                dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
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

            return json;

        }

        public string getInformeDesembolsoDet(RequestInformeDesembolso obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_CODINF", OracleDbType.Varchar2);
            if (obj.CODINF == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODINF;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            string json = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SEL_CRE_INFO_DESEM_DET, par);
                dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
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

            return json;

        }

        public string listarAutorizacionRecojoCheques(RequestAutoRecoCheque obj)
        {
            string json = null;
            OracleParameter[] par = new OracleParameter[4];

            par[0] = new OracleParameter("P_CODINF", OracleDbType.Varchar2);
            if (obj.CODINF == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.CODINF;

            par[1] = new OracleParameter("P_CODOFICIO", OracleDbType.Varchar2);
            if (obj.CODOFICIO == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.CODOFICIO;

            par[2] = new OracleParameter("P_DATOS", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            par[3] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_006));
                con.Open();
                DataSet ds = OracleHelper.ExecuteDataSet(con, Constantes.SP_SEL_CRE_AUTO_REC_CHQ, par);
                if (ds.Tables.Count >= 2) {
                    ds.Tables[0].TableName = "DATOS";
                    ds.Tables[1].TableName = "LISTA";
                }
                json = JsonConvert.SerializeObject(ds, Formatting.Indented);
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
            return json;
        }
        
        public string obtenerEstadoLpdpxUnidad(RequestLpdp obj)
        {
            String salida;
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.ASODNI == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASODNI;

            par[1] = new OracleParameter("P_MODULO", OracleDbType.Varchar2);
            if (obj.MODULO == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.MODULO;

            par[2] = new OracleParameter("P_OUT", OracleDbType.Varchar2);
            par[2].Size = 40;
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_SIO_LPDP_GET_ESTADOXUNIDAD, par);
                salida = par[2].Value.ToString();                                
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
                    con = null;
                }
            }
            return salida;
        }
        public string obtenerReporteResumenFSC(RequestReportePrevision obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOID;

            par[1] = new OracleParameter("P_USUARIO", OracleDbType.Varchar2);
            if (obj.USUARIO == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.USUARIO;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            string json = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_PRE_REP_EXPRESFONSOL, par);
                dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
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
            return json;
        }

        public string obtenerReporteDetalleFSC(RequestReportePrevision obj)
        {
            OracleParameter[] par = new OracleParameter[5];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOID;

            par[1] = new OracleParameter("P_PVSLBENNR", OracleDbType.Varchar2);
            if (obj.PVSLBENNR == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.PVSLBENNR;

            par[2] = new OracleParameter("P_USUARIO", OracleDbType.Varchar2);
            if (obj.USUARIO == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.USUARIO;

            par[3] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            par[4] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[4].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            DataSet ds = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                ds = OracleHelper.ExecuteDataSet(con, Constantes.SP_PRE_REP_EXPDETFONSOL, par);
                if (ds != null && ds.Tables.Count > 0)
                {
                    ds.Tables[0].TableName = "CABECERA";
                    ds.Tables[1].TableName = "DETALLE";
                }
                json = JsonConvert.SerializeObject(ds, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }
            return json;
        }

        public string getCargosyAbonos(RequestReportePrevision obj)
        {
            OracleParameter[] par = new OracleParameter[8];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOID;

            par[1] = new OracleParameter("P_PVSLBENNR", OracleDbType.Varchar2);
            if (obj.PVSLBENNR == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.PVSLBENNR;

            par[2] = new OracleParameter("P_CUR_CABECERA", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            par[3] = new OracleParameter("P_CUR_CREDITOS", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            par[4] = new OracleParameter("P_CUR_FONSOL", OracleDbType.RefCursor);
            par[4].Direction = ParameterDirection.Output;

            par[5] = new OracleParameter("P_CUR_NIVAPO", OracleDbType.RefCursor);
            par[5].Direction = ParameterDirection.Output;

            par[6] = new OracleParameter("P_CUR_DEVAPO", OracleDbType.RefCursor);
            par[6].Direction = ParameterDirection.Output;

            par[7] = new OracleParameter("P_CUR_CCI", OracleDbType.RefCursor);
            par[7].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            DataSet ds = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                ds = OracleHelper.ExecuteDataSet(con, Constantes.SP_PRE_CARGOSYABONOS_SEL, par);
                if (ds != null && ds.Tables.Count > 0)
                {
                    ds.Tables[0].TableName = "CABECERA";
                    ds.Tables[1].TableName = "CREDITOS";
                    ds.Tables[2].TableName = "FONSOL";
                    ds.Tables[3].TableName = "NIVAPO";
                    ds.Tables[4].TableName = "DEVAPO";
                    ds.Tables[5].TableName = "CCI";
                }
                json = JsonConvert.SerializeObject(ds, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }

        public string getAceptacionExpediente(RequestReportePrevision obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_NRO_EXPEDIENTE", OracleDbType.Int32);
            par[0].Value = obj.PVSEXPNRO;

            par[1] = new OracleParameter("P_USUARIO", OracleDbType.Varchar2);
            par[1].Value = obj.USUARIO;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            DataSet ds = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                ds = OracleHelper.ExecuteDataSet(con, Constantes.SP_SIO_ACEPTA_EXPEDIENTE_SEL, par);
                if (ds != null && ds.Tables.Count > 0)
                {
                    ds.Tables[0].TableName = "DETALLE";
                }
                json = JsonConvert.SerializeObject(ds, Formatting.Indented);

            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }

        public string obtenerLiqCronogramaPagos(RequestReportePrevision obj)
        {

            OracleParameter[] par = new OracleParameter[5];

            par[0] = new OracleParameter("P_TIPO", OracleDbType.Varchar2);
            if (obj.TIPO == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.TIPO;

            par[1] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.ASOID;

            par[2] = new OracleParameter("P_PVSLBENNR", OracleDbType.Varchar2);
            if (obj.PVSLBENNR == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.PVSLBENNR;

            par[3] = new OracleParameter("P_USER", OracleDbType.Varchar2);
            if (obj.USUARIO == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.USUARIO;

            par[4] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[4].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SIO_CRONOGRAMA_CABECERA, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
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
                    con = null;
                }
            }

            return json;
        }

        public string obtenerLiqCronogramaDetalle(string ASOID, string CREDID)
        {
            OracleParameter[] par = new OracleParameter[4];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = ASOID;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (CREDID == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = CREDID;

            par[2] = new OracleParameter("P_CURSOR_DETALLE", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            par[3] = new OracleParameter("P_CURSOR_TOTALES", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            DataSet ds = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                ds = OracleHelper.ExecuteDataSet(con, Constantes.SP_SIO_CRONOGRAMA_DETALLE, par);
                if (ds != null && ds.Tables.Count > 0)
                {
                    ds.Tables[0].TableName = "DETALLE";
                    ds.Tables[1].TableName = "RESULTOTAL";
                }
                json = JsonConvert.SerializeObject(ds, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }
        public string obtenerLiqValidacion(RequestReportePrevision obj)
        {

            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOID;

            par[1] = new OracleParameter("P_PVSEXPNRO", OracleDbType.Varchar2);
            if (obj.PVSEXPNRO == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.PVSEXPNRO;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);

            par[2].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            string json = "[]";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_PRE_VAL_LIQUI_SEL, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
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
                    con = null;
                }
            }

            return json;
        }

        public string obtenerLiquidacion(RequestReportePrevision obj)
        {
            OracleParameter[] par = new OracleParameter[9];

            par[0] = new OracleParameter("P_PVSLBENNR", OracleDbType.Varchar2);
            if (obj.PVSLBENNR == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.PVSLBENNR;

            par[1] = new OracleParameter("P_USUARIO", OracleDbType.Varchar2);
            if (obj.USUARIO == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.USUARIO;

            par[2] = new OracleParameter("P_CURSOR_CABECERA", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            par[3] = new OracleParameter("P_CURSOR_DETALLE_BENEFICIO", OracleDbType.RefCursor);
            par[3].Direction = ParameterDirection.Output;

            par[4] = new OracleParameter("P_CURSOR_DETALLE_DEVOLUCIONES", OracleDbType.RefCursor);
            par[4].Direction = ParameterDirection.Output;

            par[5] = new OracleParameter("P_CURSOR_DETALLE_DESCUENTOS", OracleDbType.RefCursor);
            par[5].Direction = ParameterDirection.Output;

            par[6] = new OracleParameter("P_CURSOR_DETALLE_FORMA_PAGO", OracleDbType.RefCursor);
            par[6].Direction = ParameterDirection.Output;

            par[7] = new OracleParameter("P_CURSOR_DETALLE_RET_JUDICIAL", OracleDbType.RefCursor);
            par[7].Direction = ParameterDirection.Output;

            par[8] = new OracleParameter("P_CURSOR_DETALLE_OBSERVACIONES", OracleDbType.RefCursor);
            par[8].Direction = ParameterDirection.Output;

            OracleDataReader dr = null;
            OracleConnection con = null;
            DataSet ds = null;
            string json = "";
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                ds = OracleHelper.ExecuteDataSet(con, Constantes.SP_PRE_LIQUIDACION_SEL, par);
                if (ds != null && ds.Tables.Count > 0)
                {
                    ds.Tables[0].TableName = "CABECERA";
                    ds.Tables[1].TableName = "DETALLE_BENEFICIO";
                    ds.Tables[2].TableName = "DETALLE_DEVOLUCIONES";
                    ds.Tables[3].TableName = "DETALLE_DESCUENTOS";
                    ds.Tables[4].TableName = "DETALLE_FORMA_PAGO";
                    ds.Tables[5].TableName = "DETALLE_RET_JUDICIAL";
                    ds.Tables[6].TableName = "DETALLE_OBSERVACIONES";

                }
                json = JsonConvert.SerializeObject(ds, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (dr != null)
                {
                    if (!dr.IsClosed)
                        dr.Close();
                    dr.Dispose();
                    dr = null;
                }
                if (con != null)
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                    con.Dispose();
                    con = null;
                }
            }

            return json;
        }

        public string obtenerTiposDocumentosPrevision(RequestTipoDocumento obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TIPO", OracleDbType.Varchar2);
            if (obj.TIPO == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.TIPO;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            string json = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_005));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_PRE_GET_TIPO_DOCUMENTOS, par);
                DataTable dt = new DataTable();
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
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
                    con = null;
                }
            }

            return json;
        }

        public string listarCombinacionesAutoDescuento(RequestCredito obj)
        {
            string json = null;
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;            

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_006));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_CRE301_LIST_AUTDSCTO, par);
                dt.Load(dr);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
               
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
            return json;
        }
    }
}