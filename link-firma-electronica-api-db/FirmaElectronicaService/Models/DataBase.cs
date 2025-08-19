using AfiliacionDerramaService.Models;
using log4net;
using Newtonsoft.Json;
using Oracle.ManagedDataAccess.Client;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Linq;
using System.Web;

namespace FirmaElectronicaService.Models
{
    public class DataBase
    {

        public void SavaError(SIO_CONTROL_ERROR obj)
        {
            OracleParameter[] par = new OracleParameter[8];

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


        public DataTable obtenerToken(Token obj)
        {
            OracleParameter[] par = new OracleParameter[5];

            par[0] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.asodni == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asodni;

            par[1] = new OracleParameter("P_CODAREA", OracleDbType.Varchar2);
            if (obj.codarea == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.codarea;

            par[2] = new OracleParameter("P_CODPRODUCTO", OracleDbType.Varchar2);
            if (obj.codproducto == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.codproducto;

            par[3] = new OracleParameter("P_USER", OracleDbType.Varchar2);
            if (obj.user == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.user;

            par[4] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[4].Direction = ParameterDirection.Output;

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

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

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

        public DataTable obtenerAsociadoAPO201(Token obj)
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

        public DataTable validaToken(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_VALIDA_TOKEN, par);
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

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.asoid;
            par[2] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.credid == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.credid;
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


        public DataTable getNroPeticionesToken(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_NRO_PET_TOKEN, par);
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


        public DataTable getDatosToken(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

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


        public int grabarauditoria(Acceso_Log obj)
        {
            int salida = -1;
            OracleParameter[] par = new OracleParameter[16];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.ASOID == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.ASOID;


            par[1] = new OracleParameter("P_DNI", OracleDbType.Varchar2);
            if (obj.DNI == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.DNI;

            par[2] = new OracleParameter("P_IPPUBLICA", OracleDbType.Varchar2);
            if (obj.IP_PUBLICA == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.IP_PUBLICA;


            par[3] = new OracleParameter("P_LATITUDE", OracleDbType.Varchar2);
            if (obj.LATITUDE == null)
                par[3].Value = DBNull.Value;
            else
                par[3].Value = obj.LATITUDE;

            par[4] = new OracleParameter("P_LONGITUDE", OracleDbType.Varchar2);
            if (obj.LONGITUDE == null)
                par[4].Value = DBNull.Value;
            else
                par[4].Value = obj.LONGITUDE;

            par[5] = new OracleParameter("P_MOBILE", OracleDbType.Varchar2);
            if (obj.MOBILE == null)
                par[5].Value = DBNull.Value;
            else
                par[5].Value = obj.MOBILE;

            par[6] = new OracleParameter("P_OS", OracleDbType.Varchar2);
            if (obj.OS == null)
                par[6].Value = DBNull.Value;
            else
                par[6].Value = obj.OS;

            par[7] = new OracleParameter("P_PAGINA", OracleDbType.Varchar2);
            if (obj.PAGINA == null)
                par[7].Value = DBNull.Value;
            else
                par[7].Value = obj.PAGINA;

            par[8] = new OracleParameter("P_PHONE", OracleDbType.Varchar2);
            if (obj.PHONE == null)
                par[8].Value = DBNull.Value;
            else
                par[8].Value = obj.PHONE;

            par[9] = new OracleParameter("P_TABLET", OracleDbType.Varchar2);
            if (obj.TABLET == null)
                par[9].Value = DBNull.Value;
            else
                par[9].Value = obj.TABLET;

            par[10] = new OracleParameter("P_UA", OracleDbType.Varchar2);
            if (obj.UA == null)
                par[10].Value = DBNull.Value;
            else
                par[10].Value = obj.UA;

            par[11] = new OracleParameter("P_USERAGENT", OracleDbType.Varchar2);
            if (obj.USERAGENT == null)
                par[11].Value = DBNull.Value;
            else
                par[11].Value = obj.USERAGENT;

            par[12] = new OracleParameter("P_DISPOSITIVO", OracleDbType.Varchar2);
            if (obj.DISPOSITIVO == null)
                par[12].Value = DBNull.Value;
            else
                par[12].Value = obj.DISPOSITIVO;

            par[13] = new OracleParameter("P_APLICACION", OracleDbType.Varchar2);
            if (obj.APLICACION == null)
                par[13].Value = DBNull.Value;
            else
                par[13].Value = obj.APLICACION;

            par[14] = new OracleParameter("P_TIPOAPLICACION", OracleDbType.Varchar2);
            if (obj.TIPOAPLICACION == null)
                par[14].Value = DBNull.Value;
            else
                par[14].Value = obj.TIPOAPLICACION;

            par[15] = new OracleParameter("P_OUT", OracleDbType.Int32);
            par[15].Direction = ParameterDirection.Output;


            OracleConnection con = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_SFE_AUDITORIA, par);
                salida = int.Parse(par[15].Value.ToString());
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

        public DataTable getNroIntentos(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_INTENTOS, par);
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


        public DataTable getFirma(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_VALIDA_FIRMA, par);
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


        //Documentos
        //public int grabarIntento(Token obj)
        //{
        //    int salida = -1;
        //    OracleParameter[] par = new OracleParameter[2];

        //    par[0] = new OracleParameter("P_TOKEN", OracleDbType.Int32);
        //    if (obj.token == null)
        //        par[0].Value = DBNull.Value;
        //    else
        //        par[0].Value = obj.token;


        //    par[1] = new OracleParameter("P_OUT", OracleDbType.Int32);
        //    par[1].Direction = ParameterDirection.Output;


        //    OracleConnection con = null;
        //    try
        //    {
        //        con = new OracleConnection(conexionString);
        //        con.Open();
        //        OracleHelper.ExecuteNonQuery(con, Constantes.SP_SFE_GRABAR_INTENTO, par);
        //        salida = int.Parse(par[1].Value.ToString());
        //    }

        //    catch (Exception ex)
        //    {
        //        throw ex;
        //    }
        //    finally
        //    {
        //        if (con != null)
        //        {
        //            if (con.State != ConnectionState.Closed)
        //                con.Close();
        //            con.Dispose();
        //            con = null;
        //        }
        //    }

        //    return salida;
        //}


        public int grabarFirma(Token obj)
        {
            int salida = -1;
            OracleParameter[] par = new OracleParameter[4];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Int32);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.asoid;

            par[2] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.codproducto == null)
                par[2].Value = DBNull.Value;
            else
                par[2].Value = obj.codproducto;            
            
            par[3] = new OracleParameter("P_OUT", OracleDbType.Int32);
            par[3].Direction = ParameterDirection.Output;


            OracleConnection con = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_SFE_GRABAR_FIRMA, par);
                salida = int.Parse(par[3].Value.ToString());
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


        public DataTable getDocumentos(Token obj)
        {
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_ASOID", OracleDbType.Varchar2);
            if (obj.asoid == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.asoid;

            par[1] = new OracleParameter("P_CREDID", OracleDbType.Varchar2);
            if (obj.codproducto == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.codproducto;

            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_DOCUMENTOS, par);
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


        public DataTable getDatosTokenDet(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_TOKEN_DET, par);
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


        public DataTable getDatosTokenEstado(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_TOKEN_ESTADO, par);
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

        public DataTable getDatosCredito(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Varchar2);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_DATOS_CREDITO, par);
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


        public int grabarPuntodeControl(Token obj)
        {
            int salida = -1;
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Int32);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_OPCION", OracleDbType.Varchar2);
            if (obj.opcion == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.opcion;          

            par[2] = new OracleParameter("P_OUT", OracleDbType.Int32);
            par[2].Direction = ParameterDirection.Output;


            OracleConnection con = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_SFE_GRABAR_CONTROL, par);
                salida = int.Parse(par[2].Value.ToString());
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


        public int actualizaToken(Token obj)
        {
            int salida = -1;
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Int32);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_LPDP", OracleDbType.Varchar2);
            if (obj.lpdp == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.lpdp;

            par[2] = new OracleParameter("P_OUT", OracleDbType.Int32);
            par[2].Direction = ParameterDirection.Output;


            OracleConnection con = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_SFE_TOKEN_UPD, par);
                salida = int.Parse(par[2].Value.ToString());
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


        public int actualizaTokenFinal(Token obj)
        {
            int salida = -1;
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Int32);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;            

            par[1] = new OracleParameter("P_OUT", OracleDbType.Int32);
            par[1].Direction = ParameterDirection.Output;


            OracleConnection con = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_SFE_TOKEN_FINAL_UPD, par);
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

        public DataTable getTokenNroIntentos(Token obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Decimal);
            if (obj.token == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.token;

            par[1] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[1].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_GET_TOKEN_INTENTOS, par);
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

        public DataTable getInfReniecDocente(GetInfoReniecDocenteRequest obj)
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
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_AFI_RENIEC_CAP_SEL, par);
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

        public void grabarTokenRechazado(grabarTokenRechazadoRequest obj)
        {
            OracleParameter[] par = new OracleParameter[2];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Decimal);
            if (obj.TOKEN == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.TOKEN;

            par[1] = new OracleParameter("P_ASODNI", OracleDbType.Varchar2);
            if (obj.ASODNI == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.ASODNI;

            OracleConnection con = null;
            OracleTransaction tan = null;
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                tan = con.BeginTransaction();
                OracleHelper.ExecuteNonQuery(con, Constantes.SP_AFI_TOKEN_RECHAZO_INS, par);
                tan.Commit();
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
        }

        public byte[] getDocumentosFirmados(GetDocumentosFirmados obj)
        {
            byte[] bytearray = null;
            OracleParameter[] par = new OracleParameter[3];

            par[0] = new OracleParameter("P_TOKEN", OracleDbType.Int16);
            if (obj.TOKEN == null)
                par[0].Value = DBNull.Value;
            else
                par[0].Value = obj.TOKEN;

            par[1] = new OracleParameter("P_NOMARC", OracleDbType.Varchar2);
            if (obj.NOMARC == null)
                par[1].Value = DBNull.Value;
            else
                par[1].Value = obj.NOMARC;


            par[2] = new OracleParameter("P_CURSOR", OracleDbType.RefCursor);
            par[2].Direction = ParameterDirection.Output;

            OracleConnection con = null;
            OracleDataReader dr = null;
            DataTable dt = new DataTable();
            try
            {
                con = new OracleConnection(DataBaseConfig.dataSource(Constantes.DB_001));
                con.Open();
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_PRE_SOL_WEB_GET_DOCS, par);
                dt = new DataTable();
                dr.Read();
                if (dr["IMAGEN"] != null && dr["IMAGEN"] != DBNull.Value)
                    bytearray = (byte[])dr["IMAGEN"];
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

            return bytearray;
        }

        public DataTable getDocgesToken(getDocgesTokenRequest obj)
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
                dr = OracleHelper.ExecuteReader(con, Constantes.SP_SFE_GET_CODGES_TOKEN, par);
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
    }
}