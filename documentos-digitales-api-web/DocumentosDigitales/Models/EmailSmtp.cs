using System;
using System.Collections.Generic;
using System.Configuration;
using System.Linq;
using System.Net.Mail;

namespace DocumentosDigitales.Models
{
    public class EmailSmtp
    {
        public Mensaje EnviaEmail(EmailType email)
        {
            Mensaje motivo = new Mensaje();
            MailMessage correo = null;
            SmtpClient smtp = null;
            List<string> collParaNoDuplicados = null;
            List<string> collCc1NoDuplicados = null;
            List<string> collCcNoDuplicados = null;
            List<string> collCcoNoDuplicados = null;
            try
            {
                correo = new MailMessage();
                if (email.NombreCorreoDe != null)
                    correo.From = new MailAddress(email.De, email.NombreCorreoDe);
                else
                    correo.From = new MailAddress(email.De);

                if (email.Para == null || email.Para.Count <= 0)
                {
                    motivo.ICONO = 0;
                    motivo.MENSAJE = "Sin destinatarios";
                    return motivo;
                }

                collParaNoDuplicados = new List<string>(email.Para.Distinct());
                if (email.Cc != null && email.Cc.Count > 0)
                    collCc1NoDuplicados = new List<string>(email.Cc.Except(collParaNoDuplicados));
                else
                    collCc1NoDuplicados = new List<string>();
                if (email.Cco != null)
                    collCcNoDuplicados = new List<string>(collCc1NoDuplicados.Except(email.Cco));
                else
                    collCcNoDuplicados = collCc1NoDuplicados;
                if (email.Cco != null)
                    collCcoNoDuplicados = new List<string>(email.Cco.Except(collParaNoDuplicados));

                foreach (string xxusu in collParaNoDuplicados)
                {
                    if (!string.IsNullOrEmpty(xxusu))
                        correo.To.Add(xxusu);
                }
                if (email.Cc != null)
                {
                    foreach (string xxusu2 in collCcNoDuplicados)
                    {
                        if (!string.IsNullOrEmpty(xxusu2))
                            correo.CC.Add(xxusu2);
                    }
                }
                if (email.Cco != null)
                {
                    foreach (string xxusu3 in collCcoNoDuplicados)
                    {
                        if (!string.IsNullOrEmpty(xxusu3))
                            correo.Bcc.Add(xxusu3);
                    }
                }
                if (email.Adjuntos != null)
                {
                    foreach (string att in email.Adjuntos)
                    {
                        if (!string.IsNullOrEmpty(att))
                        {
                            String ruta = @"" + att;
                            Attachment attach = new Attachment(ruta);
                            correo.Attachments.Add(attach);
                        }
                    }
                }
                if (email.Cids != null)
                {
                    foreach (CID cid in email.Cids)
                    {
                        String ruta = @"" + cid.pathImg;
                        Attachment attach = new Attachment(ruta);
                        attach.ContentId = cid.contentID;
                        correo.Attachments.Add(attach);
                    }
                }
                if (email.AdjuntosStream != null)
                {
                    foreach (Attachment adj in email.AdjuntosStream)
                    {
                        correo.Attachments.Add(adj);
                    }
                }
                correo.Subject = email.Asunto;
                correo.Body = email.Mensaje;
                correo.IsBodyHtml = email.Html;
                correo.Priority = MailPriority.High;
                //correo.DeliveryNotificationOptions = DeliveryNotificationOptions.OnFailure;

                smtp = new SmtpClient();
                smtp.Host = ConfigurationManager.AppSettings.Get("host");
                smtp.EnableSsl = false;
                smtp.UseDefaultCredentials = false;
                //smtp.Credentials = new NetworkCredential(ConfigurationManager.AppSettings.Get("user"),ConfigurationManager.AppSettings.Get("password"));
                smtp.Send(correo);

                motivo.ICONO = 1;
                motivo.MENSAJE = "Correo enviado correctamente";
            }
            catch (ArgumentNullException ex)
            {
                ExceptionUtil.GrabarError(ex);
                motivo.ICONO = 0;
                motivo.MENSAJE = "No hay Mensaje";
            }
            catch (InvalidOperationException ex)
            {
                ExceptionUtil.GrabarError(ex);
                motivo.ICONO = 0;
                motivo.MENSAJE = "El MailMessage.From no tiene valor ; No hay destinatarios especificados en MailMessage.To , MailMessage.CC o MailMessage.Bcc ";
            }
            catch (SmtpFailedRecipientsException ex)
            {
                ExceptionUtil.GrabarError(ex);
                motivo.ICONO = 0;
                motivo.MENSAJE = "El mensaje no se pudo entregar a uno o más de los destinatarios";
            }
            catch (SmtpException ex)
            {
                ExceptionUtil.GrabarError(ex);
                motivo.ICONO = 0;
                motivo.MENSAJE = ex.Message;//"Error en la conexión con el servidor SMTP o Error de autenticación.";
            }
            catch (Exception ex)
            {
                motivo.ICONO = 0;
                motivo.MENSAJE = ex.Message;
                ExceptionUtil.GrabarError(ex);
            }
            finally
            {
                if (correo != null)
                    correo.Dispose();
            }

            return motivo;
        }
    }
    public class CID
    {
        public string contentID { set; get; }
        public string pathImg { set; get; }
    }
    public class EmailType
    {
        public bool Html { set; get; }
        public string NombreCorreoDe { set; get; }
        public string De { set; get; }
        public List<string> Para { set; get; }
        public List<string> Cc { set; get; }
        public List<string> Cco { set; get; }
        public string Asunto { set; get; }
        public string Mensaje { set; get; }
        public List<string> Adjuntos { set; get; }
        public List<CID> Cids { set; get; }
        public List<Attachment> AdjuntosStream { set; get; }
        public EmailType()
        {
            this.Html = true;
        }
    }
}