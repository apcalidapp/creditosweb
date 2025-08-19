using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class HttpClienteCustom
    {
        public string HttpCliente(string URI, object obj, string Authorization=null, string Origin = null)
        {
            string json = "";
            using (HttpClient httpClient = new HttpClient())
            {
                if (Authorization != null)
                    httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", Authorization.Replace("Bearer ", ""));
                if (Origin != null)
                    httpClient.DefaultRequestHeaders.Add("Origin", Origin);

                using (HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress))
                {
                    requestMessage.Content = new StringContent(JsonConvert.SerializeObject(obj, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                    requestMessage.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
                    try
                    {
                        using (HttpResponseMessage responseMessage = httpClient.PostAsync(URI, requestMessage.Content).Result)
                        {
                            string message = responseMessage.ReasonPhrase;
                            if (responseMessage.IsSuccessStatusCode)
                            {
                                string AbsolutePath = responseMessage.RequestMessage.RequestUri.AbsolutePath;
                                if (AbsolutePath.ToUpper().IndexOf("NOTFOUND") != -1)
                                {
                                    throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + AbsolutePath + "), " + URI);
                                }
                                else
                                {
                                    json = responseMessage.Content.ReadAsStringAsync().Result;
                                }
                            }
                            else
                            {
                                throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + message + "), " + URI);
                            }
                        }
                    }
                    catch (ErrorResponseException ex)
                    {
                        throw ex;
                    }
                    catch (Exception ex)
                    {
                        throw new Exception(Constantes.MENSAJE_ERROR_EQUIPO_REMOTO + " " + URI);
                    }
                }
            }
            return json;
        }
        public T HttpCliente<T>(string URI, object obj, string Authorization, string Origin)
        {
            string json = "";
            using (HttpClient httpClient = new HttpClient())
            {
                if (Authorization != null)
                    httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", Authorization.Replace("Bearer ", ""));
                if (Origin != null)
                    httpClient.DefaultRequestHeaders.Add("Origin", Origin);
                using (HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress))
                {
                    requestMessage.Content = new StringContent(JsonConvert.SerializeObject(obj, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                    requestMessage.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
                    try
                    {
                        using (HttpResponseMessage responseMessage = httpClient.PostAsync(URI, requestMessage.Content).Result)
                        {
                            string message = responseMessage.ReasonPhrase;
                            if (responseMessage.IsSuccessStatusCode)
                            {
                                string AbsolutePath = responseMessage.RequestMessage.RequestUri.AbsolutePath;
                                if (AbsolutePath.ToUpper().IndexOf("NOTFOUND") != -1)
                                {
                                    throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + AbsolutePath + "), " + URI);
                                }
                                else
                                {
                                    json = responseMessage.Content.ReadAsStringAsync().Result;
                                }
                            }
                            else
                            {
                                throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + message + "), " + URI);
                            }
                        }
                    }
                    catch (ErrorResponseException ex)
                    {
                        throw ex;
                    }
                    catch (Exception ex)
                    {
                        throw new Exception(Constantes.MENSAJE_ERROR_EQUIPO_REMOTO + " " + URI);
                    }
                }
            }
            return JsonConvert.DeserializeObject<T>(json);
        }
        public async Task<MemoryStream> HttpClienteMemoryStreamTask(string URI, object obj)
        {
            using (HttpClient httpClient = new HttpClient())
            {
                using (HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress))
                {
                    requestMessage.Content = new StringContent(JsonConvert.SerializeObject(obj, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                    requestMessage.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
                    try
                    {
                        using (HttpResponseMessage responseMessage = await httpClient.PostAsync(URI, requestMessage.Content))
                        {
                            string message = responseMessage.ReasonPhrase;
                            if (responseMessage.IsSuccessStatusCode)
                            {
                                string AbsolutePath = responseMessage.RequestMessage.RequestUri.AbsolutePath;
                                if (AbsolutePath.ToUpper().IndexOf("NOTFOUND") != -1)
                                {
                                    throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + AbsolutePath + "), " + URI);
                                }
                                else
                                {
                                    using (Stream stream = await responseMessage.Content.ReadAsStreamAsync())
                                    {
                                        MemoryStream ms = new MemoryStream();
                                        stream.CopyTo(ms);
                                        return ms;
                                    }
                                }
                            }
                            else
                            {
                                throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + message + "), " + URI);
                            }
                        }
                    }
                    catch (ErrorResponseException ex)
                    {
                        throw ex;
                    }
                    catch (Exception ex)
                    {
                        throw new Exception(Constantes.MENSAJE_ERROR_EQUIPO_REMOTO + " " + URI);
                    }
                }
            }
        }
        public MemoryStream HttpClienteMemoryStream(string URI, object obj)
        {
            using (HttpClient httpClient = new HttpClient())
            {
                using (HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress))
                {
                    requestMessage.Content = new StringContent(JsonConvert.SerializeObject(obj, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                    requestMessage.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
                    try
                    {
                        using (HttpResponseMessage responseMessage = httpClient.PostAsync(URI, requestMessage.Content).Result)
                        {
                            string message = responseMessage.ReasonPhrase;
                            if (responseMessage.IsSuccessStatusCode)
                            {
                                string AbsolutePath = responseMessage.RequestMessage.RequestUri.AbsolutePath;
                                if (AbsolutePath.ToUpper().IndexOf("NOTFOUND") != -1)
                                {
                                    throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + AbsolutePath + "), " + URI);
                                }
                                else
                                {
                                    using (Stream stream = responseMessage.Content.ReadAsStreamAsync().Result)
                                    {
                                        MemoryStream ms = new MemoryStream();
                                        stream.CopyTo(ms);
                                        return ms;
                                    }
                                }
                            }
                            else
                            {
                                throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + message + "), " + URI);
                            }
                        }
                    }
                    catch (ErrorResponseException ex)
                    {
                        throw ex;
                    }
                    catch (Exception ex)
                    {
                        throw new Exception(Constantes.MENSAJE_ERROR_EQUIPO_REMOTO + " " + URI);
                    }
                }
            }
        }
        public MemoryStreamCustom HttpClienteMemoryStreamCustom(string URI, object obj, string Authorization = null, string Origin = null)
        {
            MemoryStreamCustom streamCustom = new MemoryStreamCustom();
            using (HttpClient httpClient = new HttpClient())
            {
                if (Authorization != null)
                    httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", Authorization.Replace("Bearer ", ""));
                if (Origin != null)
                    httpClient.DefaultRequestHeaders.Add("Origin", Origin);
                using (HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress))
                {
                    requestMessage.Content = new StringContent(JsonConvert.SerializeObject(obj, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                    requestMessage.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
                    try
                    {
                        using (HttpResponseMessage responseMessage = httpClient.PostAsync(URI, requestMessage.Content).Result)
                        {
                            string message = responseMessage.ReasonPhrase;
                            if (responseMessage.IsSuccessStatusCode)
                            {
                                string AbsolutePath = responseMessage.RequestMessage.RequestUri.AbsolutePath;
                                if (AbsolutePath.ToUpper().IndexOf("NOTFOUND") != -1)
                                {
                                    throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + AbsolutePath + "), " + URI);
                                }
                                else
                                {
                                    if (responseMessage.Content.Headers.ContentType != null)
                                        streamCustom.ContentType = responseMessage.Content.Headers.ContentType.MediaType;
                                    if (responseMessage.Content.Headers.ContentDisposition != null)
                                    {
                                        streamCustom.FileName = responseMessage.Content.Headers.ContentDisposition.FileName;
                                        streamCustom.Name = responseMessage.Content.Headers.ContentDisposition.Name;
                                        if (streamCustom.FileName != null)
                                        {
                                            streamCustom.FileName = streamCustom.FileName.Replace("\"","");
                                        }
                                        if (streamCustom.Name != null)
                                        {
                                            streamCustom.Name = streamCustom.Name.Replace("\"", "");
                                        }
                                    }
                                    using (Stream stream = responseMessage.Content.ReadAsStreamAsync().Result)
                                    {
                                        using (MemoryStream ms = new MemoryStream())
                                        {
                                            stream.CopyTo(ms);
                                            streamCustom.memoryStream = ms;
                                        }
                                    }
                                }
                            }
                            else
                            {
                                throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + message + "), " + URI);
                            }
                        }
                    }
                    catch (ErrorResponseException ex)
                    {
                        throw ex;
                    }
                    catch (Exception ex)
                    {
                        throw new Exception(Constantes.MENSAJE_ERROR_EQUIPO_REMOTO + " " + URI);
                    }
                }
            }
            return streamCustom;
        }
        public T HttpClienteMultipart<T>(string URI, MultipartFormDataContent multipartFormData, string Authorization, string Origin)
        {
            string json = "";
            using (HttpClient httpClient = new HttpClient())
            {
                if (Authorization != null)
                    httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", Authorization.Replace("Bearer ", ""));
                if (Origin != null)
                    httpClient.DefaultRequestHeaders.Add("Origin", Origin);

                try
                {
                    using (HttpResponseMessage responseMessage = httpClient.PostAsync(URI, multipartFormData).Result)
                    {
                        string message = responseMessage.ReasonPhrase;
                        if (responseMessage.IsSuccessStatusCode)
                        {
                            string AbsolutePath = responseMessage.RequestMessage.RequestUri.AbsolutePath;
                            if (AbsolutePath.ToUpper().IndexOf("NOTFOUND") != -1)
                            {
                                throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + AbsolutePath + "), " + URI);
                            }
                            else
                            {
                                json = responseMessage.Content.ReadAsStringAsync().Result;
                            }
                        }
                        else
                        {
                            throw new ErrorResponseException(Constantes.MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO + " (" + message + "), " + URI);
                        }
                    }
                }
                catch (ErrorResponseException ex)
                {
                    throw ex;
                }
                catch (Exception ex)
                {
                    throw new Exception(Constantes.MENSAJE_ERROR_EQUIPO_REMOTO + " " + URI);
                }

            }
            return JsonConvert.DeserializeObject<T>(json);
        }
    }
}