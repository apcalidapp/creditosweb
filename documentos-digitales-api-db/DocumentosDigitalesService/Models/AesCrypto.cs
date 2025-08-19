using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;

namespace DocumentosDigitalesService
{
    public class AesCrypto
    {
        /// <summary>
        /// Encriptar texto
        /// </summary>
        /// <param name="text">Texto a encriptar</param>
        /// <param name="key">Clave de 32 bytes (256 bits)</param>
        /// <returns>string</returns>
        public static string Encrypt(string text, string key)
        {
            byte[] encrypted;
            using (AesCryptoServiceProvider aesAlg = new AesCryptoServiceProvider())
            {
                aesAlg.KeySize = 256;
                aesAlg.Key = Encoding.UTF8.GetBytes(key);
                aesAlg.GenerateIV();
                aesAlg.Mode = CipherMode.CBC;
                aesAlg.Padding = PaddingMode.PKCS7;
                ICryptoTransform encryptor = aesAlg.CreateEncryptor(aesAlg.Key, aesAlg.IV);
                using (MemoryStream msEncrypt = new MemoryStream())
                {
                    using (CryptoStream csEncrypt = new CryptoStream(msEncrypt, encryptor, CryptoStreamMode.Write))
                    {
                        using (StreamWriter swEncrypt = new StreamWriter(csEncrypt))
                        {
                            swEncrypt.Write(text);
                        }
                    }
                    encrypted = msEncrypt.ToArray();
                }

                byte[] combinedIvCt = new byte[aesAlg.IV.Length + encrypted.Length];
                Array.Copy(aesAlg.IV, 0, combinedIvCt, 0, aesAlg.IV.Length);
                Array.Copy(encrypted, 0, combinedIvCt, aesAlg.IV.Length, encrypted.Length);

                return Convert.ToBase64String(combinedIvCt);
            }
        }
        /// <summary>
        /// Desencriptar texto
        /// </summary>
        /// <param name="text">Texti a desencriptar</param>
        /// <param name="key">Clave de 32 bytes (256 bits)</param>
        /// <returns>string</returns>
        public static string Decrypt(string text, string key)
        {
            string result = null;
            byte[] data = Convert.FromBase64String(text);

            byte[] iv = new byte[16];
            byte[] encrypted = new byte[data.Length - 16];

            Array.Copy(data, 0, iv, 0, 16);
            Array.Copy(data, 16, encrypted, 0, data.Length - 16);

            using (AesCryptoServiceProvider aesAlg = new AesCryptoServiceProvider())
            {
                aesAlg.Key = Encoding.UTF8.GetBytes(key);
                aesAlg.IV = iv;
                aesAlg.Mode = CipherMode.CBC;
                aesAlg.Padding = PaddingMode.PKCS7;

                ICryptoTransform decryptor = aesAlg.CreateDecryptor(aesAlg.Key, aesAlg.IV);
                using (MemoryStream msDecrypt = new MemoryStream(encrypted))
                {
                    using (CryptoStream csDecrypt = new CryptoStream(msDecrypt, decryptor, CryptoStreamMode.Read))
                    {
                        using (StreamReader srDecrypt = new StreamReader(csDecrypt))
                        {
                            result = srDecrypt.ReadToEnd();
                        }
                    }
                }
            }

            return result;
        }
    }
}
