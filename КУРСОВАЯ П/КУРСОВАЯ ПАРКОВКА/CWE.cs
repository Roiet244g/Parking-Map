
using System;
using System.Security.Cryptography;

public class Class4
{
    // CWE-327: Weak encryption algorithm
    public byte[] WeakEncryption(byte[] data)
    {
        using (var des = new DESCryptoServiceProvider())
        {
            using (var encryptor = des.CreateEncryptor())
            {
                return encryptor.TransformFinalBlock(
                    data, 0, data.Length);
            }
        }
    }

    // CWE-327: Insecure encryption mode
    public byte[] InsecureMode(byte[] data)
    {
        using (var aes = Aes.Create())
        {
            aes.Mode = CipherMode.ECB;

            using (var encryptor = aes.CreateEncryptor())
            {
                return encryptor.TransformFinalBlock(
                    data, 0, data.Length);
            }
        }
    }
}
