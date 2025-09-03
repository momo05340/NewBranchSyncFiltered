using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace BranchBackupSyncing
{

    public static class StringCipher
    {
        //#region First Encryption
        //private const int Keysize = 256;
        //// This constant determines the number of iterations for the password bytes generation function.
        //private const int DerivationIterations = 1000;

        //public static string Encrypt(string plainText, string passPhrase)
        //{
        //    // Salt and IV is randomly generated each time, but is preprended to encrypted cipher text
        //    // so that the same Salt and IV values can be used when decrypting.  
        //    var saltStringBytes = Generate256BitsOfRandomEntropy();
        //    var ivStringBytes = Generate256BitsOfRandomEntropy();
        //    var plainTextBytes = Encoding.UTF8.GetBytes(plainText);
        //    using (var password = new Rfc2898DeriveBytes(passPhrase, saltStringBytes, DerivationIterations))
        //    {
        //        var keyBytes = password.GetBytes(Keysize / 8);
        //        using (var symmetricKey = new RijndaelManaged())
        //        {
        //            symmetricKey.BlockSize = Keysize;
        //            symmetricKey.Mode = CipherMode.CBC;
        //            symmetricKey.Padding = PaddingMode.PKCS7;
        //            using (var encryptor = symmetricKey.CreateEncryptor(keyBytes, ivStringBytes))
        //            {
        //                using (var memoryStream = new MemoryStream())
        //                {
        //                    using (var cryptoStream = new CryptoStream(memoryStream, encryptor, CryptoStreamMode.Write))
        //                    {
        //                        cryptoStream.Write(plainTextBytes, 0, plainTextBytes.Length);
        //                        cryptoStream.FlushFinalBlock();
        //                        // Create the final bytes as a concatenation of the random salt bytes, the random iv bytes and the cipher bytes.
        //                        var cipherTextBytes = saltStringBytes;
        //                        cipherTextBytes = cipherTextBytes.Concat(ivStringBytes).ToArray();
        //                        cipherTextBytes = cipherTextBytes.Concat(memoryStream.ToArray()).ToArray();
        //                        memoryStream.Close();
        //                        cryptoStream.Close();
        //                        return Convert.ToBase64String(cipherTextBytes);
        //                    }
        //                }
        //            }
        //        }
        //    }
        //}

        //public static string Decrypt(string cipherText, string passPhrase)
        //{
        //    // Get the complete stream of bytes that represent:
        //    // [32 bytes of Salt] + [32 bytes of IV] + [n bytes of CipherText]
        //    var cipherTextBytesWithSaltAndIv = Convert.FromBase64String(cipherText);
        //    // Get the saltbytes by extracting the first 32 bytes from the supplied cipherText bytes.
        //    var saltStringBytes = cipherTextBytesWithSaltAndIv.Take(Keysize / 8).ToArray();
        //    // Get the IV bytes by extracting the next 32 bytes from the supplied cipherText bytes.
        //    var ivStringBytes = cipherTextBytesWithSaltAndIv.Skip(Keysize / 8).Take(Keysize / 8).ToArray();
        //    // Get the actual cipher text bytes by removing the first 64 bytes from the cipherText string.
        //    var cipherTextBytes = cipherTextBytesWithSaltAndIv.Skip((Keysize / 8) * 2).Take(cipherTextBytesWithSaltAndIv.Length - ((Keysize / 8) * 2)).ToArray();

        //    using (var password = new Rfc2898DeriveBytes(passPhrase, saltStringBytes, DerivationIterations))
        //    {
        //        var keyBytes = password.GetBytes(Keysize / 8);
        //        using (var symmetricKey = new RijndaelManaged())
        //        {
        //            symmetricKey.BlockSize = Keysize;
        //            symmetricKey.Mode = CipherMode.CBC;
        //            symmetricKey.Padding = PaddingMode.PKCS7;
        //            using (var decryptor = symmetricKey.CreateDecryptor(keyBytes, ivStringBytes))
        //            {
        //                using (var memoryStream = new MemoryStream(cipherTextBytes))
        //                {
        //                    using (var cryptoStream = new CryptoStream(memoryStream, decryptor, CryptoStreamMode.Read))
        //                    {
        //                        var plainTextBytes = new byte[cipherTextBytes.Length];
        //                        var decryptedByteCount = cryptoStream.Read(plainTextBytes, 0, plainTextBytes.Length);
        //                        memoryStream.Close();
        //                        cryptoStream.Close();
        //                        return Encoding.UTF8.GetString(plainTextBytes, 0, decryptedByteCount);
        //                    }
        //                }
        //            }
        //        }
        //    }
        //}

        //private static byte[] Generate256BitsOfRandomEntropy()
        //{
        //    var randomBytes = new byte[32]; // 32 Bytes will give us 256 bits.
        //    using (var rngCsp = new RNGCryptoServiceProvider())
        //    {
        //        // Fill the array with cryptographically secure random bytes.
        //        rngCsp.GetBytes(randomBytes);
        //    }
        //    return randomBytes;
        //}
        //#endregion

        public static string Decrypt(string ptxt)
        {
            string result = "";
            char achr;
            for (int i = 0; i <= ptxt.ToString().Length - 1; i++)
            {
                achr = char.Parse(ptxt.ToString().Substring(i, 1));
                int ichr = GetASCII(achr, false);
                char chr = (char)ichr;
                result += chr;
            }
            return result;
        }
        public static string DecryptName(string ptxt)
        {
            string result = "";
            char achr;
            for (int i = 0; i <= ptxt.ToString().Length - 1; i++)
            {
                achr = char.Parse(ptxt.ToString().Substring(i, 1));
                int ichr = GetASCII2(achr, false);
                char chr = (char)ichr;
                result += chr;
            }
            return result;
        }

        public static string Encrypt(string ptxt)
        {
            string result = "";
            char achr;
            for (int i = 0; i <= ptxt.ToString().Length - 1; i++)
            {
                achr = char.Parse(ptxt.ToString().Substring(i, 1));
                int ichr = GetASCII(achr, true);
                char chr = (char)ichr;
                result += chr;
            }
            return result;
        }

        public static int GetASCII(char Thisch, bool ed)
        {
            int n = 0;
            for (int i = 0; i <= 255; i++)
            {
                if ((char)i == Thisch)
                {
                    if (ed)
                    { n = i - 8; }
                    else
                    { n = i + 8; }
                    break;
                }
            }
            return n;
        }

        public static int GetASCII2(char Thisch, bool ed)
        {
            int n = 0;
            for (int i = 0; i <= 255; i++)
            {
                if ((char)i == Thisch)
                {
                    if (ed)
                    { n = i - 9; }
                    else
                    { n = i + 9; }
                    break;
                }
            }
            return n;
        }

        public static string ValidString(string ptxt)
        {
            string result = "";
            bool Ischar;
            char achr;
            char chr;

            for (int i = 0; i <= ptxt.ToString().Length - 1; i++)
            {
                achr = char.Parse(ptxt.ToString().Substring(i, 1));
                Ischar = ValidCharacter(achr);
                chr = achr;
                if (Ischar)
                { result += chr; }
            }
            return result;
        }

        public static bool ValidCharacter(char c)
        {
            //if ((c >= (char)65 && c <= (char)90) ||
            //    (c >= (char)97 && c <= (char)122) ||
            //    (c >= (char)48 && c <= (char)57) ||

            if ((c >= (char)65 && c <= (char)90) ||
                (c >= (char)48 && c <= (char)57))
            { return true; }
            return false;
        }

    }
}
