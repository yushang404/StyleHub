using System.Reflection;
using System;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace StyleHub.Tools.VstoBuild
{
    /// <summary>
    /// 处理 .snk 强名称密钥：生成密钥、计算公钥标记（PublicKeyToken）与
    /// VSTO 包含列表所需的正规化公钥 XML。
    ///
    /// 公钥标记取自“强名称公钥 blob”（非 CAPI 导出 blob），
    /// 因此与 csc /keyfile 写进程序集的标记完全一致。
    /// </summary>
    internal sealed class StrongNameKey
    {
        private const uint CalgRsaSign = 0x00002400;
        private const uint CalgSha1 = 0x00008004;

        public string Path { get; private set; }
        public RSAParameters PublicParameters { get; private set; }
        public string PublicKeyToken { get; private set; }

        private StrongNameKey() { }

        public static StrongNameKey LoadOrCreate(string path)
        {
            var key = new StrongNameKey();
            key.Path = path;

            if (!File.Exists(path) || new FileInfo(path).Length == 0)
            {
                string directory = System.IO.Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(directory))
                {
                    Directory.CreateDirectory(directory);
                }
                using (var rsa = new RSACryptoServiceProvider(2048))
                {
                    File.WriteAllBytes(path, rsa.ExportCspBlob(true));
                }
            }

            key.Read();
            return key;
        }

        public static StrongNameKey Load(string path)
        {
            if (!File.Exists(path))
            {
                throw new FileNotFoundException("未找到强名称密钥：" + path, path);
            }
            var key = new StrongNameKey();
            key.Path = path;
            key.Read();
            return key;
        }

        /// <summary>
        /// 从已签名的程序集里读取公钥。VSTO 的包含列表比对的是程序集内嵌公钥，
        /// 而 csc 会对模数做字节对齐，因此与 .snk 原始公钥可能不一致。
        /// </summary>
        public static StrongNameKey FromAssembly(string assemblyPath)
        {
            AssemblyName assemblyName = AssemblyName.GetAssemblyName(assemblyPath);
            byte[] publicKey = assemblyName.GetPublicKey();
            if (publicKey == null || publicKey.Length == 0)
            {
                throw new InvalidOperationException("程序集未强名称签名：" + assemblyPath);
            }

            // 公钥 blob：前 12 字节为头部，随后 8 字节 BLOBHEADER + 4 字节 RSA 头，
            // 然后是模数（小端），最后是 4 字节指数（大端）。
            const int keyStart = 12 + 8 + 12;
            if (publicKey.Length < keyStart + 8)
            {
                throw new InvalidOperationException("程序集公钥格式无法识别：" + assemblyPath);
            }

            int modulusLength = (publicKey.Length - keyStart) - 4;

            // 公钥中的模数按小端存放，RSAParameters 需要大端
            byte[] modulus = new byte[modulusLength];
            for (int i = 0; i < modulusLength; i++)
            {
                modulus[i] = publicKey[keyStart + modulusLength - 1 - i];
            }

            byte[] exponent = new byte[4];
            Array.Copy(publicKey, keyStart + modulusLength, exponent, 0, 4);
            Array.Reverse(exponent);
            int exponentLength = 4;
            while (exponentLength > 1 && exponent[0] == 0)
            {
                byte[] trimmed = new byte[exponentLength - 1];
                Array.Copy(exponent, 1, trimmed, 0, exponentLength - 1);
                exponent = trimmed;
                exponentLength--;
            }

            var key = new StrongNameKey();
            key.Path = assemblyPath;
            key.PublicParameters = new RSAParameters { Modulus = modulus, Exponent = exponent };
            key.PublicKeyToken = ToToken(assemblyName.GetPublicKeyToken());
            return key;
        }

        private static string ToToken(byte[] token)
        {
            var sb = new StringBuilder(16);
            foreach (byte b in token)
            {
                sb.Append(b.ToString("x2", CultureInfo.InvariantCulture));
            }
            return sb.ToString();
        }

        private void Read()
        {
            using (var rsa = new RSACryptoServiceProvider())
            {
                rsa.ImportCspBlob(File.ReadAllBytes(Path));
                PublicParameters = rsa.ExportParameters(false);
            }
            PublicKeyToken = ComputeToken(BuildPublicKeyBlob(PublicParameters));
        }

        public string ToPublicKeyXml()
        {
            return "<RSAKeyValue><Modulus>"
                + Convert.ToBase64String(PublicParameters.Modulus)
                + "</Modulus><Exponent>"
                + Convert.ToBase64String(PublicParameters.Exponent)
                + "</Exponent></RSAKeyValue>";
        }

        private static string ComputeToken(byte[] publicKeyBlob)
        {
            byte[] hash = SHA1.Create().ComputeHash(publicKeyBlob);
            var sb = new StringBuilder(16);
            for (int i = 0; i < 8; i++)
            {
                sb.Append(hash[hash.Length - 1 - i].ToString("x2", CultureInfo.InvariantCulture));
            }
            return sb.ToString();
        }

        /// <summary>
        /// 构造 ECMA-335 公钥 blob：
        ///   SigAlgID(4) HashAlgID(4) cbPublicKey(4) PUBLICKEYBLOB
        /// PUBLICKEYBLOB = BLOBHEADER(8) + RSAPUBKEY(12) + Modulus
        /// </summary>
        private static byte[] BuildPublicKeyBlob(RSAParameters parameters)
        {
            int modulusLength = parameters.Modulus.Length;
            var blob = new byte[12 + 8 + 12 + modulusLength];
            int offset = 0;

            WriteUInt32(blob, ref offset, CalgRsaSign);
            WriteUInt32(blob, ref offset, CalgSha1);
            WriteUInt32(blob, ref offset, (uint)(8 + 12 + modulusLength));

            blob[offset++] = 0x06; // PUBLICKEYBLOB
            blob[offset++] = 0x02; // CUR_BLOB_VERSION
            WriteUInt16(blob, ref offset, 0);
            WriteUInt32(blob, ref offset, CalgRsaSign);

            WriteUInt32(blob, ref offset, 0x31415352); // "RSA1"
            WriteUInt32(blob, ref offset, (uint)(modulusLength * 8));
            WriteUInt32(blob, ref offset, ReadExponent(parameters.Exponent));

            Array.Copy(parameters.Modulus, 0, blob, offset, modulusLength);
            return blob;
        }

        private static uint ReadExponent(byte[] exponent)
        {
            uint value = 0;
            foreach (byte b in exponent)
            {
                value = (value << 8) | b;
            }
            return value;
        }

        private static void WriteUInt32(byte[] buffer, ref int offset, uint value)
        {
            buffer[offset++] = (byte)value;
            buffer[offset++] = (byte)(value >> 8);
            buffer[offset++] = (byte)(value >> 16);
            buffer[offset++] = (byte)(value >> 24);
        }

        private static void WriteUInt16(byte[] buffer, ref int offset, ushort value)
        {
            buffer[offset++] = (byte)value;
            buffer[offset++] = (byte)(value >> 8);
        }
    }
}
