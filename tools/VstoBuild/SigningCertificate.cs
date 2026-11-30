using System;
using System.IO;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace StyleHub.Tools.VstoBuild
{
    /// <summary>
    /// 管理用于签署 VSTO 清单的本地自签名证书。
    ///
    /// 证书只作为“本机部署签发者”使用：私钥配合 .pfx 保存在 .build 下，
    /// 公钥写入当前用户的受信任发布者存储，并在 VSTO 包含列表中登记，
    /// 使 VSTO 只信任本插件这一份清单。不会修改宏安全等级。
    /// </summary>
    internal static class SigningCertificate
    {
        public const string SubjectName = "CN=StyleHub Local Publisher, O=StyleHub, OU=Offline Build";

        public static X509Certificate2 LoadOrCreate(string pfxPath, string password, bool createIfMissing)
        {
            if (!string.IsNullOrEmpty(pfxPath) && File.Exists(pfxPath))
            {
                return new X509Certificate2(pfxPath, password,
                    X509KeyStorageFlags.Exportable | X509KeyStorageFlags.UserKeySet);
            }

            if (!createIfMissing)
            {
                throw new FileNotFoundException(
                    "未找到签名证书：" + pfxPath + "，请先运行 .\\scripts\\build.ps1。", pfxPath);
            }

            X509Certificate2 existing = FindExisting();
            if (existing != null)
            {
                Save(existing, pfxPath, password);
                return existing;
            }

            X509Certificate2 created = Create();
            Save(created, pfxPath, password);
            Store(created);
            return created;
        }

        private static X509Certificate2 FindExisting()
        {
            var store = new X509Store(StoreName.My, StoreLocation.CurrentUser);
            try
            {
                store.Open(OpenFlags.ReadOnly);
                X509Certificate2Collection matches = store.Certificates.Find(
                    X509FindType.FindBySubjectDistinguishedName, SubjectName, false);
                foreach (X509Certificate2 cert in matches)
                {
                    if (cert.HasPrivateKey)
                    {
                        return cert;
                    }
                }
            }
            finally
            {
                store.Close();
            }
            return null;
        }

        private static X509Certificate2 Create()
        {
            using (var rsa = new RSACryptoServiceProvider(2048))
            {
                var request = new CertificateRequest(
                    SubjectName, rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);

                request.CertificateExtensions.Add(
                    new X509BasicConstraintsExtension(false, false, 0, true));
                request.CertificateExtensions.Add(
                    new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, true));
                request.CertificateExtensions.Add(
                    new X509EnhancedKeyUsageExtension(new OidCollection { new Oid("1.3.6.1.5.5.7.3.3") }, false));
                request.CertificateExtensions.Add(
                    new X509SubjectKeyIdentifierExtension(request.PublicKey, false));

                X509Certificate2 certificate = request.CreateSelfSigned(
                    DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddYears(5));

                // 导出后再导入，确保私钥以可持久化的 CSP/CNG 形式持有
                byte[] pfx = certificate.Export(X509ContentType.Pfx, string.Empty);
                return new X509Certificate2(pfx, string.Empty,
                    X509KeyStorageFlags.Exportable | X509KeyStorageFlags.UserKeySet);
            }
        }

        private static void Save(X509Certificate2 certificate, string pfxPath, string password)
        {
            string directory = Path.GetDirectoryName(pfxPath);
            if (!string.IsNullOrEmpty(directory))
            {
                Directory.CreateDirectory(directory);
            }
            byte[] pfx = certificate.Export(X509ContentType.Pfx, password ?? string.Empty);
            File.WriteAllBytes(pfxPath, pfx);
        }

        private static void Store(X509Certificate2 certificate)
        {
            var store = new X509Store(StoreName.My, StoreLocation.CurrentUser);
            try
            {
                store.Open(OpenFlags.ReadWrite);
                X509Certificate2Collection existing = store.Certificates.Find(
                    X509FindType.FindByThumbprint, certificate.Thumbprint, false);
                if (existing.Count == 0)
                {
                    store.Add(certificate);
                }
            }
            finally
            {
                store.Close();
            }
        }

        /// <summary>
        /// ClickOnce 部署清单身份的 publicKeyToken 取自签名证书的强名称公钥，
        /// 而不是被部署程序集的强名称令牌。两者的哈希前缀不同，不能混用。
        /// </summary>
        public static string ComputeDeploymentPublicKeyToken(X509Certificate2 certificate)
        {
            RSA rsa = certificate.PublicKey.Key as RSA;
            if (rsa == null)
            {
                throw new InvalidOperationException("签名证书不含 RSA 公钥。");
            }
            RSAParameters parameters = rsa.ExportParameters(false);
            byte[] blob = BuildPublicKeyBlob(parameters);
            byte[] hash = SHA1.Create().ComputeHash(blob);
            var sb = new System.Text.StringBuilder(16);
            for (int i = 0; i < 8; i++)
            {
                sb.Append(hash[hash.Length - 1 - i].ToString("x2"));
            }
            return sb.ToString();
        }

        private static byte[] BuildPublicKeyBlob(RSAParameters parameters)
        {
            int modulusLength = parameters.Modulus.Length;
            var blob = new byte[12 + 8 + 12 + modulusLength];
            int offset = 0;
            WriteUInt32(blob, ref offset, 0x00002400);
            WriteUInt32(blob, ref offset, 0x00008004);
            WriteUInt32(blob, ref offset, (uint)(8 + 12 + modulusLength));
            blob[offset++] = 0x06;
            blob[offset++] = 0x02;
            WriteUInt16(blob, ref offset, 0);
            WriteUInt32(blob, ref offset, 0x00002400);
            WriteUInt32(blob, ref offset, 0x31415352);
            WriteUInt32(blob, ref offset, (uint)(modulusLength * 8));
            uint exponent = 0;
            foreach (byte b in parameters.Exponent)
            {
                exponent = (exponent << 8) | b;
            }
            WriteUInt32(blob, ref offset, exponent);
            Array.Copy(parameters.Modulus, 0, blob, offset, modulusLength);
            return blob;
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

        /// <summary>
        /// 把证书公钥加入“受信任发布者”。仅影响由该证书签名的部署清单。
        /// </summary>
        public static void TrustPublisher(X509Certificate2 certificate)
        {
            var store = new X509Store(StoreName.TrustedPublisher, StoreLocation.CurrentUser);
            try
            {
                store.Open(OpenFlags.ReadWrite);
                X509Certificate2Collection existing = store.Certificates.Find(
                    X509FindType.FindByThumbprint, certificate.Thumbprint, false);
                if (existing.Count == 0)
                {
                    store.Add(new X509Certificate2(certificate.Export(X509ContentType.Cert)));
                }
            }
            finally
            {
                store.Close();
            }
        }
    }
}
