using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;

namespace StyleHub.Tools.VstoBuild
{
    internal static class Program
    {
        private static int Main(string[] args)
        {
            try
            {
                if (args.Length == 0)
                {
                    Usage();
                    return 2;
                }

                Dictionary<string, string> options = Parse(args);
                string command = args[0].TrimStart('-').ToLowerInvariant();

                switch (command)
                {
                    case "key":
                        RunKey(options);
                        return 0;
                    case "manifest":
                        RunManifest(options);
                        return 0;
                    case "trust":
                        RunTrust(options);
                        return 0;
                    default:
                        Usage();
                        return 2;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("错误: " + ex.Message);
                Console.Error.WriteLine(ex);
                return 1;
            }
        }

        private static void RunKey(Dictionary<string, string> options)
        {
            string snk = Required(options, "snk");
            StrongNameKey key = StrongNameKey.LoadOrCreate(snk);
            Console.WriteLine("强名称密钥 : " + key.Path);
            Console.WriteLine("公钥标记   : " + key.PublicKeyToken);
        }

        private static void RunManifest(Dictionary<string, string> options)
        {
            string appDir = Required(options, "appdir");
            string assemblyName = Get(options, "assembly", "StyleHub");
            string keyName = Get(options, "keyname", "StyleHub");
            string entryClass = Get(options, "entryclass", "StyleHub.ThisAddIn");
            string ribbonType = Get(options, "ribbontype", string.Empty);

            System.Security.Cryptography.X509Certificates.X509Certificate2 certificate =
                SigningCertificate.LoadOrCreate(
                    Required(options, "pfx"), Get(options, "pfxpassword", string.Empty), true);

            ribbonType = NormalizeRibbonTypeToken(appDir, assemblyName, ribbonType);

            ManifestWriter.Write(appDir, assemblyName, keyName, entryClass, ribbonType, certificate);

            Console.WriteLine("程序集清单 : " + Path.Combine(appDir, assemblyName + ".dll.manifest"));
            Console.WriteLine("部署清单   : " + Path.Combine(appDir, assemblyName + ".vsto"));
            Console.WriteLine("签名证书   : " + certificate.Subject);
            Console.WriteLine("证书指纹   : " + certificate.Thumbprint);
        }

        private static void RunTrust(Dictionary<string, string> options)
        {
            string appDir = Required(options, "appdir");
            string assemblyName = Get(options, "assembly", "StyleHub");
            string keyName = Get(options, "keyname", "StyleHub");

            System.Security.Cryptography.X509Certificates.X509Certificate2 certificate =
                SigningCertificate.LoadOrCreate(
                    Required(options, "pfx"), Get(options, "pfxpassword", string.Empty), false);

            string vstoPath = Path.Combine(appDir, assemblyName + ".vsto");
            if (!File.Exists(vstoPath))
            {
                throw new FileNotFoundException("未找到部署清单：" + vstoPath, vstoPath);
            }

            SigningCertificate.TrustPublisher(certificate);

            string url = "file:///" + vstoPath.Replace('\\', '/');
            RegisterInclusionEntry(url, ExportPublicKeyXml(certificate));

            Console.WriteLine("VSTO 包含列表已授权: " + url);
            Console.WriteLine("签名证书          : " + certificate.Subject);
            Console.WriteLine("证书指纹          : " + certificate.Thumbprint);
        }

        /// <summary>
        /// VSTO 对本地部署清单按“用户包含列表”授权：
        /// HKCU\Software\Microsoft\VSTO\Security\Inclusion\{GUID}
        ///   Url       = 部署清单的 file URI
        ///   PublicKey = 用于强名称签名的 RSA 公钥（&lt;RSAKeyValue&gt; XML）
        /// 该操作仅对这一个加载项生效，不会放宽 Word 宏安全级别，
        /// 也不会影响 MathType / Zotero 等其他加载项。
        /// </summary>
        private static void RegisterInclusionEntry(string url, string publicKeyXml)
        {
            const string root = @"Software\Microsoft\VSTO\Security\Inclusion";
            using (RegistryKey baseKey = Registry.CurrentUser.CreateSubKey(root))
            {
                if (baseKey == null)
                {
                    throw new InvalidOperationException("无法打开 VSTO 包含列表注册表项。");
                }

                foreach (string name in baseKey.GetSubKeyNames())
                {
                    using (RegistryKey existing = baseKey.OpenSubKey(name))
                    {
                        if (existing == null) { continue; }
                        string existingUrl = existing.GetValue("Url") as string;
                        if (string.Equals(existingUrl, url, StringComparison.OrdinalIgnoreCase))
                        {
                            using (RegistryKey update = baseKey.OpenSubKey(name, true))
                            {
                                update.SetValue("PublicKey", publicKeyXml, RegistryValueKind.String);
                            }
                            Console.WriteLine("已更新包含列表项: " + name);
                            return;
                        }
                    }
                }

                string id = Guid.NewGuid().ToString();
                using (RegistryKey entry = baseKey.CreateSubKey(id))
                {
                    if (entry == null)
                    {
                        throw new InvalidOperationException("无法创建 VSTO 包含列表项。");
                    }
                    entry.SetValue("Url", url, RegistryValueKind.String);
                    entry.SetValue("PublicKey", publicKeyXml, RegistryValueKind.String);
                }
                Console.WriteLine("已创建包含列表项: " + id);
            }
        }

        private static string NormalizeRibbonTypeToken(
            string appDir, string assemblyName, string ribbonType)
        {
            if (string.IsNullOrEmpty(ribbonType))
            {
                return ribbonType;
            }

            string dllPath = Path.Combine(appDir, assemblyName + ".dll");
            if (!File.Exists(dllPath))
            {
                return ribbonType;
            }

            AssemblyIdentityHelper.Info identity = AssemblyIdentityHelper.Read(dllPath);
            if (!identity.IsStrongNamed)
            {
                return ribbonType;
            }
            return ribbonType.Replace("PublicKeyToken=null", "PublicKeyToken=" + identity.PublicKeyToken);
        }

        private static string ExportPublicKeyXml(
            System.Security.Cryptography.X509Certificates.X509Certificate2 certificate)
        {
            // X509Certificate2.GetRSAPublicKey() 是 .NET 4.6+ 的扩展方法，
            // 需要 System.Core 引用；这里用 PublicKey.Key 兼容 4.8 的旧版本编译环境。
            RSA rsa = certificate.PublicKey.Key as RSA;
            if (rsa == null)
            {
                throw new InvalidOperationException("签名证书不含 RSA 公钥。");
            }
            RSAParameters parameters = rsa.ExportParameters(false);
            return "<RSAKeyValue><Modulus>" + Convert.ToBase64String(parameters.Modulus)
                + "</Modulus><Exponent>" + Convert.ToBase64String(parameters.Exponent)
                + "</Exponent></RSAKeyValue>";
        }

        private static Dictionary<string, string> Parse(string[] args)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 1; i < args.Length; i++)
            {
                string token = args[i];
                if (!token.StartsWith("-", StringComparison.Ordinal))
                {
                    continue;
                }
                string name = token.TrimStart('-');
                string value = i + 1 < args.Length && !args[i + 1].StartsWith("-", StringComparison.Ordinal)
                    ? args[++i]
                    : string.Empty;
                map[name] = value;
            }
            return map;
        }

        private static string Required(Dictionary<string, string> options, string name)
        {
            string value;
            if (!options.TryGetValue(name, out value) || string.IsNullOrEmpty(value))
            {
                throw new ArgumentException("缺少必需参数 -" + name);
            }
            return value;
        }

        private static string Get(Dictionary<string, string> options, string name, string fallback)
        {
            string value;
            return options.TryGetValue(name, out value) && !string.IsNullOrEmpty(value) ? value : fallback;
        }

        private static void Usage()
        {
            Console.WriteLine("用法:");
            Console.WriteLine("  VstoBuild key      -snk <stylehub.snk>");
            Console.WriteLine("  VstoBuild manifest -appdir <目录> -pfx <stylehub.pfx> [-pfxpassword <密码>]");
            Console.WriteLine("                     [-assembly StyleHub] [-keyname StyleHub]");
            Console.WriteLine("                     [-entryclass StyleHub.ThisAddIn] [-ribbontype <类型名>]");
            Console.WriteLine("  VstoBuild trust    -appdir <目录> -pfx <stylehub.pfx> [-pfxpassword <密码>]");
        }
    }
}
