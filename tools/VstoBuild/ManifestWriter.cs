using System;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace StyleHub.Tools.VstoBuild
{
    /// <summary>
    /// 生成 VSTO 应用清单（*.dll.manifest）与部署清单（*.vsto）。
    ///
    /// 结构遵循 ClickOnce / VSTO 4.0 规范：asm.v1 + asm.v2 + vsta.v3 + vsto.v4。
    /// 清单本身不做 Authenticode 签名，改为由 install.ps1 通过 VSTO 单加载项
    /// 包含列表（HKCU\Software\Microsoft\VSTO\Security\Inclusion）授权，
    /// 既不修改宏安全级别，也不需要安装 Visual Studio。
    /// </summary>
    internal static class ManifestWriter
    {
        public static void Write(
            string appDir,
            string assemblyName,
            string keyName,
            string entryClass,
            string ribbonType,
            System.Security.Cryptography.X509Certificates.X509Certificate2 certificate)
        {
            string dllPath = Path.Combine(appDir, assemblyName + ".dll");
            if (!File.Exists(dllPath))
            {
                throw new FileNotFoundException("未找到程序集：" + dllPath, dllPath);
            }

            AssemblyIdentityHelper.Info identity = AssemblyIdentityHelper.Read(dllPath);
            if (!identity.IsStrongNamed)
            {
                throw new InvalidOperationException(
                    "StyleHub.dll 未使用强名称签名，VSTO 运行时将拒绝加载。请用 build.ps1 的离线流程重新编译。");
            }

            string version = identity.Version;
            string tokenAttribute = " publicKeyToken=\"" + identity.PublicKeyToken + "\"";

            var appXml = new StringBuilder();
            appXml.AppendLine("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            appXml.AppendLine("<asmv1:assembly xsi:schemaLocation=\"urn:schemas-microsoft-com:asm.v1 assembly.adaptive.xsd\" manifestVersion=\"1.0\" xmlns:asmv1=\"urn:schemas-microsoft-com:asm.v1\" xmlns=\"urn:schemas-microsoft-com:asm.v2\" xmlns:asmv2=\"urn:schemas-microsoft-com:asm.v2\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:co.v1=\"urn:schemas-microsoft-com:clickonce.v1\" xmlns:asmv3=\"urn:schemas-microsoft-com:asm.v3\" xmlns:dsig=\"http://www.w3.org/2000/09/xmldsig#\">");
            appXml.AppendLine("  <asmv1:assemblyIdentity name=\"" + assemblyName + ".dll\" version=\"" + version + "\"" + tokenAttribute + " language=\"neutral\" processorArchitecture=\"msil\" type=\"win32\" />");
            appXml.AppendLine("  <description xmlns=\"urn:schemas-microsoft-com:asm.v1\">StyleHub 样式中心</description>");
            appXml.AppendLine("  <application />");
            appXml.AppendLine("  <entryPoint>");
            appXml.AppendLine("    <co.v1:customHostSpecified />");
            appXml.AppendLine("  </entryPoint>");
            appXml.AppendLine("  <trustInfo>");
            appXml.AppendLine("    <security>");
            appXml.AppendLine("      <applicationRequestMinimum>");
            appXml.AppendLine("        <PermissionSet Unrestricted=\"true\" ID=\"Custom\" SameSite=\"site\" />");
            appXml.AppendLine("        <defaultAssemblyRequest permissionSetReference=\"Custom\" />");
            appXml.AppendLine("      </applicationRequestMinimum>");
            appXml.AppendLine("      <requestedPrivileges xmlns=\"urn:schemas-microsoft-com:asm.v3\">");
            appXml.AppendLine("        <requestedExecutionLevel level=\"asInvoker\" uiAccess=\"false\" />");
            appXml.AppendLine("      </requestedPrivileges>");
            appXml.AppendLine("    </security>");
            appXml.AppendLine("  </trustInfo>");
            appXml.AppendLine("  <dependency>");
            appXml.AppendLine("    <dependentOS>");
            appXml.AppendLine("      <osVersionInfo>");
            appXml.AppendLine("        <os majorVersion=\"4\" minorVersion=\"10\" buildNumber=\"0\" servicePackMajor=\"0\" />");
            appXml.AppendLine("      </osVersionInfo>");
            appXml.AppendLine("    </dependentOS>");
            appXml.AppendLine("  </dependency>");
            appXml.AppendLine("  <dependency>");
            appXml.AppendLine("    <dependentAssembly dependencyType=\"preRequisite\" allowDelayedBinding=\"true\">");
            appXml.AppendLine("      <assemblyIdentity name=\"Microsoft.Windows.CommonLanguageRuntime\" version=\"4.0.30319.0\" />");
            appXml.AppendLine("    </dependentAssembly>");
            appXml.AppendLine("  </dependency>");

            AppendInstallDependency(appXml, appDir, assemblyName + ".dll");
            string utilities = Path.Combine(appDir, "Microsoft.Office.Tools.Common.v4.0.Utilities.dll");
            if (File.Exists(utilities))
            {
                AppendInstallDependency(appXml, appDir, "Microsoft.Office.Tools.Common.v4.0.Utilities.dll");
            }

            appXml.AppendLine("  <vstav3:addIn xmlns:vstav3=\"urn:schemas-microsoft-com:vsta.v3\">");
            appXml.AppendLine("    <vstav3:entryPointsCollection>");
            appXml.AppendLine("      <vstav3:entryPoints>");
            appXml.AppendLine("        <vstav3:entryPoint class=\"" + entryClass + "\">");
            appXml.AppendLine("          <assemblyIdentity name=\"" + assemblyName + "\" version=\"" + version + "\" language=\"neutral\" processorArchitecture=\"msil\" />");
            appXml.AppendLine("        </vstav3:entryPoint>");
            appXml.AppendLine("      </vstav3:entryPoints>");
            appXml.AppendLine("    </vstav3:entryPointsCollection>");
            appXml.AppendLine("    <vstav3:update enabled=\"false\" />");
            appXml.AppendLine("    <vstav3:application>");
            appXml.AppendLine("      <vstov4:customizations xmlns:vstov4=\"urn:schemas-microsoft-com:vsto.v4\">");
            appXml.AppendLine("        <vstov4:customization>");
            appXml.AppendLine("          <vstov4:appAddIn application=\"Word\" loadBehavior=\"3\" keyName=\"" + keyName + "\">");
            appXml.AppendLine("            <vstov4:friendlyName>StyleHub 样式中心</vstov4:friendlyName>");
            appXml.AppendLine("            <vstov4:description>Word 原生全局样式库加载项（离线版）</vstov4:description>");
            if (!string.IsNullOrEmpty(ribbonType))
            {
                appXml.AppendLine("            <vstov4.1:ribbonTypes xmlns:vstov4.1=\"urn:schemas-microsoft-com:vsto.v4.1\">");
                appXml.AppendLine("              <vstov4.1:ribbonType name=\"" + ribbonType + "\" />");
                appXml.AppendLine("            </vstov4.1:ribbonTypes>");
            }
            appXml.AppendLine("          </vstov4:appAddIn>");
            appXml.AppendLine("        </vstov4:customization>");
            appXml.AppendLine("      </vstov4:customizations>");
            appXml.AppendLine("    </vstav3:application>");
            appXml.AppendLine("  </vstav3:addIn>");
            appXml.AppendLine("</asmv1:assembly>");

            string appManifestPath = Path.Combine(appDir, assemblyName + ".dll.manifest");
            // 带 BOM 写出：.NET 的清单签名器按 UTF-8 BOM 识别编码，
            // 无 BOM 时中文内容会被误判，导致签名校验失败。
            File.WriteAllText(appManifestPath, appXml.ToString(), new UTF8Encoding(true));

            // 应用清单必须签名，否则 ClickOnce 报“清单 XML 签名无效：主题中没有签名”。
            // 签名工具会用证书身份改写 assemblyIdentity，因此部署清单的引用
            // 必须从“签名后的应用清单”里读回来，保证两边逐属性一致。
            SignManifest(appManifestPath, certificate);
            byte[] appManifestBytes = File.ReadAllBytes(appManifestPath);
            string appManifestHash = Convert.ToBase64String(SHA256.Create().ComputeHash(appManifestBytes));
            string appIdentityAttributes = ReadRootIdentityAttributes(appManifestPath);

            var deployXml = new StringBuilder();
            string deployTokenAttribute = " publicKeyToken=\""
                + SigningCertificate.ComputeDeploymentPublicKeyToken(certificate) + "\"";
            deployXml.AppendLine("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            deployXml.AppendLine("<asmv1:assembly xsi:schemaLocation=\"urn:schemas-microsoft-com:asm.v1 assembly.adaptive.xsd\" manifestVersion=\"1.0\" xmlns:asmv1=\"urn:schemas-microsoft-com:asm.v1\" xmlns=\"urn:schemas-microsoft-com:asm.v2\" xmlns:asmv2=\"urn:schemas-microsoft-com:asm.v2\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:asmv3=\"urn:schemas-microsoft-com:asm.v3\" xmlns:dsig=\"http://www.w3.org/2000/09/xmldsig#\" xmlns:co.v1=\"urn:schemas-microsoft-com:clickonce.v1\" xmlns:co.v2=\"urn:schemas-microsoft-com:clickonce.v2\">");
            deployXml.AppendLine("  <assemblyIdentity name=\"" + assemblyName + ".vsto\" version=\"" + version + "\"" + deployTokenAttribute + " language=\"neutral\" processorArchitecture=\"msil\" xmlns=\"urn:schemas-microsoft-com:asm.v1\" />");
            deployXml.AppendLine("  <description asmv2:publisher=\"StyleHub\" asmv2:product=\"StyleHub 样式中心\" xmlns=\"urn:schemas-microsoft-com:asm.v1\" />");
            deployXml.AppendLine("  <deployment install=\"false\" />");
            deployXml.AppendLine("  <compatibleFrameworks xmlns=\"urn:schemas-microsoft-com:clickonce.v2\">");
            deployXml.AppendLine("    <framework targetVersion=\"4.8\" profile=\"Full\" supportedRuntime=\"4.0.30319\" />");
            deployXml.AppendLine("  </compatibleFrameworks>");
            deployXml.AppendLine("  <dependency>");
            deployXml.AppendLine("    <dependentAssembly dependencyType=\"install\" codebase=\"" + assemblyName + ".dll.manifest\" size=\"" + appManifestBytes.Length.ToString(CultureInfo.InvariantCulture) + "\">");
            deployXml.AppendLine("      <assemblyIdentity " + appIdentityAttributes + " />");
            deployXml.AppendLine("      <hash>");
            deployXml.AppendLine("        <dsig:Transforms>");
            deployXml.AppendLine("          <dsig:Transform Algorithm=\"urn:schemas-microsoft-com:HashTransforms.Identity\" />");
            deployXml.AppendLine("        </dsig:Transforms>");
            deployXml.AppendLine("        <dsig:DigestMethod Algorithm=\"http://www.w3.org/2000/09/xmldsig#sha256\" />");
            deployXml.AppendLine("        <dsig:DigestValue>" + appManifestHash + "</dsig:DigestValue>");
            deployXml.AppendLine("      </hash>");
            deployXml.AppendLine("    </dependentAssembly>");
            deployXml.AppendLine("  </dependency>");
            deployXml.AppendLine("</asmv1:assembly>");

            string vstoPath = Path.Combine(appDir, assemblyName + ".vsto");
            File.WriteAllText(vstoPath, deployXml.ToString(), new UTF8Encoding(true));
            SignManifest(vstoPath, certificate);
        }

        /// <summary>
        /// ClickOnce 清单必须带 Authenticode 签名，否则 VSTO 会以“清单 XML 签名无效”拒绝。
        /// 这里调用 .NET Framework 自带的清单签名 API，不依赖 Visual Studio。
        /// </summary>
        private static void SignManifest(string path, System.Security.Cryptography.X509Certificates.X509Certificate2 certificate)
        {
            Microsoft.Build.Tasks.Deployment.ManifestUtilities.SecurityUtilities.SignFile(
                certificate, null, path);
        }

        private static string ReadRootIdentityAttributes(string manifestPath)
        {
            var doc = new System.Xml.XmlDocument();
            doc.PreserveWhitespace = true;
            doc.Load(manifestPath);
            foreach (System.Xml.XmlNode node in doc.DocumentElement.ChildNodes)
            {
                var element = node as System.Xml.XmlElement;
                if (element != null && element.LocalName == "assemblyIdentity")
                {
                    var sb = new StringBuilder();
                    foreach (System.Xml.XmlAttribute attribute in element.Attributes)
                    {
                        if (attribute.Name == "xmlns") { continue; }
                        if (sb.Length > 0) { sb.Append(' '); }
                        sb.Append(attribute.Name).Append("=\"").Append(attribute.Value).Append('"');
                    }
                    return sb.ToString();
                }
            }
            throw new InvalidOperationException("应用清单缺少 assemblyIdentity：" + manifestPath);
        }

        private static void AppendInstallDependency(StringBuilder xml, string appDir, string fileName)
        {
            string path = Path.Combine(appDir, fileName);
            byte[] bytes = File.ReadAllBytes(path);
            AssemblyIdentityHelper.Info identity = AssemblyIdentityHelper.Read(path);
            string tokenAttribute = !identity.IsStrongNamed
                ? string.Empty
                : " publicKeyToken=\"" + identity.PublicKeyToken + "\"";

            xml.AppendLine("  <dependency>");
            xml.AppendLine("    <dependentAssembly dependencyType=\"install\" allowDelayedBinding=\"true\" codebase=\"" + fileName + "\" size=\"" + bytes.Length.ToString(CultureInfo.InvariantCulture) + "\">");
            xml.AppendLine("      <assemblyIdentity name=\"" + identity.Name + "\" version=\"" + identity.Version + "\"" + tokenAttribute + " language=\"neutral\" processorArchitecture=\"msil\" />");
            xml.AppendLine("      <hash>");
            xml.AppendLine("        <dsig:Transforms>");
            xml.AppendLine("          <dsig:Transform Algorithm=\"urn:schemas-microsoft-com:HashTransforms.Identity\" />");
            xml.AppendLine("        </dsig:Transforms>");
            xml.AppendLine("        <dsig:DigestMethod Algorithm=\"http://www.w3.org/2000/09/xmldsig#sha256\" />");
            xml.AppendLine("        <dsig:DigestValue>" + Convert.ToBase64String(SHA256.Create().ComputeHash(bytes)) + "</dsig:DigestValue>");
            xml.AppendLine("      </hash>");
            xml.AppendLine("    </dependentAssembly>");
            xml.AppendLine("  </dependency>");
        }
    }
}
