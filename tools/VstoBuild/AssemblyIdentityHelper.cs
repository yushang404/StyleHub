using System;
using System.IO;
using System.Reflection;

namespace StyleHub.Tools.VstoBuild
{
    /// <summary>
    /// 读取程序集身份。统一走 AssemblyName.GetAssemblyName，保证程序集清单、
    /// 部署清单与 Ribbon 类型字符串使用完全相同的公钥标记。
    /// </summary>
    internal static class AssemblyIdentityHelper
    {
        public sealed class Info
        {
            public string Name;
            public string Version;
            public string PublicKeyToken;
            public bool IsStrongNamed;
        }

        public static Info Read(string path)
        {
            AssemblyName name = AssemblyName.GetAssemblyName(path);
            byte[] token = name.GetPublicKeyToken();
            var info = new Info();
            info.Name = name.Name;
            info.Version = name.Version.ToString();
            info.IsStrongNamed = token != null && token.Length > 0;
            info.PublicKeyToken = info.IsStrongNamed ? ToHex(token) : null;
            return info;
        }

        private static string ToHex(byte[] value)
        {
            var chars = new char[value.Length * 2];
            const string digits = "0123456789abcdef";
            for (int i = 0; i < value.Length; i++)
            {
                chars[i * 2] = digits[value[i] >> 4];
                chars[i * 2 + 1] = digits[value[i] & 0x0F];
            }
            return new string(chars);
        }
    }
}
