using System;
using System.Security.Cryptography;
using System.Text;

namespace ExcelCalibrationAddin.Core.Services
{
    public static class ProtectedSecretStore
    {
        private static readonly byte[] Entropy = Encoding.UTF8.GetBytes("ExcelCalibrationAddin.CurrentUser.v1");

        public static string Protect(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return string.Empty;
            var bytes = ProtectedData.Protect(Encoding.UTF8.GetBytes(value), Entropy, DataProtectionScope.CurrentUser);
            return Convert.ToBase64String(bytes);
        }

        public static string Unprotect(string protectedValue)
        {
            if (string.IsNullOrWhiteSpace(protectedValue)) return string.Empty;
            try
            {
                var bytes = Convert.FromBase64String(protectedValue);
                return Encoding.UTF8.GetString(ProtectedData.Unprotect(bytes, Entropy, DataProtectionScope.CurrentUser));
            }
            catch (Exception error) when (error is FormatException || error is CryptographicException)
            {
                throw new InvalidOperationException("本机敏感配置无法解密，请在当前 Windows 用户下重新配置。", error);
            }
        }
    }
}
