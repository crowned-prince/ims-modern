using System.Security.Cryptography;
using System.Text;

namespace IMS.Modern.Security;

/// <summary>Compatible with the PBKDF2-SHA256 format used by modPasswordHash.bas.</summary>
public static class PasswordHasher
{
    private const int CurrentIterations = 600_000;
    private const int MinIterations = 10_000;
    private const int MaxIterations = 5_000_000;
    private const int SaltBytes = 16;
    private const int KeyBytes = 32;
    private const string Tag = "PBKDF2-SHA256";

    public static string Hash(string password)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(password);
        byte[] salt = RandomNumberGenerator.GetBytes(SaltBytes);
        byte[] derived = Rfc2898DeriveBytes.Pbkdf2(password, salt, CurrentIterations, HashAlgorithmName.SHA256, KeyBytes);
        return $"{Tag}${CurrentIterations}${Convert.ToHexString(salt)}${Convert.ToHexString(derived)}";
    }

    public static bool Verify(string password, string? stored)
    {
        if (string.IsNullOrEmpty(password) || string.IsNullOrEmpty(stored)) return false;
        if (IsLegacy(stored))
            return CryptographicOperations.FixedTimeEquals(Encoding.ASCII.GetBytes(LegacyHash(password)), Encoding.ASCII.GetBytes(stored.ToUpperInvariant()));

        var parts = stored.Split('$');
        if (parts.Length != 4 || parts[0] != Tag || !int.TryParse(parts[1], out int iterations) ||
            iterations < MinIterations || iterations > MaxIterations) return false;
        try
        {
            byte[] salt = Convert.FromHexString(parts[2]);
            byte[] expected = Convert.FromHexString(parts[3]);
            if (salt.Length < 8 || expected.Length != KeyBytes) return false;
            byte[] actual = Rfc2898DeriveBytes.Pbkdf2(password, salt, iterations, HashAlgorithmName.SHA256, KeyBytes);
            return CryptographicOperations.FixedTimeEquals(actual, expected);
        }
        catch (FormatException) { return false; }
    }

    public static bool NeedsUpgrade(string? stored)
    {
        if (string.IsNullOrEmpty(stored) || IsLegacy(stored)) return !string.IsNullOrEmpty(stored);
        var parts = stored.Split('$');
        return parts.Length != 4 || parts[0] != Tag || !int.TryParse(parts[1], out int iterations) || iterations < CurrentIterations;
    }

    private static bool IsLegacy(string stored) => stored.Length == 16 && stored.All(Uri.IsHexDigit);

    // Exact compatibility implementation of modUsers.HashPassword for old workbook accounts.
    private static string LegacyHash(string plainText)
    {
        string salted = "IMS#2026|" + plainText;
        double h1 = 5381, h2 = 52711;
        for (int i = 1; i <= salted.Length; i++)
        {
            int ch = salted[i - 1];
            if (ch > 32767) ch -= 65536; // AscW returns signed 16-bit values.
            h1 = PositiveMod(h1 * 33 + ch, 1_000_000_007d);
            h2 = PositiveMod(h2 * 131 + ch * i, 998_244_353d);
        }
        return ((uint)(long)h1).ToString("X8") + ((uint)(long)h2).ToString("X8");
    }

    private static double PositiveMod(double value, double divisor)
    {
        double result = value - Math.Floor(value / divisor) * divisor;
        return result < 0 ? result + divisor : result;
    }

    public static string? PasswordPolicyError(string password, string username)
    {
        if (password.Length < 10) return "Use at least 10 characters for a new password.";
        if (password.Length > 128) return "The password cannot be longer than 128 characters.";
        if (username.Length >= 3 && password.Contains(username, StringComparison.OrdinalIgnoreCase))
            return "The password must not contain the username.";
        string lower = password.ToLowerInvariant();
        string[] common = ["password", "password1", "password12", "password123", "password1234", "passw0rd123",
            "p@ssw0rd123", "p@ssword123", "1234567890", "12345678910", "0123456789", "123456789a",
            "qwertyuiop", "qwerty1234", "qwerty12345", "qwerty123456", "1q2w3e4r5t", "qazwsxedc1",
            "zxcvbnm123", "abcdefghij", "abc1234567", "abcd123456", "iloveyou12", "letmein123",
            "welcome123", "welcome1234", "changeme12", "changeme123", "administrator", "administrator1",
            "admin12345", "admin123456", "inventory1", "inventory12", "inventory123", "ims1234567", "ims12345678",
            "11111111111", "1111111111", "0000000000"];
        if (common.Contains(lower, StringComparer.Ordinal)) return "That password is too common. Choose a different passphrase.";
        if (password.Distinct().Count() < 5) return "That password is too repetitive. Use a more varied passphrase.";
        int classes = (password.Any(char.IsLower) ? 1 : 0) + (password.Any(char.IsUpper) ? 1 : 0) +
                      (password.Any(char.IsDigit) ? 1 : 0) + (password.Any(c => !char.IsLetterOrDigit(c)) ? 1 : 0);
        if (classes < 3 && password.Length < 16)
            return "Use at least three of lowercase, uppercase, numbers and symbols, or use a passphrase of 16+ characters.";
        return null;
    }
}
