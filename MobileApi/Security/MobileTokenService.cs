using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.Extensions.Configuration;

namespace TMSSYS.MobileApi.Security;

internal sealed class MobileTokenService(IConfiguration configuration) : IMobileTokenService
{
    private const string Issuer = "routicoSC";
    private readonly string _secret = configuration["JWT_SECRET"] ?? string.Empty;

    public string CreateToken(int userId, int role)
    {
        if (string.IsNullOrWhiteSpace(_secret))
            throw new InvalidOperationException("The JWT_SECRET environment setting is required for mobile authentication.");

        var now = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
        var header = Base64UrlEncode(JsonSerializer.SerializeToUtf8Bytes(new
        {
            alg = "HS256",
            kid = "routico-mobile",
            typ = "JWT"
        }));
        var payload = Base64UrlEncode(JsonSerializer.SerializeToUtf8Bytes(new
        {
            sub = string.Empty,
            jti = Guid.NewGuid().ToString(),
            uid = userId.ToString(System.Globalization.CultureInfo.InvariantCulture),
            per = role,
            nbf = now,
            exp = now + (99999L * 60L * 60L),
            iat = now,
            iss = Issuer
        }));
        var unsignedToken = header + "." + payload;
        using var hmac = new HMACSHA256(Encoding.UTF8.GetBytes(_secret));
        var signature = Base64UrlEncode(hmac.ComputeHash(Encoding.ASCII.GetBytes(unsignedToken)));
        return unsignedToken + "." + signature;
    }

    public bool TryGetUserId(string token, out int userId)
    {
        userId = 0;
        if (string.IsNullOrWhiteSpace(_secret))
            return false;

        var parts = token.Split('.');
        if (parts.Length != 3)
            return false;

        try
        {
            using var header = JsonDocument.Parse(Base64UrlDecode(parts[0]));
            if (!header.RootElement.TryGetProperty("alg", out var algorithm) ||
                !string.Equals(algorithm.GetString(), "HS256", StringComparison.Ordinal))
                return false;

            var unsignedToken = parts[0] + "." + parts[1];
            using var hmac = new HMACSHA256(Encoding.UTF8.GetBytes(_secret));
            var expectedSignature = hmac.ComputeHash(Encoding.ASCII.GetBytes(unsignedToken));
            var suppliedSignature = Base64UrlDecode(parts[2]);
            if (suppliedSignature.Length != expectedSignature.Length ||
                !CryptographicOperations.FixedTimeEquals(suppliedSignature, expectedSignature))
                return false;

            using var payload = JsonDocument.Parse(Base64UrlDecode(parts[1]));
            var root = payload.RootElement;
            if (!root.TryGetProperty("iss", out var issuer) ||
                !string.Equals(issuer.GetString(), Issuer, StringComparison.Ordinal))
                return false;

            var now = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
            if (!root.TryGetProperty("exp", out var expiry) ||
                !expiry.TryGetInt64(out var expiresAt) ||
                expiresAt <= now)
                return false;

            if (root.TryGetProperty("nbf", out var notBefore) &&
                (!notBefore.TryGetInt64(out var validFrom) || validFrom > now))
                return false;

            if (!root.TryGetProperty("uid", out var uid))
                return false;

            return int.TryParse(uid.ValueKind == JsonValueKind.String ? uid.GetString() : uid.GetRawText(),
                System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture,
                out userId) && userId > 0;
        }
        catch (JsonException)
        {
            return false;
        }
        catch (FormatException)
        {
            return false;
        }
        catch (InvalidOperationException)
        {
            return false;
        }
    }

    private static string Base64UrlEncode(byte[] value) =>
        Convert.ToBase64String(value).TrimEnd('=').Replace('+', '-').Replace('/', '_');

    private static byte[] Base64UrlDecode(string value)
    {
        var base64 = value.Replace('-', '+').Replace('_', '/');
        base64 += (base64.Length % 4) switch
        {
            2 => "==",
            3 => "=",
            0 => string.Empty,
            _ => throw new FormatException("Invalid Base64URL value.")
        };
        return Convert.FromBase64String(base64);
    }
}
