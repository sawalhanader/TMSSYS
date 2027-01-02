namespace TMSSYS.MobileApi.Security;

internal interface IMobileTokenService
{
    string CreateToken(int userId, int role);
    bool TryGetUserId(string token, out int userId);
}
