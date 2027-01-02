using TMSSYS.MobileApi.Contracts;

namespace TMSSYS.MobileApi.Services;

internal sealed record TmsMobileUser(int Id, int Role, string Name);

internal static class MobileApiRoles
{
    public const int Administrator = 3;
    public const int Driver = 6;
}

internal interface IMobileApiService
{
    Task<TmsMobileUser?> ValidatePasswordAsync(string loginValue, string password, CancellationToken cancellationToken);
    Task<TmsMobileUser?> ValidateAdministratorAsync(string loginValue, string password, CancellationToken cancellationToken);
    Task<TmsMobileUser?> ConsumeLoginCodeAsync(int code, CancellationToken cancellationToken);
    Task<TmsMobileUser?> GetTmsUserAsync(int userId, CancellationToken cancellationToken);
    Task<(int Code, int Id)?> GenerateLoginCodeAsync(int userId, CancellationToken cancellationToken);
    Task<bool?> IsLoginCodeUsedAsync(int loginCodeId, CancellationToken cancellationToken);
    Task<MobileEmployeePageResponse> GetEmployeesAsync(
        int? employeeId,
        string? query,
        int page,
        int pageSize,
        CancellationToken cancellationToken);
    Task<IReadOnlyList<MobileDispatchOrderResponse>> GetDispatchOrdersAsync(
        int userId,
        DateOnly date,
        CancellationToken cancellationToken);
    Task<IReadOnlyList<MobileOrderResponse>> GetOrdersAsync(
        int userId,
        long? orderId,
        DateOnly? startDate,
        DateOnly? endDate,
        string? search,
        CancellationToken cancellationToken);
    Task<bool> UpdateOrderKilometersAsync(
        int userId,
        long orderId,
        int? startKm,
        int? endKm,
        CancellationToken cancellationToken);
    Task<bool> RegisterDeviceAsync(
        int userId,
        string oneSignalId,
        string deviceOs,
        CancellationToken cancellationToken);
    Task<IReadOnlyList<MobileNotificationResponse>> GetNotificationsAsync(
        int userId,
        CancellationToken cancellationToken);
}
