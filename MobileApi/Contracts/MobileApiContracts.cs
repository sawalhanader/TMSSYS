using System.Text.Json.Serialization;

namespace TMSSYS.MobileApi.Contracts;

/// <summary>Credentials or a one-time code used to authenticate a mobile user.</summary>
public sealed record MobileLoginRequest
{
    /// <summary>The TMS account name or numeric user ID.</summary>
    public string? Username { get; init; }

    /// <summary>The password for the TMS account.</summary>
    public string? Password { get; init; }

    /// <summary>An optional one-time mobile login code.</summary>
    public int? Code { get; init; }
}

/// <summary>Authentication result formatted for the Routico mobile client.</summary>
public sealed record MobileLoginResponse(
    [property: JsonPropertyName("accesstoken")] string AccessToken,
    [property: JsonPropertyName("error")] string Error,
    [property: JsonPropertyName("userid")] int UserId,
    [property: JsonPropertyName("success")] bool Success);

/// <summary>OneSignal device information to associate with the authenticated user.</summary>
public sealed record RegisterMobileDeviceRequest
{
    /// <summary>The OneSignal subscription identifier.</summary>
    public string? OneSignalId { get; init; }

    /// <summary>The mobile operating system name.</summary>
    public string? DeviceOs { get; init; }
}

/// <summary>Result of registering a mobile push-notification device.</summary>
public sealed record RegisterMobileDeviceResponse(bool Success, string Message);

/// <summary>One employee returned by a mobile search, including both English and Arabic names.</summary>
public sealed record MobileEmployeeResponse(
    int Id,
    [property: JsonPropertyName("employment_number")] string? EmploymentNumber,
    string? Name,
    [property: JsonPropertyName("arabic_name")] string? ArabicName,
    string? Street,
    string? Area,
    string? Governorate,
    double? Longitude,
    double? Latitude);

/// <summary>Pagination metadata for an employee search response.</summary>
public sealed record MobilePaginationResponse(int Page, int PageSize, int TotalRecords, int TotalPages);

/// <summary>A page of employee search results.</summary>
public sealed record MobileEmployeePageResponse(
    IReadOnlyList<MobileEmployeeResponse> Data,
    MobilePaginationResponse Pagination);

/// <summary>A driver's assigned order in the mobile daily orders list.</summary>
public sealed record MobileDispatchOrderResponse(
    [property: JsonPropertyName("Id")] long Id,
    [property: JsonPropertyName("dateTime")] string? DateTime,
    [property: JsonPropertyName("createdBy")] int CreatedBy,
    [property: JsonPropertyName("notified")] bool Notified,
    [property: JsonPropertyName("notes")] string Notes,
    [property: JsonPropertyName("vlinkid")] long? VehicleLinkId,
    [property: JsonPropertyName("time")] string? Time,
    [property: JsonPropertyName("pickup_time")] string? PickupTime,
    [property: JsonPropertyName("end_time")] string? EndTime,
    [property: JsonPropertyName("startkm")] int? StartKm,
    [property: JsonPropertyName("endkm")] int? EndKm,
    [property: JsonPropertyName("vehicle_plate")] string? VehiclePlate,
    [property: JsonPropertyName("CreatedByName")] string CreatedByName,
    [property: JsonPropertyName("RelatedUserNames")] string RelatedUserNames,
    [property: JsonPropertyName("RelatedEmployeeNames")] string RelatedEmployeeNames);

/// <summary>A driver associated with a dispatch order.</summary>
public sealed record MobileOrderDriverResponse(int? Id, string? Name);

/// <summary>A vehicle associated with a dispatch order.</summary>
public sealed record MobileOrderVehicleResponse(
    string? Plate,
    [property: JsonPropertyName("plate_display")] string? PlateDisplay);

/// <summary>An employee waypoint assigned to a dispatch order.</summary>
public sealed record MobileOrderEmployeeResponse(
    [property: JsonPropertyName("assignment_id")] long AssignmentId,
    [property: JsonPropertyName("employee_id")] int? EmployeeId,
    int? Id,
    bool Dropoff,
    [property: JsonPropertyName("employment_number")] string? EmploymentNumber,
    string? Name,
    string? Street,
    string? Area,
    string? Governorate,
    double? Longitude,
    double? Latitude);

/// <summary>Order details and assigned waypoints for mobile navigation.</summary>
public sealed record MobileOrderResponse(
    long Id,
    [property: JsonPropertyName("datetime")] string? DateTime,
    [property: JsonPropertyName("created_by")] int? CreatedBy,
    bool Notified,
    string? Notes,
    [property: JsonPropertyName("vlink_id")] long? VehicleLinkId,
    [property: JsonPropertyName("time")] string? Time,
    [property: JsonPropertyName("pickup_time")] string? PickupTime,
    [property: JsonPropertyName("end_time")] string? EndTime,
    [property: JsonPropertyName("start_km")] int? StartKm,
    [property: JsonPropertyName("end_km")] int? EndKm,
    [property: JsonPropertyName("created_by_name")] string? CreatedByName,
    MobileOrderDriverResponse? Driver,
    MobileOrderVehicleResponse Vehicle,
    IReadOnlyList<MobileOrderEmployeeResponse> Employees);

/// <summary>Odometer values to update for an assigned order.</summary>
public sealed record UpdateOrderKilometersRequest
{
    /// <summary>The order's starting odometer reading.</summary>
    public int? StartKm { get; init; }

    /// <summary>The order's ending odometer reading.</summary>
    public int? EndKm { get; init; }
}

/// <summary>A notification belonging to a TMS user.</summary>
public sealed record MobileNotificationResponse(
    [property: JsonPropertyName("Id")] int Id,
    [property: JsonPropertyName("user")] int User,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("order")] int Order,
    [property: JsonPropertyName("datetime")] string DateTime);

/// <summary>Request to generate a one-time login code for a TMS user.</summary>
public sealed record GenerateMobileLoginCodeRequest
{
    /// <summary>The TMS administrator's account name or numeric user ID.</summary>
    [JsonPropertyName("admin_username")]
    public string? AdminUsername { get; init; }

    /// <summary>The TMS administrator's password.</summary>
    [JsonPropertyName("admin_password")]
    public string? AdminPassword { get; init; }

    /// <summary>The ID of the TMS account receiving the code.</summary>
    [JsonPropertyName("user_id")]
    public int UserId { get; init; }
}

/// <summary>Newly generated one-time login code and its database identifier.</summary>
public sealed record GenerateMobileLoginCodeResponse(bool Success, int Code, int Id);

/// <summary>Request to check whether a one-time login code was consumed.</summary>
public sealed record CheckMobileLoginCodeRequest
{
    /// <summary>The TMS administrator's account name or numeric user ID.</summary>
    [JsonPropertyName("admin_username")]
    public string? AdminUsername { get; init; }

    /// <summary>The TMS administrator's password.</summary>
    [JsonPropertyName("admin_password")]
    public string? AdminPassword { get; init; }

    /// <summary>The database ID of the login code to inspect.</summary>
    [JsonPropertyName("login_code_id")]
    public int LoginCodeId { get; init; }
}

/// <summary>Whether a one-time login code has already been used.</summary>
public sealed record CheckMobileLoginCodeResponse(bool IsUsed);
