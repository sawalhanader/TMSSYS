using System.Globalization;
using Microsoft.AspNetCore.Http.HttpResults;
using Microsoft.AspNetCore.RateLimiting;
using TMSSYS.MobileApi.Contracts;
using TMSSYS.MobileApi.Security;
using TMSSYS.MobileApi.Services;

namespace TMSSYS.MobileApi;

internal static class MobileApiEndpoints
{
    public static void MapMobileApiEndpoints(this WebApplication app)
    {
        var api = app.MapGroup("/api");

        api.MapPost("/login", async Task<Results<Ok<MobileLoginResponse>, ProblemHttpResult>>(
            MobileLoginRequest request,
            IMobileApiService service,
            IMobileTokenService tokens,
            CancellationToken cancellationToken) =>
        {
            if (request.Code.GetValueOrDefault() <= 0 &&
                (string.IsNullOrWhiteSpace(request.Username) || string.IsNullOrEmpty(request.Password)))
                return TypedResults.Problem(
                    title: "Invalid login request",
                    detail: "Provide username and password or a login code.",
                    statusCode: StatusCodes.Status400BadRequest);
            if (request.Code.GetValueOrDefault() <= 0 &&
                (request.Username!.Trim().Length > 100 || request.Password!.Length > 50))
                return TypedResults.Problem(
                    title: "Invalid login request",
                    detail: "Username or password exceeds the supported length.",
                    statusCode: StatusCodes.Status400BadRequest);

            var user = request.Code.GetValueOrDefault() > 0
                ? await service.ConsumeLoginCodeAsync(request.Code!.Value, cancellationToken)
                : await service.ValidatePasswordAsync(
                    request.Username!.Trim(),
                    request.Password!,
                    cancellationToken);

            if (user is null)
                return TypedResults.Problem(
                    title: "Authentication failed",
                    detail: "The username, password, or login code is invalid.",
                    statusCode: StatusCodes.Status401Unauthorized);

            string accessToken;
            try
            {
                accessToken = tokens.CreateToken(user.Id, user.Role);
            }
            catch (InvalidOperationException)
            {
                return TypedResults.Problem(
                    title: "Mobile authentication is not configured",
                    detail: "Set the secret environment setting JWT_SECRET.",
                    statusCode: StatusCodes.Status503ServiceUnavailable);
            }

            return TypedResults.Ok(new MobileLoginResponse(
                accessToken,
                string.Empty,
                user.Id,
                true));
        })
        .WithName("MobileLogin")
        .WithSummary("Authenticate a mobile user")
        .WithDescription("Only dbo.userr accounts with permission 6 (Mobile Driver) can sign in. Supports a driver password or a valid one-time login code.")
        .Produces<MobileLoginResponse>(StatusCodes.Status200OK)
        .ProducesProblem(StatusCodes.Status400BadRequest)
        .ProducesProblem(StatusCodes.Status401Unauthorized)
        .Produces(StatusCodes.Status429TooManyRequests)
        .RequireRateLimiting("mobile-login");

        api.MapPost("/registerdevice", async Task<Results<Ok<RegisterMobileDeviceResponse>, ProblemHttpResult>>(
            HttpContext context,
            int? userid,
            RegisterMobileDeviceRequest request,
            IMobileApiService service,
            IMobileTokenService tokens,
            CancellationToken cancellationToken) =>
        {
            var user = await AuthenticateAsync(context, service, tokens, cancellationToken);
            if (user is null)
                return UnauthorizedProblem();

            var uidProblem = ValidateRequestedUserId(userid?.ToString(CultureInfo.InvariantCulture), user.Id);
            if (uidProblem is not null)
                return uidProblem;
            if (string.IsNullOrWhiteSpace(request.OneSignalId) || string.IsNullOrWhiteSpace(request.DeviceOs))
                return BadRequestProblem("OneSignal ID and device OS are required.");
            if (request.OneSignalId.Length > 256 || request.DeviceOs.Length > 20)
                return BadRequestProblem("The device registration values exceed the supported length.");

            await service.RegisterDeviceAsync(
                user.Id,
                request.OneSignalId.Trim(),
                request.DeviceOs.Trim(),
                cancellationToken);
            return TypedResults.Ok(new RegisterMobileDeviceResponse(true, "Device registered successfully."));
        })
        .WithName("RegisterMobileDevice")
        .WithSummary("Register or refresh a mobile push device")
        .WithDescription("Registers the authenticated TMS user's OneSignal device without accepting a different user ID.")
        .Produces<RegisterMobileDeviceResponse>(StatusCodes.Status200OK)
        .ProducesProblem(StatusCodes.Status400BadRequest)
        .ProducesProblem(StatusCodes.Status401Unauthorized)
        .ProducesProblem(StatusCodes.Status403Forbidden);

        api.MapGet("/getemployees", async Task<Results<Ok<MobileEmployeePageResponse>, ProblemHttpResult>>(
            HttpContext context,
            int? id,
            string? q,
            string? search,
            int? page,
            int? pageSize,
            IMobileApiService service,
            IMobileTokenService tokens,
            CancellationToken cancellationToken) =>
        {
            if (await AuthenticateAsync(context, service, tokens, cancellationToken) is null)
                return UnauthorizedProblem();
            var actualPage = page ?? 1;
            var actualPageSize = pageSize ?? 50;
            if (id is <= 0 || actualPage < 1 || actualPageSize < 1 || actualPageSize > 100)
                return BadRequestProblem("Employee ID and pagination values must be valid.");

            var results = await service.GetEmployeesAsync(
                id,
                string.IsNullOrWhiteSpace(search) ? q : search,
                actualPage,
                actualPageSize,
                cancellationToken);
            return TypedResults.Ok(results);
        })
        .WithName("GetMobileEmployees")
        .WithSummary("Search employees for mobile navigation")
        .WithDescription("Searches English and Arabic employee names and returns paged geographic addresses from the shared TMS database.")
        .Produces<MobileEmployeePageResponse>(StatusCodes.Status200OK)
        .ProducesProblem(StatusCodes.Status400BadRequest)
        .ProducesProblem(StatusCodes.Status401Unauthorized);

        api.MapGet("/getordersapp", async Task<Results<Ok<IReadOnlyList<MobileDispatchOrderResponse>>, ProblemHttpResult>>(
            HttpContext context,
            string? uid,
            string? date,
            IMobileApiService service,
            IMobileTokenService tokens,
            CancellationToken cancellationToken) =>
        {
            var user = await AuthenticateAsync(context, service, tokens, cancellationToken);
            if (user is null)
                return UnauthorizedProblem();
            var uidProblem = ValidateRequestedUserId(uid, user.Id);
            if (uidProblem is not null)
                return uidProblem;
            if (!DateOnly.TryParseExact(date, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var selectedDate))
                return BadRequestProblem("Date is required in yyyy-MM-dd format.");

            return TypedResults.Ok(await service.GetDispatchOrdersAsync(user.Id, selectedDate, cancellationToken));
        })
        .WithName("GetMobileDispatchOrders")
        .WithSummary("Get a driver's orders for a day")
        .WithDescription("Returns assigned orders with movement and pickup times, both odometer readings, vehicle, sender, notes, and crew for the requested date.")
        .Produces<IReadOnlyList<MobileDispatchOrderResponse>>(StatusCodes.Status200OK)
        .ProducesProblem(StatusCodes.Status400BadRequest)
        .ProducesProblem(StatusCodes.Status401Unauthorized)
        .ProducesProblem(StatusCodes.Status403Forbidden);

        api.MapGet("/getorders", async Task<Results<Ok<IReadOnlyList<MobileOrderResponse>>, ProblemHttpResult>>(
            HttpContext context,
            string? id,
            string? orderId,
            string? uid,
            string? startDate,
            string? endDate,
            string? search,
            IMobileApiService service,
            IMobileTokenService tokens,
            CancellationToken cancellationToken) =>
        {
            var user = await AuthenticateAsync(context, service, tokens, cancellationToken);
            if (user is null)
                return UnauthorizedProblem();
            var uidProblem = ValidateRequestedUserId(uid, user.Id);
            if (uidProblem is not null)
                return uidProblem;

            var idText = string.IsNullOrWhiteSpace(id) ? orderId : id;
            long? parsedOrderId = null;
            if (!string.IsNullOrWhiteSpace(idText))
            {
                if (!long.TryParse(idText, NumberStyles.None, CultureInfo.InvariantCulture, out var value) || value <= 0)
                    return BadRequestProblem("Order ID must be a positive integer.");
                parsedOrderId = value;
            }

            if (!TryParseOptionalDate(startDate, out var parsedStartDate) ||
                !TryParseOptionalDate(endDate, out var parsedEndDate))
                return BadRequestProblem("Date filters must use yyyy-MM-dd format.");
            if (parsedStartDate.HasValue && parsedEndDate.HasValue && parsedStartDate > parsedEndDate)
                return BadRequestProblem("startDate must not be after endDate.");

            return TypedResults.Ok(await service.GetOrdersAsync(
                user.Id,
                parsedOrderId,
                parsedStartDate,
                parsedEndDate,
                search,
                cancellationToken));
        })
        .WithName("GetMobileOrders")
        .WithSummary("Get dispatch order details")
        .WithDescription("Returns assigned order details including sender, vehicle, movement/pickup/end times, start/end kilometers, notes, and crew waypoints. Supports id or orderId plus date and text filters.")
        .Produces<IReadOnlyList<MobileOrderResponse>>(StatusCodes.Status200OK)
        .ProducesProblem(StatusCodes.Status400BadRequest)
        .ProducesProblem(StatusCodes.Status401Unauthorized)
        .ProducesProblem(StatusCodes.Status403Forbidden);

        api.MapPost("/push", async Task<Results<Ok<RegisterMobileDeviceResponse>, ProblemHttpResult>>(
            HttpContext context,
            string? orderId,
            string? uid,
            UpdateOrderKilometersRequest request,
            IMobileApiService service,
            IMobileTokenService tokens,
            CancellationToken cancellationToken) =>
        {
            var user = await AuthenticateAsync(context, service, tokens, cancellationToken);
            if (user is null)
                return UnauthorizedProblem();
            var uidProblem = ValidateRequestedUserId(uid, user.Id);
            if (uidProblem is not null)
                return uidProblem;
            if (!long.TryParse(orderId, NumberStyles.None, CultureInfo.InvariantCulture, out var parsedOrderId) ||
                parsedOrderId <= 0 ||
                (!request.StartKm.HasValue && !request.EndKm.HasValue) ||
                request.StartKm < 0 ||
                request.EndKm < 0)
                return BadRequestProblem("Provide a valid orderId and at least one non-negative kilometer value.");

            if (!await service.UpdateOrderKilometersAsync(
                user.Id,
                parsedOrderId,
                request.StartKm,
                request.EndKm,
                cancellationToken))
                return TypedResults.Problem(
                    title: "Order not found",
                    detail: "The order is not assigned to the authenticated user.",
                    statusCode: StatusCodes.Status404NotFound);

            return TypedResults.Ok(new RegisterMobileDeviceResponse(true, "Order kilometers updated."));
        })
        .WithName("UpdateMobileOrderKilometers")
        .WithSummary("Update order odometer readings")
        .WithDescription("Updates startKM and/or endKM only when the order is assigned to the authenticated TMS user.")
        .Produces<RegisterMobileDeviceResponse>(StatusCodes.Status200OK)
        .ProducesProblem(StatusCodes.Status400BadRequest)
        .ProducesProblem(StatusCodes.Status401Unauthorized)
        .ProducesProblem(StatusCodes.Status403Forbidden)
        .ProducesProblem(StatusCodes.Status404NotFound);

        api.MapGet("/notifications", async Task<Results<Ok<IReadOnlyList<MobileNotificationResponse>>, ProblemHttpResult>>(
            HttpContext context,
            string? uid,
            IMobileApiService service,
            IMobileTokenService tokens,
            CancellationToken cancellationToken) =>
        {
            var user = await AuthenticateAsync(context, service, tokens, cancellationToken);
            if (user is null)
                return UnauthorizedProblem();
            var uidProblem = ValidateRequestedUserId(uid, user.Id);
            if (uidProblem is not null)
                return uidProblem;

            return TypedResults.Ok(await service.GetNotificationsAsync(user.Id, cancellationToken));
        })
        .WithName("GetMobileNotifications")
        .WithSummary("Get notifications for the authenticated TMS user")
        .WithDescription("Returns notifications newest-first from the shared TMS database.")
        .Produces<IReadOnlyList<MobileNotificationResponse>>(StatusCodes.Status200OK)
        .ProducesProblem(StatusCodes.Status401Unauthorized)
        .ProducesProblem(StatusCodes.Status403Forbidden);

        api.MapPost("/generatelogincode", async Task<Results<Ok<GenerateMobileLoginCodeResponse>, ProblemHttpResult>>(
            GenerateMobileLoginCodeRequest request,
            IMobileApiService service,
            CancellationToken cancellationToken) =>
        {
            if (string.IsNullOrWhiteSpace(request.AdminUsername) ||
                string.IsNullOrEmpty(request.AdminPassword) ||
                request.AdminUsername.Length > 100 ||
                request.AdminPassword.Length > 50)
                return BadRequestProblem("A valid TMS administrator username and password are required.");
            var admin = await service.ValidateAdministratorAsync(
                request.AdminUsername.Trim(),
                request.AdminPassword,
                cancellationToken);
            if (admin is null)
                return UnauthorizedProblem();
            if (request.UserId <= 0)
                return BadRequestProblem("user_id must be a positive TMS user ID.");

            var generated = await service.GenerateLoginCodeAsync(request.UserId, cancellationToken);
            return generated is null
                ? TypedResults.Problem(
                    title: "Mobile driver not found",
                    detail: "No mobile-driver dbo.userr account has the requested ID.",
                    statusCode: StatusCodes.Status404NotFound)
                : TypedResults.Ok(new GenerateMobileLoginCodeResponse(true, generated.Value.Code, generated.Value.Id));
        })
        .WithName("GenerateMobileLoginCode")
        .WithSummary("Generate a one-time mobile login code")
        .WithDescription("A TMS administrator can generate a three-minute, one-use code for a mobile-driver account. The code is returned to the administrator for secure delivery; no SMS provider is configured.")
        .Produces<GenerateMobileLoginCodeResponse>(StatusCodes.Status200OK)
        .ProducesProblem(StatusCodes.Status400BadRequest)
        .ProducesProblem(StatusCodes.Status401Unauthorized)
        .ProducesProblem(StatusCodes.Status404NotFound)
        .Produces(StatusCodes.Status429TooManyRequests)
        .RequireRateLimiting("mobile-code-admin");

        api.MapPost("/checklogincode", async Task<Results<Ok<CheckMobileLoginCodeResponse>, ProblemHttpResult>>(
            CheckMobileLoginCodeRequest request,
            IMobileApiService service,
            CancellationToken cancellationToken) =>
        {
            if (string.IsNullOrWhiteSpace(request.AdminUsername) ||
                string.IsNullOrEmpty(request.AdminPassword) ||
                request.AdminUsername.Length > 100 ||
                request.AdminPassword.Length > 50)
                return BadRequestProblem("A valid TMS administrator username and password are required.");
            var admin = await service.ValidateAdministratorAsync(
                request.AdminUsername.Trim(),
                request.AdminPassword,
                cancellationToken);
            if (admin is null)
                return UnauthorizedProblem();
            if (request.LoginCodeId <= 0)
                return BadRequestProblem("login_code_id must be a positive integer.");

            var isUsed = await service.IsLoginCodeUsedAsync(request.LoginCodeId, cancellationToken);
            return isUsed.HasValue
                ? TypedResults.Ok(new CheckMobileLoginCodeResponse(isUsed.Value))
                : TypedResults.Problem(
                    title: "Login code not found",
                    detail: "No login code has the requested ID.",
                    statusCode: StatusCodes.Status404NotFound);
        })
        .WithName("CheckMobileLoginCode")
        .WithSummary("Check whether a mobile login code was consumed")
        .WithDescription("Only TMS administrators can inspect a login code's used state.")
        .Produces<CheckMobileLoginCodeResponse>(StatusCodes.Status200OK)
        .ProducesProblem(StatusCodes.Status400BadRequest)
        .ProducesProblem(StatusCodes.Status401Unauthorized)
        .ProducesProblem(StatusCodes.Status404NotFound)
        .Produces(StatusCodes.Status429TooManyRequests)
        .RequireRateLimiting("mobile-code-admin");

        app.MapGet("/psdjt197648.txt", (IConfiguration configuration) =>
        {
            var token = configuration["ROUTICO_MOBILE_MAP_TOKEN"];
            return string.IsNullOrWhiteSpace(token)
                ? (IResult)TypedResults.Problem(
                    title: "Mobile map token is not configured",
                    detail: "Set the secret environment setting ROUTICO_MOBILE_MAP_TOKEN.",
                    statusCode: StatusCodes.Status503ServiceUnavailable)
                : TypedResults.Text(token.Trim(), "text/plain; charset=utf-8");
        })
        .WithName("GetMobileMapToken")
        .WithSummary("Return the mobile map SDK token")
        .WithDescription("Returns the map SDK token from the ROUTICO_MOBILE_MAP_TOKEN deployment secret; the token is not stored in source.");
    }

    private static async Task<TmsMobileUser?> AuthenticateAsync(
        HttpContext context,
        IMobileApiService service,
        IMobileTokenService tokens,
        CancellationToken cancellationToken)
    {
        var authorization = context.Request.Headers["Authorization"].ToString().Trim();
        var token = authorization.StartsWith("Bearer ", StringComparison.OrdinalIgnoreCase)
            ? authorization["Bearer ".Length..].Trim()
            : authorization;
        if (!tokens.TryGetUserId(token, out var userId))
            return null;
        var user = await service.GetTmsUserAsync(userId, cancellationToken);
        return user?.Role == MobileApiRoles.Driver ? user : null;
    }

    private static ProblemHttpResult? ValidateRequestedUserId(string? requestedUserId, int authenticatedUserId)
    {
        if (string.IsNullOrWhiteSpace(requestedUserId))
            return null;
        if (!int.TryParse(requestedUserId, NumberStyles.None, CultureInfo.InvariantCulture, out var requestedId) ||
            requestedId <= 0)
            return BadRequestProblem("The requested user ID must be a positive integer.");
        return requestedId == authenticatedUserId ? null : ForbiddenProblem();
    }

    private static bool TryParseOptionalDate(string? value, out DateOnly? date)
    {
        date = null;
        if (string.IsNullOrWhiteSpace(value))
            return true;
        if (!DateOnly.TryParseExact(value, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsed))
            return false;
        date = parsed;
        return true;
    }

    private static ProblemHttpResult UnauthorizedProblem() =>
        TypedResults.Problem(
            title: "Unauthorized",
            detail: "A valid mobile bearer token is required.",
            statusCode: StatusCodes.Status401Unauthorized);

    private static ProblemHttpResult ForbiddenProblem() =>
        TypedResults.Problem(
            title: "Forbidden",
            detail: "The authenticated TMS account is not permitted to perform this operation.",
            statusCode: StatusCodes.Status403Forbidden);

    private static ProblemHttpResult BadRequestProblem(string detail) =>
        TypedResults.Problem(
            title: "Invalid request",
            detail: detail,
            statusCode: StatusCodes.Status400BadRequest);
}
