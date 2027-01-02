using Microsoft.AspNetCore.Diagnostics;
using Microsoft.AspNetCore.Mvc;

namespace TMSSYS.MobileApi.Middleware;

internal sealed class MobileApiExceptionHandler(ILogger<MobileApiExceptionHandler> logger) : IExceptionHandler
{
    public async ValueTask<bool> TryHandleAsync(
        HttpContext httpContext,
        Exception exception,
        CancellationToken cancellationToken)
    {
        logger.LogError(exception, "Mobile API request failed for {Path}", httpContext.Request.Path);
        var (status, title, detail) = exception switch
        {
            InvalidOperationException => (
                StatusCodes.Status503ServiceUnavailable,
                "Service is temporarily unavailable.",
                "Required server configuration is missing or unavailable."),
            Microsoft.Data.SqlClient.SqlException => (
                StatusCodes.Status503ServiceUnavailable,
                "Database request could not be completed.",
                "Please retry shortly or contact the TMS administrator."),
            _ => (
                StatusCodes.Status503ServiceUnavailable,
                "The request could not be completed.",
                "Please retry shortly or contact the TMS administrator.")
        };
        httpContext.Response.StatusCode = status;
        httpContext.Response.ContentType = "application/problem+json";
        await httpContext.Response.WriteAsJsonAsync(new ProblemDetails
        {
            Status = status,
            Title = title,
            Detail = detail,
            Instance = httpContext.Request.Path
        }, cancellationToken);
        return true;
    }
}
