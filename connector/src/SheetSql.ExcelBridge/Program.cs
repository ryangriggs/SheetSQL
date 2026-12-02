using System.Net;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Server.Kestrel.Core;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using SheetSql.ExcelBridge;

var builder = WebApplication.CreateSlimBuilder(args);
builder.WebHost.ConfigureKestrel(options =>
{
    options.AddServerHeader = false;
    options.Limits.MaxRequestBodySize = BridgeProtocol.MaxRequestBytes;
    options.Limits.RequestHeadersTimeout = TimeSpan.FromSeconds(5);
    options.Limits.KeepAliveTimeout = TimeSpan.FromSeconds(30);
    options.Listen(IPAddress.Loopback, BridgeProtocol.Port, listen =>
    {
        listen.Protocols = HttpProtocols.Http1;
    });
});
builder.Services.AddSingleton(TimeProvider.System);
builder.Services.AddSingleton<PairingService>();
builder.Services.ConfigureHttpJsonOptions(options =>
{
    options.SerializerOptions.PropertyNamingPolicy = System.Text.Json.JsonNamingPolicy.CamelCase;
});

var app = builder.Build();
var pairing = app.Services.GetRequiredService<PairingService>();

app.UseExceptionHandler(errorApp => errorApp.Run(async context =>
{
    context.Response.StatusCode = StatusCodes.Status500InternalServerError;
    await context.Response.WriteAsJsonAsync(new ErrorResponse(
        BridgeProtocol.Version,
        new ApiError("internal_error", "The connector could not complete the request.")));
}));
app.UseStatusCodePages(async statusContext =>
{
    var response = statusContext.HttpContext.Response;
    await response.WriteAsJsonAsync(new ErrorResponse(
        BridgeProtocol.Version,
        new ApiError($"http_{response.StatusCode}", "The connector rejected the request.")));
});
app.Use(async (context, next) =>
{
    context.Response.Headers.CacheControl = "no-store";
    context.Response.Headers.XContentTypeOptions = "nosniff";
    await next(context);
});

app.MapMethods("/v1/health", ["OPTIONS"], (HttpContext context) =>
    Preflight(context, "GET, OPTIONS", allowAuthorization: false));

app.MapGet("/v1/health", (HttpContext context) =>
{
    if (context.Request.Headers.ContainsKey("Origin"))
    {
        if (!TryRequestOrigin(context, out var origin))
        {
            return Error(400, "invalid_origin", "A valid HTTP or HTTPS Origin header is required.");
        }

        AllowOrigin(context, origin, "GET, OPTIONS", allowAuthorization: false);
    }

    return Results.Json(new HealthResponse(
        BridgeProtocol.Version,
        BridgeProtocol.ConnectorVersion,
        pairing.InstanceId,
        "not-implemented"));
});

app.MapMethods("/v1/pair", ["OPTIONS"], (HttpContext context) =>
    Preflight(context, "POST, OPTIONS", allowAuthorization: false));

app.MapPost("/v1/pair", (HttpContext context, PairRequest request) =>
{
    if (!TryRequestOrigin(context, out var origin))
    {
        return Error(400, "invalid_origin", "A valid HTTP or HTTPS Origin header is required.");
    }

    AllowOrigin(context, origin, "POST, OPTIONS", allowAuthorization: false);
    if (!pairing.TryPair(request.Code, origin, out var result, out var failure))
    {
        return failure switch
        {
            PairingFailure.Expired => Error(410, "pairing_expired", "The pairing code expired. Restart the connector."),
            PairingFailure.AlreadyUsed => Error(409, "pairing_used", "The pairing code has already been used."),
            PairingFailure.Locked => Error(429, "pairing_locked", "Too many failed pairing attempts. Restart the connector."),
            _ => Error(401, "pairing_failed", "The pairing code is invalid.")
        };
    }

    return Results.Json(new PairResponse(
        BridgeProtocol.Version,
        pairing.InstanceId,
        "Bearer",
        result!.AccessToken,
        result.Session.ExpiresAt));
});

app.MapMethods("/v1/session", ["OPTIONS"], (HttpContext context) =>
    Preflight(context, "GET, OPTIONS", allowAuthorization: true));

app.MapGet("/v1/session", (HttpContext context) =>
{
    if (!TryRequestOrigin(context, out var origin))
    {
        return Error(400, "invalid_origin", "A valid HTTP or HTTPS Origin header is required.");
    }

    AllowOrigin(context, origin, "GET, OPTIONS", allowAuthorization: true);
    if (!BearerToken.TryParse(context.Request.Headers.Authorization, out var token)
        || !pairing.TryValidate(token, origin, out var session))
    {
        return Error(401, "invalid_session", "A valid paired session is required.");
    }

    return Results.Json(new SessionResponse(
        BridgeProtocol.Version,
        pairing.InstanceId,
        session!.Origin,
        session.ExpiresAt));
});

app.Lifetime.ApplicationStarted.Register(() =>
{
    Console.WriteLine($"SheetSQL Excel Bridge {BridgeProtocol.ConnectorVersion}");
    Console.WriteLine($"Listening on http://127.0.0.1:{BridgeProtocol.Port}");
    Console.WriteLine($"Pairing code: {pairing.PairingCode} (expires {pairing.PairingExpiresAt:O})");
    Console.WriteLine("Excel access is not implemented in this checkpoint.");
});

await app.RunAsync();

static IResult Preflight(HttpContext context, string methods, bool allowAuthorization)
{
    if (!TryRequestOrigin(context, out var origin))
    {
        return Error(400, "invalid_origin", "A valid HTTP or HTTPS Origin header is required.");
    }

    AllowOrigin(context, origin, methods, allowAuthorization);
    return Results.NoContent();
}

static bool TryRequestOrigin(HttpContext context, out string origin) =>
    OriginPolicy.TryNormalize(context.Request.Headers.Origin, out origin);

static void AllowOrigin(HttpContext context, string origin, string methods, bool allowAuthorization)
{
    var response = context.Response;
    response.Headers.AccessControlAllowOrigin = origin;
    response.Headers.Append("Vary", "Origin");
    response.Headers.AccessControlAllowMethods = methods;
    response.Headers.AccessControlAllowHeaders = allowAuthorization ? "Authorization" : "Content-Type";
    if (string.Equals(context.Request.Headers["Access-Control-Request-Private-Network"], "true", StringComparison.OrdinalIgnoreCase))
    {
        response.Headers["Access-Control-Allow-Private-Network"] = "true";
    }
}

static IResult Error(int status, string code, string message) =>
    Results.Json(
        new ErrorResponse(BridgeProtocol.Version, new ApiError(code, message)),
        statusCode: status);
