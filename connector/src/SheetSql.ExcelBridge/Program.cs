using System.Net;
using System.Runtime.InteropServices;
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
builder.Services.AddSingleton<IConnectionApprovalPrompt, WindowsConnectionApprovalPrompt>();
builder.Services.AddSingleton<ConnectionApprovalService>();
builder.Services.AddSingleton<StaDispatcher>();
builder.Services.AddSingleton<IExcelDiscoverySource, RotExcelDiscoverySource>();
builder.Services.AddSingleton<ExcelDiscoveryService>();
builder.Services.ConfigureHttpJsonOptions(options =>
{
    options.SerializerOptions.PropertyNamingPolicy = System.Text.Json.JsonNamingPolicy.CamelCase;
});

var app = builder.Build();
var pairing = app.Services.GetRequiredService<PairingService>();
var approvals = app.Services.GetRequiredService<ConnectionApprovalService>();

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
        "discovery-ready"));
});

app.MapMethods("/v1/pair", ["OPTIONS"], (HttpContext context) =>
    Preflight(context, "POST, OPTIONS", allowAuthorization: false));

app.MapMethods("/v1/pair/{requestId}", ["OPTIONS"], (HttpContext context) =>
    Preflight(context, "GET, OPTIONS", allowAuthorization: false));

app.MapPost("/v1/pair", (HttpContext context, PairRequest request) =>
{
    if (!TryRequestOrigin(context, out var origin))
    {
        return Error(400, "invalid_origin", "A valid HTTP or HTTPS Origin header is required.");
    }

    AllowOrigin(context, origin, "POST, OPTIONS", allowAuthorization: false);
    if (string.IsNullOrWhiteSpace(request.Code))
    {
        return ApprovalResult(approvals.Start(origin), pairing.InstanceId);
    }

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

app.MapGet("/v1/pair/{requestId}", (HttpContext context, string requestId) =>
{
    if (!TryRequestOrigin(context, out var origin))
    {
        return Error(400, "invalid_origin", "A valid HTTP or HTTPS Origin header is required.");
    }

    AllowOrigin(context, origin, "GET, OPTIONS", allowAuthorization: false);
    return ApprovalResult(approvals.Poll(requestId, origin), pairing.InstanceId);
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

app.MapMethods("/v1/workbooks", ["OPTIONS"], (HttpContext context) =>
    Preflight(context, "GET, OPTIONS", allowAuthorization: true));

app.MapGet("/v1/workbooks", async (HttpContext context, ExcelDiscoveryService discovery) =>
{
    if (!TryRequestOrigin(context, out var origin))
    {
        return Error(400, "invalid_origin", "A valid HTTP or HTTPS Origin header is required.");
    }

    AllowOrigin(context, origin, "GET, OPTIONS", allowAuthorization: true);
    if (!BearerToken.TryParse(context.Request.Headers.Authorization, out var token)
        || !pairing.TryValidate(token, origin, out _))
    {
        return Error(401, "invalid_session", "A valid paired session is required.");
    }

    try
    {
        var result = await discovery.DiscoverAsync(context.RequestAborted);
        return Results.Json(new WorkbooksResponse(
            BridgeProtocol.Version,
            pairing.InstanceId,
            result.Status,
            result.Workbooks));
    }
    catch (TimeoutException)
    {
        return Error(503, "excel_busy", "Excel did not respond in time. Finish editing or close modal dialogs, then retry.");
    }
    catch (ExcelDiscoveryLimitException)
    {
        return Error(413, "excel_discovery_limit", "Too many open workbooks or worksheets were found for this connector version.");
    }
    catch (COMException)
    {
        return Error(503, "excel_unavailable", "Open desktop Excel and at least one workbook, then retry.");
    }
});

app.MapMethods("/v1/workbooks/{workbookId}/snapshot", ["OPTIONS"], (HttpContext context) =>
    Preflight(context, "GET, POST, OPTIONS", allowAuthorization: true));

app.MapGet("/v1/workbooks/{workbookId}/snapshot", async (
    HttpContext context,
    string workbookId,
    ExcelDiscoveryService discovery) =>
{
    if (!TryRequestOrigin(context, out var origin))
    {
        return Error(400, "invalid_origin", "A valid HTTP or HTTPS Origin header is required.");
    }

    AllowOrigin(context, origin, "GET, OPTIONS", allowAuthorization: true);
    if (!BearerToken.TryParse(context.Request.Headers.Authorization, out var token)
        || !pairing.TryValidate(token, origin, out _))
    {
        return Error(401, "invalid_session", "A valid paired session is required.");
    }

    try
    {
        var worksheetIds = context.Request.Query["worksheetId"].Select(value => value ?? string.Empty).ToArray();
        var allowLargeSnapshot = bool.TryParse(context.Request.Query["allowLarge"], out var allowLarge) && allowLarge;
        var snapshot = await discovery.ReadSnapshotAsync(
            workbookId,
            worksheetIds,
            allowLargeSnapshot,
            cancellationToken: context.RequestAborted);
        return Results.Json(new WorkbookSnapshotResponse(
            BridgeProtocol.Version,
            pairing.InstanceId,
            snapshot.WorkbookId,
            snapshot.Name,
            snapshot.IsReadOnly,
            snapshot.DateSystem,
            snapshot.Worksheets));
    }
    catch (ExcelWorkbookNotFoundException)
    {
        return Error(404, "excel_workbook_not_found", "The selected workbook is no longer open. Refresh workbook discovery.");
    }
    catch (ExcelWorksheetNotFoundException)
    {
        return Error(404, "excel_worksheet_not_found", "Select one or more worksheets from the selected workbook and retry.");
    }
    catch (ExcelSnapshotLimitException exception)
    {
        return Error(413, "excel_snapshot_limit", exception.Message);
    }
    catch (ExcelSnapshotConfirmationRequiredException exception)
    {
        return Error(413, "excel_snapshot_confirmation_required", exception.Message);
    }
    catch (ExcelSnapshotLayoutException exception)
    {
        return Error(409, "excel_snapshot_layout_changed", exception.Message);
    }
    catch (TimeoutException)
    {
        return Error(503, "excel_busy", "Excel did not respond in time. Finish editing or close modal dialogs, then retry.");
    }
    catch (COMException)
    {
        return Error(503, "excel_unavailable", "Excel could not read the selected workbook. Finish editing or close modal dialogs, then retry.");
    }
});

app.MapPost("/v1/workbooks/{workbookId}/snapshot", async (
    HttpContext context,
    string workbookId,
    SparseSnapshotRequest request,
    ExcelDiscoveryService discovery) =>
{
    if (!TryRequestOrigin(context, out var origin))
    {
        return Error(400, "invalid_origin", "A valid HTTP or HTTPS Origin header is required.");
    }

    AllowOrigin(context, origin, "GET, POST, OPTIONS", allowAuthorization: true);
    if (!BearerToken.TryParse(context.Request.Headers.Authorization, out var token)
        || !pairing.TryValidate(token, origin, out _))
    {
        return Error(401, "invalid_session", "A valid paired session is required.");
    }

    try
    {
        var sparse = request.Worksheets ?? [];
        var worksheetIds = sparse.Select(item => item.WorksheetId ?? string.Empty).ToArray();
        var snapshot = await discovery.ReadSnapshotAsync(
            workbookId,
            worksheetIds,
            request.AllowLarge,
            sparse,
            context.RequestAborted);
        return Results.Json(new WorkbookSnapshotResponse(
            BridgeProtocol.Version,
            pairing.InstanceId,
            snapshot.WorkbookId,
            snapshot.Name,
            snapshot.IsReadOnly,
            snapshot.DateSystem,
            snapshot.Worksheets));
    }
    catch (ExcelWorkbookNotFoundException)
    {
        return Error(404, "excel_workbook_not_found", "The selected workbook is no longer open. Refresh workbook discovery.");
    }
    catch (ExcelWorksheetNotFoundException)
    {
        return Error(404, "excel_worksheet_not_found", "Select one or more worksheets from the selected workbook and retry.");
    }
    catch (ExcelSnapshotLimitException exception)
    {
        return Error(413, "excel_snapshot_limit", exception.Message);
    }
    catch (ExcelSnapshotConfirmationRequiredException exception)
    {
        return Error(413, "excel_snapshot_confirmation_required", exception.Message);
    }
    catch (ExcelSnapshotLayoutException exception)
    {
        return Error(409, "excel_snapshot_layout_changed", exception.Message);
    }
    catch (TimeoutException)
    {
        return Error(503, "excel_busy", "Excel did not respond in time. Finish editing or close modal dialogs, then retry.");
    }
    catch (COMException)
    {
        return Error(503, "excel_unavailable", "Excel could not read the selected workbook. Finish editing or close modal dialogs, then retry.");
    }
});

app.MapMethods("/v1/workbooks/{workbookId}/apply", ["OPTIONS"], (HttpContext context) =>
    Preflight(context, "POST, OPTIONS", allowAuthorization: true));

app.MapPost("/v1/workbooks/{workbookId}/apply", async (
    HttpContext context,
    string workbookId,
    ApplyCellsRequest request,
    ExcelDiscoveryService discovery) =>
{
    if (!TryRequestOrigin(context, out var origin))
    {
        return Error(400, "invalid_origin", "A valid HTTP or HTTPS Origin header is required.");
    }

    AllowOrigin(context, origin, "POST, OPTIONS", allowAuthorization: true);
    if (!BearerToken.TryParse(context.Request.Headers.Authorization, out var token)
        || !pairing.TryValidate(token, origin, out _))
    {
        return Error(401, "invalid_session", "A valid paired session is required.");
    }

    if (request.WorksheetId is null || request.Changes is null)
    {
        return Error(400, "invalid_write", "A worksheet and changed cells are required.");
    }

    try
    {
        await discovery.ApplyChangesAsync(
            workbookId,
            request.WorksheetId,
            request.Changes,
            request.Guards,
            request.TemplateRows,
            context.RequestAborted);
        return Results.Json(new ApplyCellsResponse(
            BridgeProtocol.Version,
            pairing.InstanceId,
            workbookId,
            request.WorksheetId,
            request.Changes.Count));
    }
    catch (ExcelWriteValidationException exception)
    {
        return Error(400, "invalid_write", exception.Message);
    }
    catch (ExcelWorkbookNotFoundException)
    {
        return Error(404, "excel_workbook_not_found", "The selected workbook is no longer open. Refresh workbook discovery.");
    }
    catch (ExcelWorksheetNotFoundException)
    {
        return Error(409, "excel_worksheet_changed", "The selected worksheet moved, was renamed or is no longer available. Refresh and preview again.");
    }
    catch (ExcelReadOnlyException)
    {
        return Error(409, "excel_read_only", "The selected Excel workbook is read-only. No cells were written.");
    }
    catch (ExcelWriteConflictException exception)
    {
        return Error(409, "excel_write_conflict", exception.Message + " No cells were written; refresh and preview again.");
    }
    catch (TimeoutException)
    {
        return Error(503, "excel_busy", "Excel did not respond in time. Finish editing or close modal dialogs, then retry.");
    }
    catch (COMException exception)
    {
        var code = $"0x{exception.ErrorCode:X8}";
        return Error(503, "excel_write_uncertain", $"Excel could not complete the write ({code}): {exception.Message} The outcome may be partial; inspect the workbook before retrying.");
    }
});

using var tray = new TrayApplication(pairing, app.Lifetime.StopApplication);
app.Lifetime.ApplicationStarted.Register(tray.MarkRunning);
try
{
    await app.RunAsync();
}
catch (Exception exception)
{
    tray.ShowStartupError(exception);
    Environment.ExitCode = 1;
}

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
    response.Headers.AccessControlAllowHeaders = allowAuthorization ? "Authorization, Content-Type" : "Content-Type";
    if (string.Equals(context.Request.Headers["Access-Control-Request-Private-Network"], "true", StringComparison.OrdinalIgnoreCase))
    {
        response.Headers["Access-Control-Allow-Private-Network"] = "true";
    }
}

static IResult Error(int status, string code, string message) =>
    Results.Json(
        new ErrorResponse(BridgeProtocol.Version, new ApiError(code, message)),
        statusCode: status);

static IResult ApprovalResult(ConnectionApprovalResult approval, string instanceId) =>
    approval.Status switch
    {
        ConnectionApprovalStatus.Pending => Results.Json(
            new PairApprovalResponse(
                BridgeProtocol.Version,
                instanceId,
                approval.RequestId!,
                "pending",
                approval.ExpiresAt!.Value),
            statusCode: StatusCodes.Status202Accepted),
        ConnectionApprovalStatus.Approved => Results.Json(new PairResponse(
            BridgeProtocol.Version,
            instanceId,
            "Bearer",
            approval.Pairing!.AccessToken,
            approval.Pairing.Session.ExpiresAt)),
        ConnectionApprovalStatus.Denied => Error(403, "connection_denied", "The local connection request was denied."),
        ConnectionApprovalStatus.Expired => Error(410, "connection_expired", "The local connection request expired. Try again."),
        ConnectionApprovalStatus.Busy => Error(429, "connection_busy", "Another browser origin already has a pending connection request."),
        _ => Error(404, "connection_request_not_found", "The local connection request was not found or belongs to another origin.")
    };
