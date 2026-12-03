using System.Runtime.InteropServices;
using System.Security.Cryptography;

namespace SheetSql.ExcelBridge;

public enum ConnectionApprovalStatus
{
    Pending,
    Approved,
    Denied,
    Expired,
    AlreadyUsed,
    Busy,
    NotFound
}

public sealed record ConnectionApprovalResult(
    ConnectionApprovalStatus Status,
    string? RequestId = null,
    DateTimeOffset? ExpiresAt = null,
    PairingResult? Pairing = null);

public interface IConnectionApprovalPrompt
{
    bool Confirm(string origin);
}

public sealed class WindowsConnectionApprovalPrompt : IConnectionApprovalPrompt
{
    private const uint YesNo = 0x00000004;
    private const uint IconWarning = 0x00000030;
    private const uint SetForeground = 0x00010000;
    private const uint TopMost = 0x00040000;
    private const int Yes = 6;

    public bool Confirm(string origin)
    {
        var message = $"Allow this website to connect to the local SheetSQL Excel bridge?\n\n{origin}\n\n"
            + "Allowing access lets this site read and modify open Excel workbooks until the session expires or the bridge closes. "
            + "SheetSQL will not save workbooks automatically.";
        return MessageBoxW(
            nint.Zero,
            message,
            "SheetSQL Excel Bridge connection request",
            YesNo | IconWarning | SetForeground | TopMost) == Yes;
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern int MessageBoxW(nint window, string text, string caption, uint type);
}

public sealed class ConnectionApprovalService
{
    private readonly object _gate = new();
    private readonly TimeProvider _timeProvider;
    private readonly PairingService _pairing;
    private readonly IConnectionApprovalPrompt _prompt;
    private ApprovalRequest? _active;

    public ConnectionApprovalService(
        TimeProvider timeProvider,
        PairingService pairing,
        IConnectionApprovalPrompt prompt)
    {
        _timeProvider = timeProvider;
        _pairing = pairing;
        _prompt = prompt;
    }

    public ConnectionApprovalResult Start(string origin)
    {
        ApprovalRequest request;
        lock (_gate)
        {
            ExpireActive();
            if (_active?.Status is ConnectionApprovalStatus.Expired)
            {
                _active = null;
            }

            if (_pairing.IsPaired)
            {
                return new ConnectionApprovalResult(ConnectionApprovalStatus.AlreadyUsed);
            }

            if (_active is not null)
            {
                return string.Equals(_active.Origin, origin, StringComparison.Ordinal)
                    ? ToResult(_active)
                    : new ConnectionApprovalResult(ConnectionApprovalStatus.Busy);
            }

            request = new ApprovalRequest(
                GenerateRequestId(),
                origin,
                _timeProvider.GetUtcNow() + BridgeProtocol.ApprovalLifetime);
            _active = request;
        }

        _ = Task.Run(() => CompleteFromPrompt(request));
        return ToResult(request);
    }

    public ConnectionApprovalResult Poll(string requestId, string origin)
    {
        lock (_gate)
        {
            if (_active is null
                || !FixedTimeEquals(requestId, _active.RequestId)
                || !string.Equals(origin, _active.Origin, StringComparison.Ordinal))
            {
                return new ConnectionApprovalResult(ConnectionApprovalStatus.NotFound);
            }

            ExpireActive();
            if (_active is null)
            {
                return new ConnectionApprovalResult(ConnectionApprovalStatus.Expired);
            }

            var result = ToResult(_active);
            if (_active.Status is not ConnectionApprovalStatus.Pending)
            {
                _active = null;
            }

            return result;
        }
    }

    private void CompleteFromPrompt(ApprovalRequest request)
    {
        var allowed = false;
        try
        {
            allowed = _prompt.Confirm(request.Origin);
        }
        catch
        {
            // A missing or unavailable interactive desktop is a denial, not an authorization bypass.
        }

        lock (_gate)
        {
            if (!ReferenceEquals(_active, request)
                || request.Status is not ConnectionApprovalStatus.Pending)
            {
                return;
            }

            if (_timeProvider.GetUtcNow() >= request.ExpiresAt)
            {
                request.Status = ConnectionApprovalStatus.Expired;
                return;
            }

            if (!allowed)
            {
                request.Status = ConnectionApprovalStatus.Denied;
                return;
            }

            if (_pairing.TryApprove(request.Origin, out var pairing, out var failure))
            {
                request.Pairing = pairing;
                request.Status = ConnectionApprovalStatus.Approved;
                return;
            }

            request.Status = failure is PairingFailure.AlreadyUsed
                ? ConnectionApprovalStatus.AlreadyUsed
                : ConnectionApprovalStatus.Denied;
        }
    }

    private void ExpireActive()
    {
        if (_active is null || _timeProvider.GetUtcNow() < _active.ExpiresAt)
        {
            return;
        }

        if (_active.Status is ConnectionApprovalStatus.Pending)
        {
            _active.Status = ConnectionApprovalStatus.Expired;
        }
        else
        {
            _active = null;
        }
    }

    private static ConnectionApprovalResult ToResult(ApprovalRequest request) =>
        new(request.Status, request.RequestId, request.ExpiresAt, request.Pairing);

    private static string GenerateRequestId()
    {
        var text = Convert.ToBase64String(RandomNumberGenerator.GetBytes(32));
        return text.TrimEnd('=').Replace('+', '-').Replace('/', '_');
    }

    private static bool FixedTimeEquals(string left, string right)
    {
        var leftBytes = System.Text.Encoding.ASCII.GetBytes(left);
        var rightBytes = System.Text.Encoding.ASCII.GetBytes(right);
        return leftBytes.Length == rightBytes.Length
            && CryptographicOperations.FixedTimeEquals(leftBytes, rightBytes);
    }

    private sealed class ApprovalRequest(string requestId, string origin, DateTimeOffset expiresAt)
    {
        public string RequestId { get; } = requestId;
        public string Origin { get; } = origin;
        public DateTimeOffset ExpiresAt { get; } = expiresAt;
        public ConnectionApprovalStatus Status { get; set; } = ConnectionApprovalStatus.Pending;
        public PairingResult? Pairing { get; set; }
    }
}
