using System.Security.Cryptography;
using System.Text;

namespace SheetSql.ExcelBridge;

public enum PairingFailure
{
    None,
    InvalidCode,
    Expired,
    AlreadyUsed,
    Locked
}

public sealed record BridgeSession(string Origin, DateTimeOffset ExpiresAt);

public sealed record PairingResult(string AccessToken, BridgeSession Session);

public sealed class PairingService
{
    private readonly object _gate = new();
    private readonly TimeProvider _timeProvider;
    private readonly Func<string> _tokenGenerator;
    private readonly Dictionary<string, BridgeSession> _sessions = new(StringComparer.Ordinal);
    private readonly string _pairingCode;
    private readonly DateTimeOffset _pairingExpiresAt;
    private int _failedAttempts;
    private bool _pairingCodeUsed;

    public PairingService(TimeProvider timeProvider)
        : this(timeProvider, GeneratePairingCode, GenerateToken)
    {
    }

    public PairingService(
        TimeProvider timeProvider,
        Func<string> pairingCodeGenerator,
        Func<string> tokenGenerator)
    {
        ArgumentNullException.ThrowIfNull(timeProvider);
        ArgumentNullException.ThrowIfNull(pairingCodeGenerator);
        ArgumentNullException.ThrowIfNull(tokenGenerator);

        _timeProvider = timeProvider;
        _tokenGenerator = tokenGenerator;
        _pairingCode = pairingCodeGenerator();
        if (_pairingCode.Length != 8 || !_pairingCode.All(char.IsAsciiDigit))
        {
            throw new ArgumentException("Pairing codes must contain exactly eight ASCII digits.", nameof(pairingCodeGenerator));
        }

        _pairingExpiresAt = _timeProvider.GetUtcNow() + BridgeProtocol.PairingLifetime;
        InstanceId = Guid.NewGuid().ToString("D");
    }

    public string InstanceId { get; }

    public string PairingCode => _pairingCode;

    public DateTimeOffset PairingExpiresAt => _pairingExpiresAt;

    public int ActiveSessionCount
    {
        get
        {
            lock (_gate)
            {
                RemoveExpiredSessions(_timeProvider.GetUtcNow());
                return _sessions.Count;
            }
        }
    }

    public bool TryPair(string? code, string origin, out PairingResult? result, out PairingFailure failure)
    {
        result = null;
        lock (_gate)
        {
            var now = _timeProvider.GetUtcNow();
            RemoveExpiredSessions(now);

            if (_failedAttempts >= BridgeProtocol.MaxPairingFailures)
            {
                failure = PairingFailure.Locked;
                return false;
            }

            if (now >= _pairingExpiresAt)
            {
                failure = PairingFailure.Expired;
                return false;
            }

            if (!FixedTimeEquals(code, _pairingCode))
            {
                _failedAttempts++;
                failure = _failedAttempts >= BridgeProtocol.MaxPairingFailures
                    ? PairingFailure.Locked
                    : PairingFailure.InvalidCode;
                return false;
            }

            if (_pairingCodeUsed)
            {
                failure = PairingFailure.AlreadyUsed;
                return false;
            }

            var created = CreateSession(origin, now, out result, out failure);
            if (created)
            {
                _pairingCodeUsed = true;
            }

            return created;
        }
    }

    public bool TryApprove(string origin, out PairingResult? result, out PairingFailure failure)
    {
        result = null;
        lock (_gate)
        {
            var now = _timeProvider.GetUtcNow();
            RemoveExpiredSessions(now);
            return CreateSession(origin, now, out result, out failure);
        }
    }

    public bool TryValidate(string token, string origin, out BridgeSession? session)
    {
        session = null;
        if (string.IsNullOrWhiteSpace(token))
        {
            return false;
        }

        lock (_gate)
        {
            var now = _timeProvider.GetUtcNow();
            RemoveExpiredSessions(now);
            if (!_sessions.TryGetValue(HashToken(token), out var found)
                || !string.Equals(found.Origin, origin, StringComparison.Ordinal))
            {
                return false;
            }

            session = found;
            return true;
        }
    }

    private void RemoveExpiredSessions(DateTimeOffset now)
    {
        foreach (var key in _sessions.Where(item => item.Value.ExpiresAt <= now).Select(item => item.Key).ToArray())
        {
            _sessions.Remove(key);
        }
    }

    private bool CreateSession(
        string origin,
        DateTimeOffset now,
        out PairingResult? result,
        out PairingFailure failure)
    {
        var token = _tokenGenerator();
        if (string.IsNullOrWhiteSpace(token) || token.Any(char.IsWhiteSpace))
        {
            throw new InvalidOperationException("The token generator returned an invalid token.");
        }

        var session = new BridgeSession(origin, now + BridgeProtocol.SessionLifetime);
        _sessions[HashToken(token)] = session;
        failure = PairingFailure.None;
        result = new PairingResult(token, session);
        return true;
    }

    private static bool FixedTimeEquals(string? left, string right)
    {
        if (left is null)
        {
            return false;
        }

        var leftBytes = Encoding.ASCII.GetBytes(left);
        var rightBytes = Encoding.ASCII.GetBytes(right);
        return leftBytes.Length == rightBytes.Length
            && CryptographicOperations.FixedTimeEquals(leftBytes, rightBytes);
    }

    private static string HashToken(string token) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(token)));

    private static string GeneratePairingCode() =>
        RandomNumberGenerator.GetInt32(100_000_000).ToString("D8", System.Globalization.CultureInfo.InvariantCulture);

    private static string GenerateToken()
    {
        var text = Convert.ToBase64String(RandomNumberGenerator.GetBytes(32));
        return text.TrimEnd('=').Replace('+', '-').Replace('/', '_');
    }
}
