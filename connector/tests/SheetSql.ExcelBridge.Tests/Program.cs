using SheetSql.ExcelBridge;
using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;

if (args is ["--live", var pairingCode])
{
    return await RunLiveProtocolSmoke(pairingCode);
}

var tests = new (string Name, Action Run)[]
{
    ("origins are normalized and unsafe forms rejected", TestOrigins),
    ("bearer authorization is parsed strictly", TestBearerTokens),
    ("pairing creates one origin-bound session", TestPairing),
    ("pairing expires and locks after repeated failures", TestPairingLimits),
    ("sessions expire", TestSessionExpiry)
};

var failures = 0;
foreach (var test in tests)
{
    try
    {
        test.Run();
        Console.WriteLine($"PASS {test.Name}");
    }
    catch (Exception exception)
    {
        failures++;
        Console.Error.WriteLine($"FAIL {test.Name}: {exception.Message}");
    }
}

Console.WriteLine($"{tests.Length - failures}/{tests.Length} connector tests passed.");
return failures == 0 ? 0 : 1;

static async Task<int> RunLiveProtocolSmoke(string pairingCode)
{
    const string origin = "http://127.0.0.1:5173";
    using var client = new HttpClient { BaseAddress = new Uri("http://127.0.0.1:55443") };

    using var healthRequest = new HttpRequestMessage(HttpMethod.Get, "/v1/health");
    healthRequest.Headers.Add("Origin", origin);
    using var healthResponse = await client.SendAsync(healthRequest);
    Equal(origin, healthResponse.Headers.GetValues("Access-Control-Allow-Origin").Single());
    var health = await healthResponse.Content.ReadFromJsonAsync<HealthResponse>();
    Equal(BridgeProtocol.Version, health?.ProtocolVersion);
    Equal("not-implemented", health?.ExcelStatus);

    using var pairRequest = new HttpRequestMessage(HttpMethod.Post, "/v1/pair")
    {
        Content = JsonContent.Create(new PairRequest(pairingCode))
    };
    pairRequest.Headers.Add("Origin", origin);
    using var pairResponse = await client.SendAsync(pairRequest);
    Equal(HttpStatusCode.OK, pairResponse.StatusCode);
    var pair = await pairResponse.Content.ReadFromJsonAsync<PairResponse>();
    True(!string.IsNullOrWhiteSpace(pair?.AccessToken));

    using var sessionRequest = new HttpRequestMessage(HttpMethod.Get, "/v1/session");
    sessionRequest.Headers.Add("Origin", origin);
    sessionRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", pair!.AccessToken);
    using var sessionResponse = await client.SendAsync(sessionRequest);
    Equal(HttpStatusCode.OK, sessionResponse.StatusCode);
    var session = await sessionResponse.Content.ReadFromJsonAsync<SessionResponse>();
    Equal(origin, session?.Origin);

    using var wrongOriginRequest = new HttpRequestMessage(HttpMethod.Get, "/v1/session");
    wrongOriginRequest.Headers.Add("Origin", "https://attacker.example");
    wrongOriginRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", pair.AccessToken);
    using var wrongOriginResponse = await client.SendAsync(wrongOriginRequest);
    Equal(HttpStatusCode.Unauthorized, wrongOriginResponse.StatusCode);
    Equal("https://attacker.example", wrongOriginResponse.Headers.GetValues("Access-Control-Allow-Origin").Single());

    Console.WriteLine("PASS live health, pairing, session and origin-binding smoke test");
    return 0;
}

static void TestOrigins()
{
    True(OriginPolicy.TryNormalize("https://example.com", out var https));
    Equal("https://example.com", https);
    True(OriginPolicy.TryNormalize("http://127.0.0.1:5173", out var local));
    Equal("http://127.0.0.1:5173", local);
    False(OriginPolicy.TryNormalize("null", out _));
    False(OriginPolicy.TryNormalize("file:///tmp/app.html", out _));
    False(OriginPolicy.TryNormalize("https://user@example.com", out _));
    False(OriginPolicy.TryNormalize("https://example.com/path", out _));
    False(OriginPolicy.TryNormalize("https://example.com?query=1", out _));
}

static void TestBearerTokens()
{
    True(BearerToken.TryParse("Bearer abc-123", out var token));
    Equal("abc-123", token);
    True(BearerToken.TryParse("bearer value", out token));
    Equal("value", token);
    False(BearerToken.TryParse("Basic abc", out _));
    False(BearerToken.TryParse("Bearer", out _));
    False(BearerToken.TryParse("Bearer two values", out _));
}

static void TestPairing()
{
    var clock = new ManualTimeProvider(DateTimeOffset.Parse("2026-12-02T12:00:00Z"));
    var service = new PairingService(clock, () => "12345678", () => "test-token");
    True(service.TryPair("12345678", "https://app.example", out var result, out var failure));
    Equal(PairingFailure.None, failure);
    Equal("test-token", result!.AccessToken);
    True(service.TryValidate("test-token", "https://app.example", out var session));
    Equal("https://app.example", session!.Origin);
    False(service.TryValidate("test-token", "https://attacker.example", out _));
    False(service.TryValidate("wrong-token", "https://app.example", out _));
    False(service.TryPair("12345678", "https://app.example", out _, out failure));
    Equal(PairingFailure.AlreadyUsed, failure);
}

static void TestPairingLimits()
{
    var clock = new ManualTimeProvider(DateTimeOffset.Parse("2026-12-02T12:00:00Z"));
    var expired = new PairingService(clock, () => "12345678", () => "token");
    clock.Advance(BridgeProtocol.PairingLifetime);
    False(expired.TryPair("12345678", "https://app.example", out _, out var failure));
    Equal(PairingFailure.Expired, failure);

    var locked = new PairingService(clock, () => "87654321", () => "token");
    for (var index = 0; index < BridgeProtocol.MaxPairingFailures; index++)
    {
        False(locked.TryPair("00000000", "https://app.example", out _, out failure));
    }

    Equal(PairingFailure.Locked, failure);
    False(locked.TryPair("87654321", "https://app.example", out _, out failure));
    Equal(PairingFailure.Locked, failure);
}

static void TestSessionExpiry()
{
    var clock = new ManualTimeProvider(DateTimeOffset.Parse("2026-12-02T12:00:00Z"));
    var service = new PairingService(clock, () => "12345678", () => "token");
    True(service.TryPair("12345678", "https://app.example", out _, out _));
    clock.Advance(BridgeProtocol.SessionLifetime);
    False(service.TryValidate("token", "https://app.example", out _));
}

static void True(bool value)
{
    if (!value)
    {
        throw new InvalidOperationException("Expected true.");
    }
}

static void False(bool value) => True(!value);

static void Equal<T>(T expected, T actual)
{
    if (!EqualityComparer<T>.Default.Equals(expected, actual))
    {
        throw new InvalidOperationException($"Expected {expected}; received {actual}.");
    }
}

sealed class ManualTimeProvider(DateTimeOffset now) : TimeProvider
{
    private DateTimeOffset _now = now;

    public override DateTimeOffset GetUtcNow() => _now;

    public void Advance(TimeSpan duration) => _now += duration;
}
