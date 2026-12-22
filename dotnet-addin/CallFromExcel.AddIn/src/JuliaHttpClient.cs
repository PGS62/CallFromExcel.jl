using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;

namespace CallFromExcel.AddIn
{
    // HTTP/1.1 client for the Julia server, over TCP connections kept open between calls.
    //
    // Not HttpWebRequest: it has no separate connect timeout, and a connection attempt to a
    // localhost port nobody is listening on takes ~2s to fail on Windows (~4s once its own
    // retry kicks in), so it needed a fresh TCP "probe" connection before every request -
    // which, measured, cost more than the request itself (0.64ms per call vs 0.12ms here).
    // Keeping connections open means a call normally needs no connection set-up at all, and
    // a Julia that has exited shows up immediately as a broken connection. New connections
    // are made with a short connect timeout (ConnectTimeoutMs); reads have none, since a
    // real JuliaEval/JuliaCall can legitimately take a long time to compute.
    //
    // Synchronous on purpose: the worksheet functions run on Excel's main thread (none is
    // registered thread-safe), where sync-over-async risks deadlock. Idle connections are pooled
    // and each call has one to itself, which stays correct even if calls ever arrive
    // concurrently (from the COM server, or thread-safe functions in future).
    public static class JuliaHttpClient
    {
        private const int ConnectTimeoutMs = 150;
        private const string Host = "127.0.0.1";

        // Every request carries the session token from the port file (JuliaPort.TokenFor);
        // Julia answers 409 to a request without the right one (see _reject_request in
        // comms.jl), e.g. from an Excel whose own Julia has gone and whose port another
        // Excel's Julia has since taken.
        private const int WrongTokenStatus = 409;

        // And every reply must carry the session's server token (JuliaPort.ServerTokenFor), or
        // it isn't from this Excel's Julia: once a session ends, its port is free for any
        // program on the machine - any user's, on a shared one - to listen on. Such a reply is
        // treated as Julia not running, and a new connection is checked with a /ping before any
        // real request is sent on it (VerifiedServer), so such a program never sees one.
        private const string ServerTokenHeader = "X-CallFromExcel-Server";

        // Julia's exposed_version() as its reply to the last Post gave it (see _text_response in
        // comms.jl), or null if that Post got no reply. Lets the add-in register functions after
        // a JuliaEval or JuliaInclude only when they changed (NamedFunctions.AfterJuliaReply,
        // AddInCommands.AfterReply). Main thread only, as every caller of Post is.
        public static string LastExposedVersion { get; private set; }
        private const string ExposedHeader = "X-CallFromExcel-Exposed";

        // How many objects Julia stores for handles, as its reply to the last Post gave it, or
        // null if that Post got no reply - for the log of handle events (JuliaHandles.Log).
        public static string LastHandleCount { get; private set; }
        private const string HandlesHeader = "X-CallFromExcel-Handles";

        // Julia's own timing of the last Post (body conversion, decode, call, encode, GC, total in
        // ms - see _call_timing in comms.jl), or null. For JuliaCallDiagTimed.
        public static string LastTiming { get; private set; }
        private const string TimingHeader = "X-CallFromExcel-Timing";

        // The add-in's side of the last request sent (ms): writing the request to the socket
        // (which waits on Julia reading it), waiting for the reply's headers (Julia's handler,
        // and the start of its reply), and reading the reply's body. For JuliaCallDiagTimed.
        public static string LastClientTiming { get; private set; }

        private static readonly object PoolLock = new object();
        private static readonly Stack<Connection> Pool = new Stack<Connection>();

        // A request's body is Julia code to evaluate (/eval), or a call in the wire format
        // (WireFormat.cs); every reply but /ping's is in the wire format.
        private const string TextContentType = "text/plain; charset=utf-8";
        private const string WireContentType = "application/octet-stream";

        // Sends Julia code to evaluate; returns the reply, a message in the wire format.
        public static byte[] Post(string expression, string path)
        {
            return Post(new[] { Encoding.UTF8.GetBytes(expression) }, TextContentType, path);
        }

        // Sends a call: the pieces of its message (WireFormat.EncodeCall), one after the other.
        public static byte[] Post(byte[][] message, string path)
        {
            return Post(message, WireContentType, path);
        }

        private static byte[] Post(byte[][] body, string contentType, string path)
        {
            LastExposedVersion = null;
            LastHandleCount = null;
            LastTiming = null;
            int port = JuliaPort.GetJuliaPort();
            JuliaPort.CheckVersion(port);
            if (TryPost(port, path, body, contentType, out byte[] result))
            {
                return result;
            }

            // The cached port didn't respond - it may be stale, e.g. because
            // CallFromExcel.serve_xl was called from Julia on a different port, without this
            // process's cached port being told. Re-read the port file directly (bypassing
            // the cache) and retry once before giving up.
            // The token is compared too: a Julia relaunched on the same port has a new one,
            // which the other copy of this assembly (XLL vs COM server) hasn't cached yet.
            string token = JuliaPort.TokenFor(port);
            int refreshedPort = JuliaPort.ReadJuliaPortFromFile();
            JuliaPort.SetJuliaPort(refreshedPort);
            if (refreshedPort == 0 || (refreshedPort == port && JuliaPort.TokenFor(port) == token))
            {
                throw new JuliaNotRunningException(JuliaPort.NoConnectionErrorMessage);
            }
            JuliaPort.CheckVersion(refreshedPort);
            if (TryPost(refreshedPort, path, body, contentType, out result))
            {
                return result;
            }
            throw new JuliaNotRunningException(JuliaPort.NoConnectionErrorMessage);
        }

        // False means Julia couldn't be reached on this port. A non-200 response is a real
        // error for the caller to see, so it throws instead, as does a request that Julia,
        // though reachable, drops without replying.
        private static bool TryPost(int port, string path, byte[][] body, string contentType, out byte[] result)
        {
            Request request = BuildRequest(path, body, contentType, JuliaPort.TokenFor(port));

            // A pooled connection may have been closed by a Julia that has since exited (or
            // been replaced by a new session on the same port). That shows up as a failure
            // before any response arrives, in which case Julia never ran the request, so
            // it's safe to send it again on a fresh connection.
            Connection pooled = Rent(port);
            if (pooled != null)
            {
                Response response;
                if (pooled.TrySend(request, out response))
                {
                    return Finish(pooled, response, request.Length, out result);
                }
                pooled.Dispose();
            }

            Connection fresh = Connection.TryOpen(port);
            if (fresh == null)
            {
                result = null;
                return false;
            }
            if (!VerifiedServer(fresh))
            {
                fresh.Dispose();
                result = null;
                return false;
            }
            Response freshResponse;
            if (!fresh.TrySend(request, out freshResponse))
            {
                // Julia answered the /ping on this very connection, so it is running: it
                // dropped this request. HTTP.jl 2 aborts the connection when a request is over
                // its size limit, often before its 413 reply (see Finish) can be read, and the
                // connection also goes if Julia exits while running the call. Reporting "no
                // connection" here, as before, sent the user to JuliaLaunch for nothing.
                fresh.Dispose();
                throw new InvalidOperationException(DroppedRequestMessage(request.Length));
            }
            return Finish(fresh, freshResponse, request.Length, out result);
        }

        private static string DroppedRequestMessage(long requestBytes)
        {
            if (requestBytes < 1024 * 1024) return "Julia closed the connection without replying to this call. It may have stopped while running it: see its window.";
            return "Julia closed the connection without replying to this call, which sent it " + Megabytes(requestBytes) +
                ". It may have refused a request that large, or stopped while running the call: see its window.";
        }

        private static string RefusedRequestMessage(int statusCode, string reasonPhrase, long requestBytes)
        {
            return "Julia's HTTP server refused this call" +
                (requestBytes < 1024 * 1024 ? "" : ", which sent it " + Megabytes(requestBytes)) +
                ": HTTP " + statusCode + " (" + reasonPhrase + ").";
        }

        private static string Megabytes(long bytes)
        {
            return (bytes / (1024.0 * 1024.0)).ToString("0.0", CultureInfo.InvariantCulture) + " MB";
        }

        // Whether a new connection reaches this Excel's own Julia: a /ping (no side effects)
        // answered 200 with the server token, on a connection kept open for the real request.
        private static bool VerifiedServer(Connection connection)
        {
            Response response;
            if (!connection.TrySend(BuildRequest("/ping", new byte[0][], TextContentType, JuliaPort.TokenFor(connection.Port)), out response)) return false;
            return response.StatusCode == 200 && response.KeepAlive && FromServer(connection.Port, response);
        }

        private static bool FromServer(int port, Response response)
        {
            string expected = JuliaPort.ServerTokenFor(port);
            return expected.Length > 0 && response.ServerToken == expected;
        }

        private static bool Finish(Connection connection, Response response, long requestBytes, out byte[] result)
        {
            if (response.StatusCode != 200 && response.StatusCode != WrongTokenStatus && !FromServer(connection.Port, response))
            {
                // An error reply without the server token, on a connection that answered a /ping
                // with it (every connection carrying a request has: VerifiedServer), so from
                // Julia's HTTP server itself rather than from CallFromExcel's handler - such as
                // HTTP.jl 2's 413 to a request over its size limit. Julia is running, so
                // reporting it as not reachable would send the user to JuliaLaunch for nothing.
                connection.Dispose();
                throw new InvalidOperationException(RefusedRequestMessage(response.StatusCode, response.ReasonPhrase, requestBytes));
            }
            if (response.StatusCode == WrongTokenStatus || !FromServer(connection.Port, response))
            {
                // Whatever holds this port is not this Excel's Julia session: as far as this
                // Excel is concerned, its own Julia is not reachable.
                connection.Dispose();
                result = null;
                return false;
            }
            if (response.KeepAlive) Return(connection); else connection.Dispose();
            if (response.StatusCode != 200)
            {
                // No "#...!" here: a worksheet function adds them (JuliaFunctions.ErrorText), and VBA
                // gets the message as it is.
                throw new InvalidOperationException("HTTP " + response.StatusCode + " (" + response.ReasonPhrase + "): " + response.Body);
            }
            if (response.Wire == null) throw new InvalidOperationException("Julia's reply is not in the wire format: " + response.Body);
            result = response.Wire;
            LastExposedVersion = response.Exposed;
            LastHandleCount = response.Handles;
            LastTiming = response.Timing;
            return true;
        }

        // A request's header, then its body in pieces, written one after the other: copying a
        // large body into one array cost a ~200 MB allocation per big call.
        private sealed class Request
        {
            public byte[] Header;
            public byte[][] Body;
            public long Length
            {
                get
                {
                    long n = Header.Length;
                    foreach (byte[] piece in Body) n += piece.Length;
                    return n;
                }
            }
        }

        private static Request BuildRequest(string path, byte[][] body, string contentType, string token)
        {
            long length = 0;
            foreach (byte[] piece in body) length += piece.Length;
            byte[] header = Encoding.ASCII.GetBytes(
                "POST " + path + " HTTP/1.1\r\nHost: " + Host + "\r\nX-CallFromExcel-Token: " + token +
                "\r\nContent-Type: " + contentType + "\r\nContent-Length: " +
                length.ToString(CultureInfo.InvariantCulture) + "\r\n\r\n");
            return new Request { Header = header, Body = body };
        }

        private static Connection Rent(int port)
        {
            lock (PoolLock)
            {
                while (Pool.Count > 0)
                {
                    Connection c = Pool.Pop();
                    if (c.Port == port) return c;
                    c.Dispose();
                }
            }
            return null;
        }

        private static void Return(Connection connection)
        {
            lock (PoolLock) Pool.Push(connection);
        }

        private sealed class Response
        {
            public int StatusCode;
            public string ReasonPhrase;
            public string Body;
            public byte[] Wire;            // instead of Body, for a reply in the wire format
            public bool KeepAlive;
            public string ServerToken = "";
            public string Exposed;
            public string Handles;
            public string Timing;
        }

        private sealed class Connection : IDisposable
        {
            public readonly int Port;
            private readonly TcpClient _client;
            private readonly NetworkStream _stream;
            private byte[] _buffer = new byte[16384];

            private Connection(int port, TcpClient client)
            {
                Port = port;
                _client = client;
                _stream = client.GetStream();
            }

            public void SetReadTimeout(int timeoutMs)
            {
                _stream.ReadTimeout = timeoutMs;
            }

            public static Connection TryOpen(int port)
            {
                var client = new TcpClient { NoDelay = true };
                try
                {
                    IAsyncResult ar = client.BeginConnect(Host, port, null, null);
                    if (!ar.AsyncWaitHandle.WaitOne(ConnectTimeoutMs))
                    {
                        client.Close();
                        return null;
                    }
                    client.EndConnect(ar);
                    return new Connection(port, client);
                }
                catch (SocketException)
                {
                    client.Close();
                    return null;
                }
            }

            // False if the connection failed before any of the response arrived. A failure
            // after that closes the connection and throws.
            public bool TrySend(Request request, out Response response)
            {
                response = null;
                int filled = 0;
                try
                {
                    var sw = System.Diagnostics.Stopwatch.StartNew();
                    _stream.Write(request.Header, 0, request.Header.Length);
                    foreach (byte[] piece in request.Body) _stream.Write(piece, 0, piece.Length);
                    double written = sw.Elapsed.TotalMilliseconds;
                    int headerEnd = -1;
                    while (headerEnd < 0)
                    {
                        if (filled == _buffer.Length) Array.Resize(ref _buffer, _buffer.Length * 2);
                        int n = _stream.Read(_buffer, filled, _buffer.Length - filled);
                        if (n == 0)
                        {
                            if (filled == 0) return false;
                            throw new IOException("Connection closed while reading the response headers");
                        }
                        filled += n;
                        headerEnd = IndexOfHeaderEnd(_buffer, filled);
                    }
                    double headers = sw.Elapsed.TotalMilliseconds;
                    response = ParseResponse(filled, headerEnd);
                    double body = sw.Elapsed.TotalMilliseconds;
                    LastClientTiming = string.Format(CultureInfo.InvariantCulture, "write={0:0.0} wait={1:0.0} read={2:0.0}",
                        written, headers - written, body - headers);
                    return true;
                }
                catch (Exception ex) when ((ex is IOException || ex is SocketException) && filled == 0)
                {
                    return false;
                }
                catch
                {
                    Dispose();
                    throw;
                }
            }

            private Response ParseResponse(int filled, int headerEnd)
            {
                string headers = Encoding.ASCII.GetString(_buffer, 0, headerEnd);
                string[] lines = headers.Split(new[] { "\r\n" }, StringSplitOptions.None);
                string[] statusParts = lines[0].Split(new[] { ' ' }, 3);
                var response = new Response
                {
                    StatusCode = int.Parse(statusParts[1], CultureInfo.InvariantCulture),
                    ReasonPhrase = statusParts.Length > 2 ? statusParts[2] : "",
                    KeepAlive = true
                };

                int contentLength = -1;
                bool chunked = false;
                bool binary = false;
                for (int i = 1; i < lines.Length; i++)
                {
                    int colon = lines[i].IndexOf(':');
                    if (colon < 0) continue;
                    string name = lines[i].Substring(0, colon).Trim();
                    string value = lines[i].Substring(colon + 1).Trim();
                    if (name.Equals("Content-Length", StringComparison.OrdinalIgnoreCase))
                        contentLength = int.Parse(value, CultureInfo.InvariantCulture);
                    else if (name.Equals("Transfer-Encoding", StringComparison.OrdinalIgnoreCase) && value.IndexOf("chunked", StringComparison.OrdinalIgnoreCase) >= 0)
                        chunked = true;
                    else if (name.Equals("Connection", StringComparison.OrdinalIgnoreCase) && value.Equals("close", StringComparison.OrdinalIgnoreCase))
                        response.KeepAlive = false;
                    else if (name.Equals("Content-Type", StringComparison.OrdinalIgnoreCase))
                        binary = value.Equals(WireContentType, StringComparison.OrdinalIgnoreCase);
                    else if (name.Equals(ServerTokenHeader, StringComparison.OrdinalIgnoreCase))
                        response.ServerToken = value;
                    else if (name.Equals(ExposedHeader, StringComparison.OrdinalIgnoreCase))
                        response.Exposed = value;
                    else if (name.Equals(HandlesHeader, StringComparison.OrdinalIgnoreCase))
                        response.Handles = value;
                    else if (name.Equals(TimingHeader, StringComparison.OrdinalIgnoreCase))
                        response.Timing = value;
                }

                var leftover = new MemoryStream(_buffer, headerEnd + 4, filled - headerEnd - 4, false);
                byte[] body;
                if (chunked)
                {
                    body = ReadChunked(leftover);
                }
                else if (contentLength >= 0)
                {
                    body = new byte[contentLength];
                    int have = leftover.Read(body, 0, contentLength);
                    ReadExactly(body, have, contentLength - have);
                }
                else
                {
                    var all = new MemoryStream();
                    leftover.CopyTo(all);
                    _stream.CopyTo(all);
                    body = all.ToArray();
                    response.KeepAlive = false;
                }
                if (binary) response.Wire = body; else response.Body = Encoding.UTF8.GetString(body);
                return response;
            }

            private byte[] ReadChunked(MemoryStream leftover)
            {
                var body = new MemoryStream();
                while (true)
                {
                    string sizeLine = ReadLine(leftover);
                    int semi = sizeLine.IndexOf(';');
                    int size = int.Parse(semi >= 0 ? sizeLine.Substring(0, semi) : sizeLine, NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                    if (size == 0)
                    {
                        while (ReadLine(leftover).Length > 0) { }
                        return body.ToArray();
                    }
                    var chunk = new byte[size];
                    int have = leftover.Read(chunk, 0, size);
                    if (have < size) ReadExactly(chunk, have, size - have);
                    body.Write(chunk, 0, size);
                    ReadLine(leftover);
                }
            }

            private string ReadLine(MemoryStream leftover)
            {
                var line = new StringBuilder();
                while (true)
                {
                    int b = leftover.ReadByte();
                    if (b < 0) b = _stream.ReadByte();
                    if (b < 0) throw new IOException("Connection closed while reading a chunked response");
                    if (b == '\n') return line.ToString().TrimEnd('\r');
                    line.Append((char)b);
                }
            }

            private void ReadExactly(byte[] target, int offset, int count)
            {
                while (count > 0)
                {
                    int n = _stream.Read(target, offset, count);
                    if (n == 0) throw new IOException("Connection closed while reading the response body");
                    offset += n;
                    count -= n;
                }
            }

            private static int IndexOfHeaderEnd(byte[] buffer, int length)
            {
                for (int i = 3; i < length; i++)
                {
                    if (buffer[i] == '\n' && buffer[i - 1] == '\r' && buffer[i - 2] == '\n' && buffer[i - 3] == '\r') return i - 3;
                }
                return -1;
            }

            public void Dispose()
            {
                _client.Close();
            }
        }

        // True if a Julia serving this Excel process is answering on `port`. Used by
        // JuliaLaunch to decide whether a new session is needed, and by JuliaIsRunning.
        // Uses /ping, which has no side effects in Julia (unlike evaluating code, which
        // would overwrite last_question/last_answer), and which, like every endpoint, answers
        // 200 only to a request carrying this Excel's session token - and only Julia itself can
        // send back the session's server token.
        public static bool IsListening(int port, int timeoutMs = 2000)
        {
            string token = JuliaPort.TokenFromFile(port);
            if (token.Length == 0) return false;
            Connection connection = Connection.TryOpen(port);
            if (connection == null) return false;
            using (connection)
            {
                try
                {
                    connection.SetReadTimeout(timeoutMs);
                    Response response;
                    if (!connection.TrySend(BuildRequest("/ping", new byte[0][], TextContentType, token), out response)) return false;
                    // A port file without a server token is from a CallFromExcel package older
                    // than this add-in, which doesn't send one: the session counts as running,
                    // so that JuliaLaunch, the About dialog and the ribbon report the version
                    // mismatch rather than "not running" or "not responding". Safe, as only the
                    // /ping is sent here, and every real request first fails JuliaPort.CheckVersion.
                    string expected = JuliaPort.ServerTokenFromFile(port);
                    return response.StatusCode == 200 && (expected.Length == 0 || response.ServerToken == expected);
                }
                catch (Exception ex) when (ex is IOException || ex is SocketException || ex is ObjectDisposedException)
                {
                    return false;
                }
            }
        }
    }
}
