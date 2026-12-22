using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;
using CallFromExcel.AddIn;

namespace CallFromExcel.AddIn.TestHarness
{
    // Checks what JuliaHttpClient.Post reports when a Julia that is running doesn't answer a
    // request normally, against a fake server standing in for Julia - no Julia or Excel needed.
    // The fake answers the add-in's /ping with the session's server token, as Julia does, and
    // then either refuses the real request the way HTTP.jl 2 does when it is over its size
    // limit (a 413 without the server token) or closes the connection without replying.
    // Neither may be reported as "no connection between Excel and Julia", which would send
    // the user to JuliaLaunch for nothing.
    internal static class RefusedRequestTests
    {
        private const string SessionToken = "fakesessiontoken";
        private const string ServerToken = "fakeservertoken";

        private static int _pass;
        private static int _fail;

        public static bool RunAll()
        {
            _pass = 0;
            _fail = 0;

            CheckMessage("413 without server token -> refused, not no-connection", "413",
                "Julia's HTTP server refused this call: HTTP 413 (Content Too Large).");
            CheckMessage("connection closed without reply -> dropped, not no-connection", "drop",
                "Julia closed the connection without replying to this call.");
            CheckMessage("nothing listening -> still no-connection", "none",
                JuliaPort.NoConnectionErrorMessage);

            Console.WriteLine();
            Console.WriteLine(_pass + " passed, " + _fail + " failed (refused requests).");
            return _fail == 0;
        }

        // `mode` is how the fake treats the real request: "413", "drop", or "none" (no fake
        // at all: the port file names a port nothing listens on). `expectedStart` is what the
        // error message must start with.
        private static void CheckMessage(string label, string mode, string expectedStart)
        {
            var listener = new TcpListener(IPAddress.Loopback, 0);
            listener.Start();
            int port = ((IPEndPoint)listener.LocalEndpoint).Port;
            Thread server = null;
            if (mode == "none")
            {
                listener.Stop();
            }
            else
            {
                server = new Thread(() => Serve(listener, mode)) { IsBackground = true };
                server.Start();
            }

            string message;
            try
            {
                WritePortFile(port);
                JuliaPort.SetJuliaPort(port);
                JuliaHttpClient.Post(WireFormat.EncodeCall("fake", new object[0], null), "/call");
                message = "(no error)";
            }
            catch (Exception ex)
            {
                message = ex.Message;
            }
            finally
            {
                JuliaPort.SetJuliaPort(0);   // forgets the session and deletes the port file
                if (mode != "none") listener.Stop();
                server?.Join(2000);
            }

            if (message.StartsWith(expectedStart, StringComparison.Ordinal))
            {
                _pass++;
                Console.WriteLine("PASS: " + label);
            }
            else
            {
                _fail++;
                Console.WriteLine("FAIL: " + label + Environment.NewLine + "  expected start: " + expectedStart +
                    Environment.NewLine + "  actual:         " + message);
            }
        }

        // The port file Julia's start_server writes (see JuliaPort): port, session token,
        // package version (the add-in's own, to pass CheckVersion), project folder, WSL flag,
        // Julia version, server token.
        private static void WritePortFile(int port)
        {
            string path = Path.Combine(FileUtils.LocalTemp(), "Port_" + Process.GetCurrentProcess().Id + ".txt");
            File.WriteAllText(path, port + "\n" + SessionToken + "\n" + JuliaPort.AddInVersion + "\n\n\n1.12.0\n" + ServerToken);
        }

        // Serves one connection: answers each /ping as Julia would, then treats the first
        // other request according to `mode` and stops.
        private static void Serve(TcpListener listener, string mode)
        {
            try
            {
                using (TcpClient client = listener.AcceptTcpClient())
                using (NetworkStream stream = client.GetStream())
                {
                    while (true)
                    {
                        string path = ReadRequest(stream);
                        if (path == null) return;
                        if (path == "/ping")
                        {
                            Write(stream, "HTTP/1.1 200 OK\r\nX-CallFromExcel-Server: " + ServerToken +
                                "\r\nContent-Length: 13\r\n\r\nCallFromExcel");
                            continue;
                        }
                        if (mode == "413")
                        {
                            Write(stream, "HTTP/1.1 413 Content Too Large\r\nConnection: close\r\nContent-Length: 0\r\n\r\n");
                        }
                        return;   // "drop": close without a reply
                    }
                }
            }
            catch (Exception ex) when (ex is IOException || ex is SocketException || ex is ObjectDisposedException || ex is InvalidOperationException)
            {
            }
        }

        // Reads one request, headers and body, and returns its path, or null if the client
        // closed the connection.
        private static string ReadRequest(NetworkStream stream)
        {
            var headers = new StringBuilder();
            while (!headers.ToString().EndsWith("\r\n\r\n", StringComparison.Ordinal))
            {
                int b = stream.ReadByte();
                if (b < 0) return null;
                headers.Append((char)b);
            }
            string[] lines = headers.ToString().Split(new[] { "\r\n" }, StringSplitOptions.None);
            int length = 0;
            foreach (string line in lines)
            {
                if (line.StartsWith("Content-Length:", StringComparison.OrdinalIgnoreCase))
                    length = int.Parse(line.Substring("Content-Length:".Length).Trim());
            }
            var body = new byte[length];
            int read = 0;
            while (read < length)
            {
                int n = stream.Read(body, read, length - read);
                if (n == 0) return null;
                read += n;
            }
            return lines[0].Split(' ')[1];
        }

        private static void Write(NetworkStream stream, string text)
        {
            byte[] bytes = Encoding.ASCII.GetBytes(text);
            stream.Write(bytes, 0, bytes.Length);
        }
    }
}
