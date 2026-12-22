using System;
using System.IO;
using System.IO.Pipes;
using System.Text;
using System.Threading.Tasks;

namespace PhotoFileViewer
{
    // Passes photos from a second launch to the copy of the app that is already running
    internal static class SingleInstance
    {
        private const string PIPE_NAME = "PhotoFileViewerPipe";

        public static async Task ListenForFiles(Func<bool> isRunning, Action<string> openFile)
        {
            while (isRunning())
            {
                try
                {
                    using (var server = new NamedPipeServerStream(
                    PIPE_NAME,
                    PipeDirection.In,
                    NamedPipeServerStream.MaxAllowedServerInstances,
                    PipeTransmissionMode.Message,
                    PipeOptions.Asynchronous))
                    {
                        await server.WaitForConnectionAsync();

                        using (var reader = new StreamReader(server, Encoding.UTF8))
                        {
                            string filePath = await reader.ReadToEndAsync();
                            if (!string.IsNullOrEmpty(filePath))
                            {
                                openFile(filePath);
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    if (isRunning())
                    {
                        Console.WriteLine($"Error in pipe server: {ex.Message}");
                    }
                }
            }
        }

        public static bool SendFileToExistingInstance(string filePath)
        {
            try
            {
                using (var client = new NamedPipeClientStream(
                ".",
                PIPE_NAME,
                PipeDirection.Out,
                PipeOptions.None))
                {
                    client.Connect(2000);

                    using (var writer = new StreamWriter(client, Encoding.UTF8))
                    {
                        writer.AutoFlush = true;
                        writer.Write(filePath);
                    }
                }
                return true;
            }
            catch
            {
                return false;
            }
        }
    }
}
