using Microsoft.Win32.SafeHandles;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;

namespace PhotoFileViewer
{
    // Watches the Downloads folder and reports photos downloaded from photos.google.com.
    // Browsers record where a file came from in its "Zone.Identifier" stream, so other downloads are ignored.
    // Create and use on the UI thread; the callback also runs there.
    internal sealed class GooglePhotosWatcher : IDisposable
    {
        private static readonly string[] PhotoExtensions = { ".jpg", ".jpeg", ".heic", ".heif", ".png", ".bmp", ".gif" };
        // The browser may add the source tag shortly after the file appears, so keep checking for a while
        private static readonly TimeSpan WaitForTag = TimeSpan.FromSeconds(15);

        private readonly ISynchronizeInvoke uiThread;
        private readonly Action<string> photoDownloaded;
        private readonly Dictionary<string, DateTime> pending = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
        private readonly System.Windows.Forms.Timer pollTimer = new System.Windows.Forms.Timer { Interval = 200 };
        private FileSystemWatcher watcher;

        public GooglePhotosWatcher(ISynchronizeInvoke uiThread, Action<string> photoDownloaded)
        {
            this.uiThread = uiThread;
            this.photoDownloaded = photoDownloaded;
            pollTimer.Tick += (s, e) => CheckPending();
        }

        // Throws if the folder can't be watched
        public void Start(string folder)
        {
            Stop();
            var w = new FileSystemWatcher(folder)
            {
                NotifyFilter = NotifyFilters.FileName,
                SynchronizingObject = uiThread
            };
            w.Created += (s, e) => AddCandidate(e.FullPath);
            w.Renamed += (s, e) =>
            {
                // Browsers rename a temporary file when the download completes. Ignore the user renaming a photo.
                if (!IsPhoto(e.OldFullPath)) AddCandidate(e.FullPath);
            };
            w.Error += (s, e) =>
            {
                try { if (watcher == w) Start(folder); } catch { Stop(); }
            };
            try
            {
                w.EnableRaisingEvents = true;
            }
            catch
            {
                w.Dispose();
                throw;
            }
            watcher = w;
        }

        public void Stop()
        {
            pollTimer.Stop();
            pending.Clear();
            watcher?.Dispose();
            watcher = null;
        }

        public void Dispose()
        {
            Stop();
            pollTimer.Dispose();
        }

        private static bool IsPhoto(string path)
        {
            return PhotoExtensions.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase);
        }

        private void AddCandidate(string path)
        {
            if (watcher == null || !IsPhoto(path)) return;
            pending[path] = DateTime.UtcNow + WaitForTag;
            pollTimer.Start();
        }

        private void CheckPending()
        {
            foreach (var item in pending.ToArray())
            {
                string path = item.Key;
                bool? fromGooglePhotos = IsReady(path) ? IsFromGooglePhotos(path) : null;

                if (fromGooglePhotos == null && DateTime.UtcNow < item.Value) continue;

                // Remove first: the callback can show a dialog, during which this timer keeps running
                if (!pending.Remove(path)) continue;
                if (fromGooglePhotos == true) photoDownloaded(path);
            }
            if (pending.Count == 0) pollTimer.Stop();
        }

        // True once the file has content and nothing is still writing to it
        private static bool IsReady(string path)
        {
            try
            {
                using (var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    return file.Length > 0;
                }
            }
            catch (IOException) { return false; }
            catch (UnauthorizedAccessException) { return false; }
        }

        // Null means the file has no source tag (yet)
        internal static bool? IsFromGooglePhotos(string path)
        {
            string tag = ReadSourceTag(path);
            if (string.IsNullOrEmpty(tag)) return null;

            foreach (string line in tag.Split('\r', '\n'))
            {
                int eq = line.IndexOf('=');
                if (eq < 0 || !Uri.TryCreate(line.Substring(eq + 1).Trim(), UriKind.Absolute, out Uri uri)) continue;

                string key = line.Substring(0, eq).Trim();
                if (key.Equals("ReferrerUrl", StringComparison.OrdinalIgnoreCase) && uri.Host == "photos.google.com") return true;
                if (key.Equals("HostUrl", StringComparison.OrdinalIgnoreCase) && uri.Host == "photos.fife.usercontent.google.com") return true;
            }
            return false;
        }

        private static string ReadSourceTag(string path)
        {
            // .NET Framework file APIs reject stream names, so open the stream with Win32
            using (var handle = CreateFile(path + ":Zone.Identifier", GENERIC_READ, FileShare.ReadWrite | FileShare.Delete, IntPtr.Zero, FileMode.Open, 0, IntPtr.Zero))
            {
                if (handle.IsInvalid) return null;
                try
                {
                    using (var stream = new FileStream(handle, FileAccess.Read))
                    using (var reader = new StreamReader(stream, Encoding.UTF8))
                    {
                        return reader.ReadToEnd();
                    }
                }
                catch (IOException) { return null; }
            }
        }

        public static string GetDownloadsFolder()
        {
            var downloads = new Guid("374DE290-123F-4565-9164-39C4925E467B");
            Marshal.ThrowExceptionForHR(SHGetKnownFolderPath(ref downloads, 0, IntPtr.Zero, out IntPtr buffer));
            try { return Marshal.PtrToStringUni(buffer); }
            finally { Marshal.FreeCoTaskMem(buffer); }
        }

        private const uint GENERIC_READ = 0x80000000;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateFile(string name, uint access, FileShare share, IntPtr security, FileMode mode, uint flags, IntPtr template);

        [DllImport("shell32.dll")]
        private static extern int SHGetKnownFolderPath(ref Guid folderId, uint flags, IntPtr token, out IntPtr path);
    }
}
