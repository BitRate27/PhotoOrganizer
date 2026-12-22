using System;
using System.IO;

namespace PhotoFileViewer
{
    // Writes saved photos to disk
    internal static class JpegFile
    {
        public static bool IsJpegFileName(string fileName)
        {
            string ext = Path.GetExtension(fileName);
            return ext.Equals(".jpg", StringComparison.OrdinalIgnoreCase) || ext.Equals(".jpeg", StringComparison.OrdinalIgnoreCase);
        }

        // The path a photo is saved to by default. Non-JPEG extensions are replaced with .jpg.
        public static string GetSavePath(string folder, string sourceFileName)
        {
            string ext = IsJpegFileName(sourceFileName) ? Path.GetExtension(sourceFileName) : ".jpg";
            return Path.Combine(folder, Path.GetFileNameWithoutExtension(sourceFileName) + ext);
        }

        // Adds " (1)", " (2)", ... to the file name, using the first number that is free
        public static string GetCopyPath(string path)
        {
            string start = Path.Combine(Path.GetDirectoryName(path), Path.GetFileNameWithoutExtension(path));
            for (int n = 1; ; n++)
            {
                string copyPath = $"{start} ({n}){Path.GetExtension(path)}";
                if (!File.Exists(copyPath)) return copyPath;
            }
        }

        // Writes a temporary file first, so a failed write (e.g. disk full) leaves any existing file intact
        public static void WriteOrReplaceFile(string path, MemoryStream data)
        {
            string tempPath = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var file = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write))
                {
                    data.WriteTo(file);
                }
                File.Delete(path);
            }
            catch
            {
                try { File.Delete(tempPath); } catch { }
                throw;
            }
            File.Move(tempPath, path);
        }

        // Writes JPEG data to a new file and returns its path. Never overwrites an existing file:
        // uses the next copy name when the path is taken.
        public static string WriteToNewJpegFile(string path, MemoryStream jpegData)
        {
            string destPath = path;
            FileStream file = null;
            while (file == null)
            {
                try
                {
                    // CreateNew fails if the file exists, so an existing photo can never be replaced
                    file = new FileStream(destPath, FileMode.CreateNew, FileAccess.Write);
                }
                catch (IOException) when (File.Exists(destPath))
                {
                    destPath = GetCopyPath(path);
                }
            }

            try
            {
                using (file)
                {
                    jpegData.WriteTo(file);
                }
            }
            catch
            {
                // Remove the partial file we just created (e.g. disk full)
                try { File.Delete(destPath); } catch { }
                throw;
            }
            return destPath;
        }
    }
}
