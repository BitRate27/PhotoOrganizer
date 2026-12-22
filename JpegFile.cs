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

        // Writes JPEG data to a new file in the folder and returns its path. Never overwrites an existing
        // file: adds " (1)", " (2)", ... when the name is taken. Non-JPEG extensions are replaced with .jpg.
        public static string WriteToNewJpegFile(string folder, string sourceFileName, MemoryStream jpegData)
        {
            string baseName = Path.GetFileNameWithoutExtension(sourceFileName);
            string ext = Path.GetExtension(sourceFileName);
            if (!IsJpegFileName(sourceFileName)) ext = ".jpg";

            string destPath = Path.Combine(folder, baseName + ext);
            FileStream file = null;
            for (int n = 1; file == null; n++)
            {
                try
                {
                    // CreateNew fails if the file exists, so an existing photo can never be replaced
                    file = new FileStream(destPath, FileMode.CreateNew, FileAccess.Write);
                }
                catch (IOException) when (File.Exists(destPath))
                {
                    destPath = Path.Combine(folder, $"{baseName} ({n}){ext}");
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
