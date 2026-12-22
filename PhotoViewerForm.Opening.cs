using ImageMagick;
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    // Opens photos, including HEIC
    public partial class PhotoViewerForm
    {
        // HEIC/HEIF files start with a box whose type, at offset 4, is "ftyp"
        private static bool IsHeifData(byte[] data)
        {
            return data.Length >= 12 && data[4] == 'f' && data[5] == 't' && data[6] == 'y' && data[7] == 'p';
        }

        public void OpenFile(string filePath)
        {
            if (InvokeRequired)
            {
                Invoke(new Action<string>(OpenFile), filePath);
                return;
            }

            try
            {
                if (!File.Exists(filePath))
                {
                    UpdateStatus($"Error: File not found - {filePath}");
                    MessageBox.Show(
                        $"File not found:\n{filePath}",
                        "Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return;
                }

                // Restore first: the crop frame and zoom are worked out from the size of the visible window
                if (WindowState == FormWindowState.Minimized) ShowWindow(Handle, SW_RESTORE);

                // Only attempt to load common image extensions; still try to load other image types too
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                if (ext != ".jpg" && ext != ".jpeg" && ext != ".png" && ext != ".bmp" && ext != ".gif")
                {
                    // Still try to load but warn user in status
                    UpdateStatus($"Opening file (unsupported extension): {Path.GetFileName(filePath)}");
                }

                // Read file into memory then create image from memory to avoid locking the file
                byte[] bytes = File.ReadAllBytes(filePath);
                // Files that only have the extension (e.g. JPEG data named .heic) are opened like any other photo
                if ((ext == ".heic" || ext == ".heif") && IsHeifData(bytes))
                {
                    try
                    {
                        // Convert to JPEG in memory, which keeps the metadata, so System.Drawing can read it
                        using (var mag = new MagickImage(bytes, new MagickReadSettings { Format = MagickFormat.Heic }))
                        using (var ms = new MemoryStream())
                        {
                            mag.Write(ms, MagickFormat.Jpeg);
                            ms.Position = 0;
                            using (var img = Image.FromStream(ms))
                            {
                                LoadPhoto(img);
                            }
                        }
                    }
                    catch (Exception magEx)
                    {
                        UpdateStatus($"Error reading HEIC image: {magEx.Message}");
                        return;
                    }
                }
                else
                {
                    using (var ms = new MemoryStream(bytes))
                    using (var img = Image.FromStream(ms))
                    {
                        LoadPhoto(img);
                    }
                }

                string fileName = Path.GetFileName(filePath);
                currentFilePath = filePath;
                string fileSize = FormatFileSize(new FileInfo(filePath).Length);
                string timestamp = DateTime.Now.ToString("HH:mm:ss");

                // Bring application to foreground when a new file is opened
                try { BringToFrontAndActivate(); } catch { }

                int imgW = pictureBox.Image?.Width ?? 0;
                int imgH = pictureBox.Image?.Height ?? 0;

                UpdateStatus($"[{timestamp}] Opened: {fileName} ({fileSize}) - {imgW}x{imgH} (fitted to window)");

                pictureBox.Refresh();
            }
            catch (Exception ex)
            {
                UpdateStatus($"Error opening file: {ex.Message}");
                MessageBox.Show(
                $"Error opening file:\n{ex.Message}",
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            }
        }

        // Makes the decoded image the current photo: upright, framed to fill, with its details shown
        private void LoadPhoto(Image img)
        {
            // Free the previous photo first; the canvas can take up to 1 GB
            if (fullImage != null)
            {
                var old = fullImage;
                fullImage = null;
                old.Dispose();
            }

            if (originalImage != null)
            {
                var old = originalImage;
                originalImage = null;
                old.Dispose();
            }

            originalImage = new Bitmap(img);
            ApplyMetadata(img);
            gpsLocationAvailable = HasGpsTags(originalPropertyItems);

            rotationAngle = 0.0;
            ClearEnhancements();
            ReplaceCanvas(ImageGeometry.CreateCanvas(originalImage, enhancements), isRotated: false);
            fullImageClipCenter = new Point(fullImage.Width / 2, fullImage.Height / 2);

            // Pick the ratio that suits the photo, then zoom so that it fills the crop frame
            SetAspect(originalImage.Width > originalImage.Height ? "16:9" : "4:5");
            zoomFactor = ImageGeometry.maxZoomFactor(true, originalImage.Width, originalImage.Height, overlayRectangle.Width, overlayRectangle.Height);

            updatePictureBoxImage();
            ShowPhotoInfo();
        }

        // Keeps the photo's metadata for saving, and turns originalImage upright using its EXIF orientation
        private void ApplyMetadata(Image img)
        {
            try
            {
                var ids = img.PropertyIdList;
                if (ids != null && ids.Length >0)
                {
                    originalPropertyItems = new PropertyItem[ids.Length];
                    for (int i = 0; i < ids.Length; i++)
                    {
                        try
                        {
                            if (img.GetPropertyItem(ids[i]).Id == EXIFOrientationID)
                            {
                                // Handle EXIF Orientation tag to rotate the image to correct orientation
                                if (img.GetPropertyItem(ids[i]).Value.Length >= 2)
                                {
                                    ushort orientation = BitConverter.ToUInt16(img.GetPropertyItem(ids[i]).Value, 0);
                                    if (orientation == 3)
                                        originalImage.RotateFlip(RotateFlipType.Rotate180FlipNone);
                                    else if (orientation == 6)
                                        originalImage.RotateFlip(RotateFlipType.Rotate90FlipNone);
                                    else if (orientation == 8)
                                        originalImage.RotateFlip(RotateFlipType.Rotate270FlipNone);
                                }
                                // Don't set orientation metadata on the saved image since we already applied it;
                                // set to 1 (Horizontal)
                            }
                            else
                            {
                                originalPropertyItems[i] = img.GetPropertyItem(ids[i]);
                            }
                        }
                        catch { originalPropertyItems[i] = null; }
                    }
                }
                else
                {
                    originalPropertyItems = null;
                }
            }
            catch
            {
                originalPropertyItems = null;
            }
        }

        private string FormatFileSize(long bytes)
        {
            string[] sizes = { "B", "KB", "MB", "GB" };
            double size = bytes;
            int order = 0;

            while (size >= 1024 && order < sizes.Length - 1)
            {
                order++;
                size /= 1024;
            }

            return $"{size:0.##} {sizes[order]}";
        }
    }
}
