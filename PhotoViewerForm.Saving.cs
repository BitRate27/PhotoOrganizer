using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    // Renders and saves the framed area
    public partial class PhotoViewerForm
    {
        // Renders the framed area as a JPEG, including metadata
        private MemoryStream EncodePhoto()
        {
            Rectangle srcRect = ImageGeometry.GetOverlayRectangleOnFullImage(overlayRectangle, fullImageClipCenter, zoomFactor);
            Rectangle dstRect = new Rectangle(0, 0, srcRect.Width, srcRect.Height);

            // If user did not selected Original, save at a fixed resolution depending on aspect and resolution
            if (!string.Equals(saveResolution, "Original", StringComparison.OrdinalIgnoreCase))
            {
                dstRect = ImageGeometry.GetFixedResolutionRect(aspectRatio,
                    saveResolution);
            }

            Image saveImage = ImageGeometry.ZoomImage(fullImage, srcRect, dstRect);

            using (var bmp = new Bitmap(dstRect.Width, dstRect.Height))
            using (var g = Graphics.FromImage(bmp))
            {
                g.DrawImage(saveImage, dstRect, dstRect, GraphicsUnit.Pixel);

                // Copy original metadata into the saved bitmap if available
                if (originalPropertyItems != null)
                {
                    foreach (var prop in originalPropertyItems)
                    {
                        if (prop == null) continue;
                        try
                        {
                            // Some property items may not be valid for the new image; ignore failures
                            if (prop.Id == EXIFOrientationID)
                            {
                                // EXIF Orientation tag: set to1 (Horizontal)
                                try
                                {
                                    var newProp = (PropertyItem)System.Runtime.Serialization.FormatterServices.GetUninitializedObject(typeof(PropertyItem));
                                    newProp.Id = 274;
                                    newProp.Type = 3; // SHORT
                                    newProp.Len = 2;
                                    newProp.Value = new byte[] { 1, 0 }; // little-endian1
                                    bmp.SetPropertyItem(newProp);
                                }
                                catch { }
                            }
                            else
                            {
                                try { bmp.SetPropertyItem(prop); } catch { }
                            }
                        }
                        catch { }
                    }
                }

                // Add ImageEditingSoftware (ID=42043) and ImageEditor (ID=42040)
                try
                {
                    // Helper to create a PropertyItem instance without public ctor
                    Func<int, short, byte[], PropertyItem> makeProp = (id, type, val) =>
                    {
                        var pi = (PropertyItem)System.Runtime.Serialization.FormatterServices.GetUninitializedObject(typeof(PropertyItem));
                        pi.Id = id;
                        pi.Type = type;
                        pi.Len = val?.Length ?? 0;
                        pi.Value = val;
                        return pi;
                    };

                    string software = "PhotoOrganizer (BitRate27)";
                    byte[] softwareBytes = Encoding.ASCII.GetBytes(software + "\0");
                    var softwareProp = makeProp(42043, 2, softwareBytes); // Type2 = ASCII
                    try { bmp.SetPropertyItem(softwareProp); } catch { }

                    string editor = Environment.UserName ?? string.Empty;
                    byte[] editorBytes = Encoding.ASCII.GetBytes(editor + "\0");
                    var editorProp = makeProp(42040, 2, editorBytes);
                    try { bmp.SetPropertyItem(editorProp); } catch { }
                }
                catch
                {
                    // ignore any failures creating/setting custom metadata
                }

                var encoded = new MemoryStream();
                bmp.Save(encoded, System.Drawing.Imaging.ImageFormat.Jpeg);
                return encoded;
            }
        }

        private string GetSaveFileName()
        {
            return string.IsNullOrEmpty(currentFilePath)
                ? "image_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".jpg"
                : Path.GetFileName(currentFilePath);
        }

        // Saves to the storage folder. If the file exists, asks whether to overwrite it or save a numbered copy.
        private void SavePhoto()
        {
            try
            {
                if (string.IsNullOrEmpty(storageFolderPath) || !Directory.Exists(storageFolderPath))
                {
                    MessageBox.Show(this, "Please select a storage folder first, using File > Folder...", "No Storage Folder", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (pictureBox.Image == null)
                {
                    UpdateStatus("No image to save");
                    return;
                }

                // Work out the photo and its name before asking: a new photo can arrive while the question is open
                string destPath = JpegFile.GetSavePath(storageFolderPath, GetSaveFileName());
                using (var encoded = EncodePhoto())
                {
                    var answer = File.Exists(destPath) ? AskOverwriteOrCopy(destPath) : DialogResult.No;
                    if (answer == DialogResult.Yes)
                    {
                        JpegFile.WriteOrReplaceFile(destPath, encoded);
                    }
                    else if (answer == DialogResult.No)
                    {
                        destPath = JpegFile.WriteToNewJpegFile(destPath, encoded);
                    }
                    else
                    {
                        UpdateStatus("Save cancelled");
                        return;
                    }
                    UpdateStatus($"Saved: {destPath}");
                }
            }
            catch (Exception ex)
            {
                ShowSaveError(ex);
            }
        }

        // Returns Yes to overwrite, No to save a copy, or Cancel
        private DialogResult AskOverwriteOrCopy(string existingPath)
        {
            bool isOpenedPhoto = !string.IsNullOrEmpty(currentFilePath)
                && string.Equals(Path.GetFullPath(currentFilePath), Path.GetFullPath(existingPath), StringComparison.OrdinalIgnoreCase);
            using (var dlg = new FileExistsDialog(existingPath, JpegFile.GetCopyPath(existingPath), isOpenedPhoto))
            {
                return dlg.ShowDialog(this);
            }
        }

        // Saves under a name the user picks. Replaces an existing file only if the user confirms it in the dialog.
        private void SavePhotoAs()
        {
            try
            {
                if (pictureBox.Image == null)
                {
                    UpdateStatus("No image to save");
                    return;
                }

                // Encode before showing the dialog: a new photo can arrive while it is open
                using (var encoded = EncodePhoto())
                using (var dlg = new SaveFileDialog())
                {
                    dlg.Title = "Save as";
                    dlg.Filter = "JPEG photo (*.jpg;*.jpeg)|*.jpg;*.jpeg";
                    dlg.DefaultExt = "jpg";
                    dlg.RestoreDirectory = true;
                    dlg.FileName = Path.GetFileNameWithoutExtension(GetSaveFileName()) + ".jpg";
                    if (!string.IsNullOrEmpty(storageFolderPath) && Directory.Exists(storageFolderPath)) dlg.InitialDirectory = storageFolderPath;
                    dlg.FileOk += (s, e) =>
                    {
                        if (JpegFile.IsJpegFileName(dlg.FileName)) return;
                        e.Cancel = true;
                        MessageBox.Show(this, "Photos are saved as JPEG. Please use a name ending in .jpg or .jpeg.", "Save as", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    };
                    if (dlg.ShowDialog(this) != DialogResult.OK) return;

                    JpegFile.WriteOrReplaceFile(dlg.FileName, encoded);
                    UpdateStatus($"Saved: {dlg.FileName}");
                }
            }
            catch (Exception ex)
            {
                ShowSaveError(ex);
            }
        }

        private void ShowSaveError(Exception ex)
        {
            UpdateStatus($"Error saving image: {ex.Message}");
            MessageBox.Show(this, ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
