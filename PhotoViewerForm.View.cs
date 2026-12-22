using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    // Draws the photo, crop frame and grid
    public partial class PhotoViewerForm
    {
        // Fits the crop frame to the current ratio and window size
        private void UpdateOverlayRectangle()
        {
            // Without a photo, Original falls back to 16:9
            double ratio = aspectRatio == OriginalAspect && originalImage != null
                ? originalImage.Width / (double)originalImage.Height
                : ImageGeometry.ParseAspectRatio(aspectRatio);
            overlayRectangle = ImageGeometry.computeOverlayRectangle(ratio, pictureBox.ClientSize.Width, pictureBox.ClientSize.Height);
        }

        // The zoom at which the photo just fills the crop frame, or just fits inside it
        private double GetZoomLimit(bool fill)
        {
            int frameW = overlayRectangle.Width > 0 ? overlayRectangle.Width : pictureBox.ClientSize.Width;
            int frameH = overlayRectangle.Height > 0 ? overlayRectangle.Height : pictureBox.ClientSize.Height;
            if (aspectRatio == OriginalAspect)
            {
                // The shapes match, so filling and fitting are the same. The longer side is the least affected by
                // the rounding of the frame, and GetCropOnFullImage uses it too.
                return originalImage.Width >= originalImage.Height
                    ? originalImage.Width / (double)frameW
                    : originalImage.Height / (double)frameH;
            }
            return ImageGeometry.maxZoomFactor(fill, originalImage.Width, originalImage.Height, frameW, frameH);
        }

        // The part of fullImage inside the crop frame, which is what gets saved
        private Rectangle GetCropOnFullImage()
        {
            Rectangle crop = ImageGeometry.GetOverlayRectangleOnFullImage(overlayRectangle, fullImageClipCenter, zoomFactor);
            if (aspectRatio != OriginalAspect || originalImage == null || fullImage == null) return crop;

            // Use the photo's exact shape: the frame is rounded to screen pixels, which are several photo pixels each
            Size photo = originalImage.Size;
            if (photo.Width >= photo.Height) crop.Height = Math.Max(1, (int)Math.Round(crop.Width * (double)photo.Height / photo.Width));
            else crop.Width = Math.Max(1, (int)Math.Round(crop.Height * (double)photo.Width / photo.Height));
            crop.X = fullImageClipCenter.X - crop.Width / 2;
            crop.Y = fullImageClipCenter.Y - crop.Height / 2;

            // When the whole photo is framed, match where it was drawn; halving odd sizes can be a pixel off
            if (crop.Size == photo && fullImageClipCenter == new Point(fullImage.Width / 2, fullImage.Height / 2))
            {
                crop.Location = new Point((fullImage.Width - photo.Width) / 2, (fullImage.Height - photo.Height) / 2);
            }
            return crop;
        }

        // The output size for the Low and High save resolutions
        private Rectangle GetPresetSaveRect()
        {
            return aspectRatio == OriginalAspect && originalImage != null
                ? ImageGeometry.GetResolutionRectForPhoto(originalImage.Size, saveResolution)
                : ImageGeometry.GetFixedResolutionRect(aspectRatio, saveResolution);
        }

        private void updatePictureBoxImage(bool fastPreview = false)
        {
            // Restart the countdown on every preview; a full-quality draw makes a pending one unnecessary
            fullQualityTimer.Stop();
            if (fastPreview) fullQualityTimer.Start();

            if (pictureBox.Image != null)
            {
                var old = pictureBox.Image;
                pictureBox.Image = null;
                old.Dispose();
            }
            if (fullImage != null)
            {
                int pbw = pictureBox.ClientSize.Width;
                int pbh = pictureBox.ClientSize.Height;

                if (pbw > 0 && pbh > 0)
                {
                    // Re-adjust zoomFactor to account for new pictureBox size
                    // Compute zoomFactor so that the original image fits into the picture box
                    double max = GetZoomLimit(fill: false);

                    // Ensure a sensible zoomFactor
                    zoomFactor = Math.Min(zoomFactor, max);

                    // Source rectangle size: try to match pictureBox size, but clamp to fullImage bounds
                    Rectangle srcArea = ImageGeometry.justifyRectangleInImage(fullImage, fullImageClipCenter,
                        (int)Math.Round((double)pbw * zoomFactor),
                        (int)Math.Round((double)pbh * zoomFactor));
                    Rectangle dstArea = new Rectangle(0, 0, pbw, pbh);

                    pictureBox.Image = ImageGeometry.ZoomImage(fullImage, srcArea, dstArea, fastPreview);
                }
            }
        }

        // Switches to a new canvas and frees the previous one
        private void ReplaceCanvas(Bitmap canvas, bool isRotated)
        {
            if (fullImage != null) { try { fullImage.Dispose(); } catch { } }
            fullImage = canvas;
            canvasIsRotated = isRotated;
        }

        private void PhotoViewerForm_Resize(object sender, EventArgs e)
        {
            // Recompute overlay rectangle using current aspect selection and new pictureBox size
            UpdateOverlayRectangle();

            if (originalImage != null)
            {
                // Compute zoomFactor limit based on new overlay size so we don't exceed source bounds
                double max = GetZoomLimit(fill: false);

                // Ensure a sensible zoomFactor
                zoomFactor = Math.Min(zoomFactor, max);
            }

            updatePictureBoxImage();
            pictureBox.Refresh();
        }

        private void PictureBox_Paint(object sender, PaintEventArgs e)
        {
            try
            {
                int w = pictureBox.ClientSize.Width;
                int h = pictureBox.ClientSize.Height;

                if (w <= 0 || h <= 0)
                    return;

                if (pictureBox.Image != null)
                {
                    // These also affect how the overlay below is blended
                    e.Graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    e.Graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    e.Graphics.CompositingQuality = CompositingQuality.HighQuality;
                }

                // PictureBox has already drawn the image; only redraw it if it doesn't match the control size
                if (pictureBox.Image != null && pictureBox.Image.Size != pictureBox.ClientSize)
                {
                    e.Graphics.DrawImage(pictureBox.Image, new Rectangle(0, 0, w, h));
                }

                int x = overlayRectangle.X;
                int y = overlayRectangle.Y;
                int rectW = overlayRectangle.Width;
                int rectH = overlayRectangle.Height;

                Rectangle srcRect = GetCropOnFullImage();

                bool diminishedQuality = false;
                if (!string.Equals(saveResolution, "Original", StringComparison.OrdinalIgnoreCase))
                {
                    Rectangle dstRect = GetPresetSaveRect();

                    // Show red border if the source rectangle is smaller than the destination rectangle
                    if (srcRect.Width < dstRect.Width || srcRect.Height < dstRect.Height)
                    {
                        diminishedQuality = true;
                    }
                }

                // Draw a semi-transparent border by filling the areas outside the inner rectangle.
                // The inner rectangle remains fully transparent so the image shows through.
                var overlayColor = Color.FromArgb(140, 0, 0, 0); // semi-transparent black
                using (var brush = new SolidBrush(overlayColor))
                {
                    // Top
                    e.Graphics.FillRectangle(brush, 0, 0, w, y);
                    // Bottom
                    e.Graphics.FillRectangle(brush, 0, y + rectH, w, h - (y + rectH));
                    // Left
                    e.Graphics.FillRectangle(brush, 0, y, x, rectH);
                    // Right
                    e.Graphics.FillRectangle(brush, x + rectW, y, w - (x + rectW), rectH);
                }
                // If requested, draw a grid inside the overlay rectangle
                if (showRotationGrid)
                {
                    var aspect = aspectRatio;
                    int cols = 16, rows = 9;
                    if (string.Equals(aspect, "4:5", StringComparison.OrdinalIgnoreCase)) { cols = 4; rows = 5; }
                    else if (string.Equals(aspect, "Square", StringComparison.OrdinalIgnoreCase)) { cols = 5; rows = 5; }
                    else if (string.Equals(aspect, "16:9", StringComparison.OrdinalIgnoreCase)) { cols = 16; rows = 9; }
                    else if (aspect == OriginalAspect && rectW > 0 && rectH > 0)
                    {
                        // About square cells, with 6 along the shorter side
                        double cell = Math.Min(rectW, rectH) / 6.0;
                        cols = (int)Math.Round(rectW / cell);
                        rows = (int)Math.Round(rectH / cell);
                    }

                    if (cols > 0 && rows > 0 && rectW > 0 && rectH > 0)
                    {
                        using (var pen = new Pen(Color.FromArgb(180, 255, 255, 255), 1))
                        {
                            pen.DashStyle = DashStyle.Solid;
                            float cellW = rectW / (float)cols;
                            float cellH = rectH / (float)rows;

                            // draw vertical lines
                            for (int i = 1; i < cols; i++)
                            {
                                float gx = x + i * cellW;
                                e.Graphics.DrawLine(pen, gx, y, gx, y + rectH);
                            }

                            // draw horizontal lines
                            for (int j = 1; j < rows; j++)
                            {
                                float gy = y + j * cellH;
                                e.Graphics.DrawLine(pen, x, gy, x + rectW, gy);
                            }
                        }
                    }
                }
                // Optionally draw a thin border line to delineate the inner rectangle
                using (var pen = new Pen(diminishedQuality ? Color.Red : Color.FromArgb(200, 255, 255, 255), 1))
                {
                    e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    e.Graphics.DrawRectangle(pen, x, y, rectW - 1, rectH - 1);
                }

                // Draw rubberband line if right-dragging
                if (isRightDragging)
                {
                    try
                    {
                        using (var rbPen = new Pen(Color.Yellow, 2))
                        {
                            rbPen.DashStyle = DashStyle.Solid;
                            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                            e.Graphics.DrawLine(rbPen, rightDragStart, rightDragCurrent);
                        }
                    }
                    catch { }
                }
            }
            catch
            {
                // swallow any painting exceptions
            }
        }
    }
}
