using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    // Draws the photo, crop frame and grid
    public partial class PhotoViewerForm
    {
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
                    double max = ImageGeometry.maxZoomFactor(false, originalImage.Width, originalImage.Height, overlayRectangle.Width, overlayRectangle.Height);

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
            overlayRectangle = ImageGeometry.computeOverlayRectangle(aspectRatio, pictureBox.ClientSize.Width, pictureBox.ClientSize.Height);

            if (originalImage != null)
            {
                // Compute zoomFactor limit based on new overlay size so we don't exceed source bounds
                double max = ImageGeometry.maxZoomFactor(false, originalImage.Width, originalImage.Height, overlayRectangle.Width > 0 ? overlayRectangle.Width : pictureBox.ClientSize.Width,
                overlayRectangle.Height > 0 ? overlayRectangle.Height : pictureBox.ClientSize.Height);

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

                Rectangle srcRect = ImageGeometry.GetOverlayRectangleOnFullImage(overlayRectangle, fullImageClipCenter, zoomFactor);

                bool diminishedQuality = false;
                if (!string.Equals(saveResolution, "Original", StringComparison.OrdinalIgnoreCase))
                {
                    Rectangle dstRect = ImageGeometry.GetFixedResolutionRect(aspectRatio,
                        saveResolution);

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
