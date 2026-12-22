using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    // Wheel zoom, left-drag to pan and right-drag to level
    public partial class PhotoViewerForm
    {
        private void PictureBox_MouseWheel(object sender, MouseEventArgs e)
        {
            try
            {
                if (fullImage == null) return;

                int pbW = pictureBox.ClientSize.Width;
                int pbH = pictureBox.ClientSize.Height;
                if (pbW <= 0 || pbH <= 0) return;

                // Source area before zoom
                int srcW1 = (int)Math.Round((double)pbW * zoomFactor);
                int srcH1 = (int)Math.Round((double)pbH * zoomFactor);
                var srcArea1 = ImageGeometry.justifyRectangleInImage(fullImage, fullImageClipCenter, srcW1, srcH1);
                if (srcArea1.IsEmpty) return;

                // Mouse position in pictureBox
                var mouseX = e.X;
                var mouseY = e.Y;

                // Full-image point under mouse before zoom
                double px = srcArea1.X + (mouseX / (double)pbW) * srcArea1.Width;
                double py = srcArea1.Y + (mouseY / (double)pbH) * srcArea1.Height;

                // Multiplicative step factor —10% per wheel step (can be tuned)
                // If Control is pressed, use a finer step
                double stepFactor = (ModifierKeys & Keys.Control) == Keys.Control ? 1.025 : 1.1;

                if (e.Delta > 0)
                {
                    double max = ImageGeometry.maxZoomFactor(false, originalImage.Width, originalImage.Height,
                    overlayRectangle.Width > 0 ? overlayRectangle.Width : pbW,
                    overlayRectangle.Height > 0 ? overlayRectangle.Height : pbH);
                    zoomFactor = Math.Min(max, zoomFactor * stepFactor);
                }
                else if (e.Delta < 0)
                {
                    zoomFactor = Math.Max(0.1, zoomFactor / stepFactor);
                }

                // New source size after zoom
                int srcW2 = (int)Math.Round((double)pbW * zoomFactor);
                int srcH2 = (int)Math.Round((double)pbH * zoomFactor);

                // Desired source origin so that px,py maps to same mouse position
                double desiredSrcX = px - (mouseX / (double)pbW) * srcW2;
                double desiredSrcY = py - (mouseY / (double)pbH) * srcH2;

                double desiredCenterX = desiredSrcX + srcW2 / 2.0;
                double desiredCenterY = desiredSrcY + srcH2 / 2.0;

                var tentativeCenter = new Point((int)Math.Round(desiredCenterX), (int)Math.Round(desiredCenterY));
                var srcArea2 = ImageGeometry.justifyRectangleInImage(fullImage, tentativeCenter, srcW2, srcH2);
                if (!srcArea2.IsEmpty)
                {
                    fullImageClipCenter = new Point(srcArea2.X + srcArea2.Width / 2, srcArea2.Y + srcArea2.Height / 2);
                }

                UpdateStatus($"Zoom factor: {zoomFactor:0.00}");
                updatePictureBoxImage(fastPreview: true);
                pictureBox.Refresh();
            }
            catch (Exception ex)
            {
                UpdateStatus($"Error adjusting zoom: {ex.Message}");
            }
        }

        private void PictureBox_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                if (fullImage == null) return;

                isDraggingClip = true;
                dragStartMouse = e.Location;
                dragStartCenter = fullImageClipCenter;
                Cursor = Cursors.Hand;
                pictureBox.Capture = true;
                return;
            }

            if (e.Button == MouseButtons.Right)
            {
                // Start rubberband rotation
                isRightDragging = true;
                rightDragStart = e.Location;
                rightDragCurrent = e.Location;
                pictureBox.Capture = true;
                Cursor = Cursors.Cross;
                pictureBox.Invalidate();
            }
        }

        private void PictureBox_MouseMove(object sender, MouseEventArgs e)
        {
            if (isRightDragging)
            {
                rightDragCurrent = e.Location;
                // Erase previous line by invalidating (causes Paint to redraw without previous line)
                pictureBox.Invalidate();
                return;
            }

            if (!isDraggingClip || fullImage == null) return;

            int pbw = pictureBox.ClientSize.Width;
            int pbh = pictureBox.ClientSize.Height;
            if (pbw <= 0 || pbh <= 0) return;

            // Source rectangle size used in Paint
            int srcW = Math.Min(fullImage.Width, pbw);
            int srcH = Math.Min(fullImage.Height, pbh);

            int dx = e.Location.X - dragStartMouse.X;
            int dy = e.Location.Y - dragStartMouse.Y;

            // Map display delta to source delta and update center (subtract so content follows cursor)
            int deltaSrcX = (int)Math.Round(dx * (double)srcW / pbw);
            int deltaSrcY = (int)Math.Round(dy * (double)srcH / pbh);

            int newCenterX = dragStartCenter.X - (int)Math.Round((double)deltaSrcX * zoomFactor);
            int newCenterY = dragStartCenter.Y - (int)Math.Round((double)deltaSrcY * zoomFactor);

            // Clamp to image bounds
            newCenterX = Math.Max(0, Math.Min(newCenterX, fullImage.Width - 1));
            newCenterY = Math.Max(0, Math.Min(newCenterY, fullImage.Height - 1));

            fullImageClipCenter = new Point(newCenterX, newCenterY);
            updatePictureBoxImage(fastPreview: true);
            pictureBox.Refresh();
        }

        private void PictureBox_MouseUp(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                isDraggingClip = false;
                Cursor = Cursors.Default;
                pictureBox.Capture = false;
                return;
            }

            if (e.Button == MouseButtons.Right && isRightDragging)
            {
                // Finalize rotation based on rubberband angle
                isRightDragging = false;
                pictureBox.Capture = false;
                Cursor = Cursors.Default;

                // Compute angle in degrees from the rubberband line
                double dx = rightDragCurrent.X - rightDragStart.X;
                double dy = rightDragCurrent.Y - rightDragStart.Y;
                if (dx == 0 && dy == 0)
                {
                    // No movement; nothing to do
                    pictureBox.Invalidate();
                    return;
                }

                double angleDeg = 0.0;

                // To provide a more intuitive rotation feel, we can choose to compute the angle
                // based on the dominant direction of the drag.
                if ((dx <= 0.0) && (dy <= 0.0)) // A
                {
                    angleDeg = Math.Atan2(-dy, -dx) * (180.0 / Math.PI);
                }
                else if ((dx >= 0.0) && (dy <= 0.0)) // B
                {
                    angleDeg = Math.Atan2(dy, dx) * (180.0 / Math.PI);
                }
                else if ((dx <= 0.0) && (dy >= 0.0)) // C
                {
                    angleDeg = Math.Atan2(-dy, -dx) * (180.0 / Math.PI);
                }
                else // D
                {
                    angleDeg = Math.Atan2(dy, dx) * (180.0 / Math.PI);
                }

                // Calculate size of an unrotated image (same aspect ratio as original) that will fit completely
                // inside the originalImage rotated by -angleDeg. We compute the maximal uniform scale factor s (<=1)
                // such that a rectangle of size s*W x s*H, when rotated by -angleDeg, fits entirely within the
                // original image bounds. This assumes the candidate rectangle is centered.
                int fitW = 0, fitH = 0;
                try
                {
                    if (originalImage != null)
                    {
                        double theta = -angleDeg * Math.PI / 180.0; // rotation in radians
                        double W0 = originalImage.Width;
                        double H0 = originalImage.Height;

                        // Use absolute values of sin/cos because symmetry
                        double c = Math.Abs(Math.Cos(theta));
                        double s = Math.Abs(Math.Sin(theta));

                        // Axis-aligned bounding box of rotated rectangle (w,h) is:
                        // bboxW = w*c + h*s
                        // bboxH = w*s + h*c
                        // For w = scale*W0, h = scale*H0 we require:
                        // scale*(W0*c + H0*s) <= W0
                        // scale*(W0*s + H0*c) <= H0
                        // Solve for scale limits
                        double denomW = W0 * c + H0 * s;
                        double denomH = W0 * s + H0 * c;

                        double scaleLimitW = denomW > 1e-9 ? (W0 / denomW) : double.MaxValue;
                        double scaleLimitH = denomH > 1e-9 ? (H0 / denomH) : double.MaxValue;

                        double scale = Math.Min(1.0, Math.Min(scaleLimitW, scaleLimitH));

                        fitW = Math.Max(1, (int)Math.Round(scale * W0));
                        fitH = Math.Max(1, (int)Math.Round(scale * H0));

                        UpdateStatus($"Max unrotated fit inside rotated image: {fitW}x{fitH} (scale {scale:0.000})");

                        // Compute zoomFactor so that the original image fits into the picture box
                        zoomFactor = ImageGeometry.maxZoomFactor(true, fitW, fitH, overlayRectangle.Width, overlayRectangle.Height);
                    }
                }
                catch { }

                // Apply rotation
                try
                {
                    // Reuse the same CPU rotate logic used elsewhere
                    rotationAngle = -angleDeg;
                    int max = Math.Max(originalImage.Width, originalImage.Height);
                    int fullW = Math.Min(16000, max * 3);
                    int fullH = Math.Min(16000, max * 3);
                    var big = new Bitmap(fullW, fullH, PixelFormat.Format32bppPArgb); // fastest format for GDI+ to draw
                    using (var g = Graphics.FromImage(big))
                    {
                        g.Clear(Color.Black);
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.CompositingQuality = CompositingQuality.HighQuality;
                        g.TranslateTransform(fullW / 2f, fullH / 2f);
                        g.RotateTransform((float)rotationAngle);
                        g.TranslateTransform(-originalImage.Width / 2f, -originalImage.Height / 2f);
                        g.DrawImage(originalImage, 0, 0, originalImage.Width, originalImage.Height);
                        g.ResetTransform();
                    }
                    if (fullImage != null) { try { fullImage.Dispose(); } catch { } fullImage = null; }
                    fullImage = big;
                    fullImageClipCenter = new Point(fullImage.Width / 2, fullImage.Height / 2);
                    updatePictureBoxImage();
                    pictureBox.Refresh();
                    UpdateStatus($"Image rotated {rotationAngle:0.00}°");
                }
                catch (Exception ex)
                {
                    UpdateStatus($"Error rotating image: {ex.Message}");
                }

                // Erase last line by invalidating
                pictureBox.Invalidate();
            }
        }
    }
}
