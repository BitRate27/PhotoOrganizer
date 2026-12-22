using System;
using System.Drawing;

namespace PhotoFileViewer
{
    // The Edit menu commands
    public partial class PhotoViewerForm
    {
        // Removes any fine rotation by redrawing the canvas from the original image
        private void ResetRotation()
        {
            try
            {
                if (originalImage == null) return;
                rotationAngle = 0.0;
                ReplaceCanvas(ImageGeometry.CreateRotatedCanvas(originalImage, rotationAngle));
                updatePictureBoxImage();
                pictureBox.Refresh();
                UpdateStatus($"Image rotated {rotationAngle:0.00}°");
            }
            catch (Exception ex)
            {
                UpdateStatus($"Error rotating image: {ex.Message}");
            }
        }

        private void RotateClockwise()
        {
            try
            {
                if (originalImage == null)
                {
                    UpdateStatus("No image to rotate");
                    return;
                }

                // Rotate the original image90° clockwise
                originalImage.RotateFlip(RotateFlipType.Rotate90FlipNone);

                ReplaceCanvas(ImageGeometry.CreateCanvas(originalImage));
                fullImageClipCenter = new Point(fullImage.Width /2, fullImage.Height /2);

                updatePictureBoxImage();
                pictureBox.Refresh();
                UpdateStatus("Image rotated 90° clockwise");
            }
            catch (Exception ex)
            {
                UpdateStatus($"Error rotating image: {ex.Message}");
            }
        }

        private void FlipHorizontal()
        {
            try
            {
                if (fullImage != null)
                {
                    fullImage.RotateFlip(RotateFlipType.RotateNoneFlipX);
                    if (originalImage != null)
                    {
                        originalImage.RotateFlip(RotateFlipType.RotateNoneFlipX);
                    }
                    fullImageClipCenter = new Point(fullImage.Width - fullImageClipCenter.X, fullImageClipCenter.Y);
                    updatePictureBoxImage();
                    pictureBox.Refresh();
                    UpdateStatus("Image flipped horizontally");
                }
                else
                {
                    UpdateStatus("No image to flip");
                }
            }
            catch (Exception ex)
            {
                UpdateStatus($"Error flipping image: {ex.Message}");
            }
        }

        private void ShowAll()
        {
            try
            {
                if (originalImage == null || pictureBox == null)
                {
                    UpdateStatus("No image to fit");
                    return;
                }

                zoomFactor = ImageGeometry.maxZoomFactor(false, originalImage.Width, originalImage.Height, overlayRectangle.Width, overlayRectangle.Height);
                if (fullImage != null)
                {
                    fullImageClipCenter = new Point(fullImage.Width / 2, fullImage.Height / 2);
                }

                updatePictureBoxImage();
                pictureBox.Refresh();
                UpdateStatus($"Show all — zoomFactor set: {zoomFactor:0.00}");
            }
            catch (Exception ex)
            {
                UpdateStatus($"Error fitting image: {ex.Message}");
            }
        }

        private void FillFrame()
        {
            try
            {
                if (originalImage == null || pictureBox == null)
                {
                    UpdateStatus("No image to fit");
                    return;
                }

                zoomFactor = ImageGeometry.maxZoomFactor(true, originalImage.Width, originalImage.Height, overlayRectangle.Width, overlayRectangle.Height);
                if (fullImage != null)
                {
                    fullImageClipCenter = new Point(fullImage.Width / 2, fullImage.Height / 2);
                }

                updatePictureBoxImage();
                pictureBox.Refresh();
                UpdateStatus($"Fill — zoomFactor set: {zoomFactor:0.00}");
            }
            catch (Exception ex)
            {
                UpdateStatus($"Error fitting image: {ex.Message}");
            }
        }
    }
}
