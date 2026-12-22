using System;
using System.Drawing;
using System.Linq;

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
                ReplaceCanvas(ImageGeometry.CreateRotatedCanvas(originalImage, rotationAngle, enhancements), isRotated: true);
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

                double shownShare = zoomFactor / GetZoomLimit(fill: false);

                // Rotate the original image90° clockwise
                originalImage.RotateFlip(RotateFlipType.Rotate90FlipNone);

                rotationAngle = 0.0;
                ReplaceCanvas(ImageGeometry.CreateCanvas(originalImage, enhancements), isRotated: false);
                fullImageClipCenter = new Point(fullImage.Width /2, fullImage.Height /2);
                if (aspectRatio == OriginalAspect)
                {
                    // The frame turns with the photo; keep the same share of the photo in it
                    UpdateOverlayRectangle();
                    zoomFactor = shownShare * GetZoomLimit(fill: false);
                }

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
                    rotationAngle = -rotationAngle; // the mirrored canvas leans the other way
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

                zoomFactor = GetZoomLimit(fill: false);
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

                zoomFactor = GetZoomLimit(fill: true);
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

        // If exactly one edge of the photo is inside the crop frame, moves the photo so that edge meets the frame
        private void JustifyPhoto()
        {
            try
            {
                if (originalImage == null || fullImage == null)
                {
                    UpdateStatus("No image to justify");
                    return;
                }

                Rectangle crop = GetCropOnFullImage();
                // Ignore gaps too thin to see: Fill can leave them because of rounding
                double tolerance = Math.Max(1.0, zoomFactor);
                var edges = ImageGeometry.FindEdgesInCrop(originalImage.Size, rotationAngle, fullImage.Size, crop, tolerance);

                if (edges.Count == 0)
                {
                    UpdateStatus("Nothing to justify: no edge of the photo is inside the crop area");
                    return;
                }
                if (edges.Count > 1)
                {
                    UpdateStatus($"Can't justify: {edges.Count} edges of the photo are inside the crop area ({string.Join(", ", edges.Select(edge => edge.Name))})");
                    return;
                }

                fullImageClipCenter.Offset(edges[0].CropShift);
                updatePictureBoxImage();
                pictureBox.Refresh();
                UpdateStatus($"Photo justified to the {edges[0].Name} of the crop area");
            }
            catch (Exception ex)
            {
                UpdateStatus($"Error justifying image: {ex.Message}");
            }
        }
    }
}
