using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

namespace PhotoFileViewer
{
    // Zoom, crop and output size calculations, and image scaling
    internal static class ImageGeometry
    {
        public static double maxZoomFactor(bool fill, int imageW, int imageH, int w, int h)
        {
            // Compute zoomFactor so that the full original image fits into the picture box
            double fx = imageW / (double)w;
            double fy = imageH / (double)h;
            double target = fill ? Math.Min(fx, fy) : Math.Max(fx, fy);
            return target;
        }

        public static Rectangle justifyRectangleInImage(Image source, Point center, int w, int h)
        {
            if (source == null) throw new ArgumentNullException(nameof(source));
            // Clamp rect to image bounds

            Rectangle srcArea = new Rectangle(center.X - w / 2, center.Y - h / 2, w, h);

            if (srcArea.IsEmpty || srcArea.Width <= 0 || srcArea.Height <= 0 ||
                srcArea.Width > source.Width || srcArea.Height > source.Height)
            {
                return Rectangle.Empty;
            }

            if (srcArea.X < 0) srcArea.X = 0;
            if (srcArea.Y < 0) srcArea.Y = 0;

            if (srcArea.X + srcArea.Width > source.Width) srcArea.X = source.Width - srcArea.Width;
            if (srcArea.Y + srcArea.Height > source.Height) srcArea.Y = source.Height - srcArea.Height;

            Rectangle imgBounds = new Rectangle(0, 0, source.Width, source.Height);
            Rectangle justified = Rectangle.Intersect(imgBounds, srcArea);

            if (justified.IsEmpty || justified.Width <= 0 || justified.Height <= 0)
            {
                return Rectangle.Empty;
            }
            return justified;

        }

        public static Rectangle computeOverlayRectangle(string aspectRatio, int w, int h)
        {
            const int overlayPadding = 15;

            double ratio = ParseAspectRatio(aspectRatio);
            if (ratio <= 0)
                return Rectangle.Empty;

            double controlRatio = (double)w / h;
            int rectW, rectH;
            if (controlRatio > ratio)
            {
                // height limits
                rectH = h - (overlayPadding * 2);
                rectW = (int)Math.Round((h - (overlayPadding * 2)) * ratio);
            }
            else
            {
                // width limits
                rectW = w - (overlayPadding * 2);
                rectH = (int)Math.Round((w - (overlayPadding * 2)) / ratio);
            }

            int x = (w - rectW) / 2;
            int y = (h - rectH) / 2;

            // store overlay coordinates for future use
            return new Rectangle(x, y, rectW, rectH);
        }

        // Returns a Rectangle with width and height chosen from fixed presets
        // based on the aspect ratio string and resolution string.
        // Aspect may be e.g. "16:9", "9:16", "Square", "4:5" (case-insensitive).
        // Resolution is "High" or "Low" (case-insensitive).
        public static Rectangle GetFixedResolutionRect(string aspect, string resolution)
        {
            if (string.IsNullOrEmpty(aspect) || string.IsNullOrEmpty(resolution))
                return Rectangle.Empty;

            string a = aspect.Trim();
            string r = resolution.Trim();

            bool high = r.Equals("High", StringComparison.OrdinalIgnoreCase);

            int w = 0, h = 0;

            if (a.Equals("16:9", StringComparison.OrdinalIgnoreCase))
            {
                if (high) { w = 3840; h = 2160; }
                else { w = 1920; h = 1080; }
            }
            else if (a.Equals("9:16", StringComparison.OrdinalIgnoreCase))
            {
                // portrait version of16:9
                if (high) { w = 2160; h = 3840; }
                else { w = 1080; h = 1920; }
            }
            else if (a.Equals("Square", StringComparison.OrdinalIgnoreCase))
            {
                if (high) { w = 2048; h = 2048; }
                else { w = 1080; h = 1080; }
            }
            else if (a.Equals("4:5", StringComparison.OrdinalIgnoreCase))
            {
                // portrait4:5 (width smaller)
                if (high) { w = 2160; h = 2700; }
                else { w = 1080; h = 1350; }
            }
            else if (a.Equals("5:4", StringComparison.OrdinalIgnoreCase))
            {
                // landscape5:4 (swap4:5)
                if (high) { w = 2700; h = 2160; }
                else { w = 1350; h = 1080; }
            }
            else
            {
                return Rectangle.Empty;
            }

            return new Rectangle(0, 0, w, h);
        }

        public static double ParseAspectRatio(string s)
        {
            if (string.IsNullOrEmpty(s)) return 16.0 / 9.0;
            if (s.Equals("Square", StringComparison.OrdinalIgnoreCase)) return 1.0;
            var parts = s.Split(':');
            if (parts.Length == 2 && double.TryParse(parts[0], out double a) && double.TryParse(parts[1], out double b) && b != 0)
            {
                return a / b;
            }
            return 16.0 / 9.0;
        }

        // Clip the given image to the provided rectangle (inclusive). Returns a new Image (Bitmap).
        public static Image ClipImage(Image source, Rectangle rect)
        {
            if (source == null) throw new ArgumentNullException(nameof(source));

            // Clamp rect to source bounds
            Rectangle srcBounds = new Rectangle(0, 0, source.Width, source.Height);
            Rectangle clip = Rectangle.Intersect(srcBounds, rect);

            if (clip.IsEmpty || clip.Width <= 0 || clip.Height <= 0)
            {
                return null;
            }

            var bmp = new Bitmap(clip.Width, clip.Height);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.CompositingQuality = CompositingQuality.HighQuality;
                // Draw the requested region of the source into the new bitmap
                g.DrawImage(source, new Rectangle(0, 0, clip.Width, clip.Height), clip, GraphicsUnit.Pixel);
            }

            return bmp;
        }

        // Zoom the image around the given center. Takes and area of the source (srcArea) and make returns a new image
        // the size of the destination area (dstArea). fastPreview trades quality for speed; never use it for saving.
        public static Image ZoomImage(Image source, Rectangle srcArea, Rectangle dstArea, bool fastPreview = false)
        {
            if (source == null) throw new ArgumentNullException(nameof(source));

            if (srcArea.IsEmpty || dstArea.Height <= 0 || srcArea.Height <= 0)
            {
                return null;
            }   
            if ((dstArea.Width / dstArea.Height) != (srcArea.Width / srcArea.Height))
            {
                // Aspect ratios do not match; cannot scale properly
                return null;
            }

            var bmp = new Bitmap(dstArea.Width, dstArea.Height, PixelFormat.Format32bppPArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                if (fastPreview)
                {
                    g.InterpolationMode = InterpolationMode.NearestNeighbor;
                    g.CompositingMode = CompositingMode.SourceCopy;
                }
                else
                {
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.CompositingQuality = CompositingQuality.HighQuality;
                }
                g.DrawImage(source, dstArea, srcArea, GraphicsUnit.Pixel);
            }

            return bmp;
        }

        public static Rectangle GetOverlayRectangleOnFullImage(Rectangle overlayRect, Point fullImageCenter, double zoomFactor)
        {
            int srcW = (int)Math.Round((double)overlayRect.Width * zoomFactor);
            int srcH = (int)Math.Round((double)overlayRect.Height * zoomFactor);
            int srcX = fullImageCenter.X - (srcW /2);
            int srcY = fullImageCenter.Y - (srcH /2);
            return new Rectangle(srcX, srcY, srcW, srcH);
        }
    }
}
