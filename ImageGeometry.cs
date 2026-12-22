using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

namespace PhotoFileViewer
{
    // Zoom, crop and output size calculations, canvas drawing and image scaling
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

        public static Rectangle computeOverlayRectangle(double ratio, int w, int h)
        {
            const int overlayPadding = 15;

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

        // The High or Low output size for a photo's own shape: as large as fits the 16:9 preset, or its portrait version
        public static Rectangle GetResolutionRectForPhoto(Size photo, string resolution)
        {
            bool landscape = photo.Width >= photo.Height;
            Rectangle limit = GetFixedResolutionRect(landscape ? "16:9" : "9:16", resolution);
            double scale = Math.Min(limit.Width / (double)photo.Width, limit.Height / (double)photo.Height);
            return new Rectangle(0, 0,
                Math.Max(1, (int)Math.Round(photo.Width * scale)),
                Math.Max(1, (int)Math.Round(photo.Height * scale)));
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

        // Draws the photo in the center of a new canvas
        public static Bitmap CreateCanvas(Image photo, Enhancements enhancements)
        {
            var canvas = CreateBlankCanvas(photo);
            DrawPhoto(canvas, photo, enhancements);
            return canvas;
        }

        // As CreateCanvas, but turns the photo by an angle in degrees. The drawing settings differ, so even
        // at 0 degrees the result is not guaranteed to match CreateCanvas exactly.
        public static Bitmap CreateRotatedCanvas(Image photo, double angle, Enhancements enhancements)
        {
            var canvas = CreateBlankCanvas(photo);
            DrawRotatedPhoto(canvas, photo, angle, enhancements);
            return canvas;
        }

        // Replaces the contents of a canvas made by CreateCanvas
        public static void DrawPhoto(Image canvas, Image photo, Enhancements enhancements)
        {
            using (var g = Graphics.FromImage(canvas))
            {
                g.Clear(Color.Black);
                int offsetX = (canvas.Width - photo.Width) / 2;
                int offsetY = (canvas.Height - photo.Height) / 2;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                DrawEnhanced(g, photo, offsetX, offsetY, enhancements);
            }
        }

        // Replaces the contents of a canvas made by CreateRotatedCanvas
        public static void DrawRotatedPhoto(Image canvas, Image photo, double angle, Enhancements enhancements)
        {
            using (var g = Graphics.FromImage(canvas))
            {
                g.Clear(Color.Black);
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.CompositingQuality = CompositingQuality.HighQuality;
                g.TranslateTransform(canvas.Width / 2f, canvas.Height / 2f);
                g.RotateTransform((float)angle);
                g.TranslateTransform(-photo.Width / 2f, -photo.Height / 2f);
                DrawEnhanced(g, photo, 0, 0, enhancements);
            }
        }

        private static void DrawEnhanced(Graphics g, Image photo, int x, int y, Enhancements enhancements)
        {
            using (var attributes = enhancements.CreateImageAttributes())
            {
                if (attributes == null) g.DrawImage(photo, x, y, photo.Width, photo.Height);
                else g.DrawImage(photo, new Rectangle(x, y, photo.Width, photo.Height), 0, 0, photo.Width, photo.Height, GraphicsUnit.Pixel, attributes);
            }
        }

        // A square 3x the photo's longest side, which leaves room to pan and rotate
        private static Bitmap CreateBlankCanvas(Image photo)
        {
            int size = Math.Min(16000, Math.Max(photo.Width, photo.Height) * 3);
            return new Bitmap(size, size, PixelFormat.Format32bppPArgb); // fastest format for GDI+ to draw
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
            // Rounding to whole pixels can move the source width this far from an exact match
            double dstRatio = dstArea.Width / (double)dstArea.Height;
            bool matches = Math.Abs(srcArea.Width - srcArea.Height * dstRatio) <= Math.Max(1.0, dstRatio);
            if (!matches && (dstArea.Width / dstArea.Height) != (srcArea.Width / srcArea.Height))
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

        // Finds the photo edges that lie inside the crop, leaving a gap wider than the tolerance. For each, gives
        // its side and how far to move the crop to close the gap. A photo with fine rotation has slanted edges:
        // the crop then moves at right angles to the edge, until its farthest corner touches it.
        public static List<(string Name, Point CropShift)> FindEdgesInCrop(Size photo, double angle, Size canvas, Rectangle crop, double tolerance)
        {
            double radians = angle * Math.PI / 180.0;
            double cos = Math.Cos(radians), sin = Math.Sin(radians);
            // Direction out of the photo through each edge, and the edge's distance from the photo's center
            var sides = new[]
            {
                (X: -cos, Y: -sin, Distance: photo.Width / 2.0),
                (X: cos, Y: sin, Distance: photo.Width / 2.0),
                (X: sin, Y: -cos, Distance: photo.Height / 2.0),
                (X: -sin, Y: cos, Distance: photo.Height / 2.0)
            };

            // Crop position measured from the photo's center, which is the center of the canvas
            double left = crop.Left - canvas.Width / 2.0, right = crop.Right - canvas.Width / 2.0;
            double top = crop.Top - canvas.Height / 2.0, bottom = crop.Bottom - canvas.Height / 2.0;

            var found = new List<(string Name, Point CropShift)>();
            foreach (var side in sides)
            {
                double farthest = Math.Max(left * side.X, right * side.X) + Math.Max(top * side.Y, bottom * side.Y);
                double gap = farthest - side.Distance;
                if (gap <= tolerance) continue;

                string name = Math.Abs(side.X) > Math.Abs(side.Y)
                    ? (side.X < 0 ? "left" : "right")
                    : (side.Y < 0 ? "top" : "bottom");
                found.Add((name, new Point(RoundAwayFromZero(-side.X * gap), RoundAwayFromZero(-side.Y * gap))));
            }
            return found;
        }

        // Rounds up in size so that no sliver of the gap is left; the small allowance absorbs floating-point error
        private static int RoundAwayFromZero(double value)
        {
            return Math.Sign(value) * (int)Math.Ceiling(Math.Abs(value) - 1e-6);
        }
    }
}
