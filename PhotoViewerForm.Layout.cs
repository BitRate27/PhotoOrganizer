using System;
using System.Drawing;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    // Builds the window
    public partial class PhotoViewerForm
    {
        private void InitializeComponent()
        {
            this.Text = "Photo Organizer";
            this.Size = new Size(700, 500);
            this.StartPosition = FormStartPosition.CenterScreen;

            // Status label (will be in bottom row)
            statusLabel = new Label
            {
                // Placed in layout's last row
                Text = "",
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                Padding = new Padding(10, 5, 10, 5),
                Margin = new Padding(0),
                BackColor = Color.LightBlue,
                Dock = DockStyle.Fill
            };

            // Photo info label (shows original image resolution)
            photoInfo = new Label
            {
                Text = "",
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI",10, FontStyle.Regular),
                Padding = new Padding(10,5,10,5),
                BackColor = Color.LightBlue,
                Dock = DockStyle.Left,
                AutoSize = true
            };

            // TextBox for user to paste lat,long when no GPS EXIF is available. Initially hidden.
            locationInputTextBox = new TextBox
            {
                Visible = false,
                Width =300,
                Dock = DockStyle.Right,
                Margin = new Padding(10,3,10,3)
            };
            locationInputTextBox.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                    try { HandleLocationInput(locationInputTextBox.Text); } catch { }
                }
            };

            // Panel to contain photoInfo label and optional location input textbox
            var photoInfoPanel = new Panel
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, 1), // thin divider above the status label
                BackColor = Color.LightBlue
            };
            photoInfoPanel.Controls.Add(photoInfo);
            photoInfoPanel.Controls.Add(locationInputTextBox);

            // Panel that contains the PictureBox (middle, fills available space)
            imagePanel = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Color.Black
            };

            pictureBox = new PictureBox
            {
                Location = new Point(0, 0),
                // Will be stretched in the layout cell
                Dock = DockStyle.Fill,
                SizeMode = PictureBoxSizeMode.Zoom,
                TabStop = true
            };

            // Paint overlay and handle resize
            pictureBox.Paint += PictureBox_Paint;

            // Ensure pictureBox can receive wheel events by giving it focus when the mouse enters
            pictureBox.MouseEnter += (s, e) => { if (!menuOpen) { try { pictureBox.Focus(); } catch { } } };

            // Mouse wheel zoom (centered on cursor) — use multiplicative steps so larger zooms change more
            pictureBox.MouseWheel += PictureBox_MouseWheel;

            // When the form is resized, recompute the overlay rectangle and regenerate the image
            this.Resize += PhotoViewerForm_Resize;

            // Allow click+drag on the picture to pan the clip-center
            pictureBox.MouseDown += PictureBox_MouseDown;
            pictureBox.MouseMove += PictureBox_MouseMove;
            pictureBox.MouseUp += PictureBox_MouseUp;
            pictureBox.MouseLeave += (s, e) => { if (isDraggingClip) { isDraggingClip = false; Cursor = Cursors.Default; } };

            imagePanel.Controls.Add(pictureBox);

            // Panel for storage folder selection (third row)
            Panel storageFolderPanel = new Panel
            {
                BackColor = Color.WhiteSmoke,
                Padding = new Padding(5),
                Margin = new Padding(0),
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill
            };

            // Use a TableLayoutPanel so the Browse button stays visible regardless of window width
            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                ColumnCount = 2,
                RowCount = 1,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); // label
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F)); // textbox fills remaining space
            // Row grows to fit its controls so they are never cropped. Controls in it must not use
            // DockStyle.Fill: they would stretch to the row while the row sizes to them.
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            Label storageLabel = new Label
            {
                Text = "Storage folder:",
                AutoSize = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9, FontStyle.Bold),
                ForeColor = Color.DarkSlateGray,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 0, 5, 0)
            };

            storageFolderTextBox = new TextBox
            {
                ReadOnly = true,
                Margin = new Padding(0, 3, 5, 3),
                Anchor = AnchorStyles.Left | AnchorStyles.Right
            };

            layout.Controls.Add(storageLabel, 0, 0);
            layout.Controls.Add(storageFolderTextBox, 1, 0);

            storageFolderPanel.Controls.Add(layout);

            // Main layout
            var mainLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                Padding = new Padding(0),
                Margin = new Padding(0)
            };

            mainLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F)); // imagePanel fills remaining
            mainLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // storageFolderPanel sizes to its controls
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F)); // photoInfo
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F)); // statusLabel

            mainLayout.Controls.Add(imagePanel, 0, 0);
            mainLayout.Controls.Add(storageFolderPanel, 0, 1);
            mainLayout.Controls.Add(photoInfoPanel, 0, 2);
            mainLayout.Controls.Add(statusLabel, 0, 3);

            this.Controls.Add(mainLayout);
            // Added after mainLayout so it docks above it
            var menu = BuildMenu();
            this.Controls.Add(menu);
            this.MainMenuStrip = menu;
            // Wide enough for the photo info line and location box
            this.MinimumSize = new Size(660, 350);

            // The watcher reports on the UI thread, which needs the window to exist
            this.Shown += (s, e) => UpdateGooglePhotosWatcher();
            this.FormClosed += (s, e) => googlePhotosWatcher?.Dispose();

            // Compute initial overlay rectangle now that controls and sizes are set
            overlayRectangle = ImageGeometry.computeOverlayRectangle(aspectRatio, pictureBox.ClientSize.Width, pictureBox.ClientSize.Height);
            // Ensure the image is rendered with the initial overlay
            updatePictureBoxImage();
            pictureBox.Refresh();

            this.SizeChanged += (s, e) => { SaveUserSettings(); };
            this.FormClosing += (s, e) => { SaveUserSettings(); isRunning = false; };

            fullQualityTimer.Tick += (s, e) =>
            {
                try
                {
                    updatePictureBoxImage();
                    pictureBox.Refresh();
                }
                catch (Exception ex)
                {
                    UpdateStatus($"Error drawing image: {ex.Message}");
                }
            };
            this.FormClosed += (s, e) => fullQualityTimer.Dispose();
        }
    }
}
