using Newtonsoft.Json;
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    // The main window. Its other parts are in the PhotoViewerForm.*.cs files.
    public partial class PhotoViewerForm : Form
    {
        private Panel imagePanel;
        private PictureBox pictureBox;
        private Label statusLabel;
        private Label photoInfo;
        private bool isRunning = true;

        // Storage folder, shown at the bottom and changed with File > Folder...
        private TextBox storageFolderTextBox;
        private string storageFolderPath;

        // Menu options, in display order
        private const string OriginalAspect = "Original"; // the current photo's own ratio
        private static readonly string[] AspectOptions = { OriginalAspect, "16:9", "4:5", "Square" };
        private static readonly string[] SaveResolutionOptions = { "Original", "Low", "High" };
        private ToolStripMenuItem ratioMenu;
        private ToolStripMenuItem saveResolutionMenu;
        private bool menuOpen = false;
        // Change with SetAspect so the menu, crop frame and settings stay in step
        private string aspectRatio = "16:9";
        // Fine rotation of the photo on fullImage in degrees, set by right-dragging
        private double rotationAngle = 0.0;
        // Whether fullImage was drawn by CreateRotatedCanvas, possibly at 0 degrees; set by ReplaceCanvas
        private bool canvasIsRotated = false;
        // Whether View > Grid is ticked
        private bool showRotationGrid = false;

        // Keep track of currently opened file path
        private string currentFilePath;

        // Overlay rectangle so we can reference it when saving
        private Rectangle overlayRectangle;
        private Image originalImage;
        private Image fullImage;
        // Store original image metadata (EXIF) property items
        private PropertyItem[] originalPropertyItems;
        private bool gpsLocationAvailable = false;
        private TextBox locationInputTextBox;

        // Center point in fullImage to clip around (in source image coordinates)
        private Point fullImageClipCenter;

        // fullImage pixels per screen pixel, so larger means zoomed out
        private double zoomFactor = 1.0;
        // Save resolution option; change with SetSaveResolution
        private string saveResolution = "High";
        // True while settings are restored, so that a half-restored state is never saved over them
        private bool isLoadingSettings = false;
        // Settings file path for persisting user preferences (JSON)
        private readonly string settingsFilePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PhotoOrganizer", "settings.json");

        // Dragging state for clip-center panning
        private bool isDraggingClip = false;
        private Point dragStartMouse;
        private Point dragStartCenter;
        private const int EXIFOrientationID = 274;

        // Zooming and dragging draw a fast preview; this redraws at full quality once movement pauses
        private readonly System.Windows.Forms.Timer fullQualityTimer = new System.Windows.Forms.Timer { Interval = 200 };

        // Right-button dragging for rotation
        private bool isRightDragging = false;
        private Point rightDragStart;
        private Point rightDragCurrent;

        // Opens photos as they are downloaded from Google Photos, while the menu option is on
        private ToolStripMenuItem googlePhotosMenuItem;
        private GooglePhotosWatcher googlePhotosWatcher;

        public PhotoViewerForm(string initialFile)
        {
            InitializeComponent();
            // Load persisted settings after UI is initialized
            LoadUserSettings();

            if (!string.IsNullOrEmpty(initialFile))
            {
                OpenFile(initialFile);
            }
            else
            {
                UpdateStatus("Ready. Waiting for Photo files...");
            }

            // Start listening for files from other instances
            Task.Run(() => SingleInstance.ListenForFiles(() => isRunning, OpenFile));
        }

        private void UpdateStatus(string status)
        {
            if (InvokeRequired)
            {
                Invoke(new Action<string>(UpdateStatus), status);
                return;
            }

            statusLabel.Text = status;
        }

        private void LoadUserSettings()
        {
            isLoadingSettings = true;
            try
            {
                if (!File.Exists(settingsFilePath)) return;
                var json = File.ReadAllText(settingsFilePath);
                var settings = JsonConvert.DeserializeObject<UserSettings>(json);
                if (settings == null) return;

                if (!string.IsNullOrEmpty(settings.StorageFolderPath) && Directory.Exists(settings.StorageFolderPath))
                {
                    storageFolderPath = settings.StorageFolderPath;
                    try { storageFolderTextBox.Text = storageFolderPath; } catch { }
                }

                string aspect = Array.Find(AspectOptions, o => o.Equals(settings.Aspect, StringComparison.OrdinalIgnoreCase));
                if (aspect != null) SetAspect(aspect);

                string resolution = Array.Find(SaveResolutionOptions, o => o.Equals(settings.SaveResolution, StringComparison.OrdinalIgnoreCase));
                if (resolution != null) SetSaveResolution(resolution);

                if (settings.FormWidth > 100 && settings.FormHeight > 100)
                {
                    this.Size = new Size(settings.FormWidth, settings.FormHeight);
                }

                googlePhotosMenuItem.Checked = settings.OpenGooglePhotosDownloads;
                RestoreEnhancements(settings);
            }
            catch
            {
            }
            finally
            {
                isLoadingSettings = false;
            }
        }

        private void SaveUserSettings()
        {
            if (isLoadingSettings) return;
            try
            {
                var dir = Path.GetDirectoryName(settingsFilePath);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                var settings = new UserSettings
                {
                    StorageFolderPath = storageFolderPath ?? string.Empty,
                    Aspect = aspectRatio,
                    SaveResolution = saveResolution ?? "High",
                    FormWidth = this.Size.Width,
                    FormHeight = this.Size.Height,
                    OpenGooglePhotosDownloads = googlePhotosMenuItem.Checked,
                    Enhancements = enhancementMenus.Keys.ToDictionary(kind => kind.ToString(), kind => enhancements[kind]),
                    EnhancementMode = enhancementMode?.ToString()
                };
                var json = JsonConvert.SerializeObject(settings, Formatting.Indented);
                File.WriteAllText(settingsFilePath, json);
            }
            catch
            {
            }
        }

        // Starts or stops watching to match the menu option. Returns false if watching could not start.
        private bool UpdateGooglePhotosWatcher()
        {
            try
            {
                if (googlePhotosWatcher == null) googlePhotosWatcher = new GooglePhotosWatcher(this, OpenFile);

                if (googlePhotosMenuItem.Checked) googlePhotosWatcher.Start(GooglePhotosWatcher.GetDownloadsFolder());
                else googlePhotosWatcher.Stop();
                return true;
            }
            catch (Exception ex)
            {
                UpdateStatus($"Can't watch for Google Photos downloads: {ex.Message}");
                return false;
            }
        }

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        private const int SW_RESTORE =9;

        // Call this method to bring the form to front
        private void BringToFrontAndActivate()
        {
         try
         {
         if (this.WindowState == FormWindowState.Minimized)
         {
        ShowWindow(this.Handle, SW_RESTORE);
         }
         // Windows may refuse to give focus to a background app; this still raises the window above the others
         this.TopMost = true;
         this.TopMost = false;
         SetForegroundWindow(this.Handle);
         this.Activate();
         }
         catch { }
        }
    }
}
