using System;
using System.IO;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    // The menu bar and the choices made from it
    public partial class PhotoViewerForm
    {
        private MenuStrip BuildMenu()
        {
            ToolStripMenuItem Item(string text, Action action, Keys shortcut = Keys.None)
            {
                return new ToolStripMenuItem(text, null, (s, e) => action()) { ShortcutKeys = shortcut };
            }

            googlePhotosMenuItem = new ToolStripMenuItem("&Google Photos")
            {
                CheckOnClick = true,
                Checked = true,
                ToolTipText = "When on, photos you download from Google Photos open here automatically"
            };
            googlePhotosMenuItem.CheckedChanged += (s, e) =>
            {
                if (IsHandleCreated && UpdateGooglePhotosWatcher())
                {
                    UpdateStatus(googlePhotosMenuItem.Checked ? "Photos downloaded from Google Photos will open here" : "Google Photos downloads will not open here");
                }
                SaveUserSettings();
            };

            var fileMenu = new ToolStripMenuItem("&File");
            fileMenu.DropDownItems.AddRange(new ToolStripItem[]
            {
                Item("&Open...", ChoosePhoto, Keys.Control | Keys.O),
                Item("&Save", SavePhoto, Keys.Control | Keys.S),
                Item("Save &as...", SavePhotoAs, Keys.Control | Keys.Shift | Keys.S),
                Item("&Folder...", ChooseStorageFolder),
                googlePhotosMenuItem
            });

            var editMenu = new ToolStripMenuItem("&Edit");
            editMenu.DropDownItems.AddRange(new ToolStripItem[]
            {
                Item("Rotate &CW", RotateClockwise),
                Item("&Flip", FlipHorizontal),
                Item("&Show all", ShowAll),
                Item("F&ill", FillFrame),
                Item("&Justify", JustifyPhoto),
                Item("&Reset", ResetRotation)
            });

            ratioMenu = new ToolStripMenuItem("&Ratio");
            foreach (string option in AspectOptions) ratioMenu.DropDownItems.Add(Item(option, () => SetAspect(option)));

            saveResolutionMenu = new ToolStripMenuItem("&Save Resolution");
            foreach (string option in SaveResolutionOptions) saveResolutionMenu.DropDownItems.Add(Item(option, () => SetSaveResolution(option)));

            var gridItem = new ToolStripMenuItem("&Grid") { CheckOnClick = true };
            gridItem.CheckedChanged += (s, e) =>
            {
                showRotationGrid = gridItem.Checked;
                pictureBox.Refresh();
            };

            var viewMenu = new ToolStripMenuItem("&View");
            viewMenu.DropDownItems.AddRange(new ToolStripItem[] { ratioMenu, saveResolutionMenu, gridItem });

            var menu = new MenuStrip();
            menu.Items.AddRange(new ToolStripItem[] { fileMenu, editMenu, BuildEnhanceMenu(), viewMenu });
            menu.MenuActivate += (s, e) => menuOpen = true;
            menu.MenuDeactivate += (s, e) => menuOpen = false;

            CheckOnly(ratioMenu, aspectRatio);
            CheckOnly(saveResolutionMenu, saveResolution);
            return menu;
        }

        // Checks the item with the given text and unchecks the others
        private static void CheckOnly(ToolStripMenuItem menu, string option)
        {
            foreach (ToolStripMenuItem item in menu.DropDownItems) item.Checked = item.Text == option;
        }

        private void SetAspect(string aspect)
        {
            if (aspect == aspectRatio) return;
            aspectRatio = aspect;
            CheckOnly(ratioMenu, aspect);

            UpdateStatus($"Aspect set: {aspect}");
            overlayRectangle = ImageGeometry.computeOverlayRectangle(aspect, pictureBox.ClientSize.Width, pictureBox.ClientSize.Height);
            updatePictureBoxImage();
            pictureBox.Refresh();

            // persist aspect selection
            SaveUserSettings();
        }

        private void SetSaveResolution(string resolution)
        {
            if (resolution == saveResolution) return;
            saveResolution = resolution;
            CheckOnly(saveResolutionMenu, resolution);

            UpdateStatus($"Save resolution set: {resolution}");
            updatePictureBoxImage();
            pictureBox.Refresh();
        }

        private void ChoosePhoto()
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = "Open photo";
                dlg.Filter = "Photos|*.jpg;*.jpeg;*.heic;*.heif;*.png;*.bmp;*.gif|All files|*.*";
                dlg.RestoreDirectory = true;
                if (dlg.ShowDialog(this) == DialogResult.OK) OpenFile(dlg.FileName);
            }
        }

        private void ChooseStorageFolder()
        {
            using (var dlg = new FolderBrowserDialog())
            {
                dlg.Description = "Select storage folder";
                dlg.ShowNewFolderButton = true;
                if (!string.IsNullOrEmpty(storageFolderPath) && Directory.Exists(storageFolderPath))
                {
                    try { dlg.SelectedPath = storageFolderPath; } catch { }
                }

                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    storageFolderPath = dlg.SelectedPath;
                    storageFolderTextBox.Text = storageFolderPath;
                    UpdateStatus($"Storage folder set: {storageFolderPath}");
                    // persist storage folder
                    SaveUserSettings();
                }
            }
        }
    }
}
