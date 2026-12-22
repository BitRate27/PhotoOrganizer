using System;
using System.Collections.Generic;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    // The Enhance menu and its commands. Enhancements are applied while the photo is drawn onto fullImage;
    // originalImage always keeps its own colors, so repeated changes don't lose quality.
    public partial class PhotoViewerForm
    {
        private const int EnhancementStep = 10;

        // Change with SetEnhancements so the canvas, menu and undo history stay in step
        private Enhancements enhancements = Enhancements.None;
        private readonly Stack<Enhancements> enhancementHistory = new Stack<Enhancements>();
        private readonly Dictionary<Enhancement, ToolStripMenuItem> enhancementMenus = new Dictionary<Enhancement, ToolStripMenuItem>();
        private ToolStripMenuItem undoEnhancementItem;
        private ToolStripMenuItem resetEnhancementsItem;

        // The enhancement that the Up and Down arrows change, or null. Change with ToggleEnhancementMode.
        private Enhancement? enhancementMode;
        // Arrow presses not applied yet. The timer only fires once no more keys are waiting, so presses made
        // during a slow redraw are applied together instead of redrawing for each one.
        private int pendingEnhancementSteps = 0;
        private readonly System.Windows.Forms.Timer enhancementKeyTimer = new System.Windows.Forms.Timer { Interval = 1 };

        private ToolStripMenuItem BuildEnhanceMenu()
        {
            var menu = new ToolStripMenuItem("E&nhance");
            void Add(Enhancement kind, string increase, string decrease)
            {
                var item = new ToolStripMenuItem();
                item.DropDownItems.Add(increase, null, (s, e) => ChangeEnhancement(kind, EnhancementStep));
                item.DropDownItems.Add(decrease, null, (s, e) => ChangeEnhancement(kind, -EnhancementStep));
                item.Click += (s, e) =>
                {
                    // An item with a submenu doesn't close the menu by itself. Unlike HideDropDown, this also
                    // leaves menu mode, so that the arrow keys reach the window.
                    menu.DropDown.Close(ToolStripDropDownCloseReason.ItemClicked);
                    ToggleEnhancementMode(kind);
                };
                enhancementMenus[kind] = item;
                menu.DropDownItems.Add(item);
            }
            Add(Enhancement.Brightness, "&Increase", "&Decrease");
            Add(Enhancement.Contrast, "&Increase", "&Decrease");
            Add(Enhancement.Saturation, "&Increase", "&Decrease");
            Add(Enhancement.Warmth, "&Warmer", "&Cooler");
            Add(Enhancement.Tint, "More &magenta", "More &green");

            undoEnhancementItem = new ToolStripMenuItem("&Undo enhancement", null, (s, e) => UndoEnhancement()) { ShortcutKeys = Keys.Control | Keys.Z };
            resetEnhancementsItem = new ToolStripMenuItem("&Reset enhancements", null, (s, e) => ResetEnhancements());
            menu.DropDownItems.AddRange(new ToolStripItem[] { new ToolStripSeparator(), undoEnhancementItem, resetEnhancementsItem });

            enhancementKeyTimer.Tick += (s, e) => ApplyPendingEnhancementSteps();

            UpdateEnhanceMenu();
            return menu;
        }

        // Turns the mode on, replacing any other, or off if it is already on
        private void ToggleEnhancementMode(Enhancement kind)
        {
            ApplyPendingEnhancementSteps();
            enhancementMode = enhancementMode == kind ? (Enhancement?)null : kind;
            UpdateEnhanceMenu();
            SaveUserSettings();
            UpdateStatus(enhancementMode == null
                ? $"{kind} mode off"
                : $"{kind} mode ({FormatEnhancement(enhancements[kind])}): press the Up or Down arrow to change it");
        }

        // Runs before the focused control sees the key, so the arrows also work while a text box has the focus
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (enhancementMode != null && !menuOpen && (keyData == Keys.Up || keyData == Keys.Down))
            {
                // While a key is held down, take one step per redraw so the change stops when the key is released
                bool isRepeat = ((long)msg.LParam & 0x40000000) != 0;
                if (!isRepeat || pendingEnhancementSteps == 0)
                {
                    pendingEnhancementSteps += keyData == Keys.Up ? 1 : -1;
                    enhancementKeyTimer.Start();
                }
                return true;
            }

            ApplyPendingEnhancementSteps(); // before a shortcut such as Save or Undo
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void ApplyPendingEnhancementSteps()
        {
            enhancementKeyTimer.Stop();
            int steps = pendingEnhancementSteps;
            pendingEnhancementSteps = 0;
            if (steps != 0 && enhancementMode != null) ChangeEnhancement(enhancementMode.Value, steps * EnhancementStep);
        }

        // Shows the current values in the menu, e.g. "Saturation (+10)"
        private void UpdateEnhanceMenu()
        {
            foreach (var entry in enhancementMenus)
            {
                int value = enhancements[entry.Key];
                entry.Value.Text = "&" + entry.Key + (value == 0 ? "" : $" ({FormatEnhancement(value)})");
                entry.Value.Checked = entry.Key == enhancementMode;
            }
            undoEnhancementItem.Enabled = enhancementHistory.Count > 0;
            resetEnhancementsItem.Enabled = !enhancements.IsNone;
        }

        private static string FormatEnhancement(int value)
        {
            return value.ToString("+0;-0;0");
        }

        private void ChangeEnhancement(Enhancement kind, int change)
        {
            if (originalImage == null || fullImage == null)
            {
                UpdateStatus("No image to enhance");
                return;
            }

            var changed = enhancements.With(kind, enhancements[kind] + change);
            if (changed[kind] == enhancements[kind])
            {
                UpdateStatus($"{kind} is already at its limit ({FormatEnhancement(changed[kind])})");
                return;
            }

            var previous = enhancements;
            if (!SetEnhancements(changed)) return;
            enhancementHistory.Push(previous);
            UpdateEnhanceMenu();
            UpdateStatus($"{kind} {FormatEnhancement(changed[kind])}");
        }

        private void UndoEnhancement()
        {
            if (enhancementHistory.Count == 0)
            {
                UpdateStatus("No enhancement to undo");
                return;
            }

            if (!SetEnhancements(enhancementHistory.Peek())) return;
            enhancementHistory.Pop();
            UpdateEnhanceMenu();
            UpdateStatus("Enhancement undone");
        }

        private void ResetEnhancements()
        {
            if (enhancements.IsNone)
            {
                UpdateStatus("No enhancements to reset");
                return;
            }

            var previous = enhancements;
            if (!SetEnhancements(Enhancements.None)) return;
            enhancementHistory.Push(previous);
            UpdateEnhanceMenu();
            UpdateStatus("Enhancements reset");
        }

        // Redraws the photo with new enhancements, keeping its position, zoom and rotation.
        // Returns false, with the old enhancements still in place, if that fails. Without a photo, only the
        // values change: they can be restored from the settings before a photo is opened.
        private bool SetEnhancements(Enhancements value)
        {
            var previous = enhancements;
            try
            {
                enhancements = value;
                if (originalImage != null && fullImage != null)
                {
                    // Draws over the existing canvas, because a second one might not fit in memory
                    if (canvasIsRotated) ImageGeometry.DrawRotatedPhoto(fullImage, originalImage, rotationAngle, enhancements);
                    else ImageGeometry.DrawPhoto(fullImage, originalImage, enhancements);
                    updatePictureBoxImage();
                    pictureBox.Refresh();
                }
                SaveUserSettings();
                return true;
            }
            catch (Exception ex)
            {
                enhancements = previous;
                UpdateStatus($"Error enhancing image: {ex.Message}");
                return false;
            }
        }

        // Restores the values and mode at startup, before any photo is open
        private void RestoreEnhancements(UserSettings settings)
        {
            foreach (var kind in enhancementMenus.Keys)
            {
                if (settings.Enhancements != null && settings.Enhancements.TryGetValue(kind.ToString(), out int value))
                {
                    enhancements = enhancements.With(kind, value);
                }
                if (kind.ToString() == settings.EnhancementMode) enhancementMode = kind;
            }
            UpdateEnhanceMenu();
        }

        // For a newly opened photo. The values and mode carry over, but undo starts again: earlier steps were
        // made on another photo.
        private void ClearEnhancementHistory()
        {
            enhancementHistory.Clear();
            UpdateEnhanceMenu();
        }
    }
}
