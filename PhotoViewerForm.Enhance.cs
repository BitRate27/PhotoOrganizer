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

        private ToolStripMenuItem BuildEnhanceMenu()
        {
            var menu = new ToolStripMenuItem("E&nhance");
            void Add(Enhancement kind, string increase, string decrease)
            {
                var item = new ToolStripMenuItem();
                item.DropDownItems.Add(increase, null, (s, e) => ChangeEnhancement(kind, EnhancementStep));
                item.DropDownItems.Add(decrease, null, (s, e) => ChangeEnhancement(kind, -EnhancementStep));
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

            UpdateEnhanceMenu();
            return menu;
        }

        // Shows the current values in the menu, e.g. "Saturation (+10)"
        private void UpdateEnhanceMenu()
        {
            foreach (var entry in enhancementMenus)
            {
                int value = enhancements[entry.Key];
                entry.Value.Text = "&" + entry.Key + (value == 0 ? "" : $" ({FormatEnhancement(value)})");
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
        // Returns false, with the old enhancements still in place, if that fails.
        private bool SetEnhancements(Enhancements value)
        {
            var previous = enhancements;
            try
            {
                enhancements = value;
                // Draws over the existing canvas, because a second one might not fit in memory
                if (canvasIsRotated) ImageGeometry.DrawRotatedPhoto(fullImage, originalImage, rotationAngle, enhancements);
                else ImageGeometry.DrawPhoto(fullImage, originalImage, enhancements);
                updatePictureBoxImage();
                pictureBox.Refresh();
                return true;
            }
            catch (Exception ex)
            {
                enhancements = previous;
                UpdateStatus($"Error enhancing image: {ex.Message}");
                return false;
            }
        }

        // For a newly opened photo, before its canvas is drawn
        private void ClearEnhancements()
        {
            enhancements = Enhancements.None;
            enhancementHistory.Clear();
            UpdateEnhanceMenu();
        }
    }
}
