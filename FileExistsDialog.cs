using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    // Asks what to do when Save finds a file with the same name.
    // ShowDialog returns Yes to overwrite, No to save a copy, or Cancel.
    internal class FileExistsDialog : Form
    {
        public FileExistsDialog(string existingPath, string copyPath, bool isOpenedPhoto)
        {
            Text = "File already exists";
            Font = new Font("Segoe UI", 9);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false;
            MaximizeBox = false;
            ShowInTaskbar = false;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            string message = $"\"{Path.GetFileName(existingPath)}\" already exists in the storage folder.\n\n"
                + $"Do you want to overwrite it, or save a copy as \"{Path.GetFileName(copyPath)}\"?";
            if (isOpenedPhoto) message += "\n\nThis is the original photo you opened. Overwriting it can't be undone.";

            var messageLabel = new Label
            {
                Text = message,
                UseMnemonic = false, // file names can contain &
                AutoSize = true,
                MaximumSize = new Size(420, 0),
                Margin = new Padding(3, 3, 3, 15)
            };

            // Saving a copy is the default because it never loses anything
            var copyButton = MakeButton("Save a &copy", DialogResult.No);
            var overwriteButton = MakeButton("&Overwrite", DialogResult.Yes);
            var cancelButton = MakeButton("Cancel", DialogResult.Cancel);
            AcceptButton = copyButton;
            CancelButton = cancelButton;

            var buttons = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0)
            };
            buttons.Controls.AddRange(new Control[] { copyButton, overwriteButton, cancelButton });

            var layout = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(12)
            };
            layout.Controls.Add(messageLabel, 0, 0);
            layout.Controls.Add(buttons, 0, 1);
            Controls.Add(layout);
        }

        private static Button MakeButton(string text, DialogResult result)
        {
            return new Button
            {
                Text = text,
                DialogResult = result,
                AutoSize = true,
                MinimumSize = new Size(95, 28)
            };
        }
    }
}
