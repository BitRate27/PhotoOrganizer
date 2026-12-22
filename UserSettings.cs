using System.Collections.Generic;

namespace PhotoFileViewer
{
    // Saved as JSON in settings.json
    internal class UserSettings
    {
        public string StorageFolderPath { get; set; }
        public string Aspect { get; set; }
        public string SaveResolution { get; set; }
        public int FormWidth { get; set; }
        public int FormHeight { get; set; }
        // On by default, including for settings files saved before this option existed
        public bool OpenGooglePhotosDownloads { get; set; } = true;
        // By Enhancement name, so that adding or reordering enhancements doesn't mix up saved values
        public Dictionary<string, int> Enhancements { get; set; }
        // Enhancement name, or null when no mode is on
        public string EnhancementMode { get; set; }
    }
}
