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
    }
}
