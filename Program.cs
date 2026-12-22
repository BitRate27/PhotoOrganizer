using System;
using System.Threading;
using System.Windows.Forms;

namespace PhotoFileViewer
{
    static class Program
    {
        private const string MUTEX_NAME = "Global\\PhotoFileViewerMutex";

        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string filePath = args.Length > 0 ? args[0] : string.Empty;

            bool createdNew;
            using (var mutex = new Mutex(true, MUTEX_NAME, out createdNew))
            {
                if (!createdNew)
                {
                    if (string.IsNullOrEmpty(filePath))
                    {
                        MessageBox.Show(
                        "Photo File Viewer is already running.",
                        "Already Running",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                        return;
                    }

                    if (SingleInstance.SendFileToExistingInstance(filePath))
                    {
                        return;
                    }
                    else
                    {
                        MessageBox.Show(
                        "Could not connect to existing instance.\nThe file was not opened.",
                        "Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                        return;
                    }
                }

                try
                {
                    Application.Run(new PhotoViewerForm(filePath));
                }
                finally
                {
                    mutex.ReleaseMutex();
                }
            }
        }
    }
}
