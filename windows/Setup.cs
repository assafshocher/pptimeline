using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PPTimeline
{
    internal static class Setup
    {
        internal static void Run(bool uninstall)
        {
            dynamic ppt;
            try { ppt = Marshal.GetActiveObject("PowerPoint.Application"); }
            catch (COMException) { throw new InvalidOperationException("Open desktop PowerPoint with a presentation, then run setup again."); }
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            InstallTransaction.Apply(AppDomain.CurrentDomain.BaseDirectory, appData, ppt.AddIns, uninstall);
            MessageBox.Show(uninstall ? "PPTimeline has been removed from PowerPoint." :
                "PPTimeline is ready. In PowerPoint, select PPTimeline → Open timeline.", "PPTimeline",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
