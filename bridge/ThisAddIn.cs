using System;
using System.Threading;
using System.Threading.Tasks;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace SlideNavigatorBridge
{
    public partial class ThisAddIn
    {
        // The local HTTP server that listens for navigation commands
        // from the Office.js add-in
        private BridgeServer _server;

        // ── Startup: runs when PowerPoint loads the add-in ─────────────────
        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                // Start the HTTP bridge server on a background thread
                // so it doesn't block PowerPoint from loading
                _server = new BridgeServer(this.Application);
                Task.Run(() => _server.Start());

                Logger.Log("SlideNavigator Bridge started on port 5001");
            }
            catch (Exception ex)
            {
                Logger.Log($"Bridge startup failed: {ex.Message}");
            }
        }

        // ── Shutdown: runs when PowerPoint closes ────────────────────────────
        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            try
            {
                _server?.Stop();
                Logger.Log("SlideNavigator Bridge stopped");
            }
            catch { /* ignore shutdown errors */ }
        }

        #region VSTO generated code
        private void InternalStartup()
        {
            this.Startup += new EventHandler(ThisAddIn_Startup);
            this.Shutdown += new EventHandler(ThisAddIn_Shutdown);
        }
        #endregion
    }
}
