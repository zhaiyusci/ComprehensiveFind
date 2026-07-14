using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace ComprehensiveFind.Word
{
    public partial class ThisAddIn
    {
        private RuntimeDiagnostics diagnostics;
        private readonly Dictionary<int, SearchPaneEntry> searchPanes =
            new Dictionary<int, SearchPaneEntry>();
        internal WordInterop.Application WordApplication => Application;

        private void ThisAddIn_Startup(object sender, EventArgs e) { }
        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            searchPanes.Clear();
        }

        internal void ShowSearchPane()
        {
            if (Application.Documents.Count == 0 || Application.ActiveWindow == null)
            {
                throw new InvalidOperationException("Open a Word document before searching.");
            }

            var window = Application.ActiveWindow;
            var handle = window.Hwnd;
            if (!searchPanes.TryGetValue(handle, out var entry))
            {
                var control = new SearchPaneControl(new ComprehensiveSearchService(Application));
                var pane = CustomTaskPanes.Add(control, "Comprehensive Find", window);
                pane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                pane.Width = 360;
                entry = new SearchPaneEntry(control, pane);
                searchPanes.Add(handle, entry);
            }

            entry.Pane.Visible = true;
            entry.Control.FocusSearch();
        }

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new ComprehensiveFindRibbon(this);
        }

        protected override object RequestComAddInAutomationService()
        {
            return diagnostics ?? (diagnostics = new RuntimeDiagnostics());
        }

        private void InternalStartup()
        {
            Startup += ThisAddIn_Startup;
            Shutdown += ThisAddIn_Shutdown;
        }

        private sealed class SearchPaneEntry
        {
            public SearchPaneEntry(SearchPaneControl control, Microsoft.Office.Tools.CustomTaskPane pane)
            {
                Control = control;
                Pane = pane;
            }

            public SearchPaneControl Control { get; }
            public Microsoft.Office.Tools.CustomTaskPane Pane { get; }
        }
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public sealed class RuntimeDiagnostics
    {
        public string AssemblyVersion => typeof(ThisAddIn).Assembly.GetName().Version.ToString();
        public string AssemblyLocation => typeof(ThisAddIn).Assembly.Location;
        public string SearchPolicy => "meaningful-content-v1";
        public string UserInterface => "docked-task-pane-v1";
    }
}
