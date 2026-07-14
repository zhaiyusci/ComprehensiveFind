using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace ComprehensiveFind.Word
{
    [ComVisible(true)]
    public sealed class ComprehensiveFindRibbon : Office.IRibbonExtensibility
    {
        private readonly ThisAddIn addIn;

        internal ComprehensiveFindRibbon(ThisAddIn addIn)
        {
            this.addIn = addIn ?? throw new ArgumentNullException(nameof(addIn));
        }

        public string GetCustomUI(string ribbonId)
        {
            return
                "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">" +
                "<ribbon><tabs><tab id=\"ComprehensiveFind.Tab\" label=\"Comprehensive Find\">" +
                "<group id=\"ComprehensiveFind.Search\" label=\"Meaningful Content\">" +
                "<button id=\"ComprehensiveFind.Find\" label=\"Find in Document\" size=\"large\" imageMso=\"FindDialog\" onAction=\"OnFind\" screentip=\"Find meaningful content\" supertip=\"Find ordinary document text and text attached to visual objects in one result sequence.\"/>" +
                "</group></tab></tabs></ribbon></customUI>";
        }

        public void OnFind(Office.IRibbonControl control)
        {
            try
            {
                addIn.ShowSearchPane();
            }
            catch (Exception exception)
            {
                MessageBox.Show(
                    new WordWindow(addIn.WordApplication),
                    exception.Message,
                    "Comprehensive Find",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        internal sealed class WordWindow : IWin32Window
        {
            public WordWindow(WordInterop.Application application)
            {
                try { Handle = new IntPtr(application.ActiveWindow.Hwnd); }
                catch { Handle = IntPtr.Zero; }
            }
            public IntPtr Handle { get; }
        }
    }
}
