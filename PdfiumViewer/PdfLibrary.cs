using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

namespace PdfiumViewer
{
    internal class PdfLibrary : IDisposable
    {
        private static readonly object _syncRoot = new object();
        private static PdfLibrary _library;

        public static void EnsureLoaded()
        {
            lock (_syncRoot)
            {
                if (_library == null)
                {
                    NativeMethods.LoadPdfium();
                    _library = new PdfLibrary();
                }
            }
        }

        private bool _initialized;

        private PdfLibrary()
        {
            try
            {
                NativeMethods.FPDF_InitEmbeddedLibraries();
            }
            catch (EntryPointNotFoundException)
            {
            }

            NativeMethods.FPDF_InitLibrary();
            _initialized = true;
        }

        ~PdfLibrary()
        {
            Dispose(false);
        }

        public void Dispose()
        {
            Dispose(true);

            GC.SuppressFinalize(this);
        }

        private void Dispose(bool disposing)
        {
            if (_initialized)
            {
                NativeMethods.FPDF_DestroyLibrary();
                _initialized = false;
            }
        }
    }
}
