using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using static PdfiumViewer.NativeMethods;
using static System.Net.WebRequestMethods;

namespace PdfiumViewer
{
    internal class PdfFile : IDisposable
    {
        private static readonly Encoding FPDFEncoding = new UnicodeEncoding(false, false, false);
        private static readonly Encoding UriEncoding = new UTF8Encoding(false, true);
        private const int MaxLinkUriBytes = 1024;
        private const int MaxBookmarkDepth = 128;
        private const int MaxBookmarkCount = 100000;
        private const int MaxCachedPages = 6;

        private IntPtr _document;
        private IntPtr _form;
        private bool _disposed;
        private NativeMethods.FPDF_FORMFILLINFO _formCallbacks;
        private GCHandle _formCallbacksHandle;
        private readonly PdfAutoActions _automaticActions;
        private readonly int _id;
        private Stream _stream;
        private List<PageData> _pageData = null;
        private Dictionary<int, List<IntPtr>> _pathObjectCache = new Dictionary<int, List<IntPtr>>();  // Cache (up to MaxCachedPages)
        private Queue<int> _cachePageOrder = new Queue<int>();  // Track the insertion order of the cache

        public PdfFile(Stream stream, string password, PdfAutoActions automaticActions)
        {
            if (stream == null)
                throw new ArgumentNullException(nameof(stream));

            PdfLibrary.EnsureLoaded();

            _automaticActions = automaticActions;
            _stream = stream;
            _id = StreamManager.Register(stream);

            try
            {
                var document = NativeMethods.FPDF_LoadCustomDocument(stream, password, _id);
                if (document == IntPtr.Zero)
                {
                    throw new PdfException((PdfError)NativeMethods.FPDF_GetLastError());
                }

                LoadDocument(document);
            }
            catch
            {
                DisposeAfterLoadFailure();
                throw;
            }
        }

        public PdfBookmarkCollection Bookmarks { get; private set; }

        public bool RenderPDFPageToDC(int pageNumber, IntPtr dc, int dpiX, int dpiY, int boundsOriginX, int boundsOriginY, int boundsWidth, int boundsHeight, NativeMethods.FPDF flags)
        {
            if (_disposed)
                throw new ObjectDisposedException(GetType().Name);

            var pageData = GetPageData(_document, _form, pageNumber);
            {
                NativeMethods.FPDF_RenderPage(dc, pageData.Page, boundsOriginX, boundsOriginY, boundsWidth, boundsHeight, 0, flags);
            }

            return true;
        }

        public bool RenderPDFPageToBitmap(int pageNumber, IntPtr bitmapHandle, int dpiX, int dpiY, int boundsOriginX, int boundsOriginY, int boundsWidth, int boundsHeight, int rotate, NativeMethods.FPDF flags, bool renderFormFill)
        {
            if (_disposed)
                throw new ObjectDisposedException(GetType().Name);

            var pageData = GetPageData(_document, _form, pageNumber);
            {
                NativeMethods.FPDF_RenderPageBitmap(bitmapHandle, pageData.Page, boundsOriginX, boundsOriginY, boundsWidth, boundsHeight, rotate, flags);

                if (renderFormFill)
                {
                    flags &= ~NativeMethods.FPDF.ANNOT;
                    NativeMethods.FPDF_FFLDraw(_form, bitmapHandle, pageData.Page, boundsOriginX, boundsOriginY, boundsWidth, boundsHeight, rotate, flags);
                }
            }

            return true;
        }

        // Expose links to this document and URI actions that the host can handle.
        public PdfPageLinks GetPageLinks(int pageNumber, Size pageSize)
        {
            if (_disposed)
                throw new ObjectDisposedException(GetType().Name);

            var links = new List<PdfPageLink>();
            var pageData = GetPageData(_document, _form, pageNumber);
            int index = 0;

            while (NativeMethods.FPDFLink_Enumerate(pageData.Page, ref index, out var annotation))
            {
                int targetPage = -1;
                string uri = null;
                var action = NativeMethods.FPDFLink_GetAction(annotation);
                var actionType = NativeMethods.FPDFAction_GetType(action);

                // PDFium also returns destinations from GoToR and GoToE. Only a direct
                // destination or GoTo identifies a page in the current document.
                if (action == IntPtr.Zero || actionType == FPDF_ACTION_TYPE.GOTO)
                {
                    targetPage = GetLocalPageIndex(NativeMethods.FPDFLink_GetDest(_document, annotation), _pageData.Count);
                }
                else if (actionType == FPDF_ACTION_TYPE.URI)
                {
                    uri = ReadLinkUri(action);
                }

                if ((targetPage >= 0 || uri != null) && NativeMethods.FPDFLink_GetAnnotRect(annotation, out var rect))
                {
                    links.Add(new PdfPageLink(
                        new RectangleF(rect.left, rect.top, rect.right - rect.left, rect.bottom - rect.top),
                        targetPage >= 0 ? (int?)targetPage : null,
                        uri
                    ));
                }
            }

            return new PdfPageLinks(links);
        }

        /// <summary>
        /// PDFium returns a byte count including the terminator and leaves the buffer
        /// untouched if it is too small. Reject incomplete or undecodable targets.
        /// </summary>
        /// <remarks>
        /// <list type="bullet">
        /// <item><description>Require a nonempty URI that fits the buffer, with NUL only at the end.</description></item>
        /// <item><description>Decode the bytes before the terminator as strict UTF-8.</description></item>
        /// </list>
        /// </remarks>
        private string ReadLinkUri(IntPtr action)
        {
            var buffer = new byte[MaxLinkUriBytes];

            uint length = NativeMethods.FPDFAction_GetURIPath(_document, action, buffer, (uint)buffer.Length);

            if (length <= 1 || length > buffer.Length ||
                Array.IndexOf(buffer, (byte)0, 0, (int)length) != (int)length - 1)
            {
                return null;
            }

            try
            {
                return UriEncoding.GetString(buffer, 0, (int)length - 1);
            }
            catch (DecoderFallbackException)
            {
                return null;
            }
        }

        private int GetLocalPageIndex(IntPtr destination, int pageCount)
        {
            if (destination == IntPtr.Zero)
            {
                return -1;
            }
            int page = NativeMethods.FPDFDest_GetDestPageIndex(_document, destination);
            return page >= 0 && page < pageCount ? page : -1;
        }

        public List<SizeF> GetPDFDocInfo()
        {
            if (_disposed)
                throw new ObjectDisposedException(GetType().Name);

            int pageCount = NativeMethods.FPDF_GetPageCount(_document);
            var result = new List<SizeF>(pageCount);
            _pageData = new List<PageData>(pageCount);

            for (int i = 0; i < pageCount; i++)
            {
                result.Add(GetPDFDocInfo(i));
                _pageData.Add(null);
            }

            return result;
        }

        public SizeF GetPDFDocInfo(int pageNumber)
        {
            double height;
            double width;
            NativeMethods.FPDF_GetPageSizeByIndex(_document, pageNumber, out width, out height);

            return new SizeF((float)width, (float)height);
        }

        public void Save(Stream stream)
        {
            NativeMethods.FPDF_SaveAsCopy(_document, stream, NativeMethods.FPDF_SAVE_FLAGS.FPDF_NO_INCREMENTAL);
        }

        protected void LoadDocument(IntPtr document)
        {
            _document = document;

            NativeMethods.FPDF_GetDocPermissions(_document);

            // Initialize form rendering for either automatic action setting.
            _formCallbacks = new NativeMethods.FPDF_FORMFILLINFO();
            _formCallbacksHandle = GCHandle.Alloc(_formCallbacks, GCHandleType.Pinned);

            // Depending on whether XFA support is built into the PDFium library, the version
            // needs to be 1 or 2. We don't really care, so we just try one or the other.

            for (int i = 1; i <= 2; i++)
            {
                _formCallbacks.version = i;

                _form = NativeMethods.FPDFDOC_InitFormFillEnvironment(_document, _formCallbacks);
                if (_form != IntPtr.Zero)
                    break;
            }

            NativeMethods.FPDF_SetFormFieldHighlightColor(_form, 0, 0xFFE4DD);
            NativeMethods.FPDF_SetFormFieldHighlightAlpha(_form, 100);

            if (_form != IntPtr.Zero && _automaticActions == PdfAutoActions.Enabled)
            {
                NativeMethods.FORM_DoDocumentJSAction(_form);
                NativeMethods.FORM_DoDocumentOpenAction(_form);
            }

            Bookmarks = new PdfBookmarkCollection();

            IntPtr firstBookmark = NativeMethods.FPDF_BookmarkGetFirstChild(document, IntPtr.Zero);
            int pageCount = NativeMethods.FPDF_GetPageCount(document);
            var visited = new Dictionary<IntPtr, bool>();
            LoadBookmarks(Bookmarks, firstBookmark, pageCount, visited, 0);
        }

        /// <summary>
        /// Reads the outline within the traversal limits and stops at repeated bookmark handles.
        /// </summary>
        private void LoadBookmarks(PdfBookmarkCollection bookmarks, IntPtr bookmark, int pageCount,
            Dictionary<IntPtr, bool> visited, int depth)
        {
            if (depth >= MaxBookmarkDepth)
            {
                return;
            }

            while (bookmark != IntPtr.Zero)
            {
                if (visited.Count >= MaxBookmarkCount || visited.ContainsKey(bookmark))
                {
                    break;
                }

                visited.Add(bookmark, true);
                PdfBookmark entry = LoadBookmark(bookmark, pageCount, visited, depth);
                bookmarks.Add(entry);
                bookmark = NativeMethods.FPDF_BookmarkGetNextSibling(_document, bookmark);
            }
        }

        private PdfBookmark LoadBookmark(
            IntPtr bookmark, int pageCount, Dictionary<IntPtr, bool> visited, int depth)
        {
            var result = new PdfBookmark
            {
                Title = GetBookmarkTitle(bookmark),
                PageIndex = GetBookmarkPageIndex(bookmark, pageCount)
            };

            IntPtr firstChild = NativeMethods.FPDF_BookmarkGetFirstChild(_document, bookmark);
            LoadBookmarks(result.Children, firstChild, pageCount, visited, depth + 1);
            return result;
        }

        private string GetBookmarkTitle(IntPtr bookmark)
        {
            uint length = NativeMethods.FPDF_BookmarkGetTitle(bookmark, null, 0);
            byte[] buffer = new byte[length];
            NativeMethods.FPDF_BookmarkGetTitle(bookmark, buffer, length);

            string result = Encoding.Unicode.GetString(buffer);
            if (result.Length > 0 && result[result.Length - 1] == 0)
                result = result.Substring(0, result.Length - 1);

            return result;
        }

        // Keep outline entries and their children even when the entry has no local target.
        private int GetBookmarkPageIndex(IntPtr bookmark, int pageCount)
        {
            var action = NativeMethods.FPDF_BookmarkGetAction(bookmark);
            if (action != IntPtr.Zero && NativeMethods.FPDFAction_GetType(action) != FPDF_ACTION_TYPE.GOTO)
            {
                return -1;
            }

            return GetLocalPageIndex(NativeMethods.FPDF_BookmarkGetDest(_document, bookmark), pageCount);
        }

        public PdfMatches Search(string text, bool matchCase, bool wholeWord, int startPage, int endPage)
        {
            var matches = new List<PdfMatch>();

            if (String.IsNullOrEmpty(text))
                return new PdfMatches(startPage, endPage, matches);

            for (int page = startPage; page <= endPage; page++)
            {
                var pageData = GetPageData(_document, _form, page);
                {
                    NativeMethods.FPDF_SEARCH_FLAGS flags = 0;
                    if (matchCase)
                        flags |= NativeMethods.FPDF_SEARCH_FLAGS.FPDF_MATCHCASE;
                    if (wholeWord)
                        flags |= NativeMethods.FPDF_SEARCH_FLAGS.FPDF_MATCHWHOLEWORD;

                    var handle = NativeMethods.FPDFText_FindStart(pageData.TextPage, FPDFEncoding.GetBytes(text), flags, 0);

                    try
                    {
                        while (NativeMethods.FPDFText_FindNext(handle))
                        {
                            int index = NativeMethods.FPDFText_GetSchResultIndex(handle);

                            int matchLength = NativeMethods.FPDFText_GetSchCount(handle);

                            var result = new byte[(matchLength + 1) * 2];
                            NativeMethods.FPDFText_GetText(pageData.TextPage, index, matchLength, result);
                            string match = FPDFEncoding.GetString(result, 0, matchLength * 2);

                            matches.Add(new PdfMatch(
                                match,
                                new PdfTextSpan(page, index, matchLength),
                                page
                            ));
                        }
                    }
                    finally
                    {
                        NativeMethods.FPDFText_FindClose(handle);
                    }
                }
            }

            return new PdfMatches(startPage, endPage, matches);
        }

        public IList<PdfRectangle> GetTextBounds(PdfTextSpan textSpan)
        {
            var result = new List<PdfRectangle>();

            var pageData = GetPageData(_document, _form, textSpan.Page);

            {
                int rect_count = NativeMethods.FPDFText_CountRects(pageData.TextPage, textSpan.Offset, textSpan.Length);

                for (int i = 0; i < rect_count; i++)
                {
                    NativeMethods.FPDFText_GetRect(pageData.TextPage, i, out var left, out var top, out var right, out var bottom);

                    //Console.WriteLine($"TOP:{top} BTM:{bottom}, LEFT:{left} RIGHT:{right}  with Length{textSpan.Length}");

                    double width = Math.Abs(right - left);
                    double height = Math.Abs(bottom - top);

                    // Custom issue #1: Workaround for whitespace returning empty Rect.
                    if ((width < 0.001) || (height < 0.001))
                    {
                        if (NativeMethods.FPDFText_GetLooseCharBox(pageData.TextPage, textSpan.Offset, out var looseRect))
                        {
                            double looseWidth = Math.Abs(looseRect.right - looseRect.left);
                            double looseHeight = Math.Abs(looseRect.bottom - looseRect.top);

                            if ((looseWidth < 0.001) && (looseHeight < 0.001))
                            {
                                // Likely a newline character, so no correction is applied.
                                RectangleF nobounds = new RectangleF(0,0,0,0);
                                result.Add(new PdfRectangle(textSpan.Page, nobounds));
                                continue;
                            }

                            if (width < 0.1)
                            {
                                // Likely a whitespace character, so it is corrected using FPDFText_GetLooseCharBox().
                                left = looseRect.left;
                                right = looseRect.right;
                                top = looseRect.top + 0.01;
                                bottom = looseRect.bottom;
                            }
                        }
                    }

                    // Correct the height so that it is greater than the Rect height but less than the LooseRect height.
                    double looseTop = top;
                    double looseBottom = bottom;

                    for (int charIndex = textSpan.Offset; charIndex < textSpan.Offset + textSpan.Length; charIndex++)
                    {
                        // Get loose boxes for each character.
                        if (NativeMethods.FPDFText_GetLooseCharBox(pageData.TextPage, charIndex, out var looseRect))
                        {
                            if (looseRect.bottom > top || looseRect.top < bottom)
                                continue;

                            // Use max top and min bottom if in range.
                            looseTop = Math.Max(looseTop, looseRect.top);
                            looseBottom = Math.Min(looseBottom, looseRect.bottom);
                            //Console.WriteLine($"{charIndex}: TOP:{looseTop} {looseRect.top-looseTop}, BTM:{looseBottom} {looseRect.bottom- looseBottom} / {looseRect.left}");
                        }
                    }
                    double looseCenter = (looseTop + looseBottom) / 2;
                    double halfHeight = Math.Abs(looseBottom - looseTop) / 2;

                    top = looseCenter + halfHeight * 0.66;
                    bottom = looseCenter - halfHeight * 0.66;

                    RectangleF bounds = new RectangleF((float)left, (float)top, (float)(right - left), (float)(bottom - top));

                    result.Add(new PdfRectangle(textSpan.Page, bounds));
                }

                return result;
            }
        }

        public Point PointFromPdf(int page, PointF point)
        {
            var pageData = GetPageData(_document, _form, page);
            {
                NativeMethods.FPDF_PageToDevice(
                    pageData.Page,
                    0,
                    0,
                    (int)pageData.Width,
                    (int)pageData.Height,
                    0,
                    point.X,
                    point.Y,
                    out var deviceX,
                    out var deviceY
                );

                return new Point(deviceX, deviceY);
            }
        }

        public Rectangle RectangleFromPdf(int page, RectangleF rect)
        {
            var pageData = GetPageData(_document, _form, page);
            {
                NativeMethods.FPDF_PageToDevice(
                    pageData.Page,
                    0,
                    0,
                    (int)pageData.Width,
                    (int)pageData.Height,
                    0,
                    rect.Left,
                    rect.Top,
                    out var deviceX1,
                    out var deviceY1
                );

                NativeMethods.FPDF_PageToDevice(
                    pageData.Page,
                    0,
                    0,
                    (int)pageData.Width,
                    (int)pageData.Height,
                    0,
                    rect.Right,
                    rect.Bottom,
                    out var deviceX2,
                    out var deviceY2
                );

                return new Rectangle(
                    deviceX1,
                    deviceY1,
                    deviceX2 - deviceX1,
                    deviceY2 - deviceY1
                );
            }
        }

        public PointF PointToPdf(int page, Point point)
        {
            var pageData = GetPageData(_document, _form, page);
            {
                NativeMethods.FPDF_DeviceToPage(
                    pageData.Page,
                    0,
                    0,
                    (int)pageData.Width,
                    (int)pageData.Height,
                    0,
                    point.X,
                    point.Y,
                    out var deviceX,
                    out var deviceY
                );

                return new PointF((float)deviceX, (float)deviceY);
            }
        }

        public RectangleF RectangleToPdf(int page, Rectangle rect)
        {
            var pageData = GetPageData(_document, _form, page);
            {
                NativeMethods.FPDF_DeviceToPage(
                    pageData.Page,
                    0,
                    0,
                    (int)pageData.Width,
                    (int)pageData.Height,
                    0,
                    rect.Left,
                    rect.Top,
                    out var deviceX1,
                    out var deviceY1
                );

                NativeMethods.FPDF_DeviceToPage(
                    pageData.Page,
                    0,
                    0,
                    (int)pageData.Width,
                    (int)pageData.Height,
                    0,
                    rect.Right,
                    rect.Bottom,
                    out var deviceX2,
                    out var deviceY2
                );

                return new RectangleF(
                    (float)deviceX1,
                    (float)deviceY1,
                    (float)(deviceX2 - deviceX1),
                    (float)(deviceY2 - deviceY1)
                );
            }
        }

        private IList<PdfRectangle> GetTextBounds(IntPtr textPage, int pageNumber, int index, int matchLength)
        {
            var result = new List<PdfRectangle>();
            RectangleF? lastBounds = null;

            for (int i = 0; i < matchLength; i++)
            {
                var bounds = GetBounds(textPage, index + i);

                if (bounds.Width == 0 || bounds.Height == 0)
                    continue;

                if (
                    lastBounds.HasValue &&
                    AreClose(lastBounds.Value.Right, bounds.Left) &&
                    AreClose(lastBounds.Value.Top, bounds.Top) &&
                    AreClose(lastBounds.Value.Bottom, bounds.Bottom)
                )
                {
                    float top = Math.Max(lastBounds.Value.Top, bounds.Top);
                    float bottom = Math.Min(lastBounds.Value.Bottom, bounds.Bottom);

                    lastBounds = new RectangleF(
                        lastBounds.Value.Left,
                        top,
                        bounds.Right - lastBounds.Value.Left,
                        bottom - top
                    );

                    result[result.Count - 1] = new PdfRectangle(pageNumber, lastBounds.Value);
                }
                else
                {
                    lastBounds = bounds;
                    result.Add(new PdfRectangle(pageNumber, bounds));
                }
            }

            return result;
        }

        private bool AreClose(float p1, float p2)
        {
            return Math.Abs(p1 - p2) < 4f;
        }

        private RectangleF GetBounds(IntPtr textPage, int index)
        {
            NativeMethods.FPDFText_GetCharBox(
                textPage,
                index,
                out var left,
                out var right,
                out var bottom,
                out var top
            );

            return new RectangleF(
                (float)left,
                (float)top,
                (float)(right - left),
                (float)(bottom - top)
            );
        }

        public string GetPdfText(int pageNumber)
        {
            var pageData = GetPageData(_document, _form, pageNumber);
            {
                int length = NativeMethods.FPDFText_CountChars(pageData.TextPage);
                return GetPdfText(pageData, new PdfTextSpan(pageNumber, 0, length));
            }
        }

        public string GetPdfText(PdfTextSpan textSpan)
        {
            var pageData = GetPageData(_document, _form, textSpan.Page);
            {
                return GetPdfText(pageData, textSpan);
            }
        }

        private string GetPdfText(PageData pageData, PdfTextSpan textSpan)
        {
            var result = new byte[(textSpan.Length + 1) * 2];
            NativeMethods.FPDFText_GetText(pageData.TextPage, textSpan.Offset, textSpan.Length, result);
            return FPDFEncoding.GetString(result, 0, textSpan.Length * 2);
        }

        public int GetCharIndexAtPos(PdfPoint location, double xTolerance, double yTolerance)
        {
            var pageData = GetPageData(_document, _form, location.Page);
            {
                return NativeMethods.FPDFText_GetCharIndexAtPos(
                    pageData.TextPage,
                    location.Location.X,
                    location.Location.Y,
                    xTolerance,
                    yTolerance
                );
            }
        }

        public bool GetWordAtPosition(PdfPoint location, double xTolerance, double yTolerance, out PdfTextSpan span)
        {
            var index = GetCharIndexAtPos(location, xTolerance, yTolerance);
            if (index < 0)
            {
                span = default(PdfTextSpan);
                return false;
            }

            var baseCharacter = GetCharacter(location.Page, index);
            if (IsWordSeparator(baseCharacter))
            {
                span = default(PdfTextSpan);
                return false;
            }

            int start = index, end = index;

            for (int i = index - 1; i >= 0; i--)
            {
                var c = GetCharacter(location.Page, i);
                if (IsWordSeparator(c))
                    break;
                start = i;
            }

            var count = CountChars(location.Page);
            for (int i = index + 1; i < count; i++)
            {
                var c = GetCharacter(location.Page, i);
                if (IsWordSeparator(c))
                    break;
                end = i;
            }

            span = new PdfTextSpan(location.Page, start, end - start);
            return true;

            bool IsWordSeparator(char c)
            {
                return char.IsSeparator(c) || char.IsPunctuation(c) || char.IsControl(c) || char.IsWhiteSpace(c) || c == '\r' || c == '\n';
            }
        }

        public char GetCharacter(int pageNumber, int index)
        {
            var pageData = GetPageData(_document, _form, pageNumber);
            {
                return NativeMethods.FPDFText_GetUnicode(pageData.TextPage, index);
            }
        }

        public int CountChars(int pageNumber)
        {
            var pageData = GetPageData(_document, _form, pageNumber);
            {
                return NativeMethods.FPDFText_CountChars(pageData.TextPage);
            }
        }

        public void DeletePage(int pageNumber)
        {
            NativeMethods.FPDFPage_Delete(_document, pageNumber);
        }

        public PdfRotation GetPageRotation(int pageNumber)
        {
            return NativeMethods.FPDFPage_GetRotation(GetPageData(_document, _form, pageNumber).Page);
        }

        public void RotatePage(int pageNumber, PdfRotation rotation)
        {
            var pageData = GetPageData(_document, _form, pageNumber);
            {
                NativeMethods.FPDFPage_SetRotation(pageData.Page, rotation);
            }
        }

        public PdfInformation GetInformation()
        {
            var pdfInfo = new PdfInformation();

            pdfInfo.Creator = GetMetaText("Creator");
            pdfInfo.Title = GetMetaText("Title");
            pdfInfo.Author = GetMetaText("Author");
            pdfInfo.Subject = GetMetaText("Subject");
            pdfInfo.Keywords = GetMetaText("Keywords");
            pdfInfo.Producer = GetMetaText("Producer");
            pdfInfo.CreationDate = GetMetaTextAsDate("CreationDate");
            pdfInfo.ModificationDate = GetMetaTextAsDate("ModDate");

            return pdfInfo;
        }

        private string GetMetaText(string tag)
        {
            // Length includes a trailing \0.

            uint length = NativeMethods.FPDF_GetMetaText(_document, tag, null, 0);
            if (length <= 2)
                return string.Empty;

            byte[] buffer = new byte[length];
            NativeMethods.FPDF_GetMetaText(_document, tag, buffer, length);

            return Encoding.Unicode.GetString(buffer, 0, (int)(length - 2));
        }

        public DateTime? GetMetaTextAsDate(string tag)
        {
            string dt = GetMetaText(tag);

            if (string.IsNullOrEmpty(dt))
                return null;

            Regex dtRegex =
                new Regex(
                    @"(?:D:)(?<year>\d\d\d\d)(?<month>\d\d)(?<day>\d\d)(?<hour>\d\d)(?<minute>\d\d)(?<second>\d\d)(?<tz_offset>[+-zZ])?(?<tz_hour>\d\d)?'?(?<tz_minute>\d\d)?'?");

            Match match = dtRegex.Match(dt);

            if (match.Success)
            {
                var year = match.Groups["year"].Value;
                var month = match.Groups["month"].Value;
                var day = match.Groups["day"].Value;
                var hour = match.Groups["hour"].Value;
                var minute = match.Groups["minute"].Value;
                var second = match.Groups["second"].Value;
                var tzOffset = match.Groups["tz_offset"]?.Value;
                var tzHour = match.Groups["tz_hour"]?.Value;
                var tzMinute = match.Groups["tz_minute"]?.Value;

                string formattedDate = $"{year}-{month}-{day}T{hour}:{minute}:{second}.0000000";

                if (!string.IsNullOrEmpty(tzOffset))
                {
                    switch (tzOffset)
                    {
                        case "Z":
                        case "z":
                            formattedDate += "+0";
                            break;
                        case "+":
                        case "-":
                            formattedDate += $"{tzOffset}{tzHour}:{tzMinute}";
                            break;
                    }
                }

                try
                {
                    return DateTime.Parse(formattedDate);
                }
                catch (FormatException)
                {
                    return null;
                }
            }

            return null;
        }

        /// <summary>
        /// Retrieves the text style information for a specific character on a pageNumber.
        /// </summary>
        /// <param name="pageNumber">The pageNumber number.</param>
        /// <param name="index">The character index on the pageNumber.</param>
        /// <returns>A PdfTextStyle object containing style information.</returns>
        public PdfTextStyle GetTextStyle(int pageNumber, int index)
        {
            if (_disposed)
                throw new ObjectDisposedException(GetType().Name);

            Color fillColor = Color.Empty;
            Color strokeColor = Color.Empty;
            PdfTextStyle textStyle = null;

            var pageData = GetPageData(_document, _form, pageNumber);

            NativeMethods.FPDFText_GetFillColor(pageData.TextPage, index, out fillColor);
            NativeMethods.FPDFText_GetStrokeColor(pageData.TextPage, index, out strokeColor);
            textStyle = new PdfTextStyle(pageNumber, index, fillColor, strokeColor);

            CheckAnnotBounds(pageData, index, textStyle);
            CheckPageObjBounds(pageData, index, textStyle);
            return textStyle;
        }

        private sealed class TextMarkup
        {
            public FPDF_ANNOTATION_SUBTYPE Subtype;
            public RectangleF[] Bounds;
            public Color? Color;
        }


        /// <summary>
        /// Applies text markup in annotation order if one of its areas contains the character's tight bounds.
        /// Caches the page's markup on first use, even if the result is empty.
        /// </summary>
        /// <param name="pageData">The loaded page to inspect.</param>
        /// <param name="index">The zero-based character index on the page.</param>
        /// <param name="textStyle">The character style to update.</param>
        private void CheckAnnotBounds(PageData pageData,
                                        int index,
                                        PdfTextStyle textStyle)
        {
            var markup = pageData.TextMarkup ?? (pageData.TextMarkup = ReadTextMarkup(pageData));
            
            // Only text markup requires tight character bounds.
            if (markup.Length == 0)
                return;

            NativeMethods.FPDFText_GetCharBox(pageData.TextPage, index,
                out var left, out var right, out var bottom, out var top);

            RectangleF charBounds = new RectangleF(
                (float)Math.Min(left, right),
                (float)Math.Min(bottom, top),
                (float)Math.Abs(right - left),
                (float)Math.Abs(top - bottom));

            foreach (var item in markup)
            {
                foreach (var bounds in item.Bounds)
                {
                    if (!bounds.Contains(charBounds))
                        continue;

                    switch (item.Subtype)
                    {
                        case FPDF_ANNOTATION_SUBTYPE.UNDERLINE:
                            textStyle.IsUnderlined = true;
                            break;
                        case FPDF_ANNOTATION_SUBTYPE.SQUIGGLY:
                            textStyle.IsSquiggly = true;
                            break;
                        case FPDF_ANNOTATION_SUBTYPE.STRIKEOUT:
                            textStyle.IsStrikethrough = true;
                            break;
                        case FPDF_ANNOTATION_SUBTYPE.HIGHLIGHT:
                            textStyle.IsHighlighted = true;
                            break;
                    }
                    
                    if (item.Color.HasValue)
                    {
                        textStyle.SetColor(item.Subtype, item.Color.Value);
                    }
                    
                    break;
                }
            }
        }

        /// <summary>
        /// Reads the page's text markup bounds and available colors in annotation order.
        /// Closes all opened annotation handles, including those for skipped annotations.
        /// </summary>
        /// <param name="pageData">The loaded page whose annotations are read.</param>
        /// <returns>Markup entries with bounds, or an empty array.</returns>
        private TextMarkup[] ReadTextMarkup(PageData pageData)
        {
            var result = new List<TextMarkup>();
            int annotCount = NativeMethods.FPDFPage_GetAnnotCount(pageData.Page);
            for (int i = 0; i < annotCount; i++)
            {
                IntPtr annotHandle = NativeMethods.FPDFPage_GetAnnot(pageData.Page, i);
                if (annotHandle == IntPtr.Zero)
                    continue;

                try
                {
                    var subtype = NativeMethods.FPDFAnnot_GetSubtype(annotHandle);

                    // Ignore anything that is not a text‑markup annotation.
                    bool isTargetSubtype =
                        subtype == NativeMethods.FPDF_ANNOTATION_SUBTYPE.UNDERLINE ||
                        subtype == NativeMethods.FPDF_ANNOTATION_SUBTYPE.SQUIGGLY ||
                        subtype == NativeMethods.FPDF_ANNOTATION_SUBTYPE.STRIKEOUT ||
                        subtype == NativeMethods.FPDF_ANNOTATION_SUBTYPE.HIGHLIGHT;

                    if (!isTargetSubtype)
                        continue;

                    var bounds = new List<RectangleF>();
                    int points = (int)NativeMethods.FPDFAnnot_CountAttachmentPoints(annotHandle);
                    for (int j = 0; j < points; j++)
                    {
                        if (!NativeMethods.FPDFAnnot_GetAttachmentPoints(annotHandle, (UIntPtr)j, out var quadPoints))
                            continue;

                        RectangleF annotBounds = new RectangleF(
                            Math.Min(Math.Min(quadPoints.x1, quadPoints.x2), Math.Min(quadPoints.x3, quadPoints.x4)),
                            Math.Min(Math.Min(quadPoints.y1, quadPoints.y2), Math.Min(quadPoints.y3, quadPoints.y4)),
                            Math.Max(Math.Max(quadPoints.x1, quadPoints.x2), Math.Max(quadPoints.x3, quadPoints.x4)) - Math.Min(Math.Min(quadPoints.x1, quadPoints.x2), Math.Min(quadPoints.x3, quadPoints.x4)),
                            Math.Max(Math.Max(quadPoints.y1, quadPoints.y2), Math.Max(quadPoints.y3, quadPoints.y4)) - Math.Min(Math.Min(quadPoints.y1, quadPoints.y2), Math.Min(quadPoints.y3, quadPoints.y4))
                        );
                        bounds.Add(annotBounds);
                    }
                    if (bounds.Count != 0)
                    {
                        result.Add(new TextMarkup
                        {
                            Subtype = subtype,
                            Bounds = bounds.ToArray(),
                            Color = GetAnnotationColorWithFallback(annotHandle, subtype)
                        });
                    }
                }
                finally
                {
                    NativeMethods.FPDFPage_CloseAnnot(annotHandle);
                }
            }
            return result.ToArray();
        }

        /// <summary>
        /// Gets the annotation color, using appearance objects if FPDFAnnot_GetColor fails.
        /// For highlights, fill color is preferred over stroke color.
        /// For other text-markup annotations, only stroke color is considered.
        /// Returns null if no color can be resolved.
        /// </summary>
        /// <param name="annotHandle">The annotation handle.</param>
        /// <param name="subtype">The annotation subtype used for fallback color selection.</param>
        /// <returns>The resolved annotation color, or null if unavailable.</returns>
        private Color? GetAnnotationColorWithFallback(IntPtr annotHandle,
                                                       FPDF_ANNOTATION_SUBTYPE subtype)
        {
            uint r, g, b, a;

            if (annotHandle == IntPtr.Zero)
                return null;

            // First, try to retrieve the annotation color from the annotation dictionary.
            if (NativeMethods.FPDFAnnot_GetColor(
                    annotHandle,
                    NativeMethods.FPDFANNOT_COLORTYPE.Color,
                    out r, out g, out b, out a))
            {
                var color = Color.FromArgb((int)a, (int)r, (int)g, (int)b);
                return color;
            }

            // If the annotation has an appearance stream defined, the above call may fail.
            // In that case, search for the stroke or fill color within the annotation’s page objects.
            int objectCount = NativeMethods.FPDFAnnot_GetObjectCount(annotHandle);
            Color colorFill = Color.Empty;
            Color colorStroke = Color.Empty;

            for (int i = 0; i < objectCount; i++)
            {
                IntPtr pageObject = NativeMethods.FPDFAnnot_GetObject(annotHandle, i);
                if (pageObject == IntPtr.Zero)
                    continue;

                if (NativeMethods.FPDFPageObj_GetStrokeColor(pageObject, out r, out g, out b, out a))
                {
                    colorStroke = Color.FromArgb((int)a, (int)r, (int)g, (int)b);
                }

                if (NativeMethods.FPDFPageObj_GetFillColor(pageObject, out r, out g, out b, out a))
                {
                    colorFill = Color.FromArgb((int)a, (int)r, (int)g, (int)b);
                }

                // Does PDFium set the highlight color in the FillColor property?
                if (subtype == NativeMethods.FPDF_ANNOTATION_SUBTYPE.HIGHLIGHT)
                {
                    if (colorFill != Color.Empty)
                    {
                        return colorFill;
                    }
                    if (colorStroke != Color.Empty)
                    {
                        return colorStroke;
                    }
                }
                else
                {
                    if (colorStroke != Color.Empty)
                    {
                        return colorStroke;
                    }
                }
            }

            return null;
        }

        /// <summary>
        /// Applies decorations detected in cached paths that overlap the character's loose bounds.
        /// Reads the Y coordinate of the character's origin on the first overlap.
        /// </summary>
        /// <param name="pageData">The loaded page to inspect.</param>
        /// <param name="index">The zero-based character index on the page.</param>
        /// <param name="textStyle">The character style to update.</param>
        private void CheckPageObjBounds(PageData pageData, int index, PdfTextStyle textStyle)
        {
            List<IntPtr> pathObjects = GetCachedPathObjects(pageData);

            if (pathObjects.Count == 0)
                return;

            NativeMethods.FPDFText_GetLooseCharBox(pageData.TextPage, index, out var rect);
            RectangleF charBounds = new RectangleF(
                (float)Math.Min(rect.left, rect.right),
                (float)Math.Min(rect.bottom, rect.top),
                (float)Math.Abs(rect.right - rect.left),
                (float)Math.Abs(rect.top - rect.bottom));

            float? originY = null;

            foreach (IntPtr obj in pathObjects)
            {
                if (!TryGetObjBounds(obj, out RectangleF objBounds) ||
                    !charBounds.IntersectsWith(objBounds))
                    continue;

                // The baseline is needed only after a candidate overlaps the character.
                if (!originY.HasValue)
                {
                    NativeMethods.FPDFText_GetCharOrigin(pageData.TextPage, index, out _, out var y);
                    originY = (float)y;
                }

                // Classification (heuristics).
                ClassifyPathAgainstCharBounds(obj, objBounds, charBounds, originY.Value,
                                              ref textStyle);
            }
        }

        /// <summary>
        /// Gets or builds the page's list of paths that may represent text decorations.
        /// Filters by bounds and aspect ratio, then caches the list for reuse across characters.
        /// </summary>
        /// <param name="pageData">The loaded page to inspect.</param>
        /// <returns>Candidate path handles in page object order, or an empty list.</returns>
        private List<IntPtr> GetCachedPathObjects(PageData pageData)
        {
            int pageNumber = pageData.PageNumber;

            // Check if the requested page exists in the cache
            if (_pathObjectCache.TryGetValue(pageNumber, out var cachedPaths))
            {
                return cachedPaths;
            }

            // If the cache already contains MaxCachedPages pages, remove the oldest entry
            if (_pathObjectCache.Count >= MaxCachedPages)
            {
                // Remove the first-added page (FIFO order)）
                int oldestPageNumber = _cachePageOrder.Dequeue();
                _pathObjectCache.Remove(oldestPageNumber);
            }

            // Add the PATH object for the new page to the cache
            List<IntPtr> pathObjects = new List<IntPtr>();
            int objCount = NativeMethods.FPDFPage_CountObjects(pageData.Page);
            for (int i = 0; i < objCount; i++)
            {
                IntPtr obj = NativeMethods.FPDFPage_GetObject(pageData.Page, i);
                if (obj == IntPtr.Zero)
                    continue;

                if (NativeMethods.FPDFPageObj_GetType(obj) != FPDF_PAGEOBJ.PATH)
                    continue;

                // Apply the classifier's horizontal aspect threshold once per
                // path. Very thin paths retain the original infinite aspect.
                if (!TryGetObjBounds(obj, out RectangleF bounds))
                    continue;

                float horizontalMinAspect = 2.0f;            // Horizontal aspect ratio (width/height).
                float pathAspect = (bounds.Height <= 0.0001f)
                    ? float.PositiveInfinity : bounds.Width / bounds.Height;

                if (!(pathAspect >= horizontalMinAspect))
                    continue;

                pathObjects.Add(obj);
            }

            _pathObjectCache[pageNumber] = pathObjects;
            _cachePageOrder.Enqueue(pageNumber);          // Record the insertion order
            return pathObjects;
        }

        private static bool TryGetObjBounds(IntPtr pageObject, out RectangleF bounds)
        {
            bounds = RectangleF.Empty;

            float left, bottom, right, top;
            bool ok = NativeMethods.FPDFPageObj_GetBounds(pageObject, out left, out bottom, out right, out top);
            if (!ok)
                return false;

            float x = Math.Min(left, right);
            float y = Math.Min(bottom, top);
            float w = Math.Abs(right - left);
            float h = Math.Abs(top - bottom);
            bounds = new RectangleF(x, y, w, h);
            return (w > 0 && h > 0);
        }

        /// <summary>
        /// Identifies a text decoration from the geometry of an overlapping path.
        /// Records the first detected decoration and any available color in the character style.
        /// </summary>
        /// <param name="pathObj">The handle of the path object.</param>
        /// <param name="pathBounds">The path bounds in PDF page coordinates.</param>
        /// <param name="charBounds">The character's loose bounds in PDF page coordinates.</param>
        /// <param name="originY">The Y coordinate of the character origin on the PDF page.</param>
        /// <param name="textStyle">The character style to update.</param>
        private static void ClassifyPathAgainstCharBounds(IntPtr pathObj,
                                                         RectangleF pathBounds,
                                                         RectangleF charBounds,
                                                         float originY,
                                                         ref PdfTextStyle textStyle)
        {
            // Thresholds (tune these for real-world PDFs).
            float charH = charBounds.Height;
            float pathH = pathBounds.Height;
            float thinLineMax = Math.Max(0.6f, charH * 0.1f);       // Max line thickness (for underline/strikethrough).
            float squigglyMax = Math.Max(1.0f, charH * 0.175f);     // Max line thickness (for squiggly underline).
            float highlightMin = Math.Max(1.2f, charH * 0.5f);      // If thick enough, suspect highlight-like fill.
            //float horizontalMinAspect = 2.0f;                       // Horizontal aspect ratio (width/height).
            float charMidY = charBounds.Top + charH * 0.5f;
            float pathMidY = pathBounds.Top + pathH * 0.5f;
            float underlineMaxY = (charMidY + originY) / 2;

            NativeMethods.FPDFPageObj_GetStrokeWidth(pathObj, out var pathWidth);   // Path stroke width.
            float pathRatio = (pathWidth <= float.Epsilon) ? (1.0f / pathH) : (pathWidth / pathH);  // Stroke-to-height ratio.
            float pathAspect = (pathBounds.Height <= 0.0001f) ? float.PositiveInfinity : (pathBounds.Width / pathBounds.Height);
            bool pathStraightLine = IsStraightLine(pathObj);

            // PDF coordinates start at the bottom-left of the page, so Top is below the text and Bottom is above it.

            // Horizontal path filtering is now handled in GetCachedPathObjects().
            //if (pathAspect >= horizontalMinAspect)
            //{
                // 1) Underline.
                if (pathRatio > 0.45f)
                {
                    // Near the lower side of the glyph (allow some downward tolerance).
                    if ((pathMidY >= charBounds.Top - thinLineMax) && (pathMidY < underlineMaxY))
                    {
                        // Get the color if possible.
                        TryGetPathColor(pathObj, FPDF_ANNOTATION_SUBTYPE.UNDERLINE, ref textStyle);
                        textStyle.IsUnderlined = true;
                        return;
                    }
                }

                // 2) Strikethrough.
                if ((pathRatio > 0.45f) || pathStraightLine)
                {
                    // Around the glyph (allow some upward tolerance).
                    if (pathBounds.Bottom <= charBounds.Bottom + thinLineMax)
                    {
                        // Get the color if possible.
                        TryGetPathColor(pathObj, FPDF_ANNOTATION_SUBTYPE.STRIKEOUT, ref textStyle);
                        textStyle.IsStrikethrough = true;
                        return;
                    }
                }
                else
                {
                    // 3) Squiggly underline.
                    // Near the lower side of the glyph (allow some downward tolerance).
                    if ((pathMidY >= charBounds.Top - squigglyMax) && (pathMidY < underlineMaxY))
                    {
                        // Get the color if possible.
                        TryGetPathColor(pathObj, FPDF_ANNOTATION_SUBTYPE.SQUIGGLY, ref textStyle);
                        textStyle.IsSquiggly = true;
                        return;
                    }
                }

                // 4) Highlight-like (background fill): inferred from geometry only.
                if (pathWidth > highlightMin)
                {
                    // Check whether it sufficiently covers charBounds (not just intersection; rough containment).
                    bool covers = (pathBounds.Left <= charBounds.Left + charBounds.Width * 0.2f) &&
                                  (pathBounds.Right >= charBounds.Right - charBounds.Width * 0.2f);

                    if (covers)
                    {
                        // Get the color if possible.
                        TryGetPathColor(pathObj, FPDF_ANNOTATION_SUBTYPE.HIGHLIGHT, ref textStyle);
                        textStyle.IsHighlighted = true;
                        return;
                    }
                }
            //}    Horizontal path filtering

        }

        private static bool IsStraightLine(IntPtr pathObj)
        {
            int segCount = NativeMethods.FPDFPath_CountSegments(pathObj);
            if (segCount != 2)
            {
                return false; // Not enough points/segments.
            }

            for (int i = 0; i < segCount; i++)
            {
                IntPtr seg = NativeMethods.FPDFPath_GetPathSegment(pathObj, i);
                FPDF_SEGMENT type = NativeMethods.FPDFPathSegment_GetType(seg);

                // If it contains a Bezier segment, it's not a straight line (likely squiggly, etc.).
                if (type == FPDF_SEGMENT.BEZIERTO)
                {
                    return false;
                }
            }

            return true;
        }

        /// <summary>
        /// Attempts to retrieve the stroke or fill color of a PDF path object based on its annotation subtype.
        /// </summary>
        /// <param name="pathObj">A handle to the PDF path object from which to retrieve the color.</param>
        /// <param name="subtype">The subtype of the annotation, which determines the color retrieval logic.</param>
        /// <param name="textStyle">A reference to the PdfTextStyle object that will be updated with the retrieved color.</param>
        /// <returns>True if a color was successfully retrieved and set; otherwise, false.</returns>
        private static bool TryGetPathColor(IntPtr pathObj,
                                            FPDF_ANNOTATION_SUBTYPE subtype,
                                            ref PdfTextStyle textStyle)
        {
            uint r, g, b, a;

            Color colorFill = Color.Empty;
            Color colorStroke = Color.Empty;

            if (NativeMethods.FPDFPageObj_GetStrokeColor(pathObj, out r, out g, out b, out a))
            {
                colorStroke = Color.FromArgb((int)a, (int)r, (int)g, (int)b);
            }

            if (NativeMethods.FPDFPageObj_GetFillColor(pathObj, out r, out g, out b, out a))
            {
                colorFill = Color.FromArgb((int)a, (int)r, (int)g, (int)b);
            }

            // Does PDFium set the highlight color in the FillColor property?
            if (subtype == NativeMethods.FPDF_ANNOTATION_SUBTYPE.HIGHLIGHT)
            {
                if (colorFill != Color.Empty)
                {
                    textStyle.SetColor(subtype, colorFill);
                    return true;
                }
            }
            else
            {
                if (colorStroke != Color.Empty)
                {
                    textStyle.SetColor(subtype, colorStroke);
                    return true;
                }
            }

            return false;
        }


        private PageData GetPageData(IntPtr document, IntPtr form, int pageNumber)
        {
            if (_pageData[pageNumber] == null)
            {
                var pageData = new PageData(document, form, pageNumber, _automaticActions);
                _pageData[pageNumber] = pageData;
            }

            return _pageData[pageNumber];

        }

        public void Dispose()
        {
            Stream stream = _stream;
            try
            {
                CloseDocument(_automaticActions);
            }
            finally
            {
                stream?.Dispose();
            }

            GC.SuppressFinalize(this);
        }

        /// <summary>
        /// Releases resources from a failed load and leaves the input available to the caller.
        /// </summary>
        internal void DisposeAfterLoadFailure()
        {
            CloseDocument(PdfAutoActions.Disabled);
        }

        /// <summary>
        /// Releases PDFium resources and the stream registration.
        /// </summary>
        /// <param name="closeActions">The automatic actions allowed during document close.</param>
        private void CloseDocument(PdfAutoActions closeActions)
        {
            if (_disposed)
            {
                return;
            }

            try
            {
                if (_pageData != null)
                {
                    foreach( var pageData in _pageData)
                    {
                        pageData?.Dispose();
                    }
                }

                _pathObjectCache.Clear();

                if (_form != IntPtr.Zero)
                {
                    if (closeActions == PdfAutoActions.Enabled)
                    {
                        NativeMethods.FORM_DoDocumentAAction(_form, NativeMethods.FPDFDOC_AACTION.WC);
                    }

                    NativeMethods.FPDFDOC_ExitFormFillEnvironment(_form);
                    _form = IntPtr.Zero;
                }

                if (_document != IntPtr.Zero)
                {
                    NativeMethods.FPDF_CloseDocument(_document);
                    _document = IntPtr.Zero;
                }

                if (_formCallbacksHandle.IsAllocated)
                    _formCallbacksHandle.Free();
            }
            finally
            {
                StreamManager.Unregister(_id);
                _disposed = true;
                _stream = null;
            }
        }

        private class PageData : IDisposable
        {
            private readonly IntPtr _form;
            private readonly PdfAutoActions _automaticActions;
            private bool _disposed;

            public IntPtr Page { get; private set; }

            public TextMarkup[] TextMarkup { get; set; }

            public IntPtr TextPage { get; private set; }

            public double Width { get; private set; }

            public double Height { get; private set; }

            public int PageNumber { get; private set; }

            public PageData(
                IntPtr document, IntPtr form, int pageNumber, PdfAutoActions automaticActions)
            {
                _form = form;
                _automaticActions = automaticActions;
                PageNumber = pageNumber;

                Page = NativeMethods.FPDF_LoadPage(document, pageNumber);
                TextPage = NativeMethods.FPDFText_LoadPage(Page);
                if (_form != IntPtr.Zero)
                {
                    NativeMethods.FORM_OnAfterLoadPage(Page, form);
                    if (_automaticActions == PdfAutoActions.Enabled)
                    {
                        NativeMethods.FORM_DoPageAAction(Page, form, NativeMethods.FPDFPAGE_AACTION.OPEN);
                    }
                }
                Width = NativeMethods.FPDF_GetPageWidth(Page);
                Height = NativeMethods.FPDF_GetPageHeight(Page);
            }

            public void Dispose()
            {
                if (!_disposed)
                {
                    if (_form != IntPtr.Zero)
                    {
                        if (_automaticActions == PdfAutoActions.Enabled)
                        {
                            NativeMethods.FORM_DoPageAAction(Page, _form, NativeMethods.FPDFPAGE_AACTION.CLOSE);
                        }

                        NativeMethods.FORM_OnBeforeClosePage(Page, _form);
                    }
                    NativeMethods.FPDFText_ClosePage(TextPage);
                    NativeMethods.FPDF_ClosePage(Page);

                    _disposed = true;
                }
            }
        }
    }
}
