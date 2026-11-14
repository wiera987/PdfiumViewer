using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;

namespace PdfiumViewer
{
    [System.ComponentModel.DesignerCategory("Code")]
    internal class DesignerBlockerRendererBounds { }
    public partial class PdfRenderer
    {
        private int _compareBoundsSourcePage = -1;
        private RectangleF _relativeCompareBounds;
        private PdfBoundsRotationFallback _boundsRotationFallback;
        private readonly Dictionary<int, ComparePageGeometry> _comparePageGeometries =
            new Dictionary<int, ComparePageGeometry>();

        /// <summary>
        /// Whether no comparison region is selected.
        /// A selected region clipped to an empty rectangle still returns false.
        /// </summary>
        [Browsable(false)]
        public bool IsEmptyCompareBounds
        {
            get { return _compareBoundsSourcePage < 0 && _compareBounds.IsEmpty; }
        }

        /// <summary>
        /// Bounds rotation for unrotated landscape pages. Portrait pages use the reverse mapping.
        /// Changing this option keeps the original selection fixed on its source page.
        /// </summary>
        [DefaultValue(PdfBoundsRotationFallback.None)]
        public PdfBoundsRotationFallback BoundsRotationFallback
        {
            get { return _boundsRotationFallback; }
            set
            {
                if (value != PdfBoundsRotationFallback.None &&
                    value != PdfBoundsRotationFallback.Clockwise &&
                    value != PdfBoundsRotationFallback.Anticlockwise)
                    throw new ArgumentOutOfRangeException("value");


                if (_boundsRotationFallback != value)
                {
                    _boundsRotationFallback = value;
                    Invalidate();
                }
            }
        }

        /// <summary>
        /// Selects a region in source-page PDF coordinates and shares its proportions across pages.
        /// The original region is retained; each target page clips its own effective region.
        /// Assign RectangleF.Empty to CompareBounds to remove the selection.
        /// </summary>
        public void SetRelativeCompareBounds(int sourcePage, RectangleF bounds)
        {
            if (Document == null)
                throw new InvalidOperationException("No PDF document is loaded.");
            if (sourcePage < 0 || sourcePage >= Document.PageCount)
                throw new ArgumentOutOfRangeException("sourcePage");
            if (!IsFiniteBounds(bounds))
                throw new ArgumentException("Comparison bounds must be finite.", "bounds");

            bounds = NormalizeCompareBounds(bounds);
            var pageBounds = GetComparePageGeometry(sourcePage).Bounds;
            if (pageBounds.IsEmpty)
                throw new InvalidOperationException("The source page has no usable comparison area.");

            var relative = new RectangleF(
                (bounds.X - pageBounds.X) / pageBounds.Width,
                (bounds.Y - pageBounds.Y) / pageBounds.Height,
                bounds.Width / pageBounds.Width,
                bounds.Height / pageBounds.Height);
            if (!IsFiniteBounds(relative))
                throw new ArgumentException("Comparison bounds exceed the supported range.", "bounds");

            _compareBounds = bounds;
            _relativeCompareBounds = relative;
            _compareBoundsSourcePage = sourcePage;
            Invalidate();
        }

        /// <summary>
        /// Returns the selected region in this page's PDF coordinates, clipped to its visible box.
        /// An empty result does not imply that the selection is cleared; use IsEmptyCompareBounds.
        /// Legacy CompareBounds assignments retain absolute coordinates without proportional scaling.
        /// </summary>
        public RectangleF GetCompareBounds(int page)
        {
            if (Document == null || IsEmptyCompareBounds)
                return RectangleF.Empty;
            if (page < 0 || page >= Document.PageCount)
                throw new ArgumentOutOfRangeException("page");

            var geometry = GetComparePageGeometry(page);
            var bounds = _compareBounds;
            if (_compareBoundsSourcePage >= 0)
            {
                var sourceGeometry = GetComparePageGeometry(_compareBoundsSourcePage);
                int rotation = (GetFallbackRotation(geometry) - GetFallbackRotation(sourceGeometry) + 4) % 4;
                var relative = RotateCompareBounds(_relativeCompareBounds, rotation);
                bounds = new RectangleF(
                    geometry.Bounds.X + relative.X * geometry.Bounds.Width,
                    geometry.Bounds.Y + relative.Y * geometry.Bounds.Height,
                    relative.Width * geometry.Bounds.Width,
                    relative.Height * geometry.Bounds.Height);
            }

            if (geometry.Bounds.IsEmpty || bounds.IsEmpty || !IsFiniteBounds(bounds))
                return RectangleF.Empty;

            return RectangleF.Intersect(bounds, geometry.Bounds);
        }

        /// <summary>
        /// Converts a client point using the specified page, including points outside that page.
        /// Bounds dragging stays in its source coordinate system when crossing a margin or another page.
        /// </summary>
        public PdfPoint PointToPdfOnPage(int page, Point location)
        {
            if (Document == null || !_pageCacheValid || page < 0 || page >= _pageCache.Count)
                return PdfPoint.Empty;

            var offset = GetScrollOffset();
            var pageBounds = _pageCache[page].Bounds;
            location.Offset(-offset.Width - pageBounds.Left, -offset.Height - pageBounds.Top);
            var translated = TranslatePointToPdf(pageBounds.Size, Document.PageSizes[page], location);
            return new PdfPoint(page, Document.PointToPdf(page, new Point((int)translated.X, (int)translated.Y)));
        }

        private int GetFallbackRotation(ComparePageGeometry geometry)
        {
            return geometry.UnrotatedLandscape ? (int)_boundsRotationFallback : 0;
        }

        private static RectangleF RotateCompareBounds(RectangleF bounds, int rotation)
        {
            // PDF coordinates increase upward; the source inverse and target rotation are combined once.
            switch (rotation)
            {
                case 1:
                    return new RectangleF(bounds.Y, 1 - bounds.Right, bounds.Height, bounds.Width);
                case 2:
                    return new RectangleF(1 - bounds.Right, 1 - bounds.Bottom, bounds.Width, bounds.Height);
                case 3:
                    return new RectangleF(1 - bounds.Bottom, bounds.X, bounds.Height, bounds.Width);
                default:
                    return bounds;
            }
        }

        private ComparePageGeometry GetComparePageGeometry(int page)
        {
            ComparePageGeometry geometry;
            if (_comparePageGeometries.TryGetValue(page, out geometry))
                return geometry;

            var size = Document.PageSizes[page];
            if (!IsFinite(size.Width) || !IsFinite(size.Height) || size.Width < 1 || size.Height < 1)
                return new ComparePageGeometry();

            // Use the same integer device extent as PDFium's existing coordinate conversion.
            // Transform all four corners so CropBox offsets and intrinsic page rotation are retained.
            int width = (int)size.Width;
            int height = (int)size.Height;
            var origin = Document.PointToPdf(page, Point.Empty);
            var right = Document.PointToPdf(page, new Point(width, 0));
            var bottom = Document.PointToPdf(page, new Point(0, height));
            var corner = Document.PointToPdf(page, new Point(width, height));
            float left = Math.Min(Math.Min(origin.X, right.X), Math.Min(bottom.X, corner.X));
            float lower = Math.Min(Math.Min(origin.Y, right.Y), Math.Min(bottom.Y, corner.Y));
            float upper = Math.Max(Math.Max(origin.Y, right.Y), Math.Max(bottom.Y, corner.Y));
            float farRight = Math.Max(Math.Max(origin.X, right.X), Math.Max(bottom.X, corner.X));
            var bounds = RectangleF.FromLTRB(left, lower, farRight, upper);
            if (!IsFiniteBounds(bounds) || bounds.IsEmpty)
                return new ComparePageGeometry();

            // Only an effective 0-degree page maps device +X to PDF +X. Inherited rotation is included.
            float dx = right.X - origin.X;
            float dy = right.Y - origin.Y;
            bool noPageRotation = dx > 0 && Math.Abs(dy) <= Math.Abs(dx) * 0.00001f;
            bool landscape = bounds.Width - bounds.Height > Math.Max(bounds.Width, bounds.Height) * 0.00001f;
            geometry = new ComparePageGeometry(bounds, noPageRotation && landscape);
            _comparePageGeometries.Add(page, geometry);
            return geometry;
        }

        private static RectangleF NormalizeCompareBounds(RectangleF bounds)
        {
            if (bounds.Width < 0)
            {
                bounds.X += bounds.Width;
                bounds.Width = -bounds.Width;
            }
            if (bounds.Height < 0)
            {
                bounds.Y += bounds.Height;
                bounds.Height = -bounds.Height;
            }
            return bounds;
        }

        private static bool IsFiniteBounds(RectangleF bounds)
        {
            return IsFinite(bounds.X) && IsFinite(bounds.Y) && IsFinite(bounds.Width) && IsFinite(bounds.Height) &&
                IsFinite(bounds.Right) && IsFinite(bounds.Bottom);
        }

        private static bool IsFinite(float value)
        {
            return !float.IsNaN(value) && !float.IsInfinity(value);
        }

        private struct ComparePageGeometry
        {
            public readonly RectangleF Bounds;
            public readonly bool UnrotatedLandscape;

            public ComparePageGeometry(RectangleF bounds, bool unrotatedLandscape)
            {
                Bounds = bounds;
                UnrotatedLandscape = unrotatedLandscape;
            }
        }
    }
}
