using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;

namespace PdfiumViewer
{
    internal partial class PasswordForm : Form
    {
        private readonly float _fontPixelsAt96Dpi;
        private Font _scaledFont;

        public string Password
        {
            get { return _password.Text; }
        }

        public PasswordForm()
        {
            InitializeComponent();

            Text = PdfDocument.PasswordDialogTitle ?? Text;
            _helpLabel.Text = PdfDocument.PasswordDialogPrompt ?? _helpLabel.Text;
            label2.Text = PdfDocument.PasswordDialogLabel ?? label2.Text;
            _acceptButton.Text = PdfDocument.PasswordDialogAcceptText ?? _acceptButton.Text;
            _cancelButton.Text = PdfDocument.PasswordDialogCancelText ?? _cancelButton.Text;
            UpdateEnabled();

            // The default dialog font keeps its logical pixel height at process startup.
            _fontPixelsAt96Dpi = Font.SizeInPoints * 96 / 72 * Font.GetHeight() / Font.GetHeight(96);
            Disposed += delegate
            {
                if (_scaledFont != null)
                {
                    _scaledFont.Dispose();
                }
            };
        }

        protected override void OnLoad(EventArgs e)
        {
            ApplyDpiFont((int)CurrentAutoScaleDimensions.Width);
            base.OnLoad(e);
        }

        private void ApplyDpiFont(int dpi)
        {
            if (_scaledFont != null)
            {
                return;
            }

            _scaledFont = new Font(Font.FontFamily, _fontPixelsAt96Dpi * dpi / 96, Font.Style,
                GraphicsUnit.Pixel, Font.GdiCharSet, Font.GdiVerticalFont);
            Font = _scaledFont;

            // Size the client area from the localized content after applying the new font.
            Size preferred = tableLayoutPanel1.GetPreferredSize(Size.Empty);
            ClientSize = new Size(preferred.Width + Padding.Horizontal, preferred.Height + Padding.Vertical);
        }

        private void _password_TextChanged(object sender, EventArgs e)
        {
            UpdateEnabled();
        }

        private void UpdateEnabled()
        {
            _acceptButton.Enabled = _password.Text.Length > 0;
        }

        private void _acceptButton_Click(object sender, EventArgs e)
        {
            DialogResult = DialogResult.OK;
        }
    }
}
