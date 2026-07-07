using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;
using OneNote = Microsoft.Office.Interop.OneNote;

namespace OneNoteLangUpdate
{
    public partial class Form1 : Form
    {
        // OneNote uses this XML namespace for its hierarchy/page content (2013+).
        private static readonly XNamespace One = "http://schemas.microsoft.com/office/onenote/2013/onenote";

        public Form1()
        {
            InitializeComponent();
            LoadLanguages();
        }

        /// <summary>
        /// Populates the language dropdown with all specific cultures known to Windows.
        /// The underlying value is the culture name (used as the "lang" attribute in OneNote XML).
        /// </summary>
        private void LoadLanguages()
        {
            var cultures = CultureInfo.GetCultures(CultureTypes.SpecificCultures)
                .OrderBy(c => c.DisplayName)
                .Select(c => new LanguageItem(c))
                .ToArray();

            cmbLanguage.DisplayMember = "Display";
            cmbLanguage.ValueMember = "Code";
            cmbLanguage.Items.AddRange(cultures);

            // Default to the current UI culture if present.
            var current = cultures.FirstOrDefault(l => l.Code.Equals(CultureInfo.CurrentUICulture.Name, StringComparison.OrdinalIgnoreCase));
            cmbLanguage.SelectedItem = current ?? cultures.FirstOrDefault(l => l.Code == "en-US") ?? cultures.First();
        }

        private void btnBrowse_Click(object sender, EventArgs e)
        {
            if (openFileDialog.ShowDialog(this) == DialogResult.OK)
            {
                txtNotebookPath.Text = openFileDialog.FileName;
            }
        }

        private async void btnUpdate_Click(object sender, EventArgs e)
        {
            var path = txtNotebookPath.Text.Trim();
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                MessageBox.Show(this, "Please select a valid OneNote notebook or section file.",
                    "Invalid Path", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var language = cmbLanguage.SelectedItem as LanguageItem;
            if (language == null)
            {
                MessageBox.Show(this, "Please choose a language.", "Language Required",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SetBusy(true);
            txtLog.Clear();
            Log($"Opening \"{path}\" ...");
            Log($"Target language: {language.Display}");

            try
            {
                await Task.Run(() => UpdateNotebookLanguage(path, language.Code));
                Log("Done.");
                MessageBox.Show(this, "Language update completed.", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Log("ERROR: " + ex.Message);
                MessageBox.Show(this, ex.Message, "Update Failed",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                SetBusy(false);
            }
        }

        /// <summary>
        /// Connects to OneNote, opens the given file, enumerates every page under it,
        /// and updates the "lang" attribute on each page's content.
        /// Note: OneNote's schema does NOT allow "lang" on Notebook / SectionGroup / Section,
        /// so we only update page content (which is what drives proofing language).
        /// </summary>
        private void UpdateNotebookLanguage(string path, string languageCode)
        {
            OneNote.Application app = null;
            try
            {
                app = new OneNote.Application();

                // Open the file (notebook, section group, or section) and get its node id.
                string nodeId;
                app.OpenHierarchy(path, string.Empty, out nodeId, OneNote.CreateFileType.cftNone);

                // Retrieve full hierarchy under that node (sections + pages) - read-only walk.
                string hierarchyXml;
                app.GetHierarchy(nodeId, OneNote.HierarchyScope.hsPages, out hierarchyXml);

                var root = XElement.Parse(hierarchyXml);
                var sections = root.Descendants(One + "Section").ToList();
                var pages = root.Descendants(One + "Page").ToList();

                Invoke((Action)(() =>
                {
                    progressBar.Style = ProgressBarStyle.Continuous;
                    progressBar.Maximum = Math.Max(pages.Count, 1);
                    progressBar.Value = 0;
                }));

                LogFromWorker($"Found {sections.Count} section(s) and {pages.Count} page(s).");

                int processed = 0;
                int failed = 0;
                foreach (var page in pages)
                {
                    var pageId = (string)page.Attribute("ID");
                    var pageName = (string)page.Attribute("name") ?? "(untitled)";
                    try
                    {
                        UpdatePageLanguage(app, pageId, languageCode);
                        LogFromWorker($"Updated page: {pageName}");
                    }
                    catch (Exception ex)
                    {
                        failed++;
                        LogFromWorker($"Failed page \"{pageName}\": {ex.Message}");
                    }

                    processed++;
                    int local = processed;
                    Invoke((Action)(() => progressBar.Value = local));
                }

                LogFromWorker($"Completed. Success: {processed - failed}, Failed: {failed}.");
            }
            finally
            {
                if (app != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(app);
                }
            }
        }

        /// <summary>
        /// Reads a page's XML, updates the "lang" attribute on the page root and on
        /// every content element that supports it, then writes it back to OneNote.
        /// </summary>
        private static void UpdatePageLanguage(OneNote.Application app, string pageId, string languageCode)
        {
            string pageXml;
            app.GetPageContent(pageId, out pageXml, OneNote.PageInfo.piBasic);

            var page = XElement.Parse(pageXml);

            // Page root always accepts lang.
            page.SetAttributeValue("lang", languageCode);

            // Update lang on every descendant element that supports it in the OneNote schema.
            foreach (var el in page.Descendants())
            {
                if (SupportsLang(el) || el.Attribute("lang") != null)
                {
                    el.SetAttributeValue("lang", languageCode);
                }
            }

            app.UpdatePageContent(page.ToString(), DateTime.MinValue);
        }

        /// <summary>
        /// Elements in the OneNote page schema that legally carry the "lang" attribute.
        /// Notebook / SectionGroup / Section are intentionally excluded — the schema
        /// does not permit "lang" on those hierarchy nodes.
        /// </summary>
        private static bool SupportsLang(XElement el)
        {
            if (el.Name.Namespace != One) return false;
            var name = el.Name.LocalName;
            return name == "Page"
                || name == "Title"
                || name == "Outline"
                || name == "OE"
                || name == "T";
        }

        private void SetBusy(bool busy)
        {
            btnBrowse.Enabled = !busy;
            btnUpdate.Enabled = !busy;
            txtNotebookPath.Enabled = !busy;
            cmbLanguage.Enabled = !busy;
            progressBar.Style = busy ? ProgressBarStyle.Marquee : ProgressBarStyle.Continuous;
            if (!busy) progressBar.Value = 0;
            Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
        }

        private void Log(string message)
        {
            txtLog.AppendText($"[{DateTime.Now:HH:mm:ss}] {message}{Environment.NewLine}");
        }

        private void LogFromWorker(string message)
        {
            if (IsHandleCreated)
            {
                BeginInvoke((Action)(() => Log(message)));
            }
        }

        /// <summary>
        /// Simple DTO for the language ComboBox.
        /// </summary>
        private sealed class LanguageItem
        {
            public LanguageItem(CultureInfo culture)
            {
                Code = culture.Name;
                Display = $"{culture.DisplayName} ({culture.Name})";
            }

            public string Code { get; }
            public string Display { get; }

            public override string ToString() => Display;
        }
    }
}
