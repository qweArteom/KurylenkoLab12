using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Microsoft.Win32;
using Word = Microsoft.Office.Interop.Word;

namespace Lab12_WPF
{
    /// <summary>
    /// Лабораторна робота № 12 — COM / Microsoft.Office.Interop.Word
    /// Оцінка 90–100 балів:
    ///   • декілька шаблонів одного документа
    ///   • відображення й перегляд доступних шаблонів
    ///   • збереження за вказаним шляхом
    ///   • пошук і заміна в документі
    /// </summary>
    public partial class MainWindow : Window
    {
        // ── COM objects ──────────────────────────────────────────────────────
        private Word.Application _wordApp  = null;
        private Word.Document    _wordDoc  = null;

        // ── Template registry ────────────────────────────────────────────────
        // Кожний шаблон описується: назва, ім'я файлу .dotx, список полів-закладок
        private readonly List<TemplateInfo> _templates = new List<TemplateInfo>
        {
            new TemplateInfo(
                "Візитна картка",
                "visitka.dotx",
                "Шаблон для 10 однакових візитних карток.",
                new[] { "Company","Name","sname","tel","mail","Position" }
            ),
            new TemplateInfo(
                "Діловий лист",
                "business_letter.dotx",
                "Офіційний діловий лист з реквізитами відправника та підписом.",
                new[] { "sname","Name","Company","Position","tel","mail" }
            ),
            new TemplateInfo(
                "Службова записка",
                "memo.dotx",
                "Внутрішня службова записка для підрозділу компанії.",
                new[] { "sname","Name","Position","Company","tel","mail" }
            ),
            new TemplateInfo(
                "Резюме",
                "resume.dotx",
                "Функціональне резюме з блоками досвіду та контактів.",
                new[] { "sname","Name","Position","tel","mail","Company" }
            ),
            new TemplateInfo(
                "Сертифікат",
                "certificate.dotx",
                "Сертифікат про проходження курсу або закінчення програми.",
                new[] { "sname","Name","Company","Position","tel","mail" }
            ),
        };

        // ── Currently selected template ──────────────────────────────────────
        private TemplateInfo _selectedTemplate = null;

        // ────────────────────────────────────────────────────────────────────
        public MainWindow()
        {
            InitializeComponent();
            PopulateTemplateList();
        }

        // ── Populate ListBox ─────────────────────────────────────────────────
        private void PopulateTemplateList()
        {
            lbTemplates.Items.Clear();
            foreach (var t in _templates)
                lbTemplates.Items.Add(t.DisplayName);

            if (_templates.Count > 0)
                lbTemplates.SelectedIndex = 0;
        }

        // ── Template selection → preview ─────────────────────────────────────
        private void lbTemplates_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            int idx = lbTemplates.SelectedIndex;
            if (idx < 0 || idx >= _templates.Count) return;

            _selectedTemplate = _templates[idx];
            tbSelectedTemplate.Text = _selectedTemplate.DisplayName;
            ShowPreview(_selectedTemplate);
        }

        private void ShowPreview(TemplateInfo t)
        {
            spPreview.Children.Clear();

            // Title
            spPreview.Children.Add(MakeText(t.DisplayName, 14, FontWeights.Bold, "#0078D7"));
            spPreview.Children.Add(MakeText(t.Description, 11, FontWeights.Normal, "#444"));

            // File name
            spPreview.Children.Add(MakeText($"Файл шаблону: {t.FileName}", 11,
                FontWeights.Normal, "#777"));

            // Fields
            spPreview.Children.Add(MakeText("Поля шаблону:", 11, FontWeights.SemiBold, "#333"));
            foreach (var f in t.Fields)
                spPreview.Children.Add(MakeText($"  • {f}", 11, FontWeights.Normal, "#555"));

            // Template exists?
            string path = GetTemplatePath(t.FileName);
            bool exists = File.Exists(path);
            spPreview.Children.Add(MakeText(
                exists ? $"✔ Знайдено: {path}" : $"⚠ Файл не знайдено: {path}",
                10, FontWeights.Normal, exists ? "#107C10" : "#D83B01"));
        }

        private TextBlock MakeText(string text, double size,
            FontWeight weight, string hex)
        {
            return new TextBlock
            {
                Text       = text,
                FontSize   = size,
                FontWeight = weight,
                Foreground = new SolidColorBrush(
                    (Color)ColorConverter.ConvertFromString(hex)),
                TextWrapping = TextWrapping.Wrap,
                Margin     = new Thickness(0, 1, 0, 1)
            };
        }

        // ── Path helper ──────────────────────────────────────────────────────
        private string GetTemplatePath(string fileName)
        {
            // Look next to the EXE, then in a "Templates" sub-folder
            string exeDir = AppDomain.CurrentDomain.BaseDirectory;
            string candidate1 = Path.Combine(exeDir, fileName);
            string candidate2 = Path.Combine(exeDir, "Templates", fileName);
            if (File.Exists(candidate1)) return candidate1;
            if (File.Exists(candidate2)) return candidate2;
            return candidate1; // return the default even if missing (error handled later)
        }

        // ── CREATE document ──────────────────────────────────────────────────
        private void btnCreate_Click(object sender, RoutedEventArgs e)
        {
            if (_selectedTemplate == null)
            {
                MessageBox.Show("Оберіть шаблон зі списку.", "Увага",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            string templatePath = GetTemplatePath(_selectedTemplate.FileName);
            if (!File.Exists(templatePath))
            {
                MessageBox.Show(
                    $"Файл шаблону не знайдено:\n{templatePath}\n\n" +
                    "Помістіть файл .dotx поруч із EXE або у папку Templates.",
                    "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            try
            {
                // Close previous doc/app safely
                CloseWordObjects();

                _wordApp = new Word.Application();

                object tplPath   = templatePath;
                object missing   = System.Reflection.Missing.Value;
                object trueObj   = true;
                object falseObj  = false;

                _wordDoc = _wordApp.Documents.Add(
                    ref tplPath, ref missing, ref missing, ref missing);

                FillFormFields(_wordDoc);

                SetStatus($"Документ «{_selectedTemplate.DisplayName}» створено.");
            }
            catch (Exception ex)
            {
                CloseWordObjects();
                MessageBox.Show($"Помилка створення документа:\n{ex.Message}",
                    "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // ── Fill bookmarks / form fields ─────────────────────────────────────
        private void FillFormFields(Word.Document doc)
        {
            // Map field name → UI textbox value
            var data = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "sname",    txtSname.Text    },
                { "Name",     txtName.Text     },
                { "Company",  txtCompany.Text  },
                { "tel",      txtTel.Text      },
                { "mail",     txtMail.Text     },
                { "Position", txtPosition.Text },
            };

            // 1) FormFields (legacy Word form controls)
            foreach (Word.FormField ff in doc.FormFields)
            {
                if (data.TryGetValue(ff.Name, out string val))
                    ff.Range.Text = val;
            }

            // 2) Bookmarks (modern approach)
            foreach (Word.Bookmark bm in doc.Bookmarks)
            {
                if (data.TryGetValue(bm.Name, out string val))
                {
                    bm.Range.Text = val;
                    // Re-add bookmark because setting Range.Text removes it
                    object bmStart = bm.Start;
                    object bmEnd   = bm.End;
                }
            }

            // 3) Content Controls (DOCX content controls)
            foreach (Word.ContentControl cc in doc.ContentControls)
            {
                if (data.TryGetValue(cc.Tag ?? cc.Title ?? "", out string val))
                    cc.Range.Text = val;
            }
        }

        // ── SHOW document in Word ─────────────────────────────────────────────
        private void btnShow_Click(object sender, RoutedEventArgs e)
        {
            if (_wordApp == null || _wordDoc == null)
            {
                MessageBox.Show("Спочатку створіть документ.",
                    "Увага", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            _wordApp.Visible = true;
            _wordDoc.Activate();
            SetStatus("Документ відображено у Word.");
        }

        // ── SAVE document ─────────────────────────────────────────────────────
        private void btnSave_Click(object sender, RoutedEventArgs e)
        {
            if (_wordDoc == null)
            {
                MessageBox.Show("Спочатку створіть документ.",
                    "Увага", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            string path = txtSavePath.Text.Trim();
            if (string.IsNullOrEmpty(path))
            {
                MessageBox.Show("Вкажіть шлях для збереження.",
                    "Увага", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                // Ensure directory exists
                string dir = Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                    Directory.CreateDirectory(dir);

                object savePath = path;
                object fmt      = Word.WdSaveFormat.wdFormatXMLDocument;
                object missing  = System.Reflection.Missing.Value;

                _wordDoc.SaveAs2(ref savePath, ref fmt,
                    ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing);

                SetStatus($"Збережено: {path}");
                MessageBox.Show($"Документ збережено:\n{path}",
                    "Збережено", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Помилка збереження:\n{ex.Message}",
                    "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // ── Browse save path ──────────────────────────────────────────────────
        private void btnBrowseSave_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new SaveFileDialog
            {
                Filter     = "Word Document (*.docx)|*.docx|All files (*.*)|*.*",
                DefaultExt = ".docx",
                FileName   = "output.docx"
            };
            if (dlg.ShowDialog() == true)
                txtSavePath.Text = dlg.FileName;
        }

        // ── FIND & REPLACE ────────────────────────────────────────────────────
        private void btnFindReplace_Click(object sender, RoutedEventArgs e)
            => PerformFindReplace(replaceAll: false);

        private void btnReplaceAll_Click(object sender, RoutedEventArgs e)
            => PerformFindReplace(replaceAll: true);

        private void PerformFindReplace(bool replaceAll)
        {
            if (_wordDoc == null)
            {
                MessageBox.Show("Спочатку створіть документ.",
                    "Увага", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            string findText    = txtFind.Text;
            string replaceText = txtReplace.Text;

            if (string.IsNullOrEmpty(findText))
            {
                MessageBox.Show("Введіть текст для пошуку.",
                    "Увага", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                object missing  = System.Reflection.Missing.Value;
                object oTrue    = true;
                object oFalse   = false;
                object findObj  = findText;
                object replObj  = replaceText;
                object replMode = replaceAll
                    ? Word.WdReplace.wdReplaceAll
                    : Word.WdReplace.wdReplaceOne;
                object wrap     = Word.WdFindWrap.wdFindContinue;
                object matchCase       = false;
                object matchWholeWord  = false;
                object matchWildcards  = false;
                object matchSoundsLike = false;
                object matchAllForms   = false;
                object format          = false;

                Word.Find find = _wordDoc.Content.Find;
                find.ClearFormatting();
                find.Replacement.ClearFormatting();

                bool found = find.Execute(
                    ref findObj, ref matchCase, ref matchWholeWord,
                    ref matchWildcards, ref matchSoundsLike, ref matchAllForms,
                    ref oTrue, ref wrap, ref format,
                    ref replObj, ref replMode,
                    ref missing, ref missing, ref missing, ref missing);

                string msg = found
                    ? (replaceAll ? "Усі входження замінено." : "Перше входження замінено.")
                    : "Текст не знайдено.";
                SetStatus(msg);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Помилка пошуку/заміни:\n{ex.Message}",
                    "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // ── CLOSE document ────────────────────────────────────────────────────
        private void btnClose_Click(object sender, RoutedEventArgs e)
        {
            CloseWordObjects();
            SetStatus("Документ закрито.");
        }

        // ── Cleanup COM ───────────────────────────────────────────────────────
        private void CloseWordObjects()
        {
            try
            {
                if (_wordDoc != null)
                {
                    object saveChanges = Word.WdSaveOptions.wdDoNotSaveChanges;
                    _wordDoc.Close(ref saveChanges);
                    _wordDoc = null;
                }
            }
            catch { }

            try
            {
                _wordApp?.Quit();
                _wordApp = null;
            }
            catch { }
        }

        private void Window_Closed(object sender, EventArgs e)
            => CloseWordObjects();

        // ── Status bar helper ─────────────────────────────────────────────────
        private void SetStatus(string msg)
            => tbStatus.Text = msg;
    }

    // ── DTO ───────────────────────────────────────────────────────────────────
    public class TemplateInfo
    {
        public string   DisplayName { get; }
        public string   FileName    { get; }
        public string   Description { get; }
        public string[] Fields      { get; }

        public TemplateInfo(string displayName, string fileName,
                            string description, string[] fields)
        {
            DisplayName = displayName;
            FileName    = fileName;
            Description = description;
            Fields      = fields;
        }
    }
}
