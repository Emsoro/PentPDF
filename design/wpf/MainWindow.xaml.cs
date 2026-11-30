using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Win32;

namespace PentPdfPrototype
{
    public class OutlineNode : INotifyPropertyChanged
    {
        private bool isExpanded;

        public string Title { get; set; }
        public int Page { get; set; }
        public ObservableCollection<OutlineNode> Children { get; } = new ObservableCollection<OutlineNode>();

        public bool IsExpanded
        {
            get { return isExpanded; }
            set
            {
                if (isExpanded == value) return;
                isExpanded = value;
                if (PropertyChanged != null) PropertyChanged(this, new PropertyChangedEventArgs("IsExpanded"));
            }
        }

        public event PropertyChangedEventHandler PropertyChanged;

        public OutlineNode(string title, int page, bool expanded = false)
        {
            Title = title;
            Page = page;
            isExpanded = expanded;
        }
    }

    public class AnnotationItem
    {
        public string Id { get; set; }
        public int Page { get; set; }
        public string Kind { get; set; }
        public string Quote { get; set; }
        public string Note { get; set; }

        public string Title
        {
            get { return "第 " + Page + " 页 · " + (Kind == "note" ? "笔记" : "高亮"); }
        }

        public string Preview
        {
            get { return string.IsNullOrWhiteSpace(Note) ? Quote : Note; }
        }

        public Brush ColorBrush
        {
            get
            {
                return Kind == "note"
                    ? new SolidColorBrush(Color.FromRgb(0x6F, 0xB1, 0xFF))
                    : new SolidColorBrush(Color.FromRgb(0x9F, 0xD9, 0x00));
            }
        }
    }

    public class DocumentTab
    {
        public string Id { get; set; }
        public string Name { get; set; }
        public bool Dirty { get; set; }
        public int Page { get; set; }
        public int Zoom { get; set; }
        public string Mode { get; set; }
        public List<AnnotationItem> Annotations { get; set; }
        public List<AnnotationItem> Saved { get; set; }

        public string DisplayName
        {
            get { return Name + (Dirty ? " *" : ""); }
        }
    }

    public partial class MainWindow : Window
    {
        private const int Total = 12;

        private readonly string[] PageTitles =
        {
            "封面", "1 概述", "1.2 功能范围", "2 浏览模式", "2.2 双页", "2.3 连续滚动",
            "3 文本与注释", "3.1 文本选择", "3.2 高亮与笔记", "4 保存与关闭",
            "附录 A 快捷键", "附录 B 已知边界"
        };

        private readonly Dictionary<int, string> PageLead = new Dictionary<int, string>
        {
            { 2, "在单页视图中，视口居中显示一页；缩放与页内滚动共用同一套坐标映射。" },
            { 4, "双页模式把目标页作为左页，右侧显示 PageIndex+1；末页无右页时留白。" },
            { 7, "拖选文字后可以复制、高亮或写笔记；注释列表支持跳转与删除。" }
        };

        private readonly string[] GenericParagraphs =
        {
            "PentPdf 使用 PDFium 解析页面并绘制位图，文本层用于选择与命中测试。",
            "普通滚轮在本页内滚动，Ctrl+滚轮缩放；PageUp / PageDown 翻页。",
            "新增注释会标记文档为未保存；关闭时可在保存、不保存与取消之间选择。"
        };

        private int page = 1;
        private int zoom = 100;
        private string mode = "single";
        private string tool = "select";
        private string tab = "toc";
        private string docName = "sample.pdf";
        private string stateStatus = "就绪";
        private string noteQuote = "";
        private string selectionText = "";
        private bool tocVisible = true;
        private bool dark = false;
        private bool dirty = false;

        private ObservableCollection<OutlineNode> outline;
        private ObservableCollection<AnnotationItem> annotations;
        private List<AnnotationItem> savedAnnotations;
        private ObservableCollection<DocumentTab> documents;
        private DocumentTab activeDoc;
        private bool suppressTabSync;

        public MainWindow()
        {
            InitializeComponent();

            outline = new ObservableCollection<OutlineNode>
            {
                new OutlineNode("封面", 1),
                new OutlineNode("1 概述", 2, true)
                {
                    Children =
                    {
                        new OutlineNode("1.1 阅读器目标", 2),
                        new OutlineNode("1.2 功能范围", 3)
                    }
                },
                new OutlineNode("2 浏览模式", 4, true)
                {
                    Children =
                    {
                        new OutlineNode("2.1 单页", 4),
                        new OutlineNode("2.2 双页", 5),
                        new OutlineNode("2.3 连续滚动", 6)
                    }
                },
                new OutlineNode("3 文本与注释", 7)
                {
                    Children =
                    {
                        new OutlineNode("3.1 文本选择", 8),
                        new OutlineNode("3.2 高亮与笔记", 9),
                        new OutlineNode("3.3 注释列表", 9)
                    }
                },
                new OutlineNode("4 保存与关闭", 10),
                new OutlineNode("附录 A 快捷键", 11),
                new OutlineNode("附录 B 已知边界", 12)
            };
            OutlineTree.ItemsSource = outline;

            savedAnnotations = new List<AnnotationItem>
            {
                new AnnotationItem
                {
                    Id = "a1", Page = 2, Kind = "highlight",
                    Quote = PageLead[2], Note = ""
                },
                new AnnotationItem
                {
                    Id = "a2", Page = 4, Kind = "note",
                    Quote = PageLead[4], Note = "跳转时保证读到目标页。"
                }
            };
            annotations = new ObservableCollection<AnnotationItem>(CloneList(savedAnnotations));
            AnnotationList.ItemsSource = annotations;

            activeDoc = new DocumentTab
            {
                Id = Guid.NewGuid().ToString("N"),
                Name = docName,
                Page = page,
                Zoom = zoom,
                Mode = mode,
                Dirty = dirty,
                Annotations = CloneList(annotations),
                Saved = CloneList(savedAnnotations)
            };
            documents = new ObservableCollection<DocumentTab> { activeDoc };
            suppressTabSync = true;
            DocumentTabs.ItemsSource = documents;
            DocumentTabs.SelectedIndex = 0;
            suppressTabSync = false;

            RenderPages();
            RefreshChrome();
        }

        private static List<AnnotationItem> CloneList(IEnumerable<AnnotationItem> source)
        {
            return source.Select(a => new AnnotationItem
            {
                Id = a.Id, Page = a.Page, Kind = a.Kind, Quote = a.Quote, Note = a.Note
            }).ToList();
        }

        private static DocumentTab CreateDocument(string name)
        {
            return new DocumentTab
            {
                Id = Guid.NewGuid().ToString("N"),
                Name = name,
                Page = 1,
                Zoom = 100,
                Mode = "single",
                Dirty = false,
                Annotations = new List<AnnotationItem>(),
                Saved = new List<AnnotationItem>()
            };
        }

        private void SaveActiveToTab()
        {
            if (activeDoc == null || documents == null) return;
            activeDoc.Name = docName;
            activeDoc.Page = page;
            activeDoc.Zoom = zoom;
            activeDoc.Mode = mode;
            activeDoc.Dirty = dirty;
            activeDoc.Annotations = CloneList(annotations);
            activeDoc.Saved = CloneList(savedAnnotations);
            DocumentTabs.Items.Refresh();
        }

        private void LoadDocument(DocumentTab next)
        {
            if (next == null) return;
            SaveActiveToTab();
            activeDoc = next;
            docName = next.Name;
            page = next.Page;
            zoom = next.Zoom;
            mode = next.Mode;
            dirty = next.Dirty;
            annotations = new ObservableCollection<AnnotationItem>(CloneList(next.Annotations));
            savedAnnotations = CloneList(next.Saved);
            AnnotationList.ItemsSource = annotations;
            RenderPages();
            RefreshChrome();
        }

        private void RemoveDocument(DocumentTab doc)
        {
            if (doc == null || documents == null) return;
            int index = documents.IndexOf(doc);
            if (index < 0) return;
            documents.Remove(doc);

            if (documents.Count == 0)
            {
                doc = CreateDocument("sample.pdf");
                documents.Add(doc);
                index = 0;
            }

            int target = Math.Min(index, documents.Count - 1);
            suppressTabSync = true;
            DocumentTabs.SelectedIndex = target;
            suppressTabSync = false;
            LoadDocument(documents[target]);
            stateStatus = "文档已关闭";
            RefreshChrome();
        }

        private string GetLead(int n)
        {
            if (PageLead.ContainsKey(n)) return PageLead[n];
            return PageTitles[n - 1];
        }

        /* ---------- 页面渲染 ---------- */

        private void RenderPages()
        {
            PagesPanel.Children.Clear();
            PagesPanel.Orientation = mode == "two" ? Orientation.Horizontal : Orientation.Vertical;

            IEnumerable<int> list;
            if (mode == "single") list = new[] { page };
            else if (mode == "two") list = new[] { page, page + 1 }.Where(n => n <= Total);
            else list = Enumerable.Range(1, Total);

            double scale = zoom / 100.0;
            foreach (int n in list)
            {
                var slot = new Border
                {
                    Tag = n,
                    Margin = mode == "two"
                        ? new Thickness(0, 0, 16, 0)
                        : new Thickness(0, 0, 0, 16),
                    Child = BuildSheet(n)
                };
                slot.LayoutTransform = new ScaleTransform(scale, scale);
                PagesPanel.Children.Add(slot);
            }

            PageScroll.ScrollToTop();
            if (mode == "continuous") ScrollToPage(page);
        }

        private Border BuildSheet(int n)
        {
            var sheet = new Border { Style = (Style)FindResource("PageSheet") };
            var root = new Grid();
            for (int i = 0; i < 6; i++)
            {
                root.RowDefinitions.Add(new RowDefinition
                {
                    Height = i == 5 ? new GridLength(1, GridUnitType.Star) : GridLength.Auto
                });
            }

            var head = new Grid { Margin = new Thickness(0, 0, 0, 20) };
            head.ColumnDefinitions.Add(new ColumnDefinition());
            head.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            head.Children.Add(new TextBlock
            {
                Text = "PENTPDF · 使用指南",
                FontSize = 10,
                Foreground = new SolidColorBrush(Color.FromRgb(0x7E, 0x84, 0x9B))
            });
            var local = new TextBlock
            {
                Text = "本地渲染",
                FontSize = 10,
                Foreground = new SolidColorBrush(Color.FromRgb(0x7E, 0x84, 0x9B))
            };
            Grid.SetColumn(local, 1);
            head.Children.Add(local);
            Grid.SetRow(head, 0);
            root.Children.Add(head);

            var title = new TextBlock
            {
                Text = PageTitles[n - 1],
                FontSize = 22,
                FontWeight = FontWeights.Bold,
                Foreground = new SolidColorBrush(Color.FromRgb(0x23, 0x27, 0x3D)),
                Margin = new Thickness(0, 0, 0, 16)
            };
            Grid.SetRow(title, 1);
            root.Children.Add(title);

            AddParagraph(root, 2, GetLead(n), n);
            AddParagraph(root, 3, GenericParagraphs[0], n);
            AddParagraph(root, 4, GenericParagraphs[1], n);

            var footer = new TextBlock
            {
                Text = n + " / " + Total,
                FontSize = 10,
                Foreground = new SolidColorBrush(Color.FromRgb(0x9A, 0xA0, 0xB4)),
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Bottom
            };
            Grid.SetRow(footer, 5);
            root.Children.Add(footer);

            if (annotations.Any(a => a.Page == n && a.Kind == "note"))
            {
                var pin = new Border
                {
                    Width = 22,
                    Height = 22,
                    CornerRadius = new CornerRadius(11),
                    Background = new SolidColorBrush(Color.FromRgb(0x6F, 0xB1, 0xFF)),
                    HorizontalAlignment = HorizontalAlignment.Right,
                    VerticalAlignment = VerticalAlignment.Top,
                    Margin = new Thickness(0, -30, 0, 0)
                };
                pin.Child = new TextBlock
                {
                    Text = "✐",
                    FontSize = 10,
                    FontWeight = FontWeights.Bold,
                    Foreground = Brushes.White,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center
                };
                Grid.SetRow(pin, 0);
                root.Children.Add(pin);
            }

            sheet.Child = root;
            return sheet;
        }

        private void AddParagraph(Grid root, int row, string text, int n)
        {
            var tb = new TextBlock
            {
                FontSize = 13,
                LineHeight = 26,
                TextWrapping = TextWrapping.Wrap,
                Foreground = new SolidColorBrush(Color.FromRgb(0x40, 0x45, 0x60)),
                Margin = new Thickness(0, 0, 0, 14)
            };

            var hits = annotations
                .Where(a => a.Page == n && !string.IsNullOrEmpty(a.Quote) && text.Contains(a.Quote))
                .OrderBy(a => text.IndexOf(a.Quote, StringComparison.Ordinal))
                .ToList();

            if (hits.Count == 0)
            {
                tb.Text = text;
            }
            else
            {
                int cursor = 0;
                foreach (var a in hits)
                {
                    int pos = text.IndexOf(a.Quote, cursor, StringComparison.Ordinal);
                    if (pos < 0) continue;
                    if (pos > cursor) tb.Inlines.Add(new Run(text.Substring(cursor, pos - cursor)));

                    var run = new Run(a.Quote);
                    run.Background = a.Kind == "note"
                        ? new SolidColorBrush(Color.FromArgb(0x5C, 0x6F, 0xB1, 0xFF))
                        : new SolidColorBrush(Color.FromArgb(0xB8, 0xC9, 0xFF, 0x1A));
                    run.Foreground = new SolidColorBrush(Color.FromRgb(0x1B, 0x20, 0x3C));
                    run.FontWeight = FontWeights.Bold;
                    tb.Inlines.Add(run);
                    cursor = pos + a.Quote.Length;
                }
                if (cursor < text.Length) tb.Inlines.Add(new Run(text.Substring(cursor)));
            }

            Grid.SetRow(tb, row);
            root.Children.Add(tb);
        }

        private void ScrollToPage(int n)
        {
            if (mode != "continuous") return;
            Dispatcher.BeginInvoke(new Action(() =>
            {
                var slot = PagesPanel.Children.OfType<Border>()
                    .FirstOrDefault(b => b.Tag is int && (int)b.Tag == n);
                if (slot != null) slot.BringIntoView();
            }), DispatcherPriority.Loaded);
        }

        /* ---------- UI 刷新 ---------- */

        private void RefreshChrome()
        {
            PageInput.Text = page.ToString();
            ZoomLabel.Text = zoom + "%";
            StatPage.Text = page + " / " + Total;
            StatZoom.Text = zoom + "%";
            StatNotes.Text = annotations.Count + " 条";
            AnnotationCountBadge.Text = annotations.Count.ToString();
            Progress.Value = (double)page / Total;
            DocName.Text = docName;
            DirtyBadge.Visibility = dirty ? Visibility.Visible : Visibility.Collapsed;
            Title = "PentPdf · " + docName + (dirty ? " *" : "") + " · PDFIUM · OFFLINE";
            StatusText.Text = stateStatus;
            StatTool.Text = string.IsNullOrEmpty(selectionText)
                ? tool
                : tool + " · " + selectionText.Length + " 字符";

            SidebarColumn.Width = tocVisible ? new GridLength(268) : new GridLength(34);
            SidebarHeaderColumn.Width = tocVisible ? new GridLength(268) : new GridLength(34);
            HeaderLeftContent.Visibility = tocVisible ? Visibility.Visible : Visibility.Collapsed;
            HeaderLeftRail.Visibility = tocVisible ? Visibility.Collapsed : Visibility.Visible;
            SidebarContent.Visibility = tocVisible ? Visibility.Visible : Visibility.Collapsed;
            TocRail.Visibility = tocVisible ? Visibility.Collapsed : Visibility.Visible;

            foreach (var b in new[] { ModeSingle, ModeTwo, ModeContinuous })
            {
                bool on = (string)b.Tag == mode;
                b.Background = on ? (Brush)FindResource("Navy") : (Brush)FindResource("SurfaceAlt");
                b.Foreground = on ? Brushes.White : (Brush)FindResource("Text");
            }

            foreach (var b in new[] { ToolSelect, ToolPan, ToolHighlight, ToolNote })
            {
                bool on = (string)b.Tag == tool;
                b.Background = on ? new SolidColorBrush(Color.FromArgb(0x38, 0xC9, 0xFF, 0x1A))
                                  : Brushes.Transparent;
                b.Foreground = on ? (Brush)FindResource("Navy") : (Brush)FindResource("Text");
            }

            TocTab.Background = tab == "toc" ? (Brush)FindResource("SurfaceAlt") : Brushes.Transparent;
            AnnotTab.Background = tab == "annot" ? (Brush)FindResource("SurfaceAlt") : Brushes.Transparent;
            TocTab.BorderBrush = tab == "toc" ? (Brush)FindResource("LimeDark") : Brushes.Transparent;
            AnnotTab.BorderBrush = tab == "annot" ? (Brush)FindResource("LimeDark") : Brushes.Transparent;
            TocActions.Visibility = tab == "toc" ? Visibility.Visible : Visibility.Collapsed;
            OutlineTree.Visibility = tab == "toc" ? Visibility.Visible : Visibility.Collapsed;
            AnnotationList.Visibility = tab == "annot" ? Visibility.Visible : Visibility.Collapsed;

            SaveActiveToTab();
        }

        /* ---------- 状态操作 ---------- */

        private void ClampPage()
        {
            if (page < 1) page = 1;
            if (page > Total) page = Total;
        }

        private void SetPage(int n)
        {
            page = n;
            ClampPage();
            RenderPages();
            RefreshChrome();
        }

        private void SetMode(string value)
        {
            mode = value;
            stateStatus = "浏览模式：" + (mode == "single" ? "单页" : mode == "two" ? "双页" : "连续滚动");
            RenderPages();
            RefreshChrome();
        }

        private void SetZoom(int value)
        {
            zoom = value;
            if (zoom < 50) zoom = 50;
            if (zoom > 200) zoom = 200;
            stateStatus = "缩放 " + zoom + "%";
            RenderPages();
            RefreshChrome();
        }

        private void SetTool(string value)
        {
            tool = value;
            stateStatus = "工具：" + (tool == "select" ? "选择" : tool == "pan" ? "平移"
                                     : tool == "highlight" ? "高亮" : "笔记");
            RefreshChrome();
        }

        private void AddAnnotation(string kind, string quote, string note = "")
        {
            annotations.Add(new AnnotationItem
            {
                Id = Guid.NewGuid().ToString("N"),
                Page = page,
                Kind = kind,
                Quote = quote,
                Note = note
            });
            selectionText = "";
            dirty = true;
            stateStatus = kind == "note" ? "笔记已添加" : "高亮已添加";
            RenderPages();
            RefreshChrome();
        }

        /* ---------- 菜单 / 命令栏 ---------- */

        private void Open_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog
            {
                Title = "打开 PDF",
                Filter = "PDF 文件 (*.pdf)|*.pdf|所有文件 (*.*)|*.*"
            };
            if (dialog.ShowDialog() != true) return;

            var next = CreateDocument(Path.GetFileName(dialog.FileName));
            documents.Add(next);
            suppressTabSync = true;
            DocumentTabs.SelectedItem = next;
            suppressTabSync = false;
            LoadDocument(next);
            stateStatus = "已打开 " + next.Name;
            RefreshChrome();
        }

        private void Save_Click(object sender, RoutedEventArgs e)
        {
            savedAnnotations = CloneList(annotations);
            dirty = false;
            stateStatus = "注释已保存到 " + Path.GetFileNameWithoutExtension(docName) + ".pentpdf.json";
            RefreshChrome();
        }

        private void Close_Click(object sender, RoutedEventArgs e)
        {
            if (!dirty)
            {
                RemoveDocument(activeDoc);
                return;
            }
            CloseMessage.Text = "“" + docName + "” 有 " + annotations.Count +
                " 条未保存的注释。选择 Save 保存后关闭，或选择 Don't save 放弃更改。";
            CloseOverlay.Visibility = Visibility.Visible;
        }

        private void ZoomIn_Click(object sender, RoutedEventArgs e) => SetZoom(zoom + 25);
        private void ZoomOut_Click(object sender, RoutedEventArgs e) => SetZoom(zoom - 25);

        private void Fit_Click(object sender, RoutedEventArgs e)
        {
            SetZoom(100);
            stateStatus = "已适应页面宽度（原型按 100% 演示）";
            RefreshChrome();
        }

        private void Prev_Click(object sender, RoutedEventArgs e)
        {
            SetPage(page - (mode == "two" ? 2 : 1));
        }

        private void Next_Click(object sender, RoutedEventArgs e)
        {
            SetPage(page + (mode == "two" ? 2 : 1));
        }

        private void ModeSingle_Click(object sender, RoutedEventArgs e) => SetMode("single");
        private void ModeTwo_Click(object sender, RoutedEventArgs e) => SetMode("two");
        private void ModeContinuous_Click(object sender, RoutedEventArgs e) => SetMode("continuous");

        private void Mode_Click(object sender, RoutedEventArgs e)
        {
            SetMode(((Button)sender).Tag.ToString());
        }

        private void Tool_Click(object sender, RoutedEventArgs e)
        {
            SetTool(((Button)sender).Tag.ToString());
        }

        private void SideTab_Click(object sender, RoutedEventArgs e)
        {
            tab = ((Button)sender).Tag.ToString();
            RefreshChrome();
        }

        private void ToggleToc_Click(object sender, RoutedEventArgs e)
        {
            tocVisible = !tocVisible;
            stateStatus = tocVisible ? "目录已显示" : "目录已隐藏";
            RefreshChrome();
        }

        private void SetExpanded(OutlineNode node, bool value)
        {
            node.IsExpanded = value;
            foreach (var child in node.Children) SetExpanded(child, value);
        }

        private void ExpandToc_Click(object sender, RoutedEventArgs e)
        {
            foreach (var node in outline) SetExpanded(node, true);
            stateStatus = "目录已全部展开";
            RefreshChrome();
        }

        private void CollapseToc_Click(object sender, RoutedEventArgs e)
        {
            foreach (var node in outline) SetExpanded(node, false);
            stateStatus = "目录已全部收缩";
            RefreshChrome();
        }

        private void Theme_Click(object sender, RoutedEventArgs e)
        {
            dark = !dark;
            Application.Current.Resources["Bg"] = new SolidColorBrush(dark
                ? Color.FromRgb(0x12, 0x17, 0x2B) : Color.FromRgb(0xE8, 0xEA, 0xF4));
            Application.Current.Resources["Card"] = new SolidColorBrush(dark
                ? Color.FromRgb(0x23, 0x29, 0x49) : Colors.White);
            Application.Current.Resources["SurfaceAlt"] = new SolidColorBrush(dark
                ? Color.FromRgb(0x1B, 0x20, 0x3C) : Color.FromRgb(0xF1, 0xF3, 0xF9));
            Application.Current.Resources["ControlFill"] = Application.Current.Resources["SurfaceAlt"];
            Application.Current.Resources["Text"] = new SolidColorBrush(dark
                ? Color.FromRgb(0xF5, 0xF6, 0xFF) : Color.FromRgb(0x23, 0x27, 0x3D));
            Application.Current.Resources["Border"] = new SolidColorBrush(dark
                ? Color.FromRgb(0x30, 0x36, 0x61) : Color.FromRgb(0xE9, 0xEB, 0xF3));
            Application.Current.Resources["Muted"] = new SolidColorBrush(dark
                ? Color.FromRgb(0xB9, 0xBF, 0xD8) : Color.FromRgb(0x7E, 0x84, 0x9B));
            stateStatus = dark ? "深色主题" : "浅色主题";
            RefreshChrome();
        }

        private void Copy_Click(object sender, RoutedEventArgs e)
        {
            string text = string.IsNullOrWhiteSpace(selectionText) ? GetLead(page) : selectionText;
            try
            {
                Clipboard.SetText(text);
                stateStatus = "已复制 " + text.Length + " 个字符";
            }
            catch (Exception)
            {
                stateStatus = "复制失败";
            }
            RefreshChrome();
        }

        private void Highlight_Click(object sender, RoutedEventArgs e)
        {
            string quote = string.IsNullOrWhiteSpace(selectionText) ? GetLead(page) : selectionText;
            AddAnnotation("highlight", quote);
        }

        private void Note_Click(object sender, RoutedEventArgs e)
        {
            noteQuote = string.IsNullOrWhiteSpace(selectionText) ? GetLead(page) : selectionText;
            NoteQuote.Text = noteQuote;
            NoteText.Text = "";
            NoteOverlay.Visibility = Visibility.Visible;
            NoteText.Focus();
        }

        private void Delete_Click(object sender, RoutedEventArgs e)
        {
            if (annotations.Count == 0)
            {
                stateStatus = "当前没有注释";
                RefreshChrome();
                return;
            }
            annotations.RemoveAt(annotations.Count - 1);
            dirty = true;
            stateStatus = "已删除注释";
            RenderPages();
            RefreshChrome();
        }

        private void DeleteAnnotation_Click(object sender, RoutedEventArgs e)
        {
            string id = (string)((Button)sender).Tag;
            var item = annotations.FirstOrDefault(a => a.Id == id);
            if (item == null) return;
            annotations.Remove(item);
            dirty = true;
            stateStatus = "已删除注释";
            RenderPages();
            RefreshChrome();
        }

        /* ---------- 对话框 ---------- */

        private void NoteCancel_Click(object sender, RoutedEventArgs e)
        {
            NoteOverlay.Visibility = Visibility.Collapsed;
        }

        private void NoteSave_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(NoteText.Text))
            {
                stateStatus = "请输入笔记内容";
                RefreshChrome();
                return;
            }
            string quote = NoteQuote.Text;
            string note = NoteText.Text.Trim();
            NoteOverlay.Visibility = Visibility.Collapsed;
            AddAnnotation("note", quote, note);
        }

        private void CloseCancel_Click(object sender, RoutedEventArgs e)
        {
            CloseOverlay.Visibility = Visibility.Collapsed;
        }

        private void CloseSave_Click(object sender, RoutedEventArgs e)
        {
            CloseOverlay.Visibility = Visibility.Collapsed;
            Save_Click(sender, e);
            RemoveDocument(activeDoc);
        }

        private void CloseDiscard_Click(object sender, RoutedEventArgs e)
        {
            CloseOverlay.Visibility = Visibility.Collapsed;
            annotations = new ObservableCollection<AnnotationItem>(CloneList(savedAnnotations));
            AnnotationList.ItemsSource = annotations;
            dirty = false;
            RemoveDocument(activeDoc);
        }

        /* ---------- 列表 / 输入 ---------- */

        private void OutlineTree_SelectedItemChanged(object sender, RoutedPropertyChangedEventArgs<object> e)
        {
            var node = e.NewValue as OutlineNode;
            if (node != null) SetPage(node.Page);
        }

        private void AnnotationList_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var item = AnnotationList.SelectedItem as AnnotationItem;
            if (item == null) return;
            SetPage(item.Page);
        }

        private void DocumentTabs_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (suppressTabSync) return;
            var next = e.AddedItems.OfType<DocumentTab>().FirstOrDefault();
            if (next != null && !ReferenceEquals(next, activeDoc)) LoadDocument(next);
        }

        private void CloseDocument_Click(object sender, RoutedEventArgs e)
        {
            string id = (string)((Button)sender).Tag;
            var doc = documents == null ? null : documents.FirstOrDefault(d => d.Id == id);
            if (doc == null) return;

            if (ReferenceEquals(doc, activeDoc) && doc.Dirty)
            {
                CloseMessage.Text = "“" + doc.Name + "” 有未保存的注释。选择 Save 保存后关闭，或选择 Don't save 放弃更改。";
                CloseOverlay.Visibility = Visibility.Visible;
                return;
            }
            RemoveDocument(doc);
        }

        private void PageInput_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Enter) return;
            int value;
            if (int.TryParse(PageInput.Text, out value)) SetPage(value);
            e.Handled = true;
        }

        private void PageScroll_ScrollChanged(object sender, ScrollChangedEventArgs e)
        {
            if (mode != "continuous" || PagesPanel.Children.Count == 0) return;

            double best = double.MaxValue;
            int target = page;
            foreach (var slot in PagesPanel.Children.OfType<Border>())
            {
                Point p = slot.TransformToVisual(PageScroll).Transform(new Point(0, 0));
                double distance = Math.Abs(p.Y - 18);
                if (distance < best)
                {
                    best = distance;
                    target = (int)slot.Tag;
                }
            }
            if (target != page)
            {
                page = target;
                RefreshChrome();
            }
        }

        private void Window_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                if (NoteOverlay.Visibility == Visibility.Visible) NoteOverlay.Visibility = Visibility.Collapsed;
                if (CloseOverlay.Visibility == Visibility.Visible) CloseOverlay.Visibility = Visibility.Collapsed;
                e.Handled = true;
                return;
            }

            if (Keyboard.FocusedElement is TextBox) return;

            bool ctrl = (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control;
            if (ctrl)
            {
                switch (e.Key)
                {
                    case Key.O: Open_Click(sender, e); break;
                    case Key.S: Save_Click(sender, e); break;
                    case Key.W: Close_Click(sender, e); break;
                    case Key.C: Copy_Click(sender, e); break;
                    case Key.H: Highlight_Click(sender, e); break;
                    case Key.M: Note_Click(sender, e); break;
                    case Key.OemPlus:
                    case Key.Add: ZoomIn_Click(sender, e); break;
                    case Key.OemMinus:
                    case Key.Subtract: ZoomOut_Click(sender, e); break;
                    default: return;
                }
                e.Handled = true;
            }
            else if (e.Key == Key.F9)
            {
                ToggleToc_Click(sender, e);
                e.Handled = true;
            }
        }
    }
}
