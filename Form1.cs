using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace görüntütarama
{
    public partial class Form1 : Form
    {
        private const int PathColumnIndex = 3;
        private const int IconButtonWidth = 24;
        private const int IconButtonHeight = 20;

        private const uint SIID_FOLDER = 3;
        private const uint SHGSI_ICON = 0x000000100;
        private const uint SHGSI_SMALLICON = 0x000000001;

        private TextBox txtRelativePath = null!;
        private NumericUpDown numMaxDepth = null!;
        private TextBox txtUncPaths = null!;
        private Button btnSearch = null!;
        private Button btnCancel = null!;
        private ListView lvResults = null!;
        private ContextMenuStrip cmsResults = null!;
        private ToolTip ttResults = null!;
        private Bitmap _folderIconBitmap = null!;
        private Label lblStatus = null!;

        private ListViewItem? _rightClickedItem;
        private string? _rightClickedCellText;
        private string? _rightClickedColumnName;
        private int _hoveredIconItemIndex = -1;

        private CancellationTokenSource? _cts;

        private sealed class BufferedListView : ListView
        {
            public BufferedListView()
            {
                DoubleBuffered = true;
            }
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct SHSTOCKICONINFO
        {
            public uint cbSize;
            public IntPtr hIcon;
            public int iSysImageIndex;
            public int iIcon;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
            public string szPath;
        }

        [DllImport("shell32.dll", SetLastError = false)]
        private static extern int SHGetStockIconInfo(uint siid, uint uFlags, ref SHSTOCKICONINFO psii);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool DestroyIcon(IntPtr hIcon);

        private static readonly HashSet<string> SkipFolders = new(StringComparer.OrdinalIgnoreCase)
        {
            "Windows", "Program Files", "Program Files (x86)", "ProgramData",
            "$Recycle.Bin", "System Volume Information", "Recovery", "PerfLogs"
        };

        private static readonly ConcurrentDictionary<string, string> HostDisplayCache = new(StringComparer.OrdinalIgnoreCase);

        [DllImport("mpr.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern int WNetGetConnection(string localName, StringBuilder remoteName, ref int length);

        private sealed record SearchSource(
            string RootPath,
            string SourceType,
            string ComputerName,
            string ShareOrDriveInfo);

        private sealed record SearchResultItem(
            SearchSource Source,
            string FoundPath);

        public Form1()
        {
            InitializeComponent();
            InitializeCustomUI();
        }

        private void Form1_Load(object? sender, EventArgs e)
        {
        }

        private void InitializeCustomUI()
        {
            Text = "Sunucu & Ağ Diski Yol Bulucu";
            Size = new Size(980, 600);
            MinimumSize = new Size(820, 500);
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);

            var lblPath = new Label { Text = "Aranan Göreceli Yol:", Location = new Point(15, 18), AutoSize = true };
            txtRelativePath = new TextBox
            {
                Location = new Point(160, 15),
                Width = 420,
                Text = @"\Images\2021-01-07"
            };

            var lblDepth = new Label { Text = "Max Derinlik:", Location = new Point(600, 18), AutoSize = true };
            numMaxDepth = new NumericUpDown
            {
                Location = new Point(695, 15),
                Width = 75,
                Minimum = 0,
                Maximum = 4,
                Value = 1
            };

            var lblUnc = new Label
            {
                Text = "Ekstra UNC / Ağ Yolları (Her satıra bir tane, örn: \\\\192.168.1.50\\Paylasim):",
                Location = new Point(15, 52),
                AutoSize = true
            };
            txtUncPaths = new TextBox
            {
                Location = new Point(15, 75),
                Size = new Size(930, 75),
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                PlaceholderText = @"\\192.168.1.10\Arsiv1" + Environment.NewLine + @"\\192.168.1.11\Arsiv2"
            };

            btnSearch = new Button { Text = "Tüm Disklerde Ara", Location = new Point(15, 162), Size = new Size(160, 34) };
            btnSearch.Click += BtnSearch_Click;

            btnCancel = new Button { Text = "İptal", Location = new Point(185, 162), Size = new Size(90, 34), Enabled = false };
            btnCancel.Click += (_, _) => _cts?.Cancel();

            lblStatus = new Label
            {
                Text = "Hazır. (Klasör simgesine tıklayarak dizine gidebilir, sağ tık ile kopyalayabilirsiniz)",
                Location = new Point(290, 170),
                AutoSize = true
            };

            components ??= new System.ComponentModel.Container();
            ttResults = new ToolTip(components)
            {
                InitialDelay = 250,
                ReshowDelay = 100
            };
            _folderIconBitmap = CreateFolderIconBitmap();
            FormClosed += (_, _) => _folderIconBitmap.Dispose();

            var rowHeightImageList = new ImageList(components)
            {
                ImageSize = new Size(1, 26)
            };

            lvResults = new BufferedListView
            {
                Location = new Point(15, 210),
                Size = new Size(930, 335),
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                OwnerDraw = true,
                SmallImageList = rowHeightImageList,
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
            };

            lvResults.Columns.Add("Kaynak Türü", 130);
            lvResults.Columns.Add("Geldiği Bilgisayar / Sunucu", 220);
            lvResults.Columns.Add("Disk / Ağ Paylaşımı", 210);
            lvResults.Columns.Add("Bulunan Tam Klasör / Dosya Yolu", 365);

            InitializeResultsContextMenu();

            lvResults.DrawColumnHeader += (_, e) => e.DrawDefault = true;
            lvResults.DrawSubItem += LvResults_DrawSubItem;
            lvResults.MouseMove += LvResults_MouseMove;
            lvResults.MouseLeave += LvResults_MouseLeave;
            lvResults.MouseClick += LvResults_MouseClick;
            lvResults.DoubleClick += LvResults_DoubleClick;
            lvResults.KeyDown += LvResults_KeyDown;
            lvResults.Resize += LvResults_Resize;

            Controls.AddRange(new Control[]
            {
                lblPath, txtRelativePath, lblDepth, numMaxDepth,
                lblUnc, txtUncPaths, btnSearch, btnCancel, lblStatus, lvResults
            });
        }

        private void InitializeResultsContextMenu()
        {
            components ??= new System.ComponentModel.Container();
            cmsResults = new ContextMenuStrip(components);

            var miCopyClickedCell = new ToolStripMenuItem("Tıklanan Alanı Kopyala")
            {
                Font = new Font(Font, FontStyle.Bold)
            };
            miCopyClickedCell.Click += (_, _) =>
            {
                if (!string.IsNullOrEmpty(_rightClickedCellText))
                    CopyToClipboard(_rightClickedCellText, _rightClickedColumnName ?? "Alan");
            };

            var sepClickedCell = new ToolStripSeparator();

            var miCopySourceType = new ToolStripMenuItem("Kaynak Türü Kopyala");
            miCopySourceType.Click += (_, _) => CopySelectedColumn(0, "Kaynak Türü", _rightClickedItem);

            var miCopyComputer = new ToolStripMenuItem("Geldiği Bilgisayar / Sunucu Kopyala");
            miCopyComputer.Click += (_, _) => CopySelectedColumn(1, "Geldiği Bilgisayar / Sunucu", _rightClickedItem);

            var miCopyShare = new ToolStripMenuItem("Disk / Ağ Paylaşımı Kopyala");
            miCopyShare.Click += (_, _) => CopySelectedColumn(2, "Disk / Ağ Paylaşımı", _rightClickedItem);

            var miCopyFullPath = new ToolStripMenuItem("Bulunan Tam Klasör / Dosya Yolu Kopyala");
            miCopyFullPath.Click += (_, _) => CopySelectedColumn(3, "Bulunan Tam Klasör / Dosya Yolu", _rightClickedItem);

            var miCopyRow = new ToolStripMenuItem("Tüm Satırı Kopyala")
            {
                ShortcutKeyDisplayString = "Ctrl+C"
            };
            miCopyRow.Click += (_, _) => CopySelectedRows(_rightClickedItem);

            var miOpenLocation = new ToolStripMenuItem("Klasör Konumunu Aç");
            miOpenLocation.Click += (_, _) => OpenItemLocation(_rightClickedItem);

            cmsResults.Items.AddRange(new ToolStripItem[]
            {
                miCopyClickedCell,
                sepClickedCell,
                miCopySourceType,
                miCopyComputer,
                miCopyShare,
                miCopyFullPath,
                new ToolStripSeparator(),
                miCopyRow,
                miOpenLocation
            });

            cmsResults.Opening += (_, e) =>
            {
                Point clientPt = lvResults.PointToClient(Cursor.Position);
                ListViewHitTestInfo hit = lvResults.HitTest(clientPt);

                _rightClickedItem = hit.Item;
                _rightClickedCellText = null;
                _rightClickedColumnName = null;

                if (hit.Item == null && lvResults.SelectedItems.Count == 0)
                {
                    e.Cancel = true;
                    return;
                }

                if (hit.Item != null && hit.SubItem != null)
                {
                    int colIndex = hit.Item.SubItems.IndexOf(hit.SubItem);
                    if (colIndex >= 0 && colIndex < lvResults.Columns.Count)
                    {
                        _rightClickedColumnName = lvResults.Columns[colIndex].Text;
                        _rightClickedCellText = hit.SubItem.Text;
                        miCopyClickedCell.Text = $"Tıklanan Alanı Kopyala ({_rightClickedColumnName})";
                        miCopyClickedCell.Visible = true;
                        sepClickedCell.Visible = true;
                        return;
                    }
                }

                miCopyClickedCell.Visible = false;
                sepClickedCell.Visible = false;
            };

            lvResults.ContextMenuStrip = cmsResults;
        }

        private async void BtnSearch_Click(object? sender, EventArgs e)
        {
            string cleanRelativePath = txtRelativePath.Text
                .Trim()
                .Replace('/', '\\')
                .TrimStart('\\');

            if (string.IsNullOrWhiteSpace(cleanRelativePath))
            {
                MessageBox.Show("Lütfen aranan yolu girin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int maxDepth = (int)numMaxDepth.Value;
            _hoveredIconItemIndex = -1;
            lvResults.Items.Clear();
            btnSearch.Enabled = false;
            btnCancel.Enabled = true;
            lblStatus.Text = "Diskler ve ağ kaynakları çözümleniyor, taranıyor...";

            _cts = new CancellationTokenSource();
            var sw = Stopwatch.StartNew();
            var foundSet = new ConcurrentDictionary<string, byte>(StringComparer.OrdinalIgnoreCase);

            var progress = new Progress<SearchResultItem>(result =>
            {
                if (foundSet.TryAdd(result.FoundPath, 0))
                {
                    var item = new ListViewItem(result.Source.SourceType);
                    item.SubItems.Add(result.Source.ComputerName);
                    item.SubItems.Add(result.Source.ShareOrDriveInfo);
                    item.SubItems.Add(result.FoundPath);
                    item.Tag = result.FoundPath;
                    lvResults.Items.Add(item);
                }
            });

            try
            {
                string[] extraLines = txtUncPaths.Lines
                    .Select(l => l.Trim())
                    .Where(l => !string.IsNullOrWhiteSpace(l))
                    .ToArray();

                var sources = await Task.Run(() => BuildSearchSources(extraLines), _cts.Token);

                var parallelOptions = new ParallelOptions
                {
                    MaxDegreeOfParallelism = Math.Max(4, sources.Count),
                    CancellationToken = _cts.Token
                };

                await Parallel.ForEachAsync(sources, parallelOptions, async (source, ct) =>
                {
                    await Task.Run(() => ProbeDirectory(source, source.RootPath, cleanRelativePath, 0, maxDepth, progress, ct), ct);
                });

                sw.Stop();
                lblStatus.Text = $"Tamamlandı ({sw.Elapsed.TotalSeconds:F2} sn) - {sources.Count} kaynak tarandı, {lvResults.Items.Count} sonuç bulundu.";
            }
            catch (OperationCanceledException)
            {
                lblStatus.Text = $"İptal edildi. Şu ana kadar {lvResults.Items.Count} sonuç bulundu.";
            }
            finally
            {
                btnSearch.Enabled = true;
                btnCancel.Enabled = false;
                _cts?.Dispose();
            }
        }

        private static List<SearchSource> BuildSearchSources(string[] extraUncLines)
        {
            var sources = new List<SearchSource>();
            var seenRoots = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string localMachine = $"{Environment.MachineName} (Bu Bilgisayar)";

            foreach (var drive in DriveInfo.GetDrives())
            {
                try
                {
                    if (drive.DriveType == DriveType.Fixed && drive.IsReady)
                    {
                        string root = drive.RootDirectory.FullName;
                        if (seenRoots.Add(root))
                        {
                            string label = string.IsNullOrWhiteSpace(drive.VolumeLabel) ? "Yerel Disk" : drive.VolumeLabel;
                            sources.Add(new SearchSource(
                                RootPath: root,
                                SourceType: "Yerel Disk",
                                ComputerName: localMachine,
                                ShareOrDriveInfo: $"{root.TrimEnd('\\')} ({label})"));
                        }
                    }
                    else if (drive.DriveType == DriveType.Network)
                    {
                        string root = drive.RootDirectory.FullName;
                        string driveLetter = root.TrimEnd('\\');
                        string? uncPath = TryGetUncPath(driveLetter);

                        if (!drive.IsReady && string.IsNullOrEmpty(uncPath))
                            continue;

                        if (seenRoots.Add(root))
                        {
                            if (!string.IsNullOrEmpty(uncPath))
                            {
                                string host = ExtractUncHost(uncPath);
                                string hostDisplay = ResolveHostDisplay(host);
                                sources.Add(new SearchSource(
                                    RootPath: root,
                                    SourceType: $"Ağ Sürücüsü ({driveLetter})",
                                    ComputerName: hostDisplay,
                                    ShareOrDriveInfo: $"{driveLetter} -> {uncPath}"));
                            }
                            else
                            {
                                string label = drive.IsReady && !string.IsNullOrWhiteSpace(drive.VolumeLabel)
                                    ? drive.VolumeLabel
                                    : "Ağ Paylaşımı";
                                sources.Add(new SearchSource(
                                    RootPath: root,
                                    SourceType: $"Ağ Sürücüsü ({driveLetter})",
                                    ComputerName: "Ağ Sunucusu",
                                    ShareOrDriveInfo: $"{driveLetter} ({label})"));
                            }
                        }
                    }
                }
                catch
                {
                    // Bağlantısı kopmuş sürücüleri atla
                }
            }

            foreach (string rawPath in extraUncLines)
            {
                if (!seenRoots.Add(rawPath))
                    continue;

                if (rawPath.StartsWith(@"\\", StringComparison.OrdinalIgnoreCase))
                {
                    string host = ExtractUncHost(rawPath);
                    string hostDisplay = ResolveHostDisplay(host);
                    sources.Add(new SearchSource(
                        RootPath: rawPath,
                        SourceType: "Ağ Paylaşımı (UNC)",
                        ComputerName: hostDisplay,
                        ShareOrDriveInfo: rawPath));
                }
                else
                {
                    sources.Add(new SearchSource(
                        RootPath: rawPath,
                        SourceType: "Özel Klasör Yolu",
                        ComputerName: localMachine,
                        ShareOrDriveInfo: rawPath));
                }
            }

            return sources;
        }

        private static string? TryGetUncPath(string driveLetter)
        {
            try
            {
                int length = 512;
                var sb = new StringBuilder(length);
                int result = WNetGetConnection(driveLetter, sb, ref length);
                if (result == 0)
                    return sb.ToString();
            }
            catch
            {
            }
            return null;
        }

        private static string ExtractUncHost(string uncPath)
        {
            string trimmed = uncPath.TrimStart('\\');
            int slashIndex = trimmed.IndexOf('\\');
            return slashIndex > 0 ? trimmed.Substring(0, slashIndex) : trimmed;
        }

        private static string ResolveHostDisplay(string host)
        {
            if (string.IsNullOrWhiteSpace(host))
                return "Bilinmeyen Sunucu";

            return HostDisplayCache.GetOrAdd(host, h =>
            {
                try
                {
                    var entry = Dns.GetHostEntry(h);
                    string resolvedName = entry.HostName;
                    int dotIndex = resolvedName.IndexOf('.');
                    string shortName = dotIndex > 0 ? resolvedName.Substring(0, dotIndex) : resolvedName;

                    if (IPAddress.TryParse(h, out _))
                    {
                        if (!string.Equals(shortName, h, StringComparison.OrdinalIgnoreCase))
                            return $"{shortName} ({h})";
                        return h;
                    }
                    else
                    {
                        var ipv4 = entry.AddressList.FirstOrDefault(a => a.AddressFamily == System.Net.Sockets.AddressFamily.InterNetwork);
                        if (ipv4 != null)
                            return $"{h} ({ipv4})";
                        return h;
                    }
                }
                catch
                {
                    return h;
                }
            });
        }

        private static void ProbeDirectory(
            SearchSource source,
            string currentDir,
            string relativeTarget,
            int currentDepth,
            int maxDepth,
            IProgress<SearchResultItem> progress,
            CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();

            try
            {
                string candidate = Path.Combine(currentDir, relativeTarget);
                if (Directory.Exists(candidate) || File.Exists(candidate))
                {
                    progress.Report(new SearchResultItem(source, candidate));
                    return;
                }
            }
            catch
            {
                return;
            }

            if (currentDepth >= maxDepth)
                return;

            try
            {
                var options = new EnumerationOptions
                {
                    IgnoreInaccessible = true,
                    RecurseSubdirectories = false,
                    AttributesToSkip = FileAttributes.ReparsePoint | FileAttributes.System
                };

                foreach (var subDir in Directory.EnumerateDirectories(currentDir, "*", options))
                {
                    ct.ThrowIfCancellationRequested();

                    string folderName = Path.GetFileName(subDir);
                    if (SkipFolders.Contains(folderName))
                        continue;

                    ProbeDirectory(source, subDir, relativeTarget, currentDepth + 1, maxDepth, progress, ct);
                }
            }
            catch
            {
                // Erişilemeyen veya ağ bağlantısı kopan klasörü atla
            }
        }

        private static Bitmap CreateFolderIconBitmap()
        {
            try
            {
                var info = new SHSTOCKICONINFO { cbSize = (uint)Marshal.SizeOf<SHSTOCKICONINFO>() };
                int hr = SHGetStockIconInfo(SIID_FOLDER, SHGSI_ICON | SHGSI_SMALLICON, ref info);
                if (hr == 0 && info.hIcon != IntPtr.Zero)
                {
                    try
                    {
                        using var icon = Icon.FromHandle(info.hIcon);
                        return icon.ToBitmap();
                    }
                    finally
                    {
                        DestroyIcon(info.hIcon);
                    }
                }
            }
            catch
            {
            }

            var bmp = new Bitmap(16, 16);
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                using var tabBrush = new SolidBrush(Color.FromArgb(232, 178, 48));
                using var bodyBrush = new SolidBrush(Color.FromArgb(255, 209, 84));
                using var borderPen = new Pen(Color.FromArgb(196, 142, 24));
                g.FillRectangle(tabBrush, 1, 2, 6, 3);
                g.FillRectangle(bodyBrush, 1, 4, 14, 10);
                g.DrawRectangle(borderPen, 1, 4, 13, 9);
            }
            return bmp;
        }

        private void LvResults_Resize(object? sender, EventArgs e)
        {
            if (lvResults.Columns.Count <= PathColumnIndex)
                return;

            int otherColumnsWidth = lvResults.Columns[0].Width
                                  + lvResults.Columns[1].Width
                                  + lvResults.Columns[2].Width;
            int targetWidth = Math.Max(350, lvResults.ClientSize.Width - otherColumnsWidth - 4);
            if (lvResults.Columns[PathColumnIndex].Width != targetWidth)
            {
                lvResults.Columns[PathColumnIndex].Width = targetWidth;
            }
        }

        private Rectangle GetFolderIconBounds(Rectangle subItemBounds, string pathText)
        {
            int textLeft = subItemBounds.Left + 6;
            int maxRight = subItemBounds.Right - IconButtonWidth - 6;
            if (maxRight < textLeft)
                maxRight = textLeft;

            Size measured = TextRenderer.MeasureText(
                pathText,
                lvResults.Font,
                new Size(int.MaxValue, subItemBounds.Height),
                TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);

            int btnX = Math.Min(textLeft + measured.Width + 8, maxRight);
            int btnY = subItemBounds.Top + (subItemBounds.Height - IconButtonHeight) / 2;
            return new Rectangle(btnX, btnY, IconButtonWidth, IconButtonHeight);
        }

        private bool IsPointOnFolderIcon(Point clientPoint, out ListViewItem? matchedItem)
        {
            matchedItem = null;
            ListViewHitTestInfo hit = lvResults.HitTest(clientPoint);
            if (hit.Item == null || hit.SubItem == null)
                return false;

            int colIndex = hit.Item.SubItems.IndexOf(hit.SubItem);
            if (colIndex != PathColumnIndex)
                return false;

            Rectangle iconRect = GetFolderIconBounds(hit.SubItem.Bounds, hit.SubItem.Text);
            iconRect.Inflate(2, 2);
            if (iconRect.Contains(clientPoint))
            {
                matchedItem = hit.Item;
                return true;
            }

            return false;
        }

        private void InvalidatePathSubItem(int itemIndex)
        {
            if (itemIndex >= 0 && itemIndex < lvResults.Items.Count)
            {
                var item = lvResults.Items[itemIndex];
                if (PathColumnIndex < item.SubItems.Count)
                {
                    lvResults.Invalidate(item.SubItems[PathColumnIndex].Bounds);
                }
            }
        }

        private void LvResults_DrawSubItem(object? sender, DrawListViewSubItemEventArgs e)
        {
            if (e.Item == null || e.SubItem == null)
                return;

            int cellWidth = e.ColumnIndex == 0
                ? Math.Min(e.Bounds.Width, lvResults.Columns[0].Width)
                : e.Bounds.Width;
            var cellBounds = new Rectangle(e.Bounds.X, e.Bounds.Y, cellWidth, e.Bounds.Height);

            bool isSelected = e.Item.Selected;
            Color backColor = isSelected
                ? (lvResults.Focused ? SystemColors.Highlight : SystemColors.Control)
                : lvResults.BackColor;
            Color foreColor = isSelected
                ? (lvResults.Focused ? SystemColors.HighlightText : SystemColors.ControlText)
                : lvResults.ForeColor;

            using (var bgBrush = new SolidBrush(backColor))
            {
                e.Graphics.FillRectangle(bgBrush, cellBounds);
            }

            if (e.ColumnIndex != PathColumnIndex)
            {
                var textRect = new Rectangle(
                    cellBounds.X + 6,
                    cellBounds.Y,
                    Math.Max(0, cellBounds.Width - 10),
                    cellBounds.Height);

                if (textRect.Width > 0)
                {
                    TextRenderer.DrawText(
                        e.Graphics,
                        e.SubItem.Text,
                        lvResults.Font,
                        textRect,
                        foreColor,
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
                }
                return;
            }

            string pathText = e.SubItem.Text;
            Rectangle iconBtnRect = GetFolderIconBounds(cellBounds, pathText);
            int availableTextWidth = Math.Max(0, iconBtnRect.Left - (cellBounds.Left + 6) - 6);
            var pathTextRect = new Rectangle(cellBounds.Left + 6, cellBounds.Top, availableTextWidth, cellBounds.Height);

            if (availableTextWidth > 0)
            {
                TextRenderer.DrawText(
                    e.Graphics,
                    pathText,
                    lvResults.Font,
                    pathTextRect,
                    foreColor,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);
            }

            if (iconBtnRect.Right <= cellBounds.Right)
            {
                bool isHovered = e.ItemIndex == _hoveredIconItemIndex;
                Color btnBack;
                Color btnBorder;

                if (isSelected && lvResults.Focused)
                {
                    btnBack = isHovered
                        ? Color.FromArgb(95, 255, 255, 255)
                        : Color.FromArgb(45, 255, 255, 255);
                    btnBorder = isHovered
                        ? Color.White
                        : Color.FromArgb(140, 255, 255, 255);
                }
                else
                {
                    btnBack = isHovered
                        ? Color.FromArgb(214, 235, 255)
                        : Color.FromArgb(245, 247, 250);
                    btnBorder = isHovered
                        ? Color.FromArgb(0, 120, 215)
                        : Color.FromArgb(205, 212, 222);
                }

                using (var btnBrush = new SolidBrush(btnBack))
                using (var borderPen = new Pen(btnBorder))
                {
                    e.Graphics.FillRectangle(btnBrush, iconBtnRect);
                    e.Graphics.DrawRectangle(borderPen, iconBtnRect.X, iconBtnRect.Y, iconBtnRect.Width - 1, iconBtnRect.Height - 1);
                }

                int iconX = iconBtnRect.X + (iconBtnRect.Width - 16) / 2;
                int iconY = iconBtnRect.Y + (iconBtnRect.Height - 16) / 2;
                e.Graphics.DrawImage(_folderIconBitmap, new Rectangle(iconX, iconY, 16, 16));
            }
        }

        private void LvResults_MouseMove(object? sender, MouseEventArgs e)
        {
            bool onIcon = IsPointOnFolderIcon(e.Location, out ListViewItem? item);
            int newHoveredIndex = onIcon && item != null ? item.Index : -1;

            lvResults.Cursor = onIcon ? Cursors.Hand : Cursors.Default;

            if (newHoveredIndex != _hoveredIconItemIndex)
            {
                int oldHoveredIndex = _hoveredIconItemIndex;
                _hoveredIconItemIndex = newHoveredIndex;

                InvalidatePathSubItem(oldHoveredIndex);
                InvalidatePathSubItem(newHoveredIndex);

                ttResults.SetToolTip(lvResults, onIcon ? "Klasöre git" : null);
            }
        }

        private void LvResults_MouseLeave(object? sender, EventArgs e)
        {
            lvResults.Cursor = Cursors.Default;
            if (_hoveredIconItemIndex != -1)
            {
                int oldHoveredIndex = _hoveredIconItemIndex;
                _hoveredIconItemIndex = -1;
                InvalidatePathSubItem(oldHoveredIndex);
                ttResults.SetToolTip(lvResults, null);
            }
        }

        private void LvResults_MouseClick(object? sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left && IsPointOnFolderIcon(e.Location, out ListViewItem? clickedItem))
            {
                OpenItemLocation(clickedItem);
            }
        }

        private void LvResults_DoubleClick(object? sender, EventArgs e)
        {
            Point clientPt = lvResults.PointToClient(Cursor.Position);
            if (IsPointOnFolderIcon(clientPt, out _))
                return;

            OpenItemLocation();
        }

        private void LvResults_KeyDown(object? sender, KeyEventArgs e)
        {
            if (e.Control && e.KeyCode == Keys.C)
            {
                CopySelectedRows();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        }

        private void CopySelectedColumn(int columnIndex, string columnTitle, ListViewItem? fallbackItem = null)
        {
            var items = lvResults.SelectedItems.Cast<ListViewItem>().ToList();
            if (items.Count == 0 && fallbackItem != null)
                items.Add(fallbackItem);

            if (items.Count == 0)
                return;

            var values = items
                .Where(i => columnIndex >= 0 && columnIndex < i.SubItems.Count)
                .Select(i => i.SubItems[columnIndex].Text)
                .Where(t => !string.IsNullOrEmpty(t));

            string joined = string.Join(Environment.NewLine, values);
            CopyToClipboard(joined, columnTitle);
        }

        private void CopySelectedRows(ListViewItem? fallbackItem = null)
        {
            var items = lvResults.SelectedItems.Cast<ListViewItem>().ToList();
            if (items.Count == 0 && fallbackItem != null)
                items.Add(fallbackItem);

            if (items.Count == 0)
                return;

            var lines = items.Select(i =>
                string.Join("\t", i.SubItems.Cast<ListViewItem.ListViewSubItem>().Select(s => s.Text)));

            string joined = string.Join(Environment.NewLine, lines);
            CopyToClipboard(joined, "Tüm Satır");
        }

        private void CopyToClipboard(string? text, string fieldLabel)
        {
            if (string.IsNullOrEmpty(text))
                return;

            try
            {
                Clipboard.SetDataObject(text, true, 5, 50);
                string[] lines = text.Split(Environment.NewLine);
                string preview = lines.Length > 1
                    ? $"{lines.Length} satır"
                    : (text.Length > 70 ? text.Substring(0, 67) + "..." : text);
                lblStatus.Text = $"Panoya kopyalandı ({fieldLabel}): {preview}";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Panoya kopyalanamadı: {ex.Message}", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OpenItemLocation(ListViewItem? specificItem = null)
        {
            ListViewItem? targetItem = specificItem
                ?? (lvResults.SelectedItems.Count > 0 ? lvResults.SelectedItems[0] : null);

            if (targetItem?.Tag is string path)
            {
                if (Directory.Exists(path))
                {
                    Process.Start(new ProcessStartInfo("explorer.exe", $"\"{path}\"") { UseShellExecute = true });
                }
                else if (File.Exists(path))
                {
                    Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{path}\"") { UseShellExecute = true });
                }
                else
                {
                    MessageBox.Show("Seçilen klasör veya dosya artık erişilebilir değil.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }
    }
}
