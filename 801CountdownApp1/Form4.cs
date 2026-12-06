using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using Microsoft.Win32;

namespace _801CountdownApp1
{
    public partial class Form4 : Form
    {
        public event Action<CountdownStyleKind> StyleSelected;
        public event Action<BackgroundImageMode> ImageModeChanged;

        private CountdownStyleKind currentStyle;
        private BackgroundImageMode imageMode = BackgroundImageMode.Fit;
        private Color foreColor = Color.White;
        private Color backColor = Color.Black;
        private Image customImage;
        private System.IO.MemoryStream customImageStream;
        private ComboBox modeCombo;
        private Label resolutionLabel;
        private System.Windows.Forms.Timer resolutionTimer;

        public Form4()
        {
            InitializeComponent();
            LoadCurrentFromRegistry();
            LoadCustomImage();
            CreateFooterControls();
            this.FormClosed += (s, e) =>
            {
                resolutionTimer.Stop();
                resolutionTimer.Dispose();
                customImage?.Dispose();
                customImageStream?.Dispose();
            };
            for (int i = 0; i < stylePanels.Length; i++)
            {
                int idx = i;
                stylePanels[i].Paint += (s, e) => DrawPreview(e.Graphics, stylePanels[idx].ClientRectangle, CountdownStyles.All[idx]);
                stylePanels[i].Click += (s, e) => SelectStyle(CountdownStyles.All[idx]);
            }
        }

        // 样式格子下方：图片显示模式 + 倒计时窗口实时分辨率
        private void CreateFooterControls()
        {
            const int left = 15;
            const int top = 232;

            var modeCaption = new Label
            {
                Text = "图片显示：",
                AutoSize = true,
                Font = new Font("微软雅黑", 9F, FontStyle.Bold),
                Location = new Point(left, top + 4)
            };
            // 按标签实际宽度排下拉框，避免 DPI 缩放后文字把下拉框盖住
            int captionWidth = TextRenderer.MeasureText(modeCaption.Text, modeCaption.Font).Width;
            modeCombo = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("微软雅黑", 9F, FontStyle.Bold),
                Location = new Point(left + captionWidth + 10, top),
                Size = new Size(140, 28)
            };
            modeCombo.Items.AddRange(new object[] { "平铺", "居中", "适应", "填充", "拉伸" });
            modeCombo.SelectedIndex = (int)imageMode;
            modeCombo.SelectedIndexChanged += ModeCombo_SelectedIndexChanged;
            Controls.Add(modeCaption);
            Controls.Add(modeCombo);

            resolutionLabel = new Label
            {
                Text = "窗口分辨率：-",
                AutoSize = true,
                Font = new Font("微软雅黑", 9F),
                Location = new Point(left, top + 38)
            };
            Controls.Add(resolutionLabel);

            resolutionTimer = new System.Windows.Forms.Timer { Interval = 500 };
            resolutionTimer.Tick += ResolutionTimer_Tick;
            resolutionTimer.Start();
            ResolutionTimer_Tick(null, EventArgs.Empty);
        }

        private void ModeCombo_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (modeCombo.SelectedIndex < 0) return;
            imageMode = (BackgroundImageMode)modeCombo.SelectedIndex;
            var key = Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("CustomBgMode", modeCombo.SelectedIndex);
            key.Close();
            foreach (var panel in stylePanels) panel.Invalidate();
            ImageModeChanged?.Invoke(imageMode);
        }

        private void ResolutionTimer_Tick(object sender, EventArgs e)
        {
            Form1 main = null;
            foreach (Form form in Application.OpenForms)
            {
                if (form is Form1 f1) { main = f1; break; }
            }
            resolutionLabel.Text = main == null
                ? "窗口分辨率：-"
                : $"窗口分辨率：{main.GetDisplayWidth()} × {main.GetDisplayHeight()}";
        }

        private void LoadCurrentFromRegistry()
        {
            var key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1");
            if (key != null)
            {
                object fore = key.GetValue("ForeColor");
                object back = key.GetValue("BackColor");
                object style = key.GetValue("Style");
                object mode = key.GetValue("CustomBgMode");
                if (mode is int modeValue && modeValue >= 0 && modeValue < CountdownStyles.ImageModes.Length)
                    imageMode = (BackgroundImageMode)modeValue;
                if (fore != null) foreColor = Color.FromArgb((int)fore);
                if (back != null) backColor = Color.FromArgb((int)back);
                if (style != null)
                {
                    int value = (int)style;
                    if (value >= 0 && value < CountdownStyles.All.Length)
                        currentStyle = (CountdownStyleKind)value;
                }
                key.Close();
            }
        }

        private static string ReadCustomBgPath()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1"))
                return key?.GetValue("CustomBgPath") as string;
        }

        private void LoadCustomImage()
        {
            string path = ReadCustomBgPath();
            if (string.IsNullOrEmpty(path) || !System.IO.File.Exists(path)) return;
            Image image;
            System.IO.MemoryStream stream;
            string error;
            if (!BackgroundImageLoader.TryLoad(path, out image, out stream, out error))
                return;
            customImage?.Dispose();
            customImageStream?.Dispose();
            customImage = image;
            customImageStream = stream;
        }

        // 选图片样式时弹文件选择；已有图片时取消则沿用原图
        private bool EnsureCustomImage()
        {
            string existing = ReadCustomBgPath();
            using (var dialog = new System.Windows.Forms.OpenFileDialog())
            {
                dialog.Title = "选择背景图片";
                dialog.Filter = "图片文件|*.png;*.jpg;*.jpeg;*.bmp;*.gif|所有文件|*.*";
                try
                {
                    if (!string.IsNullOrEmpty(existing) && System.IO.File.Exists(existing))
                        dialog.InitialDirectory = System.IO.Path.GetDirectoryName(existing);
                }
                catch { }

                if (dialog.ShowDialog(this) == DialogResult.OK)
                {
                    Image image;
                    System.IO.MemoryStream stream;
                    string error;
                    if (!BackgroundImageLoader.TryLoad(dialog.FileName, out image, out stream, out error))
                    {
                        MessageBox.Show(this, error, "图片不可用", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    customImage?.Dispose();
                    customImageStream?.Dispose();
                    customImage = image;
                    customImageStream = stream;
                    var key = Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
                    key.SetValue("CustomBgPath", dialog.FileName);
                    key.Close();
                    return true;
                }
            }
            return !string.IsNullOrEmpty(existing) && System.IO.File.Exists(existing);
        }

        private void SelectStyle(CountdownStyleKind kind)
        {
            if (kind == CountdownStyleKind.CustomImage && !EnsureCustomImage())
                return;
            if (kind != CountdownStyleKind.CustomImage) ClearCustomImage();
            currentStyle = kind;
            var key = Registry.CurrentUser.CreateSubKey(@"SOFTWARE\\801CountdownApp1");
            key.SetValue("Style", (int)kind);
            key.Close();
            StyleSelected?.Invoke(kind);
            Close();
        }

        // 选了非图片样式：释放图片并清掉记录，下次选「图片」重新挑文件
        private void ClearCustomImage()
        {
            customImage?.Dispose();
            customImageStream?.Dispose();
            customImage = null;
            customImageStream = null;
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\\801CountdownApp1", true))
                    key?.DeleteValue("CustomBgPath", false);
            }
            catch { }
        }

        private void DrawPreview(Graphics g, Rectangle rect, CountdownStyleKind kind)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.White);

            var preview = new Rectangle(3, 3, rect.Width - 6, rect.Height - 26);
            if (kind == CountdownStyleKind.Transparent)
                DrawCheckerboard(g, preview);
            try
            {
                CountdownStyles.DrawBackground(g, preview, kind, foreColor, backColor, customImage, imageMode);
            }
            catch
            {
                using (var brush = new SolidBrush(backColor))
                    g.FillRectangle(brush, preview);
            }

            using (var titleFont = new Font("微软雅黑", 12f, FontStyle.Bold))
            using (var titleBrush = new SolidBrush(foreColor))
            using (var center = new StringFormat
            {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center
            })
            {
                g.DrawString("12:34", titleFont, titleBrush, preview, center);

                bool selected = kind == currentStyle;
                using (var nameFont = new Font("微软雅黑", 9f, selected ? FontStyle.Bold : FontStyle.Regular))
                using (var nameBrush = new SolidBrush(Color.FromArgb(45, 45, 45)))
                {
                    var nameRect = new RectangleF(0, rect.Height - 21, rect.Width, 20);
                    g.DrawString(CountdownStyles.GetName(kind), nameFont, nameBrush, nameRect, center);
                }
            }

            if (kind == currentStyle)
            {
                using (var pen = new Pen(Color.FromArgb(0, 120, 215), 2f))
                    g.DrawRectangle(pen, 1f, 1f, rect.Width - 2.5f, rect.Height - 2.5f);
            }
        }

        private static void DrawCheckerboard(Graphics g, Rectangle rect)
        {
            const int cell = 8;
            using (var light = new SolidBrush(Color.FromArgb(0xF7, 0xF7, 0xF7)))
            using (var dark = new SolidBrush(Color.FromArgb(0xE6, 0xE6, 0xE6)))
            {
                g.FillRectangle(light, rect);
                for (int y = 0; y * cell < rect.Height; y++)
                {
                    for (int x = 0; x * cell < rect.Width; x++)
                    {
                        if ((x + y) % 2 == 0) continue;
                        var cellRect = new Rectangle(
                            rect.X + x * cell, rect.Y + y * cell,
                            Math.Min(cell, rect.Right - (rect.X + x * cell)),
                            Math.Min(cell, rect.Bottom - (rect.Y + y * cell)));
                        g.FillRectangle(dark, cellRect);
                    }
                }
            }
        }
    }
}
