using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;

namespace _801CountdownApp1
{
    // 背景图加载统一走这里：文件超过 20MB、尺寸超过 4096 像素或 1200 万像素时，
    // 静态图先解码再缩小，动图直接拒绝，避免超大图把内存撑爆
    internal static class BackgroundImageLoader
    {
        public const long MaxFileBytes = 20L * 1024 * 1024;
        public const int MaxSide = 4096;
        public const long MaxPixels = 12L * 1000 * 1000;
        // 超过这个硬上限不再尝试解码：GDI+ 分配像素失败时只会抛「一般性错误」，先拦下给明确提示
        private const int HardMaxSide = 12000;
        private const long HardMaxPixels = 60L * 1000 * 1000;

        public static bool TryLoad(string path, out Image image, out MemoryStream stream, out string error)
        {
            image = null;
            stream = null;
            error = null;

            long length;
            try { length = new FileInfo(path).Length; }
            catch (Exception ex)
            {
                error = "无法读取图片：" + ex.Message;
                return false;
            }
            if (length > MaxFileBytes)
            {
                error = $"图片文件 {length / 1024 / 1024.0:0.#}MB，超过 {MaxFileBytes / 1024 / 1024}MB 限制，请压缩后重试。";
                return false;
            }

            // 从文件头读标称尺寸，超大图在解码前就拦下：GDI+ 解码这种图只会抛「一般性错误」
            bool isGif = LooksLikeGif(path);
            Size declared;
            bool hasDeclared = TryReadSize(path, out declared);
            if (hasDeclared && (declared.Width > HardMaxSide || declared.Height > HardMaxSide
                || (long)declared.Width * declared.Height > HardMaxPixels))
            {
                error = $"图片尺寸 {declared.Width}×{declared.Height} 过大，超出可加载范围。\n请先缩小到 {HardMaxSide} 像素、{HardMaxPixels / 10000} 万像素以内再导入。";
                return false;
            }
            // GIF 不做缩小（会丢动画帧），超过平铺上限直接拒绝
            if (isGif && hasDeclared && ExceedsLimit(declared))
            {
                error = $"GIF 尺寸 {declared.Width}×{declared.Height} 超过 {MaxSide} 像素或 {MaxPixels / 10000} 万像素限制，请裁剪后重试。";
                return false;
            }

            MemoryStream ms = null;
            Image loaded = null;
            try
            {
                byte[] bytes = File.ReadAllBytes(path);
                ms = new MemoryStream(bytes, false);
                loaded = Image.FromStream(ms);

                // GDI+ 对部分 PNG 查询帧数会抛「一般性错误」，查不到就按静态图处理
                int frameCount = 1;
                try { frameCount = loaded.GetFrameCount(FrameDimension.Time); }
                catch { frameCount = 1; }
                bool animated = frameCount > 1;
                if (ExceedsLimit(loaded.Size))
                {
                    if (animated)
                    {
                        error = $"GIF 尺寸 {loaded.Width}×{loaded.Height} 超过 {MaxSide} 像素或 {MaxPixels / 10000} 万像素限制，请裁剪后重试。";
                        loaded.Dispose();
                        ms.Dispose();
                        return false;
                    }
                    int width, height;
                    FitSize(loaded.Width, loaded.Height, out width, out height);
                    image = Scale(loaded, width, height);
                    loaded.Dispose();
                    ms.Dispose();
                }
                else
                {
                    image = loaded;
                    stream = ms;
                }
                return true;
            }
            catch (OutOfMemoryException)
            {
                error = "图片过大，内存不足，无法加载。请换一张更小或压缩后的图片。";
            }
            catch (Exception ex)
            {
                string sizeText = hasDeclared ? $"（{declared.Width}×{declared.Height}）" : "";
                error = $"无法加载图片{sizeText}，识别为 {DetectFormatLabel(path)}：{ex.Message}\n"
                    + "只支持 PNG / JPG / BMP / GIF；如果是 WebP、HEIC 等格式或文件已损坏，请转换后重试。";
            }

            loaded?.Dispose();
            ms?.Dispose();
            image = null;
            stream = null;
            return false;
        }

        private static bool ExceedsLimit(Size size)
        {
            return size.Width > MaxSide || size.Height > MaxSide
                || (long)size.Width * size.Height > MaxPixels;
        }

        private static void FitSize(int width, int height, out int fitWidth, out int fitHeight)
        {
            double scale = 1.0;
            if (width > MaxSide) scale = Math.Min(scale, MaxSide / (double)width);
            if (height > MaxSide) scale = Math.Min(scale, MaxSide / (double)height);
            long pixels = (long)width * height;
            if (pixels > MaxPixels) scale = Math.Min(scale, Math.Sqrt(MaxPixels / (double)pixels));
            fitWidth = Math.Max(1, (int)Math.Round(width * scale));
            fitHeight = Math.Max(1, (int)Math.Round(height * scale));
        }

        private static Image Scale(Image source, int width, int height)
        {
            var bitmap = new Bitmap(width, height, PixelFormat.Format32bppPArgb);
            bitmap.SetResolution(96f, 96f);
            using (var g = Graphics.FromImage(bitmap))
            {
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.SmoothingMode = SmoothingMode.HighQuality;
                g.DrawImage(source, new Rectangle(0, 0, width, height));
            }
            return bitmap;
        }

        // 按文件头识别真实格式，便于把「格式不支持」和「图片过大」区分开
        private static string DetectFormatLabel(string path)
        {
            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    var head = new byte[16];
                    int read = fs.Read(head, 0, head.Length);
                    if (read >= 8 && head[0] == 0x89 && head[1] == 'P' && head[2] == 'N' && head[3] == 'G')
                        return "PNG";
                    if (read >= 3 && head[0] == 0xFF && head[1] == 0xD8 && head[2] == 0xFF)
                        return "JPG";
                    if (read >= 3 && head[0] == 'G' && head[1] == 'I' && head[2] == 'F')
                        return "GIF";
                    if (read >= 2 && head[0] == 'B' && head[1] == 'M')
                        return "BMP";
                    if (read >= 12 && head[0] == 'R' && head[1] == 'I' && head[2] == 'F' && head[3] == 'F'
                        && head[8] == 'W' && head[9] == 'E' && head[10] == 'B' && head[11] == 'P')
                        return "WebP";
                    if (read >= 12 && head[4] == 'f' && head[5] == 't' && head[6] == 'y' && head[7] == 'p')
                        return "HEIC/AVIF";
                    if (read >= 4 && head[0] == 'I' && head[1] == 'I' && head[2] == 0x2A && head[3] == 0)
                        return "TIFF";
                    return "未知格式";
                }
            }
            catch { return "无法读取"; }
        }

        private static bool LooksLikeGif(string path)
        {
            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    int b0 = fs.ReadByte(), b1 = fs.ReadByte(), b2 = fs.ReadByte();
                    return b0 == 'G' && b1 == 'I' && b2 == 'F';
                }
            }
            catch { return false; }
        }

        // 只读文件头取尺寸，不解码像素
        private static bool TryReadSize(string path, out Size size)
        {
            size = Size.Empty;
            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    var buffer = new byte[256 * 1024];
                    int read = fs.Read(buffer, 0, buffer.Length);
                    if (read < 26) return false;
                    if (buffer[0] == 'G' && buffer[1] == 'I' && buffer[2] == 'F')
                    {
                        size = new Size(buffer[6] | (buffer[7] << 8), buffer[8] | (buffer[9] << 8));
                        return true;
                    }
                    if (buffer[0] == 0x89 && buffer[1] == 'P' && buffer[2] == 'N' && buffer[3] == 'G')
                    {
                        size = new Size(BigEndian32(buffer, 16), BigEndian32(buffer, 20));
                        return true;
                    }
                    if (buffer[0] == 'B' && buffer[1] == 'M')
                    {
                        size = new Size(
                            Math.Abs(BitConverter.ToInt32(buffer, 18)),
                            Math.Abs(BitConverter.ToInt32(buffer, 22)));
                        return true;
                    }
                    if (buffer[0] == 0xFF && buffer[1] == 0xD8)
                        return TryReadJpegSize(buffer, read, out size);
                }
            }
            catch { }
            return false;
        }

        private static int BigEndian32(byte[] data, int offset)
        {
            return (data[offset] << 24) | (data[offset + 1] << 16) | (data[offset + 2] << 8) | data[offset + 3];
        }

        private static bool TryReadJpegSize(byte[] data, int length, out Size size)
        {
            size = Size.Empty;
            int i = 2;
            while (i + 9 <= length)
            {
                if (data[i] != 0xFF) { i++; continue; }
                byte marker = data[i + 1];
                if (marker == 0xD8 || marker == 0x01 || (marker >= 0xD0 && marker <= 0xD7))
                {
                    i += 2;
                    continue;
                }
                int segmentLength = (data[i + 2] << 8) | data[i + 3];
                if (segmentLength < 2) return false;
                bool isFrameHeader = marker >= 0xC0 && marker <= 0xCF
                    && marker != 0xC4 && marker != 0xC8 && marker != 0xCC;
                if (isFrameHeader)
                {
                    int height = (data[i + 5] << 8) | data[i + 6];
                    int width = (data[i + 7] << 8) | data[i + 8];
                    size = new Size(width, height);
                    return true;
                }
                i += 2 + segmentLength;
            }
            return false;
        }
    }
}
