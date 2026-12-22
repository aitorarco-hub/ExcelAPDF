using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace ExcelAPdf
{
    /// <summary>
    /// La impresora PDF de Windows recomprime las imágenes en JPEG con mucha pérdida.
    /// Esta clase las sustituye por los píxeles originales del libro, sin pérdida.
    /// </summary>
    public static class LosslessImages
    {
        const int Block = 16;
        // Diferencia máxima (0-255) entre la media de un bloque original y la del JPEG.
        // El JPEG apenas altera la luminosidad media, pero degrada más el color.
        const double MaxLumaDifference = 8;
        const double MaxColorDifference = 40;

        static readonly Encoding Latin1 = Encoding.GetEncoding(28591);
        static readonly Regex JpegObject = new Regex(
            @"(?<=[\r\n])(\d+) 0 obj\s*<<([^<>]*/DCTDecode[^<>]*)>>\s*stream\r?\n");

        sealed class Pixels
        {
            public int Width, Height;
            public byte[] Rgb;
        }

        public static bool HasJpeg(string pdf)
        {
            return JpegObject.IsMatch(Latin1.GetString(File.ReadAllBytes(pdf)));
        }

        /// <summary>Devuelve cuántas imágenes JPEG no se han podido sustituir.</summary>
        public static int Restore(string pdf, string xlsx)
        {
            byte[] raw = File.ReadAllBytes(pdf);
            string text = Latin1.GetString(raw);
            MatchCollection jpegs = JpegObject.Matches(text);
            if (jpegs.Count == 0) return 0;

            // Actualización incremental: los objetos nuevos se añaden al final.
            Match trailer = Regex.Match(text, @"trailer\s*<<([^<>]*)>>\s*startxref\s+(\d+)\s+%%EOF\s*$");
            if (!trailer.Success) return jpegs.Count;

            List<Pixels> originals = LoadOriginals(xlsx);
            SortedDictionary<int, long> offsets = new SortedDictionary<int, long>();
            int pending = 0;

            using (MemoryStream extra = new MemoryStream())
            {
                Write(extra, "\n");
                foreach (Match m in jpegs)
                {
                    string dict = m.Groups[2].Value;
                    int length = int.Parse(Regex.Match(dict, @"/Length (\d+)").Groups[1].Value);
                    byte[] rgb = FindOriginal(raw, m.Index + m.Length, length, originals);
                    if (rgb == null) { pending++; continue; }

                    int width = int.Parse(Regex.Match(dict, @"/Width (\d+)").Groups[1].Value);
                    byte[] data = Compress(rgb, width);
                    dict = Regex.Replace(dict, @"/Filter\s*/DCTDecode",
                        "/Filter /FlateDecode\n/DecodeParms << /Predictor 15 /Colors 3 /BitsPerComponent 8 /Columns " + width + " >>");
                    dict = Regex.Replace(dict, @"/ColorSpace\s*/\w+", "/ColorSpace /DeviceRGB");
                    dict = Regex.Replace(dict, @"/Length \d+", "/Length " + data.Length);

                    int id = int.Parse(m.Groups[1].Value);
                    offsets[id] = raw.Length + extra.Position;
                    Write(extra, id + " 0 obj\n<<" + dict + ">>\nstream\n");
                    extra.Write(data, 0, data.Length);
                    Write(extra, "\nendstream\nendobj\n");
                }
                if (offsets.Count == 0) return pending;

                long xref = raw.Length + extra.Position;
                Write(extra, "xref\n");
                foreach (KeyValuePair<int, long> o in offsets)
                    Write(extra, o.Key + " 1\n" + o.Value.ToString("D10") + " 00000 n\r\n");
                Write(extra, "trailer\n<<" + trailer.Groups[1].Value + "/Prev " + trailer.Groups[2].Value +
                    "\n>>\nstartxref\n" + xref + "\n%%EOF\n");

                using (FileStream f = new FileStream(pdf, FileMode.Append, FileAccess.Write))
                    extra.WriteTo(f);
            }
            return pending;
        }

        static void Write(Stream s, string text)
        {
            byte[] b = Latin1.GetBytes(text);
            s.Write(b, 0, b.Length);
        }

        static List<Pixels> LoadOriginals(string xlsx)
        {
            List<Pixels> result = new List<Pixels>();
            using (FileStream f = new FileStream(xlsx, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (ZipArchive zip = new ZipArchive(f, ZipArchiveMode.Read))
            {
                foreach (ZipArchiveEntry e in zip.Entries)
                {
                    if (!Regex.IsMatch(e.FullName, @"^xl/media/.*\.(png|jpe?g|bmp|gif|tiff?)$", RegexOptions.IgnoreCase))
                        continue;
                    using (MemoryStream copy = new MemoryStream())
                    {
                        using (Stream s = e.Open()) s.CopyTo(copy);
                        copy.Position = 0;
                        try { result.Add(Decode(copy)); }
                        catch (ArgumentException) { }   // imagen que Windows no sabe leer: se queda en JPEG
                    }
                }
            }
            return result;
        }

        static Pixels Decode(Stream stream)
        {
            using (Bitmap bmp = new Bitmap(stream))
            {
                int w = bmp.Width, h = bmp.Height;
                BitmapData d = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                byte[] rgb = new byte[w * h * 3];
                try
                {
                    byte[] row = new byte[w * 4];
                    int o = 0;
                    for (int y = 0; y < h; y++)
                    {
                        Marshal.Copy(IntPtr.Add(d.Scan0, y * d.Stride), row, 0, row.Length);
                        for (int i = 0; i < row.Length; i += 4)
                        {
                            int a = row[i + 3];   // lo transparente, sobre blanco
                            for (int c = 2; c >= 0; c--)
                                rgb[o++] = (byte)((row[i + c] * a + 255 * (255 - a) + 127) / 255);
                        }
                    }
                }
                finally { bmp.UnlockBits(d); }
                return new Pixels { Width = w, Height = h, Rgb = rgb };
            }
        }

        static byte[] FindOriginal(byte[] pdf, int start, int length, List<Pixels> originals)
        {
            Pixels jpeg;
            try
            {
                using (MemoryStream s = new MemoryStream(pdf, start, length)) jpeg = Decode(s);
            }
            catch (ArgumentException) { return null; }

            Pixels best = null;
            int bestTop = 0, bestLeft = 0;
            double bestScore = double.MaxValue;
            foreach (Pixels o in originals)
            {
                if (o.Width < jpeg.Width || o.Height < jpeg.Height) continue;
                foreach (int top in Starts(o.Height, jpeg.Height))
                    foreach (int left in Starts(o.Width, jpeg.Width))
                    {
                        double score = Difference(jpeg, o, left, top);
                        if (score >= bestScore) continue;
                        bestScore = score;
                        best = o;
                        bestTop = top;
                        bestLeft = left;
                    }
            }
            if (best == null) return null;

            byte[] rgb = new byte[jpeg.Rgb.Length];
            int stride = jpeg.Width * 3;
            for (int y = 0; y < jpeg.Height; y++)
                Buffer.BlockCopy(best.Rgb, ((bestTop + y) * best.Width + bestLeft) * 3, rgb, y * stride, stride);
            return rgb;
        }

        // Las imágenes grandes se imprimen en franjas de igual tamaño, y las que cruzan
        // un salto de página, recortadas por un lado: se prueba desde ambos extremos.
        static IEnumerable<int> Starts(int full, int part)
        {
            HashSet<int> starts = new HashSet<int>();
            for (int s = 0; s + part <= full; s += part)
            {
                starts.Add(s);
                starts.Add(full - part - s);
            }
            return starts;
        }

        /// <summary>Diferencia media por píxel, o MaxValue si algún bloque no coincide.</summary>
        static double Difference(Pixels jpeg, Pixels original, int left, int top)
        {
            int stride = jpeg.Width * 3;
            long total = 0;
            for (int by = 0; by < jpeg.Height; by += Block)
            {
                int y2 = Math.Min(by + Block, jpeg.Height);
                for (int bx = 0; bx < jpeg.Width; bx += Block)
                {
                    int x2 = Math.Min(bx + Block, jpeg.Width);
                    int r = 0, g = 0, b = 0;
                    for (int y = by; y < y2; y++)
                    {
                        int i = y * stride + bx * 3, j = ((y + top) * original.Width + left + bx) * 3;
                        for (int x = bx; x < x2; x++, i += 3, j += 3)
                        {
                            int dr = jpeg.Rgb[i] - original.Rgb[j];
                            int dg = jpeg.Rgb[i + 1] - original.Rgb[j + 1];
                            int db = jpeg.Rgb[i + 2] - original.Rgb[j + 2];
                            r += dr; g += dg; b += db;
                            total += Math.Abs(dr) + Math.Abs(dg) + Math.Abs(db);
                        }
                    }
                    double n = (y2 - by) * (x2 - bx);
                    if (Math.Abs(0.299 * r + 0.587 * g + 0.114 * b) > MaxLumaDifference * n
                        || Math.Max(Math.Abs(r), Math.Max(Math.Abs(g), Math.Abs(b))) > MaxColorDifference * n)
                        return double.MaxValue;
                }
            }
            return (double)total / jpeg.Rgb.Length;
        }

        // Compresión zlib con los filtros por fila de PNG (sin pérdida).
        static byte[] Compress(byte[] rgb, int width)
        {
            int stride = width * 3, rows = rgb.Length / stride;
            byte[] filtered = new byte[rgb.Length + rows];
            byte[][] tries = { new byte[stride], new byte[stride], new byte[stride] };   // Sub, Up, Paeth
            int[] codes = { 1, 2, 4 };
            for (int y = 0; y < rows; y++)
            {
                long[] cost = new long[3];
                int p = y * stride;
                for (int i = 0; i < stride; i++)
                {
                    int v = rgb[p + i];
                    int a = i >= 3 ? rgb[p + i - 3] : 0;
                    int b = y > 0 ? rgb[p + i - stride] : 0;
                    int c = i >= 3 && y > 0 ? rgb[p + i - stride - 3] : 0;
                    int pa = Math.Abs(b - c), pb = Math.Abs(a - c), pc = Math.Abs(a + b - 2 * c);
                    int paeth = pa <= pb && pa <= pc ? a : (pb <= pc ? b : c);
                    tries[0][i] = (byte)(v - a);
                    tries[1][i] = (byte)(v - b);
                    tries[2][i] = (byte)(v - paeth);
                    for (int k = 0; k < 3; k++) cost[k] += Math.Abs((int)(sbyte)tries[k][i]);
                }
                int best = cost[0] <= cost[1] ? 0 : 1;
                if (cost[2] < cost[best]) best = 2;
                filtered[y * (stride + 1)] = (byte)codes[best];
                Buffer.BlockCopy(tries[best], 0, filtered, y * (stride + 1) + 1, stride);
            }

            uint s1 = 1, s2 = 0;
            foreach (byte v in filtered) { s1 = (s1 + v) % 65521; s2 = (s2 + s1) % 65521; }
            using (MemoryStream ms = new MemoryStream())
            {
                ms.WriteByte(0x78); ms.WriteByte(0xDA);
                using (DeflateStream z = new DeflateStream(ms, CompressionLevel.Optimal, true))
                    z.Write(filtered, 0, filtered.Length);
                ms.WriteByte((byte)(s2 >> 8)); ms.WriteByte((byte)s2);
                ms.WriteByte((byte)(s1 >> 8)); ms.WriteByte((byte)s1);
                return ms.ToArray();
            }
        }
    }
}
