using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using Windows.Graphics.Imaging;
using Windows.Media.Ocr;
using Windows.Storage.Streams;

namespace SnapToCell
{
    internal static class Capture
    {
        internal static Bitmap Load(string file)
        {
            using (var raw = Image.FromFile(file)) {
                CheckSize(raw);
                return new Bitmap(raw);
            }
        }

        internal static void CheckSize(Image image)
        {
            if (image.Width < 12 || image.Height < 12 || (long)image.Width * image.Height > 24000000)
                throw new ArgumentException("请先把图片裁到表格区域。");
        }

        // Keep the screenshot in memory. No temporary file or background clipboard watcher.
        static SoftwareBitmap Prepare(Bitmap src)
        {
            CheckSize(src);
            double scale = Math.Min(2.0, 3200.0 / Math.Max(src.Width, src.Height));
            int w = Math.Max(1, (int)(src.Width * scale)), h = Math.Max(1, (int)(src.Height * scale));
            using (var img = new Bitmap(w+32, h+32, PixelFormat.Format32bppArgb)) {
                using (var g = Graphics.FromImage(img)) {
                    g.Clear(Color.White);
                    g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                    g.DrawImage(src,16,16,w,h);
                }
                var bits = img.LockBits(new Rectangle(0,0,img.Width,img.Height),ImageLockMode.ReadOnly,PixelFormat.Format32bppArgb);
                byte[] px = new byte[bits.Stride * img.Height];
                try { Marshal.Copy(bits.Scan0,px,0,px.Length); } finally { img.UnlockBits(bits); }
                // Suppress pale spreadsheet gridlines, preserving the darker glyphs.
                for (int i=0; i<px.Length; i+=4) {
                    int luma = (px[i]*11 + px[i+1]*59 + px[i+2]*30)/100;
                    px[i]=px[i+1]=px[i+2]=(byte)Math.Min(255, luma*255/185);
                }
                var sb = new SoftwareBitmap(BitmapPixelFormat.Bgra8,img.Width,img.Height,BitmapAlphaMode.Ignore);
                using (var writer = new DataWriter()) {
                    writer.WriteBytes(px);
                    sb.CopyFromBuffer(writer.DetachBuffer());
                }
                return sb;
            }
        }

        internal static async Task<string> Read(Bitmap image)
        {
            var languages=OcrEngine.AvailableRecognizerLanguages;
            var lang = languages.FirstOrDefault(l=>l.LanguageTag.StartsWith("zh-Hans",StringComparison.OrdinalIgnoreCase))
                    ?? languages.FirstOrDefault(l=>l.LanguageTag.StartsWith("en-",StringComparison.OrdinalIgnoreCase))
                    ?? languages.FirstOrDefault();
            if (lang==null) throw new InvalidOperationException("没有可用的 Windows OCR 语言包，可以手动输入表格。");
            var engine=OcrEngine.TryCreateFromLanguage(lang);
            if (engine==null) throw new InvalidOperationException("无法启动本地 OCR，请检查 Windows 语言包。");
            using(var sb=Prepare(image)) {
                var task=new TaskCompletionSource<OcrResult>(TaskCreationOptions.RunContinuationsAsynchronously);
                var request=engine.RecognizeAsync(sb);
                request.Completed=(op,status)=>{
                    try { task.TrySetResult(op.GetResults()); }
                    catch(Exception e) { task.TrySetException(e); }
                };
                var result=await task.Task.ConfigureAwait(false);
                return Rows(result.Lines.SelectMany(line=>line.Words));
            }
        }

        static string Rows(IEnumerable<OcrWord> words)
        {
            // The OS may group text by column. Reconstruct rows by word centres first.
            var boxes = words.Where(w=>!String.IsNullOrWhiteSpace(w.Text))
                .Select(w=>new { Text=w.Text.Trim(), X=w.BoundingRect.X, Right=w.BoundingRect.Right,
                                 Y=w.BoundingRect.Y+w.BoundingRect.Height/2, H=w.BoundingRect.Height })
                .OrderBy(w=>w.Y).ToList();
            if(boxes.Count==0) return "";
            var height=boxes.Select(b=>b.H).OrderBy(h=>h).ElementAt(boxes.Count/2);
            var lines=new List<string>();
            while(boxes.Count>0) {
                var row=boxes.TakeWhile(b=>b.Y-boxes[0].Y<=height*0.68).OrderBy(b=>b.X).ToArray();
                boxes.RemoveRange(0,row.Length);
                var text=new StringBuilder();
                double prev=0;
                foreach(var b in row) {
                    if(text.Length>0 && b.X-prev>height*0.85) text.Append('\t');
                    text.Append(b.Text);
                    prev=b.Right;
                }
                lines.Add(text.ToString());
            }
            return String.Join(Environment.NewLine,lines);
        }
    }
}
