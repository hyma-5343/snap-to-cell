using System;
using System.IO;
using System.Text;
using System.Threading;
using System.Linq;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Drawing;

namespace SnapToCell
{
    static class Tests
    {
        static int count;
        static void Check(bool condition,string label) {
            if(!condition)throw new Exception("FAIL "+label);
            Console.WriteLine("PASS "+label);
            count++;
        }
        static IEnumerable<Control> All(Control parent){
            foreach(Control c in parent.Controls){
                yield return c;
                foreach(var child in All(c))yield return child;
            }
        }
        // Render a private, off-screen instance using only the bundled synthetic files.
        static void Preview(Results r,string text,Bitmap img){
            Application.EnableVisualStyles();
            using(var form=new Window()){
                var controls=All(form).ToArray();
                foreach(var c in controls){var h=c.Handle;}
                controls.OfType<TextBox>().First(t=>!t.Multiline).Text="examples";
                controls.OfType<TextBox>().First(t=>t.Multiline).Text=Window.AsEditorText(text);
                var pic=controls.OfType<PictureBox>().Single();
                pic.Image=img;pic.Visible=true;
                foreach(var hit in r.Hits)hit.File=Path.Combine("examples",Path.GetFileName(hit.File));
                form.ShowResults(r);
                var grid=controls.OfType<DataGridView>().Single();
                Check(grid.Rows.Count==3 && grid.Columns.Count==4,"candidate preview");
                Check(grid.Rows[0].Cells[0].Value.ToString()=="M8216","preview data");
                using(var frame=new Bitmap(form.ClientSize.Width,form.ClientSize.Height)){
                    using(var g=Graphics.FromImage(frame)){g.Clear(form.BackColor);}
                    foreach(Control c in form.Controls.Cast<Control>().ToArray()){
                        if(c is Button)continue;
                        var at=c.Bounds;
                        c.Font=c.Font;
                        c.BackColor=c.BackColor;
                        form.Controls.Remove(c);
                        c.DrawToBitmap(frame,at);
                        if(grid.Parent==c){
                            grid.CreateControl();
                            grid.PerformLayout();
                            grid.DrawToBitmap(frame,new Rectangle(at.X+grid.Left,at.Y+grid.Top,grid.Width,grid.Height));
                        }
                        c.Dispose();
                    }
                    frame.Save("bin/preview.png",System.Drawing.Imaging.ImageFormat.Png);
                }
            }
        }
        [STAThread]
        static int Main(string[] args){
            Console.OutputEncoding=Encoding.UTF8;
            try {
                string root=Path.GetFullPath("examples");
                Check(SheetReader.Position("AA203")==SheetReader.At(203,27),"A1 multi-letter column");
                Check(SheetReader.Position("XFE1")==0 && SheetReader.Position("A0")==0,"sheet bounds");
                Check(Fragment.Key("1,296.75")==Fragment.Key("1296，75"),"decimal punctuation");
                Check(Fragment.Key("１２．５％")==Fragment.Key("0.125"),"percent");
                Check(Fragment.Key("007")!=Fragment.Key("7"),"leading zeros");
                string text="M8216\t海盐饼干\t128\t756.48\nA5037\t桂花乌龙\t64\t1296.75\nK3198\t橙花汽水\t96\t836.25";
                var f=new Fragment(text);
                var r=Finder.Run(root,f,false,CancellationToken.None);
                Check(r.Scanned==3 && r.Sheets==6 && r.Warnings.Count==0,"three workbooks");
                Check(r.Hits.Count>=2 && !r.Tied && r.Hits[0].Matches==12,"unique winner");
                Check(r.Hits[0].Label.StartsWith("deliveries.xlsx") && r.Hits[0].Sheet=="到货明细" && r.Hits[0].Range=="C18:F20","exact sheet and rectangle");
                Check(r.Hits[1].Matches==10 && r.Hits[1].Label.StartsWith("draft.xlsx"),"older version mismatch");
                Check(r.Hits.All(h=>!h.Label.StartsWith("reordered")),"same text in different order");
                Check(Finder.Run(root,new Fragment(text.Replace("桂花乌龙","XX")),false,CancellationToken.None).Hits[0].Matches==11,"one OCR mistake");
                Check(Finder.Run(root,new Fragment("海盐饼干  128\n桂花乌龙  64"),false,CancellationToken.None).Tied,"duplicate locations are not unique");
                Check(Finder.Run(root,new Fragment("random|absent"),false,CancellationToken.None).Total==0,"no hit");
                bool rejected=false;
                try{new Fragment("42|42|42");}catch(ArgumentException){rejected=true;}
                Check(rejected,"insufficient evidence");
                var temp=Directory.CreateDirectory(Path.Combine(Path.GetTempPath(),"snapcell-"+Guid.NewGuid().ToString("N")));
                string sample=Path.Combine(root,"deliveries.xlsx");
                string copy=Path.Combine(temp.FullName,"~$locked.xlsx");
                string bad=Path.Combine(temp.FullName,"broken.xlsx");
                string sub=Path.Combine(temp.FullName,"child");
                string nested=Path.Combine(sub,"orders.xlsx");
                try{
                    Directory.CreateDirectory(sub);
                    File.Copy(sample,nested);
                    File.Copy(sample,copy);
                    File.WriteAllText(bad,"invalid workbook");
                    var flat=Finder.Run(temp.FullName,f,false,CancellationToken.None);
                    Check(flat.Total==0 && flat.Warnings.Count==1,"skip lock and damaged files");
                    var tree=Finder.Run(temp.FullName,f,true,CancellationToken.None);
                    Check(tree.Hits.Count==1 && tree.Hits[0].File==nested && tree.Warnings.Count==1,"recursion is opt-in");
                    Check(File.ReadAllBytes(nested).SequenceEqual(File.ReadAllBytes(sample)),"workbook not modified");
                    bool stopped=false;
                    try{Finder.Run(temp.FullName,f,true,new CancellationToken(true));}catch(OperationCanceledException){stopped=true;}
                    Check(stopped,"cancel search");
                } finally {
                    File.Delete(nested);File.Delete(copy);File.Delete(bad);
                    if(Directory.Exists(sub))Directory.Delete(sub);
                    temp.Delete();
                }
                if(args.Contains("ocr") || args.Contains("preview")){
                    using(var img=Capture.Load(Path.Combine(root,"crop.png"))){
                        var s=Capture.Read(img).GetAwaiter().GetResult();
                        var actual=Finder.Run(root,new Fragment(Window.AsEditorText(s)),false,CancellationToken.None);
                        Check(actual.Hits.Count>0 && actual.Hits[0].Label==r.Hits[0].Label && !actual.Tied,"Windows OCR to exact source");
                        Console.WriteLine("Crop matches: "+actual.Hits[0].Matches+"/12");
                        if(args.Contains("preview"))Preview(actual,s,img);
                    }
                }
                Console.WriteLine(count+" checks passed");
                return 0;
            } catch(Exception ex){Console.Error.WriteLine(ex.Message);return 1;}
        }
    }
}
