using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using System.Threading;
using System.Threading.Tasks;
using System.Linq;
using System.Runtime.InteropServices;

[assembly:System.Reflection.AssemblyVersion("0.1.0.0")]
[assembly:System.Reflection.AssemblyTitle("Snap to Cell")]
namespace SnapToCell
{
    static class App
    {
        [STAThread]
        static void Main(){
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Window());
        }
    }

    sealed class Window : Form
    {
        static readonly Color Ink=Color.FromArgb(23,43,55), Green=Color.FromArgb(0,110,88),
            Pale=Color.FromArgb(225,246,236), Gray=Color.FromArgb(83,103,113),
            Canvas=Color.FromArgb(242,246,247),White=Color.White;
        readonly TextBox folder=new TextBox(),words=new TextBox();
        readonly PictureBox image=new PictureBox();
        readonly CheckBox recurse=new CheckBox();
        readonly ListView list=new ListView();
        readonly DataGridView grid=new DataGridView();
        readonly Label status=new Label(),note=new Label(),location=new Label();
        readonly Button run=new Button(),copy=new Button(),excel=new Button(),issues=new Button();
        readonly Panel bar=new Panel(),left=new Panel(),right=new Panel();
        CancellationTokenSource cancel;
        Results results;
        bool busy;
        Hit Selection { get {return list.SelectedItems.Count==0?null:(Hit)list.SelectedItems[0].Tag;} }

        static T Put<T>(Control p,T control,int x,int y,int w,int h,string text="") where T:Control {
            control.Text=text;control.SetBounds(x,y,w,h);p.Controls.Add(control);return control;
        }
        static Label Title(Control p,int x,int y,int w,int h,string text,float size=10,bool bold=false){
            var l=Put(p,new Label(),x,y,w,h,text);
            l.AutoEllipsis=true;l.ForeColor=bold?Ink:Gray;l.TextAlign=ContentAlignment.MiddleLeft;
            l.Font=new Font("Microsoft YaHei UI",size,bold?FontStyle.Bold:FontStyle.Regular);
            return l;
        }
        static Button ActionButton(Control p,int x,int y,int w,string text,Action action,bool primary=false,Button b=null){
            b=Put(p,b??new Button(),x,y,w,38,text);
            b.FlatStyle=FlatStyle.Flat;b.FlatAppearance.BorderSize=0;b.Cursor=Cursors.Hand;
            b.BackColor=primary?Green:Pale;b.ForeColor=primary?White:Green;
            b.Font=new Font("Microsoft YaHei UI",9.5f,FontStyle.Bold);
            b.Click+=delegate{action();};return b;
        }
        static void AnchorX(Control control){control.Anchor=AnchorStyles.Left|AnchorStyles.Right|AnchorStyles.Top;}
        static void RightTop(Control control){control.Anchor=AnchorStyles.Right|AnchorStyles.Top;}
        internal Window(){
            Text="Snap to Cell   |   截图找表";StartPosition=FormStartPosition.CenterScreen;
            Font=new Font("Microsoft YaHei UI",10);ForeColor=Ink;BackColor=Canvas;
            AutoScaleMode=AutoScaleMode.None;
            ClientSize=new Size(1100,710);MinimumSize=new Size(1020,678);
            KeyPreview=true;AllowDrop=true;
            var top=Put(this,new Panel(),0,0,1100,72);AnchorX(top);top.BackColor=Ink;
            Title(top,24,11,308,47,"Snap to Cell    截图找表",16,true).ForeColor=White;
            Title(top,323,13,376,44,"从表格截图定位原始工作簿和单元格",10).ForeColor=Color.FromArgb(196,223,222);
            RightTop(ActionButton(top,938,17,138,"试用示例",Demo));
            Put(this,bar,22,88,1056,59);AnchorX(bar);bar.BackColor=White;
            Title(bar,13,8,90,42,"查找范围",10,true);
            Put(bar,folder,102,15,682,32);AnchorX(folder);folder.BorderStyle=BorderStyle.FixedSingle;
            folder.TextChanged+=delegate{InvalidateHits();};
            RightTop(ActionButton(bar,798,10,118,"选择文件夹",Choose));
            Put(bar,recurse,936,10,115,38,"包含子目录");RightTop(recurse);
            recurse.CheckedChanged+=delegate{InvalidateHits();};

            Put(this,left,22,162,415,485);left.BackColor=White;
            left.Anchor=AnchorStyles.Left|AnchorStyles.Top|AnchorStyles.Bottom;
            Title(left,17,11,360,36,"01    导入截图",12,true);
            var pad=Put(left,new Panel(),17,55,381,116);pad.BackColor=Canvas;
            Put(pad,image,5,5,371,106);image.SizeMode=PictureBoxSizeMode.Zoom;
            image.Paint+=(sender,e)=>{
                if(image.Image==null)TextRenderer.DrawText(e.Graphics,"在此拖入 PNG、JPG 或粘贴截图",
                    Font,image.ClientRectangle,Gray,TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter);
            };
            ActionButton(left,17,182,186,"粘贴截图   Ctrl+V",Paste);
            ActionButton(left,212,182,186,"打开图片",Pick);
            Title(left,17,230,381,32,"02    校对识别结果",11,true);
            Title(left,17,262,390,26,"每行一条记录，列之间用竖线 | 或 Tab 分隔。",9);
            words.Multiline=true;words.WordWrap=false;words.AcceptsReturn=words.AcceptsTab=true;
            words.ScrollBars=ScrollBars.Both;words.BorderStyle=BorderStyle.FixedSingle;
            Put(left,words,17,296,381,113);
            words.Anchor=AnchorStyles.Top|AnchorStyles.Bottom|AnchorStyles.Left;
            words.Font=new Font("Microsoft YaHei UI",9.5f);
            words.TextChanged+=delegate{InvalidateHits();};
            ActionButton(left,17,428,381,"查找原表",Search,true,run);
            run.Anchor=AnchorStyles.Left|AnchorStyles.Bottom;

            Put(this,right,451,162,627,485);right.BackColor=White;
            right.Anchor=AnchorStyles.Top|AnchorStyles.Bottom|AnchorStyles.Left|AnchorStyles.Right;
            Title(right,17,11,125,36,"候选位置",12,true);
            Put(right,note,143,11,467,36,"按原表中的行列位置核对");AnchorX(note);
            note.TextAlign=ContentAlignment.MiddleRight;note.ForeColor=Green;
            Put(right,list,17,55,593,130);AnchorX(list);
            list.View=View.Details;list.FullRowSelect=true;list.MultiSelect=false;
            list.HideSelection=false;list.BorderStyle=BorderStyle.FixedSingle;list.HeaderStyle=ColumnHeaderStyle.Nonclickable;
            list.Columns.Add("工作簿",208);list.Columns.Add("工作表",133);
            list.Columns.Add("区域",136);list.Columns.Add("相符",91);
            list.SizeChanged+=delegate{list.Columns[0].Width=Math.Max(150,list.ClientSize.Width-389);};
            list.SelectedIndexChanged+=delegate{Preview();};
            Put(right,location,17,192,593,34,"选中候选后预览原表");AnchorX(location);
            location.AutoEllipsis=true;location.TextAlign=ContentAlignment.MiddleLeft;
            location.ForeColor=Gray;location.UseMnemonic=false;
            Put(right,grid,17,231,593,153);
            grid.Anchor=AnchorStyles.Left|AnchorStyles.Right|AnchorStyles.Top|AnchorStyles.Bottom;
            grid.ReadOnly=true;grid.AllowUserToAddRows=grid.AllowUserToDeleteRows=grid.AllowUserToResizeRows=false;
            grid.AllowUserToOrderColumns=false;grid.RowHeadersWidth=60;grid.RowTemplate.Height=33;
            grid.EnableHeadersVisualStyles=false;grid.BorderStyle=BorderStyle.None;
            grid.GridColor=Color.FromArgb(219,228,228);grid.BackgroundColor=Canvas;
            grid.ColumnHeadersHeight=31;grid.ColumnHeadersDefaultCellStyle.BackColor=Canvas;
            grid.RowHeadersDefaultCellStyle.BackColor=Canvas;
            grid.ColumnHeadersDefaultCellStyle.Alignment=DataGridViewContentAlignment.MiddleCenter;
            grid.DefaultCellStyle.Alignment=DataGridViewContentAlignment.MiddleCenter;
            grid.DefaultCellStyle.SelectionBackColor=Green;grid.DefaultCellStyle.SelectionForeColor=White;
            var help=Title(right,17,390,593,26,"绿色为位置和值都相符的单元格，浅橙色需核对。",9);
            help.Anchor=AnchorStyles.Left|AnchorStyles.Bottom;
            ActionButton(right,17,428,179,"复制定位地址",CopyAddress,false,copy);
            copy.Anchor=AnchorStyles.Left|AnchorStyles.Bottom;
            ActionButton(right,408,428,202,"在 Excel 中只读定位",Open,true,excel);
            excel.Anchor=AnchorStyles.Right|AnchorStyles.Bottom;
            Put(this,status,24,655,851,41,"在本机处理  ·  只查所选目录中的 .xlsx  ·  不保存截图");
            status.ForeColor=Gray;status.AutoEllipsis=true;status.TextAlign=ContentAlignment.MiddleLeft;
            status.Anchor=AnchorStyles.Left|AnchorStyles.Bottom|AnchorStyles.Right;
            ActionButton(this,924,658,151,"查看跳过项",Warnings,false,issues);
            issues.Anchor=AnchorStyles.Right|AnchorStyles.Bottom;issues.Visible=false;
            copy.Enabled=excel.Enabled=false;
            DragEnter+=(s,e)=>{if(!busy && e.Data.GetDataPresent(DataFormats.FileDrop))e.Effect=DragDropEffects.Copy;};
            DragDrop+=(s,e)=>{var names=e.Data.GetData(DataFormats.FileDrop) as string[];
                if(names==null || names.Length!=1 || busy)return;
                if(Directory.Exists(names[0]))folder.Text=names[0];else Import(names[0]);};
            KeyDown+=(s,e)=>{if(e.Control && e.KeyCode==Keys.V && !busy && !folder.Focused){
                try{if(Clipboard.ContainsImage()){e.SuppressKeyPress=true;Paste();}}catch(ExternalException){status.Text="剪贴板忙，请重试。";}
            }};
            FormClosed+=delegate{if(cancel!=null)cancel.Cancel();if(image.Image!=null)image.Image.Dispose();};
            Load+=delegate{
                var area=Screen.FromControl(this).WorkingArea;
                Size=new Size(Math.Min(Width,area.Width),Math.Min(Height,area.Height));
            };
        }

        void InvalidateHits(){
            if(busy)return;
            results=null;list.Items.Clear();Preview();issues.Visible=false;
            note.Text="按原表中的行列位置核对";
        }
        void SetBusy(bool value){
            busy=value;bar.Enabled=!value;words.ReadOnly=value;
            run.Enabled=!value||cancel!=null;run.Text=value?"取消查找":"查找原表";
            copy.Enabled=excel.Enabled=!value && Selection!=null;
        }
        void Choose(){
            using(var d=new FolderBrowserDialog {Description="选择包含 .xlsx 的文件夹",ShowNewFolderButton=false}){
                if(d.ShowDialog()==DialogResult.OK)folder.Text=d.SelectedPath;
            }
        }
        void Pick(){
            if(busy)return;
            using(var d=new OpenFileDialog {Filter="表格截图|*.png;*.jpg;*.jpeg;*.bmp"}){
                if(d.ShowDialog()==DialogResult.OK)Import(d.FileName);
            }
        }
        void Demo(){
            if(busy)return;
            string dir=Path.Combine(Application.StartupPath,"examples");
            if(!Directory.Exists(dir))dir=Path.GetFullPath(Path.Combine(Application.StartupPath,"..","examples"));
            var crop=Path.Combine(dir,"crop.png");
            if(!File.Exists(crop)){status.Text="请把 examples 文件夹和程序一起解压。";return;}
            recurse.Checked=false;folder.Text=dir;
            Import(crop,true);
        }
        void Paste(){
            if(busy)return;
            try {
                using(var clip=Clipboard.GetImage()){
                    if(clip==null){status.Text="剪贴板没有图片。";return;}
                    SnapToCell.Capture.CheckSize(clip);
                    Recognize(new Bitmap(clip),false);
                }
            } catch(Exception e){status.Text="未读取剪贴板。"+e.Message;}
        }
        void Import(string file,bool demo=false){
            if(busy)return;
            try {Recognize(SnapToCell.Capture.Load(file),demo);}
            catch(Exception){status.Text="图片无法读取，请使用清晰的 PNG 或 JPG 表格截图。";}
        }
        async void Recognize(Bitmap source,bool demo){
            if(image.Image!=null)image.Image.Dispose();
            image.Image=source;image.Visible=true;words.Clear();InvalidateHits();SetBusy(true);
            status.Text="正在使用 Windows 本机文字识别…";
            bool search=false;
            try {
                using(var bmp=new Bitmap(source)){
                    var text=await Task.Run(()=>SnapToCell.Capture.Read(bmp));
                    if(IsDisposed)return;
                    words.Text=AsEditorText(text);
                    status.Text=text.Length>0?"请检查识别结果，尤其是数字和分列。":"未识别到文字，可手动输入或换图。";
                    search=demo&&text.Length>0;
                }
            }catch(Exception e){if(!IsDisposed)status.Text="识别未完成，可手动输入。"+e.Message;}
            finally{if(!IsDisposed)SetBusy(false);}
            if(search)Search();
        }

        internal static string AsEditorText(string text) {
            return text.Replace("\t"," | ");
        }
        async void Search(){
            if(busy){if(cancel!=null)cancel.Cancel();return;}
            string path=folder.Text.Trim().Trim('"');
            if(!Directory.Exists(path)){status.Text="先选择要查找的文件夹。";return;}
            bool recursive=recurse.Checked;
            InvalidateHits();cancel=new CancellationTokenSource();SetBusy(true);
            status.Text="正在本机逐表比对…";
            try{
                var query=new Fragment(words.Text);
                var token=cancel.Token;
                var request=cancel;
                var progress=new Progress<int>(n=>{if(!IsDisposed && cancel==request && !token.IsCancellationRequested)status.Text="已检查 "+n+" 个文件…";});
                var found=await Task.Run(()=>Finder.Run(path,query,recursive,token,
                    n=>{if(n%10==0)((IProgress<int>)progress).Report(n);}),token);
                token.ThrowIfCancellationRequested();
                if(!IsDisposed)ShowResults(found);
            } catch(OperationCanceledException){if(!IsDisposed)status.Text="查找已取消。";}
            catch(Exception e){if(!IsDisposed)status.Text=e.Message;}
            finally{cancel.Dispose();cancel=null;if(!IsDisposed)SetBusy(false);}
        }
        internal void ShowResults(Results found){
            results=found;list.Items.Clear();list.ShowItemToolTips=true;
            foreach(var h in found.Hits){
                var item=new ListViewItem(new[]{Path.GetFileName(h.File),h.Sheet,h.Range,h.Matches+" / "+h.Count});
                item.Tag=h;item.ToolTipText=h.File;
                list.Items.Add(item);
            }
            note.Text=found.Tied?"多个位置并列，请核对文件和版本":found.Total==0?"没有足够相符的区域":found.Total+" 处候选"+(found.Total>30?"，只显示前 30 处":"");
            status.Text="已检查 "+found.Scanned+" 个工作簿 · "+found.Sheets+" 张工作表 · 跳过 "+found.Warnings.Count+" 项"+
               (found.Total==0?"    请确认目录、分列或缩小截图。":"    结果仅代表值和位置相符。");
            issues.Visible=found.Warnings.Count>0;
            if(found.Hits.Count>0)list.Items[0].Selected=true;
            Preview();
        }
        void Preview(){
            Hit h=Selection;grid.Columns.Clear();
            excel.Enabled=copy.Enabled=h!=null&&!busy;
            if(h==null){location.Text="选中候选后预览原表";return;}
            location.Text=h.File;
            int n=h.Preview.GetLength(1);
            grid.AutoSizeColumnsMode=n<=5?DataGridViewAutoSizeColumnsMode.Fill:DataGridViewAutoSizeColumnsMode.None;
            for(int j=0;j<n;j++){
                var name=SheetReader.Address(1,h.Col+j).TrimEnd('1');
                int k=grid.Columns.Add(name,name);grid.Columns[k].SortMode=DataGridViewColumnSortMode.NotSortable;
            }
            for(int i=0;i<h.Preview.GetLength(0);i++){
                var row=grid.Rows[grid.Rows.Add()];row.HeaderCell.Value=(h.Row+i).ToString();
                for(int j=0;j<n;j++){
                    var cell=row.Cells[j];cell.Value=h.Preview[i,j];
                    cell.Style.BackColor=h.Same[i,j]?Pale:Color.FromArgb(255,236,207);
                    cell.Style.ForeColor=h.Same[i,j]?Green:Color.FromArgb(148,69,10);
                }
            }
            grid.ClearSelection();
        }
        void Warnings(){
            if(results!=null)MessageBox.Show(String.Join(Environment.NewLine,results.Warnings.Take(20)),"跳过项（最多显示 20 项）");
        }
        void CopyAddress(){
            var h=Selection;if(h==null)return;
            try{
                Clipboard.SetText("'"+h.Sheet.Replace("'","''")+"'!"+h.Range);
                status.Text="定位地址已复制。打开对应工作簿后，按 Ctrl+G 粘贴定位。";
            }catch(ExternalException){status.Text="剪贴板忙，请重试。";}
        }
        void Open(){
            var h=Selection;if(h==null)return;
            if(MessageBox.Show("请仅打开可信的本机工作簿。将在 Excel 中以只读方式定位到所选区域。"+
                Environment.NewLine+Environment.NewLine+h.File+Environment.NewLine+h.Sheet+"!"+h.Range,
                "打开工作簿",MessageBoxButtons.OKCancel,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.OK)return;
            try {
                var f=new FileInfo(h.File);
                if(!f.Exists || f.Length!=h.Size || f.LastWriteTimeUtc!=h.Modified){status.Text="文件已变更，请重新查找。";return;}
                OpenExcel(h);
            }catch(Exception){status.Text="无法在桌面版 Excel 定位，请使用「复制定位地址」。";}
        }
        internal static void OpenExcel(Hit h){
            Type type=Type.GetTypeFromProgID("Excel.Application",true);
            dynamic app=Activator.CreateInstance(type);
            bool ready=false;
            try {
                app.AutomationSecurity=3;
                app.EnableEvents=false;
                dynamic book=app.Workbooks.Open(h.File,UpdateLinks:0,ReadOnly:true,IgnoreReadOnlyRecommended:true,AddToMru:false);
                dynamic sheet=book.Worksheets[h.Sheet];
                sheet.Activate();app.Goto(sheet.Range[h.Range],true);
                app.EnableEvents=true;app.Visible=true;ready=true;
            } finally {
                if(!ready)try{app.Quit();}catch(COMException){}
            }
        }
    }
}
