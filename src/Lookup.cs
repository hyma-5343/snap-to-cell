using System;
using System.Linq;
using System.IO;
using System.Globalization;
using System.Collections.Generic;
using System.Threading;
using System.Text;
using System.Text.RegularExpressions;

namespace SnapToCell
{
    internal sealed class Fragment
    {
        public int Rows,Cols,Count;
        public readonly Dictionary<string,List<long>> Locations=new Dictionary<string,List<long>>();
        public readonly Dictionary<long,string> Text=new Dictionary<long,string>();
        static readonly Regex Delimiter=new Regex(@"\t|[|]| {2,}");
        static readonly Regex Digits=new Regex(@"^[+-]?\d{1,24}([.,]\d{1,15})?%?$",RegexOptions.CultureInvariant);
        static readonly Regex Thousands=new Regex(@"^[+-]?\d{1,3}(,\d{3})+(\.\d+)?%?$",RegexOptions.CultureInvariant);
        internal static string Key(string s) {
            if(String.IsNullOrWhiteSpace(s))return "";
            string v=s.Normalize(NormalizationForm.FormKC).Trim().ToUpperInvariant()
                .Replace(" ","").Replace("\r","").Replace("\n","").Replace("−","-");
            // Chinese OCR may display the decimal dot as a full-width comma.
            if(Thousands.IsMatch(v))v=v.Replace(",","");
            if(Digits.IsMatch(v)){
                bool percent=v.EndsWith("%");
                string num=v.TrimEnd('%').Replace(',','.');
                string plain=num.TrimStart('+','-');
                if(plain.Length>1 && plain[0]=='0' && plain[1]!='.')return v;
                decimal n;
                if(plain.Length<=27 && Decimal.TryParse(num,NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,
                   CultureInfo.InvariantCulture,out n))
                    return (percent?n/100:n).ToString("G29",CultureInfo.InvariantCulture);
            }
            return v;
        }
        public Fragment(string input) {
            foreach(string line in input.Replace("\r","").Trim('\n').Split('\n')){
                if(String.IsNullOrWhiteSpace(line))continue;
                string[] columns=Delimiter.Split(line.Trim(' '));
                if(columns.Length>32 || Rows>=60)throw new ArgumentException("请裁到 60 行、32 列以内。");
                Cols=Math.Max(Cols,columns.Length);
                for(int n=0;n<columns.Length;n++){
                    if(columns[n].Length>512)throw new ArgumentException("某个单元格过长，请检查分列。");
                    var key=Key(columns[n]);
                    if(key.Length==0)continue;
                    if(!Locations.ContainsKey(key))Locations[key]=new List<long>();
                    long position=SheetReader.At(Rows,n);
                    Locations[key].Add(position);
                    Text[position]=key;
                    Count++;
                }
                Rows++;
            }
            if(Locations.Count<2)throw new ArgumentException("请至少提供两个不同的单元格，列之间用 Tab、竖线或两个空格分隔。");
        }
    }

    internal sealed class Hit
    {
        public string File,Sheet,Range;
        public int Row,Col,Matches,Count;
        public string[,] Preview;
        public bool[,] Same;
        public DateTime Modified;
        public long Size;
        public string Label {get{return Path.GetFileName(File)+"    ·    "+Sheet+"!"+Range;}}
    }

    internal sealed class Results
    {
        public readonly List<Hit> Hits=new List<Hit>();
        public readonly List<string> Warnings=new List<string>();
        public int Scanned,Sheets,Total;
        public bool Tied {get{return Hits.Count>1 && Hits[0].Matches==Hits[1].Matches;}}
        internal void Add(Hit h) {
            Total++;
            Hits.Add(h);
            Hits.Sort((a,b)=>{
                int c=b.Matches.CompareTo(a.Matches);
                if(c==0)c=String.CompareOrdinal(a.File,b.File);
                if(c==0)c=String.CompareOrdinal(a.Sheet,b.Sheet);
                if(c==0)c=a.Row.CompareTo(b.Row);
                if(c==0)c=a.Col.CompareTo(b.Col);
                return c;
            });
            if(Hits.Count>30)Hits.RemoveAt(30);
        }
    }

    internal static class Finder
    {
        // Each equal value votes for one possible top-left corner, not just the file.
        // A second pass compares the rectangle, including mismatches and empty cells.
        internal static void Match(string file,string sheet,Dictionary<long,string> cells,Fragment query,Results result) {
            var votes=new Dictionary<long,int>();
            int cost=0;
            foreach(var cell in cells) {
                List<long> offsets;
                if(!query.Locations.TryGetValue(Fragment.Key(cell.Value),out offsets))continue;
                if((cost+=offsets.Count)>1000000)
                    throw new InvalidDataException("相同数值过多，请缩小截图或选取有辨识度的列");
                foreach(long offset in offsets) {
                    int r=SheetReader.Row(cell.Key)-SheetReader.Row(offset);
                    int c=SheetReader.Column(cell.Key)-SheetReader.Column(offset);
                    if(r<1||c<1||r+query.Rows-1>SheetReader.MaxRow||c+query.Cols-1>SheetReader.MaxColumn)continue;
                    long origin=SheetReader.At(r,c);
                    int count;
                    votes.TryGetValue(origin,out count);
                    votes[origin]=count+1;
                }
            }
            // A column shuffle can still align exactly half the cells one column away.
            int needed=Math.Max(2,query.Count/2+1);
            foreach(var v in votes) {
                if(v.Value<needed)continue;
                var different=new HashSet<string>();
                foreach(var entry in query.Text){
                    string cell;
                    if(cells.TryGetValue(v.Key+entry.Key,out cell)&&Fragment.Key(cell)==entry.Value)different.Add(entry.Value);
                    if(different.Count>=2)break;
                }
                if(different.Count<2)continue;
                int row=SheetReader.Row(v.Key),col=SheetReader.Column(v.Key);
                if(result.Hits.Count>=30 && result.Hits.Last().Matches>v.Value){result.Total++;continue;}
                var hit=new Hit { File=file,Sheet=sheet,Row=row,Col=col,Matches=v.Value,Count=query.Count,
                    Range=SheetReader.Address(row,col)+":"+SheetReader.Address(row+query.Rows-1,col+query.Cols-1),
                    Preview=new string[query.Rows,query.Cols],Same=new bool[query.Rows,query.Cols] };
                for(int i=0;i<query.Rows;i++)for(int j=0;j<query.Cols;j++){
                    long offset=SheetReader.At(i,j);
                    string val,token;
                    cells.TryGetValue(v.Key+offset,out val);
                    hit.Preview[i,j]=val??"";
                    hit.Same[i,j]=query.Text.TryGetValue(offset,out token) && Fragment.Key(val)==token;
                }
                result.Add(hit);
            }
        }

        static IEnumerable<string> Enumerate(string folder,bool recursive,Results output) {
            var stack=new Stack<string>(); stack.Push(Path.GetFullPath(folder));
            while(stack.Count>0){
                var dir=stack.Pop();
                FileSystemInfo[] entries;
                try{ entries=new DirectoryInfo(dir).GetFileSystemInfos(); }
                catch(UnauthorizedAccessException){output.Warnings.Add("目录不可读："+Path.GetFileName(dir));continue;}
                catch(IOException){output.Warnings.Add("未能读取目录："+Path.GetFileName(dir));continue;}
                foreach(var f in entries){
                    if((f.Attributes&FileAttributes.ReparsePoint)!=0)continue;
                    if(f is DirectoryInfo){if(recursive)stack.Push(f.FullName);continue;}
                    if(f.Name.StartsWith("~$")||!String.Equals(f.Extension,".xlsx",StringComparison.OrdinalIgnoreCase))continue;
                    yield return f.FullName;
                }
            }
        }
        public static Results Run(string folder,Fragment query,bool recursive,CancellationToken stop,Action<int> progress=null) {
            var output=new Results();
            foreach(string file in Enumerate(folder,recursive,output)) {
                stop.ThrowIfCancellationRequested();
                try {
                    var info=new FileInfo(file);
                    var modified=info.LastWriteTimeUtc;
                    long size=info.Length;
                    var pending=new Results();
                    SheetReader.Read(file,(name,cells)=>{
                        stop.ThrowIfCancellationRequested();
                        Match(file,name,cells,query,pending);
                        pending.Sheets++;
                    });
                    info.Refresh();
                    if(info.LastWriteTimeUtc!=modified || info.Length!=size)
                        throw new IOException("文件有变动");
                    foreach(var hit in pending.Hits){hit.Modified=modified;hit.Size=size;output.Add(hit);}
                    output.Total+=pending.Total-pending.Hits.Count;
                    output.Sheets+=pending.Sheets;
                    output.Scanned++;
                }catch(OperationCanceledException){throw;}
                catch(Exception ex){
                    if(ex is OutOfMemoryException)throw;
                    output.Warnings.Add(Path.GetFileName(file)+" · "+(ex is InvalidDataException?ex.Message:ex.GetType().Name));
                }
                if(progress!=null)progress(output.Scanned+output.Warnings.Count);
            }
            return output;
        }
    }
}
