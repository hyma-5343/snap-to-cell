using System;
using System.IO;
using System.IO.Compression;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace SnapToCell
{
    internal static class SheetReader
    {
        const int MaxCells=250000;
        const long XmlLimit=24000000;
        internal const int MaxRow=1048576, MaxColumn=16384;
        internal static int Row(long p) { return (int)(p>>16); }
        internal static int Column(long p) { return (int)(p&65535); }
        internal static long At(int row,int col) { return ((long)row<<16) | (long)(uint)col; }
        internal static string Address(int row,int col) {
            string letters="";
            while(col>0) { col--;letters=(char)('A'+col%26)+letters;col/=26; }
            return letters+row.ToString(CultureInfo.InvariantCulture);
        }
        internal static long Position(string text) {
            if(String.IsNullOrEmpty(text)||text.Length>10)return 0;
            int idx=0,col=0,row;
            while(idx<text.Length && text[idx]>='A' && text[idx]<='Z') {
                col=col*26+text[idx++]-'A'+1;
                if(col>MaxColumn)return 0;
            }
            if(col<1 || !Int32.TryParse(text.Substring(idx),NumberStyles.None,CultureInfo.InvariantCulture,out row)
                 || row<1 || row>MaxRow) return 0;
            return At(row,col);
        }

        static XmlReader Xml(ZipArchiveEntry part) {
            if(part==null || part.Length>XmlLimit) throw new InvalidDataException("缺少表格部件或 XML 过大");
            return XmlReader.Create(part.Open(),new XmlReaderSettings {
                DtdProcessing=DtdProcessing.Prohibit, XmlResolver=null, CloseInput=true,
                MaxCharactersInDocument=XmlLimit, IgnoreComments=true
            });
        }
        static XElement Meta(ZipArchive zip,string file) {
            using(var reader=Xml(zip.GetEntry(file)))return XElement.Load(reader);
        }
        static string TextOf(XElement container) {
            return String.Concat(container.Descendants().Where(n=>n.Name.LocalName=="t" &&
                (n.Parent.Name.LocalName=="r" || n.Parent==container)).Select(n=>n.Value));
        }
        static string Value(XElement cell,List<string> strings) {
            var type=(string)cell.Attribute("t");
            if(type=="inlineStr"){
                var inline=cell.Element(cell.Name.Namespace+"is");
                return inline==null?null:TextOf(inline);
            }
            var v=(string)cell.Element(cell.Name.Namespace+"v");
            if(v==null || type=="e")return null;
            int i;
            if(type=="s")return Int32.TryParse(v,out i) && i>=0 && i<strings.Count?strings[i]:null;
            if(type=="b")return v=="1"?"TRUE":"FALSE";
            return v;
        }

        // Read only cell values. A formula without a saved result contributes no evidence.
        internal static void Read(string path,Action<string,Dictionary<long,string>> emit) {
            if(!String.Equals(Path.GetExtension(path),".xlsx",StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("仅支持 xlsx");
            using(var file=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
            using(var zip=new ZipArchive(file,ZipArchiveMode.Read)){
                long total=0;
                if(zip.Entries.Count>4096)throw new InvalidDataException("工作簿部件太多");
                foreach(var e in zip.Entries){
                    if(e.FullName.EndsWith("vbaProject.bin",StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("不支持宏");
                    if(e.Length>128000000-total)throw new InvalidDataException("工作簿解压后过大");
                    total+=e.Length;
                }
                var sheets=Meta(zip,"xl/workbook.xml").Descendants().Where(e=>e.Name.LocalName=="sheet");
                var rels=Meta(zip,"xl/_rels/workbook.xml.rels").Elements()
                    .Where(x=>((string)x.Attribute("Type")??"").EndsWith("/worksheet",StringComparison.Ordinal)
                        && String.IsNullOrEmpty((string)x.Attribute("TargetMode")))
                    .ToDictionary(x=>(string)x.Attribute("Id"),x=>(string)x.Attribute("Target"));
                var strings=new List<string>();
                var sst=zip.GetEntry("xl/sharedStrings.xml");
                if(sst!=null)using(var xr=Xml(sst)){
                    while(xr.Read())if(xr.NodeType==XmlNodeType.Element && xr.LocalName=="si"){
                        if(strings.Count>=MaxCells)throw new InvalidDataException("共享文本太多");
                        using(var sub=xr.ReadSubtree()) strings.Add(TextOf(XElement.Load(sub)));
                    }
                }
                var read=new HashSet<string>(StringComparer.Ordinal);
                foreach(var sh in sheets){
                    var id=sh.Attributes().FirstOrDefault(a=>a.Name.LocalName=="id");
                    string target;
                    if(id==null||!rels.TryGetValue(id.Value,out target))continue;
                    if(target==null||target.Contains("..")||target.Contains(":"))throw new InvalidDataException("无效工作表路径");
                    string part=target.StartsWith("/")?target.TrimStart('/'):"xl/"+target.TrimStart('.','/');
                    if(!part.StartsWith("xl/worksheets/") || !read.Add(part)) continue;
                    var cells=new Dictionary<long,string>();
                    using(var reader=Xml(zip.GetEntry(part))) {
                        while(reader.Read()) {
                            if(reader.NodeType!=XmlNodeType.Element || reader.LocalName!="c")continue;
                            long position=Position(reader.GetAttribute("r"));
                            if(position==0)continue;
                            string value;
                            using(var sub=reader.ReadSubtree()) value=Value(XElement.Load(sub),strings);
                            if(String.IsNullOrWhiteSpace(value) || value.Length>512)continue;
                            if(cells.Count>=MaxCells)throw new InvalidDataException("单表超过 25 万个单元格");
                            cells[position]=value;
                        }
                    }
                    emit((string)sh.Attribute("name")??"",cells);
                }
            }
        }
    }
}
