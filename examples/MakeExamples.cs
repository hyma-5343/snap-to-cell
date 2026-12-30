// Builds fictional fixtures locally. Never overwrites an existing file.
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Security;

static class MakeExamples
{
    const string Spreadsheet="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string Rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string Pkg="http://schemas.openxmlformats.org/package/2006/relationships";
    const string Part="application/vnd.openxmlformats-officedocument.spreadsheetml.";
    static readonly string[][] Rows = {
        new[]{"M8216","海盐饼干","128","756.48"},
        new[]{"A5037","桂花乌龙","64","1296.75"},
        new[]{"K3198","橙花汽水","96","836.25"}
    };
    static void Add(ZipArchive z,string path,string text) {
        using(var writer=new StreamWriter(z.CreateEntry(path).Open(),new UTF8Encoding(false)))writer.Write(text);
    }
    static string Inline(string address,string value) {
        return "<c r='"+address+"' t='inlineStr'><is><t>"+SecurityElement.Escape(value)+"</t></is></c>";
    }
    static void Workbook(string name,int row,int col,int variant) {
        string file=Path.Combine("examples",name+".xlsx");
        if(File.Exists(file))return;
        using(var stream=new FileStream(file,FileMode.CreateNew,FileAccess.Write))
        using(var z=new ZipArchive(stream,ZipArchiveMode.Create)){
            Add(z,"[Content_Types].xml",
                "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>"+
                "<Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/>"+
                "<Default Extension='xml' ContentType='application/xml'/>"+
                "<Override PartName='/xl/workbook.xml' ContentType='"+Part+"sheet.main+xml'/>"+
                "<Override PartName='/xl/sharedStrings.xml' ContentType='"+Part+"sharedStrings+xml'/>"+
                "<Override PartName='/xl/worksheets/sheet1.xml' ContentType='"+Part+"worksheet+xml'/>"+
                "<Override PartName='/xl/worksheets/sheet2.xml' ContentType='"+Part+"worksheet+xml'/></Types>");
            Add(z,"_rels/.rels","<Relationships xmlns='"+Pkg+"'><Relationship Id='rId1' Type='"+Rel+
                "/officeDocument' Target='xl/workbook.xml'/></Relationships>");
            Add(z,"xl/workbook.xml","<workbook xmlns='"+Spreadsheet+"' xmlns:r='"+Rel+"'><sheets>"+
                "<sheet name='摘要' sheetId='1' r:id='rId1'/><sheet name='到货明细' sheetId='2' r:id='rId2'/>"+
                "</sheets></workbook>");
            Add(z,"xl/_rels/workbook.xml.rels","<Relationships xmlns='"+Pkg+"'>"+
                "<Relationship Id='rId1' Type='"+Rel+"/worksheet' Target='worksheets/sheet1.xml'/>"+
                "<Relationship Id='rId2' Type='"+Rel+"/worksheet' Target='worksheets/sheet2.xml'/>"+
                "<Relationship Id='rId3' Type='"+Rel+"/sharedStrings' Target='sharedStrings.xml'/></Relationships>");
            var strings=new StringBuilder("<sst xmlns='"+Spreadsheet+"' count='3' uniqueCount='3'>");
            foreach(var item in Rows)strings.Append("<si><t>"+item[1]+"</t></si>");
            Add(z,"xl/sharedStrings.xml",strings.Append("</sst>").ToString());
            string start="<worksheet xmlns='"+Spreadsheet+"'><cols><col min='1' max='9' width='18' customWidth='1'/></cols><sheetData>";
            string end="</sheetData></worksheet>";
            Add(z,"xl/worksheets/sheet1.xml",start+"<row r='1'>"+Inline("A1","虚构样例")+"</row>"+end);
            var doc=new StringBuilder(start);
            var fields=new[]{"商品编号","名称","数量","金额"};
            var layout=variant==2?new[]{1,0,3,2}:new[]{0,1,2,3};
            for(int r=-1;r<Rows.Length;r++){
                doc.Append("<row r='"+(row+r)+"'>");
                for(int i=0;i<4;i++){
                    int j=layout[i];
                    string address=((char)('A'+col+i)).ToString()+(row+r);
                    if(r<0){doc.Append(Inline(address,fields[j]));continue;}
                    string val=Rows[r][j];
                    if(variant==1&&j==3&&r!=1)val=r==0?"768.48":"848.25";
                    if(j==0)doc.Append(Inline(address,val));
                    else if(j==1)doc.Append("<c r='"+address+"' t='s'><v>"+r+"</v></c>");
                    else doc.Append("<c r='"+address+"'><v>"+val+"</v></c>");
                }
                doc.Append("</row>");
            }
            Add(z,"xl/worksheets/sheet2.xml",doc.Append(end).ToString());
        }
    }
    static void Main(){
        Directory.CreateDirectory("examples");
        Workbook("deliveries",18,2,0);
        Workbook("draft",5,1,1);
        Workbook("reordered",11,2,2);
        string file=Path.Combine("examples","crop.png");
        if(File.Exists(file))return;
        using(var image=new Bitmap(736,156))
        using(var g=Graphics.FromImage(image))
        using(var pen=new Pen(Color.FromArgb(204,215,220)))
        using(var brush=new SolidBrush(Color.FromArgb(32,51,51)))
        using(var font=new Font("Microsoft YaHei",23,GraphicsUnit.Pixel))
        using(var style=new StringFormat {Alignment=StringAlignment.Center,LineAlignment=StringAlignment.Center}){
            g.Clear(Color.White);
            g.TextRenderingHint=System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
            for(int i=0;i<3;i++)for(int j=0;j<4;j++){
                var rect=new Rectangle(j*184,i*52,184,52);
                g.DrawRectangle(pen,rect);
                g.DrawString(Rows[i][j],font,brush,rect,style);
            }
            using(var f=new FileStream(file,FileMode.CreateNew,FileAccess.Write))image.Save(f,ImageFormat.Png);
        }
    }
}
