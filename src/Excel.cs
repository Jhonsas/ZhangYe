using System;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using System.IO.Compression;
using System.Globalization;
using System.Xml.Linq;
using System.Xml;
using System.Text.RegularExpressions;

public class ExcelBook:IDisposable {
    static XNamespace n="http://schemas.openxmlformats.org/spreadsheetml/2006/main", rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships", pack="http://schemas.openxmlformats.org/package/2006/relationships";
    static CultureInfo inv=CultureInfo.InvariantCulture;
    ZipArchive zip;
    public List<string> Names=new List<string>();List<string> paths=new List<string>();string[] shared;bool mac;
    XDocument Read(string path){
        var e=zip.GetEntry(path);
        if(e==null||e.Length>64000000)throw new Exception("工作簿格式不支持或单表过大。请用 Excel 另存为标准 .xlsx 文件。");
        using(var f=e.Open())using(var reader=XmlReader.Create(f,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=64000000}))return XDocument.Load(reader);
    }
    public ExcelBook(string path){
        zip=ZipFile.OpenRead(path);
        try{
            var wb=Read("xl/workbook.xml");var refs=Read("xl/_rels/workbook.xml.rels").Root.Elements().ToDictionary(x=>(string)x.Attribute("Id"),x=>(string)x.Attribute("Target"));
            mac=(bool?)wb.Root.Elements(n+"workbookPr").Attributes("date1904").FirstOrDefault()??false;
            foreach(var s in wb.Descendants(n+"sheet")){
                var p=refs[(string)s.Attribute(rel+"id")];
                Names.Add((string)s.Attribute("name"));paths.Add(p.StartsWith("/")?p.TrimStart('/'):"xl/"+p);
            }
            if(Names.Count==0)throw new Exception("找不到普通 Excel 工作表。");
            if(zip.GetEntry("xl/sharedStrings.xml")!=null)shared=Read("xl/sharedStrings.xml").Root.Elements(n+"si").Select(Text).ToArray();
        }catch{Dispose();throw;}
    }
    static string Text(XElement c){return string.Concat(c.Descendants(n+"t").Select(x=>x.Value));}
    string Val(XElement c){
        string t=(string)c.Attribute("t"),v=(string)c.Element(n+"v")??"";
        if(t=="s")return shared[int.Parse(v)];
        if(t=="inlineStr")return Text(c);
        if(c.Element(n+"f")!=null && v=="")return "#公式无缓存";
        return v;
    }
    public List<Entry> Import(int ix,Sheet sheet){
        string[] header=sheet.Header.Concat(sheet.Extra).ToArray(),cols=null;var items=new List<Entry>();int line=0;
        foreach(var row in Read(paths[ix]).Descendants(n+"row")){
            line=(int?)row.Attribute("r")??line+1;
            var map=row.Elements(n+"c").ToDictionary(x=>Regex.Replace((string)x.Attribute("r"),"[0-9]",""),Val);
            if(cols==null){
                var names=map.ToDictionary(x=>x.Key,x=>Regex.Replace(x.Value,@"\s|[（(]元[）)]",""));
                if(sheet.Header.All(h=>names.ContainsValue(h))){
                    if(header.Any(h=>names.Values.Count(y=>y==h)>1))throw new Exception("同一行有重复表头，请每个工作表只放一张表。");
                    cols=header.Select(h=>names.FirstOrDefault(p=>p.Value==h).Key??"_").ToArray();
                }
                continue;
            }
            string[] a=cols.Select(k=>map.ContainsKey(k)?map[k].Trim():"").ToArray();
            if(a.All(string.IsNullOrEmpty)||a.SequenceEqual(header))continue;
            if(a.Take(sheet.Trip?5:2).Any(v=>Regex.IsMatch(v,@"^\s*(合计|小计|总计|本月合计|本年合计)\s*[:：]?$")) && (a[0]==""||a[0].Contains("计")))continue;
            try{
                if(a.Any(v=>v=="#公式无缓存"))throw new Exception("请先用 Excel 计算公式并保存。");
                if(a[0]=="")throw new Exception("日期为空，合并单元格请先填充日期。");
                double num;
                if(double.TryParse(a[0],NumberStyles.Float,inv,out num)&&num>=1&&num<2957000)a[0]=DateTime.FromOADate(num+(mac?1462:0)).ToString("yyyy-MM-dd",inv);
                if(sheet.Trip&&double.TryParse(a[1],NumberStyles.Float,inv,out num)&&num>=0&&num<1)a[1]=DateTime.FromOADate(num).AddMilliseconds(500).ToString("HH:mm:ss",inv).ReplaceEndSeconds();
                string[] expressions={"",""};
                for(int i=0;i<2;i++){
                    int k=(sheet.Trip?5:2)+i;
                    decimal value;
                    if(decimal.TryParse(a[k],NumberStyles.Float,inv,out value)){
                        decimal rounded=decimal.Round(value,2,MidpointRounding.AwayFromZero);
                        if(Math.Abs(rounded-value)>0.0000001m||value<0)throw new Exception("金额不能为负数或超过两位小数。");
                        a[k]=rounded.ToString("0.00",inv);
                        var cell=row.Elements(n+"c").FirstOrDefault(x=>(string)x.Attribute("r")==cols[k]+line);
                        if(cell!=null&&cell.Element(n+"f")!=null){
                            var expr=(string)cell.Element(n+"f");
                            if(expr!=null&&expr.StartsWith("ROUND(")&&expr.EndsWith(",2)"))expr=expr.Substring(6,expr.Length-9);
                            if(!string.IsNullOrEmpty(expr)&&Regex.IsMatch(expr,@"^[\d\.\+\-\*\/\(\) ]+$")){
                                if(Calc.Eval(expr)!=rounded)throw new Exception("公式与计算值不一致，请重新计算并保存。");
                                expressions[i]=Calc.Normalize(expr);
                            }
                        }
                    }
                }
                Entry item=Entry.Parse(a,sheet.Trip);if(expressions[0]!="")item.InCalc=expressions[0];if(expressions[1]!="")item.OutCalc=expressions[1];
                item.Extras(sheet.Extra,a.Skip(sheet.Header.Length));
                items.Add(item);
            }catch(Exception ex){throw new Exception("第 "+line+" 行无法导入。"+ex.Message+"\n此次没有写入数据。");}
        }
        if(cols==null)throw new Exception("找不到所需表头，请检查所选工作表。\n"+string.Join("   ",header));
        if(items.Count==0)throw new Exception("表中没有可导入的记录。");
        return items;
    }
    public void Dispose(){zip.Dispose();}
    static void Put(ZipArchive z,string path,XElement root){using(var f=z.CreateEntry(path).Open())root.Save(f,SaveOptions.DisableFormatting);}
    static XElement Link(string id,string kind,string target){return new XElement(pack+"Relationship",new XAttribute("Id",id),new XAttribute("Type",rel.NamespaceName+"/"+kind),new XAttribute("Target",target));}
    static XElement Cell(int row,int col,string value,int style,bool number){
        var c=new XElement(n+"c",new XAttribute("r",((char)(65+col)).ToString()+row),new XAttribute("s",style));
        if(number&&value!="")c.Add(new XElement(n+"v",value.Replace(",","")));
        else c.Add(new XAttribute("t","inlineStr"),new XElement(n+"is",new XElement(n+"t",new XAttribute(XNamespace.Xml+"space","preserve"),value)));
        return c;
    }
    public static void Export(Book b,string path,Sheet single=null,List<Entry> selected=null){
        string tmp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
        try{
        using(var z=ZipFile.Open(tmp,ZipArchiveMode.Create)){
            XNamespace ct="http://schemas.openxmlformats.org/package/2006/content-types";
            string m="application/vnd.openxmlformats-officedocument.spreadsheetml.";
            var types=new XElement(ct+"Types",new XElement(ct+"Default",new XAttribute("Extension","rels"),new XAttribute("ContentType","application/vnd.openxmlformats-package.relationships+xml")),new XElement(ct+"Default",new XAttribute("Extension","xml"),new XAttribute("ContentType","application/xml")),new XElement(ct+"Override",new XAttribute("PartName","/xl/workbook.xml"),new XAttribute("ContentType",m+"sheet.main+xml")),new XElement(ct+"Override",new XAttribute("PartName","/xl/styles.xml"),new XAttribute("ContentType",m+"styles+xml")));
            Put(z,"_rels/.rels",new XElement(pack+"Relationships",Link("r1","officeDocument","xl/workbook.xml")));
            var sheets=new XElement(n+"sheets");var refs=new XElement(pack+"Relationships",Link("sty","styles","styles.xml"));int i=0;
            var targets=single==null?b.Sheets().Concat(new[]{new Sheet{Name="账户核对",Id=-1}}):new[]{single}.AsEnumerable();
            foreach(var s in targets){
                bool audit=s.Id==-1;
                var records=audit?null:(single!=null && selected!=null?selected:b.Rows(s).AsEnumerable().Reverse().ToList());
                bool hasFiles=!audit && records.Any(r=>r.Files.Count>0);
                string fileLabel="附件文件名";
                while(s.Order.Contains(fileLabel))fileLabel+="清单";
                var hh=audit?new[]{"余额记录日期","微信","支付宝","银行卡","账户合计","说明"}:s.Order.Concat(hasFiles?new[]{fileLabel,"联动编号"}:new[]{"联动编号"}).ToArray();
                i++;string file="worksheets/sheet"+i+".xml";
                sheets.Add(new XElement(n+"sheet",new XAttribute("name",s.Name),new XAttribute("sheetId",i),new XAttribute(rel+"id","r"+i)));
                refs.Add(Link("r"+i,"worksheet",file));types.Add(new XElement(ct+"Override",new XAttribute("PartName","/xl/"+file),new XAttribute("ContentType",m+"worksheet+xml")));
                var cols=new XElement(n+"cols");int k=0;
                foreach(var h in hh){k++;cols.Add(new XElement(n+"col",new XAttribute("min",k),new XAttribute("max",k),new XAttribute("width",h==fileLabel?45:h=="联动编号"?38:h=="表名"||h=="余额记录日期"?28:h=="内容"?42:h=="备注"?30:h=="时间"?15:h=="出发地"||h=="目的地"?22:18),new XAttribute("customWidth",1)));}
                var data=new XElement(n+"sheetData"); int j=1;
                data.Add(new XElement(n+"row",new XAttribute("r",1),new XAttribute("ht",28),new XAttribute("customHeight",1),hh.Select((h,c)=>Cell(1,c,h,1,false))));
                if(audit){
                    foreach(var rec in b.History()){
                        j++;var line=new XElement(n+"row",new XAttribute("r",j),Cell(j,0,rec[0],0,false));
                        decimal sum=0;for(int k2=1;k2<=3;k2++){decimal v=decimal.Parse(rec[k2],inv)/100;sum+=v;line.Add(Cell(j,k2,v.ToString("F2",inv),2,true));}
                        line.Add(Cell(j,4,sum.ToString("F2",inv),2,true));line.Add(Cell(j,5,"手动更新",0,false));data.Add(line);
                    }
                    j+=2;data.Add(new XElement(n+"row",new XAttribute("r",j),new[]{"表名","收入","支出","结余","纳入对账"}.Select((v,k2)=>Cell(j,k2,v,1,false))));
                    foreach(var sh in b.Sheets()){
                        j++;var list=b.Rows(sh);decimal inc=list.Sum(x=>(decimal)x.Plus)/100,exp=list.Sum(x=>(decimal)x.Minus)/100;
                        var line=new XElement(n+"row",new XAttribute("r",j),Cell(j,0,sh.Name,0,false),Cell(j,1,inc.ToString("F2",inv),2,true),Cell(j,2,exp.ToString("F2",inv),3,true),Cell(j,3,(inc-exp).ToString("F2",inv),0,true),Cell(j,4,sh.InTotal?"是":"否",0,false));
                        data.Add(line);
                    }
                }else foreach(var t in records){
                    j++;if(j>1048576)throw new Exception("超过 Excel 单表行数限制。");
                    var row=new XElement(n+"row",new XAttribute("r",j),new XAttribute("ht",23),new XAttribute("customHeight",1));var a=t.Full(s).Concat(hasFiles?new[]{t.FileList,t.Link}:new[]{t.Link}).ToArray();
                    for(int c=0;c<hh.Length;c++){
                        bool inc=hh[c]=="收入",exp=hh[c]=="支出";
                        var cell=Cell(j,c,a[c],inc?2:exp?3:0,inc||exp);
                        string calc=inc?t.InCalc:exp?t.OutCalc:"";
                        if(calc!=""&&cell.Element(n+"v")!=null)cell.AddFirst(new XElement(n+"f","ROUND("+Calc.Normalize(calc)+",2)"));
                        row.Add(cell);
                    }data.Add(row);
                }
                var views=XElement.Parse("<sheetViews xmlns='"+n+"'><sheetView workbookViewId='0'><pane ySplit='1' topLeftCell='A2' activePane='bottomLeft' state='frozen'/></sheetView></sheetViews>");
                Put(z,"xl/"+file,new XElement(n+"worksheet",views,cols,data,audit?null:new XElement(n+"autoFilter",new XAttribute("ref","A1:"+((char)(64+hh.Length))+j))));
            }
            Put(z,"[Content_Types].xml",types);Put(z,"xl/_rels/workbook.xml.rels",refs);Put(z,"xl/workbook.xml",new XElement(n+"workbook",new XAttribute(XNamespace.Xmlns+"r",rel),sheets));
            Put(z,"xl/styles.xml",XElement.Parse(@"<styleSheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>
<fonts count='4'><font><sz val='11'/><name val='Microsoft YaHei'/></font><font><b/><color rgb='FFFFFFFF'/><sz val='11'/><name val='Microsoft YaHei'/></font><font><color rgb='FF007765'/><sz val='11'/></font><font><color rgb='FFB64630'/><sz val='11'/></font></fonts>
<fills count='3'><fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill><fill><patternFill patternType='solid'><fgColor rgb='FF155950'/><bgColor indexed='64'/></patternFill></fill></fills>
<borders count='1'><border/></borders><cellStyleXfs count='1'><xf numFmtId='0' fontId='0' fillId='0' borderId='0'/></cellStyleXfs>
<cellXfs count='4'><xf numFmtId='0' fontId='0' fillId='0' borderId='0' xfId='0'/><xf numFmtId='0' fontId='1' fillId='2' borderId='0' xfId='0' applyFill='1' applyFont='1' applyAlignment='1'><alignment horizontal='center' vertical='center'/></xf><xf numFmtId='4' fontId='2' fillId='0' borderId='0' xfId='0' applyNumberFormat='1' applyFont='1'/><xf numFmtId='4' fontId='3' fillId='0' borderId='0' xfId='0' applyNumberFormat='1' applyFont='1'/></cellXfs><cellStyles count='1'><cellStyle name='Normal' xfId='0' builtinId='0'/></cellStyles></styleSheet>"));
        }
        if(File.Exists(path))File.Replace(tmp,path,null);else File.Move(tmp,path);
        }finally{if(File.Exists(tmp))File.Delete(tmp);}
    }
}
static class TimeText{public static string ReplaceEndSeconds(this string s){return s.EndsWith(":00")?s.Substring(0,5):s;}}
