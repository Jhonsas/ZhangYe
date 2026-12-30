using System;
using System.Collections.Generic;
using System.Linq;
using System.Globalization;
using System.Runtime.InteropServices;
using System.IO;

public class Sheet {
    public long Id; public string Name; public bool Trip, InTotal; public string Layout="";
    public string[] Order {get{var fields=Layout==""?Header:Layout.Split('|');
        // Keep existing trip notes in their original custom field. Older workbooks need no note column.
        return Trip&&!fields.Contains("备注")?fields.Concat(new[]{"备注"}).ToArray():fields;}}
    public string[] Extra {get{return Order.Except(Header).ToArray();}}
    public string Kind {get{return Trip?"车费记录":"收支记录";}}
    public override string ToString(){return Name;}
    public string[] Header { get { return (Trip?"日期 时间 出发地 目的地 内容 收入 支出":"日期 内容 收入 支出 备注").Split(' '); } }
}
public class Entry {
    public long Id;
    public readonly List<Attachment> Files=new List<Attachment>();
    public List<Attachment> Pending;
    public string FileList {
        get {
            var names=new System.Text.StringBuilder();
            foreach(var file in Files){
                if(names.Length+file.Name.Length>32600)return names+" …（共 "+Files.Count+" 个附件）";
                if(names.Length>0)names.Append("、");
                names.Append(file.Name);
            }
            return names.ToString();
        }
    }
    public string Day {get;set;} public string When {get;set;}
    public string Start {get;set;} public string End {get;set;}
    public string Note {get;set;} public string Memo {get;set;}
    public long Plus, Minus;
    public string InCalc="",OutCalc="",Link="",Data="";
    public string[] Fields {get;set;}
    public string Badge {get;set;}
    public string[] Full(Sheet s){
        var a=Values(s.Trip); var h=s.Header;
        var map=ExtraValues();
        return s.Order.Select(x=>h.Contains(x)?a[Array.IndexOf(h,x)]:map.ContainsKey(x)?map[x]:"").ToArray();
    }
    public Dictionary<string,string> ExtraValues(){
        var parts=Data.Split((char)31); var map=new Dictionary<string,string>();
        for(int i=0;i+1<parts.Length;i+=2)map[parts[i]]=parts[i+1];
        return map;
    }
    public void Extras(IEnumerable<string> fields,IEnumerable<string> values){
        Data=string.Join("\u001f",fields.Zip(values,(k,v)=>new[]{k,v}).SelectMany(p=>p));
    }
    public string Match(Sheet s){return string.Join("\u001f",Full(s));}
    public static long Amount(string raw,out string exp){
        exp="";string v=raw.Trim();
        if(v==""||v=="-"||v=="—")return 0;
        if(v.IndexOfAny("=+-*/()×÷（）".ToCharArray())<0)return Cash(v);
        exp=Calc.Normalize(v);
        decimal d=Calc.Eval(exp);
        if(d<=0||d>999999999999m)throw new Exception("算式结果应为正数，最多 12 位整数。");
        return (long)(d*100m);
    }
    public string Income {get{return Plus==0?"":(Plus/100m).ToString("N2",CultureInfo.InvariantCulture);}}
    public string Expense {get{return Minus==0?"":(Minus/100m).ToString("N2",CultureInfo.InvariantCulture);}}
    public string[] Values(bool trip){return trip?new[]{Day,When,Start,End,Note,Income,Expense}:new[]{Day,Note,Income,Expense,Memo};}
    public string Key(bool trip){return string.Join("\u001f",Values(trip));}
    public static long Cash(string raw){
        string s=raw.Trim().Replace("¥","").Replace("￥","").Trim();
        if(s==""||s=="-"||s=="—")return 0;
        if(!System.Text.RegularExpressions.Regex.IsMatch(s,@"^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$"))throw new Exception("请检查金额格式，收入和支出分列填写正数。");
        decimal d=decimal.Parse(s,CultureInfo.InvariantCulture);
        if(d>999999999999m||d!=decimal.Round(d,2))throw new Exception("金额最多 12 位整数、2 位小数。");
        return (long)(d*100);
    }
    public static Entry Parse(string[] a,bool trip){
        var r=new Entry(); DateTime dt;
        if(!DateTime.TryParseExact(a[0].Trim(),new[]{"yyyy-M-d","yyyy/M/d","yyyy.M.d","yyyy年M月d日","yyyyMMdd","yyyy-M-d H:mm:ss","yyyy/M/d H:mm:ss","yyyy-MM-ddTHH:mm:ss"},CultureInfo.InvariantCulture,DateTimeStyles.AllowWhiteSpaces,out dt))
            throw new Exception("请填写有效日期，格式为 YYYY-MM-DD。");
        r.Day=dt.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
        r.When=trip?a[1].Trim():"";r.Start=trip?a[2].Trim():"";r.End=trip?a[3].Trim():"";
        r.Note=a[trip?4:1].Trim();r.Memo=trip?"":a[4].Trim();
        r.Plus=Amount(a[trip?5:2],out r.InCalc); r.Minus=Amount(a[trip?6:3],out r.OutCalc);
        if(r.Plus==0 && r.Minus==0)throw new Exception("收入或支出至少填写一项大于零的金额。");
        foreach(var v in a){if(v.Length>32767)throw new Exception("单项内容过长。");System.Xml.XmlConvert.VerifyXmlChars(v);}
        return r;
    }
}
public partial class Book : IDisposable {
    const string lib="winsqlite3.dll";
    [DllImport(lib,CharSet=CharSet.Unicode,ExactSpelling=true)] static extern int sqlite3_open16(string name,out IntPtr db);
    [DllImport(lib,CharSet=CharSet.Unicode,ExactSpelling=true)] static extern int sqlite3_prepare16_v2(IntPtr db,string sql,int n,out IntPtr st, IntPtr tail);
    [DllImport(lib)] static extern int sqlite3_step(IntPtr st);
    [DllImport(lib)] static extern int sqlite3_finalize(IntPtr st);
    [DllImport(lib)] static extern int sqlite3_column_count(IntPtr st);
    [DllImport(lib)] static extern IntPtr sqlite3_column_text16(IntPtr st,int n);
    [DllImport(lib)] static extern IntPtr sqlite3_errmsg16(IntPtr db);
    [DllImport(lib)] static extern int sqlite3_close(IntPtr db);
    IntPtr db; public readonly string FileName;
    static string Q(string s){return "'"+s.Replace("'","''")+"'";}
    Exception Error(){return new IOException("数据库操作失败，请检查剩余空间和文件权限。\n"+Marshal.PtrToStringUni(sqlite3_errmsg16(db)));}
    List<string[]> Run(string sql){
        var rows=new List<string[]>(); IntPtr st;
        if(sqlite3_prepare16_v2(db,sql,-1,out st,IntPtr.Zero)!=0)throw Error();
        try{
            int c;
            while((c=sqlite3_step(st))==100){
                var a=new string[sqlite3_column_count(st)];
                for(int i=0;i<a.Length;i++)a[i]=Marshal.PtrToStringUni(sqlite3_column_text16(st,i))??"";
                rows.Add(a);
            }
            if(c!=101)throw Error();
        }finally{sqlite3_finalize(st);}
        return rows;
    }
    public void Atomic(Action a){Run("BEGIN IMMEDIATE");try{a();Run("COMMIT");}catch{try{Run("ROLLBACK");}catch{}throw;}}
    public Book(string file){
        FileName=file;
        if(sqlite3_open16(file,out db)!=0)throw new IOException("无法打开本地账本，请检查目录权限。");
        Run("PRAGMA foreign_keys=ON");
        Atomic(delegate{
            Run("CREATE TABLE IF NOT EXISTS sheets(id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT UNIQUE NOT NULL,trip INTEGER,layout TEXT DEFAULT '',included INTEGER DEFAULT 0)");
            Run("CREATE TABLE IF NOT EXISTS entries(id INTEGER PRIMARY KEY AUTOINCREMENT,sheet INTEGER NOT NULL REFERENCES sheets(id),day TEXT,tm TEXT,origin TEXT,dest TEXT,note TEXT,plus INTEGER,minus INTEGER,memo TEXT,fx1 TEXT,fx2 TEXT,link TEXT,extra TEXT)");
            Run("CREATE INDEX IF NOT EXISTS bySheet ON entries(sheet,day)");
            Run("CREATE TABLE IF NOT EXISTS balances(id INTEGER PRIMARY KEY, stamp TEXT,wx INTEGER,ali INTEGER,bank INTEGER)");
            InitAttachments();
            if(Sheets().Count==0){Add("日常收支",false);Add("出行记录",true);Run("UPDATE sheets SET included=1 WHERE trip=0");}
        });
    }
    public List<Sheet> Sheets(){return Run("SELECT id,name,trip,layout,included FROM sheets ORDER BY id").Select(x=>new Sheet{Id=long.Parse(x[0]),Name=x[1],Trip=x[2]=="1",Layout=x[3],InTotal=x[4]=="1"}).ToList();}
    string Check(string name,long except){
        name=name.Trim();
        if(name=="账户核对"||name.Length==0||name.Length>31||name.IndexOfAny("[]:*?/\\".ToCharArray())>=0||name.StartsWith("'")||name.EndsWith("'")||name.Any(char.IsControl)||name.Equals("History",StringComparison.OrdinalIgnoreCase))throw new Exception("表名请用 1 至 31 个字，避免使用 [ ] : * ? / \\ 等 Excel 保留字符。");
        if(Sheets().Any(s=>s.Id!=except && string.Equals(s.Name,name,StringComparison.OrdinalIgnoreCase)))throw new Exception("已有同名表格，请换一个名称。");
        return Q(name);
    }
    public void Add(string name,bool trip){Run("INSERT INTO sheets(name,trip) VALUES("+Check(name,0)+","+(trip?1:0)+")");}
    public void Rename(Sheet s,string name){Run("UPDATE sheets SET name="+Check(name,s.Id)+" WHERE id="+s.Id);}
    public void Drop(Sheet s){if(Sheets().Count<=1||Rows(s).Count!=0)throw new Exception("只允许删除空表，并且至少保留一张表。");Run("DELETE FROM sheets WHERE id="+s.Id);}
    public List<Entry> Rows(Sheet s){
        var rows=Run("SELECT id,day,tm,origin,dest,note,plus,minus,memo,fx1,fx2,link,extra FROM entries WHERE sheet="+s.Id+" ORDER BY day DESC,tm DESC,id DESC").Select(x=>new Entry{Id=long.Parse(x[0]),Day=x[1],When=x[2],Start=x[3],End=x[4],Note=x[5],Plus=long.Parse(x[6]),Minus=long.Parse(x[7]),Memo=x[8],InCalc=x[9],OutCalc=x[10],Link=x[11],Data=x[12]}).ToList();
        LoadFiles(s,rows);return rows;
    }
    void Write(Sheet s,Entry r){
        string v=string.Join(",",new[]{Q(r.Day),Q(r.When),Q(r.Start),Q(r.End),Q(r.Note),r.Plus.ToString(),r.Minus.ToString(),Q(r.Memo),Q(r.InCalc),Q(r.OutCalc),Q(r.Link),Q(r.Data)});
        if(r.Id==0)Run("INSERT INTO entries(sheet,day,tm,origin,dest,note,plus,minus,memo,fx1,fx2,link,extra) VALUES("+s.Id+","+v+")");
        else Run("UPDATE entries SET day="+Q(r.Day)+",tm="+Q(r.When)+",origin="+Q(r.Start)+",dest="+Q(r.End)+",note="+Q(r.Note)+",plus="+r.Plus+",minus="+r.Minus+",memo="+Q(r.Memo)+",fx1="+Q(r.InCalc)+",fx2="+Q(r.OutCalc)+",link="+Q(r.Link)+",extra="+Q(r.Data)+" WHERE sheet="+s.Id+" AND id="+r.Id);
        if(r.Pending!=null)SyncFiles(r.Id==0?sqlite3_last_insert_rowid(db):r.Id,r.Pending);
    }
    public void Configure(Sheet s,string[] columns,bool included){
        if(columns.Length>(s.Trip?23:22)||columns.Any(c=>string.IsNullOrWhiteSpace(c)||c.Length>30||c.Any(char.IsControl)||c.Contains("|")||c=="联动编号"||c=="收入算式"||c=="支出算式")||columns.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=columns.Length||s.Header.Except(columns).Any())throw new Exception("须保留模板字段，列名不可重复或为空，最多 22 列。");
        if(s.Trip&&included)throw new Exception("预付车费独立核算。");
        foreach(var field in s.Extra.Except(columns))if(Rows(s).Any(r=>{var d=r.ExtraValues();return d.ContainsKey(field)&&d[field]!="";}))throw new Exception(field+" 中仍有数据，请先备份并清空该列。");
        Run("UPDATE sheets SET layout="+Q(string.Join("|",columns))+",included="+(included?1:0)+" WHERE id="+s.Id);
    }
    public void Snapshot(string date,long wx,long ali,long bank){
        Run("INSERT INTO balances(stamp,wx,ali,bank) VALUES("+Q(date)+","+wx+","+ali+","+bank+")");
    }
    public List<string[]> History(){return Run("SELECT stamp,wx,ali,bank FROM balances ORDER BY id DESC");}
    public void Save(Sheet s,Entry r){
        if(r.Link!=""){
            if(r.Id==0||Run("SELECT id FROM entries WHERE link="+Q(r.Link)).Count!=2)throw new Exception("请检查关联记录。");
            long amount=s.Trip?r.Plus:r.Minus;
            if(amount<=0||(s.Trip?r.Minus:r.Plus)!=0)throw new Exception("已关联的车费须保留单向金额。");
            Run("UPDATE entries SET day="+Q(r.Day)+","+(s.Trip?"minus":"plus")+"="+amount+","+(s.Trip?"fx2":"fx1")+"="+Q(s.Trip?r.InCalc:r.OutCalc)+" WHERE link="+Q(r.Link)+" AND id<>"+r.Id);
        }
        Write(s,r);
    }
    public void Advance(Sheet s,Entry r,Sheet trip,string time){
        if(s.Trip||!trip.Trip||r.Plus!=0||r.Minus<=0||r.Id!=0)throw new Exception("请从经费表填写一笔预支支出。");
        string token=Guid.NewGuid().ToString("N");
        r.Link=token;
        Entry peer=new Entry{Day=r.Day,When=time,Start="",End="",Memo="",Note="预付车费",Plus=r.Minus,InCalc=r.OutCalc,Link=token};
        Atomic(()=>{Write(s,r);Write(trip,peer);});
    }
    public void Delete(Sheet s,Entry r){Run("DELETE FROM entries WHERE "+(r.Link==""?"sheet="+s.Id+" AND id="+r.Id:"link="+Q(r.Link)));}
    public void Unlink(Entry r){if(r.Link!="")Run("UPDATE entries SET link='' WHERE link="+Q(r.Link));}
    public static List<Entry> NewRows(Sheet s,List<Entry> existing,List<Entry> import){
        var seen=existing.GroupBy(r=>r.Match(s)).ToDictionary(g=>g.Key,g=>g.Count());
        return import.Where(r=>{string k=r.Match(s);if(!seen.ContainsKey(k)||seen[k]==0)return true;seen[k]--;return false;}).ToList();
    }
    public void Backup(string path){
        Run("BEGIN IMMEDIATE");try{File.Copy(FileName,path,false);}finally{Run("ROLLBACK");}
    }
    public void Dispose(){if(db!=IntPtr.Zero)sqlite3_close(db);db=IntPtr.Zero;}
}

public class Calc {
    string text;int pos;
    public static string Normalize(string v){
        v=v.Trim().Replace('×','*').Replace('÷','/').Replace('（','(').Replace('）',')').Replace(" ","");
        if(v.StartsWith("="))v=v.Substring(1);
        if(v.Length>200||v==""||v.Any(c=>"0123456789.+-*/()".IndexOf(c)<0))throw new Exception("仅支持数字、小数点、括号和加减乘除。");
        return v;
    }
    public static decimal Eval(string x){
        var c=new Calc{text=Normalize(x)};
        var d=c.Sum();if(c.pos!=c.text.Length)throw new Exception("请检查金额算式。");
        return decimal.Round(d,2,MidpointRounding.AwayFromZero);
    }
    bool Take(char a){if(pos<text.Length&&text[pos]==a){pos++;return true;}return false;}
    decimal Sum(){decimal x=Term();while(true){if(Take('+'))x+=Term();else if(Take('-'))x-=Term();else return x;}}
    decimal Term(){decimal x=Atom();while(true){if(Take('*'))x*=Atom();else if(Take('/'))x/=Atom();else return x;}}
    decimal Atom(){
        if(Take('-'))return -Atom();if(Take('+'))return Atom();
        if(Take('(')){var r=Sum();if(!Take(')'))throw new Exception("缺少右括号。");return r;}
        int b=pos;while(pos<text.Length&&"0123456789.".IndexOf(text[pos])>=0)pos++;
        decimal v;if(!decimal.TryParse(text.Substring(b,pos-b),NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out v))throw new Exception("金额算式格式有误。");
        return v;
    }
}
