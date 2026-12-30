using System;
using System.IO;
using System.Linq;

public partial class Ledger {
    // Separate folders keep backups and data independent across launch modes.
    static Book OpenLedger(string root,bool demo){
        if(string.IsNullOrWhiteSpace(root))throw new IOException("无法找到本机应用数据目录。");
        string dir=Path.Combine(root,"ZhangYeCommunity",demo?"Demo":"Main");
        Directory.CreateDirectory(dir);
        string path=Path.Combine(dir,"ledger.sqlite");
        if(demo && !File.Exists(path)){
            string tmp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
            try{
                using(var sample=new Book(tmp))CreateSample(sample);
                File.Move(tmp,path);
            }finally{if(File.Exists(tmp))File.Delete(tmp);}
        }
        return new Book(path);
    }

    // Fictional craft fair. Created once, only on explicit --demo startup.
    static void CreateSample(Book b){
        var cash=b.Sheets().First(s=>!s.Trip);
        var travel=b.Sheets().First(s=>s.Trip);
        b.Rename(cash,"示例 · 星屿市集");
        b.Rename(travel,"示例 · 布展出行");
        b.Atomic(()=>{
            b.Save(cash,Entry.Parse(new[]{"2030-04-02","手作摊位启动金","1786.35","","虚构示例"},false));
            b.Save(cash,Entry.Parse(new[]{"2030-04-03","彩纸与丝带","","12.75*3","三套包装材料"},false));
            b.Save(cash,Entry.Parse(new[]{"2030-04-06","陶艺小铺销售","326.72","","市集首日"},false));
            b.Save(cash,Entry.Parse(new[]{"2030-04-07","折叠展示架租金","","67.45","周末市集"},false));
        });
        b.Advance(cash,Entry.Parse(new[]{"2030-04-04","布展预付款","","145.83","运送展品"},false),travel,"08:15");
        b.Save(travel,Entry.Parse(new[]{"2030-04-05","09:12","星屿工坊","云朵广场","摊位布展","","46.32"},true));
        b.Save(travel,Entry.Parse(new[]{"2030-04-07","17:40","云朵广场","星屿工坊","展品返程","","51.76"},true));
        var balance=b.Rows(cash).Sum(x=>x.Plus-x.Minus);
        b.Snapshot("2030-04-07",32417,45238,balance-32417-45238);
    }
}
