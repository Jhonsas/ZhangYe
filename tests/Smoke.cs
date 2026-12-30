using System;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;

public partial class Ledger {
    static void Expect(bool condition,string message){
        if(!condition)throw new Exception(message);
    }
    static void Capture(Ledger ui,string path){
        ui.UpdateLayout();
        var root=(FrameworkElement)ui.Content;
        var bmp=new RenderTargetBitmap((int)root.ActualWidth,(int)root.ActualHeight,96,96,PixelFormats.Pbgra32);
        bmp.Render(root);
        var enc=new PngBitmapEncoder();
        enc.Frames.Add(BitmapFrame.Create(bmp));
        using(var f=File.Create(path))enc.Save(f);
    }
    static Ledger ShowTest(Book b){
        var ui=new Ledger(b){ShowInTaskbar=false,Left=-20000,Top=-20000,
            Width=1210,Height=800,WindowStartupLocation=WindowStartupLocation.Manual};
        ui.Show();ui.UpdateLayout();
        return ui;
    }
    [STAThread] public static int Main(string[] args){
        var temp=Path.Combine(Path.GetTempPath(),"ZhangYeTest-"+Guid.NewGuid().ToString("N"));
        try{
            var app=new Application{ShutdownMode=ShutdownMode.OnExplicitShutdown};
            string mainPath;
            using(var b=OpenLedger(temp,false)){
                mainPath=b.FileName;
                Expect(b.Sheets().Count==2 && b.Sheets().All(s=>b.Rows(s).Count==0),"Empty sheets");
                Expect(b.History().Count==0,"Empty history");
                var ui=ShowTest(b);
                foreach(Action show in new Action[]{ui.History,ui.BalanceDialog}){
                    ui.Dispatcher.BeginInvoke(new Action(()=>ui.OwnedWindows[0].DialogResult=false));show();
                }
                string blank=Path.Combine(temp,"blank.xlsx");ExcelBook.Export(b,blank);
                using(var f=new ExcelBook(blank))Expect(f.Names.Count==3,"Blank export");
                ui.Close();
            }
            using(var b=OpenLedger(temp,true)){
                Expect(b.FileName!=mainPath,"Independent demo");
                var ui=ShowTest(b);var s=b.Sheets().First(x=>!x.Trip);
                var rows=b.Rows(s);
                Expect(rows.Count==5 && b.Rows(b.Sheets().First(x=>x.Trip)).Count==3,"Demo records");
                Expect(rows.Sum(x=>x.Plus-x.Minus)==b.History().First().Skip(1).Sum(v=>long.Parse(v)),"Balances");
                if(args.Length==1)Capture(ui,Path.Combine(args[0],"overview.png"));
                ui.Select(s.Id);ui.UpdateLayout();
                var header=(Button)ui.table.Columns[0].Header;
                header.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                Expect(ui.table.Items.Cast<Entry>().First().Day==rows.Last().Day,"Ascending");
                header.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                Expect(ui.table.Items.Cast<Entry>().First().Day==rows.First().Day,"Descending");
                if(args.Length==1)Capture(ui,Path.Combine(args[0],"ledger.png"));
                var single=Path.Combine(temp,"one.xlsx");
                ExcelBook.Export(b,single,s,rows);
                using(var f=new ExcelBook(single)){
                    Expect(f.Names.Count==1 && f.Import(0,s).Select(x=>x.Match(s)).SequenceEqual(rows.Select(x=>x.Match(s))),"Excel roundtrip");
                }
                string file=Path.Combine(temp,"sample.txt");File.WriteAllText(file,"sample attachment");
                var item=rows.First();item.Pending=new System.Collections.Generic.List<Attachment>{Attachment.Local(file)};
                b.Atomic(()=>b.Save(s,item));
                var backup=Path.Combine(temp,"copy.sqlite");b.Backup(backup);
                using(var copy=new Book(backup)){
                    var restored=copy.Rows(s).First(x=>x.Id==item.Id);
                    var saved=Path.Combine(temp,"extracted.txt");
                    copy.Extract(restored.Files.Single(),saved);
                    Expect(File.ReadAllText(saved)==File.ReadAllText(file),"Attachment backup");
                }
                ui.Close();
            }
            using(var again=OpenLedger(temp,true))Expect(again.Sheets().Sum(s=>again.Rows(s).Count)==8,"No duplicate samples");
            using(var b=OpenLedger(temp,false))Expect(b.History().Count==0 && b.Sheets().Sum(s=>b.Rows(s).Count)==0,"Demo isolation");
            Console.WriteLine("PASS: blank startup, demo, sort, export, backup, attachments, isolation");
            return 0;
        }catch(Exception e){Console.Error.WriteLine(e);return 1;}
        finally{if(Directory.Exists(temp))Directory.Delete(temp,true);}
    }
}

