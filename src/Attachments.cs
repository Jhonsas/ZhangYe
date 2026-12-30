using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media.Imaging;
using Microsoft.Win32;

public sealed class Attachment {
    public long Id, Size;
    public string Name, Source;
    public static Attachment Local(string path){
        var file=new FileInfo(path);
        return new Attachment{Name=file.Name,Source=file.FullName,Size=file.Length};
    }
    public string DisplaySize {
        get {return Size<1024?Size+" B":Size<1048576?(Size/1024d).ToString("0.#")+" KB":(Size/1048576d).ToString("0.##")+" MB";}
    }
}

public partial class Book {
    [DllImport(lib)] static extern long sqlite3_last_insert_rowid(IntPtr db);
    [DllImport(lib)] static extern int sqlite3_bind_blob(IntPtr st,int index,byte[] bytes,int count,IntPtr destructor);
    [DllImport(lib)] static extern IntPtr sqlite3_column_blob(IntPtr st,int index);
    [DllImport(lib)] static extern int sqlite3_column_bytes(IntPtr st,int index);
    [DllImport(lib)] static extern int sqlite3_reset(IntPtr st);
    const int Chunk=512*1024;
    void InitAttachments(){
        Run("CREATE TABLE IF NOT EXISTS attachments(id INTEGER PRIMARY KEY AUTOINCREMENT,entry INTEGER NOT NULL REFERENCES entries(id) ON DELETE CASCADE,name TEXT NOT NULL,size INTEGER NOT NULL)");
        Run("CREATE INDEX IF NOT EXISTS filesByEntry ON attachments(entry)");
        Run("CREATE TABLE IF NOT EXISTS attachment_parts(file INTEGER NOT NULL REFERENCES attachments(id) ON DELETE CASCADE,seq INTEGER NOT NULL,data BLOB NOT NULL,PRIMARY KEY(file,seq)) WITHOUT ROWID");
    }
    void LoadFiles(Sheet s,List<Entry> rows){
        var index=rows.ToDictionary(x=>x.Id);
        foreach(var f in Run("SELECT a.entry,a.id,a.name,a.size FROM attachments a JOIN entries e ON e.id=a.entry WHERE e.sheet="+s.Id+" ORDER BY a.id")){
            index[long.Parse(f[0])].Files.Add(new Attachment{Id=long.Parse(f[1]),Name=f[2],Size=long.Parse(f[3])});
        }
    }
    // Only edit dialogs set Pending. Changes share the entry transaction, including linked advances.
    void SyncFiles(long entry,List<Attachment> files){
        var kept=new HashSet<long>(files.Where(f=>f.Id!=0).Select(f=>f.Id));
        foreach(var row in Run("SELECT id FROM attachments WHERE entry="+entry)){
            long id=long.Parse(row[0]);
            if(!kept.Contains(id))Run("DELETE FROM attachments WHERE id="+id+" AND entry="+entry);
        }
        var pending=files.Where(x=>x.Id==0).ToList();
        if(pending.Count==0)return;
        var buffer=new byte[Chunk];
        foreach(var f in pending){
            if(String.Equals(Path.GetFullPath(f.Source),Path.GetFullPath(FileName),StringComparison.OrdinalIgnoreCase))
                throw new IOException("不能将正在使用的账本添加到自身。");
            using(var input=new FileStream(f.Source,FileMode.Open,FileAccess.Read,FileShare.Read)){
                if(input.Length!=f.Size)throw new IOException("文件大小已变化，请重新添加："+f.Name);
                Run("INSERT INTO attachments(entry,name,size) VALUES("+entry+","+Q(f.Name)+","+input.Length+")");
                long id=sqlite3_last_insert_rowid(db);
                IntPtr st;
                string sql="INSERT INTO attachment_parts(file,seq,data) VALUES("+id+",?,?)";
                if(sqlite3_prepare16_v2(db,sql,-1,out st,IntPtr.Zero)!=0)throw Error();
                try{
                    long seq=0;int count;
                    while((count=input.Read(buffer,0,buffer.Length))>0){
                        if(sqlite3_bind_int64(st,1,seq++)!=0 || sqlite3_bind_blob(st,2,buffer,count,new IntPtr(-1))!=0 ||
                           sqlite3_step(st)!=101 || sqlite3_reset(st)!=0)throw Error();
                    }
                }finally{sqlite3_finalize(st);}
            }
        }
    }
    [DllImport(lib)] static extern int sqlite3_bind_int64(IntPtr st,int index,long value);
    public void CopyFileTo(Attachment item,Stream output){
        if(item.Id==0){
            using(var input=File.OpenRead(item.Source))input.CopyTo(output);
            return;
        }
        IntPtr st;
        if(sqlite3_prepare16_v2(db,"SELECT data FROM attachment_parts WHERE file="+item.Id+" ORDER BY seq",-1,out st,IntPtr.Zero)!=0)throw Error();
        try{
            var buffer=new byte[Chunk];long total=0;int rc;
            while((rc=sqlite3_step(st))==100){
                var ptr=sqlite3_column_blob(st,0);int length=sqlite3_column_bytes(st,0);
                if(ptr==IntPtr.Zero||length<=0||length>Chunk)throw new IOException("附件数据异常。");
                Marshal.Copy(ptr,buffer,0,length);output.Write(buffer,0,length);total+=length;
            }
            if(rc!=101)throw Error();
            if(total!=item.Size)throw new IOException("附件内容不完整，请检查备份。");
        }finally{sqlite3_finalize(st);}
    }
    public void Extract(Attachment item,string path){
        if(String.Equals(Path.GetFullPath(path),Path.GetFullPath(FileName),StringComparison.OrdinalIgnoreCase))
            throw new IOException("不能覆盖当前账本。");
        string tmp=Path.Combine(Path.GetDirectoryName(Path.GetFullPath(path)),Guid.NewGuid().ToString("N")+".tmp");
        try{
            using(var output=new FileStream(tmp,FileMode.CreateNew,FileAccess.Write))CopyFileTo(item,output);
            if(File.Exists(path))File.Replace(tmp,path,null);else File.Move(tmp,path);
        }finally{if(File.Exists(tmp))File.Delete(tmp);}
    }
}

public partial class Ledger {
    static bool IsPicture(string name){
        return new[]{".png",".jpg",".jpeg",".bmp",".gif",".tif",".tiff",".jfif"}.Contains(Path.GetExtension(name),StringComparer.OrdinalIgnoreCase);
    }
    BitmapImage ImageFor(Attachment file){
        string path=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N")+".tmp");
        using(var stream=new FileStream(path,FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None,65536,FileOptions.DeleteOnClose)){
            book.CopyFileTo(file,stream);stream.Position=0;
            var bitmap=new BitmapImage();
            bitmap.BeginInit();bitmap.CacheOption=BitmapCacheOption.OnLoad;
            bitmap.DecodePixelWidth=1440;bitmap.StreamSource=stream;bitmap.EndInit();bitmap.Freeze();
            return bitmap;
        }
    }
    void PreviewPicture(Window owner,Attachment file){
        var picture=ImageFor(file);
        var area=SystemParameters.WorkArea;
        var win=new Window{Owner=owner,Title=file.Name,WindowStartupLocation=WindowStartupLocation.CenterOwner,
            Width=Math.Min(area.Width*.88,960),Height=Math.Min(area.Height*.85,800),ShowInTaskbar=false,
            Background=ColorOf("#F4F7F8"),Content=new Image{Source=picture,Margin=new Thickness(12),Stretch=System.Windows.Media.Stretch.Uniform}};
        win.PreviewKeyDown+=(o,e)=>{if(e.Key==System.Windows.Input.Key.Escape)win.Close();};
        win.ShowDialog();
    }
    void SaveCopy(Window owner,Attachment file){
        var dlg=new SaveFileDialog{FileName=Path.GetFileName(file.Name),Filter="所有文件|*.*",AddExtension=false,OverwritePrompt=true};
        if(dlg.ShowDialog(owner)==true)book.Extract(file,dlg.FileName);
    }
    static Button Small(string label,Action action,string color=Green){
        var button=Btn(label,action,White,color);button.Height=28;button.FontSize=12;button.Padding=M(8,0,8);return button;
    }
    FrameworkElement FilePanel(List<Attachment> files){
        var panel=new StackPanel{Margin=M(0,0,10,12)};
        var head=new DockPanel();var count=Txt("",13,Gray,true);
        var rows=new StackPanel();
        var scroll=new ScrollViewer{Content=rows,MaxHeight=137,VerticalScrollBarVisibility=ScrollBarVisibility.Auto};
        Action draw=null;
        draw=()=>{
            rows.Children.Clear();count.Text="备注附件"+(files.Count==0?"":"  ·  "+files.Count+" 个");
            scroll.Visibility=files.Count==0?Visibility.Collapsed:Visibility.Visible;
            foreach(var file in files){
                var row=new DockPanel{Margin=M(0,5,0,0)};
                var controls=Line();DockIt(row,controls,Dock.Right);
                if(IsPicture(file.Name))Gap(controls,Small("预览",()=>PreviewPicture(Window.GetWindow(panel),file)),4);
                Gap(controls,Small("另存为",()=>SaveCopy(Window.GetWindow(panel),file)),4);
                Gap(controls,Small("移除",()=>{files.Remove(file);draw();},Red),4);
                var info=new StackPanel();var name=Txt(file.Name,13,Ink,true);name.ToolTip=file.Name;
                info.Children.Add(name);info.Children.Add(Txt(file.DisplaySize+(file.Id==0?"   ·   待保存":""),11,Gray));
                row.Children.Add(info);rows.Children.Add(row);
            }
        };
        Action<string[]> append=paths=>{
            var additions=paths.Select(Attachment.Local).ToList();
            files.AddRange(additions);draw();scroll.ScrollToEnd();
        };
        var add=Small("＋ 添加附件",()=>{
            var dlg=new OpenFileDialog{Title="选择附件（可多选）",Filter="所有文件|*.*",Multiselect=true,DereferenceLinks=false};
            if(dlg.ShowDialog(Window.GetWindow(panel))==true)append(dlg.FileNames);
        });
        DockIt(head,add,Dock.Right);head.Children.Add(count);panel.Children.Add(head);
        var tip=Txt("可多选或拖入文件，保存记录时一并存入本地账本。",12,Gray);
        tip.TextWrapping=TextWrapping.Wrap;tip.Margin=M(0,3);panel.Children.Add(tip);panel.Children.Add(scroll);draw();
        panel.AllowDrop=true;panel.Background=System.Windows.Media.Brushes.Transparent;
        panel.DragOver+=(sender,e)=>{e.Effects=e.Data.GetDataPresent(DataFormats.FileDrop)?DragDropEffects.Copy:DragDropEffects.None;e.Handled=true;};
        panel.Drop+=(sender,e)=>{
            e.Handled=true;
            var paths=e.Data.GetData(DataFormats.FileDrop) as string[];
            if(paths!=null)Try(()=>append(paths));
        };
        return panel;
    }
}
