using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using Microsoft.Win32;
using System.Threading;
using System.Globalization;
public partial class Ledger {
    static StackPanel Labelled(string label,Control box){
        var p=new StackPanel{Margin=M(0,0,10,12)};p.Children.Add(Txt(label,13,Gray));box.Margin=M(0,5);p.Children.Add(box);return p;
    }
    static UniformGrid Pair(StackPanel a,StackPanel b){var g=new UniformGrid{Columns=2,Rows=1};g.Children.Add(a);g.Children.Add(b);return g;}
    bool Dialog(string title,string desc,FrameworkElement body,Control first,Action submit,string ok="保存"){
        var w=new Window{Owner=this,Title=title,ShowInTaskbar=false,Width=Math.Min(515,SystemParameters.WorkArea.Width),MaxHeight=SystemParameters.WorkArea.Height-10,SizeToContent=SizeToContent.Height,ResizeMode=ResizeMode.NoResize,WindowStartupLocation=WindowStartupLocation.CenterOwner,Background=ColorOf(White),FontFamily=FontFamily,FontSize=14};
        var stack=new StackPanel{Margin=M(24,20,14,20)};w.Content=new ScrollViewer{Content=stack,VerticalScrollBarVisibility=ScrollBarVisibility.Auto};
        stack.Children.Add(Txt(title,21,Ink,true));var sub=Txt(desc,13,Gray);sub.Margin=M(0,6,12,18);sub.TextWrapping=TextWrapping.Wrap;stack.Children.Add(sub);stack.Children.Add(body);
        var controls=Line();controls.HorizontalAlignment=HorizontalAlignment.Right;controls.Margin=M(0,10,10);
        var cancel=Btn("取消",()=>w.DialogResult=false);cancel.IsCancel=true;controls.Children.Add(cancel);
        var save=Btn(ok,()=>{submit();w.DialogResult=true;},Green,White);save.IsDefault=true;Gap(controls,save);
        stack.Children.Add(controls);w.Loaded+=(o,e)=>{first.Focus();if(first is TextBox)((TextBox)first).SelectAll();};
        return w.ShowDialog()==true;
    }
    void SheetDialog(Sheet s){
        var p=new StackPanel();var name=Field(s==null?"":s.Name);p.Children.Add(Labelled("表格名称",name));
        var type=Choice();type.Items.Add("收支记录表   ·   日期、内容、收入、支出、备注");type.Items.Add("车费记录表   ·   含时间、出发地、目的地");type.SelectedIndex=0;
        if(s==null)p.Children.Add(Labelled("表格模板",type));
        if(Dialog(s==null?"新增表格":"修改表名","每张表独立记账，表名也用于导出的 Excel 工作表。",p,name,()=>{
            if(s==null)book.Add(name.Text,type.SelectedIndex==1);else book.Rename(s,name.Text);
        }))Select(s==null?book.Sheets().Last().Id:s.Id);
    }
    void Settings(){
        var p=new StackPanel();var name=Field(current.Name);p.Children.Add(Labelled("表格名称",name));
        var include=new CheckBox{Content="计入财务总览的账面结余",IsEnabled=!current.Trip,IsChecked=current.InTotal,Margin=M(0,6,0,10)};
        p.Children.Add(include);
        var del=new CheckBox{Content="删除这张空表",IsEnabled=entries.Count==0&&sheets.Count>1,Margin=M(0,5)};p.Children.Add(del);
        if(Dialog("表格设置",current.Trip?"车费表单独计算预付余额。":"只把需要与资金账户核对的表计入总览。",p,name,()=>{
            if(del.IsChecked==true){
                if(!Ask("确认删除空表「"+current.Name+"」？"))throw new Exception("已取消删除。");
                AutoBackup();book.Drop(current);
            }else book.Atomic(()=>{book.Rename(current,name.Text);book.Configure(current,current.Order,include.IsChecked==true);});
        }))Select(current.Id);
    }
    void ColumnsDialog(){
        var fields=current.Order.ToList();var p=new StackPanel();var list=new ListBox{Height=200,FontSize=15,Padding=M(8,5),ItemsSource=fields};list.SelectedIndex=0;
        p.Children.Add(list);var bar=Line();bar.Margin=M(0,8,0,14);
        Action<int> move=step=>{int i=list.SelectedIndex,j=i+step;if(i<0||j<0||j>=fields.Count)return;
            var h=fields[i];fields.RemoveAt(i);fields.Insert(j,h);list.Items.Refresh();list.SelectedIndex=j;list.ScrollIntoView(h);};
        bar.Children.Add(Btn("上移",()=>move(-1)));Gap(bar,Btn("下移",()=>move(1)));
        Gap(bar,Btn("删除空白自定义列",()=>{var h=list.SelectedItem as string;if(h==null)return;
            if(h=="备注"||current.Header.Contains(h))throw new Exception("模板字段不能删除，可以调整顺序。");
            fields.Remove(h);list.Items.Refresh();list.SelectedIndex=0;}));
        p.Children.Add(bar);
        var line=Line();var extra=Field();extra.Width=290;line.Children.Add(extra);
        Gap(line,Btn("添加字段",()=>{var h=extra.Text.Trim();if(h==""||h.Any(char.IsWhiteSpace)||h.Contains("|")||h.Contains("（元）")||h.Contains("(元)")||fields.Contains(h))throw new Exception("请使用不含空格、竖线、单位后缀的唯一列名。");
            fields.Add(h);list.Items.Refresh();list.SelectedItem=h;list.ScrollIntoView(h);extra.Clear();}));
        p.Children.Add(line);
        if(Dialog("字段管理","选中字段调整顺序。可添加人员、项目等文本列。已有数据的列不能删除。",p,list,()=>{
            if(extra.Text.Trim()!="")throw new Exception("请先点击添加字段。");
            book.Configure(current,fields.ToArray(),current.InTotal);
        }))Select(current.Id);
    }
    void Record(Entry old){
        var p=new StackPanel();var h=current.Header;var boxes=h.Select(x=>Field()).ToArray();
        if(old!=null){
            var a=old.Values(current.Trip);for(int i=0;i<h.Length;i++)boxes[i].Text=a[i];
        }else boxes[0].Text=DateTime.Today.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
        int k=current.Trip?4:1;
        if(old!=null){
            if(old.InCalc!="")boxes[k+1].Text=old.InCalc;
            if(old.OutCalc!="")boxes[k+2].Text=old.OutCalc;
        }
        if(current.Trip){p.Children.Add(Pair(Labelled("日期   YYYY-MM-DD",boxes[0]),Labelled("时间   如 08:30",boxes[1])));p.Children.Add(Pair(Labelled(h[2],boxes[2]),Labelled(h[3],boxes[3])));}
        else p.Children.Add(Labelled("日期   YYYY-MM-DD",boxes[0]));
        p.Children.Add(Labelled("内容",boxes[k]));p.Children.Add(Pair(Labelled("收入（元）",boxes[k+1]),Labelled("支出（元）",boxes[k+2])));
        var result=Txt("",13,Green);result.Margin=M(0,0,0,10);p.Children.Add(result);
        Action recalc=()=>{try{string tmp;result.Text="收入  "+Money(Entry.Amount(boxes[k+1].Text,out tmp))+" 元      支出  "+Money(Entry.Amount(boxes[k+2].Text,out tmp))+" 元";}catch{result.Text="请检查金额或算式";}};
        boxes[k+1].TextChanged+=(a,e)=>recalc();boxes[k+2].TextChanged+=(a,e)=>recalc();recalc();
        if(!current.Trip)p.Children.Add(Labelled("备注",boxes[4]));
        var custom=current.Extra.Select(x=>Field()).ToList();var data=old==null?new Dictionary<string,string>():old.ExtraValues();
        for(int i=0;i<custom.Count;i++){
            var f=current.Extra[i];if(data.ContainsKey(f))custom[i].Text=data[f];
            if(f=="备注")p.Children.Add(Labelled(f,custom[i]));
        }
        var files=old==null?new List<Attachment>():old.Files.ToList();
        p.Children.Add(FilePanel(files));
        for(int i=0;i<custom.Count;i++)if(current.Extra[i]!="备注")p.Children.Add(Labelled(current.Extra[i],custom[i]));
        var target=Choice();var advanceTime=Field(DateTime.Now.ToString("HH:mm"));var detach=new CheckBox{Content="解除关联并保留两笔记录，仅修改本笔"};
        if(old==null&&!current.Trip){
            target.Items.Add("普通记录，不联动");foreach(var dest in sheets.Where(t=>t.Trip))target.Items.Add(dest);target.SelectedIndex=0;
            if(target.Items.Count>1){advanceTime.IsEnabled=false;target.SelectionChanged+=(a,e)=>advanceTime.IsEnabled=target.SelectedIndex>0;
                p.Children.Add(Pair(Labelled("预付车费，同步记入",target),Labelled("预付时间",advanceTime)));}
        }else if(old!=null&&old.Link!=""){
            var related=book.Sheets().FirstOrDefault(s=>s.Id!=current.Id&&book.Rows(s).Any(t=>t.Link==old.Link));
            var text=Txt("关联表格  "+(related==null?"未找到":related.Name)+"。保存将同步日期和金额。",13,Red);text.TextWrapping=TextWrapping.Wrap;text.Margin=M(0,2,0,9);p.Children.Add(text);p.Children.Add(detach);
        }
        if(Dialog(old==null?"记一笔":"编辑记录",current.Name+"   /   支持算式，例如 12.75*3，结果四舍五入到分。",p,boxes[1],()=>{
            var item=Entry.Parse(boxes.Select(x=>x.Text).ToArray(),current.Trip);
            foreach(var x in custom){System.Xml.XmlConvert.VerifyXmlChars(x.Text);if(x.Text.Length>32767)throw new Exception("自定义字段过长。");}
            item.Extras(current.Extra,custom.Select(x=>x.Text.Trim()));
            if(old!=null){item.Id=old.Id;item.Link=old.Link;}
            item.Pending=files;
            if(old!=null && old.Files.Any(f=>!files.Contains(f)))AutoBackup();
            if(target.SelectedIndex>0){
                if(item.Note=="")item.Note="预付车费";
                book.Advance(current,item,(Sheet)target.SelectedItem,advanceTime.Text.Trim());
            }else book.Atomic(()=>{if(detach.IsChecked==true){book.Unlink(old);item.Link="";}book.Save(current,item);});
        }))Refresh(true);
    }
    void Import(){
        var dlg=new OpenFileDialog{Filter="Excel 工作簿 (*.xlsx)|*.xlsx"};
        if(dlg.ShowDialog(this)!=true)return;
        using(var file=new ExcelBook(dlg.FileName)){
            var list=Choice();list.ItemsSource=file.Names;list.SelectedIndex=Math.Max(0,file.Names.IndexOf(current.Name));
            List<Entry> incoming=null;
            if(!Dialog("导入到「"+current.Name+"」","按列名匹配。请确认表头包含 "+string.Join("、",current.Header)+"。",Labelled("来源工作表",list),list,()=>{incoming=file.Import(list.SelectedIndex,current);},"检查记录"))return;
            var fresh=Book.NewRows(current,entries,incoming);
            int repeated=incoming.Count-incoming.Select(x=>x.Match(current)).Distinct().Count();
            var opt=new CheckBox{Content="跳过账本中已存在的 "+(incoming.Count-fresh.Count)+" 笔（按笔数匹配）",IsChecked=true,IsEnabled=fresh.Count!=incoming.Count};
            string details=string.Format("来源表「{0}」共 {1} 笔，收入 {2} 元，支出 {3} 元。\n文件中有 "+repeated+" 笔同项，文件内的相同记录仍保留。\n导入只追加明细，不创建跨表关联。",list.SelectedItem,incoming.Count,Money(incoming.Sum(x=>(decimal)x.Plus)),Money(incoming.Sum(x=>(decimal)x.Minus)));
            if(Dialog("确认导入到「"+current.Name+"」",details,opt,opt,()=>{
                var selected=opt.IsChecked==true?fresh:incoming;
                if(selected.Count==0)throw new Exception("没有新记录。若要保留重复项，请取消勾选。");
                AutoBackup();book.Atomic(()=>{foreach(var x in selected)book.Save(current,x);});incoming=selected;
            },"确认导入")){Refresh(true);Alert("已导入 "+incoming.Count+" 笔记录。");}
        }
    }
#if !TEST
    [STAThread]public static void Main(string[] args){
        bool demo=args.Length==1 && args[0]=="--demo";
        try{
            bool single;
            using(var mutex=new Mutex(true,@"Local\ZhangYeCommunity"+(demo?"Demo":"Main"),out single)){
                if(!single){Alert("账页已打开，请切换到已有窗口。");return;}
                string root=Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                var app=new Application();
                using(var b=OpenLedger(root,demo)){
                    var ui=new Ledger(b);if(demo)ui.Title+="   ·   演示模式（虚构数据）";
                    if(b.Sheets().Any(s=>b.Rows(s).Count>0))ui.AutoBackup();
                    app.Run(ui);
                }
            }
        }catch(Exception e){Alert("无法正常启动，请检查本机数据目录。\n"+e.Message);}
    }
#endif
}
